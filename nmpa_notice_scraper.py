from __future__ import annotations

import argparse
import atexit
import csv
import io
import json
import logging
import os
import re
import subprocess
import tempfile
import threading
import time
from dataclasses import asdict, dataclass
from pathlib import Path
from urllib.parse import urljoin

import httpx
from bs4 import BeautifulSoup

logger = logging.getLogger("nmpa_notice_scraper")

_word_app = None
_word_lock = threading.Lock()

_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

NMPA_BASE = "https://www.nmpa.gov.cn"
NMPA_LIST_URL = "https://www.nmpa.gov.cn/hzhp/hzhpcjgg/index.html"
NMPA_PAGE_PATTERN = "https://www.nmpa.gov.cn/hzhp/hzhpcjgg/index_{page}.html"
REQUEST_DELAY = 1.5


@dataclass
class RawNotice:
    title: str
    source_url: str
    source_site: str
    announce_date: str = ""
    body_text: str = ""
    raw_text: str = ""
    attachment_url: str = ""
    attachment_type: str = "none"
    attachment_text: str = ""


def _get_word_app():
    global _word_app
    try:
        import win32com.client

        with _word_lock:
            if _word_app is None:
                _word_app = win32com.client.Dispatch("Word.Application")
                _word_app.Visible = False
            return _word_app
    except Exception:
        return None


def _release_word_app():
    global _word_app
    with _word_lock:
        if _word_app is not None:
            try:
                _word_app.Quit()
            except Exception:
                pass
            _word_app = None


atexit.register(_release_word_app)


def _kill_zombie_chrome() -> int:
    killed = 0
    try:
        import psutil

        for proc in psutil.process_iter(["pid", "name"]):
            if proc.info["name"] == "chrome.exe":
                try:
                    if any("remote-debugging-port" in arg for arg in proc.cmdline()):
                        subprocess.run(
                            ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                            capture_output=True,
                            check=False,
                        )
                        killed += 1
                except (psutil.NoSuchProcess, psutil.AccessDenied):
                    pass
    except ImportError:
        pass

    if killed:
        logger.info("清理残留 Chrome 调试进程 %d 个", killed)
    return killed


def _get(url: str, timeout: int = 15) -> httpx.Response | None:
    try:
        resp = httpx.get(url, headers=_HEADERS, timeout=timeout, follow_redirects=True)
        resp.raise_for_status()
        return resp
    except httpx.HTTPStatusError as e:
        logger.warning("HTTP 错误 %s: %s", e.response.status_code, url)
    except httpx.RequestError as e:
        logger.warning("请求失败 [%s]: %s", type(e).__name__, url)
    return None


def _extract_date(text: str) -> str:
    patterns = [
        r"\[\s*(\d{4}-\d{2}-\d{2})\s*\]",
        r"(\d{4}-\d{2}-\d{2})",
        r"(\d{4})年(\d{1,2})月(\d{1,2})日",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            if len(match.groups()) == 3:
                y, mo, d = match.groups()
                return f"{y}-{int(mo):02d}-{int(d):02d}"
            return match.group(1)
    return ""


def _extract_docx_text(content: bytes) -> str:
    try:
        import docx

        doc = docx.Document(io.BytesIO(content))
        lines: list[str] = []
        for para in doc.paragraphs:
            text = para.text.strip()
            if text:
                lines.append(text)
        for table in doc.tables:
            for row in table.rows:
                cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                if cells:
                    lines.append(" | ".join(cells))
        return "\n".join(lines)
    except Exception as e:
        logger.debug("python-docx 解析失败，尝试 Win32COM: %s", e)
        try:
            word = _get_word_app()
            if word is None:
                return ""

            with _word_lock:
                with tempfile.NamedTemporaryFile(suffix=".doc", delete=False) as tmp:
                    tmp.write(content)
                    tmp_path = tmp.name
                try:
                    doc = word.Documents.Open(os.path.abspath(tmp_path))
                    text = doc.Content.Text
                    doc.Close(False)
                    return text
                finally:
                    os.unlink(tmp_path)
        except Exception as e2:
            logger.warning("Win32COM 解析失败: %s", e2)
            return ""


def _extract_pdf_text(content: bytes) -> str:
    try:
        import pdfplumber

        with pdfplumber.open(io.BytesIO(content)) as pdf:
            texts: list[str] = []
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    texts.append(page_text)
        return "\n".join(texts)
    except ImportError:
        logger.warning("pdfplumber 未安装，跳过 PDF 附件解析")
        return ""
    except Exception as e:
        logger.warning("PDF 解析失败: %s", e)
        return ""


def _download_attachment(url: str) -> tuple[str, str]:
    resp = _get(url, timeout=30)
    if resp is None:
        return "none", ""

    content_type = resp.headers.get("content-type", "").lower()
    lower_url = url.lower()

    if "wordprocessingml" in content_type or lower_url.endswith((".docx", ".doc")):
        return "docx", _extract_docx_text(resp.content)

    if "pdf" in content_type or lower_url.endswith(".pdf"):
        return "pdf", _extract_pdf_text(resp.content)

    return "none", ""


def _check_drission() -> bool:
    try:
        from DrissionPage import ChromiumPage  # noqa: F401

        return True
    except ImportError:
        return False


def _detect_browser_path() -> str | None:
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    ]
    for candidate in candidates:
        if os.path.exists(candidate):
            return candidate
    return None


def _build_browser(headless: bool):
    from DrissionPage import ChromiumOptions, ChromiumPage

    options = ChromiumOptions()
    options.headless(headless)
    options.auto_port(True)
    options.set_argument("--lang=zh-CN")
    options.set_argument("--no-proxy-server")
    browser_path = _detect_browser_path()
    if browser_path:
        options.set_browser_path(browser_path)
    return ChromiumPage(options)


def _safe_page_html(dp, page_url: str) -> str | None:
    try:
        return dp.html
    except Exception as e:
        logger.warning("读取页面 HTML 失败: %s — %s", page_url, e)
        return None


def _nmpa_list_urls(max_pages: int = 3, headless: bool = True) -> list[tuple[str, str, str]]:
    page_urls = [NMPA_LIST_URL] + [
        NMPA_PAGE_PATTERN.format(page=i) for i in range(1, max_pages)
    ]
    results: list[tuple[str, str, str]] = []
    seen_urls: set[str] = set()

    dp = _build_browser(headless=headless)
    try:
        for page_url in page_urls:
            try:
                dp.get(page_url)
                time.sleep(5)
            except Exception as e:
                logger.warning("NMPA 列表页加载失败: %s — %s", page_url, e)
                break

            html = _safe_page_html(dp, page_url)
            if not html:
                break

            soup = BeautifulSoup(html, "lxml")
            items = [
                a
                for a in soup.find_all("a", href=True)
                if ("hzhpcjgjj" in a.get("href", "") or "hzhpcjdf" in a.get("href", ""))
                and a.get_text(strip=True)
                and len(a.get_text(strip=True)) > 10
                and "index" not in a.get("href", "")
            ]

            if not items:
                logger.warning("NMPA 列表页未找到条目（页面长度 %d），停止: %s", len(html), page_url)
                break

            added_count = 0
            for a_tag in items:
                title = a_tag.get_text(strip=True)
                href = a_tag.get("href", "")
                if not href:
                    continue
                full_url = href if href.startswith("http") else urljoin(NMPA_BASE, href)
                if full_url in seen_urls:
                    continue
                seen_urls.add(full_url)
                li = a_tag.find_parent("li")
                date_str = _extract_date(li.get_text()) if li else ""
                results.append((title, full_url, date_str))
                added_count += 1

            logger.info("NMPA 列表页抓到 %d 条新链接: %s", added_count, page_url)
            time.sleep(REQUEST_DELAY)
    finally:
        dp.quit()

    return results


def _nmpa_detail(url: str, title: str, date_str: str, dp=None) -> RawNotice:
    should_quit = False
    if dp is None:
        dp = _build_browser(headless=True)
        should_quit = True

    if "hzhpcjdf" in url:
        prov_map = {
            "gdhzhpss": "gd_sample",
            "hanhzhpss": "han_sample",
            "shdhzhpss": "shd_sample",
        }
        prov_key = url.split("hzhpcjdf/")[1].split("/")[0] if "hzhpcjdf/" in url else ""
        site = prov_map.get(prov_key, "local_sample")
    else:
        site = "nmpa"

    notice = RawNotice(title=title, source_url=url, source_site=site, announce_date=date_str)

    try:
        dp.get(url)
        time.sleep(4)

        html = _safe_page_html(dp, url)
        if not html:
            return notice

        soup = BeautifulSoup(html, "lxml")
        content_div = (
            soup.find("div", class_="wenzhang")
            or soup.find("div", class_=re.compile(r"article-con|TRS_Editor|wenzhang", re.I))
        )
        if content_div:
            notice.body_text = content_div.get_text(separator="\n", strip=True)
        else:
            notice.body_text = soup.get_text(separator="\n", strip=True)[:5000]

        notice.raw_text = notice.body_text
        if not notice.announce_date:
            notice.announce_date = _extract_date(notice.body_text)

        for a_tag in soup.find_all("a", href=True):
            href = a_tag["href"]
            if any(href.lower().endswith(ext) for ext in (".docx", ".doc", ".pdf")):
                att_url = href if href.startswith("http") else urljoin(NMPA_BASE, href)
                notice.attachment_url = att_url
                notice.attachment_type, notice.attachment_text = _download_attachment(att_url)
                break
    except Exception as e:
        logger.warning("NMPA 详情页加载失败: %s — %s", url, e)
    finally:
        if should_quit:
            dp.quit()

    time.sleep(REQUEST_DELAY)
    return notice


def scrape_nmpa(
    max_pages: int = 3,
    already_scraped: set[str] | None = None,
    incremental: bool = True,
    headless: bool = True,
) -> list[RawNotice]:
    if not _check_drission():
        raise RuntimeError(
            "DrissionPage 未安装。请先运行: pip install -r requirements.txt"
        )

    already_scraped = already_scraped or set()
    results: list[RawNotice] = []

    logger.info("开始抓取 NMPA 抽检公告（%s模式）", "增量" if incremental else "全量")
    effective_headless = headless
    all_items = _nmpa_list_urls(max_pages=max_pages, headless=headless)
    if headless and not all_items:
        logger.warning("无头模式未抓到列表，自动切换为有头模式重试一次。")
        all_items = _nmpa_list_urls(max_pages=max_pages, headless=False)
        effective_headless = False

    dp = _build_browser(headless=effective_headless)
    try:
        for title, url, date_str in all_items:
            if url in already_scraped:
                if incremental:
                    logger.info("遇到已有记录，停止抓取: %s", url)
                    break
                continue

            logger.info("抓取详情: %s", title[:60])
            notice = _nmpa_detail(url, title, date_str, dp=dp)
            results.append(notice)
    finally:
        dp.quit()

    logger.info("抓取完成，共新增 %d 条", len(results))
    return results


def _load_seen_urls(path: Path | None) -> set[str]:
    if path is None or not path.exists():
        return set()
    return {
        line.strip()
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.strip()
    }


def _save_seen_urls(path: Path | None, urls: set[str]) -> None:
    if path is None:
        return
    if path.parent and not path.parent.exists():
        path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        "\n".join(sorted(urls)) + ("\n" if urls else ""),
        encoding="utf-8",
    )


def _save_json(notices: list[RawNotice], path: Path) -> None:
    data = [asdict(item) for item in notices]
    if path.parent and not path.parent.exists():
        path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _save_csv(notices: list[RawNotice], path: Path) -> None:
    rows = [asdict(item) for item in notices]
    fieldnames = list(RawNotice.__dataclass_fields__.keys())
    if path.parent and not path.parent.exists():
        path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="独立版 NMPA 抽检公告爬虫")
    parser.add_argument("--max-pages", type=int, default=3, help="抓取列表页数量，默认 3")
    parser.add_argument(
        "--full",
        action="store_true",
        help="全量模式。默认是增量模式，遇到 seen-urls 中已有 URL 时停止。",
    )
    parser.add_argument(
        "--show-browser",
        action="store_true",
        help="显示浏览器窗口，默认无头模式。",
    )
    parser.add_argument(
        "--seen-urls-file",
        type=Path,
        help="已抓取 URL 列表文件，每行一个 URL，用于增量抓取。",
    )
    parser.add_argument(
        "--output-json",
        type=Path,
        default=Path("nmpa_notices.json"),
        help="JSON 输出路径，默认 nmpa_notices.json",
    )
    parser.add_argument(
        "--output-csv",
        type=Path,
        default=Path("nmpa_notices.csv"),
        help="CSV 输出路径，默认 nmpa_notices.csv",
    )
    parser.add_argument(
        "--log-level",
        default="INFO",
        choices=["DEBUG", "INFO", "WARNING", "ERROR"],
        help="日志级别，默认 INFO",
    )
    return parser


def main() -> int:
    parser = _build_parser()
    args = parser.parse_args()
    seen_urls = _load_seen_urls(args.seen_urls_file)

    logging.basicConfig(
        level=getattr(logging, args.log_level),
        format="[%(asctime)s] [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    try:
        notices = scrape_nmpa(
            max_pages=args.max_pages,
            already_scraped=seen_urls,
            incremental=not args.full,
            headless=not args.show_browser,
        )
    except Exception as e:
        logger.error("运行失败: %s", e)
        return 1

    _save_json(notices, args.output_json)
    _save_csv(notices, args.output_csv)
    _save_seen_urls(args.seen_urls_file, seen_urls | {item.source_url for item in notices})
    logger.info("JSON 已输出到: %s", args.output_json)
    logger.info("CSV 已输出到: %s", args.output_csv)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
