# NMPA 化妆品抽检公告爬虫

这是一个可独立运行的小工具，用来抓取 **国家药监局（NMPA）化妆品抽检公告**，并自动提取：

- 公告标题
- 发布日期
- 公告正文
- 附件链接
- 附件中的文本内容

输出结果会保存为 `JSON` 和 `CSV`，适合继续做统计、清洗或导入数据库。

## 给师兄的最快用法

直接双击：

```text
一键运行.bat
```

脚本会自动：

1. 检查 Python
2. 创建 `.venv` 虚拟环境
3. 安装依赖
4. 提示选择增量/全量模式
5. 输出到 `output/` 目录

## 目录说明

- `一键运行.bat`：推荐入口，适合直接双击
- `run_nmpa_scraper.bat`：批处理主逻辑
- `nmpa_notice_scraper.py`：主脚本
- `requirements.txt`：依赖清单
- `AGENT.md`：给后续维护者或 AI Agent 的项目说明
- `output/`：运行后自动生成的结果目录

## 结果文件

默认输出到 `output/`：

- `output/nmpa_notices.json`
- `output/nmpa_notices.csv`
- `output/seen_urls.txt`

其中：

- `seen_urls.txt` 用于增量抓取
- 下次运行时会自动跳过已抓过的公告

## 命令行运行

如果你想手动运行：

```bash
python nmpa_notice_scraper.py --show-browser --max-pages 3
```

全量抓取：

```bash
python nmpa_notice_scraper.py --show-browser --max-pages 10 --full
```

指定输出位置：

```bash
python nmpa_notice_scraper.py --show-browser --output-json output.json --output-csv output.csv
```

## 输出字段

- `title`
- `source_url`
- `source_site`
- `announce_date`
- `body_text`
- `raw_text`
- `attachment_url`
- `attachment_type`
- `attachment_text`

## 已知说明

- NMPA 列表页在无头模式下可能被拦截，所以脚本会在必要时自动回退到有头模式。
- 附件常见为 `.doc`、`.docx`，脚本会自动下载并提取文本。
- Windows 环境下为了兼容旧 `.doc` 文件，建议安装本地 Word。

## 环境要求

- Windows
- Python 3.10+
- 能正常访问 `https://www.nmpa.gov.cn/`

## 来源说明

这个脚本是从原项目中的 `web/src/regulatory_scraper.py` 拆出来的，只保留了 **NMPA 抽检公告抓取** 相关能力。
