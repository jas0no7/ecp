# ECP 招标抓取与分析

这个项目用于抓取国家电网 ECP 招标公告，下载附件，解压并提取附件内容，合并正文与附件生成 `final.json`，然后依据本地整理的招投标规则，从分标/包级别抽取命中记录，并导出为 Excel。

## 目录说明

- `main.py`：总入口，串行执行全部流程
- `build_final_json.py`：步骤 1 到步骤 5 的流水线
- `ecp.py`：抓取公告正文与附件下载
- `extract_downloads.py`：解压 `zip`/兼容 `rar`
- `llm.py`：读取 `final.json`，优先从附件表格抽取分标/包明细，必要时调用 DeepSeek 补抽取，并导出 `ecp招投标线索.xlsx`
- `bidding_rules.py`：维护 `招投标规则整理.docx` 对应的行级筛选关键词与命中规则

## 运行环境

- Python 3.11 或更高版本
- Windows
- 已安装 Microsoft Office
  说明：用于提取 `.doc`、`.xls`、`.ppt` 等旧格式附件内容
- `unrar` 已安装并已加入 `PATH`
  说明：用于处理伪装成 `.zip` 的 `RAR` 压缩包

## 安装依赖

```bash
pip install -r requirements.txt
```

## API Key

推荐使用环境变量：

```bash
set DEEPSEEK_API_KEY=你的DeepSeekKey
```

如果不配置，`main.py` 在执行到大模型分析步骤时会跳过该步骤。

## 运行方式

```bash
python main.py
```

## 执行流程

1. 下载当前列表页公告正文和附件
2. 解压所有 `zip`
3. 提取附件内容，支持 `doc`、`docx`、`xls`、`xlsx`、`pdf`、`ppt`、`pptx`、`txt`、`csv`
4. 合并正文和附件内容，生成 `final.json`
5. 删除下载的附件和压缩包
6. 从 `final.json` 抽取分标/包级别明细，按规则过滤后导出结果文件

## 输出文件

- `final.json`：正文与附件合并后的结构化结果
- `ecp招投标线索.json`：过滤后的分标/包明细 JSON
- `ecp招投标线索.xlsx`：最终过滤结果表
- `main.log`：运行日志

## 注意事项

- 当前流水线默认抓取当前列表页数据，不是全站历史分页全量抓取
- `ecp.py` 里的请求头包含站点 Cookie，如果失效，需要更新
- 步骤 5 会删除临时下载目录，最终只保留 JSON 结果和日志
- 当前规则逻辑来自 `招投标规则整理.docx`，核心是按分标名称和子项目名称过滤工程类项目，并保留技术服务、数字化、数据治理、AI 等相关条目
