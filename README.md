# ECP 招标抓取与分析

这个项目用于抓取国家电网 ECP 招标公告，下载附件，解压并提取附件内容，合并正文与附件生成 `final.json`，然后调用大模型输出结构化分析结果。

## 目录说明

- `main.py`：总入口，串行执行全部流程
- `build_final_json.py`：步骤 1 到步骤 5 的流水线
- `ecp.py`：抓取公告正文与附件下载
- `extract_downloads.py`：解压 `zip`/兼容 `rar`
- `llm.py`：读取 `final.json`，调用 DeepSeek 输出分析结果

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
6. 调用大模型分析 `final.json`，生成 `招标情报分析结果.json`

## 输出文件

- `final.json`：正文与附件合并后的结构化结果
- `招标情报分析结果.json`：大模型分析结果
- `main.log`：运行日志

## 注意事项

- 当前流水线默认抓取当前列表页数据，不是全站历史分页全量抓取
- `ecp.py` 里的请求头包含站点 Cookie，如果失效，需要更新
- 步骤 5 会删除临时下载目录，最终只保留 JSON 结果和日志
