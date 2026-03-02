# -*- coding: utf-8 -*-

import json
import os
import re
import time
from pathlib import Path
from typing import Any

from loguru import logger
from openai import OpenAI


INPUT_PATH = Path("final.json")
OUTPUT_PATH = Path("招标情报分析结果.json")
API_BASE_URL = "https://api.deepseek.com"
DEEPSEEK_API_KEY = "sk-78b0430b2fe342059afbf2dcd4adbb1e"
CONFIGURED_DEEPSEEK_API_KEY = DEEPSEEK_API_KEY
MAX_BODY_CHARS = 6000
MAX_ATTACHMENT_CHARS = 12000
MAX_ATTACHMENT_ITEM_CHARS = 1800

SYSTEM_PROMPT = """
你是一名国家电网招标情报分析专家。

你的任务不是做摘要，而是做结构化情报判断。

请基于项目正文与附件内容，从以下六个维度分析：
1. 项目定位判断
2. 招标规模与结构
3. 准入门槛分析
4. 技术门槛等级评估（低/中/高）
5. 合规与风险信号（低/中/高）
6. 投标机会与竞争判断

要求：
- 输出必须是合法 JSON 对象
- 不要输出 markdown 代码块
- 不要复述长段原文
- 每个判断都要给出依据

固定输出结构：
{
  "项目定位判断": {"结论": "", "依据": []},
  "招标规模与结构": {"结论": "", "依据": []},
  "准入门槛分析": {"结论": "", "依据": []},
  "技术门槛等级评估": {"等级": "低/中/高", "结论": "", "依据": []},
  "合规与风险信号": {"风险等级": "低/中/高", "结论": "", "依据": []},
  "投标机会与竞争判断": {"结论": "", "依据": []},
  "建议动作": []
}
"""

KEYWORDS = [
    "仅接受制造商",
    "供货业绩",
    "型式试验",
    "局放",
    "电压等级",
    "储能",
    "物联网",
    "智能变电站",
    "信用中国",
    "熔断机制",
    "不良行为",
]


def get_api_key() -> str:
    env_key = os.getenv("DEEPSEEK_API_KEY", "").strip()
    if env_key:
        return env_key

    inline_key = DEEPSEEK_API_KEY.strip()
    if inline_key and "替换成你的新key" not in inline_key:
        return inline_key

    configured_key = CONFIGURED_DEEPSEEK_API_KEY.strip()
    if configured_key and "替换成你的新key" not in configured_key:
        return configured_key

    raise ValueError(
        "未配置 DeepSeek API Key。请设置环境变量 DEEPSEEK_API_KEY，或在 llm.py 中填写 CONFIGURED_DEEPSEEK_API_KEY。"
    )


def build_client() -> OpenAI:
    return OpenAI(api_key=get_api_key(), base_url=API_BASE_URL)


def extract_keywords(text: str) -> list[str]:
    return sorted({keyword for keyword in KEYWORDS if keyword in text})


def normalize_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x00", "")
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def truncate_text(text: str, limit: int) -> str:
    text = normalize_text(text)
    if len(text) <= limit:
        return text
    return text[:limit].rstrip() + "\n...[已截断]"


def flatten_content(value: Any) -> str:
    lines: list[str] = []

    def walk(node: Any, prefix: str = "") -> None:
        if node is None:
            return
        if isinstance(node, dict):
            for key, child in node.items():
                child_prefix = f"{prefix}{key}"
                if isinstance(child, (dict, list)):
                    walk(child, child_prefix + " > ")
                else:
                    text = normalize_text(str(child))
                    if text:
                        lines.append(f"{child_prefix}: {text}")
            return
        if isinstance(node, list):
            for index, child in enumerate(node, start=1):
                walk(child, f"{prefix}{index}. ")
            return

        text = normalize_text(str(node))
        if text:
            lines.append(f"{prefix}{text}".strip())

    walk(value)
    return normalize_text("\n".join(lines))


def build_body_excerpt(project: dict) -> str:
    body = project.get("正文内容", {})
    return truncate_text(flatten_content(body), MAX_BODY_CHARS)


def build_attachment_excerpt(attachments: list[dict]) -> tuple[list[dict], str]:
    result = []
    remaining_budget = MAX_ATTACHMENT_CHARS
    combined_parts = []

    for attachment in attachments:
        if remaining_budget <= 0:
            break

        content_text = flatten_content(attachment.get("内容", {}))
        if not content_text:
            continue

        excerpt = truncate_text(content_text, min(MAX_ATTACHMENT_ITEM_CHARS, remaining_budget))
        result.append(
            {
                "文件名": attachment.get("文件名", ""),
                "文件类型": attachment.get("文件类型", ""),
                "内容摘录": excerpt,
            }
        )
        combined_parts.append(excerpt)
        remaining_budget -= len(excerpt)

    return result, normalize_text("\n".join(combined_parts))


def compress_project(project: dict) -> dict:
    body = project.get("正文内容", {})
    body_excerpt = build_body_excerpt(project)
    attachment_excerpt, attachment_text = build_attachment_excerpt(project.get("附件内容", []))

    contact_parts = []
    if body.get("联系人"):
        contact_parts.append(f"联系人:{body.get('联系人')}")
    if body.get("联系电话"):
        contact_parts.append(f"联系电话:{body.get('联系电话')}")
    if body.get("电子邮箱"):
        contact_parts.append(f"电子邮箱:{body.get('电子邮箱')}")

    full_text = normalize_text("\n".join([body_excerpt, attachment_text]))

    return {
        "项目名称": project.get("项目名称"),
        "项目编号": project.get("项目编号"),
        "项目状态": project.get("项目状态"),
        "项目时间": project.get("创建时间"),
        "公告类型": body.get("公告类型"),
        "发布单位": body.get("发布单位"),
        "采购类型": body.get("采购类型"),
        "开标时间": body.get("开标时间"),
        "联系方式": " ".join(contact_parts),
        "正文摘录": body_excerpt,
        "附件摘录": attachment_excerpt,
        "检测关键词": extract_keywords(full_text),
    }


def strip_json_fence(text: str) -> str:
    text = text.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    return text.strip()


def parse_model_response(text: str) -> dict:
    cleaned = strip_json_fence(text)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", cleaned, flags=re.S)
        if match:
            return json.loads(match.group(0))
        raise


def analyze_project(client: OpenAI, project: dict) -> dict:
    compressed_data = compress_project(project)
    user_prompt = (
        "以下为项目压缩后的结构化信息，请基于正文和附件内容进行招标情报分析，并严格输出 JSON：\n\n"
        f"{json.dumps(compressed_data, ensure_ascii=False, indent=2)}"
    )

    response = client.chat.completions.create(
        model="deepseek-chat",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.2,
        max_tokens=1800,
    )

    content = response.choices[0].message.content or "{}"
    return parse_model_response(content)


def load_projects(file_path: Path) -> list[dict]:
    data = json.loads(file_path.read_text(encoding="utf-8"))
    return data.get("数据", [])


def run_analysis(
    input_path: str | Path = INPUT_PATH,
    output_path: str | Path = OUTPUT_PATH,
    sleep_seconds: float = 1.0,
) -> dict:
    source = Path(input_path)
    target = Path(output_path)
    if not source.exists():
        raise FileNotFoundError(f"未找到输入文件：{source}")

    logger.info("步骤6开始：调用大模型分析 final.json 中的正文和附件内容")
    client = build_client()
    projects = load_projects(source)
    logger.info("步骤6进度：待分析项目 {} 个", len(projects))

    results = []
    for index, project in enumerate(projects, start=1):
        project_name = project.get("项目名称", "")
        logger.info("步骤6进度：正在分析项目 {} / {} - {}", index, len(projects), project_name)

        compressed_data = compress_project(project)

        item = {
            "项目名称": project.get("项目名称"),
            "项目编号": project.get("项目编号"),
            "项目状态": project.get("项目状态"),
            "项目时间": project.get("创建时间"),
            "url": project.get("url"),
            "联系方式": compressed_data.get("联系方式", ""),
        }

        try:
            item["情报分析"] = analyze_project(client, project)
            item["分析状态"] = "成功"
        except Exception as exc:
            logger.exception("步骤6异常：项目分析失败 - {}", project_name)
            item["分析状态"] = "失败"
            item["错误"] = str(exc)

        results.append(item)
        if index < len(projects) and sleep_seconds > 0:
            time.sleep(sleep_seconds)

    target.write_text(
        json.dumps(results, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    logger.info("步骤6完成：分析结果已写入 {}", target.resolve())

    success_count = sum(1 for item in results if item.get("分析状态") == "成功")
    return {
        "分析项目总数": len(results),
        "分析成功数": success_count,
        "分析失败数": len(results) - success_count,
        "分析结果文件": str(target.resolve()),
    }


def main() -> None:
    summary = run_analysis()
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
