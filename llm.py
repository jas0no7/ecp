# -*- coding: utf-8 -*-

import json
import os
import re
import time
from pathlib import Path
from typing import Any

from loguru import logger
from openai import OpenAI
from openpyxl import Workbook

from bidding_rules import evaluate_row_scope


INPUT_PATH = Path("final.json")
OUTPUT_JSON_PATH = Path("ecp招投标线索.json")
OUTPUT_XLSX_PATH = Path("ecp招投标线索.xlsx")
OUTPUT_SHEET_NAME = "Sheet1"
API_BASE_URL = "https://api.deepseek.com"
DEEPSEEK_API_KEY = "sk-78b0430b2fe342059afbf2dcd4adbb1e"
MAX_BODY_CHARS = 5000
MAX_ATTACHMENT_CHARS = 16000
MAX_ATTACHMENT_ITEM_CHARS = 2500

TARGET_COLUMNS = [
    "序号",
    "关键词",
    "包名称",
    "采购编号",
    "分标名称",
    "分标编号",
    "包号",
    "子项目名称",
    "采购申请号",
    "电压等级",
    "需求单位",
    "项目概况",
    "计划工期",
    "资质要求",
    "业绩要求",
    "人员要求",
]

SOURCE_HEADER_ALIASES = {
    "采购编号": ["采购编号", "项目编号", "招标编号"],
    "分标名称": ["分标名称", "分标名称(必填)"],
    "分标编号": ["分标编号"],
    "包号": ["包号", "分包", "包件号"],
    "包": ["包"],
    "号": ["号"],
    "子项目名称": ["子项目名称", "工程名称"],
    "项目名称": ["项目名称", "项目名称(合同签订名称)", "标包名称", "包名称", "标包"],
    "采购申请号": ["采购申请号", "采购申请编号", "申请号", "网省采购申请号"],
    "采购申请": ["采购申请(必填)", "采购申请"],
    "电压等级": ["电压等级"],
    "需求单位": ["需求单位", "需求单位名称", "项目单位", "建管单位"],
    "项目概况": ["项目概况", "工作内容", "项目内容", "研究内容", "监造内容"],
    "工程规模": ["工程规模"],
    "招标范围": ["招标范围"],
    "计划工期": ["计划工期", "服务工期", "工期要求"],
    "工期(日历天)": ["工期(日历天)"],
    "计划开工日期": ["计划开工日期", "计划开工时间", "开工日期"],
    "计划竣工日期": ["计划竣工日期", "计划竣工时间", "竣工日期"],
    "资质要求": ["资质要求", "资格要求", "专用资质要求", "专用资格要求"],
    "业绩要求": ["业绩要求"],
    "人员要求": ["人员要求"],
}

SYSTEM_PROMPT = """
你是国家电网招投标信息抽取助手。

任务：
从招标公告正文和附件摘录中，抽取符合以下规则的“分标/包/子项目”明细行，并输出固定字段数组：
1. 如果分标名称命中以下排除词，则不要输出该行：
电网工程、工程施工、营销工程、基建工程、物资管理、设备检测试验、电网工程咨询、广告宣传、设备维保、后勤服务、车辆服务、安全管理、生产装备、工程设计、输变电工程、可研设计、房屋维修、设备设施、环境检测
2. 如果分标名称、包名称命中以下任意词，则输出该行：
技术服务、经济技术、咨询服务、运检及安监技术服务、营销技术服务、其他综合服务、综合服务、委托运行维护服务、数字化服务、营销业务服务、信息系统服务、系统运维、信息系统开发、科技项目、数据服务、数字化运维、业务运营服务、运维服务、开发实施
3. 如果子项目名称、项目概况命中以下任意词，也输出该行：
数据集成及处理、数据挖掘、数据建模、数据算法、数据分析报告、数据报表、数据可视化、大屏、排行榜单、BI、数据大屏、驾驶舱、数据治理、开发实施、研究、线损、数据采集、智能问答、智能问数、政策大脑、智能客服、办公助手、报告生成、内容创作、知识图谱、管理创新、管理咨询、发展战略、财务模型及预测、组织设计、人工智能、AI

输出要求：
- 只输出合法 JSON 数组
- 每个元素是一个对象，字段固定为：
  包名称、采购编号、分标名称、分标编号、包号、子项目名称、采购申请号、电压等级、需求单位、项目概况、计划工期、资质要求、业绩要求、人员要求
- 无法确认的字段填空字符串
- 不要补充解释
- 如果没有符合规则的行，输出 []
"""

REFERENCE_PATTERN = re.compile(r"见招标公告补充说明\s*([0-9]+\.[0-9]+\.[0-9]+)")


def normalize_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x00", "")
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def normalize_header(text: str) -> str:
    value = normalize_text(text)
    value = re.sub(r"\s+", "", value)
    value = value.replace("（", "(").replace("）", ")")
    return value


def value_to_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return normalize_text(str(value))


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
                    text = value_to_text(child)
                    if text:
                        lines.append(f"{child_prefix}: {text}")
            return
        if isinstance(node, list):
            for index, child in enumerate(node, start=1):
                walk(child, f"{prefix}{index}. ")
            return

        text = value_to_text(node)
        if text:
            lines.append(f"{prefix}{text}".strip())

    walk(value)
    return normalize_text("\n".join(lines))


def get_api_key() -> str:
    return os.getenv("DEEPSEEK_API_KEY", "").strip() or DEEPSEEK_API_KEY.strip()


def build_client() -> OpenAI | None:
    api_key = get_api_key()
    if not api_key:
        return None
    return OpenAI(api_key=api_key, base_url=API_BASE_URL)


def map_header(header: str) -> str | None:
    normalized = normalize_header(header)
    for target, aliases in SOURCE_HEADER_ALIASES.items():
        for alias in aliases:
            if normalize_header(alias) == normalized:
                return target
    return None


def build_row_from_table(
    project: dict,
    header_map: dict[int, str],
    row_values: list[Any],
) -> dict:
    item = {column: "" for column in TARGET_COLUMNS}
    raw: dict[str, str] = {}
    for index, target in header_map.items():
        if index < len(row_values):
            raw[target] = value_to_text(row_values[index])

    item["采购编号"] = raw.get("采购编号") or value_to_text(project.get("项目编号", ""))
    item["分标名称"] = raw.get("分标名称", "")
    item["分标编号"] = raw.get("分标编号", "")
    item["包号"] = raw.get("包号", "")
    if not item["包号"] and (raw.get("包") or raw.get("号")):
        package_prefix = raw.get("包", "")
        package_suffix = raw.get("号", "")
        if package_prefix.startswith("包"):
            item["包号"] = package_prefix
        else:
            item["包号"] = f"{package_prefix}{package_suffix}"
    item["子项目名称"] = raw.get("子项目名称") or raw.get("项目名称", "")
    item["包名称"] = raw.get("项目名称") or raw.get("子项目名称") or value_to_text(project.get("项目名称", ""))
    item["采购申请号"] = raw.get("采购申请号") or raw.get("采购申请", "")
    item["电压等级"] = raw.get("电压等级", "")
    item["需求单位"] = raw.get("需求单位", "")

    overview_parts = [raw.get("项目概况", ""), raw.get("工程规模", ""), raw.get("招标范围", "")]
    item["项目概况"] = next((part for part in overview_parts if part), "")

    if raw.get("计划工期"):
        item["计划工期"] = raw["计划工期"]
    elif raw.get("工期(日历天)"):
        item["计划工期"] = raw["工期(日历天)"]
    elif raw.get("计划开工日期") or raw.get("计划竣工日期"):
        item["计划工期"] = "，".join(part for part in [raw.get("计划开工日期", ""), raw.get("计划竣工日期", "")] if part)

    item["资质要求"] = raw.get("资质要求", "")
    item["业绩要求"] = raw.get("业绩要求", "")
    item["人员要求"] = raw.get("人员要求", "")
    return item


def build_reference_sections(project: dict) -> dict[str, str]:
    texts = []
    for attachment in project.get("附件内容", []):
        filename = attachment.get("文件名", "")
        content = attachment.get("内容", {})
        text = value_to_text(content.get("文本", ""))
        if not text:
            continue
        if "补充说明" in filename or "变更招标公告" in filename:
            texts.append(text)

    combined = "\n".join(texts)
    if not combined:
        return {}

    matches = list(re.finditer(r"(?m)^([0-9]+\.[0-9]+\.[0-9]+)\s*", combined))
    sections: dict[str, str] = {}
    for index, match in enumerate(matches):
        code = match.group(1)
        start = match.start()
        end = matches[index + 1].start() if index + 1 < len(matches) else len(combined)
        sections[code] = normalize_text(combined[start:end])
    return sections


def extract_section_113(section_text: str, row: dict) -> dict[str, str]:
    lines = [line.strip() for line in section_text.splitlines() if line.strip()]
    blocks = []
    index = 0
    while index < len(lines):
        if lines[index] != "电网工程勘察设计":
            index += 1
            continue
        if index + 4 >= len(lines):
            break
        blocks.append(
            {
                "采购内容": lines[index + 1],
                "资质要求": lines[index + 2],
                "业绩要求": lines[index + 3],
                "人员要求": lines[index + 4],
            }
        )
        index += 5

    context = " ".join(
        [
            row.get("包名称", ""),
            row.get("子项目名称", ""),
            row.get("项目概况", ""),
            row.get("电压等级", ""),
        ]
    )

    for block in blocks:
        content = block["采购内容"]
        if "配网" in context and "配网" in content:
            return block
        if ("330" in context or "500" in context or "750" in context) and "330千伏及以上" in content:
            return block

    return blocks[0] if blocks else {}


def extract_section_114(section_text: str, row: dict) -> dict[str, str]:
    lines = [line.strip() for line in section_text.splitlines() if line.strip()]
    blocks = []
    index = 0
    while index < len(lines):
        if lines[index] != "输变电工程可研设计一体化":
            index += 1
            continue

        if index + 2 >= len(lines):
            break

        purchase_content = lines[index + 1]
        qualification = lines[index + 2]
        cursor = index + 3
        performance_parts = []
        personnel_parts = []
        in_personnel = False

        while cursor < len(lines) and lines[cursor] != "输变电工程可研设计一体化":
            line = lines[cursor]
            if line.startswith("设总具有"):
                in_personnel = True
            if in_personnel:
                personnel_parts.append(line)
            else:
                performance_parts.append(line)
            cursor += 1

        blocks.append(
            {
                "采购内容": purchase_content,
                "资质要求": qualification,
                "业绩要求": normalize_text("\n".join(performance_parts)),
                "人员要求": normalize_text("\n".join(personnel_parts)),
            }
        )
        index = cursor

    context = " ".join(
        [
            row.get("包名称", ""),
            row.get("子项目名称", ""),
            row.get("项目概况", ""),
            row.get("电压等级", ""),
        ]
    )

    preferred_voltage = None
    if any(token in context for token in ("750", "500")):
        preferred_voltage = "750、500kV"
    elif any(token in context for token in ("330", "220")):
        preferred_voltage = "330、220kV"
    elif any(token in context for token in ("110", "35")):
        preferred_voltage = "110、35kV"

    for block in blocks:
        content = block["采购内容"]
        if preferred_voltage and preferred_voltage in content:
            if "勘察" in context and "含勘察" in content:
                return block
            return block

    return blocks[0] if blocks else {}


def resolve_reference_fields(project: dict, row: dict, reference_sections: dict[str, str]) -> dict:
    resolved = dict(row)
    field_names = ("资质要求", "业绩要求", "人员要求")
    matches = []
    for field in field_names:
        value = resolved.get(field, "")
        match = REFERENCE_PATTERN.search(value or "")
        if match:
            matches.append(match.group(1))

    if not matches:
        return resolved

    code = matches[0]
    section_text = reference_sections.get(code, "")
    if not section_text:
        return resolved

    if code == "1.1.3":
        block = extract_section_113(section_text, resolved)
    elif code == "1.1.4":
        block = extract_section_114(section_text, resolved)
    else:
        block = {}

    for field in field_names:
        current = resolved.get(field, "")
        if REFERENCE_PATTERN.search(current or ""):
            resolved[field] = block.get(field, section_text) or section_text
    return resolved


def extract_rows_from_sheet(project: dict, rows: list[list[Any]]) -> list[dict]:
    if not rows:
        return []

    header_map: dict[int, str] = {}
    for index, header in enumerate(rows[0]):
        target = map_header(value_to_text(header))
        if target:
            header_map[index] = target

    if not header_map:
        return []

    extracted = []
    for row in rows[1:]:
        values = [value_to_text(cell) for cell in row]
        if not any(values):
            continue
        item = build_row_from_table(project, header_map, values)
        if item["分标名称"] or item["子项目名称"] or item["包名称"]:
            extracted.append(item)
    return extracted


def extract_structured_rows(project: dict) -> list[dict]:
    rows: list[dict] = []
    reference_sections = build_reference_sections(project)
    for attachment in project.get("附件内容", []):
        content = attachment.get("内容", {})
        for sheet in content.get("工作表", []):
            for row in extract_rows_from_sheet(project, sheet.get("行", [])):
                rows.append(resolve_reference_fields(project, row, reference_sections))
    return rows


def build_body_excerpt(project: dict) -> str:
    body = project.get("正文内容", {})
    return truncate_text(flatten_content(body), MAX_BODY_CHARS)


def build_attachment_excerpt(attachments: list[dict]) -> str:
    remaining_budget = MAX_ATTACHMENT_CHARS
    parts = []
    for attachment in attachments:
        if remaining_budget <= 0:
            break
        content_text = flatten_content(attachment.get("内容", {}))
        if not content_text:
            continue
        excerpt = truncate_text(content_text, min(MAX_ATTACHMENT_ITEM_CHARS, remaining_budget))
        parts.append(
            normalize_text(
                "\n".join(
                    [
                        f"文件名: {attachment.get('文件名', '')}",
                        excerpt,
                    ]
                )
            )
        )
        remaining_budget -= len(excerpt)
    return normalize_text("\n\n".join(parts))


def compress_project_for_llm(project: dict) -> dict:
    body = project.get("正文内容", {})
    return {
        "项目名称": project.get("项目名称", ""),
        "采购编号": project.get("项目编号", ""),
        "项目状态": project.get("项目状态", ""),
        "项目时间": project.get("创建时间", ""),
        "正文摘要": build_body_excerpt(project),
        "附件摘要": build_attachment_excerpt(project.get("附件内容", [])),
        "联系人": value_to_text(body.get("联系人", "")),
        "联系电话": value_to_text(body.get("联系电话", "")),
    }


def strip_json_fence(text: str) -> str:
    text = text.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    return text.strip()


def parse_model_response(text: str) -> list[dict]:
    cleaned = strip_json_fence(text)
    data = json.loads(cleaned)
    if isinstance(data, list):
        return data
    raise ValueError("模型输出不是 JSON 数组")


def extract_rows_with_llm(client: OpenAI | None, project: dict) -> list[dict]:
    if client is None:
        return []

    prompt_data = compress_project_for_llm(project)
    response = client.chat.completions.create(
        model="deepseek-chat",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {
                "role": "user",
                "content": "请从以下内容中抽取符合规则的分标/包明细，输出 JSON 数组：\n\n"
                + json.dumps(prompt_data, ensure_ascii=False, indent=2),
            },
        ],
        temperature=0.1,
        max_tokens=3000,
    )

    items = parse_model_response(response.choices[0].message.content or "[]")
    rows = []
    for item in items:
        row = {column: "" for column in TARGET_COLUMNS}
        for column in TARGET_COLUMNS:
            if column == "序号":
                continue
            row[column] = value_to_text(item.get(column, ""))
        if not row["采购编号"]:
            row["采购编号"] = value_to_text(project.get("项目编号", ""))
        rows.append(row)
    return rows


def finalize_filtered_rows(rows: list[dict]) -> list[dict]:
    filtered: list[dict] = []
    seen: set[tuple[str, ...]] = set()

    for row in rows:
        scope = evaluate_row_scope(row)
        if scope["decision"] != "include":
            continue

        normalized = {column: value_to_text(row.get(column, "")) for column in TARGET_COLUMNS}
        normalized["关键词"] = "、".join(scope["matched_keywords"])

        dedupe_key = (
            normalized["采购编号"],
            normalized["分标编号"],
            normalized["包号"],
            normalized["采购申请号"],
            normalized["包名称"],
            normalized["子项目名称"],
        )
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        filtered.append(normalized)

    for index, row in enumerate(filtered, start=1):
        row["序号"] = str(index)

    return filtered


def export_xlsx(rows: list[dict], output_path: Path) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = OUTPUT_SHEET_NAME
    worksheet.append(TARGET_COLUMNS)
    for row in rows:
        worksheet.append([row.get(column, "") for column in TARGET_COLUMNS])
    workbook.save(output_path)


def load_projects(file_path: Path) -> list[dict]:
    data = json.loads(file_path.read_text(encoding="utf-8"))
    return data.get("数据", [])


def run_analysis(
    input_path: str | Path = INPUT_PATH,
    output_json_path: str | Path = OUTPUT_JSON_PATH,
    output_xlsx_path: str | Path = OUTPUT_XLSX_PATH,
    sleep_seconds: float = 0.5,
) -> dict:
    source = Path(input_path)
    json_target = Path(output_json_path)
    xlsx_target = Path(output_xlsx_path)
    if not source.exists():
        raise FileNotFoundError(f"未找到输入文件：{source}")

    projects = load_projects(source)
    client = build_client()
    structured_total = 0
    llm_total = 0
    all_rows: list[dict] = []

    logger.info("步骤6开始：按分标/包级别抽取并过滤命中规则的记录")
    logger.info("步骤6进度：待处理项目 {} 个", len(projects))

    for index, project in enumerate(projects, start=1):
        logger.info("步骤6进度：正在处理项目 {} / {} - {}", index, len(projects), project.get("项目名称", ""))
        rows = extract_structured_rows(project)
        structured_total += len(rows)

        if not rows:
            llm_rows = extract_rows_with_llm(client, project)
            llm_total += len(llm_rows)
            rows = llm_rows

        for row in rows:
            if not row.get("采购编号"):
                row["采购编号"] = value_to_text(project.get("项目编号", ""))
        all_rows.extend(rows)

        if index < len(projects) and sleep_seconds > 0:
            time.sleep(sleep_seconds)

    filtered_rows = finalize_filtered_rows(all_rows)

    json_target.write_text(json.dumps(filtered_rows, ensure_ascii=False, indent=2), encoding="utf-8")
    export_xlsx(filtered_rows, xlsx_target)

    logger.info("步骤6完成：结构化候选行 {} 条，LLM补抽取 {} 条，最终命中 {} 条", structured_total, llm_total, len(filtered_rows))
    logger.info("步骤6完成：JSON 已写入 {}", json_target.resolve())
    logger.info("步骤6完成：XLSX 已写入 {}", xlsx_target.resolve())

    return {
        "项目总数": len(projects),
        "结构化候选行数": structured_total,
        "LLM补抽取行数": llm_total,
        "最终命中行数": len(filtered_rows),
        "输出JSON文件": str(json_target.resolve()),
        "输出XLSX文件": str(xlsx_target.resolve()),
    }


def main() -> None:
    print(json.dumps(run_analysis(), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
