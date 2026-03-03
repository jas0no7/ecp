from __future__ import annotations

import re


EXCLUDE_KEYWORDS = [
    "电网工程",
    "工程施工",
    "营销工程",
    "基建工程",
    "物资管理",
    "设备检测试验",
    "电网工程咨询",
    "广告宣传",
    "设备维保",
    "后勤服务",
    "车辆服务",
    "安全管理",
    "生产装备",
    "工程设计",
    "输变电工程",
    "可研设计",
    "房屋维修",
    "设备设施",
    "环境检测",
]

INCLUDE_TENDER_KEYWORDS = [
    "技术服务",
    "经济技术",
    "咨询服务",
    "运检及安监技术服务",
    "营销技术服务",
    "其他综合服务",
    "综合服务",
    "委托运行维护服务",
    "数字化服务",
    "营销业务服务",
    "信息系统服务",
    "系统运维",
    "信息系统开发",
    "科技项目",
    "数据服务",
    "数字化运维",
    "业务运营服务",
    "运维服务",
    "开发实施",
]

INCLUDE_SUBPROJECT_KEYWORDS = [
    "数据集成及处理",
    "数据挖掘",
    "数据建模",
    "数据算法",
    "数据分析报告",
    "数据报表",
    "数据可视化",
    "大屏",
    "排行榜单",
    "BI",
    "数据大屏",
    "驾驶舱",
    "数据治理",
    "开发实施",
    "研究",
    "线损",
    "数据采集",
    "智能问答",
    "智能问数",
    "政策大脑",
    "智能客服",
    "办公助手",
    "报告生成",
    "内容创作",
    "知识图谱",
    "管理创新",
    "管理咨询",
    "发展战略",
    "财务模型及预测",
    "组织设计",
    "人工智能",
    "AI",
]


def find_hits(text: str, keywords: list[str]) -> list[str]:
    source = text or ""
    hits: list[str] = []
    for keyword in keywords:
        if keyword in {"AI", "BI"}:
            pattern = rf"(?<![A-Za-z]){re.escape(keyword)}(?![A-Za-z])"
            if re.search(pattern, source, flags=re.IGNORECASE):
                hits.append(keyword)
            continue
        if keyword in source:
            hits.append(keyword)
    return hits


def evaluate_row_scope(row: dict) -> dict:
    bid_name = row.get("分标名称", "") or ""
    package_name = row.get("包名称", "") or ""
    subproject_name = row.get("子项目名称", "") or ""
    overview = row.get("项目概况", "") or ""

    exclude_hits = find_hits(bid_name, EXCLUDE_KEYWORDS)
    tender_hits = find_hits(" ".join([bid_name, package_name]), INCLUDE_TENDER_KEYWORDS)
    subproject_hits = find_hits(" ".join([subproject_name, overview]), INCLUDE_SUBPROJECT_KEYWORDS)

    matched_keywords = tender_hits + [kw for kw in subproject_hits if kw not in tender_hits]

    if exclude_hits:
        decision = "exclude"
    elif matched_keywords:
        decision = "include"
    else:
        decision = "ignore"

    return {
        "decision": decision,
        "exclude_hits": exclude_hits,
        "tender_hits": tender_hits,
        "subproject_hits": subproject_hits,
        "matched_keywords": matched_keywords,
    }
