import json
import sys
from pathlib import Path

from build_final_json import run_pipeline
from llm import run_analysis
from loguru import logger


LOG_PATH = Path("main.log")


def configure_logging() -> None:
    logger.remove()
    logger.add(
        sys.stderr,
        level="INFO",
        format="{time:YYYY-MM-DD HH:mm:ss} [{level}] {message}",
    )
    logger.add(
        LOG_PATH,
        level="INFO",
        format="{time:YYYY-MM-DD HH:mm:ss} [{level}] {message}",
        encoding="utf-8",
    )


def main() -> None:
    configure_logging()
    final_summary = run_pipeline()

    try:
        analysis_summary = run_analysis()
    except ValueError as exc:
        logger.warning("步骤6跳过：{}", exc)
        analysis_summary = {
            "分析项目总数": 0,
            "分析成功数": 0,
            "分析失败数": 0,
            "分析结果文件": "",
            "状态": "已跳过",
            "原因": str(exc),
        }

    summary = {
        "final_json": final_summary,
        "llm_analysis": analysis_summary,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
