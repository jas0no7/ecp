import csv
import json
import os
import re
import shutil
import stat
import time
import zipfile
import zlib
from pathlib import Path
from xml.etree import ElementTree as ET

import pythoncom
import requests
import win32com.client
from loguru import logger
from openpyxl import load_workbook

from ecp import (
    DOWNLOAD_DIR,
    build_error_result,
    build_notice_download_dir,
    build_session,
    fetch_note_page,
    transform_note,
)
from extract_downloads import collect_zip_files, extract_rar_file, extract_zip_file, is_rar_file


FINAL_JSON_PATH = Path("final.json")
TARGET_EXTENSIONS = {
    ".csv",
    ".doc",
    ".docx",
    ".pdf",
    ".ppt",
    ".pptx",
    ".txt",
    ".xls",
    ".xlsx",
}
WORD_NAMESPACE = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
DRAWING_NAMESPACE = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def normalize_text(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x00", "")
    lines = [line.strip() for line in text.split("\n")]
    compact = "\n".join(line for line in lines if line)
    return compact.strip()


def value_to_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def handle_remove_error(func, path, exc_info) -> None:
    try:
        os.chmod(path, stat.S_IWRITE)
        func(path)
    except OSError:
        raise exc_info[1]


def remove_tree(path: Path) -> None:
    if not path.exists():
        return

    last_error = None
    for _ in range(3):
        try:
            shutil.rmtree(path, onerror=handle_remove_error)
            return
        except OSError as exc:
            last_error = exc
            time.sleep(1)

    if last_error is not None:
        raise last_error


def trim_row(values: list[str]) -> list[str]:
    trimmed = list(values)
    while trimmed and trimmed[-1] == "":
        trimmed.pop()
    return trimmed


def read_text_file(path: Path) -> str:
    for encoding in ("utf-8", "utf-8-sig", "gbk", "utf-16", "latin1"):
        try:
            return normalize_text(path.read_text(encoding=encoding))
        except UnicodeDecodeError:
            continue
    return normalize_text(path.read_text(encoding="latin1", errors="ignore"))


def extract_csv_content(path: Path) -> dict:
    raw_text = read_text_file(path)
    rows = []
    for line in raw_text.splitlines():
        parsed = next(csv.reader([line]))
        row = trim_row([cell.strip() for cell in parsed])
        if row:
            rows.append(row)
    return {"行": rows}


def extract_docx_content(path: Path) -> str:
    paragraphs = []
    with zipfile.ZipFile(path) as archive:
        for name in sorted(archive.namelist()):
            if not name.startswith("word/") or not name.endswith(".xml"):
                continue
            if Path(name).name not in {
                "document.xml",
                "footnotes.xml",
                "endnotes.xml",
                "header1.xml",
                "header2.xml",
                "header3.xml",
                "footer1.xml",
                "footer2.xml",
                "footer3.xml",
            }:
                continue

            root = ET.fromstring(archive.read(name))
            for paragraph in root.iter(WORD_NAMESPACE + "p"):
                parts = []
                for node in paragraph.iter():
                    if node.tag == WORD_NAMESPACE + "t" and node.text:
                        parts.append(node.text)
                    elif node.tag == WORD_NAMESPACE + "tab":
                        parts.append("\t")
                    elif node.tag in {WORD_NAMESPACE + "br", WORD_NAMESPACE + "cr"}:
                        parts.append("\n")

                text = normalize_text("".join(parts))
                if text:
                    paragraphs.append(text)

    return normalize_text("\n".join(paragraphs))


def extract_pptx_content(path: Path) -> dict:
    slides = []
    with zipfile.ZipFile(path) as archive:
        slide_names = sorted(
            name
            for name in archive.namelist()
            if name.startswith("ppt/slides/slide") and name.endswith(".xml")
        )
        for index, name in enumerate(slide_names, start=1):
            root = ET.fromstring(archive.read(name))
            texts = [
                node.text.strip()
                for node in root.iter(DRAWING_NAMESPACE + "t")
                if node.text and node.text.strip()
            ]
            if texts:
                slides.append({"页码": index, "文本": "\n".join(texts)})
    return {"幻灯片": slides}


def extract_xlsx_content(path: Path) -> dict:
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheets = []
    try:
        for worksheet in workbook.worksheets:
            rows = []
            for row in worksheet.iter_rows(values_only=True):
                values = trim_row([value_to_text(value) for value in row])
                if values:
                    rows.append(values)
            if rows:
                sheets.append({"名称": worksheet.title, "行": rows})
    finally:
        workbook.close()
    return {"工作表": sheets}


def decode_bytes_text(data: bytes) -> str:
    if data.startswith(b"\xfe\xff"):
        return data[2:].decode("utf-16-be", errors="ignore")
    if data.startswith(b"\xff\xfe"):
        return data[2:].decode("utf-16-le", errors="ignore")

    for encoding in ("utf-8", "gbk", "latin1"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("latin1", errors="ignore")


def extract_binary_strings(path: Path) -> str:
    data = path.read_bytes()
    parts = []

    wide_matches = re.findall(rb"(?:[\x20-\x7e\x80-\xff]\x00){4,}", data)
    for chunk in wide_matches:
        text = normalize_text(chunk.decode("utf-16-le", errors="ignore"))
        if len(text) >= 4:
            parts.append(text)

    byte_matches = re.findall(rb"[\x20-\x7e\x80-\xff]{4,}", data)
    for chunk in byte_matches:
        text = normalize_text(decode_bytes_text(chunk))
        if len(text) >= 4:
            parts.append(text)

    deduped = []
    seen = set()
    for item in parts:
        if item in seen:
            continue
        seen.add(item)
        deduped.append(item)

    return normalize_text("\n".join(deduped))


def decode_pdf_literal(data: bytes) -> str:
    output = bytearray()
    index = 0
    escape_map = {
        ord(b"n"): b"\n",
        ord(b"r"): b"\r",
        ord(b"t"): b"\t",
        ord(b"b"): b"\b",
        ord(b"f"): b"\f",
        ord(b"("): b"(",
        ord(b")"): b")",
        ord(b"\\"): b"\\",
    }

    while index < len(data):
        current = data[index]
        if current != 92:
            output.append(current)
            index += 1
            continue

        index += 1
        if index >= len(data):
            break

        current = data[index]
        if current in escape_map:
            output.extend(escape_map[current])
            index += 1
            continue
        if current in b"01234567":
            octal = bytes([current])
            index += 1
            for _ in range(2):
                if index >= len(data) or data[index] not in b"01234567":
                    break
                octal += bytes([data[index]])
                index += 1
            output.append(int(octal, 8))
            continue
        if current in b"\r\n":
            while index < len(data) and data[index] in b"\r\n":
                index += 1
            continue

        output.append(current)
        index += 1

    return normalize_text(decode_bytes_text(bytes(output)))


def extract_pdf_strings(stream: bytes) -> list[str]:
    strings = []
    index = 0
    length = len(stream)

    while index < length:
        current = stream[index]
        if current == 40:
            depth = 1
            index += 1
            start = index
            buffer = bytearray()
            while index < length and depth > 0:
                value = stream[index]
                if value == 92 and index + 1 < length:
                    buffer.append(value)
                    index += 1
                    buffer.append(stream[index])
                    index += 1
                    continue
                if value == 40:
                    depth += 1
                    buffer.append(value)
                    index += 1
                    continue
                if value == 41:
                    depth -= 1
                    if depth == 0:
                        index += 1
                        break
                    buffer.append(value)
                    index += 1
                    continue
                buffer.append(value)
                index += 1
            text = decode_pdf_literal(bytes(buffer))
            if len(text) >= 2:
                strings.append(text)
            continue

        if current == 60 and index + 1 < length and stream[index + 1] != 60:
            end_index = stream.find(b">", index + 1)
            if end_index != -1:
                hex_data = re.sub(rb"\s+", b"", stream[index + 1 : end_index])
                if len(hex_data) % 2 == 1:
                    hex_data += b"0"
                try:
                    text = normalize_text(decode_bytes_text(bytes.fromhex(hex_data.decode("ascii"))))
                except ValueError:
                    text = ""
                if len(text) >= 2:
                    strings.append(text)
                index = end_index + 1
                continue

        index += 1

    return strings


def extract_pdf_content(path: Path) -> str:
    data = path.read_bytes()
    texts = []
    streams = re.findall(rb"stream\r?\n(.*?)\r?\nendstream", data, re.S)
    for stream in streams:
        candidates = [stream]
        try:
            candidates.insert(0, zlib.decompress(stream))
        except zlib.error:
            pass

        for candidate in candidates:
            texts.extend(extract_pdf_strings(candidate))

    if not texts:
        return extract_binary_strings(path)
    return normalize_text("\n".join(texts))


class OfficeExtractor:
    def __init__(self) -> None:
        pythoncom.CoInitialize()
        self.word = None
        self.excel = None
        self.powerpoint = None

    def get_word(self):
        if self.word is None:
            self.word = win32com.client.DispatchEx("Word.Application")
            self.word.Visible = False
            self.word.DisplayAlerts = 0
        return self.word

    def get_excel(self):
        if self.excel is None:
            self.excel = win32com.client.DispatchEx("Excel.Application")
            self.excel.Visible = False
            self.excel.DisplayAlerts = False
        return self.excel

    def get_powerpoint(self):
        if self.powerpoint is None:
            self.powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
        return self.powerpoint

    def extract_word_text(self, path: Path) -> str:
        document = None
        word = self.get_word()
        try:
            document = word.Documents.Open(
                FileName=str(path.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
                OpenAndRepair=True,
                NoEncodingDialog=True,
            )
            return normalize_text(document.Content.Text)
        finally:
            if document is not None:
                document.Close(False)

    def extract_excel_data(self, path: Path) -> dict:
        workbook = None
        excel = self.get_excel()
        try:
            workbook = excel.Workbooks.Open(str(path.resolve()), ReadOnly=True)
            sheets = []
            for worksheet in workbook.Worksheets:
                values = worksheet.UsedRange.Value
                rows = []
                if values is None:
                    continue
                if not isinstance(values, tuple):
                    values = ((values,),)
                elif values and not isinstance(values[0], tuple):
                    values = (values,)

                for row in values:
                    items = trim_row([value_to_text(value) for value in row])
                    if items:
                        rows.append(items)
                if rows:
                    sheets.append({"名称": worksheet.Name, "行": rows})
            return {"工作表": sheets}
        finally:
            if workbook is not None:
                workbook.Close(False)

    def extract_powerpoint_text(self, path: Path) -> dict:
        presentation = None
        app = self.get_powerpoint()
        try:
            presentation = app.Presentations.Open(str(path.resolve()), WithWindow=False)
            slides = []
            for slide in presentation.Slides:
                parts = []
                for shape in slide.Shapes:
                    try:
                        if shape.HasTextFrame and shape.TextFrame.HasText:
                            parts.append(shape.TextFrame.TextRange.Text)
                    except Exception:
                        continue
                text = normalize_text("\n".join(parts))
                if text:
                    slides.append({"页码": int(slide.SlideIndex), "文本": text})
            return {"幻灯片": slides}
        finally:
            if presentation is not None:
                presentation.Close()

    def close(self) -> None:
        for app in (self.word, self.excel, self.powerpoint):
            if app is None:
                continue
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def extract_attachment_content(path: Path, office: OfficeExtractor) -> dict:
    suffix = path.suffix.lower()
    if suffix == ".txt":
        return {"文本": read_text_file(path)}
    if suffix == ".csv":
        return extract_csv_content(path)
    if suffix == ".docx":
        return {"文本": extract_docx_content(path)}
    if suffix == ".doc":
        try:
            return {"文本": office.extract_word_text(path)}
        except Exception:
            return {"文本": extract_binary_strings(path)}
    if suffix == ".xlsx":
        try:
            return extract_xlsx_content(path)
        except Exception:
            return office.extract_excel_data(path)
    if suffix == ".xls":
        try:
            return office.extract_excel_data(path)
        except Exception:
            return {"文本": extract_binary_strings(path)}
    if suffix == ".pdf":
        text = extract_pdf_content(path)
        if len(text) < 20:
            try:
                text = office.extract_word_text(path)
            except Exception:
                pass
        return {"文本": text}
    if suffix == ".pptx":
        try:
            return extract_pptx_content(path)
        except Exception:
            return office.extract_powerpoint_text(path)
    if suffix == ".ppt":
        try:
            return office.extract_powerpoint_text(path)
        except Exception:
            return {"文本": extract_binary_strings(path)}
    raise ValueError(f"Unsupported attachment type: {suffix}")


def extract_download_archives() -> list[dict]:
    errors = []
    archive_count = 0
    while True:
        archive_paths = collect_zip_files(DOWNLOAD_DIR)
        if not archive_paths:
            break

        for archive_path in archive_paths:
            try:
                extract_zip_file(archive_path)
                archive_count += 1
            except zipfile.BadZipFile as exc:
                if is_rar_file(archive_path):
                    try:
                        extract_rar_file(archive_path)
                        archive_count += 1
                    except Exception as rar_exc:
                        errors.append(
                            {
                                "path": str(archive_path.resolve()),
                                "error": f"RAR extraction failed: {rar_exc}",
                            }
                        )
                        archive_path.unlink(missing_ok=True)
                    continue
                errors.append({"path": str(archive_path.resolve()), "error": str(exc)})
                archive_path.unlink(missing_ok=True)
    logger.info("步骤2完成：已处理压缩包 {} 个，异常 {} 个", archive_count, len(errors))
    return errors


def build_project_record(
    base_record: dict,
    notice_dir: Path,
    office: OfficeExtractor,
) -> dict:
    attachments = []
    if notice_dir.exists():
        for path in sorted(notice_dir.rglob("*")):
            if not path.is_file() or path.suffix.lower() not in TARGET_EXTENSIONS:
                continue

            item = {
                "文件名": path.name,
                "文件类型": path.suffix.lower(),
                "相对路径": str(path.relative_to(notice_dir)),
            }
            try:
                item["提取状态"] = "成功"
                item["内容"] = extract_attachment_content(path, office)
            except Exception as exc:
                item["提取状态"] = "失败"
                item["错误"] = str(exc)
            attachments.append(item)

    result = {
        "项目名称": base_record.get("项目名称", ""),
        "项目编号": base_record.get("项目编号", ""),
        "创建时间": base_record.get("创建时间", ""),
        "项目状态": base_record.get("项目状态", ""),
        "url": base_record.get("url", ""),
        "正文内容": base_record.get("文章内容", {}),
        "附件内容": attachments,
    }
    if base_record.get("错误"):
        result["错误"] = base_record["错误"]
    return result


def download_all_records(page_size: int = 20) -> list[dict]:
    logger.info("步骤1开始：下载当前列表页的正文和附件，page_size={}", page_size)
    if DOWNLOAD_DIR.exists():
        remove_tree(DOWNLOAD_DIR)
    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

    session = build_session()
    notes, _ = fetch_note_page(session, 1, page_size=page_size)
    logger.info("步骤1进度：当前列表页共 {} 个项目", len(notes))
    records = []
    for note in notes:
        notice_dir = build_notice_download_dir(note)
        try:
            record = transform_note(session, note)
        except requests.RequestException as exc:
            record = build_error_result(note, str(exc))
        record["_download_dir"] = str(notice_dir.resolve())
        records.append(record)
        logger.info(
            "步骤1进度：已下载项目 {} / {} - {}",
            len(records),
            len(notes),
            note.get("title", ""),
        )
    logger.info("步骤1完成：已下载项目 {} 个", len(records))
    return records


def run_pipeline() -> dict:
    logger.info("流水线启动")
    base_records = download_all_records(page_size=20)

    logger.info("步骤2开始：解压所有 zip 并提取附件文件")
    archive_errors = extract_download_archives()

    logger.info("步骤3开始：抽取附件文档内容并组装为 JSON 数据")
    office = OfficeExtractor()
    try:
        projects = []
        for index, record in enumerate(base_records, start=1):
            projects.append(build_project_record(record, Path(record["_download_dir"]), office))
            logger.info(
                "步骤3进度：已提取项目 {} / {} - {}",
                index,
                len(base_records),
                record.get("项目名称", ""),
            )
    finally:
        office.close()
    logger.info("步骤3完成：已提取并整理项目 {} 个", len(projects))

    logger.info("步骤4开始：合并原正文内容与附件内容到 final.json")
    result = {
        "项目总数": len(projects),
        "压缩包处理错误": archive_errors,
        "数据": projects,
    }

    FINAL_JSON_PATH.write_text(
        json.dumps(result, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    logger.info("步骤4完成：final.json 已写入 {}", FINAL_JSON_PATH.resolve())

    logger.info("步骤5开始：删除下载目录中的附件和压缩包")
    if DOWNLOAD_DIR.exists():
        remove_tree(DOWNLOAD_DIR)
    logger.info("步骤5完成：已清理 downloads 目录，仅保留 final.json")
    logger.info("流水线结束")

    return {
        "项目总数": len(projects),
        "压缩包处理错误数": len(archive_errors),
        "输出文件": str(FINAL_JSON_PATH.resolve()),
    }


def build_final_json() -> dict:
    return run_pipeline()


def main() -> None:
    summary = run_pipeline()
    print(json.dumps(summary, ensure_ascii=True, indent=2))


if __name__ == "__main__":
    main()
