import json
import re
import shutil
import subprocess
import zipfile
from pathlib import Path


ROOT_DIR = Path("downloads")
TARGET_EXTENSIONS = {
    ".doc",
    ".docx",
    ".pdf",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".txt",
    ".csv",
}


INVALID_FILENAME_CHARS = '<>:"/\\|?*'
RAR_SIGNATURE = "526172211a070100"
ZIP_FLAG_ENCRYPTED = getattr(zipfile, "_MASK_ENCRYPTED", 0x1)
ZIP_FLAG_COMPRESSED_PATCH = getattr(zipfile, "_MASK_COMPRESSED_PATCH", 0x20)
ZIP_FLAG_STRONG_ENCRYPTION = getattr(zipfile, "_MASK_STRONG_ENCRYPTION", 0x40)
RAR_FORMAT_PATTERN = re.compile(r"^\s*[A-Z ]+\s+Rar\s+", re.MULTILINE)
RAR_EXTRACTOR_CACHE: tuple[str, str] | tuple[None, None] | None = None


def decode_member_name(info: zipfile.ZipInfo) -> str:
    if info.flag_bits & 0x800:
        return info.filename

    try:
        return info.filename.encode("cp437").decode("gbk")
    except UnicodeError:
        return info.filename


def sanitize_filename(name: str) -> str:
    cleaned = "".join("_" if char in INVALID_FILENAME_CHARS else char for char in name)
    cleaned = cleaned.strip().rstrip(".")
    return cleaned or "unnamed"


def unique_destination_path(target_dir: Path, filename: str) -> Path:
    destination = target_dir / filename
    if not destination.exists():
        return destination

    stem = destination.stem
    suffix = destination.suffix
    counter = 1
    while True:
        candidate = target_dir / f"{stem}_{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def open_zip_member_loose(archive: zipfile.ZipFile, info: zipfile.ZipInfo):
    archive._fileRefCnt += 1
    shared = zipfile._SharedFile(
        archive.fp,
        info.header_offset,
        archive._fpclose,
        archive._lock,
        lambda: archive._writing,
    )

    try:
        header = shared.read(zipfile.sizeFileHeader)
        if len(header) != zipfile.sizeFileHeader:
            raise zipfile.BadZipFile("Truncated file header")

        header = zipfile.struct.unpack(zipfile.structFileHeader, header)
        if header[zipfile._FH_SIGNATURE] != zipfile.stringFileHeader:
            raise zipfile.BadZipFile("Bad magic number for file header")

        shared.read(header[zipfile._FH_FILENAME_LENGTH])
        if header[zipfile._FH_EXTRA_FIELD_LENGTH]:
            shared.seek(header[zipfile._FH_EXTRA_FIELD_LENGTH], 1)

        if info.flag_bits & ZIP_FLAG_COMPRESSED_PATCH:
            raise NotImplementedError("compressed patched data")
        if info.flag_bits & ZIP_FLAG_STRONG_ENCRYPTION:
            raise NotImplementedError("strong encryption")

        end_offset = getattr(info, "_end_offset", None)
        if end_offset is not None and shared.tell() + info.compress_size > end_offset:
            raise zipfile.BadZipFile(
                f"Overlapped entries: {info.orig_filename!r} (possible zip bomb)"
            )

        if info.flag_bits & ZIP_FLAG_ENCRYPTED:
            pwd = archive.pwd
            if not pwd:
                raise RuntimeError(
                    f"File {info.orig_filename!r} is encrypted, password required"
                )
        else:
            pwd = None

        return zipfile.ZipExtFile(shared, "r", info, pwd, True)
    except Exception:
        shared.close()
        raise


def open_zip_member(archive: zipfile.ZipFile, info: zipfile.ZipInfo):
    try:
        return archive.open(info)
    except zipfile.BadZipFile as exc:
        if "File name in directory" not in str(exc):
            raise
        return open_zip_member_loose(archive, info)


def extract_zip_file(zip_path: Path) -> list[Path]:
    target_dir = zip_path.with_suffix("")
    extracted_files: list[Path] = []

    with zipfile.ZipFile(zip_path) as archive:
        for info in archive.infolist():
            member_name = decode_member_name(info).replace("\\", "/")
            if info.is_dir() or member_name.endswith("/"):
                continue

            filename = sanitize_filename(Path(member_name).name)
            destination = unique_destination_path(target_dir, filename)
            destination.parent.mkdir(parents=True, exist_ok=True)
            with open_zip_member(archive, info) as source, destination.open("wb") as output:
                shutil.copyfileobj(source, output)
            extracted_files.append(destination)

    zip_path.unlink()
    return extracted_files


def read_file_signature(path: Path, size: int = 32) -> str:
    with path.open("rb") as handle:
        return handle.read(size).hex()


def is_rar_file(path: Path) -> bool:
    return read_file_signature(path, size=8).startswith(RAR_SIGNATURE)


def command_supports_rar(executable: str) -> bool:
    try:
        result = subprocess.run(
            [executable, "i"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            check=False,
        )
    except OSError:
        return False

    return bool(RAR_FORMAT_PATTERN.search(result.stdout))


def find_rar_extractor() -> tuple[str, str] | tuple[None, None]:
    global RAR_EXTRACTOR_CACHE
    if RAR_EXTRACTOR_CACHE is not None:
        return RAR_EXTRACTOR_CACHE

    for command in ("unrar", "rar"):
        executable = shutil.which(command)
        if executable:
            RAR_EXTRACTOR_CACHE = executable, "unrar"
            return RAR_EXTRACTOR_CACHE

    for command in ("7za", "7z"):
        executable = shutil.which(command)
        if executable and command_supports_rar(executable):
            RAR_EXTRACTOR_CACHE = executable, "7z"
            return RAR_EXTRACTOR_CACHE

    RAR_EXTRACTOR_CACHE = (None, None)
    return RAR_EXTRACTOR_CACHE


def extract_rar_file(archive_path: Path) -> list[Path]:
    target_dir = archive_path.with_suffix("")
    target_dir.mkdir(parents=True, exist_ok=True)

    executable, extractor_type = find_rar_extractor()
    if not executable or not extractor_type:
        raise RuntimeError("RAR 解压失败：未找到支持 RAR 的 unrar、rar、7za 或 7z 工具")

    if extractor_type == "unrar":
        command = [executable, "e", "-y", "-o+", "-idq", str(archive_path), str(target_dir)]
    else:
        command = [executable, "x", "-y", f"-o{target_dir}", str(archive_path)]

    subprocess.run(command, check=True)
    archive_path.unlink()
    return [path for path in target_dir.rglob("*") if path.is_file()]


def collect_zip_files(root_dir: Path) -> list[Path]:
    return sorted(path for path in root_dir.rglob("*.zip") if path.is_file())


def summarize_files(root_dir: Path) -> dict:
    extracted = []
    by_extension: dict[str, int] = {}

    for path in root_dir.rglob("*"):
        if not path.is_file():
            continue
        suffix = path.suffix.lower()
        if suffix in TARGET_EXTENSIONS:
            extracted.append(str(path.resolve()))
            by_extension[suffix] = by_extension.get(suffix, 0) + 1

    return {
        "files": extracted,
        "counts": by_extension,
        "total": len(extracted),
    }


def main() -> None:
    ROOT_DIR.mkdir(parents=True, exist_ok=True)

    processed_archives = 0
    extracted_files = 0
    invalid_archives: list[dict[str, str]] = []

    while True:
        zip_files = collect_zip_files(ROOT_DIR)
        if not zip_files:
            break

        for zip_path in zip_files:
            try:
                files = extract_zip_file(zip_path)
            except zipfile.BadZipFile as exc:
                if is_rar_file(zip_path):
                    try:
                        files = extract_rar_file(zip_path)
                        processed_archives += 1
                        extracted_files += len(files)
                    except Exception as rar_exc:
                        invalid_archives.append(
                            {
                                "path": str(zip_path.resolve()),
                                "error": f"RAR extraction failed: {rar_exc}",
                                "signature": read_file_signature(zip_path),
                            }
                        )
                        zip_path.unlink(missing_ok=True)
                    continue

                invalid_archives.append(
                    {
                        "path": str(zip_path.resolve()),
                        "error": str(exc),
                        "signature": read_file_signature(zip_path),
                    }
                )
                zip_path.unlink()
                continue

            processed_archives += 1
            extracted_files += len(files)

    summary = summarize_files(ROOT_DIR)
    result = {
        "processed_archives": processed_archives,
        "extracted_files": extracted_files,
        "invalid_archives": invalid_archives,
        "remaining_zip_files": len(collect_zip_files(ROOT_DIR)),
        "attachment_summary": summary["counts"],
        "attachment_total": summary["total"],
        "attachment_files": summary["files"],
    }

    Path("extract_result.json").write_text(
        json.dumps(result, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    console_summary = {
        "processed_archives": processed_archives,
        "extracted_files": extracted_files,
        "invalid_archives": len(invalid_archives),
        "remaining_zip_files": result["remaining_zip_files"],
        "attachment_summary": summary["counts"],
        "attachment_total": summary["total"],
    }
    print(json.dumps(console_summary, ensure_ascii=True, indent=2))


if __name__ == "__main__":
    main()
