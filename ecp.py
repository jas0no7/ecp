import json
import re
from pathlib import Path
from urllib.parse import unquote

import requests


BASE_URL = "https://ecp.sgcc.com.cn/ecp2.0/ecpwcmcore/"
LIST_URL = BASE_URL + "/index/noteList"
DOWNLOAD_BID_URL = BASE_URL + "/index/downLoadBid"
DOWNLOAD_DIR = Path("downloads")
DOC_URL_TEMPLATE = (
    "https://ecp.sgcc.com.cn/ecp2.0/portal/#/doc/{doctype}/{notice_id}_{menu_id}"
)
DETAIL_ENDPOINTS = {
    "doci-bid": "/index/getNoticeBid",
    "doci-change": "/index/getChangeBid",
}
STATUS_MAP = {
    0: "已经截至",
    1: "正在招标",
}

HEADERS = {
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "zh-CN,zh;q=0.9",
    "Connection": "keep-alive",
    "Content-Type": "application/json",
    "Cookie": "JSESSIONID=B5AFADB6EA5E3CF9783D1D9C07037557",
    "Origin": "https://ecp.sgcc.com.cn",
    "Referer": "https://ecp.sgcc.com.cn/ecp2.0/portal/",
    "Sec-Fetch-Dest": "empty",
    "Sec-Fetch-Mode": "cors",
    "Sec-Fetch-Site": "same-origin",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/145.0.0.0 Safari/537.36 Edg/145.0.0.0"
    ),
    "sec-ch-ua": '"Not:A-Brand";v="99", "Microsoft Edge";v="145", "Chromium";v="145"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
}

PAYLOAD = {
    "index": 1,
    "size": 20,
    "firstPageMenuId": "2018032700291334",
    "purOrgStatus": "",
    "purOrgCode": "",
    "purType": "",
    "noticeType": "",
    "orgId": "",
    "key": "",
    "orgName": "",
}


def sanitize_filename(name: str, max_length: int = 120) -> str:
    cleaned = re.sub('[<>:"/\\\\|?*\x00-\x1f]', "_", name).strip().rstrip(".")
    if not cleaned:
        cleaned = "unnamed"
    return cleaned[:max_length]


def build_notice_download_dir(note: dict) -> Path:
    project_code = sanitize_filename(str(note.get("code", "unknown")))
    notice_id = sanitize_filename(str(note.get("noticeId", "unknown")))
    title = sanitize_filename(str(note.get("title", "notice")), max_length=50)
    return DOWNLOAD_DIR / f"{project_code}_{notice_id}_{title}"


def build_doc_url(note: dict) -> str:
    doctype = note.get("doctype")
    notice_id = note.get("noticeId")
    menu_id = note.get("firstPageMenuId")
    if not doctype or not notice_id or not menu_id:
        return ""
    return DOC_URL_TEMPLATE.format(
        doctype=doctype,
        notice_id=notice_id,
        menu_id=menu_id,
    )


def build_download_url(notice_id: int | str | None, notice_det_id: str) -> str:
    if not notice_id:
        return ""
    return f"{DOWNLOAD_BID_URL}?noticeId={notice_id}&noticeDetId={notice_det_id}"


def get_filename_from_response(
    response: requests.Response,
    fallback_name: str,
) -> str:
    content_disposition = response.headers.get("Content-Disposition", "")
    match = re.search(r"filename\\*=UTF-8''([^;]+)", content_disposition, re.IGNORECASE)
    if match:
        return sanitize_filename(unquote(match.group(1)))

    match = re.search(r'filename="?([^";]+)"?', content_disposition, re.IGNORECASE)
    if match:
        return sanitize_filename(unquote(match.group(1)))

    return sanitize_filename(fallback_name)


def build_unique_path(path: Path) -> Path:
    if not path.exists():
        return path

    stem = path.stem
    suffix = path.suffix
    counter = 1
    while True:
        candidate = path.with_name(f"{stem}_{counter}{suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def download_attachment(
    session: requests.Session,
    attachment: dict,
    target_dir: Path,
) -> dict:
    download_url = attachment.get("下载地址", "")
    if not download_url:
        return attachment

    response = session.get(download_url, timeout=60)
    response.raise_for_status()

    fallback_name = f"{attachment.get('名称', 'attachment')}.bin"
    filename = get_filename_from_response(response, fallback_name)
    target_dir.mkdir(parents=True, exist_ok=True)
    file_path = build_unique_path(target_dir / filename)
    file_path.write_bytes(response.content)

    result = dict(attachment)
    result["文件名"] = filename
    result["本地路径"] = str(file_path.resolve())
    return result


def clean_dict(data: dict) -> dict:
    return {
        key: value
        for key, value in data.items()
        if value not in (None, [], {})
        and not (isinstance(value, str) and not value.strip())
        and not (isinstance(value, dict) and not value)
    }


def format_notice_content(notice: dict) -> dict:
    return clean_dict(
        {
            "公告类型": notice.get("NOTICE_TYPE_NAME"),
            "发布单位": notice.get("PUBLISH_ORG_NAME"),
            "采购项目状态": STATUS_MAP.get(notice.get("PRJ_STATUS"), "未知状态"),
            "采购项目编号": notice.get("PURPRJ_CODE"),
            "采购项目名称": notice.get("PURPRJ_NAME"),
            "采购类型": notice.get("PUR_TYPE_NAME"),
            "发布时间": notice.get("PUB_TIME"),
            "招标文件获取截止时间": notice.get("BIDBOOK_BUY_END_TIME"),
            "开标时间": notice.get("OPENBID_TIME"),
            "开标地点": notice.get("OPENBID_ADDR"),
            "招标人": notice.get("BID_ORG"),
            "招标代理机构": notice.get("BID_AGT"),
            "联系人": notice.get("CONTACT"),
            "备用联系人": notice.get("CONTACTBY"),
            "联系电话": notice.get("TEL"),
            "备用联系电话": notice.get("TELBY"),
            "传真": notice.get("TAX"),
            "电子邮箱": notice.get("E_MAIL"),
            "招标代理机构地址": notice.get("BID_AGT_ADDR"),
            "邮编": notice.get("BID_AGT_ADDR_ZIP_CODE"),
            "支付方式": notice.get("PAY_MODE_NAME"),
            "项目介绍": notice.get("PRJ_INTRODUCE"),
            "变更公告内容": notice.get("CHG_NOTICE_CONT"),
        }
    )


def fetch_detail(session: requests.Session, note: dict) -> dict:
    endpoint = DETAIL_ENDPOINTS.get(note.get("doctype"))
    if not endpoint:
        return {}

    response = session.post(
        BASE_URL + endpoint,
        json=str(note.get("noticeId")),
        timeout=30,
    )
    response.raise_for_status()
    data = response.json()
    return data.get("resultValue", {})


def extract_article_content(note: dict, detail: dict) -> dict:
    doctype = note.get("doctype")
    if doctype == "doci-bid":
        return format_notice_content(detail.get("notice", {}))

    if doctype == "doci-change":
        return clean_dict(
            {
                "原公告": format_notice_content(detail.get("origNotice", {})),
                "变更公告": format_notice_content(detail.get("chgNotice", {})),
            }
        )

    return {}


def extract_attachments(note: dict, detail: dict) -> list[dict]:
    doctype = note.get("doctype")
    if doctype == "doci-bid":
        notice = detail.get("notice", {})
        if detail.get("fileFlag") == "1":
            return [
                {
                    "名称": "公告文件",
                    "下载地址": build_download_url(
                        notice.get("ONLINE_BID_NOTICE_ID"),
                        "",
                    ),
                }
            ]
        return []

    if doctype == "doci-change":
        attachments = []
        orig_notice = detail.get("origNotice", {})
        chg_notice = detail.get("chgNotice", {})
        if detail.get("oriFileFlag") == "1":
            attachments.append(
                {
                    "名称": "原公告文件",
                    "下载地址": build_download_url(
                        orig_notice.get("ONLINE_BID_NOTICE_ID"),
                        "null",
                    ),
                }
            )
        if detail.get("fileFlag") == "1":
            attachments.append(
                {
                    "名称": "变更公告文件",
                    "下载地址": build_download_url(
                        chg_notice.get("ONLINE_BID_NOTICE_ID"),
                        "null",
                    ),
                }
            )
        return attachments

    return []


def transform_note(session: requests.Session, note: dict) -> dict:
    detail = fetch_detail(session, note)
    attachment_list = extract_attachments(note, detail)
    target_dir = build_notice_download_dir(note)
    downloaded_attachments = [
        download_attachment(session, attachment, target_dir)
        for attachment in attachment_list
    ]

    return {
        "项目名称": note.get("title", ""),
        "项目编号": note.get("code", ""),
        "创建时间": note.get("noticePublishTime", ""),
        "项目状态": STATUS_MAP.get(note.get("prjStatus"), "未知状态"),
        "url": build_doc_url(note),
        "文章内容": extract_article_content(note, detail),
        "附件下载": downloaded_attachments,
    }


def build_error_result(note: dict, error: str) -> dict:
    return {
        "项目名称": note.get("title", ""),
        "项目编号": note.get("code", ""),
        "创建时间": note.get("noticePublishTime", ""),
        "项目状态": STATUS_MAP.get(note.get("prjStatus"), "未知状态"),
        "url": build_doc_url(note),
        "文章内容": {},
        "附件下载": [],
        "错误": error,
    }


def fetch_note_page(
    session: requests.Session,
    page_index: int,
    page_size: int = 20,
) -> tuple[list[dict], dict]:
    payload = dict(PAYLOAD)
    payload["index"] = page_index
    payload["size"] = page_size

    response = session.post(LIST_URL, json=payload, timeout=30)
    response.raise_for_status()
    data = response.json()
    result_value = data.get("resultValue", {})
    return result_value.get("noteList", []), result_value


def fetch_all_notes(
    session: requests.Session,
    page_size: int = 20,
) -> list[dict]:
    notes: list[dict] = []
    seen_notice_ids: set[str] = set()
    page_index = 1

    while True:
        page_notes, page_result = fetch_note_page(session, page_index, page_size=page_size)
        if not page_notes:
            break

        added = 0
        for note in page_notes:
            notice_id = str(note.get("noticeId", ""))
            if notice_id and notice_id in seen_notice_ids:
                continue
            if notice_id:
                seen_notice_ids.add(notice_id)
            notes.append(note)
            added += 1

        if added == 0:
            break
        if len(page_notes) < page_size:
            break

        page_count = page_result.get("pageCount") or page_result.get("pages")
        if page_count:
            try:
                if page_index >= int(page_count):
                    break
            except (TypeError, ValueError):
                pass
        page_index += 1

    return notes


def build_session() -> requests.Session:
    session = requests.Session()
    session.trust_env = False
    session.headers.update(HEADERS)
    return session


def fetch_results(
    page_size: int = 20,
    download_attachments: bool = True,
) -> list[dict]:
    session = build_session()
    note_list = fetch_all_notes(session, page_size=page_size)
    result = []

    for note in note_list:
        try:
            if download_attachments:
                result.append(transform_note(session, note))
                continue

            detail = fetch_detail(session, note)
            result.append(
                {
                    "项目名称": note.get("title", ""),
                    "项目编号": note.get("code", ""),
                    "创建时间": note.get("noticePublishTime", ""),
                    "项目状态": STATUS_MAP.get(note.get("prjStatus"), "未知状态"),
                    "url": build_doc_url(note),
                    "文章内容": extract_article_content(note, detail),
                    "附件下载": extract_attachments(note, detail),
                }
            )
        except requests.RequestException as exc:
            result.append(build_error_result(note, str(exc)))

    return result


def main() -> None:
    result = fetch_results(page_size=20, download_attachments=True)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
