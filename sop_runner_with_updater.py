# -*- coding: utf-8 -*-
"""
Enterprise SOP New-Mail Runner
仅处理 [BOM/SOP新建] 邮件，删除所有 SOP 变更逻辑。
特点：
1. 仅支持 SOP 新建
2. 分层配置 / 日志 / 审计记录
3. 更稳健的 Outlook 快照读取
4. Excel BOM 统一解析
5. Word 模板自动匹配
6. 失败不中断整批，输出结构化结果
"""

import json
import os
import subprocess
import logging
import re
import shutil
import sys
import time
from copy import deepcopy
from dataclasses import dataclass, asdict
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import pythoncom
import pywintypes
import win32com.client
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from openpyxl import load_workbook

from version import APP_NAME, APP_VERSION, AUTO_CHECK_UPDATES, GITHUB_REPO, RELEASE_ASSET_NAME
from updater import UpdateError, download_release_asset, fetch_latest_release, is_newer_version, launch_installer


# =========================
# 配置区
# =========================
@dataclass
class AppConfig:
    base_dir: Path = Path(r"D:\SOP_Automation")
    outlook_folder_name: str = "Inbox"
    mail_subject_new: str = "[BOM/SOP新建]"
    unread_only: bool = True
    processed_category: str = "SOP_DONE"
    process_only_today: bool = False
    reply_after_process: bool = False
    mark_after_process: bool = True
    skip_reopen_failed_mail: bool = True
    mail_step_log: bool = True
    preload_mail_content: bool = True
    only_latest_mail: bool = True
    keep_unread_after_process: bool = True
    rename_mail_subject_after_process: bool = True
    auto_open_output_dir_after_run: bool = True

    @property
    def sop_template_dir(self) -> Path:
        return self.base_dir / "sop_templates"

    @property
    def output_dir(self) -> Path:
        return self.base_dir / "output"

    @property
    def attachment_dir(self) -> Path:
        return self.base_dir / "attachments"

    @property
    def log_dir(self) -> Path:
        return self.base_dir / "logs"

    @property
    def audit_dir(self) -> Path:
        return self.base_dir / "audit"

    @property
    def new_sop_template_file(self) -> Path:
        return self.sop_template_dir / "SOP_NEW_TEMPLATE.docx"


CONFIG = AppConfig()

BLUE_RGB = RGBColor(0, 0, 255)
WORD_BLUE = 16711680

MAIL_SUBJECT_KEYWORDS = [CONFIG.mail_subject_new]

SUBJECT_REF_PATTERN = re.compile(r"REF[-:： ]*([A-Za-z0-9\-\/、,，;；\s]+?)(?=\s+(?:产品数量|BOM/SOP动作|更新日期|修改人|产品描述)\s*[:：]|$)", re.I)
PRODUCT_CODE_PATTERN = re.compile(r"(?<![A-Z0-9])[A-Z0-9]+(?:[-/][A-Z0-9]+)*(?![A-Z0-9])", re.I)
BODY_KEY_VALUE_PATTERN = re.compile(r"^\s*([^:：]+)\s*[:：]\s*(.+?)\s*$", re.I)
SOP_MODIFIER_EXCLUDE_NAMES = {"lucy"}

TONGUE_ROW_KEYWORDS = ["MO001-001", "tongue", "压舌板"]
INNER_BOX_ROW_KEYWORDS = ["PB001-831", "彩盒", "inner-box", "printing-inner-box"]
OUTER_BOX_ROW_KEYWORDS = ["outer-carton", "外箱", "shipper-mark", "carton"]

LOGGER = logging.getLogger("sop_runner")
PROCESS_EVENT_CALLBACK = None
TEMPLATE_REGISTRY_FILE = "template_keywords.json"
TEMPLATE_FILE_NAMING_PATTERN = re.compile(r"^SOP_NEW_[A-Z0-9_]+\.docx$", re.I)



def set_process_event_callback(callback):
    global PROCESS_EVENT_CALLBACK
    PROCESS_EVENT_CALLBACK = callback


def emit_process_event(event_name: str, payload: dict):
    callback = PROCESS_EVENT_CALLBACK
    if callback is None:
        return
    try:
        callback(event_name, payload)
    except Exception:
        LOGGER.exception("处理GUI事件回调失败")


def emit_step_changed(step_key: str, subject: str = "", ref_code: str = "", detail: str = ""):
    emit_process_event(
        "step_changed",
        {
            "step_key": str(step_key or "").strip(),
            "subject": str(subject or "").strip(),
            "ref_code": normalize_code(ref_code),
            "detail": str(detail or "").strip(),
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        },
    )


def open_folder_in_system(path: Path | str):
    target = Path(path)
    if not target.exists():
        return False
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(target))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(target)])
        else:
            subprocess.Popen(["xdg-open", str(target)])
        return True
    except Exception:
        LOGGER.exception(f"打开目录失败: {target}")
        return False


def build_completed_mail_subject(subject: str) -> str:
    raw = str(subject or "").strip()
    if not raw:
        return raw
    if "已完成" in raw:
        return raw
    return f"{raw} [已完成]"



# =========================
# 日志 / 审计
# =========================
def ensure_dirs():
    for d in [
        CONFIG.sop_template_dir,
        CONFIG.output_dir,
        CONFIG.attachment_dir,
        CONFIG.log_dir,
        CONFIG.audit_dir,
    ]:
        d.mkdir(parents=True, exist_ok=True)


def setup_logging():
    ensure_dirs()
    LOGGER.setLevel(logging.INFO)
    LOGGER.handlers.clear()

    fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    log_file = CONFIG.log_dir / f"sop_runner_{datetime.now().strftime('%Y%m%d')}.log"

    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(fmt)
    LOGGER.addHandler(file_handler)

    stream_handler = logging.StreamHandler(sys.stdout)
    stream_handler.setFormatter(fmt)
    LOGGER.addHandler(stream_handler)


def log_step(message: str):
    if CONFIG.mail_step_log:
        LOGGER.info(message)


def write_audit_record(payload: dict):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    file_path = CONFIG.audit_dir / f"audit_{ts}.json"
    with open(file_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


# =========================
# 基础工具
# =========================
def normalize_text(text) -> str:
    if text is None:
        return ""
    return (
        str(text)
        .replace("：", ":")
        .replace("×", "*")
        .replace("（", "(")
        .replace("）", ")")
        .replace("\r", " ")
        .replace("\n", " ")
        .strip()
    )


def normalize_code(value) -> str:
    text = normalize_text(value).upper()
    text = re.sub(r"\bREF\b", "", text, flags=re.I)
    text = text.strip("-/:：_ ")
    text = text.replace(" ", "").replace("_", "")
    text = text.replace("-", "").replace("/", "")
    return re.sub(r"[^A-Z0-9]", "", text)


def normalize_code_display(value) -> str:
    text = normalize_text(value).upper()
    text = re.sub(r"\bREF\b", "", text, flags=re.I)
    text = text.strip("-/:：_ ")
    text = text.replace(" ", "")
    text = re.sub(r"[^A-Z0-9\-/]", "", text)
    text = re.sub(r"^[\-/]+", "", text)
    text = re.sub(r"[\-/]+$", "", text)
    text = re.sub(r"-{2,}", "-", text)
    text = re.sub(r"/{2,}", "/", text)
    return text


def format_ref_code(ref_code: str) -> str:
    ref_code = normalize_code_display(ref_code)
    return f"REF-{ref_code}" if ref_code else ""


def split_ref_codes(text: str) -> list[str]:
    text = normalize_text(text).upper()
    if not text:
        return []

    text = re.sub(r"\bREF\b[-:：_ ]*", "", text, flags=re.I).strip()
    if not text:
        return []

    parts = re.split(r"\s*[\/、,，;；]+\s*", text)

    codes = []
    seen = set()
    for part in parts:
        code = normalize_code_display(part)
        if not code:
            continue
        if "/" in code:
            continue
        if not re.fullmatch(r"[A-Z0-9]+(?:-[A-Z0-9]+)*", code):
            continue
        if code not in seen:
            seen.add(code)
            codes.append(code)
    return codes


def safe_com_str(value, default=""):
    try:
        return str(value or "")
    except Exception:
        return default


def set_run_blue(run):
    run.font.color.rgb = BLUE_RGB


def set_paragraph_blue(paragraph):
    for run in paragraph.runs:
        set_run_blue(run)


def set_cell_text(cell, text, blue=True):
    cell.text = str(text or "")
    if blue:
        for para in cell.paragraphs:
            set_paragraph_blue(para)


def set_row_blue(row):
    for cell in row.cells:
        for para in cell.paragraphs:
            set_paragraph_blue(para)


# =========================
# 邮件解析
# =========================
def parse_subject_fields(subject: str) -> dict:
    subject = str(subject or "")
    data = {}

    m = SUBJECT_REF_PATTERN.search(subject)
    if m:
        ref_list = split_ref_codes(m.group(1))
        if ref_list:
            data["ref_list"] = ref_list

    m = re.search(r"产品数量\s*[:：]\s*(\d+)", subject, re.I)
    if m:
        data["product_qty"] = int(m.group(1))

    m = re.search(r"BOM/SOP动作\s*[:：]\s*(.+?)(?:\s{2,}|$)", subject, re.I)
    if m:
        data["bom_sop_action"] = m.group(1).strip()

    m = re.search(r"更新日期\s*[:：]\s*([0-9.\-]+)", subject, re.I)
    if m:
        data["change_date"] = m.group(1).strip()

    m = re.search(r"修改人\s*[:：]\s*(.+?)(?:\s{2,}|$)", subject, re.I)
    if m:
        data["modifier"] = m.group(1).strip()

    m = re.search(r"产品描述\s*[:：]\s*(.+?)(?:\s{2,}|$)", subject, re.I)
    if m:
        data["product_desc"] = m.group(1).strip()

    return data


def get_mail_type(subject: str) -> str:
    subject = str(subject or "")
    if CONFIG.mail_subject_new in subject:
        return "new"
    return "unknown"


def parse_mail_body_relaxed(body: str) -> dict:
    lines = [x for x in str(body or "").splitlines() if x.strip()]
    data = {}
    mapping = {
        "产品代码": "product_code",
        "产品名称": "product_name",
        "更新日期": "change_date",
        "修改人": "modifier",
        "生效PO": "po",
        "压舌板尺寸": "tongue_size",
        "包装方式": "packaging_method",
        "彩盒尺寸": "inner_box_size",
        "外箱尺寸": "outer_box_size",
        "修改原因": "change_reason",
        "产品描述": "product_desc",
        "产品类别": "product_category",
        "外箱要求": "outer_box_req",
        "LOT要求": "lot_req",
        "生产日期要求": "mfg_date_req",
        "有效期要求": "expiry_req",
        "UDI要求": "udi_req",
        "备注": "remark",
        "产品数量": "product_qty",
        "BOM/SOP动作": "bom_sop_action",
    }

    for raw_line in lines:
        line = raw_line.strip()
        m = BODY_KEY_VALUE_PATTERN.match(line)
        if not m:
            continue
        key = normalize_text(m.group(1))
        value = m.group(2).strip()
        field = mapping.get(key)
        if field:
            data[field] = value

    if data.get("product_code"):
        data["ref_list"] = split_ref_codes(data["product_code"])

    if data.get("product_qty"):
        try:
            data["product_qty"] = int(re.findall(r"\d+", str(data["product_qty"]))[0])
        except Exception:
            pass

    return data


def select_sop_modifier(modifier_text: str) -> str:
    raw = normalize_text(modifier_text)
    if not raw:
        return ""
    parts = [p.strip() for p in re.split(r"[\/,，;；、\s]+", raw) if p.strip()]
    kept = []
    seen = set()
    for p in parts:
        low = p.lower()
        if low in SOP_MODIFIER_EXCLUDE_NAMES:
            continue
        if p not in seen:
            kept.append(p)
            seen.add(p)
    return "/".join(kept)


def merge_mail_data(subject: str, body: str, mail_type: str) -> dict:
    if mail_type != "new":
        raise ValueError("只支持 [BOM/SOP新建] 邮件")

    body_data = parse_mail_body_relaxed(body)
    subject_data = parse_subject_fields(subject)

    data = {}
    for src in (subject_data, body_data):
        for k, v in src.items():
            if v not in (None, "", []):
                data[k] = v

    ref_list = body_data.get("ref_list") or subject_data.get("ref_list") or []
    if not ref_list and data.get("product_code"):
        ref_list = split_ref_codes(data["product_code"])
    data["ref_list"] = ref_list

    if not data.get("product_code") and ref_list:
        data["product_code"] = "/".join(ref_list)

    required_fields = ["change_date", "modifier"]
    missing = [f for f in required_fields if not data.get(f)]
    if missing:
        raise ValueError(f"邮件内容缺少必要字段: {missing}")

    if not data.get("change_reason"):
        data["change_reason"] = "SOP新建"

    data["sop_modifier"] = select_sop_modifier(data.get("modifier", ""))
    return data


# =========================
# Outlook 读信
# =========================
def get_outlook_namespace():
    return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")


def get_outlook_inbox(folder_name="Inbox"):
    outlook = get_outlook_namespace()
    inbox = outlook.GetDefaultFolder(6)
    if folder_name.lower() == "inbox":
        return inbox
    for folder in inbox.Folders:
        if folder.Name == folder_name:
            return folder
    raise FileNotFoundError(f"Outlook收件箱下未找到文件夹: {folder_name}")


def refresh_mail_by_ids(entry_id: str, store_id: str = ""):
    outlook = get_outlook_namespace()
    if store_id:
        return outlook.GetItemFromID(entry_id, store_id)
    return outlook.GetItemFromID(entry_id)


def has_any_subject_keyword(subject: str, keywords: list[str]) -> bool:
    return any(keyword in str(subject or "") for keyword in keywords)


def is_mail_already_processed(mail, processed_category: str) -> bool:
    try:
        categories = str(getattr(mail, "Categories", "") or "")
        if not categories.strip():
            return False
        return processed_category in [x.strip() for x in categories.split(",") if x.strip()]
    except Exception:
        return False


def sanitize_path_fragment(value: str, fallback: str = "unknown") -> str:
    text = re.sub(r"[^A-Za-z0-9._-]", "_", str(value or "").strip())
    text = re.sub(r"_+", "_", text).strip("._-")
    return text or fallback


def build_mail_cache_dir(change_date: str, entry_id: str) -> Path:
    mail_key = sanitize_path_fragment(entry_id, "noid")[:80]
    target_dir = CONFIG.attachment_dir / "_mail_cache" / mail_key
    target_dir.mkdir(parents=True, exist_ok=True)
    return target_dir


def get_cached_or_save_attachment(attachment, save_path: Path) -> Path:
    save_path.parent.mkdir(parents=True, exist_ok=True)
    if save_path.exists():
        return save_path
    attachment.SaveAsFile(str(save_path))
    return save_path


def ensure_unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    parent = path.parent
    index = 2
    while True:
        candidate = parent / f"{stem}_{index}{suffix}"
        if not candidate.exists():
            return candidate
        index += 1


def build_product_pdf_dir(product_code: str) -> Path:
    folder_name = format_ref_code(product_code) or "REF-UNKNOWN"
    folder_name = re.sub(r'[\/:*?"<>|]', "_", folder_name)
    target_dir = CONFIG.attachment_dir / folder_name
    target_dir.mkdir(parents=True, exist_ok=True)
    return target_dir


def build_unmatched_pdf_dir(change_date: str, entry_id: str) -> Path:
    safe_date = str(change_date or "unknown").replace("-", "").replace(".", "")
    safe_entry = re.sub(r"[^A-Za-z0-9]", "_", str(entry_id or "noid"))[:60]
    target_dir = CONFIG.attachment_dir / "_unmatched_pdfs" / safe_date / safe_entry
    target_dir.mkdir(parents=True, exist_ok=True)
    return target_dir


def match_pdf_to_product_code(filename: str, ref_list: list[str]) -> str:
    file_upper = str(filename or "").upper()
    file_norm = normalize_code(filename)
    for ref_code in sorted(ref_list or [], key=lambda x: len(normalize_code_display(x)), reverse=True):
        display_code = normalize_code_display(ref_code)
        match_code = normalize_code(ref_code)
        variants = {
            display_code,
            display_code.replace("/", "-"),
            display_code.replace("/", ""),
            display_code.replace("-", ""),
            match_code,
        }
        variants = {v.upper() for v in variants if v}
        if any(v in file_upper for v in variants) or (match_code and match_code in file_norm):
            return ref_code
    return ""


def preload_mail_attachments(mail, change_date: str, entry_id: str, ref_list: list[str] | None = None):
    """仅缓存当前可处理的新建邮件所需附件，并避免重复保存。

    规则：
    1. Excel 只缓存一次，后续扫描/运行复用同一路径。
    2. 仅保存能匹配到当前 REF 的 PDF；不再保存无关 PDF。
    3. 不再缓存其他无关附件，避免把非 SOP 附件落到本地。
    """
    cache_dir = build_mail_cache_dir(change_date, entry_id)
    excel_path = None
    pdf_files = []
    other_files = []
    excel_exts = (".xlsx", ".xlsm", ".xls")

    attachments = getattr(mail, "Attachments", None)
    if attachments is None:
        return {"excel_path": None, "pdf_files": [], "other_files": [], "cache_dir": cache_dir}

    ref_list = list(ref_list or [])

    for i in range(1, attachments.Count + 1):
        attachment = attachments.Item(i)
        filename = str(getattr(attachment, "FileName", f"attachment_{i}"))
        lower_name = filename.lower()

        if lower_name.endswith(excel_exts):
            save_path = cache_dir / filename
            try:
                save_path = get_cached_or_save_attachment(attachment, save_path)
            except Exception as e:
                log_step(f"[附件保存失败] {filename} | {e}")
                continue
            if excel_path is None:
                excel_path = save_path
            continue

        if lower_name.endswith(".pdf"):
            matched_ref = match_pdf_to_product_code(filename, ref_list)
            if not matched_ref:
                log_step(f"[附件跳过] {filename} | 未匹配当前邮件REF，不保存")
                continue
            save_dir = build_product_pdf_dir(matched_ref)
            save_path = save_dir / filename
            try:
                save_path = get_cached_or_save_attachment(attachment, save_path)
            except Exception as e:
                log_step(f"[附件保存失败] {filename} | {e}")
                continue
            saved_pdf = str(save_path)
            if saved_pdf not in pdf_files:
                pdf_files.append(saved_pdf)
            continue

        log_step(f"[附件跳过] {filename} | 非Excel/PDF，不保存")

    return {
        "excel_path": excel_path,
        "pdf_files": pdf_files,
        "other_files": other_files,
        "cache_dir": cache_dir,
    }


def get_mail_snapshot(mail):
    try:
        parent = getattr(mail, "Parent", None)
        store_id = safe_com_str(getattr(parent, "StoreID", "") if parent is not None else "", "")
        received = getattr(mail, "ReceivedTime", None)
        subject = safe_com_str(getattr(mail, "Subject", ""), "")
        entry_id = safe_com_str(getattr(mail, "EntryID", ""), "")
        unread = bool(getattr(mail, "UnRead", False))
        if not entry_id:
            return None

        body = safe_com_str(getattr(mail, "Body", ""), "")
        mail_type = get_mail_type(subject)
        base_data = {}
        change_date = ""
        try:
            if subject or body:
                base_data = merge_mail_data(subject, body, mail_type)
                change_date = str(base_data.get("change_date", "") or "")
        except Exception:
            change_date = ""

        attachment_cache = {"excel_path": None, "pdf_files": [], "other_files": [], "cache_dir": None}
        if CONFIG.preload_mail_content:
            attachment_cache = preload_mail_attachments(mail, change_date, entry_id, base_data.get("ref_list", []))

        return {
            "entry_id": entry_id,
            "store_id": store_id,
            "subject": subject,
            "body": body,
            "unread": unread,
            "received_time": str(received) if received is not None else "",
            "change_date": change_date,
            "excel_path": str(attachment_cache.get("excel_path")) if attachment_cache.get("excel_path") else "",
            "pdf_files": list(attachment_cache.get("pdf_files", [])),
            "other_files": list(attachment_cache.get("other_files", [])),
            "cache_dir": str(attachment_cache.get("cache_dir")) if attachment_cache.get("cache_dir") else "",
        }
    except Exception:
        return None


def reopen_mail_from_snapshot(mail_or_snapshot):
    if isinstance(mail_or_snapshot, dict):
        subject = str(mail_or_snapshot.get("subject", "未知主题") or "未知主题")
        if CONFIG.preload_mail_content:
            log_step(f"[邮件使用预加载快照] {subject}")
            return mail_or_snapshot
        entry_id = str(mail_or_snapshot.get("entry_id", "") or "")
        store_id = str(mail_or_snapshot.get("store_id", "") or "")
        if not entry_id:
            raise ValueError(f"邮件快照缺少 EntryID: {subject}")
        log_step(f"[邮件重连] {subject}")
        try:
            return refresh_mail_by_ids(entry_id, store_id)
        except Exception as e:
            raise RuntimeError(f"邮件对象重新连接失败: {subject} | {e}")
    return mail_or_snapshot


def refresh_cached_excel_from_snapshot(mail_snapshot: dict, ref_list: list[str] | None = None, missing_excel_path: Path | str | None = None) -> Path:
    """当 Excel 缓存丢失时，自动回到 Outlook 原邮件重新缓存附件并返回新的 Excel 路径。"""
    if not isinstance(mail_snapshot, dict):
        raise ValueError("Excel缓存重取失败：当前对象不是邮件快照")
    subject = str(mail_snapshot.get("subject", "未知主题") or "未知主题")
    entry_id = str(mail_snapshot.get("entry_id", "") or "").strip()
    store_id = str(mail_snapshot.get("store_id", "") or "").strip()
    if not entry_id:
        raise ValueError(f"Excel缓存重取失败：邮件快照缺少 EntryID | {subject}")

    change_date = str(mail_snapshot.get("change_date", "") or "").strip()
    original_missing = str(missing_excel_path or mail_snapshot.get("excel_path", "") or "").strip()
    LOGGER.warning(f"[Excel缓存重取] 检测到缓存Excel缺失，准备从Outlook原邮件重新获取 | 主题={subject} | 原路径={original_missing}")

    try:
        live_mail = refresh_mail_by_ids(entry_id, store_id)
    except Exception as exc:
        raise RuntimeError(f"Excel缓存重取失败：无法重新连接 Outlook 邮件 | {subject} | {exc}") from exc

    attachment_cache = preload_mail_attachments(live_mail, change_date, entry_id, ref_list or [])
    excel_path = attachment_cache.get("excel_path")
    if not excel_path:
        raise FileNotFoundError(f"Excel缓存重取失败：原邮件中未找到Excel附件 | {subject}")

    excel_path = Path(excel_path)
    mail_snapshot["excel_path"] = str(excel_path)
    mail_snapshot["pdf_files"] = list(attachment_cache.get("pdf_files", []) or mail_snapshot.get("pdf_files", []) or [])
    mail_snapshot["other_files"] = list(attachment_cache.get("other_files", []) or mail_snapshot.get("other_files", []) or [])
    mail_snapshot["cache_dir"] = str(attachment_cache.get("cache_dir") or mail_snapshot.get("cache_dir") or "")

    LOGGER.info(f"[Excel缓存重取] 已重新缓存Excel附件 | 主题={subject} | 新路径={excel_path}")
    log_step(f"[Excel缓存重取] {subject} | {excel_path}")
    emit_process_event(
        "attachment_recached",
        {
            "subject": subject,
            "entry_id": entry_id,
            "excel_path": str(excel_path),
            "message": "检测到 Excel 缓存丢失，已自动从 Outlook 原邮件重新获取附件",
        },
    )
    return excel_path


def ensure_cached_excel_available(mail_snapshot: dict, cached_excel_path, ref_list: list[str] | None = None) -> Path:
    """优先使用当前缓存；如果缓存文件不存在则自动重取附件。"""
    current_path = Path(cached_excel_path) if cached_excel_path else None
    if current_path and current_path.exists():
        return current_path
    return refresh_cached_excel_from_snapshot(mail_snapshot, ref_list=ref_list or [], missing_excel_path=current_path)


def build_mail_skip_snapshot(mail, subject: str, unread: bool, received, reasons: list[str]):
    try:
        parent = getattr(mail, "Parent", None)
        store_id = safe_com_str(getattr(parent, "StoreID", "") if parent is not None else "", "")
    except Exception:
        store_id = ""
    return {
        "entry_id": safe_com_str(getattr(mail, "EntryID", ""), ""),
        "store_id": store_id,
        "subject": str(subject or ""),
        "body": "",
        "unread": bool(unread),
        "received_time": str(received) if received is not None else "",
        "change_date": "",
        "excel_path": "",
        "pdf_files": [],
        "other_files": [],
        "cache_dir": "",
        "diagnostic_status": "skipped",
        "filter_reason": " / ".join([str(x).strip() for x in reasons if str(x).strip()]),
        "filter_reason_list": list(reasons or []),
    }


def fetch_target_emails_diagnostic(include_skipped: bool = False, max_skipped: int = 50):
    folder = get_outlook_inbox(CONFIG.outlook_folder_name)
    items = folder.Items
    items.Sort("[ReceivedTime]", True)
    seen_entry_ids = set()
    matched = []
    skipped = []
    summary = {
        "matched_count": 0,
        "skipped_count": 0,
        "by_reason": {},
    }

    for mail in items:
        try:
            subject = str(getattr(mail, "Subject", "") or "")
            unread = bool(getattr(mail, "UnRead", False))
            received = getattr(mail, "ReceivedTime", None)

            reasons = []
            if not has_any_subject_keyword(subject, MAIL_SUBJECT_KEYWORDS):
                reasons.append("主题不匹配")
            if CONFIG.unread_only and not unread:
                reasons.append("不是未读")
            if CONFIG.process_only_today and received is not None:
                try:
                    if received.date() != datetime.now().date():
                        reasons.append("不是今天邮件")
                except Exception:
                    pass
            if is_mail_already_processed(mail, CONFIG.processed_category):
                reasons.append(f"已标记{CONFIG.processed_category}")

            if reasons:
                summary["skipped_count"] += 1
                for reason in reasons:
                    summary["by_reason"][reason] = int(summary["by_reason"].get(reason, 0)) + 1
                if include_skipped and len(skipped) < max_skipped:
                    skipped.append(build_mail_skip_snapshot(mail, subject, unread, received, reasons))
                continue

            snap = get_mail_snapshot(mail)
            if not snap or not snap.get("entry_id"):
                continue
            if snap["entry_id"] in seen_entry_ids:
                continue

            seen_entry_ids.add(snap["entry_id"])
            snap["diagnostic_status"] = "matched"
            snap["filter_reason"] = "可处理"
            snap["filter_reason_list"] = []
            matched.append(snap)
            summary["matched_count"] += 1

            if CONFIG.only_latest_mail:
                break
        except Exception as e:
            LOGGER.exception(f"扫描邮件失败: {e}")

    return {
        "matched": matched,
        "skipped": skipped,
        "summary": summary,
    }


def fetch_target_emails():
    return list(fetch_target_emails_diagnostic(include_skipped=False).get("matched", []) or [])


def get_mail_write_target(mail):
    if isinstance(mail, dict):
        entry_id = str(mail.get("entry_id", "") or "")
        store_id = str(mail.get("store_id", "") or "")
        subject = str(mail.get("subject", "未知主题") or "未知主题")
        if not entry_id:
            raise ValueError(f"邮件快照缺少 EntryID: {subject}")
        return refresh_mail_by_ids(entry_id, store_id)
    return reopen_mail_from_snapshot(mail)


def mark_mail_processed(mail, category_name: str, keep_unread=True):
    try:
        cur = get_mail_write_target(mail)
        old_categories = str(getattr(cur, "Categories", "") or "")
        category_list = [x.strip() for x in old_categories.split(",") if x.strip()]
        if category_name not in category_list:
            category_list.append(category_name)
        cur.Categories = ",".join(category_list)
        cur.UnRead = True if keep_unread else False
        cur.Save()
        return True
    except Exception as e:
        LOGGER.exception(f"mark_mail_processed 失败: {e}")
        return False


def rename_mail_subject_completed(mail, suffix: str = "已完成"):
    try:
        cur = get_mail_write_target(mail)
        old_subject = str(getattr(cur, "Subject", "") or "")
        new_subject = build_completed_mail_subject(old_subject)
        if new_subject == old_subject:
            return True
        cur.Subject = new_subject
        cur.Save()
        return True
    except Exception as e:
        LOGGER.exception(f"rename_mail_subject_completed 失败: {e}")
        return False


# =========================
# Word / 模板
# =========================
def is_template_name_standard(template_name: str) -> bool:
    name = str(template_name or "").strip()
    if not name:
        return False
    return bool(TEMPLATE_FILE_NAMING_PATTERN.fullmatch(name))


def normalize_template_name_suggestion(template_name: str) -> str:
    name = Path(str(template_name or "").strip() or "SOP_NEW_TEMPLATE.docx").name
    stem = Path(name).stem.upper()
    stem = re.sub(r"[^A-Z0-9]+", "_", stem)
    stem = re.sub(r"_+", "_", stem).strip("_")
    if not stem.startswith("SOP_NEW_"):
        if stem.startswith("SOP") and not stem.startswith("SOP_NEW_"):
            stem = "SOP_NEW_" + stem[4:].lstrip("_")
        else:
            stem = f"SOP_NEW_{stem}" if stem else "SOP_NEW_TEMPLATE"
    return f"{stem}.docx"


def collect_template_rule_issues(rules: list[dict[str, Any]] | None = None) -> dict[str, list[str]]:
    rules = list(rules or load_template_registry(auto_create=True))
    issues = {
        "missing_templates": [],
        "naming_warnings": [],
        "disabled_missing": [],
        "duplicate_templates": [],
        "empty_keywords": [],
    }
    seen_templates = set()
    for idx, rule in enumerate(rules, start=1):
        template_name = str(rule.get("template", "") or "").strip()
        rule_name = str(rule.get("name", "") or f"rule_{idx}")
        enabled = bool(rule.get("enabled", True))
        is_default = bool(rule.get("is_default", False))
        keywords = list(rule.get("keywords", []) or [])
        if not template_name:
            issues["missing_templates"].append(f"规则 {rule_name} 未配置模板文件")
            continue
        template_path = CONFIG.sop_template_dir / template_name
        if template_name.lower() in seen_templates:
            issues["duplicate_templates"].append(f"模板文件重复引用：{template_name}")
        else:
            seen_templates.add(template_name.lower())
        if not template_path.exists():
            target_key = "missing_templates" if enabled else "disabled_missing"
            issues[target_key].append(f"{rule_name} -> {template_name}")
        if not is_template_name_standard(template_name):
            issues["naming_warnings"].append(
                f"{template_name} 建议改为 {normalize_template_name_suggestion(template_name)}"
            )
        if enabled and not is_default and not keywords:
            issues["empty_keywords"].append(f"{rule_name} 未配置关键词，可能永远无法命中")
    return issues


def describe_rule(rule: dict[str, Any] | None) -> str:
    if not rule:
        return "<无规则>"
    template_name = str(rule.get("template", "") or "").strip()
    rule_name = str(rule.get("name", Path(template_name).stem if template_name else "未命名规则") or "未命名规则")
    return f"{rule_name} | {template_name}"


def get_template_registry_path() -> Path:
    return CONFIG.sop_template_dir / TEMPLATE_REGISTRY_FILE


def build_default_template_registry() -> list[dict[str, Any]]:
    defaults = [
        {
            "template": "SOP_NEW_FIRST_AID_KIT.docx",
            "keywords": ["急救盒", "first aid kit"],
            "priority": 100,
        },
        {
            "template": "SOP_NEW_FIRST_AID_BAG.docx",
            "keywords": ["急救包", "first aid bag"],
            "priority": 100,
        },
        {
            "template": "SOP_NEW_BANDAGE.docx",
            "keywords": ["创口贴", "bandage"],
            "priority": 100,
        },
        {
            "template": "SOP_NEW_OTHER.docx",
            "keywords": [],
            "priority": 0,
            "is_default": True,
        },
    ]
    return defaults


def sanitize_template_rule(rule: dict, index: int = 0) -> dict[str, Any]:
    template = str(rule.get("template", "") or "").strip()
    keywords_raw = rule.get("keywords", [])
    if isinstance(keywords_raw, str):
        keywords_raw = re.split(r"[,，;；\n]+", keywords_raw)
    keywords = []
    seen = set()
    for kw in keywords_raw or []:
        kw_text = normalize_text(kw).strip()
        if not kw_text:
            continue
        kw_key = kw_text.lower()
        if kw_key in seen:
            continue
        seen.add(kw_key)
        keywords.append(kw_text)

    priority_raw = rule.get("priority", 0)
    try:
        priority = int(priority_raw)
    except Exception:
        priority = 0

    name = str(rule.get("name", "") or "").strip()
    if not name:
        if template:
            name = Path(template).stem
        else:
            name = f"rule_{index + 1}"

    return {
        "name": name,
        "template": template,
        "keywords": keywords,
        "priority": priority,
        "is_default": bool(rule.get("is_default", False)),
        "enabled": bool(rule.get("enabled", True)),
    }


def load_template_registry(auto_create: bool = True) -> list[dict[str, Any]]:
    registry_path = get_template_registry_path()
    if not registry_path.exists():
        defaults = build_default_template_registry()
        if auto_create:
            save_template_registry(defaults)
        return [sanitize_template_rule(item, idx) for idx, item in enumerate(defaults)]

    with open(registry_path, "r", encoding="utf-8") as f:
        raw = json.load(f)

    if not isinstance(raw, list):
        raise ValueError(f"模板关键字配置格式错误: {registry_path}")

    rules = [sanitize_template_rule(item, idx) for idx, item in enumerate(raw)]
    if not any(item.get("is_default") for item in rules):
        fallback_other = next((x for x in rules if str(x.get("template", "")).strip().lower() == "sop_new_other.docx"), None)
        if fallback_other is not None:
            fallback_other["is_default"] = True
        elif rules:
            rules[-1]["is_default"] = True
    return rules


def save_template_registry(rules: list[dict[str, Any]]) -> Path:
    registry_path = get_template_registry_path()
    registry_path.parent.mkdir(parents=True, exist_ok=True)

    sanitized = [sanitize_template_rule(item, idx) for idx, item in enumerate(rules or []) if str(item.get("template", "") or "").strip()]
    if not sanitized:
        raise ValueError("模板规则不能为空，至少需要保留一条模板配置")

    default_count = sum(1 for item in sanitized if item.get("is_default"))
    if default_count == 0:
        sanitized[-1]["is_default"] = True
    elif default_count > 1:
        first_default_found = False
        for item in sanitized:
            if item.get("is_default") and not first_default_found:
                first_default_found = True
            elif item.get("is_default"):
                item["is_default"] = False

    payload = []
    for item in sanitized:
        row = {
            "name": item.get("name", ""),
            "template": item.get("template", ""),
            "keywords": list(item.get("keywords", []) or []),
            "priority": int(item.get("priority", 0) or 0),
        }
        if item.get("is_default"):
            row["is_default"] = True
        if not item.get("enabled", True):
            row["enabled"] = False
        payload.append(row)

    with open(registry_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    return registry_path


def list_available_template_files() -> list[str]:
    if not CONFIG.sop_template_dir.exists():
        return []
    names = []
    for path in sorted(CONFIG.sop_template_dir.glob("*.docx")):
        names.append(path.name)
    return names


def match_template_rule(product_category: str = "", product_name: str = "", product_desc: str = "") -> tuple[dict[str, Any] | None, str, str, bool]:
    """返回 (rule, matched_text, hit_keyword, used_default)。

    旧版本曾返回 2 个值，导致预检查和处理逻辑在解包 4 个值时报错。
    这里统一所有分支都返回 4 个值，避免调用方再出现 not enough values to unpack。
    """
    rules = load_template_registry(auto_create=True)
    text = normalize_text(" ".join([product_category or "", product_name or "", product_desc or ""]))
    low_text = text.lower()

    enabled_rules = [item for item in rules if item.get("enabled", True)]
    sorted_rules = sorted(
        enabled_rules,
        key=lambda x: (int(x.get("priority", 0) or 0), len(x.get("keywords", []) or [])),
        reverse=True,
    )

    for rule in sorted_rules:
        keywords = list(rule.get("keywords", []) or [])
        for kw in keywords:
            kw_text = normalize_text(kw).strip()
            if not kw_text:
                continue
            if kw_text.lower() in low_text:
                return rule, text, kw_text, False

    default_rule = next((item for item in enabled_rules if item.get("is_default")), None)
    return default_rule, text, "", bool(default_rule is not None)


def find_new_sop_template(product_category: str, product_name: str = "", product_desc: str = "") -> Path:
    rule, matched_text, hit_keyword, used_default = match_template_rule(product_category, product_name, product_desc)
    if rule is None:
        if CONFIG.new_sop_template_file.exists():
            return CONFIG.new_sop_template_file
        raise FileNotFoundError("未找到可用模板规则，也没有默认模板文件")

    template_name = str(rule.get("template", "") or "").strip()
    if not template_name:
        raise FileNotFoundError(f"模板规则未配置 template 字段: {rule}")

    template_path = CONFIG.sop_template_dir / template_name
    if template_path.exists():
        rule_name = str(rule.get("name", Path(template_name).stem) or Path(template_name).stem)
        if hit_keyword:
            log_step(f"[模板匹配] 命中规则={rule_name} | 关键词={hit_keyword} | 模板={template_name} | 匹配文本={matched_text}")
        elif used_default:
            log_step(f"[模板匹配] 命中默认规则={rule_name} | 模板={template_name} | 匹配文本={matched_text}")
        else:
            log_step(f"[模板匹配] 命中规则={rule_name} | 模板={template_name} | 匹配文本={matched_text}")
        return template_path

    raise FileNotFoundError(f"模板规则已命中，但模板文件不存在: {template_path}")


def find_sop_template(product_code: str, mail_type: str, product_category: str = "", product_name: str = "", product_desc: str = "") -> Path:
    return find_new_sop_template(product_category, product_name, product_desc)


def replace_text_in_paragraph(paragraph, replacements: dict):
    if not paragraph.text:
        return
    new_text = paragraph.text
    for old, new in replacements.items():
        new_text = new_text.replace(old, new)
    if new_text != paragraph.text:
        paragraph.text = new_text


def replace_text_in_doc_part(doc_part, replacements: dict):
    for para in doc_part.paragraphs:
        replace_text_in_paragraph(para, replacements)
    for table in doc_part.tables:
        for row in table.rows:
            for cell in row.cells:
                replace_text_in_doc_part(cell, replacements)


def iter_section_doc_parts(section):
    parts = []
    seen_ids = set()
    for attr in ("header", "first_page_header", "even_page_header", "footer"):
        try:
            part = getattr(section, attr)
        except Exception:
            continue
        if part is None:
            continue
        part_id = id(part)
        if part_id in seen_ids:
            continue
        seen_ids.add(part_id)
        parts.append(part)
    return parts


def replace_text_everywhere(doc: Document, replacements: dict):
    replace_text_in_doc_part(doc, replacements)
    for section in doc.sections:
        for part in iter_section_doc_parts(section):
            replace_text_in_doc_part(part, replacements)


def update_header_version(doc: Document, new_version: str):
    patterns = [
        (re.compile(r"(ver[:：]?\s*)([0-9]{2}/[A-Z])", re.I), rf"\g<1>{new_version}"),
        (re.compile(r"\{\{VERSION\}\}"), new_version),
        (re.compile(r"｛｛VERSION｝｝"), new_version),
    ]
    for container in [doc] + [p for s in doc.sections for p in iter_section_doc_parts(s)]:
        for para in container.paragraphs:
            for pattern, repl in patterns:
                if pattern.search(para.text):
                    para.text = pattern.sub(repl, para.text)
        for table in container.tables:
            for row in table.rows:
                for cell in row.cells:
                    for pattern, repl in patterns:
                        if pattern.search(cell.text):
                            cell.text = pattern.sub(repl, cell.text)


def find_revision_table(doc: Document):
    for table in doc.tables:
        if len(table.rows) < 1:
            continue
        header_text = " | ".join(cell.text for cell in table.rows[0].cells)
        if "修改日期" in header_text and "修改原因" in header_text and "版本号" in header_text:
            return table
    return None


def find_requirement_table(doc: Document):
    for table in doc.tables:
        if len(table.rows) < 1:
            continue
        header_text = " | ".join(cell.text for cell in table.rows[0].cells)
        if (
            "序号" in header_text
            and "物料代码" in header_text
            and "数量" in header_text
            and ("包装说明" in header_text or "Packing instruction" in header_text)
        ):
            return table
    return None


def find_header_index(headers, candidates):
    normalized_headers = [normalize_text(h).lower() for h in headers]
    normalized_candidates = [normalize_text(c).lower() for c in candidates]
    for i, h in enumerate(normalized_headers):
        if h in normalized_candidates:
            return i
    for i, h in enumerate(normalized_headers):
        for c in normalized_candidates:
            if c and c in h:
                return i
    return None


def update_new_sop_content(doc: Document, data: dict, new_version: str):
    change_date = data.get("change_date", "").replace("-", ".")
    replacements = {
        "{{PRODUCT_CODE}}": data.get("product_code_display", data.get("product_code", "")),
        "{{PRODUCT_NAME}}": data.get("product_name", ""),
        "{{DATE}}": change_date,
        "{{MODIFIER}}": data.get("sop_modifier", ""),
        "{{VERSION}}": new_version,
        "{{PRODUCT_DESC}}": data.get("product_desc", ""),
        "｛｛PRODUCT_CODE｝｝": data.get("product_code_display", data.get("product_code", "")),
        "｛｛PRODUCT_NAME｝｝": data.get("product_name", ""),
        "｛｛DATE｝｝": change_date,
        "｛｛MODIFIER｝｝": data.get("sop_modifier", ""),
        "｛｛VERSION｝｝": new_version,
        "｛｛PRODUCT_DESC｝｝": data.get("product_desc", ""),
    }
    replace_text_everywhere(doc, replacements)
    update_header_version(doc, new_version)
    return replacements


def keep_only_header_and_get_template_row(table):
    template_row = None
    if len(table.rows) >= 2:
        template_row = deepcopy(table.rows[1]._tr)
    while len(table.rows) > 1:
        table._tbl.remove(table.rows[1]._tr)
    return template_row


def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for edge in ("top", "left", "bottom", "right"):
        edge_data = kwargs.get(edge)
        if not edge_data:
            continue
        tag = f"w:{edge}"
        element = tcBorders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            tcBorders.append(element)
        for key, value in edge_data.items():
            element.set(qn(f"w:{key}"), str(value))


def format_requirement_row(row):
    total_cols = len(row.cells)
    for idx, cell in enumerate(row.cells):
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_border(
            cell,
            top={"val": "single", "sz": 8, "space": 0, "color": "000000"},
            bottom={"val": "single", "sz": 8, "space": 0, "color": "000000"},
            left={"val": "single", "sz": 8, "space": 0, "color": "000000"},
            right={"val": "single", "sz": 8, "space": 0, "color": "000000"},
        )
        for para in cell.paragraphs:
            if total_cols >= 6:
                center_cols = {0, 2, 3}
            else:
                center_cols = {0, 2}
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.space_before = Pt(0)
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.line_spacing = 1.0
            for run in para.runs:
                run.font.name = "宋体"
                rPr = run._r.get_or_add_rPr()
                rFonts = rPr.rFonts
                if rFonts is None:
                    rFonts = OxmlElement("w:rFonts")
                    rPr.append(rFonts)
                rFonts.set(qn("w:eastAsia"), "宋体")
                run.font.size = Pt(10.5)


def is_probable_sop_note_text(text: str) -> bool:
    text = normalize_text(text)
    if not text:
        return False
    keywords = ["注意", "备注", "LOT", "批号", "生产日期", "有效期", "UDI", "条形码", "不干胶", "外箱", "追溯", "打印"]
    low = text.lower()
    if any(k.lower() in low for k in keywords):
        return True
    return len(text) >= 18


def clean_note_text(text: str) -> str:
    text = str(text or "")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = []
    seen = set()
    for part in re.split(r"\n+", text):
        t = normalize_text(part)
        if not t or t in seen:
            continue
        seen.add(t)
        lines.append(t)
    return "\n".join(lines)


def estimate_note_row_count(note_text: str, chars_per_row: int = 28) -> int:
    if not note_text:
        return 1
    total = 0
    for line in str(note_text).splitlines() or [str(note_text)]:
        line = line.strip()
        total += max(1, (len(line) + chars_per_row - 1) // chars_per_row)
    return max(2, total)


def set_cell_text_multiline(cell, text, blue=True, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = str(text or "")
    for para in cell.paragraphs:
        para.alignment = align
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0
        for run in para.runs:
            run.font.name = "宋体"
            rPr = run._r.get_or_add_rPr()
            rFonts = rPr.rFonts
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.append(rFonts)
            rFonts.set(qn("w:eastAsia"), "宋体")
            run.font.size = Pt(10.5)
            if blue:
                set_run_blue(run)


def clear_row_text(row):
    for cell in row.cells:
        cell.text = ""


def add_requirement_table_row(table, template_row_xml=None):
    if template_row_xml is not None:
        new_tr = deepcopy(template_row_xml)
        table._tbl.append(new_tr)
        row = table.rows[-1]
        clear_row_text(row)
    else:
        row = table.add_row()
    format_requirement_row(row)
    return row


def append_note_block_to_requirement_table(table, template_row_xml, note_text: str):
    note_text = clean_note_text(note_text)
    if not note_text:
        return
    row_count = estimate_note_row_count(note_text)
    note_rows = [add_requirement_table_row(table, template_row_xml) for _ in range(row_count)]
    last_col_idx = len(note_rows[0].cells) - 1
    for row in note_rows:
        for idx in range(last_col_idx):
            set_cell_text(row.cells[idx], "")
        format_requirement_row(row)
    merged_cell = note_rows[0].cells[last_col_idx]
    for row in note_rows[1:]:
        merged_cell = merged_cell.merge(row.cells[last_col_idx])
    set_cell_text_multiline(merged_cell, note_text, blue=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    merged_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def prepare_requirement_table_for_new(doc: Document):
    table = find_requirement_table(doc)
    if table is None:
        raise ValueError("未找到“产品及包装要求 Requirement”表，请检查模板")
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    template_row_xml = keep_only_header_and_get_template_row(table)
    return table, template_row_xml


def load_product_items_from_excel(excel_path: Path, product_code: str):
    if not excel_path or not excel_path.exists():
        raise FileNotFoundError(f"未找到Excel物料清单文件: {excel_path}")
    if excel_path.suffix.lower() == ".xls":
        raise ValueError("当前代码不支持直接读取 .xls，请把附件另存为 .xlsx 或 .xlsm 后再试")

    wb = load_workbook(excel_path, data_only=True)
    target_code = normalize_code(product_code)
    log_step(f"目标产品编码: {target_code}")

    for ws in wb.worksheets:
        log_step(f"正在检查 sheet: {ws.title}")
        headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]

        def get_col(*names):
            return find_header_index(headers, list(names))

        col_kit_desc = get_col("Kit description", "kit description", "产品名称", "品名", "Product Name", "Product Name/成品名")
        col_product_code = get_col("Product Code", "Product code", "产品代码", "产品编码", "KIT code", "kit code")
        col_material_code = get_col(
            "物料代码", "物料编码", "物料编号", "物料编码/编号",
            "Presto part no", "presto part no", "part no", "REF",
            "Material code", "Material Code"
        )
        col_qty = get_col("Pcs", "pcs", "qty", "数量", "QTY", "Quant")
        col_unit = get_col("单位", "unit", "Unit", "UOM")
        col_item_attr = get_col("物料属性")
        col_desc_cn = get_col("中文描述")
        col_desc_en = get_col("Description ENG", "Description ENG.", "desription eng", "description eng")
        col_material_props = get_col("Material Properties", "material properties")
        col_pack = get_col("Packing instruction", "包装说明", "Packing Instruction")
        col_new_material = get_col("新建代码", "新增代码", "new code", "Create new code", "create new code")
        col_remark = get_col("备注", "Remarks", "Remark", "remark")

        if col_product_code is None:
            continue
        if col_material_code is None or col_qty is None:
            continue

        current_kit_code = ""
        current_kit_desc = ""
        matched_product_name = ""
        items = []
        note_parts = []
        seq_counter = 1

        for row in ws.iter_rows(min_row=2, values_only=True):
            raw_product_code = row[col_product_code] if col_product_code is not None and col_product_code < len(row) else None
            raw_kit_desc = row[col_kit_desc] if col_kit_desc is not None and col_kit_desc < len(row) else None

            if normalize_text(raw_kit_desc):
                current_kit_desc = str(raw_kit_desc).strip()

            if normalize_text(raw_product_code):
                current_kit_code = normalize_code(raw_product_code)
                if normalize_text(raw_kit_desc):
                    current_kit_desc = str(raw_kit_desc).strip()

            if current_kit_code != target_code:
                continue

            if current_kit_desc and not matched_product_name:
                matched_product_name = current_kit_desc

            def cell_str(idx):
                return str(row[idx]).strip() if idx is not None and idx < len(row) and row[idx] is not None else ""

            material_code = cell_str(col_material_code)
            qty = cell_str(col_qty)
            unit = cell_str(col_unit)

            def first_nonempty(*idxs):
                for idx in idxs:
                    if idx is not None and idx < len(row) and row[idx] is not None:
                        val = str(row[idx]).strip()
                        if val:
                            return val
                return ""

            item_attributes = first_nonempty(col_item_attr, col_desc_cn, col_desc_en, col_material_props)
            new_material_code = cell_str(col_new_material)
            remark = cell_str(col_remark)
            packing_instruction = remark or cell_str(col_pack)
            final_material_code = material_code

            nonempty_cells = [str(v).strip() for v in row if v is not None and str(v).strip()]
            row_joined = " ".join(nonempty_cells)

            is_normal_item = bool(final_material_code or qty or item_attributes or unit)
            is_note_row = (not final_material_code and not qty and is_probable_sop_note_text(row_joined))

            if is_normal_item:
                items.append(
                    {
                        "seq": str(seq_counter),
                        "material_code": final_material_code,
                        "qty": qty,
                        "unit": unit,
                        "item_attributes": item_attributes,
                        "packing_instruction": packing_instruction,
                    }
                )
                seq_counter += 1

                candidate_note_texts = []
                raw_pack_col_text = cell_str(col_pack)
                if raw_pack_col_text and raw_pack_col_text != packing_instruction and is_probable_sop_note_text(raw_pack_col_text):
                    candidate_note_texts.append(raw_pack_col_text)

                extra_texts = []
                used_cols = {
                    col_kit_desc, col_product_code, col_material_code, col_qty, col_unit,
                    col_item_attr, col_desc_cn, col_desc_en, col_material_props,
                    col_pack, col_new_material, col_remark
                }
                for idx, value in enumerate(row):
                    if value is None:
                        continue
                    if idx in used_cols:
                        continue
                    txt = str(value).strip()
                    if txt:
                        extra_texts.append(txt)
                extra_note = " ".join(extra_texts).strip()
                if is_probable_sop_note_text(extra_note):
                    candidate_note_texts.append(extra_note)

                for txt in candidate_note_texts:
                    cleaned = clean_note_text(txt)
                    if cleaned and cleaned not in note_parts:
                        note_parts.append(cleaned)
                continue

            if is_note_row:
                cleaned = clean_note_text(row_joined)
                if cleaned and cleaned not in note_parts:
                    note_parts.append(cleaned)

        if items:
            note_text = clean_note_text("\n".join(note_parts))
            return {
                "items": items,
                "note_text": note_text,
                "kit_description": matched_product_name,
            }

    return {"items": [], "note_text": "", "kit_description": ""}


def append_product_items_to_requirement_table(doc: Document, excel_path: Path, product_code: str):
    table, template_row_xml = prepare_requirement_table_for_new(doc)
    payload = load_product_items_from_excel(excel_path, product_code)
    items = payload.get("items", []) if isinstance(payload, dict) else payload
    note_text = payload.get("note_text", "") if isinstance(payload, dict) else ""

    if not items:
        raise ValueError(f"Excel中未找到产品 {product_code} 的物料明细")

    total_cols = len(table.rows[0].cells)

    for item in items:
        row = add_requirement_table_row(table, template_row_xml)
        if total_cols >= 6:
            values = [
                item["seq"],
                item["material_code"],
                item["qty"],
                item.get("unit", ""),
                item["item_attributes"],
                item["packing_instruction"],
            ]
        elif total_cols == 5:
            values = [
                item["seq"],
                item["material_code"],
                item["qty"],
                item["item_attributes"],
                item["packing_instruction"],
            ]
        else:
            raise ValueError("包装要求表列数不足，至少需要5列")

        for idx, value in enumerate(values):
            if idx < len(row.cells):
                set_cell_text(row.cells[idx], value)
        format_requirement_row(row)
        set_row_blue(row)

    if note_text:
        append_note_block_to_requirement_table(table, template_row_xml, note_text)

    return payload


def append_revision_record(doc: Document, data: dict, new_version: str):
    table = find_revision_table(doc)
    if table is None:
        raise ValueError("未找到“修改记录”表，请检查Word模板")
    if len(table.rows) < 2:
        raise ValueError("修改记录表缺少可写入的数据行")

    target_row = table.rows[1]
    for cell in target_row.cells:
        cell.text = ""
    for row in table.rows[2:]:
        for cell in row.cells:
            cell.text = ""

    if len(target_row.cells) < 4:
        raise ValueError("“修改记录”表列数不足，至少需要4列")

    change_reason = "SOP新建"

    set_cell_text(target_row.cells[0], data["change_date"].replace("-", "."))
    set_cell_text(target_row.cells[1], data.get("sop_modifier", ""))
    set_cell_text(target_row.cells[2], change_reason)
    set_cell_text(target_row.cells[3], new_version)


def build_output_filename(product_code: str, new_version: str, change_date: str, product_name: str = "") -> str:
    safe_version = new_version.replace("/", "_")
    safe_date = change_date.replace("-", "").replace(".", "")

    name_part = str(product_name or "").strip() if product_name else f"REF-{product_code}"
    name_part = re.sub(r'[\\/:*?"<>|]', "_", name_part)
    name_part = re.sub(r"\s+", " ", name_part).strip()

    return f"{name_part}_SOP_{safe_version}_{safe_date}.docx"


def get_safe_output_path(product_code: str, new_version: str, change_date: str, product_name: str = "") -> Path:
    CONFIG.output_dir.mkdir(parents=True, exist_ok=True)
    output_name = build_output_filename(product_code, new_version, change_date, product_name)
    output_path = CONFIG.output_dir / output_name
    if output_path.exists():
        try:
            output_path.unlink()
        except PermissionError:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_path = CONFIG.output_dir / f"{output_path.stem}_{ts}{output_path.suffix}"
    return output_path


def replace_textboxes_and_story_ranges_with_word(docx_path: Path, replacements: dict):
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path))
        for find_text, replace_text in replacements.items():
            for story_range in doc.StoryRanges:
                rng = story_range
                while rng is not None:
                    find = rng.Find
                    find.ClearFormatting()
                    find.Replacement.ClearFormatting()
                    find.Text = str(find_text)
                    find.Replacement.Text = str(replace_text)
                    find.Forward = True
                    find.Wrap = 1
                    find.Format = False
                    find.MatchCase = False
                    find.MatchWholeWord = False
                    find.MatchWildcards = False
                    find.MatchSoundsLike = False
                    find.MatchAllWordForms = False
                    find.Execute(Replace=2)
                    rng = rng.NextStoryRange
        doc.Save()
    finally:
        if doc is not None:
            doc.Close(SaveChanges=True)
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()


def cleanup_ref_prefix_with_word(docx_path: Path):
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path))
        cleanup_pairs = [
            ("REF--", "REF-"),
            ("REF---", "REF-"),
            ("REF- -", "REF-"),
            ("REF –", "REF-"),
            ("REF–", "REF-"),
        ]
        for find_text, replace_text in cleanup_pairs:
            for story_range in doc.StoryRanges:
                rng = story_range
                while rng is not None:
                    find = rng.Find
                    find.ClearFormatting()
                    find.Replacement.ClearFormatting()
                    find.Text = str(find_text)
                    find.Replacement.Text = str(replace_text)
                    find.Forward = True
                    find.Wrap = 1
                    find.Format = False
                    find.MatchCase = False
                    find.MatchWholeWord = False
                    find.MatchWildcards = False
                    find.MatchSoundsLike = False
                    find.MatchAllWordForms = False
                    find.Execute(Replace=2)
                    rng = rng.NextStoryRange
        doc.Save()
    finally:
        if doc is not None:
            doc.Close(SaveChanges=True)
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()


def colorize_values_with_word(docx_path: Path, values: list[str]):
    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(docx_path))
        unique_values = []
        seen = set()
        for value in values:
            value = str(value or "").strip()
            if not value or value in seen:
                continue
            seen.add(value)
            unique_values.append(value)

        for find_text in unique_values:
            for story_range in doc.StoryRanges:
                rng = story_range
                while rng is not None:
                    find = rng.Find
                    find.ClearFormatting()
                    find.Text = find_text
                    find.Forward = True
                    find.Wrap = 0
                    find.Format = False
                    find.MatchCase = False
                    find.MatchWholeWord = False
                    find.MatchWildcards = False
                    while find.Execute():
                        rng.Font.Color = WORD_BLUE
                        rng.Collapse(0)
                    rng = rng.NextStoryRange
        doc.Save()
    finally:
        if doc is not None:
            doc.Close(SaveChanges=True)
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()


def format_completion_record(subject: str, success_results: list[dict], errors: list[tuple]) -> str:
    success_codes = [format_ref_code(item.get("product_code", "")) for item in success_results or [] if item.get("product_code")]
    success_codes = [code for code in success_codes if code]
    if success_codes:
        code_text = "/".join(code.replace("REF-", "") for code in success_codes)
        if errors:
            return f"{CONFIG.mail_subject_new}REF-{code_text} SOP(部分建立完成)"
        return f"{CONFIG.mail_subject_new}REF-{code_text} SOP(已建立完成)"
    clean_subject = str(subject or "").strip() or "未知主题"
    if errors:
        return f"{clean_subject} SOP(处理失败)"
    return f"{clean_subject} SOP(已完成)"




# =========================
# 业务主流程
# =========================
def build_single_ref_data(base_data: dict, ref_code: str) -> dict:
    data = dict(base_data)
    raw_ref = normalize_code(ref_code)
    display_ref = normalize_code_display(ref_code)
    data["product_code"] = raw_ref
    data["product_code_display"] = format_ref_code(display_ref)

    excel_name = str(base_data.get("product_name", "") or "").strip()
    if excel_name:
        data["product_name"] = f"REF-{display_ref} {excel_name}"
    else:
        data["product_name"] = f"REF-{display_ref}"

    if not data.get("product_desc"):
        data["product_desc"] = "请见附件"
    return data


def validate_runtime_dependencies():
    required = [
        CONFIG.sop_template_dir,
        CONFIG.output_dir,
        CONFIG.attachment_dir,
        CONFIG.log_dir,
        CONFIG.audit_dir,
    ]
    for p in required:
        p.mkdir(parents=True, exist_ok=True)
    if not CONFIG.sop_template_dir.exists():
        raise FileNotFoundError(f"模板目录不存在: {CONFIG.sop_template_dir}")

    registry = load_template_registry(auto_create=True)
    issues = collect_template_rule_issues(registry)
    if issues["missing_templates"]:
        raise FileNotFoundError("模板规则引用了不存在的模板文件：" + "；".join(issues["missing_templates"]))


def build_unmatched_product_warning(data: dict) -> str:
    product_hint = normalize_text(data.get("product_name", "") or data.get("product_desc", "") or data.get("product_category", "")).strip()
    if not product_hint:
        product_hint = data.get("product_code_display", data.get("product_code", ""))
    return f"未识别产品：{product_hint} -> 建议新增关键词规则"


def process_single_ref(data: dict, cached_excel_path, cached_pdf_files: list[str]):
    saved_pdfs = list(cached_pdf_files or [])
    emit_step_changed(
        "build_doc",
        subject=data.get("_mail_subject", ""),
        ref_code=data.get("product_code", ""),
        detail=f"开始生成 REF-{normalize_code(data.get('product_code', ''))} 的SOP文件",
    )

    if not cached_excel_path:
        raise FileNotFoundError("邮件中未找到Excel物料清单附件")

    payload = load_product_items_from_excel(cached_excel_path, data["product_code"])
    kit_description = str(payload.get("kit_description", "") or "").strip()
    raw_ref = normalize_code_display(data.get("product_code_display", data["product_code"]))

    if kit_description:
        data["product_name"] = f"REF-{raw_ref} {kit_description}"
    else:
        data["product_name"] = f"REF-{raw_ref}"

    matched_rule, matched_text, hit_keyword, used_default = match_template_rule(
        product_category=data.get("product_category", ""),
        product_name=data.get("product_name", ""),
        product_desc=data.get("product_desc", ""),
    )
    if used_default and matched_rule is not None and not hit_keyword:
        warning_message = build_unmatched_product_warning(data)
        LOGGER.warning(f"[未匹配提示] {warning_message} | 默认模板={matched_rule.get('template', '')} | 匹配文本={matched_text}")
        emit_process_event(
            "unmatched_product",
            {
                "subject": data.get("_mail_subject", ""),
                "ref_code": data.get("product_code", ""),
                "product_name": data.get("product_name", ""),
                "product_desc": data.get("product_desc", ""),
                "message": warning_message,
                "default_template": str(matched_rule.get("template", "") or ""),
                "matched_text": matched_text,
            },
        )

    template_path = find_sop_template(
        data["product_code"],
        "new",
        product_category=data.get("product_category", ""),
        product_name=data.get("product_name", ""),
        product_desc=data.get("product_desc", ""),
    )
    log_step(f"[模板匹配] REF={data['product_code']} | {template_path}")

    doc = Document(str(template_path))
    current_version = "00/Z"
    new_version = "01/A"

    extra_replacements = update_new_sop_content(doc, data, new_version)
    append_product_items_to_requirement_table(doc, cached_excel_path, data["product_code"])
    append_revision_record(doc, data, new_version)

    output_path = get_safe_output_path(
        data["product_code"],
        new_version,
        data["change_date"],
        data.get("product_name", "")
    )
    doc.save(str(output_path))
    replace_textboxes_and_story_ranges_with_word(output_path, extra_replacements)
    cleanup_ref_prefix_with_word(output_path)

    highlight_values = list(extra_replacements.values()) + [
        new_version,
        data.get("sop_modifier", ""),
        data.get("change_date", "").replace("-", "."),
        data.get("product_code_display", ""),
        data.get("product_name", ""),
    ]
    colorize_values_with_word(output_path, highlight_values)

    return {
        "mail_type": "new",
        "product_code": data["product_code"],
        "current_version": current_version,
        "new_version": new_version,
        "output_file": str(output_path),
        "saved_pdfs": saved_pdfs,
    }


def process_one_mail(mail):
    mail_for_read = reopen_mail_from_snapshot(mail)

    if isinstance(mail_for_read, dict):
        subject = str(mail_for_read.get("subject", "") or "")
        body = str(mail_for_read.get("body", "") or "")
        cached_excel_path = Path(mail_for_read["excel_path"]) if mail_for_read.get("excel_path") else None
        cached_pdf_files = list(mail_for_read.get("pdf_files", []) or [])
        other_files = list(mail_for_read.get("other_files", []) or [])
    else:
        raise ValueError("当前企业版仅支持预加载快照模式，请保持 preload_mail_content=True")

    if not subject.strip():
        raise ValueError("邮件主题为空或对象无效")

    emit_step_changed("read_mail", subject=subject, detail="正在读取邮件主题和正文")
    log_step(f"[读取主题] {subject}")
    log_step(f"[读取正文完成] {subject}")

    mail_type = get_mail_type(subject)
    if mail_type != "new":
        raise ValueError("当前版本仅支持 SOP 新建邮件")

    log_step(f"[识别邮件类型] {subject} -> {mail_type}")

    base_data = merge_mail_data(subject, body, mail_type)
    emit_step_changed("parse_mail", subject=subject, detail="已完成邮件识别与字段解析")
    ref_list = base_data.get("ref_list") or []

    if not ref_list:
        if not base_data.get("product_code"):
            raise ValueError("未找到产品编码/REF")
        ref_list = [normalize_code_display(base_data["product_code"])]

    log_step(f"[识别REF] {subject} -> {ref_list}")
    log_step(f"[附件缓存] {subject} | Excel={cached_excel_path} | PDF={len(cached_pdf_files)} | Other={len(other_files)} | 缓存目录={mail_for_read.get('cache_dir', '') if isinstance(mail_for_read, dict) else ''}")
    emit_step_changed("cache_attachment", subject=subject, detail=f"附件缓存完成，Excel={cached_excel_path or '未识别'}")

    results = []
    errors = []

    for ref_code in ref_list:
        try:
            log_step(f"[开始处理REF] {subject} | REF={ref_code}")
            emit_step_changed("process_ref", subject=subject, ref_code=ref_code, detail=f"开始处理 REF-{normalize_code(ref_code)}")
            emit_process_event(
                "ref_progress",
                {
                    "status": "running",
                    "subject": subject,
                    "ref_code": ref_code,
                    "message": f"REF-{normalize_code(ref_code)} 开始处理",
                },
            )

            cached_excel_path = ensure_cached_excel_available(mail_for_read, cached_excel_path, ref_list)

            single_data = build_single_ref_data(base_data, ref_code)
            single_data["_mail_subject"] = subject
            single_data["_mail_type"] = mail_type

            try:
                result = process_single_ref(
                    single_data,
                    cached_excel_path=cached_excel_path,
                    cached_pdf_files=cached_pdf_files,
                )
            except FileNotFoundError as exc:
                excel_error_text = str(exc or "")
                should_retry_excel = (
                    "Excel" in excel_error_text
                    or "物料清单" in excel_error_text
                    or (cached_excel_path is not None and not Path(cached_excel_path).exists())
                )
                if not should_retry_excel:
                    raise

                LOGGER.warning(f"[REF重试] 检测到Excel缓存异常，准备自动重取附件后重试 | {subject} | REF={ref_code} | {exc}")
                cached_excel_path = refresh_cached_excel_from_snapshot(mail_for_read, ref_list=ref_list, missing_excel_path=cached_excel_path)
                result = process_single_ref(
                    single_data,
                    cached_excel_path=cached_excel_path,
                    cached_pdf_files=cached_pdf_files,
                )

            results.append(result)
            log_step(f"[完成REF] {subject} | REF={ref_code}")
            emit_process_event(
                "ref_progress",
                {
                    "status": "success",
                    "subject": subject,
                    "ref_code": ref_code,
                    "output_file": str(result.get("output_file", "") or ""),
                    "message": f"REF-{normalize_code(ref_code)} 处理成功",
                },
            )
        except Exception as exc:
            errors.append((ref_code, str(exc)))
            LOGGER.exception(f"[REF失败] {subject} | REF={ref_code} | {exc}")
            emit_process_event(
                "ref_progress",
                {
                    "status": "error",
                    "subject": subject,
                    "ref_code": ref_code,
                    "error": str(exc),
                    "message": f"REF-{normalize_code(ref_code)} 处理失败: {exc}",
                },
            )

    audit_payload = {
        "subject": subject,
        "mail_type": mail_type,
        "modifier_from_mail": base_data.get("modifier", ""),
        "sop_modifier_used": base_data.get("sop_modifier", ""),
        "ref_list": ref_list,
        "excel_path": str(cached_excel_path) if cached_excel_path else "",
        "pdf_files": cached_pdf_files,
        "other_files": other_files,
        "success_results": results,
        "errors": errors,
        "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    write_audit_record(audit_payload)

    if results and CONFIG.mark_after_process:
        emit_step_changed("finalize_mail", subject=subject, detail="正在回写Outlook邮件分类")
        mark_mail_processed(mail, category_name=CONFIG.processed_category, keep_unread=CONFIG.keep_unread_after_process)

    if results and CONFIG.rename_mail_subject_after_process:
        emit_step_changed("finalize_mail", subject=subject, detail="正在重命名Outlook邮件主题")
        rename_mail_subject_completed(mail)

    emit_step_changed("done", subject=subject, detail="当前邮件处理完成")
    emit_process_event(
        "mail_processed",
        {
            "subject": subject,
            "ref_list": ref_list,
            "success_results": results,
            "errors": errors,
            "completion_record": format_completion_record(subject, results, errors),
            "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        },
    )

    return {
        "mail_type": mail_type,
        "mail_subject": subject,
        "ref_list": ref_list,
        "success_results": results,
        "errors": errors,
        "modifier_from_mail": base_data.get("modifier", ""),
        "sop_modifier_used": base_data.get("sop_modifier", ""),
    }


def archive_runtime_artifacts():
    today_dir = CONFIG.audit_dir / datetime.now().strftime("%Y%m%d")
    today_dir.mkdir(parents=True, exist_ok=True)
    latest_log = CONFIG.log_dir / f"sop_runner_{datetime.now().strftime('%Y%m%d')}.log"
    if latest_log.exists():
        shutil.copy2(latest_log, today_dir / latest_log.name)


def main():
    setup_logging()
    LOGGER.info("===== Enterprise SOP Runner Started =====")
    LOGGER.info(f"CONFIG: {asdict(CONFIG)}")

    validate_runtime_dependencies()

    emit_step_changed("scan", detail="正在扫描Outlook目标邮件")
    diagnostic = fetch_target_emails_diagnostic(include_skipped=False)
    mails = list(diagnostic.get("matched", []) or [])
    if not mails:
        emit_step_changed("done", detail="没有找到待处理的新建邮件")
        by_reason = (diagnostic.get("summary", {}) or {}).get("by_reason", {}) or {}
        if by_reason:
            LOGGER.info("没有找到待处理的新建邮件。过滤原因统计: " + " | ".join(f"{k}={v}" for k, v in by_reason.items()))
        else:
            LOGGER.info("没有找到待处理的新建邮件。")
        return {
            "found_mails": False,
            "total_mail_count": 0,
            "success_mail_count": 0,
            "failed_mail_count": 0,
            "filter_reason_summary": by_reason,
        }

    total_mail_count = len(mails)
    LOGGER.info(f"本次处理邮件数: {total_mail_count}")

    success_mail_count = 0
    failed_mail_count = 0

    for idx, mail_info in enumerate(list(mails), start=1):
        subject_for_log = str(mail_info.get("subject", "未知主题") or "未知主题")
        LOGGER.info("=" * 100)
        LOGGER.info(f"开始处理第 {idx}/{total_mail_count} 封邮件: {subject_for_log}")
        try:
            result = process_one_mail(mail_info)
            success_mail_count += 1

            LOGGER.info("邮件处理完成")
            LOGGER.info(f"邮件类型: {result['mail_type']}")
            LOGGER.info(f"邮件主题: {result['mail_subject']}")
            LOGGER.info(f"REF列表: {result['ref_list']}")
            LOGGER.info(f"邮件中的修改人: {result['modifier_from_mail']}")
            LOGGER.info(f"SOP实际写入的修改人: {result['sop_modifier_used']}")

            if result["success_results"]:
                LOGGER.info("-" * 100)
                LOGGER.info("成功生成:")
                for item in result["success_results"]:
                    LOGGER.info(
                        f"REF={item['product_code']} | 旧版本={item['current_version']} | "
                        f"新版本={item['new_version']} | 输出文件={item['output_file']}"
                    )

            if result["errors"]:
                LOGGER.info("-" * 100)
                LOGGER.info("失败明细:")
                for ref_code, err in result["errors"]:
                    LOGGER.info(f"REF={ref_code} -> {err}")

        except BaseException as e:
            failed_mail_count += 1
            LOGGER.exception(f"处理失败，邮件主题: {subject_for_log} | {type(e).__name__}: {e}")
            if not CONFIG.skip_reopen_failed_mail:
                raise

    archive_runtime_artifacts()
    LOGGER.info("=" * 100)
    LOGGER.info(f"本次处理结束：成功 {success_mail_count} 封，失败 {failed_mail_count} 封。")
    LOGGER.info("===== Enterprise SOP Runner Finished =====")
    return {
        "found_mails": True,
        "total_mail_count": total_mail_count,
        "success_mail_count": success_mail_count,
        "failed_mail_count": failed_mail_count,
    }


# =========================
# GUI 一键运行版
# =========================
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


GUI_CONFIG_FILE_NAME = "sop_runner_gui_config.json"
GUI_LAUNCH_STATE_FILE = "sop_runner_gui_last_config.json"
STEP_DEFINITIONS = [
    ("scan", "1. 扫描邮件"),
    ("read_mail", "2. 读取邮件"),
    ("parse_mail", "3. 邮件识别"),
    ("cache_attachment", "4. 附件缓存"),
    ("process_ref", "5. 处理REF"),
    ("build_doc", "6. 生成SOP"),
    ("finalize_mail", "7. 回写邮件"),
    ("done", "8. 完成"),
]
STEP_INDEX = {key: idx for idx, (key, _) in enumerate(STEP_DEFINITIONS)}


def config_to_dict() -> dict:
    payload = {}
    for key in CONFIG.__dataclass_fields__:
        value = getattr(CONFIG, key)
        payload[key] = str(value) if isinstance(value, Path) else value
    return payload


def apply_config_payload(payload: dict):
    if not isinstance(payload, dict):
        raise ValueError("配置文件格式不正确")
    for key in CONFIG.__dataclass_fields__:
        if key not in payload:
            continue
        value = payload[key]
        if key == "base_dir":
            setattr(CONFIG, key, Path(str(value or "").strip() or str(CONFIG.base_dir)))
        else:
            setattr(CONFIG, key, value)


def save_config_to_file(file_path: Path | str):
    target = Path(file_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "w", encoding="utf-8") as f:
        json.dump(config_to_dict(), f, ensure_ascii=False, indent=2)
    return target


def load_config_from_file(file_path: Path | str) -> dict:
    target = Path(file_path)
    with open(target, "r", encoding="utf-8") as f:
        payload = json.load(f)
    apply_config_payload(payload)
    return payload


def get_gui_launch_state_path() -> Path:
    return Path(__file__).resolve().with_name(GUI_LAUNCH_STATE_FILE)


def save_last_config_path(config_path: Path | str):
    target = get_gui_launch_state_path()
    payload = {"last_config_path": str(Path(config_path).resolve())}
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return target


def load_last_config_path() -> str:
    target = get_gui_launch_state_path()
    if not target.exists():
        return ""
    try:
        payload = json.loads(target.read_text(encoding="utf-8"))
        return str(payload.get("last_config_path", "") or "").strip()
    except Exception:
        return ""


def auto_load_startup_config() -> tuple[dict | None, str, str]:
    candidates: list[Path] = []

    last_path = load_last_config_path()
    if last_path:
        candidates.append(Path(last_path))

    default_path = CONFIG.base_dir / GUI_CONFIG_FILE_NAME
    candidates.append(default_path)

    script_default = Path(__file__).resolve().with_name(GUI_CONFIG_FILE_NAME)
    candidates.append(script_default)

    seen: set[str] = set()
    for candidate in candidates:
        try:
            normalized = str(candidate.resolve())
        except Exception:
            normalized = str(candidate)
        if normalized in seen:
            continue
        seen.add(normalized)
        if not candidate.exists():
            continue
        try:
            payload = load_config_from_file(candidate)
            payload["config_file"] = str(candidate)
            return payload, str(candidate), ""
        except Exception as exc:
            return None, str(candidate), str(exc)

    return None, "", ""


def build_mail_preview_payload(mail_snapshot: dict) -> dict:
    subject = str(mail_snapshot.get("subject", "") or "")
    body = str(mail_snapshot.get("body", "") or "")
    mail_type = get_mail_type(subject)
    subject_data = parse_subject_fields(subject)
    body_data = parse_mail_body_relaxed(body)
    diagnostic_status = str(mail_snapshot.get("diagnostic_status", "") or "").strip() or "matched"
    filter_reason = str(mail_snapshot.get("filter_reason", "") or "").strip()
    if not filter_reason:
        filter_reason = "可处理" if diagnostic_status == "matched" else "已跳过"

    preview = {
        "subject": subject,
        "body": body,
        "entry_id": str(mail_snapshot.get("entry_id", "") or ""),
        "store_id": str(mail_snapshot.get("store_id", "") or ""),
        "mail_type": mail_type,
        "received_time": str(mail_snapshot.get("received_time", "") or ""),
        "change_date": str(mail_snapshot.get("change_date", "") or ""),
        "excel_path": str(mail_snapshot.get("excel_path", "") or ""),
        "pdf_files": list(mail_snapshot.get("pdf_files", []) or []),
        "other_files": list(mail_snapshot.get("other_files", []) or []),
        "cache_dir": str(mail_snapshot.get("cache_dir", "") or ""),
        "subject_fields": subject_data,
        "body_fields": body_data,
        "merged_data": {},
        "recognition_error": "",
        "ref_list": [],
        "modifier": "",
        "product_name": "",
        "product_desc": "",
        "diagnostic_status": diagnostic_status,
        "filter_reason": filter_reason,
        "filter_reason_list": list(mail_snapshot.get("filter_reason_list", []) or []),
    }

    try:
        if mail_type == "new":
            merged = merge_mail_data(subject, body, mail_type)
        else:
            merged = {}
            merged.update(subject_data)
            merged.update(body_data)
        preview["merged_data"] = merged
        preview["ref_list"] = list(merged.get("ref_list", []) or [])
        preview["modifier"] = str(merged.get("modifier", "") or "")
        preview["change_date"] = str(merged.get("change_date", "") or preview["change_date"] or "")
        preview["product_name"] = str(merged.get("product_name", "") or "")
        preview["product_desc"] = str(merged.get("product_desc", "") or "")
    except Exception as exc:
        preview["recognition_error"] = str(exc)
        fallback_refs = body_data.get("ref_list") or subject_data.get("ref_list") or []
        preview["ref_list"] = list(fallback_refs)
        preview["modifier"] = str(body_data.get("modifier") or subject_data.get("modifier") or "")
        preview["product_name"] = str(body_data.get("product_name") or "")
        preview["product_desc"] = str(body_data.get("product_desc") or subject_data.get("product_desc") or "")

    return preview



class TextHandler(logging.Handler):
    def __init__(self, text_widget, callback=None):
        super().__init__()
        self.text_widget = text_widget
        self.callback = callback
        self.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))

    def emit(self, record):
        msg = self.format(record)
        payload = {
            "level": str(record.levelname or "INFO"),
            "message": str(record.getMessage() or ""),
            "formatted": msg,
        }
        if self.callback is not None:
            try:
                self.callback(payload)
            except Exception:
                pass

        def append():
            try:
                self.text_widget.configure(state="normal")
                self.text_widget.insert("end", msg + "\n")
                self.text_widget.see("end")
                self.text_widget.configure(state="disabled")
            except Exception:
                pass

        try:
            self.text_widget.after(0, append)
        except Exception:
            pass


def setup_logging_for_gui(text_widget=None, callback=None):
    ensure_dirs()
    LOGGER.setLevel(logging.INFO)
    LOGGER.handlers.clear()

    fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    log_file = CONFIG.log_dir / f"sop_runner_{datetime.now().strftime('%Y%m%d')}.log"

    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(fmt)
    LOGGER.addHandler(file_handler)

    if text_widget is not None:
        text_handler = TextHandler(text_widget, callback=callback)
        LOGGER.addHandler(text_handler)
    else:
        stream_handler = logging.StreamHandler(sys.stdout)
        stream_handler.setFormatter(fmt)
        LOGGER.addHandler(stream_handler)


def run_precheck_suite(preview_mails: list[dict] | None = None) -> list[dict]:
    results = []

    def add_result(name: str, status: str, detail: str, fatal: bool = False):
        results.append(
            {
                "name": name,
                "status": status,
                "detail": detail,
                "fatal": bool(fatal),
            }
        )

    try:
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(6)
        add_result("Outlook 可用性", "pass", f"可访问默认收件箱：{getattr(inbox, 'Name', 'Inbox')}")
    except Exception as exc:
        add_result("Outlook 可用性", "fail", f"Outlook 不可用：{exc}", fatal=True)
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    word = None
    try:
        pythoncom.CoInitialize()
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        add_result("Word 可用性", "pass", "Word COM 可正常启动")
    except Exception as exc:
        add_result("Word 可用性", "fail", f"Word 不可用：{exc}", fatal=True)
    finally:
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    try:
        ensure_dirs()
        folder_checks = [
            ("output", CONFIG.output_dir),
            ("attachments", CONFIG.attachment_dir),
            ("logs", CONFIG.log_dir),
        ]
        missing = [f"{name}: {path}" for name, path in folder_checks if not Path(path).exists()]
        if missing:
            add_result("输出/附件/日志目录", "fail", "缺少目录：" + "；".join(missing), fatal=True)
        else:
            add_result(
                "输出/附件/日志目录",
                "pass",
                "目录已就绪：" + " | ".join(str(path) for _name, path in folder_checks),
            )
    except Exception as exc:
        add_result("输出/附件/日志目录", "fail", f"目录检查失败：{exc}", fatal=True)

    template_candidates = [CONFIG.new_sop_template_file]
    template_candidates.extend(CONFIG.sop_template_dir.glob("*.docx"))
    existing_templates = [str(path.name) for path in template_candidates if Path(path).exists()]
    if existing_templates:
        add_result("模板文件检查", "pass", "已找到模板：" + ", ".join(existing_templates))
    else:
        add_result(
            "模板文件检查",
            "fail",
            f"未找到任何新建 SOP 模板，请检查目录：{CONFIG.sop_template_dir}",
            fatal=True,
        )

    registry = []
    try:
        registry = load_template_registry(auto_create=True)
        add_result("模板规则配置", "pass", f"已载入 {len(registry)} 条规则：{get_template_registry_path()}")
        issues = collect_template_rule_issues(registry)
        if issues["missing_templates"]:
            add_result("模板存在校验", "fail", "规则引用了不存在的模板：" + "；".join(issues["missing_templates"]), fatal=True)
        else:
            add_result("模板存在校验", "pass", "所有启用规则引用的模板文件都存在")

        naming_messages = list(issues["naming_warnings"])
        if naming_messages:
            add_result("模板命名规范检查", "warn", "；".join(naming_messages[:6]))
        else:
            add_result("模板命名规范检查", "pass", "模板文件名符合推荐规范：SOP_NEW_XXX.docx")

        if issues["empty_keywords"]:
            add_result("模板关键词检查", "warn", "；".join(issues["empty_keywords"][:6]))
    except Exception as exc:
        add_result("模板规则配置", "fail", f"template_keywords.json 读取失败：{exc}", fatal=True)

    preview_mails = list(preview_mails or [])
    excel_path = ""
    if preview_mails:
        for item in preview_mails:
            maybe = str(item.get("excel_path", "") or "").strip()
            if maybe:
                excel_path = maybe
                break
    if not excel_path:
        add_result("Excel 附件识别", "warn", "尚未扫描到含 Excel 的邮件，运行前可先点“扫描邮件预览”")
    else:
        try:
            wb = load_workbook(excel_path, read_only=True, data_only=True)
            sheet_names = list(wb.sheetnames)
            wb.close()
            add_result(
                "Excel 附件识别",
                "pass",
                f"可正常读取：{excel_path} | Sheet 数：{len(sheet_names)}",
            )
        except Exception as exc:
            add_result("Excel 附件识别", "fail", f"Excel 读取失败：{exc}", fatal=True)

    if registry and preview_mails:
        unmatched_products = []
        for item in preview_mails:
            if str(item.get("diagnostic_status", "") or "") != "matched":
                continue
            merged = item.get("merged_data", {}) or {}
            rule, _matched_text, hit_keyword, used_default = match_template_rule(
                product_category=str(merged.get("product_category", "") or ""),
                product_name=str(item.get("product_name", "") or merged.get("product_name", "") or ""),
                product_desc=str(item.get("product_desc", "") or merged.get("product_desc", "") or ""),
            )
            if used_default and rule is not None and not hit_keyword:
                product_hint = normalize_text(item.get("product_name", "") or item.get("product_desc", "") or "").strip()
                if product_hint and product_hint not in unmatched_products:
                    unmatched_products.append(product_hint)
        if unmatched_products:
            add_result("未匹配产品提示", "warn", "；".join(f"未识别产品：{name} → 建议新增关键词" for name in unmatched_products[:5]))
        else:
            add_result("未匹配产品提示", "pass", "当前预览邮件中的产品都已命中专属规则或合理默认模板")

    return results


def retry_failed_refs_from_snapshot(mail_snapshot: dict, failed_ref_codes: list[str]):
    if not isinstance(mail_snapshot, dict):
        raise ValueError("重试失败：缺少邮件快照数据")
    mail_for_read = reopen_mail_from_snapshot(mail_snapshot)
    if not isinstance(mail_for_read, dict):
        raise ValueError("当前 GUI 重试功能仅支持快照模式邮件")

    subject = str(mail_for_read.get("subject", "") or "")
    body = str(mail_for_read.get("body", "") or "")
    cached_excel_path = Path(mail_for_read["excel_path"]) if mail_for_read.get("excel_path") else None
    cached_pdf_files = list(mail_for_read.get("pdf_files", []) or [])
    other_files = list(mail_for_read.get("other_files", []) or [])

    mail_type = get_mail_type(subject)
    if mail_type != "new":
        raise ValueError("当前版本仅支持 SOP 新建邮件重试")

    base_data = merge_mail_data(subject, body, mail_type)
    all_refs = list(base_data.get("ref_list") or [])
    if not all_refs and base_data.get("product_code"):
        all_refs = [normalize_code(base_data["product_code"])]

    target_refs = []
    target_set = {normalize_code(x) for x in failed_ref_codes if normalize_code(x)}
    for ref in all_refs:
        ref_code = normalize_code(ref)
        if ref_code in target_set and ref_code not in target_refs:
            target_refs.append(ref_code)
    if not target_refs:
        raise ValueError("没有找到可重试的失败 REF")

    results = []
    errors = []
    emit_step_changed("process_ref", subject=subject, detail=f"开始重试失败 REF：{'/'.join(target_refs)}")

    for ref_code in target_refs:
        try:
            emit_process_event(
                "ref_progress",
                {
                    "status": "running",
                    "subject": subject,
                    "ref_code": ref_code,
                    "message": f"REF-{normalize_code(ref_code)} 开始重试",
                },
            )
            single_data = build_single_ref_data(base_data, ref_code)
            single_data["_mail_subject"] = subject
            single_data["_mail_type"] = mail_type
            result = process_single_ref(
                single_data,
                cached_excel_path=cached_excel_path,
                cached_pdf_files=cached_pdf_files,
            )
            results.append(result)
            emit_process_event(
                "ref_progress",
                {
                    "status": "success",
                    "subject": subject,
                    "ref_code": ref_code,
                    "output_file": str(result.get("output_file", "") or ""),
                    "message": f"REF-{normalize_code(ref_code)} 重试成功",
                },
            )
        except Exception as exc:
            errors.append((ref_code, str(exc)))
            LOGGER.exception(f"[REF重试失败] {subject} | REF={ref_code} | {exc}")
            emit_process_event(
                "ref_progress",
                {
                    "status": "error",
                    "subject": subject,
                    "ref_code": ref_code,
                    "error": str(exc),
                    "message": f"REF-{normalize_code(ref_code)} 重试失败: {exc}",
                },
            )

    audit_payload = {
        "subject": subject,
        "mail_type": mail_type,
        "modifier_from_mail": base_data.get("modifier", ""),
        "sop_modifier_used": base_data.get("sop_modifier", ""),
        "ref_list": target_refs,
        "excel_path": str(cached_excel_path) if cached_excel_path else "",
        "pdf_files": cached_pdf_files,
        "other_files": other_files,
        "success_results": results,
        "errors": errors,
        "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "retry_only_failed_refs": True,
    }
    write_audit_record(audit_payload)

    emit_process_event(
        "mail_processed",
        {
            "subject": subject,
            "ref_list": target_refs,
            "success_results": results,
            "errors": errors,
            "completion_record": f"[失败REF重试] {format_completion_record(subject, results, errors)}",
            "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        },
    )

    emit_step_changed("done", subject=subject, detail="失败 REF 重试完成")
    return {
        "mail_type": mail_type,
        "mail_subject": subject,
        "ref_list": target_refs,
        "success_results": results,
        "errors": errors,
    }


class TemplateRuleDialog(tk.Toplevel):
    def __init__(self, master, template_files: list[str], rule: dict | None = None):
        super().__init__(master)
        self.title("模板规则编辑")
        self.resizable(False, False)
        self.result = None
        self.template_files = list(template_files or [])

        self.name_var = tk.StringVar(value=str((rule or {}).get("name", "") or ""))
        self.template_var = tk.StringVar(value=str((rule or {}).get("template", "") or ""))
        self.keywords_var = tk.StringVar(value=", ".join((rule or {}).get("keywords", []) or []))
        self.priority_var = tk.StringVar(value=str((rule or {}).get("priority", 0) or 0))
        self.default_var = tk.BooleanVar(value=bool((rule or {}).get("is_default", False)))
        self.enabled_var = tk.BooleanVar(value=bool((rule or {}).get("enabled", True)))

        frame = ttk.Frame(self, padding=12)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="规则名称", width=12).grid(row=0, column=0, sticky="w", padx=4, pady=6)
        ttk.Entry(frame, textvariable=self.name_var, width=42).grid(row=0, column=1, sticky="ew", padx=4, pady=6)

        ttk.Label(frame, text="模板文件", width=12).grid(row=1, column=0, sticky="w", padx=4, pady=6)
        self.template_combo = ttk.Combobox(frame, textvariable=self.template_var, values=self.template_files, width=39)
        self.template_combo.grid(row=1, column=1, sticky="ew", padx=4, pady=6)

        ttk.Label(frame, text="关键词", width=12).grid(row=2, column=0, sticky="nw", padx=4, pady=6)
        ttk.Entry(frame, textvariable=self.keywords_var, width=42).grid(row=2, column=1, sticky="ew", padx=4, pady=6)
        ttk.Label(frame, text="多个关键词用逗号分隔，例如：擦片, 盐水擦片, saline", foreground="#666666").grid(row=3, column=1, sticky="w", padx=4, pady=(0, 6))

        ttk.Label(frame, text="优先级", width=12).grid(row=4, column=0, sticky="w", padx=4, pady=6)
        ttk.Entry(frame, textvariable=self.priority_var, width=12).grid(row=4, column=1, sticky="w", padx=4, pady=6)

        option_row = ttk.Frame(frame)
        option_row.grid(row=5, column=1, sticky="w", padx=4, pady=6)
        ttk.Checkbutton(option_row, text="设为默认模板", variable=self.default_var).pack(side="left")
        ttk.Checkbutton(option_row, text="启用", variable=self.enabled_var).pack(side="left", padx=(16, 0))

        btn_row = ttk.Frame(frame)
        btn_row.grid(row=6, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(btn_row, text="确定", command=self.on_ok).pack(side="left", padx=4)
        ttk.Button(btn_row, text="取消", command=self.destroy).pack(side="left", padx=4)

        frame.columnconfigure(1, weight=1)
        self.transient(master)
        self.grab_set()
        self.template_combo.focus_set()

    def on_ok(self):
        template_name = str(self.template_var.get() or "").strip()
        if not template_name:
            messagebox.showwarning("提示", "请选择模板文件。", parent=self)
            return
        template_path = CONFIG.sop_template_dir / template_name
        if not template_path.exists():
            messagebox.showwarning("提示", f"模板文件不存在：{template_path}", parent=self)
            return
        try:
            priority = int(str(self.priority_var.get() or "0").strip() or "0")
        except Exception:
            messagebox.showwarning("提示", "优先级必须是整数。", parent=self)
            return

        keywords = [x.strip() for x in re.split(r"[,，;；\n]+", str(self.keywords_var.get() or "")) if x.strip()]
        self.result = {
            "name": str(self.name_var.get() or "").strip() or Path(template_name).stem,
            "template": template_name,
            "keywords": keywords,
            "priority": priority,
            "is_default": bool(self.default_var.get()),
            "enabled": bool(self.enabled_var.get()),
        }
        self.destroy()


class NewTemplateFileDialog(tk.Toplevel):
    def __init__(self, master, template_files: list[str]):
        super().__init__(master)
        self.title("新增模板文件")
        self.resizable(False, False)
        self.result = None
        self.base_files = list(template_files or [])

        self.new_name_var = tk.StringVar(value="SOP_NEW_NEW_TEMPLATE.docx")
        default_source = self.base_files[0] if self.base_files else ""
        self.copy_from_var = tk.StringVar(value=default_source)

        frame = ttk.Frame(self, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="新模板文件名", width=14).grid(row=0, column=0, sticky="w", padx=4, pady=6)
        ttk.Entry(frame, textvariable=self.new_name_var, width=40).grid(row=0, column=1, sticky="ew", padx=4, pady=6)
        ttk.Label(frame, text="基于现有模板复制", width=14).grid(row=1, column=0, sticky="w", padx=4, pady=6)
        ttk.Combobox(frame, textvariable=self.copy_from_var, values=self.base_files, width=37).grid(row=1, column=1, sticky="ew", padx=4, pady=6)
        ttk.Label(frame, text="建议命名示例：SOP_NEW_SALINE_PAD.docx", foreground="#666666").grid(row=2, column=1, sticky="w", padx=4, pady=(0, 6))

        btn_row = ttk.Frame(frame)
        btn_row.grid(row=3, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(btn_row, text="创建", command=self.on_ok).pack(side="left", padx=4)
        ttk.Button(btn_row, text="取消", command=self.destroy).pack(side="left", padx=4)
        frame.columnconfigure(1, weight=1)

        self.transient(master)
        self.grab_set()

    def on_ok(self):
        new_name = str(self.new_name_var.get() or "").strip()
        if not new_name:
            messagebox.showwarning("提示", "请输入新模板文件名。", parent=self)
            return
        if not new_name.lower().endswith(".docx"):
            new_name += ".docx"
        self.result = {
            "new_name": new_name,
            "copy_from": str(self.copy_from_var.get() or "").strip(),
        }
        self.destroy()


class TemplateManagerWindow(tk.Toplevel):
    def __init__(self, master, on_saved=None):
        super().__init__(master)
        self.title("SOP 模板管理")
        self.geometry("1120x680")
        self.minsize(980, 620)
        self.on_saved = on_saved
        self.rules = []

        wrapper = ttk.Frame(self, padding=10)
        wrapper.pack(fill="both", expand=True)

        path_bar = ttk.Frame(wrapper)
        path_bar.pack(fill="x", pady=(0, 8))
        ttk.Label(path_bar, text=f"模板目录：{CONFIG.sop_template_dir}").pack(side="left")
        ttk.Button(path_bar, text="打开模板目录", command=self.open_template_dir).pack(side="right")

        toolbar = ttk.Frame(wrapper)
        toolbar.pack(fill="x", pady=(0, 8))
        ttk.Button(toolbar, text="刷新", command=self.reload_rules).pack(side="left")
        ttk.Button(toolbar, text="新增模板文件", command=self.create_template_file).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="新增规则", command=self.add_rule).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="编辑规则", command=self.edit_rule).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="打开模板", command=self.open_selected_template).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="删除规则", command=self.delete_rule).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="上移", command=lambda: self.move_rule(-1)).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="下移", command=lambda: self.move_rule(1)).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="设为默认", command=self.set_default_rule).pack(side="left", padx=(8, 0))
        ttk.Button(toolbar, text="保存配置", command=self.save_rules).pack(side="right")

        columns = ("name", "template", "keywords", "priority", "default", "enabled", "exists")
        self.tree = ttk.Treeview(wrapper, columns=columns, show="headings", height=14)
        headings = {
            "name": "规则名称",
            "template": "模板文件",
            "keywords": "关键词",
            "priority": "优先级",
            "default": "默认",
            "enabled": "启用",
            "exists": "模板存在",
        }
        widths = {
            "name": 180,
            "template": 220,
            "keywords": 360,
            "priority": 80,
            "default": 70,
            "enabled": 70,
            "exists": 90,
        }
        for col in columns:
            self.tree.heading(col, text=headings[col])
            self.tree.column(col, width=widths[col], anchor="w")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Double-Button-1>", lambda _e: self.edit_rule())
        scroll = ttk.Scrollbar(wrapper, orient="vertical", command=self.tree.yview)
        scroll.pack(side="left", fill="y")
        self.tree.configure(yscrollcommand=scroll.set)

        help_frame = ttk.LabelFrame(wrapper, text="使用说明", padding=8)
        help_frame.pack(fill="x", pady=(8, 0))
        help_text = (
            "1. 先点“新增模板文件”，从现有 docx 复制出一个新模板；\n"
            "2. 再点“新增规则”，选择模板文件并填写关键词；\n"
            "3. 保存后会写入 sop_templates/template_keywords.json；\n"
            "4. 主程序下次运行时会自动按关键词匹配模板，无需再改 Python 代码。"
        )
        ttk.Label(help_frame, text=help_text, justify="left").pack(anchor="w")

        bottom = ttk.Frame(wrapper)
        bottom.pack(fill="x", pady=(8, 0))
        ttk.Button(bottom, text="关闭", command=self.destroy).pack(side="right")

        self.reload_rules()

    def open_template_dir(self):
        if not open_folder_in_system(CONFIG.sop_template_dir):
            messagebox.showwarning("提示", f"无法打开目录：{CONFIG.sop_template_dir}", parent=self)

    def reload_rules(self):
        try:
            self.rules = load_template_registry(auto_create=True)
            self.refresh_tree()
        except Exception as exc:
            messagebox.showerror("加载失败", str(exc), parent=self)

    def refresh_tree(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for idx, rule in enumerate(self.rules):
            template_name = str(rule.get("template", "") or "")
            exists_text = "是" if (CONFIG.sop_template_dir / template_name).exists() else "否"
            self.tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    rule.get("name", ""),
                    template_name,
                    ", ".join(rule.get("keywords", []) or []),
                    str(rule.get("priority", 0)),
                    "是" if rule.get("is_default") else "否",
                    "是" if rule.get("enabled", True) else "否",
                    exists_text,
                ),
            )

    def get_selected_index(self) -> int | None:
        selection = self.tree.selection()
        if not selection:
            return None
        try:
            return int(selection[0])
        except Exception:
            return None

    def get_template_files(self) -> list[str]:
        return list_available_template_files()

    def open_selected_template(self):
        idx = self.get_selected_index()
        if idx is None:
            messagebox.showwarning("提示", "请先选择一条规则。", parent=self)
            return
        template_name = str(self.rules[idx].get("template", "") or "").strip()
        if not template_name:
            messagebox.showwarning("提示", "当前规则未配置模板文件。", parent=self)
            return
        template_path = CONFIG.sop_template_dir / template_name
        if not template_path.exists():
            messagebox.showwarning("提示", f"模板文件不存在：{template_path}", parent=self)
            return
        if not open_folder_in_system(template_path):
            messagebox.showwarning("提示", f"无法打开模板：{template_path}", parent=self)

    def create_template_file(self):
        dialog = NewTemplateFileDialog(self, self.get_template_files())
        self.wait_window(dialog)
        if not dialog.result:
            return
        data = dialog.result
        new_name = str(data.get("new_name", "") or "").strip()
        copy_from = str(data.get("copy_from", "") or "").strip()
        if not copy_from:
            messagebox.showwarning("提示", "请选择一个已有模板作为复制来源。", parent=self)
            return
        source = CONFIG.sop_template_dir / copy_from
        target = CONFIG.sop_template_dir / new_name
        if not source.exists():
            messagebox.showwarning("提示", f"来源模板不存在：{source}", parent=self)
            return
        if target.exists():
            messagebox.showwarning("提示", f"目标模板已存在：{target.name}", parent=self)
            return
        shutil.copy2(source, target)
        tip = f"已创建模板：{target.name}\n\n下一步：请点“新增规则”把关键词保存到 template_keywords.json。"
        if not is_template_name_standard(target.name):
            tip += f"\n\n命名建议：推荐改成 {normalize_template_name_suggestion(target.name)}"
        messagebox.showinfo("成功", tip, parent=self)
        self.refresh_tree()
        try:
            open_folder_in_system(target)
        except Exception:
            pass

    def add_rule(self):
        dialog = TemplateRuleDialog(self, self.get_template_files())
        self.wait_window(dialog)
        if not dialog.result:
            return
        rule = sanitize_template_rule(dialog.result, len(self.rules))
        if rule.get("is_default"):
            for item in self.rules:
                item["is_default"] = False
        self.rules.append(rule)
        self.refresh_tree()

    def edit_rule(self):
        idx = self.get_selected_index()
        if idx is None:
            messagebox.showwarning("提示", "请先选择一条规则。", parent=self)
            return
        dialog = TemplateRuleDialog(self, self.get_template_files(), rule=self.rules[idx])
        self.wait_window(dialog)
        if not dialog.result:
            return
        rule = sanitize_template_rule(dialog.result, idx)
        if rule.get("is_default"):
            for item in self.rules:
                item["is_default"] = False
        self.rules[idx] = rule
        self.refresh_tree()
        self.tree.selection_set(str(idx))

    def delete_rule(self):
        idx = self.get_selected_index()
        if idx is None:
            messagebox.showwarning("提示", "请先选择一条规则。", parent=self)
            return
        if not messagebox.askyesno("确认删除", "确定删除选中的模板规则吗？", parent=self):
            return
        self.rules.pop(idx)
        if self.rules and not any(item.get("is_default") for item in self.rules):
            self.rules[-1]["is_default"] = True
        self.refresh_tree()

    def move_rule(self, direction: int):
        idx = self.get_selected_index()
        if idx is None:
            messagebox.showwarning("提示", "请先选择一条规则。", parent=self)
            return
        new_idx = idx + int(direction)
        if new_idx < 0 or new_idx >= len(self.rules):
            return
        self.rules[idx], self.rules[new_idx] = self.rules[new_idx], self.rules[idx]
        self.refresh_tree()
        self.tree.selection_set(str(new_idx))

    def set_default_rule(self):
        idx = self.get_selected_index()
        if idx is None:
            messagebox.showwarning("提示", "请先选择一条规则。", parent=self)
            return
        for item in self.rules:
            item["is_default"] = False
        self.rules[idx]["is_default"] = True
        self.refresh_tree()
        self.tree.selection_set(str(idx))

    def save_rules(self):
        try:
            issues = collect_template_rule_issues(self.rules)
            if issues["missing_templates"]:
                raise FileNotFoundError("以下规则引用了不存在的模板文件：\n- " + "\n- ".join(issues["missing_templates"]))

            warning_msgs = []
            if issues["naming_warnings"]:
                warning_msgs.append("模板命名建议：\n- " + "\n- ".join(issues["naming_warnings"][:10]))
            if issues["empty_keywords"]:
                warning_msgs.append("关键词提示：\n- " + "\n- ".join(issues["empty_keywords"][:10]))
            if issues["duplicate_templates"]:
                warning_msgs.append("重复引用提示：\n- " + "\n- ".join(issues["duplicate_templates"][:10]))

            if warning_msgs:
                proceed = messagebox.askyesno("保存前提示", "\n\n".join(warning_msgs) + "\n\n是否继续保存？", parent=self)
                if not proceed:
                    return

            path = save_template_registry(self.rules)
            self.rules = load_template_registry(auto_create=False)
            self.refresh_tree()
            messagebox.showinfo("保存成功", f"模板规则已保存：\n{path}", parent=self)
            if callable(self.on_saved):
                self.on_saved()
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc), parent=self)


class SopRunnerGUI:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        self.root.geometry("1620x1020")
        self.root.minsize(1420, 900)

        self.is_running = False
        self.is_scanning = False
        self.is_retrying = False
        self.completion_records = []
        self.preview_mails = []
        self.ref_row_map = {}
        self.ref_status_cache = {}
        self.output_file_items = []
        self.output_file_set = set()
        self.progress_records = []
        self.generated_output_files = []
        self.current_step_key = ""
        self.log_records = []
        self.precheck_results = []
        self.current_log_mode = "all"
        self.retry_subject_snapshot_map = {}
        self.retry_mail_snapshot_map = {}
        self.ref_row_meta = {}

        self.base_dir_var = tk.StringVar(value=str(CONFIG.base_dir))
        self.folder_var = tk.StringVar(value=CONFIG.outlook_folder_name)
        self.config_path_var = tk.StringVar(value=str(CONFIG.base_dir / GUI_CONFIG_FILE_NAME))
        self.log_keyword_var = tk.StringVar(value="")

        self.unread_only_var = tk.BooleanVar(value=CONFIG.unread_only)
        self.only_latest_var = tk.BooleanVar(value=CONFIG.only_latest_mail)
        self.only_today_var = tk.BooleanVar(value=CONFIG.process_only_today)
        self.mark_after_var = tk.BooleanVar(value=CONFIG.mark_after_process)
        self.keep_unread_var = tk.BooleanVar(value=CONFIG.keep_unread_after_process)
        self.step_log_var = tk.BooleanVar(value=CONFIG.mail_step_log)
        self.preload_var = tk.BooleanVar(value=CONFIG.preload_mail_content)
        self.rename_subject_var = tk.BooleanVar(value=CONFIG.rename_mail_subject_after_process)
        self.auto_open_output_var = tk.BooleanVar(value=CONFIG.auto_open_output_dir_after_run)

        self.status_var = tk.StringVar(value="就绪")
        self.current_step_var = tk.StringVar(value="当前步骤：待机")
        self.version_var = tk.StringVar(value=f"当前版本：v{APP_VERSION}")
        self.update_status_var = tk.StringVar(value="更新状态：未检查")
        self.update_info = None
        self.is_checking_update = False
        self.is_downloading_update = False

        self.stats_vars = {
            "scanned_mails": tk.StringVar(value="0"),
            "recognized_refs": tk.StringVar(value="0"),
            "success_refs": tk.StringVar(value="0"),
            "failed_refs": tk.StringVar(value="0"),
            "generated_files": tk.StringVar(value="0"),
            "completion_records": tk.StringVar(value="0"),
        }

        self.preview_vars = {
            "subject": tk.StringVar(value=""),
            "mail_type": tk.StringVar(value=""),
            "received_time": tk.StringVar(value=""),
            "change_date": tk.StringVar(value=""),
            "modifier": tk.StringVar(value=""),
            "refs": tk.StringVar(value=""),
            "product_name": tk.StringVar(value=""),
            "excel_path": tk.StringVar(value=""),
            "filter_reason": tk.StringVar(value=""),
        }

        self._build_ui()
        startup_payload, startup_path, startup_error = auto_load_startup_config()
        if startup_payload:
            self.load_config_into_ui(startup_payload)
            self.status_var.set(f"已自动加载配置：{startup_path}")
        else:
            self.load_config_into_ui(config_to_dict())
            if startup_error and startup_path:
                self.status_var.set(f"自动加载配置失败：{Path(startup_path).name}")
            else:
                self.status_var.set("就绪")
        self.refresh_precheck_panel([])
        self.root.after(1200, self.auto_check_updates_on_startup)
        if startup_error and startup_path:
            self.root.after(150, lambda: messagebox.showwarning("自动加载配置失败", f"启动时自动加载配置失败：\n{startup_path}\n\n原因：{startup_error}"))

    # -------------------------
    # UI 构建
    # -------------------------
    def _build_ui(self):
        main = ttk.Frame(self.root, padding=12)
        main.pack(fill="both", expand=True)

        title = ttk.Label(main, text="SOP 新建邮件一键运行工具（增强完整版）", font=("Microsoft YaHei UI", 17, "bold"))
        title.pack(anchor="w", pady=(0, 10))

        self.config_frame = ttk.LabelFrame(main, text="运行配置", padding=12)
        self.config_frame.pack(fill="x")

        row1 = ttk.Frame(self.config_frame)
        row1.pack(fill="x", pady=4)
        ttk.Label(row1, text="BASE_DIR", width=16).pack(side="left")
        self.base_dir_entry = ttk.Entry(row1, textvariable=self.base_dir_var)
        self.base_dir_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.base_dir_btn = ttk.Button(row1, text="选择目录", command=self.choose_base_dir)
        self.base_dir_btn.pack(side="left")

        row2 = ttk.Frame(self.config_frame)
        row2.pack(fill="x", pady=4)
        ttk.Label(row2, text="Outlook 文件夹", width=16).pack(side="left")
        self.folder_entry = ttk.Entry(row2, textvariable=self.folder_var, width=24)
        self.folder_entry.pack(side="left", padx=(0, 12))
        ttk.Label(row2, text="配置文件", width=10).pack(side="left")
        self.config_entry = ttk.Entry(row2, textvariable=self.config_path_var)
        self.config_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.config_browse_btn = ttk.Button(row2, text="浏览", command=self.choose_config_file)
        self.config_browse_btn.pack(side="left")

        options = ttk.Frame(self.config_frame)
        options.pack(fill="x", pady=(8, 0))
        self.checkbuttons = []

        def add_cb(text, var, row, column):
            cb = ttk.Checkbutton(options, text=text, variable=var)
            cb.grid(row=row, column=column, sticky="w", padx=8, pady=4)
            self.checkbuttons.append(cb)

        add_cb("只处理未读邮件", self.unread_only_var, 0, 0)
        add_cb("只取最新一封", self.only_latest_var, 0, 1)
        add_cb("只处理今天邮件", self.only_today_var, 0, 2)
        add_cb("处理后标记分类", self.mark_after_var, 1, 0)
        add_cb("处理后保持未读", self.keep_unread_var, 1, 1)
        add_cb("打印详细步骤日志", self.step_log_var, 1, 2)
        add_cb("预加载邮件内容", self.preload_var, 2, 0)
        add_cb("完成后自动打开输出目录", self.auto_open_output_var, 2, 1)
        add_cb("完成后自动重命名邮件主题", self.rename_subject_var, 2, 2)

        stat_frame = ttk.LabelFrame(main, text="统计面板", padding=10)
        stat_frame.pack(fill="x", pady=(10, 0))
        stat_specs = [
            ("已扫描邮件", "scanned_mails"),
            ("识别REF总数", "recognized_refs"),
            ("成功REF", "success_refs"),
            ("失败REF", "failed_refs"),
            ("输出文件", "generated_files"),
            ("完成记录", "completion_records"),
        ]
        for idx, (label, key) in enumerate(stat_specs):
            card = ttk.Frame(stat_frame, padding=(8, 4))
            card.grid(row=0, column=idx, sticky="nsew", padx=6)
            stat_frame.columnconfigure(idx, weight=1)
            ttk.Label(card, text=label, font=("Microsoft YaHei UI", 9)).pack(anchor="center")
            ttk.Label(card, textvariable=self.stats_vars[key], font=("Segoe UI", 16, "bold")).pack(anchor="center")

        action_frame = ttk.Frame(main)
        action_frame.pack(fill="x", pady=10)
        self.scan_btn = ttk.Button(action_frame, text="扫描邮件预览", command=self.scan_preview_clicked)
        self.scan_btn.pack(side="left")
        self.run_btn = ttk.Button(action_frame, text="一键运行", command=self.run_clicked)
        self.run_btn.pack(side="left", padx=(8, 0))
        self.validate_btn = ttk.Button(action_frame, text="预检查 / 校验", command=self.validate_clicked)
        self.validate_btn.pack(side="left", padx=(8, 0))
        self.save_cfg_btn = ttk.Button(action_frame, text="保存配置", command=self.save_config_clicked)
        self.save_cfg_btn.pack(side="left", padx=(8, 0))
        self.load_cfg_btn = ttk.Button(action_frame, text="加载配置", command=self.load_config_clicked)
        self.load_cfg_btn.pack(side="left", padx=(8, 0))
        self.template_mgr_btn = ttk.Button(action_frame, text="模板管理", command=self.open_template_manager)
        self.template_mgr_btn.pack(side="left", padx=(8, 0))
        self.check_update_btn = ttk.Button(action_frame, text="检查更新", command=self.check_update_clicked)
        self.check_update_btn.pack(side="left", padx=(8, 0))
        self.install_update_btn = ttk.Button(action_frame, text="下载安装更新", command=self.download_and_install_update_clicked)
        self.install_update_btn.pack(side="left", padx=(8, 0))
        self.open_out_btn = ttk.Button(action_frame, text="打开输出目录", command=self.open_output_dir)
        self.open_out_btn.pack(side="left", padx=(8, 0))
        self.clear_log_btn = ttk.Button(action_frame, text="清空日志窗口", command=self.clear_log)
        self.clear_log_btn.pack(side="left", padx=(8, 0))
        ttk.Label(action_frame, textvariable=self.version_var).pack(side="right", padx=(12, 0))
        ttk.Label(action_frame, textvariable=self.update_status_var).pack(side="right", padx=(12, 0))
        ttk.Label(action_frame, textvariable=self.status_var).pack(side="right")

        notebook = ttk.Notebook(main)
        notebook.pack(fill="both", expand=True)

        preview_tab = ttk.Frame(notebook, padding=8)
        process_tab = ttk.Frame(notebook, padding=8)
        log_tab = ttk.Frame(notebook, padding=8)
        notebook.add(preview_tab, text="邮件识别结果预览")
        notebook.add(process_tab, text="REF明细 / 输出")
        notebook.add(log_tab, text="日志 / 完成记录")

        self._build_preview_tab(preview_tab)
        self._build_process_tab(process_tab)
        self._build_log_tab(log_tab)

    def _build_preview_tab(self, parent):
        top = ttk.LabelFrame(parent, text="扫描结果", padding=8)
        top.pack(fill="both", expand=True)

        columns = ("status", "reason", "received", "subject", "refs", "modifier", "change_date", "attach")
        self.preview_tree = ttk.Treeview(top, columns=columns, show="headings", height=9)
        self.preview_tree.heading("status", text="状态")
        self.preview_tree.heading("reason", text="过滤原因/说明")
        self.preview_tree.heading("received", text="接收时间")
        self.preview_tree.heading("subject", text="邮件主题")
        self.preview_tree.heading("refs", text="REF")
        self.preview_tree.heading("modifier", text="修改人")
        self.preview_tree.heading("change_date", text="更新日期")
        self.preview_tree.heading("attach", text="附件")
        self.preview_tree.column("status", width=80, anchor="center")
        self.preview_tree.column("reason", width=220, anchor="w")
        self.preview_tree.column("received", width=140, anchor="center")
        self.preview_tree.column("subject", width=420)
        self.preview_tree.column("refs", width=140, anchor="center")
        self.preview_tree.column("modifier", width=120, anchor="center")
        self.preview_tree.column("change_date", width=100, anchor="center")
        self.preview_tree.column("attach", width=180)
        self.preview_tree.pack(side="left", fill="both", expand=True)
        self.preview_tree.bind("<<TreeviewSelect>>", self.on_preview_tree_select)

        scrollbar = ttk.Scrollbar(top, orient="vertical", command=self.preview_tree.yview)
        scrollbar.pack(side="right", fill="y")
        self.preview_tree.configure(yscrollcommand=scrollbar.set)

        detail = ttk.LabelFrame(parent, text="识别详情预览", padding=8)
        detail.pack(fill="both", expand=True, pady=(10, 0))

        summary = ttk.Frame(detail)
        summary.pack(fill="x")
        summary_fields = [
            ("主题", "subject"),
            ("邮件类型", "mail_type"),
            ("接收时间", "received_time"),
            ("更新日期", "change_date"),
            ("修改人", "modifier"),
            ("识别REF", "refs"),
            ("产品名", "product_name"),
            ("过滤原因", "filter_reason"),
            ("Excel附件", "excel_path"),
        ]
        for idx, (label, key) in enumerate(summary_fields):
            row = idx // 2
            col = (idx % 2) * 2
            ttk.Label(summary, text=label, width=12).grid(row=row, column=col, sticky="w", padx=4, pady=4)
            ttk.Label(summary, textvariable=self.preview_vars[key], relief="groove", anchor="w").grid(row=row, column=col + 1, sticky="ew", padx=4, pady=4)
        summary.columnconfigure(1, weight=1)
        summary.columnconfigure(3, weight=1)

        body_frame = ttk.Frame(detail)
        body_frame.pack(fill="both", expand=True, pady=(8, 0))

        left = ttk.LabelFrame(body_frame, text="邮件正文预览", padding=6)
        left.pack(side="left", fill="both", expand=True)
        self.preview_body_text = tk.Text(left, wrap="word", height=11, font=("Consolas", 10), state="disabled")
        self.preview_body_text.pack(side="left", fill="both", expand=True)
        left_scroll = ttk.Scrollbar(left, orient="vertical", command=self.preview_body_text.yview)
        left_scroll.pack(side="right", fill="y")
        self.preview_body_text.configure(yscrollcommand=left_scroll.set)

        right = ttk.LabelFrame(body_frame, text="识别JSON / 附件明细", padding=6)
        right.pack(side="left", fill="both", expand=True, padx=(10, 0))
        self.preview_json_text = tk.Text(right, wrap="word", height=11, font=("Consolas", 10), state="disabled")
        self.preview_json_text.pack(side="left", fill="both", expand=True)
        right_scroll = ttk.Scrollbar(right, orient="vertical", command=self.preview_json_text.yview)
        right_scroll.pack(side="right", fill="y")
        self.preview_json_text.configure(yscrollcommand=right_scroll.set)

        precheck = ttk.LabelFrame(parent, text="预检查面板（运行前自动检查）", padding=8)
        precheck.pack(fill="both", expand=False, pady=(10, 0))
        toolbar = ttk.Frame(precheck)
        toolbar.pack(fill="x", pady=(0, 6))
        self.precheck_btn = ttk.Button(toolbar, text="刷新预检查", command=self.validate_clicked)
        self.precheck_btn.pack(side="left")
        ttk.Label(toolbar, text="运行前会自动执行一次预检查，失败项会阻止任务启动。").pack(side="left", padx=12)

        pre_cols = ("item", "status", "detail")
        self.precheck_tree = ttk.Treeview(precheck, columns=pre_cols, show="headings", height=6)
        self.precheck_tree.heading("item", text="检查项")
        self.precheck_tree.heading("status", text="状态")
        self.precheck_tree.heading("detail", text="详情")
        self.precheck_tree.column("item", width=180, anchor="center")
        self.precheck_tree.column("status", width=90, anchor="center")
        self.precheck_tree.column("detail", width=980, anchor="w")
        self.precheck_tree.tag_configure("pass", background="#eaf8ea")
        self.precheck_tree.tag_configure("warn", background="#fff8db")
        self.precheck_tree.tag_configure("fail", background="#fdeaea")
        self.precheck_tree.pack(side="left", fill="both", expand=True)
        pre_scroll = ttk.Scrollbar(precheck, orient="vertical", command=self.precheck_tree.yview)
        pre_scroll.pack(side="right", fill="y")
        self.precheck_tree.configure(yscrollcommand=pre_scroll.set)

    def _build_process_tab(self, parent):
        step_frame = ttk.LabelFrame(parent, text="当前处理步骤高亮", padding=8)
        step_frame.pack(fill="x")

        header = ttk.Frame(step_frame)
        header.pack(fill="x", pady=(0, 8))
        ttk.Label(header, textvariable=self.current_step_var, font=("Microsoft YaHei UI", 10, "bold")).pack(side="left")
        ttk.Button(header, text="重置步骤高亮", command=self.reset_step_highlight).pack(side="right")

        self.step_label_frame = tk.Frame(step_frame, bg="#f0f0f0")
        self.step_label_frame.pack(fill="x")
        self.step_labels = {}
        for step_key, step_text in STEP_DEFINITIONS:
            lbl = tk.Label(
                self.step_label_frame,
                text=step_text,
                bg="#e9ecef",
                fg="#444444",
                relief="groove",
                padx=12,
                pady=8,
                font=("Microsoft YaHei UI", 9, "bold"),
            )
            lbl.pack(side="left", padx=4, pady=4, fill="x", expand=True)
            self.step_labels[step_key] = lbl

        ref_frame = ttk.LabelFrame(parent, text="REF 明细表格", padding=8)
        ref_frame.pack(fill="both", expand=True, pady=(10, 0))

        ref_toolbar = ttk.Frame(ref_frame)
        ref_toolbar.pack(fill="x", pady=(0, 6))
        ttk.Button(ref_toolbar, text="清空REF表格", command=self.clear_ref_table).pack(side="left")
        ttk.Button(ref_toolbar, text="复制选中输出路径", command=self.copy_selected_ref_output).pack(side="left", padx=(8, 0))
        self.retry_selected_btn = ttk.Button(ref_toolbar, text="重试选中失败REF", command=self.retry_selected_failed_ref)
        self.retry_selected_btn.pack(side="left", padx=(8, 0))
        self.retry_all_btn = ttk.Button(ref_toolbar, text="重试全部失败REF", command=self.retry_all_failed_refs)
        self.retry_all_btn.pack(side="left", padx=(8, 0))

        ref_columns = ("subject", "ref", "status", "version", "output_file", "message")
        self.ref_tree = ttk.Treeview(ref_frame, columns=ref_columns, show="headings", height=13)
        headings = {
            "subject": "邮件主题",
            "ref": "REF",
            "status": "状态",
            "version": "版本",
            "output_file": "输出文件",
            "message": "备注/错误",
        }
        widths = {
            "subject": 300,
            "ref": 90,
            "status": 90,
            "version": 80,
            "output_file": 360,
            "message": 360,
        }
        for col in ref_columns:
            self.ref_tree.heading(col, text=headings[col])
            self.ref_tree.column(col, width=widths[col], anchor="w")
        self.ref_tree.tag_configure("running", background="#e9f2ff")
        self.ref_tree.tag_configure("success", background="#eaf8ea")
        self.ref_tree.tag_configure("error", background="#fdeaea")
        self.ref_tree.pack(side="left", fill="both", expand=True)
        self.ref_tree.bind("<Double-Button-1>", self.on_ref_tree_double_click)

        ref_scroll = ttk.Scrollbar(ref_frame, orient="vertical", command=self.ref_tree.yview)
        ref_scroll.pack(side="right", fill="y")
        self.ref_tree.configure(yscrollcommand=ref_scroll.set)

        output_frame = ttk.LabelFrame(parent, text="输出文件快捷按钮", padding=8)
        output_frame.pack(fill="x", pady=(10, 0))

        output_toolbar = ttk.Frame(output_frame)
        output_toolbar.pack(fill="x", pady=(0, 6))
        ttk.Button(output_toolbar, text="打开选中文件", command=self.open_selected_output_file).pack(side="left")
        ttk.Button(output_toolbar, text="打开所在目录", command=self.open_selected_output_folder).pack(side="left", padx=(8, 0))
        ttk.Button(output_toolbar, text="复制选中路径", command=self.copy_selected_output_path).pack(side="left", padx=(8, 0))
        ttk.Button(output_toolbar, text="清空输出列表", command=self.clear_output_files).pack(side="left", padx=(8, 0))

        self.output_list = tk.Listbox(output_frame, height=6, font=("Consolas", 10))
        self.output_list.pack(side="left", fill="both", expand=True)
        self.output_list.bind("<Double-Button-1>", lambda _event: self.open_selected_output_file())
        out_scroll = ttk.Scrollbar(output_frame, orient="vertical", command=self.output_list.yview)
        out_scroll.pack(side="right", fill="y")
        self.output_list.configure(yscrollcommand=out_scroll.set)

    def _build_log_tab(self, parent):
        upper = ttk.Frame(parent)
        upper.pack(fill="both", expand=True)

        progress_frame = ttk.LabelFrame(upper, text="REF 处理进度（逐条滚动）", padding=8)
        progress_frame.pack(fill="both", expand=True)
        progress_toolbar = ttk.Frame(progress_frame)
        progress_toolbar.pack(fill="x", pady=(0, 6))
        ttk.Button(progress_toolbar, text="清空进度", command=self.clear_progress).pack(side="left")

        self.progress_text = tk.Text(progress_frame, wrap="word", height=9, font=("Consolas", 10), state="disabled")
        self.progress_text.pack(side="left", fill="both", expand=True)
        self.progress_text.tag_configure("running", foreground="#1f4e79")
        self.progress_text.tag_configure("success", foreground="#008000")
        self.progress_text.tag_configure("error", foreground="#cc0000")
        self.progress_text.tag_configure("summary", foreground="#444444")
        progress_scrollbar = ttk.Scrollbar(progress_frame, orient="vertical", command=self.progress_text.yview)
        progress_scrollbar.pack(side="right", fill="y")
        self.progress_text.configure(yscrollcommand=progress_scrollbar.set)

        lower = ttk.Frame(parent)
        lower.pack(fill="both", expand=True, pady=(10, 0))

        log_frame = ttk.LabelFrame(lower, text="运行日志（支持关键字筛选 / 错误高亮）", padding=8)
        log_frame.pack(side="left", fill="both", expand=True)

        filter_bar = ttk.Frame(log_frame)
        filter_bar.pack(fill="x", pady=(0, 6))
        ttk.Label(filter_bar, text="关键字").pack(side="left")
        self.log_filter_entry = ttk.Entry(filter_bar, textvariable=self.log_keyword_var, width=24)
        self.log_filter_entry.pack(side="left", padx=(6, 8))
        self.log_filter_entry.bind("<Return>", lambda _event: self.apply_log_filter("all"))
        ttk.Button(filter_bar, text="应用", command=lambda: self.apply_log_filter("all")).pack(side="left")
        ttk.Button(filter_bar, text="全部", command=lambda: self.apply_log_filter("all")).pack(side="left", padx=(8, 0))
        ttk.Button(filter_bar, text="仅 Error", command=lambda: self.apply_log_filter("error")).pack(side="left", padx=(8, 0))
        ttk.Button(filter_bar, text="当前邮件", command=lambda: self.apply_log_filter("current_mail")).pack(side="left", padx=(8, 0))
        ttk.Button(filter_bar, text="当前 REF", command=lambda: self.apply_log_filter("current_ref")).pack(side="left", padx=(8, 0))
        ttk.Button(filter_bar, text="清空筛选", command=self.clear_log_filter).pack(side="left", padx=(8, 0))

        self.log_text = tk.Text(log_frame, wrap="word", state="disabled", font=("Consolas", 10))
        self.log_text.pack(side="left", fill="both", expand=True)
        self.log_text.tag_configure("error", foreground="#cc0000")
        self.log_text.tag_configure("keyword", background="#fff2a8")
        self.log_text.tag_configure("mail_hit", background="#ddeeff")
        self.log_text.tag_configure("ref_hit", background="#d8f3dc")
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scrollbar.set)

        record_frame = ttk.LabelFrame(lower, text="建立完成记录", padding=8)
        record_frame.pack(side="left", fill="both", expand=True, padx=(10, 0))
        record_toolbar = ttk.Frame(record_frame)
        record_toolbar.pack(fill="x", pady=(0, 6))
        ttk.Button(record_toolbar, text="复制完成记录", command=self.copy_selected_record).pack(side="left")
        ttk.Button(record_toolbar, text="清空完成记录", command=self.clear_records).pack(side="left", padx=8)
        self.record_list = tk.Listbox(record_frame, font=("Microsoft YaHei UI", 10))
        self.record_list.pack(side="left", fill="both", expand=True)
        record_scrollbar = ttk.Scrollbar(record_frame, orient="vertical", command=self.record_list.yview)
        record_scrollbar.pack(side="right", fill="y")
        self.record_list.configure(yscrollcommand=record_scrollbar.set)

    # -------------------------
    # 配置读写
    # -------------------------
    def load_config_into_ui(self, payload: dict):
        self.base_dir_var.set(str(payload.get("base_dir", CONFIG.base_dir)))
        self.folder_var.set(str(payload.get("outlook_folder_name", CONFIG.outlook_folder_name)))
        default_cfg = Path(str(payload.get("base_dir", CONFIG.base_dir))) / GUI_CONFIG_FILE_NAME
        self.config_path_var.set(str(payload.get("config_file", self.config_path_var.get() or default_cfg)))
        self.unread_only_var.set(bool(payload.get("unread_only", CONFIG.unread_only)))
        self.only_latest_var.set(bool(payload.get("only_latest_mail", CONFIG.only_latest_mail)))
        self.only_today_var.set(bool(payload.get("process_only_today", CONFIG.process_only_today)))
        self.mark_after_var.set(bool(payload.get("mark_after_process", CONFIG.mark_after_process)))
        self.keep_unread_var.set(bool(payload.get("keep_unread_after_process", CONFIG.keep_unread_after_process)))
        self.step_log_var.set(bool(payload.get("mail_step_log", CONFIG.mail_step_log)))
        self.preload_var.set(bool(payload.get("preload_mail_content", CONFIG.preload_mail_content)))
        self.rename_subject_var.set(bool(payload.get("rename_mail_subject_after_process", CONFIG.rename_mail_subject_after_process)))
        self.auto_open_output_var.set(bool(payload.get("auto_open_output_dir_after_run", CONFIG.auto_open_output_dir_after_run)))

    def choose_base_dir(self):
        folder = filedialog.askdirectory(title="选择 BASE_DIR")
        if folder:
            self.base_dir_var.set(folder)
            default_cfg = Path(folder) / GUI_CONFIG_FILE_NAME
            if not self.config_path_var.get().strip():
                self.config_path_var.set(str(default_cfg))

    def choose_config_file(self):
        file_path = filedialog.asksaveasfilename(
            title="选择配置文件",
            defaultextension=".json",
            initialfile=GUI_CONFIG_FILE_NAME,
            filetypes=[("JSON Files", "*.json"), ("All Files", "*.*")],
        )
        if file_path:
            self.config_path_var.set(file_path)

    def save_config_clicked(self):
        try:
            self.apply_config_from_ui()
            target = Path(self.config_path_var.get().strip() or (CONFIG.base_dir / GUI_CONFIG_FILE_NAME))
            payload = config_to_dict()
            payload["config_file"] = str(target)
            target.parent.mkdir(parents=True, exist_ok=True)
            with open(target, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            save_last_config_path(target)
            self.config_path_var.set(str(target))
            self.status_var.set("配置已保存")
            messagebox.showinfo("保存成功", f"配置已保存到：\n{target}")
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc))

    def load_config_clicked(self):
        try:
            target = self.config_path_var.get().strip()
            if not target:
                target = filedialog.askopenfilename(
                    title="加载配置文件",
                    filetypes=[("JSON Files", "*.json"), ("All Files", "*.*")],
                )
            if not target:
                return
            payload = load_config_from_file(target)
            payload["config_file"] = str(target)
            save_last_config_path(target)
            self.load_config_into_ui(payload)
            self.status_var.set("配置已加载")
            messagebox.showinfo("加载成功", f"配置已加载：\n{target}")
        except Exception as exc:
            messagebox.showerror("加载失败", str(exc))

    def apply_config_from_ui(self):
        CONFIG.base_dir = Path(self.base_dir_var.get().strip())
        CONFIG.outlook_folder_name = self.folder_var.get().strip() or "Inbox"
        CONFIG.unread_only = bool(self.unread_only_var.get())
        CONFIG.only_latest_mail = bool(self.only_latest_var.get())
        CONFIG.process_only_today = bool(self.only_today_var.get())
        CONFIG.mark_after_process = bool(self.mark_after_var.get())
        CONFIG.keep_unread_after_process = bool(self.keep_unread_var.get())
        CONFIG.mail_step_log = bool(self.step_log_var.get())
        CONFIG.preload_mail_content = bool(self.preload_var.get())
        CONFIG.rename_mail_subject_after_process = bool(self.rename_subject_var.get())
        CONFIG.auto_open_output_dir_after_run = bool(self.auto_open_output_var.get())
        if not self.config_path_var.get().strip():
            self.config_path_var.set(str(CONFIG.base_dir / GUI_CONFIG_FILE_NAME))

    # -------------------------
    # 基础 UI 动作
    # -------------------------
    def ensure_gui_logging(self):
        if not LOGGER.handlers:
            setup_logging_for_gui(self.log_text, callback=self.on_log_record)

    def set_running_controls(self, running: bool):
        state = "disabled" if running else "normal"
        widgets = [
            self.base_dir_entry,
            self.base_dir_btn,
            self.folder_entry,
            self.config_entry,
            self.config_browse_btn,
            self.scan_btn,
            self.run_btn,
            self.validate_btn,
            self.save_cfg_btn,
            self.load_cfg_btn,
            self.template_mgr_btn,
            self.check_update_btn,
            self.install_update_btn,
            self.open_out_btn,
            self.clear_log_btn,
            self.precheck_btn,
        ] + list(self.checkbuttons)
        for widget in widgets:
            try:
                widget.configure(state=state)
            except Exception:
                pass
        if not running:
            try:
                self.retry_selected_btn.configure(state="normal")
                self.retry_all_btn.configure(state="normal")
            except Exception:
                pass
        else:
            try:
                self.retry_selected_btn.configure(state="disabled")
                self.retry_all_btn.configure(state="disabled")
            except Exception:
                pass

    def auto_check_updates_on_startup(self):
        if not AUTO_CHECK_UPDATES or self.is_running or self.is_retrying or self.is_checking_update:
            return
        self.start_check_update(show_no_update_message=False)

    def ensure_update_repo_configured(self):
        repo = str(GITHUB_REPO or "").strip()
        if not repo or "YOUR_GITHUB_REPO" in repo.upper():
            raise ValueError("请先在 version.py 中把 GITHUB_REPO 改成你的 GitHub 仓库，例如：yourname/yourrepo")
        return repo

    def check_update_clicked(self):
        if self.is_checking_update:
            messagebox.showinfo("检查更新", "正在检查更新，请稍候。")
            return
        try:
            self.ensure_update_repo_configured()
        except Exception as exc:
            messagebox.showerror("检查更新", str(exc))
            return
        self.start_check_update(show_no_update_message=True)

    def start_check_update(self, show_no_update_message: bool):
        self.is_checking_update = True
        self.update_status_var.set("更新状态：检查中...")
        worker = threading.Thread(target=self._check_update_task, args=(show_no_update_message,), daemon=True)
        worker.start()

    def _check_update_task(self, show_no_update_message: bool):
        try:
            latest = fetch_latest_release(GITHUB_REPO, current_version=APP_VERSION, asset_name_hint=RELEASE_ASSET_NAME)
            self.update_info = latest
            has_update = is_newer_version(APP_VERSION, latest.version)

            def on_done():
                self.is_checking_update = False
                if has_update:
                    self.update_status_var.set(f"更新状态：发现 v{latest.version}")
                    message = [
                        f"发现新版本：v{latest.version}",
                        f"当前版本：v{APP_VERSION}",
                    ]
                    if latest.asset_name:
                        message.append(f"安装包：{latest.asset_name}")
                    if latest.body:
                        body_text = latest.body.strip()
                        if len(body_text) > 600:
                            body_text = body_text[:600] + "..."
                        message.append("")
                        message.append("更新说明：")
                        message.append(body_text)
                    proceed = messagebox.askyesno("发现新版本", "\n".join(message) + "\n\n是否现在下载并安装？")
                    if proceed:
                        self.download_and_install_update_clicked()
                else:
                    self.update_status_var.set("更新状态：已是最新版")
                    if show_no_update_message:
                        messagebox.showinfo("检查更新", f"当前已是最新版本：v{APP_VERSION}")
        except Exception as exc:
            def on_error():
                self.is_checking_update = False
                self.update_status_var.set("更新状态：检查失败")
                if show_no_update_message:
                    messagebox.showerror("检查更新失败", str(exc))
            self.root.after(0, on_error)
            return
        self.root.after(0, on_done)

    def download_and_install_update_clicked(self):
        if self.is_downloading_update:
            messagebox.showinfo("更新", "更新包正在下载，请稍候。")
            return
        try:
            self.ensure_update_repo_configured()
        except Exception as exc:
            messagebox.showerror("更新", str(exc))
            return
        if self.update_info is None or not is_newer_version(APP_VERSION, getattr(self.update_info, 'version', APP_VERSION)):
            self.start_check_update(show_no_update_message=False)
            messagebox.showinfo("更新", "已开始重新检查最新版本，请稍后再点一次“下载安装更新”。")
            return
        self.is_downloading_update = True
        self.update_status_var.set("更新状态：下载中...")
        worker = threading.Thread(target=self._download_and_install_update_task, daemon=True)
        worker.start()

    def _download_and_install_update_task(self):
        try:
            download_dir = CONFIG.base_dir / "updates"
            download_dir.mkdir(parents=True, exist_ok=True)
            installer_path = download_release_asset(self.update_info, download_dir)

            def on_done():
                self.is_downloading_update = False
                self.update_status_var.set(f"更新状态：已下载 {Path(installer_path).name}")
                proceed = messagebox.askyesno(
                    "更新包已下载",
                    f"更新包已下载到：\n{installer_path}\n\n点击“是”后将退出当前程序并启动安装包。是否继续？"
                )
                if not proceed:
                    return
                try:
                    launch_installer(installer_path)
                    self.root.after(300, self.root.destroy)
                except Exception as exc:
                    messagebox.showerror("启动安装包失败", str(exc))

            self.root.after(0, on_done)
        except Exception as exc:
            def on_error():
                self.is_downloading_update = False
                self.update_status_var.set("更新状态：下载失败")
                messagebox.showerror("下载更新失败", str(exc))
            self.root.after(0, on_error)

    def clear_text_widget(self, widget):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.configure(state="disabled")

    def set_text_widget_content(self, widget, text: str):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.insert("1.0", text)
        widget.configure(state="disabled")

    def clear_log(self):
        self.log_records.clear()
        self.clear_text_widget(self.log_text)
        self.status_var.set("已清空日志窗口")

    def clear_progress(self):
        self.progress_records.clear()
        self.clear_text_widget(self.progress_text)
        self.status_var.set("已清空REF处理进度")

    def clear_records(self):
        self.completion_records.clear()
        self.record_list.delete(0, "end")
        self.stats_vars["completion_records"].set("0")

    def clear_ref_table(self):
        self.ref_row_map.clear()
        self.ref_row_meta.clear()
        self.ref_status_cache.clear()
        for item in self.ref_tree.get_children():
            self.ref_tree.delete(item)
        self.stats_vars["success_refs"].set("0")
        self.stats_vars["failed_refs"].set("0")

    def clear_output_files(self):
        self.output_file_items.clear()
        self.output_file_set.clear()
        self.output_list.delete(0, "end")
        self.stats_vars["generated_files"].set("0")

    def append_progress_line(self, text: str, tag: str = "summary"):
        clean_text = str(text or "").strip()
        if not clean_text:
            return
        timestamp = datetime.now().strftime("%H:%M:%S")
        final_text = f"{timestamp} | {clean_text}\n"
        self.progress_records.append((tag, final_text))
        self.progress_text.configure(state="normal")
        self.progress_text.insert("end", final_text, tag)
        self.progress_text.see("end")
        self.progress_text.configure(state="disabled")

    def copy_selected_record(self):
        selection = self.record_list.curselection()
        if not selection:
            messagebox.showwarning("提示", "请先选择一条完成记录。")
            return
        value = self.record_list.get(selection[0])
        self.root.clipboard_clear()
        self.root.clipboard_append(value)
        self.status_var.set("已复制完成记录")

    def add_completion_record(self, text: str):
        clean_text = str(text or "").strip()
        if not clean_text:
            return
        timestamp = datetime.now().strftime("%H:%M:%S")
        final_text = f"{timestamp} | {clean_text}"
        self.completion_records.append(final_text)
        self.record_list.insert("end", final_text)
        self.record_list.see("end")
        self.stats_vars["completion_records"].set(str(len(self.completion_records)))
        self.status_var.set("已更新完成记录")

    def open_template_manager(self):
        try:
            self.apply_config_from_ui()
            ensure_dirs()
            TemplateManagerWindow(self.root, on_saved=self.on_template_rules_saved)
        except Exception as exc:
            messagebox.showerror("模板管理", str(exc))

    def on_template_rules_saved(self):
        try:
            self.refresh_precheck_panel(run_precheck_suite(self.preview_mails))
            self.status_var.set("模板规则已保存")
        except Exception:
            pass

    def open_output_dir(self):
        if open_folder_in_system(CONFIG.output_dir):
            self.status_var.set("已打开输出目录")
        else:
            messagebox.showwarning("提示", f"输出目录不存在或打开失败：{CONFIG.output_dir}")

    def copy_selected_ref_output(self):
        selection = self.ref_tree.selection()
        if not selection:
            messagebox.showwarning("提示", "请先选择一条REF记录。")
            return
        values = self.ref_tree.item(selection[0], "values")
        output_path = str(values[4] if len(values) > 4 else "").strip()
        if not output_path:
            messagebox.showwarning("提示", "当前记录没有输出路径。")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(output_path)
        self.status_var.set("已复制REF输出路径")

    def get_selected_output_path(self) -> str:
        selection = self.output_list.curselection()
        if not selection:
            return ""
        return str(self.output_list.get(selection[0]) or "").strip()

    def get_selected_ref_values(self):
        selection = self.ref_tree.selection()
        if not selection:
            return None
        return self.ref_tree.item(selection[0], "values")

    def copy_selected_output_path(self):
        output_path = self.get_selected_output_path()
        if not output_path:
            messagebox.showwarning("提示", "请先选择一个输出文件。")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(output_path)
        self.status_var.set("已复制输出文件路径")

    def _open_path_in_system(self, path: Path):
        if sys.platform.startswith("win"):
            os.startfile(str(path))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])

    def open_selected_output_file(self):
        output_path = self.get_selected_output_path()
        if not output_path:
            messagebox.showwarning("提示", "请先选择一个输出文件。")
            return
        path = Path(output_path)
        if not path.exists():
            messagebox.showwarning("提示", f"文件不存在：{path}")
            return
        try:
            self._open_path_in_system(path)
            self.status_var.set("已打开输出文件")
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))

    def open_selected_output_folder(self):
        output_path = self.get_selected_output_path()
        if not output_path:
            self.open_output_dir()
            return
        path = Path(output_path)
        folder = path.parent if path.exists() else CONFIG.output_dir
        if open_folder_in_system(folder):
            self.status_var.set("已打开输出文件所在目录")
        else:
            messagebox.showwarning("提示", f"目录不存在或打开失败：{folder}")

    def on_ref_tree_double_click(self, _event=None):
        values = self.get_selected_ref_values()
        if not values:
            return
        output_path = str(values[4] if len(values) > 4 else "").strip()
        if not output_path:
            messagebox.showwarning("提示", "该 REF 暂无输出文件可打开。")
            return
        path = Path(output_path)
        if not path.exists():
            messagebox.showwarning("提示", f"输出文件不存在：{path}")
            return
        try:
            self._open_path_in_system(path)
            self.status_var.set("已从 REF 表格打开输出文件")
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))

    # -------------------------
    # 统计与步骤高亮
    # -------------------------
    def refresh_scan_stats(self):
        matched_items = [item for item in self.preview_mails if str(item.get("diagnostic_status", "") or "") == "matched"]
        total_refs = sum(len(item.get("ref_list", []) or []) for item in matched_items)
        self.stats_vars["scanned_mails"].set(str(len(self.preview_mails)))
        self.stats_vars["recognized_refs"].set(str(total_refs))

    def add_output_file(self, output_path: str):
        clean_path = str(output_path or "").strip()
        if not clean_path or clean_path in self.output_file_set:
            return
        self.output_file_set.add(clean_path)
        self.output_file_items.append(clean_path)
        self.output_list.insert("end", clean_path)
        self.stats_vars["generated_files"].set(str(len(self.output_file_items)))

    def update_ref_status_counter(self, ref_key: str, new_status: str):
        if new_status not in {"success", "error"}:
            return
        old_status = self.ref_status_cache.get(ref_key)
        if old_status == new_status:
            return
        if old_status == "success":
            self.stats_vars["success_refs"].set(str(max(0, int(self.stats_vars["success_refs"].get()) - 1)))
        elif old_status == "error":
            self.stats_vars["failed_refs"].set(str(max(0, int(self.stats_vars["failed_refs"].get()) - 1)))

        if new_status == "success":
            self.stats_vars["success_refs"].set(str(int(self.stats_vars["success_refs"].get()) + 1))
        elif new_status == "error":
            self.stats_vars["failed_refs"].set(str(int(self.stats_vars["failed_refs"].get()) + 1))
        self.ref_status_cache[ref_key] = new_status

    def reset_step_highlight(self):
        self.current_step_key = ""
        self.current_step_var.set("当前步骤：待机")
        for key, _text in STEP_DEFINITIONS:
            self.step_labels[key].configure(bg="#e9ecef", fg="#444444")

    def update_step_highlight(self, step_key: str, detail: str = ""):
        step_key = str(step_key or "").strip()
        if step_key not in self.step_labels:
            return
        self.current_step_key = step_key
        current_idx = STEP_INDEX.get(step_key, -1)
        for key, _text in STEP_DEFINITIONS:
            idx = STEP_INDEX[key]
            if idx < current_idx:
                self.step_labels[key].configure(bg="#d7f5df", fg="#0f5132")
            elif idx == current_idx:
                self.step_labels[key].configure(bg="#cfe2ff", fg="#0a58ca")
            else:
                self.step_labels[key].configure(bg="#e9ecef", fg="#444444")
        label_text = dict(STEP_DEFINITIONS).get(step_key, step_key)
        self.current_step_var.set(f"当前步骤：{label_text}    {detail}".strip())

    # -------------------------
    # 日志筛选
    # -------------------------
    def on_log_record(self, payload: dict):
        self.log_records.append(dict(payload or {}))
        self.root.after(0, self.render_log_records)

    def clear_log_filter(self):
        self.current_log_mode = "all"
        self.log_keyword_var.set("")
        self.render_log_records()

    def get_current_mail_filter(self) -> str:
        preview_sel = self.preview_tree.selection()
        if preview_sel:
            try:
                idx = int(preview_sel[0])
                if 0 <= idx < len(self.preview_mails):
                    return str(self.preview_mails[idx].get("subject", "") or "").strip()
            except Exception:
                pass
        values = self.get_selected_ref_values()
        if values:
            return str(values[0] if len(values) > 0 else "").strip()
        return ""

    def get_current_ref_filter(self) -> str:
        values = self.get_selected_ref_values()
        if values:
            ref_text = str(values[1] if len(values) > 1 else "").strip()
            return normalize_code(ref_text)
        preview_sel = self.preview_tree.selection()
        if preview_sel:
            try:
                idx = int(preview_sel[0])
                refs = self.preview_mails[idx].get("ref_list", []) or []
                if refs:
                    return normalize_code(refs[0])
            except Exception:
                pass
        return ""

    def apply_log_filter(self, mode: str):
        self.current_log_mode = mode
        self.render_log_records()

    def render_log_records(self):
        keyword = str(self.log_keyword_var.get() or "").strip().lower()
        mail_filter = self.get_current_mail_filter()
        ref_filter = self.get_current_ref_filter()

        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")

        for item in self.log_records:
            line = str(item.get("formatted", "") or "")
            level = str(item.get("level", "INFO") or "INFO").upper()
            line_l = line.lower()

            if self.current_log_mode == "error":
                if not (level == "ERROR" or "traceback" in line_l or "失败" in line or "error" in line_l):
                    continue
            elif self.current_log_mode == "current_mail":
                if not mail_filter or mail_filter not in line:
                    continue
            elif self.current_log_mode == "current_ref":
                if not ref_filter or ref_filter not in normalize_code(line):
                    continue

            if keyword and keyword not in line_l:
                continue

            start_idx = self.log_text.index("end-1c")
            self.log_text.insert("end", line + "\n")
            end_idx = self.log_text.index("end-1c")

            if level == "ERROR" or "traceback" in line_l or "失败" in line or "error" in line_l:
                self.log_text.tag_add("error", start_idx, end_idx)
            if mail_filter and mail_filter in line:
                self.log_text.tag_add("mail_hit", start_idx, end_idx)
            if ref_filter and ref_filter in normalize_code(line):
                self.log_text.tag_add("ref_hit", start_idx, end_idx)
            if keyword:
                pos = line_l.find(keyword)
                if pos >= 0:
                    kw_start = f"{start_idx}+{pos}c"
                    kw_end = f"{kw_start}+{len(keyword)}c"
                    self.log_text.tag_add("keyword", kw_start, kw_end)

        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    # -------------------------
    # 预检查
    # -------------------------
    def refresh_precheck_panel(self, results: list[dict]):
        self.precheck_results = list(results or [])
        for item in self.precheck_tree.get_children():
            self.precheck_tree.delete(item)
        for idx, row in enumerate(self.precheck_results):
            status = str(row.get("status", "warn") or "warn")
            display_status = {"pass": "通过", "warn": "警告", "fail": "失败"}.get(status, status)
            self.precheck_tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    row.get("name", ""),
                    display_status,
                    row.get("detail", ""),
                ),
                tags=(status,),
            )

    def perform_precheck(self, show_message: bool = True) -> bool:
        try:
            self.apply_config_from_ui()
            results = run_precheck_suite(self.preview_mails)
            self.refresh_precheck_panel(results)
            fatal_errors = [r for r in results if r.get("fatal")]
            if show_message:
                if fatal_errors:
                    messagebox.showerror(
                        "预检查失败",
                        "\n".join(f"- {item['name']}: {item['detail']}" for item in fatal_errors),
                    )
                else:
                    messagebox.showinfo("预检查结果", "预检查通过，可继续运行。")
            return not fatal_errors
        except Exception as exc:
            self.refresh_precheck_panel(
                [{"name": "预检查异常", "status": "fail", "detail": str(exc), "fatal": True}]
            )
            if show_message:
                messagebox.showerror("预检查失败", str(exc))
            return False

    # -------------------------
    # 邮件预览
    # -------------------------
    def scan_preview_clicked(self):
        if self.is_running or self.is_retrying:
            messagebox.showwarning("提示", "任务运行中，请稍后再扫描。")
            return
        if self.is_scanning:
            messagebox.showwarning("提示", "正在扫描中，请勿重复点击。")
            return
        try:
            self.apply_config_from_ui()
            self.ensure_gui_logging()
        except Exception as exc:
            messagebox.showerror("配置错误", str(exc))
            return

        self.is_scanning = True
        self.scan_btn.configure(state="disabled")
        self.status_var.set("正在扫描邮件预览...")
        self.reset_step_highlight()
        self.update_step_highlight("scan", "正在扫描Outlook邮件")
        worker = threading.Thread(target=self._scan_preview_task, daemon=True)
        worker.start()

    def _scan_preview_task(self):
        pythoncom.CoInitialize()
        try:
            LOGGER.info("开始扫描邮件预览。")
            diagnostic = fetch_target_emails_diagnostic(include_skipped=True, max_skipped=50)
            mails = list(diagnostic.get("matched", []) or []) + list(diagnostic.get("skipped", []) or [])
            preview_items = [build_mail_preview_payload(item) for item in mails]
            summary = diagnostic.get("summary", {}) or {}
            by_reason = summary.get("by_reason", {}) or {}
            if by_reason:
                LOGGER.info("邮件过滤原因统计: " + " | ".join(f"{k}={v}" for k, v in by_reason.items()))
            self.root.after(0, lambda items=preview_items: self.populate_preview_data(items))
        except Exception:
            err = traceback.format_exc()
            try:
                LOGGER.error(err)
            except Exception:
                pass
            self.root.after(0, lambda e=err: messagebox.showerror("扫描失败", e))
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

            def reset():
                self.is_scanning = False
                self.scan_btn.configure(state="normal")
                if not self.preview_mails:
                    self.status_var.set("扫描完成，未找到任何邮件")
                else:
                    matched_count = sum(1 for item in self.preview_mails if str(item.get("diagnostic_status", "") or "") == "matched")
                    self.status_var.set(f"扫描完成：可处理 {matched_count} 封，诊断显示 {len(self.preview_mails)} 封")
            self.root.after(0, reset)

    def populate_preview_data(self, preview_items: list[dict]):
        self.preview_mails = list(preview_items or [])
        self.retry_subject_snapshot_map = {}
        self.retry_mail_snapshot_map = {}
        for item in self.preview_mails:
            subject = str(item.get("subject", "") or "").strip()
            entry_id = str(item.get("entry_id", "") or "").strip()
            if subject and subject not in self.retry_subject_snapshot_map:
                self.retry_subject_snapshot_map[subject] = item
            if entry_id:
                self.retry_mail_snapshot_map[entry_id] = item
        for item in self.preview_tree.get_children():
            self.preview_tree.delete(item)
        for idx, item in enumerate(self.preview_mails):
            refs = "/".join(item.get("ref_list", []) or [])
            attach_parts = []
            if item.get("excel_path"):
                attach_parts.append("Excel")
            if item.get("pdf_files"):
                attach_parts.append(f"PDFx{len(item.get('pdf_files', []))}")
            if item.get("other_files"):
                attach_parts.append(f"其他x{len(item.get('other_files', []))}")
            status_text = "可处理" if str(item.get("diagnostic_status", "") or "") == "matched" else "已跳过"
            self.preview_tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    status_text,
                    item.get("filter_reason", ""),
                    item.get("received_time", ""),
                    item.get("subject", ""),
                    refs,
                    item.get("modifier", ""),
                    item.get("change_date", ""),
                    ", ".join(attach_parts),
                ),
            )
        self.refresh_scan_stats()
        self.refresh_precheck_panel(run_precheck_suite(self.preview_mails))
        matched_count = sum(1 for item in self.preview_mails if str(item.get("diagnostic_status", "") or "") == "matched")
        if self.preview_mails:
            first_iid = self.preview_tree.get_children()[0]
            self.preview_tree.selection_set(first_iid)
            self.preview_tree.focus(first_iid)
            self.show_preview_detail(0)
            self.update_step_highlight("parse_mail", f"扫描完成，可处理 {matched_count} 封，诊断列表 {len(self.preview_mails)} 封")
        else:
            self.clear_preview_detail()
            self.update_step_highlight("done", "未找到任何邮件")

    def clear_preview_detail(self):
        for key in self.preview_vars:
            self.preview_vars[key].set("")
        self.set_text_widget_content(self.preview_body_text, "")
        self.set_text_widget_content(self.preview_json_text, "")

    def on_preview_tree_select(self, _event=None):
        selection = self.preview_tree.selection()
        if not selection:
            return
        try:
            idx = int(selection[0])
        except Exception:
            return
        self.show_preview_detail(idx)
        if self.current_log_mode in {"current_mail", "current_ref"}:
            self.render_log_records()

    def show_preview_detail(self, idx: int):
        if idx < 0 or idx >= len(self.preview_mails):
            return
        item = self.preview_mails[idx]
        self.preview_vars["subject"].set(item.get("subject", ""))
        self.preview_vars["mail_type"].set(item.get("mail_type", ""))
        self.preview_vars["received_time"].set(item.get("received_time", ""))
        self.preview_vars["change_date"].set(item.get("change_date", ""))
        self.preview_vars["modifier"].set(item.get("modifier", ""))
        self.preview_vars["refs"].set("/".join(item.get("ref_list", []) or []))
        self.preview_vars["product_name"].set(item.get("product_name", ""))
        self.preview_vars["filter_reason"].set(item.get("filter_reason", ""))
        self.preview_vars["excel_path"].set(item.get("excel_path", ""))

        body_preview = str(item.get("body", "") or "").strip()
        self.set_text_widget_content(self.preview_body_text, body_preview)

        json_payload = {
            "diagnostic_status": item.get("diagnostic_status", ""),
            "filter_reason": item.get("filter_reason", ""),
            "filter_reason_list": item.get("filter_reason_list", []),
            "recognition_error": item.get("recognition_error", ""),
            "merged_data": item.get("merged_data", {}),
            "subject_fields": item.get("subject_fields", {}),
            "body_fields": item.get("body_fields", {}),
            "pdf_files": item.get("pdf_files", []),
            "other_files": item.get("other_files", []),
            "cache_dir": item.get("cache_dir", ""),
        }
        self.set_text_widget_content(self.preview_json_text, json.dumps(json_payload, ensure_ascii=False, indent=2))

    # -------------------------
    # 运行处理
    # -------------------------
    def validate_clicked(self):
        self.perform_precheck(show_message=True)

    def reset_run_state(self):
        self.clear_ref_table()
        self.clear_output_files()
        self.clear_progress()
        self.reset_step_highlight()
        self.generated_output_files.clear()

    def ensure_preview_cache_ready(self):
        return bool(self.preview_mails)

    def refresh_preview_cache_sync(self):
        diagnostic = fetch_target_emails_diagnostic(include_skipped=True, max_skipped=50)
        mails = list(diagnostic.get("matched", []) or []) + list(diagnostic.get("skipped", []) or [])
        preview_items = [build_mail_preview_payload(item) for item in mails]
        self.root.after(0, lambda items=preview_items: self.populate_preview_data(items))
        return preview_items

    def run_clicked(self):
        if self.is_running or self.is_retrying:
            messagebox.showwarning("提示", "任务正在运行中，请勿重复点击。")
            return
        try:
            self.apply_config_from_ui()
            self.ensure_gui_logging()
        except Exception as exc:
            messagebox.showerror("配置错误", str(exc))
            return

        if not self.perform_precheck(show_message=False):
            self.status_var.set("预检查失败，已阻止运行")
            messagebox.showerror("无法启动", "预检查未通过，请先修复失败项后再运行。")
            return

        self.is_running = True
        self.set_running_controls(True)
        self.reset_run_state()
        self.status_var.set("运行中...")

        worker = threading.Thread(target=self._run_task, daemon=True)
        worker.start()

    def _run_task(self):
        pythoncom.CoInitialize()
        try:
            setup_logging_for_gui(self.log_text, callback=self.on_log_record)
            set_process_event_callback(self.handle_process_event)
            LOGGER.info("GUI 已启动任务。")
            if not self.preview_mails:
                self.refresh_preview_cache_sync()
            result = main()

            def done_callback():
                found_mails = bool((result or {}).get("found_mails"))
                total_mail_count = int((result or {}).get("total_mail_count", 0) or 0)
                if found_mails:
                    if CONFIG.auto_open_output_dir_after_run:
                        open_folder_in_system(CONFIG.output_dir)
                    messagebox.showinfo("完成", f"任务执行完成，共处理 {total_mail_count} 封邮件，请查看日志、REF明细表格和输出文件列表。")
                else:
                    reason_summary = (result or {}).get("filter_reason_summary", {}) or {}
                    if reason_summary:
                        reason_text = "\n".join(f"- {k}: {v}" for k, v in reason_summary.items())
                        messagebox.showwarning("没有邮件", "没有找到待处理的新建邮件，过滤原因如下：\n" + reason_text)
                    else:
                        messagebox.showwarning("没有邮件", "没有找到待处理的新建邮件，请先检查未读状态、主题关键字和邮件分类。")

            self.root.after(0, done_callback)
        except Exception:
            err = traceback.format_exc()
            try:
                LOGGER.error(err)
            except Exception:
                pass
            self.root.after(0, lambda e=err: messagebox.showerror("运行失败", e))
        finally:
            set_process_event_callback(None)
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

            def reset():
                self.is_running = False
                self.set_running_controls(False)
                self.status_var.set("就绪")

            self.root.after(0, reset)

    # -------------------------
    # 失败 REF 重试
    # -------------------------
    def _get_failed_ref_jobs(self, selected_only: bool = False):
        rows = self.ref_tree.selection() if selected_only else self.ref_tree.get_children()
        jobs = []
        seen = set()

        for iid in rows:
            meta = self.ref_row_meta.get(str(iid), {}) if hasattr(self, "ref_row_meta") else {}
            values = self.ref_tree.item(iid, "values")
            if not values or len(values) < 6:
                continue

            subject = str(meta.get("subject") or values[0] or "").strip()
            ref_text = str(meta.get("ref_code") or values[1] or "").strip()
            status = str(meta.get("status") or values[2] or "").strip().lower()

            if status not in {"error", "失败"}:
                continue

            ref_code = normalize_code(ref_text)
            if not ref_code:
                continue

            entry_id = str(meta.get("entry_id") or "").strip()
            snap = self.retry_mail_snapshot_map.get(entry_id) if entry_id else None
            if not snap:
                snap = self.retry_subject_snapshot_map.get(subject)
            if not snap:
                continue

            effective_entry_id = str(snap.get("entry_id", "") or "").strip()
            key = f"{effective_entry_id}|{ref_code}" if effective_entry_id else f"{subject}|{ref_code}"
            if key in seen:
                continue

            seen.add(key)
            jobs.append(
                {
                    "subject": subject,
                    "ref_code": ref_code,
                    "mail_snapshot": snap,
                }
            )
        return jobs

    def retry_selected_failed_ref(self):
        if self.is_running or self.is_retrying:
            messagebox.showwarning("提示", "当前有任务在运行，请稍后重试。")
            return
        jobs = self._get_failed_ref_jobs(selected_only=True)
        if not jobs:
            messagebox.showwarning("提示", "请选择一条失败的 REF 记录后再重试。")
            return
        self.start_retry_jobs(jobs)

    def retry_all_failed_refs(self):
        if self.is_running or self.is_retrying:
            messagebox.showwarning("提示", "当前有任务在运行，请稍后重试。")
            return
        jobs = self._get_failed_ref_jobs(selected_only=False)
        if not jobs:
            messagebox.showwarning("提示", "当前没有可重试的失败 REF。")
            return
        self.start_retry_jobs(jobs)

    def start_retry_jobs(self, jobs: list[dict]):
        self.is_retrying = True
        self.set_running_controls(True)
        self.status_var.set(f"正在重试失败 REF，共 {len(jobs)} 项...")
        worker = threading.Thread(target=self._retry_jobs_task, args=(jobs,), daemon=True)
        worker.start()

    def _retry_jobs_task(self, jobs: list[dict]):
        pythoncom.CoInitialize()
        try:
            setup_logging_for_gui(self.log_text, callback=self.on_log_record)
            set_process_event_callback(self.handle_process_event)
            grouped = {}
            for job in jobs:
                snap = job["mail_snapshot"]
                entry_id = str(snap.get("entry_id", "") or "").strip()
                group_key = entry_id or job["subject"]
                grouped.setdefault(group_key, {"subject": job["subject"], "mail_snapshot": snap, "refs": []})
                grouped[group_key]["refs"].append(job["ref_code"])

            for _group_key, payload in grouped.items():
                LOGGER.info(f"开始重试失败 REF | 邮件: {payload['subject']} | REF: {payload['refs']}")
                retry_failed_refs_from_snapshot(payload["mail_snapshot"], payload["refs"])

            self.root.after(0, lambda: messagebox.showinfo("重试完成", "失败 REF 重试已完成。"))
        except Exception:
            err = traceback.format_exc()
            try:
                LOGGER.error(err)
            except Exception:
                pass
            self.root.after(0, lambda e=err: messagebox.showerror("重试失败", e))
        finally:
            set_process_event_callback(None)
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

            def reset():
                self.is_retrying = False
                self.set_running_controls(False)
                self.status_var.set("就绪")

            self.root.after(0, reset)

    # -------------------------
    # 事件回调
    # -------------------------
    def handle_process_event(self, event_name: str, payload: dict):
        def update_ui():
            if event_name == "step_changed":
                step_key = str(payload.get("step_key", "") or "")
                detail = str(payload.get("detail", "") or "")
                ref_code = normalize_code(payload.get("ref_code", ""))
                if ref_code:
                    detail = f"{detail} | REF-{ref_code}" if detail else f"REF-{ref_code}"
                self.update_step_highlight(step_key, detail)
                return

            if event_name == "ref_progress":
                status = str(payload.get("status", "summary") or "summary").strip().lower()
                ref_code = normalize_code(payload.get("ref_code", ""))
                subject = str(payload.get("subject", "") or "")
                output_file = str(payload.get("output_file", "") or "").strip()
                message = str(payload.get("message", "") or "").strip()
                ref_key = f"{subject}|{ref_code}"
                version = "01/A" if status == "success" else ""

                if ref_key in self.ref_row_map:
                    iid = self.ref_row_map[ref_key]
                    self.ref_tree.item(iid, values=(subject, f"REF-{ref_code}", status, version, output_file, message), tags=(status,))
                else:
                    iid = self.ref_tree.insert(
                        "",
                        "end",
                        values=(subject, f"REF-{ref_code}", status, version, output_file, message),
                        tags=(status,),
                    )
                    self.ref_row_map[ref_key] = iid

                entry_id = ""
                snap = None
                for item in self.preview_mails:
                    if str(item.get("subject", "") or "").strip() == subject:
                        entry_id = str(item.get("entry_id", "") or "").strip()
                        snap = item
                        break
                self.ref_row_meta[str(iid)] = {
                    "subject": subject,
                    "ref_code": ref_code,
                    "status": status,
                    "entry_id": entry_id,
                    "mail_snapshot": snap,
                }

                if output_file:
                    self.add_output_file(output_file)
                if not message:
                    message = f"REF-{ref_code} {status}"
                self.append_progress_line(message, status if status in {"running", "success", "error"} else "summary")
                self.update_ref_status_counter(ref_key, status)
                if self.current_log_mode in {"current_mail", "current_ref"}:
                    self.render_log_records()
                return

            if event_name == "unmatched_product":
                message = str(payload.get("message", "") or "").strip()
                default_template = str(payload.get("default_template", "") or "").strip()
                ref_code = normalize_code(payload.get("ref_code", ""))
                extra = f" | 默认模板={default_template}" if default_template else ""
                if ref_code:
                    message = f"REF-{ref_code} | {message}{extra}"
                else:
                    message = f"{message}{extra}"
                self.append_progress_line(message, "summary")
                return

            if event_name == "mail_processed":
                record_text = str(payload.get("completion_record", "") or "").strip()
                if record_text:
                    self.add_completion_record(record_text)
                errors = payload.get("errors", []) or []
                success_results = payload.get("success_results", []) or []
                summary_text = f"邮件汇总：成功 {len(success_results)} 个，失败 {len(errors)} 个"
                self.append_progress_line(summary_text, "summary")
                for item in success_results:
                    output_file = str(item.get("output_file", "") or "").strip()
                    if output_file:
                        self.add_output_file(output_file)
                return

        self.root.after(0, update_ui)


def launch_gui():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    SopRunnerGUI(root)
    root.mainloop()


if __name__ == "__main__":
    if any(arg.lower() in {"--cli", "-cli", "/cli"} for arg in sys.argv[1:]):
        main()
    else:
        launch_gui()

