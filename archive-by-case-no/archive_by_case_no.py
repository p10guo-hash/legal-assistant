#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
一案一文件夹建档脚本（法院文书归档）

用途：
    把散落的法院文书，按「案号 + 法院简称 + 被告 + 文书类型」建立一案一文件夹，
    文件夹内文件按同一规则重命名后归入对应文件夹。

目录约定：
    源目录「待归档文书」与归档目录「案件归档」是同一父目录下的两个平级文件夹
    （默认父目录 = 脚本所在目录）；可用 --source / --dest 覆盖。
    台账文件「案件台账.csv / .xlsx」放在脚本同级（父目录），不会被当作待归档文书扫描。

命名规则（模板见配置区，可自行调整顺序）：
    文件夹：{案号}_{法院简称}_{被告}
    文件名：{案号}_{法院简称}_{被告}_{文书类型}.扩展名
    示例文件夹：（2026）鄂0114民初7656号_蔡甸法院_张三
    示例文件名：（2026）鄂0114民初7656号_蔡甸法院_张三_判决书.pdf
    加 --keep-stem 可在文件名末尾追加原词干；同一案号同类型有多份时自动加序号。

数据来源（优先级由高到低，严格不推测）：
    1. 台账「案件台账.csv / .xlsx」为案件主数据，统一维护被告与法院简称；
       命中台账的案号，一律以台账为准，来源标「台账」。
    2. 台账未收录的案号，仍从文件名或文书正文提取，但来源会标注「台账未收录」，
       并单独输出「待补录台账.csv」清单，供人工补录后重跑，不静默采信。
    3. 文书类型以【文书正文内容】为准：先读首部标题（判决书/调解书/裁定书/传票…），
       再读全文关键词；正文不可读（扫描件、图片、加密 PDF）时回退文件名并明确标注。
    4. 案号、法院、被告缺失一律标「未提供」，案号缺失的文件进入 _待归类/。

台账格式（CSV 或 XLSX，第一行为表头，列名可自动识别常见写法）：
    案号,被告,法院简称,法院代字,备注
    列别名：案号/案件编号；被告/被告姓名/当事人；法院简称/审理法院/法院；法院代字/代字
    案号请写标准格式，如 （2026）鄂0114民初7656号，以便与文书中的案号一致。
    「法院代字」列可选：填了以后，该代字对应的所有案件都会自动套用该法院简称。

可选补充映射（优先级低于台账，保留兼容）：
    法院映射.csv → 键,简称        当事人映射.csv → 案号,被告

安全边界（重要）：
    1. 只复制，不移动、不删除、不覆盖任何原文件；
    2. 目标同名文件先比对 SHA-256：内容相同则跳过，不同则另存副本（加序号后缀）；
    3. 字段一律取自台账、原文或映射表，绝不推测，缺失统一标注「未提供」；
    4. 同一案号的所有文书按最可靠来源统一取值，确保一案只建一个文件夹；
    5. 可重复运行（幂等），不会重复复制同一文件。

使用方法：
    python archive_by_case_no.py --dry-run     # 首次先预览，不写入任何文件
    python archive_by_case_no.py               # 确认后实际执行
    python archive_by_case_no.py --ledger "D:/台账/案件台账.xlsx"
    pip install pypdf openpyxl                 # 读取 PDF 正文 / Excel 台账（本环境已安装）

输出：
    案件归档/                        一案一文件夹
    案件归档/_待归类/                案号未提供的文件
    案件归档/归档报告_时间戳.csv      逐文件明细（含各字段来源、台账命中、类型来源）
    案件归档/待补录台账.csv    台账未收录的案号清单（有则生成）
    案件归档/归档日志.txt             每次运行的汇总（追加）
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import logging
import re
import shutil
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path

# ====================== 配置区：按需要修改 ======================

DEFAULT_SOURCE = Path(__file__).resolve().parent / "待归档文书"
DEFAULT_DEST = Path(__file__).resolve().parent / "案件归档"
DEFAULT_LEDGER = Path(__file__).resolve().parent / "案件台账.csv"
DEFAULT_COURT_MAP = Path(__file__).resolve().parent / "法院映射.csv"
DEFAULT_PARTY_MAP = Path(__file__).resolve().parent / "当事人映射.csv"

FOLDER_TEMPLATE = "{case_no}_{court}_{defendant}"
FILE_TEMPLATE = "{case_no}_{court}_{defendant}_{doc_type}{ext}"
FILE_TEMPLATE_WITH_STEM = "{case_no}_{court}_{defendant}_{doc_type}_{stem}{ext}"
STEM_NOISE = ("被告：", "被告:", "被告人", "被告", "人民法院", "民事", "刑事", "行政", "一案", "关于")

MISSING = "未提供"

# 台账列名别名（自动识别，大小写/空格不敏感）
LEDGER_COLUMN_ALIASES = {
    "case_no": ("案号", "案件编号", "案件号", "case_no", "caseno"),
    "defendant": ("被告", "被告姓名", "被告名称", "被申请人", "当事人"),
    "court": ("法院简称", "审理法院", "承办法院", "法院名称", "法院"),
    "court_code": ("法院代字", "代字", "法院代码"),
}

COURT_ALIASES: dict[str, str] = {}   # 例：{"鄂0114": "蔡甸法院"}，请核实后填写
STRIP_PREFIXES = ("湖北省武汉市", "湖北省", "武汉市", "湖北省武汉")
COURT_SUFFIX = "法院"

ALLOWED_EXT = {
    ".pdf", ".ofd", ".doc", ".docx", ".wps", ".xls", ".xlsx", ".csv",
    ".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp",
    ".txt", ".eml", ".msg", ".zip", ".rar", ".7z", ".html", ".htm",
}

# 正文首部标题识别：按先后顺序匹配，先具体后一般（决定书/裁定书等标签保持简洁）
TITLE_TYPE_RULES: list[tuple[str, str]] = [
    ("执行裁定书", r"执行裁定书"),
    ("受理通知书", r"受理案件通知书|受理通知书|立案通知书"),
    ("应诉通知书", r"应诉通知书"),
    ("举证通知书", r"举证通知书"),
    ("缴费通知", r"缴费通知|预交通知|诉讼费交纳|交纳诉讼费|预交诉讼费"),
    ("传票", r"传票"),
    ("执行通知书", r"执行通知书"),
    ("送达回证", r"送达回证"),
    ("支付令", r"支付令"),
    ("起诉状", r"民事起诉状|起诉状"),
    ("答辩状", r"答辩状"),
    ("判决书", r"民事判决书|刑事判决书|行政判决书|判决书"),
    ("调解书", r"民事调解书|调解书"),
    ("裁定书", r"民事裁定书|行政裁定书|裁定书"),
    ("决定书", r"决定书"),
    ("通知书", r"通知书"),
]

# 正文全文 / 文件名关键词回退
DOC_TYPE_RULES: list[tuple[str, tuple[str, ...]]] = [
    ("受理通知书", ("受理案件通知书", "受理通知书", "立案通知书", "案件受理")),
    ("应诉通知书", ("应诉通知书",)),
    ("举证通知书", ("举证通知书",)),
    ("传票", ("传票",)),
    ("缴费通知", ("诉讼费", "缴费通知", "预交通知", "预交", "交纳")),
    ("执行通知书", ("执行通知书",)),
    ("执行裁定书", ("执行裁定",)),
    ("支付令", ("支付令",)),
    ("判决书", ("判决书",)),
    ("裁定书", ("裁定书",)),
    ("调解书", ("调解书",)),
    ("决定书", ("决定书",)),
    ("通知书", ("通知书",)),
    ("送达回证", ("送达回证",)),
    ("起诉状", ("起诉状", "民事诉状", "诉状")),
    ("答辩状", ("答辩状",)),
    ("证据材料", ("证据", "证明材料", "质证", "报告财产令", "限制消费令")),
    ("其他文书", ()),
]

CASE_NO_RE = re.compile(r"[（(]\d{4}[）)][\u4e00-\u9fffA-Za-z0-9]{2,24}?\d+号")
COURT_CODE_RE = re.compile(r"[）)]([\u4e00-\u9fff]{1,3}\d{1,6})")
COURT_FULLNAME_RE = re.compile(r"(?!号)([\u4e00-\u9fff]{2,20})人民法院")
DEFENDANT_RE = re.compile(r"被告(?:人)?[：:\s]*([^，,。；;\n\r（()）【】\[\]]{2,30})")

PARTY_STOPWORDS = ("身份证", "住址", "出生", "法定代表人", "住所", "统一社会信用代码", "汉族", "男", "女")
PARTY_TAILWORDS = (
    "民事判决书", "刑事判决书", "行政判决书", "民事裁定书", "民事调解书", "执行裁定书",
    "判决书", "裁定书", "调解书", "通知书", "传票", "人民法院", "起诉状", "答辩状",
    "送达回证", "一案", "民事", "案件",
)
PARTY_BAD_SUFFIXES = (
    "辩称", "答辩", "主张", "认为", "陈述", "未到庭", "到庭", "不服", "应当", "承担",
    "赔偿", "支付", "提出", "申请", "表示", "否认", "认可", "反诉", "质证", "举证",
    "经传票传唤", "无正当理由", "系", "之", "的", "与", "和", "已", "在", "对", "向",
)
PARTY_BAD_EXACT = {"未到庭", "辩称", "答辩", "不服", "应诉", "到庭", "陈述", "主张", "认为", "无正当理由"}

MAX_STEM_LEN = 40
MAX_PATH_LEN = 240
BODY_HEAD_CHARS = 600
BODY_MAX_CHARS = 20000
INVALID_CHARS_RE = re.compile(r'[\\/:*?"<>|\x00-\x1f]')

# ====================== 配置区结束 ======================


def setup_console() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass


def compact(text: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


def semi(text: str) -> str:
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", text)).strip()


def normalize_case_no(raw: str) -> str:
    s = compact(raw)
    return s.replace("(", "（").replace(")", "）")


def safe_component(name: str) -> str:
    s = INVALID_CHARS_RE.sub("_", name).strip(" .")
    return s or "未命名"


def find_case_no(text: str) -> str | None:
    m = CASE_NO_RE.search(compact(text))
    return normalize_case_no(m.group(0)) if m else None


def court_code(case_no: str) -> str | None:
    m = COURT_CODE_RE.search(case_no)
    return m.group(1) if m else None


def read_table_rows(path: Path | None) -> list[list[str]]:
    """读取 CSV / XLSX 台账为二维字符串数组；CSV 兼容 UTF-8 与 GBK。"""
    if not path or not path.exists():
        return []
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook  # type: ignore
            wb = load_workbook(path, read_only=True, data_only=True)
            ws = wb[wb.sheetnames[0]]
            rows = [["" if c is None else str(c).strip() for c in row]
                    for row in ws.iter_rows(values_only=True)]
            wb.close()
            return rows
        except Exception as e:
            print(f"警告：台账读取失败 {path}：{e}", file=sys.stderr)
            return []
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with path.open(encoding=enc, newline="") as f:
                return [[c.strip() for c in row] for row in csv.reader(f)]
        except UnicodeDecodeError:
            continue
        except OSError as e:
            print(f"警告：台账读取失败 {path}：{e}", file=sys.stderr)
            return []
    return []


def load_ledger(path: Path | None) -> dict[str, dict]:
    """台账 → {规范化案号: {defendant, court, court_code}}，自动识别列名。"""
    rows = read_table_rows(path)
    out: dict[str, dict] = {}
    if not rows:
        return out
    header = [compact(c) for c in rows[0]]

    def col_index(aliases: tuple[str, ...]) -> int | None:
        for i, h in enumerate(header):
            for a in aliases:
                if h and (h == compact(a) or compact(a) in h):
                    return i
        return None

    i_case = col_index(LEDGER_COLUMN_ALIASES["case_no"])
    i_def = col_index(LEDGER_COLUMN_ALIASES["defendant"])
    i_court = col_index(LEDGER_COLUMN_ALIASES["court"])
    i_code = col_index(LEDGER_COLUMN_ALIASES["court_code"])
    if i_case is None:
        print(f"警告：台账未找到「案号」列，已忽略：{path}", file=sys.stderr)
        return out

    def cell(row: list[str], i: int | None) -> str:
        return row[i].strip() if (i is not None and i < len(row)) else ""

    for row in rows[1:]:
        if not cell(row, i_case):
            continue
        raw = cell(row, i_case)
        cn = find_case_no(raw) or normalize_case_no(raw)
        out[cn] = {
            "defendant": cell(row, i_def), "court": cell(row, i_court),
            "court_code": cell(row, i_code),
        }
    return out


def load_map_csv(path: Path | None) -> dict[str, str]:
    """两列映射表：键,值。"""
    out: dict[str, str] = {}
    for row in read_table_rows(path):
        if len(row) < 2:
            continue
        key, val = row[0].strip(), row[1].strip()
        if not key or not val:
            continue
        if key in ("键", "案号", "法院代字", "key", "case_no") or val in ("简称", "被告", "value"):
            continue
        out[key] = val
    return out


def shorten_court(fullname: str) -> str:
    s = re.sub(r"^[号字之]", "", fullname)
    for prefix in sorted(STRIP_PREFIXES, key=len, reverse=True):
        if s.startswith(prefix) and len(s) > len(prefix):
            s = s[len(prefix):]
            break
    if len(s) > 2 and s[-1] in "区县市":
        s = s[:-1]
    return s + COURT_SUFFIX if s else MISSING


def resolve_court(case_no: str | None, texts: list[tuple[str, str]],
                  court_map: dict[str, str], ledger: dict[str, dict]) -> tuple[str, str, int]:
    """返回 (法院简称, 来源, 可靠度)。台账优先，可靠度用于同案号统一取值。"""
    if not case_no:
        return MISSING, "未提供", 0
    rec = ledger.get(case_no)
    if rec and rec.get("court"):
        return rec["court"], "台账", 9
    if case_no in court_map:
        return court_map[case_no], "映射表(按案号)", 5
    code = court_code(case_no)
    if code and code in court_map:
        return court_map[code], "映射表(按法院代字)", 4
    for label, text in texts:
        m = COURT_FULLNAME_RE.search(text)
        if m:
            rank = 3 if label == "文件名" else 2
            return shorten_court(m.group(1)), f"{label}(法院全称自动简化)", rank
    if code:
        return code, "案号代字(未配置简称)", 1
    return MISSING, "未提供", 0


def clean_party(raw: str) -> str | None:
    s = re.split(r"[，,。；;、\s]", raw.strip())[0]
    s = s.strip("：:（）()【】[]_-— ")
    if s in PARTY_BAD_EXACT:
        return None
    for word in PARTY_STOPWORDS:
        i = s.find(word)
        if i >= 2:
            s = s[:i]
            break
    for suffix in sorted(set(PARTY_TAILWORDS + PARTY_BAD_SUFFIXES), key=len, reverse=True):
        i = s.find(suffix)
        if i >= 2:
            s = s[:i]
            break
    s = s.strip("：:（）()【】[]_-— ")
    if not (2 <= len(s) <= 20) or s in PARTY_BAD_EXACT:
        return None
    return s


def extract_defendant(case_no: str | None, texts: list[tuple[str, str]],
                      party_map: dict[str, str], ledger: dict[str, dict]) -> tuple[str, str, int]:
    """返回 (被告, 来源, 可靠度)。台账优先；原文只认带「被告」标签的姓名。"""
    if not case_no:
        return MISSING, "未提供", 0
    rec = ledger.get(case_no)
    if rec and rec.get("defendant"):
        return rec["defendant"], "台账", 9
    if case_no in party_map:
        return party_map[case_no], "映射表(按案号)", 5
    for label, text in texts:
        for m in DEFENDANT_RE.finditer(text):
            name = clean_party(m.group(1))
            if name:
                rank = 3 if label == "文件名" else 2
                return name, f"{label}(被告标签)", rank
    return MISSING, "未提供", 0


def read_document_text(path: Path) -> tuple[str, str]:
    """返回 (正文文本, 读取状态)。支持 PDF / DOCX / TXT / HTML / EML。"""
    ext = path.suffix.lower()
    try:
        if ext == ".pdf":
            logging.getLogger("pypdf").setLevel(logging.ERROR)
            try:
                from pypdf import PdfReader  # type: ignore
            except ImportError:
                try:
                    from PyPDF2 import PdfReader  # type: ignore
                except ImportError:
                    return "", "PDF正文不可读(缺少 pypdf)"
            reader = PdfReader(str(path))
            text = "\n".join((p.extract_text() or "") for p in reader.pages[:3])
            if not text.strip():
                return "", "PDF无可提取文字(疑为扫描件)"
            return text[:BODY_MAX_CHARS], "已读取PDF正文"
        if ext == ".docx":
            with zipfile.ZipFile(path) as z:
                root = ET.fromstring(z.read("word/document.xml"))
            text = "".join((node.text or "") for node in root.iter() if node.tag.endswith("}t"))
            return (text[:BODY_MAX_CHARS], "已读取Word正文") if text.strip() else ("", "Word正文为空")
        if ext in (".txt", ".csv", ".html", ".htm", ".eml", ".msg"):
            for enc in ("utf-8-sig", "gbk", "utf-8"):
                try:
                    return path.read_text(encoding=enc, errors="ignore")[:BODY_MAX_CHARS], "已读取文本正文"
                except (UnicodeDecodeError, LookupError):
                    continue
            return "", "文本读取失败"
        return "", f"{ext or '无扩展名'} 格式不支持正文读取"
    except Exception as e:
        return "", f"正文读取失败({type(e).__name__})"


def guess_doc_type_by_keywords(text: str) -> str:
    s = compact(text)
    for label, keywords in DOC_TYPE_RULES:
        for kw in keywords:
            if kw in s:
                return label
    return "其他文书"


def guess_doc_type(name_text: str, body_text: str, body_status: str) -> tuple[str, str]:
    """以文书正文内容为准判定类型，返回 (类型, 来源)。"""
    if body_text.strip():
        head = compact(body_text[:BODY_HEAD_CHARS])
        for label, pattern in TITLE_TYPE_RULES:
            if re.search(pattern, head):
                return label, "正文标题"
        body = compact(body_text)
        for label, keywords in DOC_TYPE_RULES:
            for kw in keywords:
                if kw in body:
                    return label, "正文关键词"
        return guess_doc_type_by_keywords(name_text), "文件名(正文未识别出类型)"
    if body_status and ("扫描件" in body_status or "不可读" in body_status
                        or "不支持" in body_status or "失败" in body_status or "为空" in body_status):
        return guess_doc_type_by_keywords(name_text), f"文件名({body_status})"
    return guess_doc_type_by_keywords(name_text), "文件名"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def build_names(case_no: str, court: str, defendant: str, doc_type: str,
                src: Path, keep_stem: bool = False) -> tuple[str, str]:
    stem = compact(src.stem)
    case_half = case_no.replace("（", "(").replace("）", ")")
    for token in (case_half, case_no):
        stem = stem.replace(token, "")
    stem = COURT_FULLNAME_RE.sub("", stem)
    for token in (court, defendant, doc_type):
        if token and token != MISSING:
            stem = stem.replace(token, "")
    for word in STEM_NOISE:
        stem = stem.replace(word, "")
    stem = re.sub(r"[_\-—.、:：]+", "_", stem)
    stem = stem.strip("_-—.、:：（）()[]【】 ")
    stem = INVALID_CHARS_RE.sub("_", stem)
    if stem in (doc_type, case_no, court, defendant) or len(stem) < 2:
        stem = ""
    if len(stem) > MAX_STEM_LEN:
        stem = stem[:MAX_STEM_LEN]

    vals = {
        "case_no": safe_component(case_no), "court": safe_component(court),
        "defendant": safe_component(defendant), "doc_type": safe_component(doc_type),
        "stem": safe_component(stem) if stem else "", "ext": src.suffix.lower(),
    }
    folder = FOLDER_TEMPLATE.format(**vals)
    template = FILE_TEMPLATE_WITH_STEM if (keep_stem and stem) else FILE_TEMPLATE
    return folder, template.format(**vals)


def unique_target(target: Path, src_hash: str) -> tuple[Path, str]:
    candidate = target
    n = 2
    while candidate.exists():
        try:
            if sha256(candidate) == src_hash:
                return candidate, "已存在(内容相同)"
        except OSError:
            pass
        candidate = target.with_name(f"{target.stem}_{n}{target.suffix}")
        n += 1
    return candidate, "已复制"


def is_excluded(path: Path, dest: Path) -> tuple[bool, str]:
    name = path.name
    if name.startswith(".") or name.startswith("~$"):
        return True, "临时或隐藏文件"
    try:
        if dest.resolve() in path.resolve().parents:
            return True, "位于归档目录内"
    except OSError:
        pass
    if path.suffix.lower() not in ALLOWED_EXT:
        return True, "扩展名不在白名单"
    return False, ""


REPORT_FIELDS = [
    "序号", "原文件相对路径", "规范化案号", "案号来源", "台账命中", "法院简称", "法院简称来源",
    "被告", "被告来源", "文书类型", "文书类型来源", "正文读取状态", "目标文件夹",
    "目标相对路径", "处理结果", "说明",
]


def empty_row(idx: int, rel_src: str) -> dict:
    return {k: "" for k in REPORT_FIELDS} | {
        "序号": idx, "原文件相对路径": rel_src,
        "规范化案号": MISSING, "案号来源": "不适用", "台账命中": "不适用",
        "法院简称": MISSING, "法院简称来源": "不适用", "被告": MISSING,
        "被告来源": "不适用", "文书类型": "不适用", "文书类型来源": "不适用",
        "正文读取状态": "不适用", "目标文件夹": "不适用", "目标相对路径": "不适用",
    }


def unique_csv_path(dest: Path, prefix: str, stamp: str) -> Path:
    p = dest / f"{prefix}_{stamp}.csv"
    n = 2
    while p.exists():
        p = dest / f"{prefix}_{stamp}_{n}.csv"
        n += 1
    return p


def write_csv(dest: Path, prefix: str, stamp: str, fields: list[str], rows: list[dict]) -> Path:
    path = unique_csv_path(dest, prefix, stamp)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)
    return path


def write_fixed_csv(dest: Path, name: str, fields: list[str], rows: list[dict]) -> Path:
    """当前状态类清单用固定文件名，每次覆盖更新（归档报告仍按时间戳留痕）。"""
    path = dest / name
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)
    return path


def append_log(dest: Path, line: str) -> None:
    with (dest / "归档日志.txt").open("a", encoding="utf-8") as f:
        f.write(line + "\n")


def collect_meta(files: list[Path], source: Path, dest: Path, args,
                 court_map: dict[str, str], party_map: dict[str, str],
                 ledger: dict[str, dict]) -> tuple[list[dict], set[str]]:
    """第一遍：逐文件读取正文、提取字段，不写入任何文件。"""
    metas: list[dict] = []
    pending: set[str] = set()
    for idx, src in enumerate(files, 1):
        rel_src = str(src.relative_to(source))
        excluded, reason = is_excluded(src, dest)
        if args.include_all and reason == "扩展名不在白名单":
            excluded = False
        if excluded:
            metas.append({"skip": True, "idx": idx, "rel_src": rel_src, "reason": reason})
            continue

        name_text = compact(src.stem)
        texts: list[tuple[str, str]] = [("文件名", name_text)]
        party_texts: list[tuple[str, str]] = [("文件名", semi(src.stem))]
        case_no = find_case_no(name_text)
        case_source = "文件名" if case_no else "未提供"
        notes: list[str] = []

        body_text, body_status = "", "未读取"
        if not args.no_pdf:
            body_text, body_status = read_document_text(src)
            if body_text:
                texts.append(("文书正文", compact(body_text)))
                party_texts.append(("文书正文", semi(body_text)))
                if not case_no:
                    found = find_case_no(body_text)
                    if found:
                        case_no, case_source = found, "文书正文"
                        notes.append("案号取自文书正文，建议人工核对是否为本案案号")
            else:
                notes.append(f"{body_status}；文书类型按文件名判断，建议人工核对")

        ledger_hit = bool(case_no and case_no in ledger)
        if case_no and not ledger_hit:
            pending.add(case_no)
            notes.append("该案号未收录台账，已按原文临时识别，请补录台账后重跑")

        court, court_source, court_rank = resolve_court(case_no, texts, court_map, ledger)
        defendant, defendant_source, defendant_rank = extract_defendant(
            case_no, party_texts, party_map, ledger)
        doc_type, doc_type_source = guess_doc_type(name_text, body_text, body_status)

        if "自动简化" in court_source:
            notes.append("法院简称由全称自动简化，建议在台账中固化")
        if "文书正文" in defendant_source:
            notes.append("被告取自文书正文，建议人工核对")

        base = {
            "idx": idx, "rel_src": rel_src, "case_no": case_no, "case_source": case_source,
            "ledger_hit": "是" if ledger_hit else ("否" if case_no else "不适用"),
            "court": court, "court_source": court_source, "court_rank": court_rank,
            "defendant": defendant, "defendant_source": defendant_source,
            "defendant_rank": defendant_rank, "doc_type": doc_type,
            "doc_type_source": doc_type_source, "body_status": body_status,
            "notes": notes,
        }
        try:
            base["src_hash"] = sha256(src)
            base["src"] = src
        except OSError as e:
            base["error"] = f"无法读取原文件：{e}"
        metas.append(base)
    return metas, pending


def aggregate_by_case(metas: list[dict]) -> dict[str, dict]:
    """按案号聚合，取可靠度最高的法院简称与被告，保证一案只建一个文件夹。"""
    agg: dict[str, dict] = {}
    for m in metas:
        cn = m.get("case_no")
        if not cn or m.get("skip") or m.get("error"):
            continue
        cur = agg.get(cn)
        if cur is None:
            agg[cn] = {
                "court": m["court"], "court_source": m["court_source"], "court_rank": m["court_rank"],
                "defendant": m["defendant"], "defendant_source": m["defendant_source"],
                "defendant_rank": m["defendant_rank"],
            }
            continue
        if m["court_rank"] > cur["court_rank"]:
            cur.update(court=m["court"], court_source=m["court_source"], court_rank=m["court_rank"])
        if m["defendant_rank"] > cur["defendant_rank"]:
            cur.update(defendant=m["defendant"], defendant_source=m["defendant_source"],
                       defendant_rank=m["defendant_rank"])
    return agg


def main() -> int:
    setup_console()
    parser = argparse.ArgumentParser(description="一案一文件夹建档：台账主数据 + 正文判定文书类型")
    parser.add_argument("--source", type=Path, default=DEFAULT_SOURCE, help="待归档文书目录")
    parser.add_argument("--dest", type=Path, default=DEFAULT_DEST, help="归档输出目录")
    parser.add_argument("--ledger", type=Path, default=DEFAULT_LEDGER, help="案件台账 CSV/XLSX")
    parser.add_argument("--court-map", type=Path, default=DEFAULT_COURT_MAP, help="法院简称映射 CSV")
    parser.add_argument("--party-map", type=Path, default=DEFAULT_PARTY_MAP, help="被告映射 CSV")
    parser.add_argument("--dry-run", action="store_true", help="仅预览，不写入任何文件")
    parser.add_argument("--include-all", action="store_true", help="不限制扩展名，处理全部文件")
    parser.add_argument("--no-pdf", "--no-content", dest="no_pdf", action="store_true",
                        help="禁用读取文书正文，仅按文件名识别")
    parser.add_argument("--keep-stem", action="store_true", help="文件名末尾保留原词干")
    args = parser.parse_args()

    source: Path = args.source.expanduser()
    dest: Path = args.dest.expanduser()
    ledger_path = args.ledger
    if ledger_path == DEFAULT_LEDGER and not ledger_path.exists():
        alt = DEFAULT_LEDGER.with_suffix(".xlsx")
        if alt.exists():
            ledger_path = alt
    ledger = load_ledger(ledger_path)
    court_map = load_map_csv(args.court_map) | COURT_ALIASES
    party_map = load_map_csv(args.party_map)
    # 台账中的「法院代字 → 简称」自动扩展到该法院全部案件
    for rec in ledger.values():
        if rec.get("court_code") and rec.get("court"):
            court_map.setdefault(rec["court_code"], rec["court"])

    print("=== 一案一文件夹建档 ===")
    print(f"源目录：{source}")
    print(f"归档目录：{dest}")
    if source.parent.resolve() == dest.parent.resolve():
        print(f"共同父目录：{source.parent}（两目录平级，符合约定）")
    else:
        print("提示：源目录与归档目录不在同一父目录下，请确认是否有意为之。")
    print(f"台账：{ledger_path}（{len(ledger)} 案，主数据）")
    print(f"补充映射：法院 {len(court_map)} 条、被告 {len(party_map)} 条")
    if not ledger:
        print("提示：未加载到台账，所有案号将列入「待补录台账」清单，建议先维护台账。")
    print(f"文书类型依据：{'文书正文内容' if not args.no_pdf else '仅文件名(--no-content)'}")
    print(f"运行模式：{'预览（dry-run，不写入）' if args.dry_run else '实际复制（保留原文件）'}")

    if not source.exists():
        if not args.dry_run:
            source.mkdir(parents=True, exist_ok=True)
        print(f"\n源目录尚不存在，已{'准备创建' if args.dry_run else '创建'}：{source}")
        print("请把待归档文书放入该目录（可含子目录），然后重新运行。")
        return 0
    if not source.is_dir():
        print("错误：--source 不是目录。", file=sys.stderr)
        return 2
    try:
        if source.resolve() == dest.resolve():
            print("错误：源目录与归档目录不能相同。", file=sys.stderr)
            return 2
    except OSError:
        pass

    if not args.dry_run:
        dest.mkdir(parents=True, exist_ok=True)

    files = sorted(p for p in source.rglob("*") if p.is_file())
    metas, pending = collect_meta(files, source, dest, args, court_map, party_map, ledger)
    agg = aggregate_by_case(metas)

    rows: list[dict] = []
    counters = {"已复制": 0, "已存在(内容相同)": 0, "待归类(案号未提供)": 0, "跳过": 0, "异常": 0}

    for m in metas:
        idx, rel_src = m["idx"], m["rel_src"]
        row = empty_row(idx, rel_src)
        if m.get("skip"):
            counters["跳过"] += 1
            row.update({"处理结果": "跳过", "说明": m["reason"]})
            rows.append(row)
            continue

        case_no, case_source = m["case_no"], m["case_source"]
        court, court_source = m["court"], m["court_source"]
        defendant, defendant_source = m["defendant"], m["defendant_source"]
        doc_type, doc_type_source = m["doc_type"], m["doc_type_source"]
        notes = list(m["notes"])

        row.update({
            "规范化案号": case_no or MISSING, "案号来源": case_source,
            "台账命中": m["ledger_hit"], "法院简称": court, "法院简称来源": court_source,
            "被告": defendant, "被告来源": defendant_source, "文书类型": doc_type,
            "文书类型来源": doc_type_source, "正文读取状态": m["body_status"],
        })

        if m.get("error"):
            counters["异常"] += 1
            row.update({"处理结果": "异常", "说明": m["error"]})
            rows.append(row)
            continue

        if case_no:
            unified = agg[case_no]
            if court != unified["court"] or defendant != unified["defendant"]:
                notes.append("法院/被告按同案号更可靠来源(台账优先)统一取值")
            court, court_source = unified["court"], unified["court_source"]
            defendant, defendant_source = unified["defendant"], unified["defendant_source"]
            row.update({"法院简称": court, "法院简称来源": court_source,
                        "被告": defendant, "被告来源": defendant_source})

        if not case_no:
            folder = "_待归类"
            file_name = safe_component(m["src"].name)
            case_source = "未提供"
            row["案号来源"] = case_source
            row["文书类型来源"] = "不适用"
            notes.append("案号未从文件名或正文中提取到，未作推测，需人工归类")
        else:
            folder, file_name = build_names(case_no, court, defendant, doc_type,
                                            m["src"], args.keep_stem)

        target = dest / folder / file_name
        if len(str(target)) > MAX_PATH_LEN:
            counters["异常"] += 1
            row.update({"目标文件夹": folder, "处理结果": "异常",
                        "说明": "目标路径超过 Windows 长度限制，请缩短命名模板或改用更短的根目录"})
            rows.append(row)
            continue

        final_target, action = unique_target(target, m["src_hash"])
        need_copy = action == "已复制"
        if not case_no:
            counters["待归类(案号未提供)"] += 1
            action = "待归类(已复制)" if need_copy else "待归类(已存在,内容相同)"
        elif need_copy:
            counters["已复制"] += 1
        else:
            counters["已存在(内容相同)"] += 1

        if not args.dry_run and need_copy:
            try:
                (dest / folder).mkdir(parents=True, exist_ok=True)
                shutil.copy2(m["src"], final_target)
            except OSError as e:
                counters["异常"] += 1
                action = "异常"
                notes.append(f"复制失败：{e}")

        row.update({
            "文书类型": doc_type if case_no else "不适用",
            "目标文件夹": folder, "目标相对路径": str(final_target.relative_to(dest)),
            "处理结果": action, "说明": "；".join(dict.fromkeys(notes)),
        })
        rows.append(row)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_path = dest / f"归档报告_{stamp}.csv"
    pending_path = None
    if not args.dry_run:
        report_path = write_csv(dest, "归档报告", stamp, REPORT_FIELDS, rows)
        if pending:
            pending_fields = ["案号", "当前识别被告", "被告来源", "当前识别法院简称", "法院简称来源", "建议"]
            pending_rows = []
            for cn in sorted(pending):
                a = agg.get(cn, {})
                pending_rows.append({
                    "案号": cn, "当前识别被告": a.get("defendant", MISSING),
                    "被告来源": a.get("defendant_source", "未提供"),
                    "当前识别法院简称": a.get("court", MISSING),
                    "法院简称来源": a.get("court_source", "未提供"),
                    "建议": "核对后补录进台账，再重跑本脚本",
                })
            pending_path = write_fixed_csv(dest, "待补录台账.csv", pending_fields, pending_rows)
        append_log(dest, (
            f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] 源={source} 目标={dest} "
            f"台账={len(ledger)}案 待补录={len(pending)}案 扫描={len(files)} "
            f"已复制={counters['已复制']} 已存在跳过={counters['已存在(内容相同)']} "
            f"待归类={counters['待归类(案号未提供)']} 跳过={counters['跳过']} 异常={counters['异常']} "
            f"报告={report_path.name}"
        ))

    print(f"\n扫描文件：{len(files)}；识别案号：{len(agg)} 个；台账未收录：{len(pending)} 个")
    print(f"- 已复制：{counters['已复制']}")
    print(f"- 已存在跳过（内容相同）：{counters['已存在(内容相同)']}")
    print(f"- 待归类（案号未提供）：{counters['待归类(案号未提供)']}")
    print(f"- 跳过（扩展名/临时文件）：{counters['跳过']}")
    print(f"- 异常：{counters['异常']}")
    if args.dry_run:
        shown = [r for r in rows if r["处理结果"] != "跳过"]
        print(f"\n预览明细（最多 50 条，共 {len(shown)} 条）：")
        for row in shown[:50]:
            print(f"  {row['原文件相对路径']}")
            print(f"    -> {row['目标相对路径']}  [{row['处理结果']}]")
            print(f"       台账={row['台账命中']} 法院={row['法院简称']}({row['法院简称来源']}) "
                  f"被告={row['被告']}({row['被告来源']}) 类型={row['文书类型']}({row['文书类型来源']})")
        if len(shown) > 50:
            print(f"  ... 其余 {len(shown) - 50} 条在实际运行后的报告中查看")
        print("\n预览模式，未写入任何文件。确认无误后去掉 --dry-run 再运行。")
    else:
        print(f"\n归档报告：{report_path}")
        if pending_path:
            print(f"待补录台账清单：{pending_path}")
        print("提示：脚本只复制，不移动、不删除、不覆盖原文件；确认归档无误后再自行清理原件。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
