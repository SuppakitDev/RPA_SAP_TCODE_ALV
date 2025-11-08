
# -*- coding: utf-8 -*-
"""
STO Excel → SQL Server Watcher (UPSERT version)
- Watches a folder for new *.xlsx
- Upsert into [dbo].[STOPlan] by configured key columns
  * If key exists → UPDATE (skip columns listed in do_not_update_columns, e.g., ActualQty, ActualDate)
  * If key does not exist → INSERT
- Archive/Error handling + duplicate-file guard
"""
import os, time, sys, hashlib, shutil, traceback, configparser
from datetime import datetime
from pathlib import Path
from ftplib import FTP, error_perm
import pandas as pd
import html as _h
import pyodbc
import csv
import io
import re, json
from difflib import get_close_matches
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import time
import numpy as np
import sys
from email.message import EmailMessage
import smtplib, ssl, mimetypes, re
from email.message import EmailMessage
from typing import List, Dict, Optional, Union

DATE_COLUMNS = [
    "Plan Generate Date",
    "Production Date M",
    "T0 Date", "T1 Date", "T2 Date", "T3 Date", "T4 Date",
    "T5 Date", "T6 Date", "T7 Date", "T8 Date",
    "New T0 Date", "New T1 Date",
    "Manual Update date",
    "Suspense updated date",
    "Outbound IF Date",
    "Inbound IF Date",
    "Actual T8 Date",
    "STO Created Date",
    "Parent Usage Date"
]

def normalize_date_columns(df: pd.DataFrame) -> pd.DataFrame:
    for col in DATE_COLUMNS:
        if col in df.columns:
            try:
                # Convert to datetime, invalid becomes NaT
                dt = pd.to_datetime(df[col], errors="coerce")
                # Convert to dd/mm/yyyy (24/10/2025)
                df[col] = dt.dt.strftime("%d/%m/%Y")
            except Exception:
                pass
    return df


def read_csv_auto(path: Path, cfg) -> pd.DataFrame:
    enc = cfg.get("watcher", "csv_encoding", fallback="utf-8-sig").strip()
    cfg_sep = cfg.get("watcher", "csv_sep", fallback="").strip()

    def _read(sep):
        return pd.read_csv(path, encoding=enc, sep=sep, dtype=str, keep_default_na=True, engine="python")

    # ใช้ sep จาก config ก่อน
    if cfg_sep:
        try:
            df = _read(cfg_sep)
            if len(df.columns) > 1:
                return df
        except Exception:
            pass

    # เดาอัตโนมัติ
    try:
        with open(path, "r", encoding=enc, errors="ignore", newline="") as f:
            sample = f.read(4096)
        dialect = csv.Sniffer().sniff(sample, delimiters=[",", ";", "\t", "|"])
        sep = dialect.delimiter
        df = _read(sep)
        if len(df.columns) > 1:
            return df
    except Exception:
        pass

    # Fallback ลองชุดยอดนิยม
    for sep_try in [",", ";", "\t", "|"]:
        try:
            df = _read(sep_try)
            if len(df.columns) > 1:
                return df
        except Exception:
            continue
    raise RuntimeError(f"CSV parse failed for file {path.name}")

def read_xlsx_pick_sheet(path: Path, sheet_hint_prefix: str = "INV_DOSTS") -> pd.DataFrame:
    xls = pd.ExcelFile(path, engine="openpyxl")
    sheets = xls.sheet_names
    picks = [s for s in sheets if s.upper().startswith(sheet_hint_prefix.upper())]
    selected = picks[0] if picks else sheets[0]
    # dtype=str เพื่อให้พฤติกรรมเหมือน CSV
    return pd.read_excel(path, sheet_name=selected, engine="openpyxl", dtype=str)

def read_tabular(path: Path, cfg) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        df = read_csv_auto(path, cfg)
    else:  # .xlsx / .xlsm ฯลฯ
        df = read_xlsx_pick_sheet(path, sheet_hint_prefix="INV_DOSTS")

    # strip header พื้นฐาน
    df.columns = [str(c).strip() for c in df.columns]

    # จัดการคอลัมน์ซ้ำตามลำดับ (รองรับ .1 จาก pandas)
    df = disambiguate_positional_columns(df)  # ใช้ตัวที่เรามีอยู่แล้ว
    return df

def _clean_name_simple(s: str) -> str:
    """ทำความสะอาดชื่อหัวคอลัมน์แบบเบา ๆ"""
    s = str(s).replace("\ufeff","").replace("\xa0"," ").replace("\u200b","")
    s = re.sub(r"\s+", " ", s).strip()
    s = re.sub(r"\s*/\s*", "/", s)
    return s

def disambiguate_positional_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    จัดการชื่อคอลัมน์ซ้ำ เช่น:
      - 'To Plant' ตัวแรก → 'To Plant'
      - 'To Plant' ตัวที่สอง → 'To Plant2'
      - รองรับกรณี pandas ใส่ suffix '.1', '.2' ด้วย
    """
    rename_map = {}
    rules = {
        "To Plant":   ["To Plant", "To Plant2"],
        "From Plant": ["From Plant", "From Plant2"],
    }

    # นับจำนวนการพบของชื่อฐานใน rules
    counters: Dict[str, int] = {k: 0 for k in rules}

    for col in list(df.columns):
        col_clean = _clean_name_simple(col)
        # ลบ suffix อัตโนมัติที่ pandas อาจใส่ เช่น '.1', '.2'
        base_no_suffix = re.sub(r"\.\d+$", "", col_clean)

        for base_key, targets in rules.items():
            if _clean_name_simple(base_key).lower() == base_no_suffix.lower():
                counters[base_key] += 1
                idx = counters[base_key] - 1  # 0-based
                if idx < len(targets):
                    rename_map[col] = targets[idx]
                break

    if rename_map:
        df = df.rename(columns=rename_map)

    return df

def read_csv_auto(path: Path, cfg, target_cols: List[str]) -> pd.DataFrame:
    """
    อ่าน CSV โดย auto detect ตัวคั่น (compatible กับ PyInstaller onefile)cls
    """
    enc = cfg.get("watcher", "csv_encoding", fallback="utf-8-sig").strip()
    cfg_sep = cfg.get("watcher", "csv_sep", fallback="").strip()

    # --- ถ้ามี csv_sep ใน config ให้ลองก่อนเลย ---
    if cfg_sep:
        try:
            df = pd.read_csv(
                path, encoding=enc, sep=cfg_sep, dtype=str,
                keep_default_na=True, engine="python"
            )
            if len(df.columns) > 1:
                return df
        except Exception:
            pass  # ถ้าไม่เวิร์ก เดา auto ต่อ

    # --- ไม่มี sep หรืออ่านไม่ออก ให้ลอง sniff + เดา ---
    try:
        with open(path, "r", encoding=enc, errors="ignore", newline="") as f:
            sample = f.read(4096)
        dialect = csv.Sniffer().sniff(sample, delimiters=[",", ";", "\t", "|"])
        sep = dialect.delimiter
    except Exception:
        # เดาเอง fallback
        sep = None

    # --- พยายามอ่านด้วย sep ที่ได้ (หรือให้ pandas เดาเอง) ---
    try:
        df = pd.read_csv(
            path, encoding=enc, sep=sep, dtype=str,
            keep_default_na=True, engine="python"
        )
    except Exception:
        # fallback สุดท้าย ลองทุกตัว
        df = None
        for sep_try in [",", ";", "\t", "|"]:
            try:
                df = pd.read_csv(
                    path, encoding=enc, sep=sep_try, dtype=str,
                    keep_default_na=True, engine="python"
                )
                if len(df.columns) > 1:
                    break
            except Exception:
                continue
        if df is None:
            raise RuntimeError(f"CSV parse failed for file {path.name}")

    return df

def purge_leftover_inbox(inbox_dir: Path, hours: int = 12):
    cutoff = time.time() - hours*3600
    for p in inbox_dir.glob("*"):
        try:
            if p.is_file() and p.stat().st_mtime < cutoff:
                p.unlink()
        except Exception:
            pass


def _wanted_names(names: List[str], patterns: List[str]) -> List[str]:
    pats = [p.strip().lower() for p in patterns if p.strip()]
    out = []
    for n in names:
        nm = n.lower()
        if any(nm.endswith(p.replace("*","")) for p in pats):  # รองรับ *.csv, *.xlsx
            out.append(n)
    return out

def ftp_list_sorted_by_mtime(ftp: FTP, patterns: List[str]) -> List[str]:
    names = ftp.nlst()
    names = _wanted_names(names, patterns)
    items = []
    for n in names:
        try:
            resp = ftp.sendcmd(f"MDTM {n}")  # 213 YYYYMMDDhhmmss
            ts = resp.split()[1]
            dt = datetime.strptime(ts, "%Y%m%d%H%M%S")
        except Exception:
            dt = datetime.utcnow()
        items.append((dt, n))
    items.sort(key=lambda x: x[0])  # เก่า -> ใหม่
    return [n for _, n in items]

def read_tabular(path: Path, sheet_name, cfg) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        enc = cfg.get("watcher", "csv_encoding", fallback="utf-8-sig")
        sep = cfg.get("watcher", "csv_sep", fallback=",")
        dec = cfg.get("watcher", "csv_decimal", fallback=".")
        df = pd.read_csv(path, encoding=enc, sep=sep, dtype=str, keep_default_na=True,  engine="python")
        df.columns = [str(c).strip() for c in df.columns]
        return df
    else:
        # ✅ หา sheet ที่ขึ้นต้นด้วย INV_DOSTS
        sheets = pd.ExcelFile(path).sheet_names
        matching_sheets = [s for s in sheets if s.upper().startswith("INV_DOSTS_")]
        if not matching_sheets:
            raise ValueError(f"ไม่พบ sheet ที่ขึ้นต้นด้วย 'INV_DOSTS' ในไฟล์ {path.name}")
        selected_sheet = matching_sheets[0]  # ถ้ามีหลาย sheet จะเอา sheet แรกที่ match
        print(f"📄 Using sheet: {selected_sheet}")  # ถ้าอยากให้เงียบก็ลบ print นี้ออก

        df = pd.read_excel(path, sheet_name=selected_sheet, engine="openpyxl")
        df.columns = [str(c).strip() for c in df.columns]
        return df


def app_data_dir() -> Path:
    root = Path(os.environ.get("LOCALAPPDATA", Path.home()))
    d = root / "STO_Watcher"
    d.mkdir(exist_ok=True)
    return d

def _parse_recipients(s: Optional[str]) -> List[str]:
    return [x.strip() for x in re.split(r'[;,]', s or '') if x.strip()]

def send_mail(cfg, subject: str, html_body: str, attachments: Optional[List[Path]] = None):
    if not cfg.getboolean('mail', 'enabled', fallback=False):
        return
    host = cfg.get('mail', 'smtp_host')
    port = cfg.getint('mail', 'smtp_port', fallback=587)
    use_ssl = cfg.getboolean('mail', 'use_ssl', fallback=False)
    use_starttls = cfg.getboolean('mail', 'use_starttls', fallback=not use_ssl)

    sender = cfg.get('mail', 'from')
    to = _parse_recipients(cfg.get('mail', 'to', fallback=''))
    cc = _parse_recipients(cfg.get('mail', 'cc', fallback=''))
    user = cfg.get('mail', 'username', fallback=None)
    pwd  = cfg.get('mail', 'password', fallback=None)
    subj_prefix = cfg.get('mail','subject_prefix', fallback='[STO]')

    msg = EmailMessage()
    msg['From'] = sender
    msg['To'] = ', '.join(to)
    if cc: msg['Cc'] = ', '.join(cc)
    msg['Subject'] = f"{subj_prefix} {subject}"
    msg.set_content("This is an HTML email. Please use an HTML-capable client.")
    msg.add_alternative(html_body, subtype='html')

    # for p in attachments or []:
    #     try:
    #         ctype, _ = mimetypes.guess_type(str(p))
    #         if not ctype: ctype = 'application/octet-stream'
    #         maintype, subtype = ctype.split('/', 1)
    #         with open(p, 'rb') as f:
    #             msg.add_attachment(f.read(), maintype=maintype, subtype=subtype, filename=p.name)
    #     except Exception as e:
    #         log(f"Attach error on {p}: {e}")

    if use_ssl:
        with smtplib.SMTP_SSL(host, port, context=ssl.create_default_context()) as s:
            if user: s.login(user, pwd)
            s.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=30) as s:
            if use_starttls:
                s.starttls(context=ssl.create_default_context())
            if user: s.login(user, pwd)
            s.send_message(msg)

def render_status_html(title: str, info: dict) -> str:
    rows = "".join(f"<tr><td><b>{k}</b></td><td>{v}</td></tr>" for k, v in info.items())
    return f"""
    <html>
    <body style="font-family:Arial; font-size:14px;">
    <h2 style="color:green;">{title}</h2>
    <table border="1" cellspacing="0" cellpadding="6">
    {rows}
    </table>
    <br>
    ✅ STO Interface processed successfully.
    </body>
    </html>
    """


# def render_error_html(title: str, header_kv: dict, rows: Optional[List[dict]] = None) -> str:
#     css = """<style>
#     body{font-family:Segoe UI,Arial,sans-serif;color:#1f2937}
#     .card{max-width:860px;border:1px solid #e5e7eb;border-radius:12px;padding:16px;margin:8px auto}
#     h1{font-size:18px;margin:0 0 8px}
#     .kv{border-collapse:collapse;width:100%;margin:10px 0}
#     .kv td{border:1px solid #e5e7eb;padding:8px}
#     .kv td:first-child{background:#f9fafb;width:220px;color:#6b7280}
#     table.grid{border-collapse:collapse;width:100%;margin-top:8px}
#     table.grid th,table.grid td{border:1px solid #e5e7eb;padding:8px;text-align:left}
#     table.grid th{background:#f3f4f6}
#     .badge{display:inline-block;background:#fee2e2;color:#991b1b;border-radius:999px;padding:2px 8px;font-size:12px;font-weight:600;margin-left:8px}
#     </style>"""
#     kv_html = "".join(f"<tr><td>{k}</td><td>{v}</td></tr>" for k, v in header_kv.items())
#     grid_html = ""
#     if rows:
#         keys = list(rows[0].keys())
#         head = "".join(f"<th>{k}</th>" for k in keys)
#         body = "".join("<tr>" + "".join(f"<td>{r.get(k,'')}</td>" for k in keys) + "</tr>" for r in rows)
#         grid_html = f"<h3>Details</h3><table class='grid'><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"
#     return f"<!doctype html><html><head>{css}</head><body><div class='card'><h1>⚠️ {title}<span class='badge'>ERROR</span></h1><table class='kv'>{kv_html}</table>{grid_html}<p style='color:#9ca3af;font-size:12px;margin-top:12px'>Generated by STO Watcher.</p></div></body></html>"

def render_error_html(title: str, header_kv: dict, rows: Optional[List[dict]] = None) -> str:
    """
    HTML สำหรับแจ้ง ERROR ให้หน้าตา/โทนเดียวกับเมล Success
    - header_kv: dict ของ key/value ที่จะแสดงด้านบน
    - rows: รายการรายละเอียดเป็นตาราง (list of dict) (ออปชัน)
    """
    def esc(x):
        return _h.escape(str(x)) if x is not None else ""

    # key-value table
    kv_html = "".join(
        (
            "<tr>"
            f"<td style='font-weight:600;padding:6px 10px;border:1px solid #e5e7eb;background:#f8f8f8;color:#6b7280;width:220px'>{esc(k)}</td>"
            f"<td style='padding:6px 10px;border:1px solid #e5e7eb'>{esc(v)}</td>"
            "</tr>"
        )
        for k, v in header_kv.items()
    )

    # optional grid table
    grid_html = ""
    if rows:
        keys = list(rows[0].keys())
        thead = "".join(f"<th style='padding:8px;border:1px solid #e5e7eb;background:#f3f4f6;text-align:left'>{esc(k)}</th>" for k in keys)
        tbody = "".join(
            "<tr>" + "".join(
                f"<td style='padding:8px;border:1px solid #e5e7eb;text-align:left'>{esc(r.get(k,''))}</td>"
                for k in keys
            ) + "</tr>"
            for r in rows
        )
        grid_html = (
            "<h3 style='margin:14px 0 6px;font-size:15px'>Details</h3>"
            "<table style='border-collapse:collapse;width:100%'>"
            f"<thead><tr>{thead}</tr></thead><tbody>{tbody}</tbody></table>"
        )

    return f"""<!doctype html>
<html>
<head>
<meta charset="utf-8">
</head>
<body style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#222;">
  <div style="max-width:720px;margin:auto">
    <h2 style="color:#b42318;margin:0 0 12px">⛔ {esc(title)}</h2>
    <p style="margin:6px 0 14px">STO Interface encountered an error.</p>

    <table style="border-collapse:collapse;width:100%">{kv_html}</table>
    {grid_html}

    <p style="margin-top:16px;color:#666;font-size:12px">This is an automated message.</p>
  </div>
</body>
</html>"""

def ftp_connect(cfg) -> Optional[FTP]:
    if not cfg.getboolean("ftp", "enabled", fallback=False):
        return None
    host = cfg.get("ftp", "host")
    port = cfg.getint("ftp", "port", fallback=21)
    user = cfg.get("ftp", "user")
    pwd  = cfg.get("ftp", "password")
    passive = cfg.getboolean("ftp", "passive", fallback=True)
    timeout = cfg.getint("ftp", "timeout", fallback=30)
    ftp = FTP()
    ftp.connect(host, port, timeout=timeout)
    ftp.login(user, pwd)
    ftp.set_pasv(passive)
    return ftp

def ftp_cwd(ftp, path: str):
    if not path:
        return
    # ถ้าเป็น absolute ให้เริ่มจาก root
    if path.startswith("/"):
        ftp.cwd("/")
    for part in path.strip("/").split("/"):
        if not part:
            continue
        try:
            ftp.cwd(part)
        except error_perm:
            ftp.mkd(part)
            ftp.cwd(part)

def ftp_join(*parts) -> str:
    # รักษา absolute path ถ้าชิ้นแรกขึ้นต้นด้วย '/'
    parts = [str(p) for p in parts if p not in (None, "", "/")]
    if not parts:
        return "/"
    is_abs = parts[0].startswith("/")
    cleaned = [parts[0].lstrip("/")] + [p.strip("/") for p in parts[1:]]
    path = "/".join(cleaned)
    return "/" + path if is_abs else path


def ftp_list_xlsx_sorted_by_mtime(ftp):
    names = [n for n in ftp.nlst() if n.lower().endswith(".xlsx")]
    items = []
    for n in names:
        try:
            resp = ftp.sendcmd(f"MDTM {n}")       # '213 20251028HHMMSS'
            ts = resp.split()[1]
            dt = datetime.strptime(ts, "%Y%m%d%H%M%S")
        except Exception:
            dt = datetime.utcnow()
        items.append((dt, n))
    items.sort(key=lambda x: x[0])                # เก่า -> ใหม่
    return [n for _, n in items]

def ftp_wait_stable(ftp: FTP, name: str, wait_sec=4, tries=3) -> bool:
    prev = None
    for _ in range(tries):
        size = int(ftp.size(name))
        if prev is not None and size == prev:
            return True
        prev = size
        time.sleep(wait_sec)
    return False

def ftp_download(ftp: FTP, remote_name: str, local_path: Path):
    with open(local_path, "wb") as f:
        ftp.retrbinary(f"RETR {remote_name}", f.write)

def ftp_move(ftp, src_dir: str, name: str, dst_dir: str, new_name: str):
    src = ftp_join(src_dir, name)           # ex: /900/.../File/xxxx.xlsx
    dst = ftp_join(dst_dir, new_name)       # ex: /900/.../backup/xxxx_yyy.xlsx

    # ensure destination directory exists (absolute)
    cwd_before = ftp.pwd()
    ftp_cwd(ftp, dst_dir)                   # จะเริ่มจาก root ถ้า dst_dir เป็น absolute
    ftp.cwd(cwd_before)

    # ทำการย้าย
    ftp.rename(src, dst)
# ===== /FTP helpers =====

DECIMAL_3_COLUMNS = [
    "Parent Quantity",
    "Delivered Quantity",
    "Original Requirement Qty.",
    "Qty/Per",
    "Subcontract Qty",
    "Req Deducted Subcon stock",
    "Rounded Req Qty",
    "On-hand Qty.",
    "STO Quantity",
    "Return Quantity",
    "New Rounded Requirement Qty",
    "STO GI Qty",
    "STO Return Qty",
    "Production Lot Qty"
]
from typing import Optional, List
_num_pattern = re.compile(r'[-+]?\d+(?:[.,]\d+)?(?:[eE][-+]?\d+)?')  # จับ 3.6, 0.013, 1,234.5, 1.2e-3

# def _extract_numeric(text: str) -> str | None:
def _extract_numeric(text: Optional[str]) -> Optional[str]:
    """
    รับสตริง แล้วดึง 'ตัวเลขแรก' ที่พบออกมา
    - ตัด comma
    - รองรับวิทยาศาสตร์ e.g. 1.3e-2
    - ถ้าไม่เจอเลข → None
    """
    if text is None:
        return None
    s = str(text).strip()
    if not s or s.lower() in {"nan", "none", "-"}:
        return None
    s = s.replace(",", "")  # 1,234.56 -> 1234.56
    m = _num_pattern.search(s)
    return m.group(0) if m else None

def _to_decimal_3(val: str, decimal_mark=".") -> Optional[float]:
    if pd.isna(val):
        return None
    s = str(val).strip()
    if s == "":
        return None
    # กรณี decimal mark เป็น comma ให้แปลงเป็น dot สำหรับ Decimal
    if decimal_mark == ",":
        # ตัดตัวคั่นหลักพัน . ออก (เช่น 1.234,567) แล้วแทน , เป็น .
        s = s.replace(".", "").replace(",", ".")
    else:
        # ตัด comma ที่เป็นตัวคั่นหลักพันออก (1,234.567)
        s = s.replace(",", "")
    try:
        d = Decimal(s)
        d = d.quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
        return float(d)
    except InvalidOperation:
        # พยายามให้ pandas ช่วยแปลงเป็นตัวเลขอีกชั้น (รองรับ E-notation)
        try:
            x = pd.to_numeric([s], errors="coerce")[0]
            if pd.isna(x):
                return None
            return float(Decimal(str(x)).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP))
        except Exception:
            return None

def normalize_decimal_columns(df: pd.DataFrame ,cfg) -> pd.DataFrame:
    dec_mark = cfg.get("watcher", "csv_decimal", fallback=".") if "cfg" in globals() else "."
    for col in DECIMAL_3_COLUMNS:
        if col in df.columns:
            df[col] = df[col].map(lambda v: _to_decimal_3(v, dec_mark))
    return df

_ID_ZERO_COLS: List[str] = [
    "Assembly Order",
    "Parent Order",
    "Order Item",
    "Reservation",
    "Reservation Item",
    "Sequence",
    "Ref Order",
    "STO Number",
    "STO Item",
    "Return Item",
    "Queue Running",
]

def _strip_leading_zeros_or_zero(s: str) -> str:
    # ถ้าเป็นศูนย์ล้วน → "0"
    if re.fullmatch(r"0+", s):
        return "0"
    # ตัดศูนย์นำหน้า แต่ถ้าเหลือว่าง (เช่น "000") ข้างบนจัดการไปแล้ว
    return re.sub(r"^0+(?!$)", "", s)

def normalize_remove_leading_zeros(df: pd.DataFrame) -> pd.DataFrame:
    for c in _ID_ZERO_COLS:
        if c not in df.columns:
            continue

        def _norm(val):
            # จัดการ missing ทั้ง NaN และสตริง "nan"/"none"/"null"
            if val is None or (isinstance(val, float) and pd.isna(val)):
                return pd.NA
            s = str(val).strip()
            if s == "":
                return pd.NA
            if s.lower() in {"nan", "none", "null", "nat"}:
                return pd.NA
            # คงค่าที่ไม่ใช่ตัวเลข/ศูนย์นำหน้า (เช่น มีตัวอักษรผสม) ไม่บังคับแปลง
            # แต่ถ้าต้องการบังคับลอกศูนย์สำหรับค่าที่ "เป็นตัวเลขล้วน" เท่านั้น:
            if re.fullmatch(r"[0-9]+", s):
                return _strip_leading_zeros_or_zero(s)
            return s  # มีตัวอักษรผสม → คืนค่าเดิม
        df[c] = df[c].map(_norm)
    return df


def app_base_dir():
    if getattr(sys, 'frozen', False):  # ถ้าเป็น onefile exe
        return Path(sys.executable).parent
    return Path(__file__).parent

def log(msg):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    # ไม่ print ถ้า silent-mode
    print(line, flush=True)
    try:
        (app_data_dir() / "logs").mkdir(exist_ok=True)
        with open(app_data_dir() / "logs" / "sto_watcher.log", "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass

def file_sha1(path: Path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as fp:
        for chunk in iter(lambda: fp.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()

def get_conn(cfg: configparser.ConfigParser):
    driver = cfg.get("sqlserver", "driver", fallback="{ODBC Driver 17 for SQL Server}")
    server = cfg.get("sqlserver", "server")
    database = cfg.get("sqlserver", "database")
    uid = cfg.get("sqlserver", "uid", fallback=None)
    pwd = cfg.get("sqlserver", "pwd", fallback=None)
    trusted = cfg.getboolean("sqlserver", "trusted_connection", fallback=False)

    if trusted:
        conn_str = f"DRIVER={driver};SERVER={server};DATABASE={database};Trusted_Connection=yes;"
    else:
        conn_str = f"DRIVER={driver};SERVER={server};DATABASE={database};UID={uid};PWD={pwd};"

    log(f"Connecting to SQL Server: {server}/{database}")
    return pyodbc.connect(conn_str, autocommit=False)


def ensure_import_log_table(cn):
    ddl = """
    IF NOT EXISTS (SELECT 1 FROM sys.tables WHERE name = 'STO_Import_Log' AND schema_id = SCHEMA_ID('dbo'))
    CREATE TABLE dbo.STO_Import_Log(
        ID            INT IDENTITY(1,1) PRIMARY KEY,
        FileName      NVARCHAR(260) NOT NULL,
        FileHash      CHAR(40) NOT NULL,
        ImportedRows  INT NOT NULL,
        ImportedAt    DATETIME2(0) NOT NULL DEFAULT SYSDATETIME(),
        Status        NVARCHAR(20) NOT NULL,
        ErrorMessage  NVARCHAR(2000) NULL
    );
    """
    with cn.cursor() as cur:
        cur.execute(ddl)
        cn.commit()

def fetch_target_columns(cn, table_qualified: str):
    # normalize: [dbo].[STOPlan] / dbo.STOPlan / STOPlan  →  schema, table
    tbl = table_qualified.replace('[', '').replace(']', '')
    if '.' not in tbl:
        tbl = 'dbo.' + tbl
    schema, table = tbl.split('.', 1)

    q = """
    SELECT c.name
    FROM sys.columns c
    JOIN sys.objects o ON o.object_id = c.object_id
    JOIN sys.schemas s ON s.schema_id = o.schema_id
    WHERE o.type = 'U'
      AND s.name = ?   -- <== parameter 1
      AND o.name = ?   -- <== parameter 2
    ORDER BY c.column_id;
    """

    with cn.cursor() as cur:
        cur.execute(q, (schema, table))   # <== no keyword args
        cols = [r[0] for r in cur.fetchall()]

    if not cols:
        raise RuntimeError(f"Table not found: {schema}.{table}")

    return cols, f"{schema}.{table}"


def _clean_name(s: str) -> str:
    s = str(s)
    s = s.replace("\ufeff", "").replace("\xa0", " ").replace("\u200b", "")
    s = re.sub(r"\s+", " ", s).strip()
    s = re.sub(r"\s*/\s*", "/", s)  # "Line / Shop" -> "Line/Shop"
    return s

def _norm_key(s: str) -> str:
    return _clean_name(s).lower()

def _make_column_map(actual_cols: List[str], target_cols: List[str]) -> Dict[str, str]:
    amap  = {_norm_key(c): c for c in actual_cols}
    tnorm = {_norm_key(t): t for t in target_cols}
    mapping: dict[str, str] = {}

    # exact match (หลัง normalize)
    for nk, raw in amap.items():
        if nk in tnorm:
            mapping[raw] = tnorm[nk]

    # fuzzy match เฉพาะที่ยังไม่แมป (กันพิมพ์ผิดเล็กน้อย)
    remaining_actual = [a for a in actual_cols if a not in mapping]
    remaining_target = [t for t in target_cols if _norm_key(t) not in {_norm_key(v) for v in mapping.values()}]
    for a in remaining_actual:
        cand = get_close_matches(_norm_key(a), [_norm_key(t) for t in remaining_target], n=1, cutoff=0.92)
        if cand:
            t_real = next(t for t in remaining_target if _norm_key(t) == cand[0])
            mapping[a] = t_real
    return mapping

def normalize_dataframe(df: pd.DataFrame, target_cols: List[str], cfg=None) -> pd.DataFrame:
    # 1) ทำความสะอาด header
    df.columns = [_clean_name(c) for c in df.columns]

    # 2) สร้างแมป: ชื่อจริง -> ชื่อเป้าหมาย
    # log("=== DEBUG COLUMN MATCH ===")
    # log(f"File columns ({len(df.columns)}): {', '.join([_clean_name(c) for c in df.columns])}")
    # log(f"Target columns ({len(target_cols)}): {', '.join(target_cols)}")

    colmap = _make_column_map(list(df.columns), target_cols)

    if not colmap:
        log("⚠️ No matched columns between file and target! Please check spacing / header row / separator.")
    else:
        log(f"Matched columns: {len(colmap)} → {', '.join([f'{k}→{v}' for k,v in colmap.items()])}")

    df = df.rename(columns=colmap)
    
    # 3) หา “ส่วนเกิน” = คอลัมน์ที่ไม่อยู่ใน target
    extra_cols = [c for c in df.columns if c not in target_cols]

    # 3.1 (ออปชัน) รวมส่วนเกินลง JSON ถ้าถูกเปิดใช้และมีคอลัมน์รองรับใน target
    keep_extra = False
    extra_json_col = ""
    if cfg is not None:
        keep_extra = cfg.getboolean("watcher", "keep_extra_to_json", fallback=False)
        extra_json_col = cfg.get("watcher", "extra_json_col", fallback="").strip()

    if keep_extra and extra_json_col and (extra_json_col in target_cols):
        def _row_extra_json(row):
            data = {c: row[c] for c in extra_cols if pd.notna(row.get(c))}
            return None if not data else json.dumps(data, ensure_ascii=False)
        df[extra_json_col] = df.apply(_row_extra_json, axis=1)

    # 3.2 log ช่วยดีบัก (ถ้ามี)
    try:
        missing_in_file = [c for c in target_cols if c not in df.columns]
        if extra_cols:
            log(f"Extra columns ignored: {', '.join(extra_cols[:10])}" + (" ..." if len(extra_cols) > 10 else ""))
        if missing_in_file:
            log(f"Missing columns filled with NULL: {', '.join(missing_in_file[:10])}" + (" ..." if len(missing_in_file) > 10 else ""))
    except Exception:
        pass

    # 4) เติมคอลัมน์ที่ยังขาด และเรียงตาม target เพื่อ MERGE
    for col in target_cols:
        if col not in df.columns:
            df[col] = pd.NA

    # 5) ตัดทิ้งคอลัมน์ส่วนเกินออกจากการอัปเซิร์ต (เหลือเฉพาะ target)
    return df[target_cols]

def upsert_via_merge(cn, df: pd.DataFrame, target_tbl: str, key_cols: list, skip_update_cols: list):
    # 1) Create temp staging table with same schema
    with cn.cursor() as cur:
        cur.execute("IF OBJECT_ID('tempdb..#STOStage') IS NOT NULL DROP TABLE #STOStage;")
        cur.execute(f"SELECT TOP (0) * INTO #STOStage FROM {target_tbl};")

        # Force numeric columns in #STOStage to DECIMAL(18,3)
        for col in DECIMAL_3_COLUMNS:
            cur.execute(f"""
IF EXISTS (SELECT 1
           FROM tempdb.sys.columns
           WHERE object_id = OBJECT_ID('tempdb..#STOStage')
             AND name = ?) 
BEGIN
    ALTER TABLE #STOStage ALTER COLUMN [{col}] DECIMAL(18,3) NULL;
END
""", (col,))
        cn.commit()

    # 2) Build INSERT with per-column parameter expressions
    cols = list(df.columns)
    col_list_sql = ", ".join(f"[{c}]" for c in cols)

    # สำหรับคอลัมน์ทศนิยม ใช้ TRY_CONVERT เพื่อกันค่าที่เป็น string/E-notation
    value_exprs = []
    for c in cols:
        if c in DECIMAL_3_COLUMNS:
            value_exprs.append("TRY_CONVERT(decimal(18,3), TRY_CONVERT(float, ?))")
        else:
            value_exprs.append("?")
    values_sql = ", ".join(value_exprs)

    rows = [tuple(None if pd.isna(v) else v for v in row)
            for row in df.itertuples(index=False, name=None)]

    with cn.cursor() as cur:
        cur.fast_executemany = True
        cur.executemany(
            f"INSERT INTO #STOStage ({col_list_sql}) VALUES ({values_sql})",
            rows
        )
        cn.commit()

    # 3) MERGE
    on_clause = " AND ".join([f"t.[{k}] = s.[{k}]" for k in key_cols])

    server_expr_cols = {"CreateDatabaseDatetime": "GETDATE()"}
    server_expr_set = set(server_expr_cols.keys())

    update_cols = [c for c in cols if c not in set(key_cols) | set(skip_update_cols)]
    if update_cols:
        set_parts = []
        for c in update_cols:
            if c in server_expr_set:
                set_parts.append(f"t.[{c}] = {server_expr_cols[c]}")
            else:
                set_parts.append(f"t.[{c}] = s.[{c}]")
        set_clause = ", ".join(set_parts)
    else:
        set_clause = f"t.[{key_cols[0]}] = t.[{key_cols[0]}]"

    insert_cols = ", ".join(f"[{c}]" for c in cols)
    insert_vals_list = []
    for c in cols:
        if c in server_expr_set:
            insert_vals_list.append(server_expr_cols[c])
        else:
            insert_vals_list.append(f"s.[{c}]")
    insert_vals = ", ".join(insert_vals_list)

    merge_sql = f"""
    MERGE {target_tbl} AS t
    USING #STOStage AS s
      ON {on_clause}
    WHEN MATCHED THEN
        UPDATE SET {set_clause}
    WHEN NOT MATCHED BY TARGET THEN
        INSERT ({insert_cols})
        VALUES ({insert_vals});
    """

    with cn.cursor() as cur:
        cur.execute(merge_sql)
    cn.commit()



def normalize_production_month(df: pd.DataFrame) -> pd.DataFrame:
    col = "Production Month"
    if col in df.columns:
        s = df[col].astype(str).str.strip()

        # 1) พยายาม parse ฟอร์แมต MM.YYYY โดยตรง
        dt = pd.to_datetime(s, format="%m.%Y", errors="coerce")

        # 2) ถ้ายัง NaT ให้ลอง parse auto (สำหรับ Excel date / float)
        dt = dt.fillna(pd.to_datetime(s, errors="coerce"))

        # 3) แปลงกลับเป็น string MM.YYYY
        df[col] = dt.dt.strftime("%m.%Y")
    return df



def process_file(
    cn,
    path: Path,
    target_table: str,
    target_cols: List[str],
    archive_dir: Path,
    error_dir: Path,
    sheet_name,
    key_cols: List[str],
    skip_update_cols: List[str],
    cfg: configparser.ConfigParser,
    move_local: bool = True,
):
    log(f"Processing file: {path.name}")
    fhash = file_sha1(path)
    ensure_import_log_table(cn)

    # กัน import ซ้ำจาก hash
    with cn.cursor() as cur:
        cur.execute("SELECT 1 FROM dbo.STO_Import_Log WHERE FileHash = ?", fhash)
        if cur.fetchone():
            log(f"Skip (already imported): {path.name}")
            return "skipped"

    # ---------- READ ----------
    try:
        suffix = path.suffix.lower()
        if suffix == ".csv":
            enc = cfg.get("watcher", "csv_encoding", fallback="utf-8-sig").strip()
            cfg_sep = cfg.get("watcher", "csv_sep", fallback="").strip()

            def _read_with_sep(sep_val):
                return pd.read_csv(
                    path, encoding=enc, sep=sep_val, dtype=str,
                    keep_default_na=True, engine="python"
                )

            df = None
            if cfg_sep:
                try:
                    df = _read_with_sep(cfg_sep)
                except Exception:
                    df = None
            if (df is None) or (len(df.columns) <= 1):
                for sep_try in [",", ";", "\t", "|"]:
                    try:
                        df = _read_with_sep(sep_try)
                        if len(df.columns) > 1:
                            break
                    except Exception:
                        df = None
                if df is None:
                    raise RuntimeError("CSV parse failed: cannot determine delimiter")

        else:
            # XLSX: เลือกชีทที่ขึ้นต้น INV_DOSTS (ถ้าไม่มี ใช้ sheet_name หรือชีทแรก)
            xls = pd.ExcelFile(path, engine="openpyxl")
            sheets = xls.sheet_names
            candidates = [s for s in sheets if s.upper().startswith("INV_DOSTS")]
            selected_sheet = candidates[0] if candidates else (sheet_name or sheets[0])
            df = pd.read_excel(path, sheet_name=selected_sheet, engine="openpyxl", dtype=str)

        # ทำความสะอาดชื่อคอลัมน์พื้นฐาน
        df.columns = [str(c).strip() for c in df.columns]
        log(f"RAW header ({len(df.columns)}): {', '.join(df.columns)}")

    except Exception as e:
        msg = f"Read file error: {e}"
        log(msg)
        with cn.cursor() as cur:
            cur.execute(
                "INSERT INTO dbo.STO_Import_Log(FileName,FileHash,ImportedRows,Status,ErrorMessage) "
                "VALUES (?,?,?,?,?)",
                path.name, fhash, 0, "READ_ERROR", str(e)[:1900]
            )
        cn.commit()
        try:
            html = render_error_html("READ ERROR", {
                "File": path.name, "Hash": fhash,
                "When": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "Error": str(e)
            })
            # แนบไฟล์เฉพาะเมื่อไฟล์ยังอยู่โลคัล
            send_mail(cfg, f"[READ ERROR] {path.name}", html, attachments=[path] if move_local else None)
        except Exception as me:
            log(f"Mail send failed: {me}")
        if move_local:
            try: shutil.move(str(path), str(error_dir / path.name))
            except Exception: pass
        return "read_error"

    # ---------- NORMALIZE ----------
    try:
        log("=== DEBUG COLUMN MATCH ===")
        log(f"File columns ({len(df.columns)}): {', '.join(df.columns)}")
        log(f"Target columns ({len(target_cols)}): {', '.join(target_cols)}")

        # รีเนมคอลัมน์ซ้ำตามลำดับที่พบ (รองรับ .1 จาก pandas)
        df = disambiguate_positional_columns(df)  # To/From Plant → To/From Plant2

        # จัดคอลัมน์ให้ตรง target + เติมคอลัมน์ที่ขาด
        df = normalize_dataframe(df, target_cols, cfg)

        # แปลง Production Month → MM.YYYY
        df = normalize_production_month(df)

        # ปัดทศนิยม 3 ตำแหน่งให้ชุดคอลัมน์ที่กำหนด
        df = normalize_decimal_columns(df, cfg)

        df = normalize_date_columns(df)

        # ลบ leading zeros ในคอลัมน์ตาม requirement
        df = normalize_remove_leading_zeros(df)


    except Exception as e:
        log(f"Normalize warning: {e}")  # ไปลอง MERGE ต่อได้

    # ---------- UPSERT ----------
    try:
        upsert_via_merge(cn, df, target_table, key_cols, skip_update_cols)

        with cn.cursor() as cur:
            cur.execute(
                "INSERT INTO dbo.STO_Import_Log(FileName,FileHash,ImportedRows,Status) "
                "VALUES (?,?,?,?)",
                path.name, fhash, int(len(df)), "OK"
            )
        cn.commit()

        if move_local:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            dst = archive_dir / f"{path.stem}_{ts}{path.suffix}"
            try: shutil.move(str(path), str(dst))
            except Exception: pass
            log(f"UPSERT {len(df)} rows → {target_table}; archived as {dst.name}")
        else:
            if move_local:
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                dst = archive_dir / f"{path.stem}_{ts}{path.suffix}"
                try: shutil.move(str(path), str(dst))
                except Exception: pass
                log(f"UPSERT {len(df)} rows → {target_table}; archived as {dst.name}")
            else:
                log(f"UPSERT {len(df)} rows → {target_table} (FTP mode, no local move)")

            # ✅ ส่งเมลกรณี Success
            try:
                html = render_status_html(
                    "SUCCESS ✅ STO Upload Completed",
                    {
                        "File": path.name,
                        "Rows Imported": len(df),
                        "When": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    }
                )
                send_mail(cfg, f"[STO SUCCESS] {path.name}", html)
            except Exception as me:
                log(f"Mail send failed: {me}")

            return "ok"

    except Exception as e:
        cn.rollback()
        err = "".join(traceback.format_exception_only(type(e), e)).strip()
        with cn.cursor() as cur:
            cur.execute(
                "INSERT INTO dbo.STO_Import_Log(FileName,FileHash,ImportedRows,Status,ErrorMessage) "
                "VALUES (?,?,?,?,?)",
                path.name, fhash, 0, "MERGE_ERROR", err[:1900]
            )
        cn.commit()
        try:
            html = render_error_html("MERGE ERROR", {
                "File": path.name, "Hash": fhash,
                "When": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "Error": err
            })
            send_mail(cfg, f"[MERGE ERROR] {path.name}", html, attachments=[path] if move_local else None)
        except Exception as me:
            log(f"Mail send failed: {me}")
        if move_local:
            try: shutil.move(str(path), str(error_dir / path.name))
            except Exception: pass
        log(f"MERGE ERROR: {err}")
        return "merge_error"

def main():
    cfg = configparser.ConfigParser()
    cfg.read("sto_config.ini", encoding="utf-8")
    patterns = [p.strip() for p in cfg.get("watcher", "file_pattern", fallback="*.csv").split(";") if p.strip()]

    # ----- Local mode paths -----
    watch_dir   = Path(cfg.get("watcher", "watch_dir", fallback="."))
    archive_dir = Path(cfg.get("watcher", "archive_dir", fallback=str(watch_dir / "Archive")))
    error_dir   = Path(cfg.get("watcher", "error_dir",   fallback=str(watch_dir / "Error")))
    interval    = cfg.getint("watcher", "interval_seconds", fallback=20)
    target_table= cfg.get("watcher", "target_table", fallback="[dbo].[STOPlan]")
    sheet_name  = cfg.get("watcher", "sheet_name", fallback=None)

        # Local mode: รองรับหลาย pattern
    files = []
    for pat in patterns:
        files.extend(watch_dir.glob(pat))
    files = sorted(files, key=lambda f: f.stat().st_mtime)

 

    if sheet_name == "None":
        sheet_name = None

    key_cols = [c.strip() for c in cfg.get("watcher", "key_columns").split(",") if c.strip()]
    skip_update_cols = [c.strip() for c in cfg.get("watcher", "do_not_update_columns", fallback="ActualQty,ActualDate").split(",") if c.strip()]

    # ----- FTP settings -----
    use_ftp   = cfg.getboolean("ftp", "enabled", fallback=False)
    base_dir  = cfg.get("ftp", "base_dir", fallback="/")
    file_dir  = ftp_join(base_dir, cfg.get("ftp", "file_dir",  fallback="file"))
    bkp_dir   = ftp_join(base_dir, cfg.get("ftp", "backup_dir",fallback="backup"))
    err_dir_r = ftp_join(base_dir, cfg.get("ftp", "error_dir", fallback="error"))

    # ----- local inbox สำหรับโหมด FTP (อยู่ใน %LOCALAPPDATA%) -----
    inbox_dir = app_data_dir() / "inbox"
    inbox_dir.mkdir(parents=True, exist_ok=True)

    # local archive/error ใช้เฉพาะโหมด Local
    archive_dir.mkdir(parents=True, exist_ok=True)
    error_dir.mkdir(parents=True, exist_ok=True)

    with get_conn(cfg) as cn:
        target_cols, normalized_tbl = fetch_target_columns(cn, target_table)
        log(f"Target table: {normalized_tbl}")
        log(f"Columns ({len(target_cols)}): {', '.join(target_cols)}")
        log(f"Key columns: {key_cols}")
        log(f"Skip-update columns: {skip_update_cols}")

        ftp = ftp_connect(cfg) if use_ftp else None
        seen = {}
        # FTP mode:

        while True:
            try:
                if use_ftp:
                    # ---------- FTP MODE ----------
                    try:
                        ftp_cwd(ftp, file_dir)
                    except Exception as e:
                        log(f"FTP cwd error: {e}; reconnecting ...")
                        try: ftp.close()
                        except Exception: pass
                        time.sleep(3)
                        ftp = ftp_connect(cfg)
                        ftp_cwd(ftp, file_dir)
                    
                    names = ftp_list_sorted_by_mtime(ftp, patterns)

                    # names = ftp_list_xlsx_sorted_by_mtime(ftp)  # เก่า -> ใหม่
                    for name in names:
                        if not ftp_wait_stable(ftp, name, wait_sec=4, tries=3):
                            continue

                        local_path = inbox_dir / name
                        ftp_download(ftp, name, local_path)

                        status = process_file(
                            cn, local_path, normalized_tbl, target_cols,
                            Path("."), Path("."), sheet_name, key_cols, skip_update_cols, cfg,
                            move_local=False  # 👈 สำคัญ: ไม่ย้ายในเครื่อง
                        )

                        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                        new_name = f"{Path(name).stem}_{ts}{Path(name).suffix}"
                        if status in ("ok", "skipped"):
                            ftp_move(ftp, file_dir, name, bkp_dir, new_name)
                        else:
                            ftp_move(ftp, file_dir, name, err_dir_r, new_name)

                        # ลบไฟล์ชั่วคราวทันที
                        try: 
                            # local_path.unlink(missing_ok=True)
                            purge_leftover_inbox(inbox_dir,2)
                        except Exception: pass

                else:
                    # ---------- LOCAL MODE ----------
                    files = sorted(watch_dir.glob("*.xlsx"), key=lambda f: f.stat().st_mtime)
                    for p in files:
                        stat = p.stat()
                        key = (p.name, stat.st_mtime, stat.st_size)
                        prev = seen.get(p.name)
                        seen[p.name] = key
                        if prev is None:
                            log(f"Detected new file (waiting for stability): {p.name}")
                            continue
                        try:
                            with open(p, "rb"): pass
                        except Exception:
                            log(f"File is locked: {p.name}")
                            continue

                        process_file(
                            cn, p, normalized_tbl, target_cols,
                            archive_dir, error_dir, sheet_name, key_cols, skip_update_cols, cfg,
                            move_local=True   # โหมด local ย้ายลงโฟลเดอร์ในเครื่อง
                        )

            except KeyboardInterrupt:
                log("Interrupted by user."); break
            except Exception as e:
                log(f"Loop error: {e}")
                if use_ftp:
                    try: ftp.close()
                    except Exception: pass
                    time.sleep(3)
                    try: ftp = ftp_connect(cfg)
                    except Exception as ee:
                        log(f"FTP reconnect failed: {ee}")
            time.sleep(interval)

if __name__ == "__main__":
    main()