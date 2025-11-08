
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
import pyodbc
import re
import numpy as np
import sys

def ftp_connect(cfg) -> FTP:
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

def ftp_cwd(ftp: FTP, path: str):
    # รองรับ path ซ้อนหลายชั้น
    for part in path.strip("/").split("/"):
        if not part:
            continue
        try:
            ftp.cwd(part)
        except error_perm:
            ftp.mkd(part)
            ftp.cwd(part)

def ftp_pwd_join(*parts) -> str:
    return "/".join([p.strip("/")] if len(parts)==1 else [parts[0].strip("/")] + [x.strip("/") for x in parts[1:]])

def ftp_list_xlsx_sorted_by_mtime(ftp: FTP) -> list[str]:
    # ใช้ NLST + MDTM (ถ้าเซิร์ฟเวอร์รองรับ) เพื่อเรียงเก่า→ใหม่
    names = [n for n in ftp.nlst() if n.lower().endswith(".xlsx")]
    items = []
    for n in names:
        try:
            resp = ftp.sendcmd(f"MDTM {n}")  # '213 20251028HHMMSS'
            ts = resp.split()[1]
            dt = datetime.strptime(ts, "%Y%m%d%H%M%S")
        except Exception:
            # ถ้าไม่มี MDTM ให้ดันไว้ท้าย ๆ ด้วยเวลา now
            dt = datetime.utcnow()
        items.append((dt, n))
    items.sort(key=lambda x: x[0])
    return [n for _, n in items]

def ftp_wait_stable(ftp: FTP, name: str, wait_sec=4, tries=3) -> bool:
    # รอจนขนาดไฟล์คงที่ 2 ครั้งติด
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

def ftp_rename_move(ftp: FTP, cur_dir: str, name: str, dst_dir: str, new_name: str):
    # ย้ายด้วย rename ข้ามโฟลเดอร์
    src = ftp_pwd_join(cur_dir, name)
    dst = ftp_pwd_join(dst_dir, new_name)
    # ensure dst dir exists
    here = ftp.pwd()
    ftp_cwd(ftp, dst_dir)
    ftp.cwd(here)
    ftp.rename(src, dst)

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

def normalize_decimal_columns(df: pd.DataFrame) -> pd.DataFrame:
    for col in DECIMAL_3_COLUMNS:
        if col in df.columns:
            # แปลงด้วยการดึงเลขจากสตริงก่อน
            cleaned = df[col].map(_extract_numeric)
            df[col] = pd.to_numeric(cleaned, errors="coerce").round(3)
    return df

def app_base_dir():
    if getattr(sys, 'frozen', False):  # ถ้าเป็น onefile exe
        return Path(sys.executable).parent
    return Path(__file__).parent

def log(msg):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line, flush=True)
    try:
        log_file = app_base_dir() / "sto_watcher.log"   # ✅ พาธอยู่ข้าง exe
        with open(log_file, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception as e:
        print(f"Log error: {e}", flush=True)

def file_sha1(path: Path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as fp:
        for chunk in iter(lambda: fp.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()

# def get_conn(cfg: configparser.ConfigParser):
#     driver = cfg.get("sqlserver", "driver", fallback="{ODBC Driver 17 for SQL Server}")
#     server = cfg.get("sqlserver", "server")
#     database = cfg.get("sqlserver", "database")
#     uid = cfg.get("sqlserver", "uid", fallback=None)
#     pwd = cfg.get("sqlserver", "pwd", fallback=None)
#     trusted = cfg.getboolean("sqlserver", "trusted_connection", fallback=False)

#     if trusted:
#         conn_str = f"DRIVER={driver};SERVER={server};DATABASE={database};Trusted_Connection=yes;"
#     else:
#         conn_str = f"DRIVER={driver};SERVER={server};DATABASE={database};UID={uid};PWD={pwd};"
#     log(f"Connecting to SQL Server: {server}/{database}")
#     return pyodbc.connect(conn_str, autocommit=False)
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

# def fetch_target_columns(cn, table_qualified: str):
#     tbl = table_qualified.replace('[', '').replace(']', '')
#     if '.' not in tbl:
#         tbl = 'dbo.' + tbl
#     q = """
#     SELECT c.name
#     FROM sys.columns c
#     JOIN sys.objects o ON o.object_id = c.object_id
#     JOIN sys.schemas s ON s.schema_id = o.schema_id
#     WHERE o.type = 'U' AND (s.name + '.' + o.name) = @full
#     ORDER BY c.column_id;
#     """
#     with cn.cursor() as cur:
#         cur.execute(q, full=tbl)
#         cols = [r[0] for r in cur.fetchall()]
#     if not cols:
#         raise RuntimeError(f"Table not found: {tbl}")
#     return cols, tbl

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


def normalize_dataframe(df: pd.DataFrame, target_cols):
    for col in target_cols:
        if col not in df.columns:
            df[col] = pd.NA
    df = df[target_cols]
    return df

# def upsert_via_merge(cn, df: pd.DataFrame, target_tbl: str, key_cols: list, skip_update_cols: list):
#     # Create temp staging table with same schema
#     with cn.cursor() as cur:
#         cur.execute(f"IF OBJECT_ID('tempdb..#STOStage') IS NOT NULL DROP TABLE #STOStage;")
#         cur.execute(f"SELECT TOP (0) * INTO #STOStage FROM {target_tbl};")
#         cn.commit()

#     # Bulk insert rows into #STOStage
#     cols = list(df.columns)
#     insert_placeholders = ", ".join(["?"] * len(cols))
#     cols_sql = ", ".join(f"[{c}]" for c in cols)
#     with cn.cursor() as cur:
#         cur.fast_executemany = True
#         cur.executemany(f"INSERT INTO #STOStage ({cols_sql}) VALUES ({insert_placeholders})",
#                         [tuple(None if pd.isna(v) else v for v in row) for row in df.itertuples(index=False, name=None)])
#         cn.commit()

#     # Build MERGE statement
#     # ON clause from keys
#     on_clause = " AND ".join([f"t.[{k}] = s.[{k}]" for k in key_cols])

#     # UPDATE set list: all columns except keys and skip_update_cols
#     update_cols = [c for c in cols if c not in set(key_cols) | set(skip_update_cols)]
#     if update_cols:
#         set_clause = ", ".join([f"t.[{c}] = s.[{c}]" for c in update_cols])
#     else:
#         # if nothing to update, perform a no-op to keep syntax valid
#         set_clause = "t.[{0}] = t.[{0}]".format(key_cols[0])

#     # INSERT columns (all)
#     insert_cols = ", ".join(f"[{c}]" for c in cols)
#     insert_vals = ", ".join(f"s.[{c}]" for c in cols)

#     merge_sql = f"""
#     MERGE {target_tbl} AS t
#     USING #STOStage AS s
#       ON {on_clause}
#     WHEN MATCHED THEN
#         UPDATE SET {set_clause}
#     WHEN NOT MATCHED BY TARGET THEN
#         INSERT ({insert_cols})
#         VALUES ({insert_vals});
#     """

#     with cn.cursor() as cur:
#         cur.execute(merge_sql)
#     cn.commit()

# def upsert_via_merge(cn, df: pd.DataFrame, target_tbl: str, key_cols: list, skip_update_cols: list):
#     # Create temp staging table with same schema
#     with cn.cursor() as cur:
#         cur.execute("IF OBJECT_ID('tempdb..#STOStage') IS NOT NULL DROP TABLE #STOStage;")
#         cur.execute(f"SELECT TOP (0) * INTO #STOStage FROM {target_tbl};")
#         cn.commit()

#     # Bulk insert rows into #STOStage
#     cols = list(df.columns)
#     insert_placeholders = ", ".join(["?"] * len(cols))
#     cols_sql = ", ".join(f"[{c}]" for c in cols)
#     with cn.cursor() as cur:
#         cur.fast_executemany = True
#         cur.executemany(
#             f"INSERT INTO #STOStage ({cols_sql}) VALUES ({insert_placeholders})",
#             [tuple(None if pd.isna(v) else v for v in row) for row in df.itertuples(index=False, name=None)]
#         )
#         cn.commit()

#     # Build MERGE statement
#     # ON clause from keys
#     on_clause = " AND ".join([f"t.[{k}] = s.[{k}]" for k in key_cols])

#     # ระบุคอลัมน์ที่ต้องการให้คำนวณฝั่ง SQL Server (ตอนนี้มี CreateDatabaseDatetime = GETDATE())
#     server_expr_cols = {"CreateDatabaseDatetime": "GETDATE()"}
#     server_expr_set = set(server_expr_cols.keys())

#     # UPDATE set list: all columns except keys and skip_update_cols
#     update_cols = [c for c in cols if c not in set(key_cols) | set(skip_update_cols)]
#     if update_cols:
#         set_parts = []
#         for c in update_cols:
#             if c in server_expr_set:
#                 set_parts.append(f"t.[{c}] = {server_expr_cols[c]}")
#             else:
#                 set_parts.append(f"t.[{c}] = s.[{c}]")
#         set_clause = ", ".join(set_parts)
#     else:
#         # if nothing to update, perform a no-op to keep syntax valid
#         set_clause = f"t.[{key_cols[0]}] = t.[{key_cols[0]}]"

#     # INSERT columns (all)
#     insert_cols = ", ".join(f"[{c}]" for c in cols)
#     insert_vals_list = []
#     for c in cols:
#         if c in server_expr_set:
#             insert_vals_list.append(server_expr_cols[c])   # ใช้ GETDATE() ตอน INSERT
#         else:
#             insert_vals_list.append(f"s.[{c}]")
#     insert_vals = ", ".join(insert_vals_list)

#     merge_sql = f"""
#     MERGE {target_tbl} AS t
#     USING #STOStage AS s
#       ON {on_clause}
#     WHEN MATCHED THEN
#         UPDATE SET {set_clause}
#     WHEN NOT MATCHED BY TARGET THEN
#         INSERT ({insert_cols})
#         VALUES ({insert_vals});
#     """

#     with cn.cursor() as cur:
#         cur.execute(merge_sql)
#     cn.commit()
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

# def normalize_decimal_columns(df: pd.DataFrame) -> pd.DataFrame:
#     for col in DECIMAL_3_COLUMNS:
#         if col in df.columns:
#             s = df[col].astype(str).str.strip()
#             s = s.str.replace(",", "", regex=False)  # ลบ comma 1,234.56
#             s = s.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "-": pd.NA})
#             df[col] = pd.to_numeric(s, errors='coerce').round(3)
#     return df


def process_file(cn, xlsx_path: Path, target_table: str, target_cols: list, archive_dir: Path, error_dir: Path, sheet_name, key_cols, skip_update_cols):
    log(f"Processing file: {xlsx_path.name}")
    fhash = file_sha1(xlsx_path)
    ensure_import_log_table(cn)

    with cn.cursor() as cur:
        cur.execute("SELECT 1 FROM dbo.STO_Import_Log WHERE FileHash = ?", fhash)
        if cur.fetchone():
            log(f"Skip (already imported): {xlsx_path.name}")
            return "skipped"

    try:
        df = pd.read_excel(xlsx_path, sheet_name=sheet_name)
    except Exception as e:
        msg = f"Read Excel error: {e}"
        log(msg)
        with cn.cursor() as cur:
            cur.execute("INSERT INTO dbo.STO_Import_Log(FileName, FileHash, ImportedRows, Status, ErrorMessage) VALUES (?,?,?,?,?)",
                        xlsx_path.name, fhash, 0, "READ_ERROR", str(e)[:1900])
            cn.commit()
        shutil.move(str(xlsx_path), str(error_dir / xlsx_path.name))
        return "read_error"

    df.columns = [str(c).strip() for c in df.columns]
    df = normalize_dataframe(df, target_cols)
    df = normalize_production_month(df)
    df = normalize_decimal_columns(df)  

    try:
        upsert_via_merge(cn, df, target_table, key_cols, skip_update_cols)
        with cn.cursor() as cur:
            cur.execute("INSERT INTO dbo.STO_Import_Log(FileName, FileHash, ImportedRows, Status) VALUES (?,?,?,?)",
                        xlsx_path.name, fhash, int(len(df)), "OK")
        cn.commit()
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        dst = archive_dir / f"{xlsx_path.stem}_{ts}{xlsx_path.suffix}"
        shutil.move(str(xlsx_path), str(dst))
        log(f"UPSERT {len(df)} rows → {target_table}; archived as {dst.name}")
        return "ok"
    except Exception as e:
        cn.rollback()
        err = "".join(traceback.format_exception_only(type(e), e)).strip()
        with cn.cursor() as cur:
            cur.execute("INSERT INTO dbo.STO_Import_Log(FileName, FileHash, ImportedRows, Status, ErrorMessage) VALUES (?,?,?,?,?)",
                        xlsx_path.name, fhash, 0, "MERGE_ERROR", err[:1900])
        cn.commit()
        shutil.move(str(xlsx_path), str(error_dir / xlsx_path.name))
        log(f"MERGE ERROR: {err}")
        return "merge_error"

def main():
    cfg = configparser.ConfigParser()
    cfg.read("sto_config.ini", encoding="utf-8")
    watch_dir = Path(cfg.get("watcher", "watch_dir"))
    archive_dir = Path(cfg.get("watcher", "archive_dir", fallback=str(watch_dir / "Archive")))
    error_dir = Path(cfg.get("watcher", "error_dir", fallback=str(watch_dir / "Error")))
    interval = cfg.getint("watcher", "interval_seconds", fallback=20)
    target_table = cfg.get("watcher", "target_table", fallback="[dbo].[STOPlan]")
    sheet_name = cfg.get("watcher", "sheet_name", fallback=None)
    if sheet_name == "None":
        sheet_name = None

    # Key columns and excluded update columns from config
    key_cols = [c.strip() for c in cfg.get("watcher", "key_columns").split(",") if c.strip()]
    skip_update_cols = [c.strip() for c in cfg.get("watcher", "do_not_update_columns", fallback="ActualQty,ActualDate").split(",") if c.strip()]

    archive_dir.mkdir(parents=True, exist_ok=True)
    error_dir.mkdir(parents=True, exist_ok=True)

    with get_conn(cfg) as cn:
        target_cols, normalized_tbl = fetch_target_columns(cn, target_table)
        log(f"Target table: {normalized_tbl}")
        log(f"Columns ({len(target_cols)}): {', '.join(target_cols)}")
        log(f"Key columns: {key_cols}")
        log(f"Skip-update columns: {skip_update_cols}")

        seen = {}
        while True:
            try:
                # for p in sorted(watch_dir.glob("*.xlsx")):
                # เรียงลำดับไฟล์จากวันแก้ไขน้อย → มาก (เก่าก่อน ใหม่ทีหลัง)
                files = sorted(watch_dir.glob("*.xlsx"), key=lambda f: f.stat().st_mtime)
                log(f"Queue order: {', '.join([f.name for f in files])}")  # Debug ดูลำดับไฟล์
                for p in files:
                    stat = p.stat()
                    key = (p.name, stat.st_mtime, stat.st_size)
                    prev = seen.get(p.name)
                    seen[p.name] = key
                    if prev is None:
                        log(f"Detected new file (waiting for stability): {p.name}")
                        continue
                    try:
                        with open(p, "rb"):
                            pass
                    except Exception:
                        log(f"File is locked: {p.name}")
                        continue

                    process_file(cn, p, normalized_tbl, target_cols, archive_dir, error_dir, sheet_name, key_cols, skip_update_cols)
            except KeyboardInterrupt:
                log("Interrupted by user.")
                break
            except Exception as e:
                log(f"Loop error: {e}")
            time.sleep(interval)

if __name__ == "__main__":
    main()
