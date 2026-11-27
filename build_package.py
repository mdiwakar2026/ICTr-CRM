"""Build shareable ZIP packages of the CRM into dist/.

  dist/ICTP_CRM_v<ver>.zip          - app + current member data (share with authorised staff only)
  dist/ICTP_CRM_v<ver>_blank.zip    - app with an empty database (safe to share widely)

Never packaged: .env (passwords/keys), backups, Aadhaar uploads, audit/message logs.
"""
import io
import zipfile
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from config import Config
from crm.excel_store import AUDIT_FIELDS, COMM_FIELDS, ExcelStore

VERSION = "1.0"
ROOT = Path(__file__).resolve().parent
DIST = ROOT / "dist"
TOP = "ICTP_CRM"

FILES = ["app.py", "config.py", "setup_admin.py", "requirements.txt", ".env.example",
         "install.bat", "run_crm.bat", "reset_password.bat", "START_HERE.txt", "README.md"]
DIRS = ["crm", "templates", "static"]
CRLF = {".bat", ".txt"}


def iter_sources():
    for f in FILES:
        yield ROOT / f
    for d in DIRS:
        for p in sorted((ROOT / d).rglob("*")):
            if p.is_file() and "__pycache__" not in p.parts and p.suffix != ".pyc":
                yield p


def clean_database_bytes() -> bytes:
    """Members sheet from the live CRM (or the original import) with private logs removed."""
    live = ROOT / "data" / "ICTr_CRM_Database.xlsx"
    if not live.exists():
        tmp = ROOT / "dist" / "_seed.xlsx"
        tmp.parent.mkdir(exist_ok=True)
        ExcelStore(tmp, ROOT / "dist" / "_bk", 1, 2000).ensure(Config.SOURCE_EXCEL)
        live = tmp
    wb = load_workbook(live)
    ws = wb["Members"]
    headers = [c.value for c in ws[1]]
    for col_name in ("Aadhaar File", "Aadhaar Uploaded On"):  # documents are not shipped
        if col_name in headers:
            ci = headers.index(col_name) + 1
            for r in range(2, ws.max_row + 1):
                ws.cell(r, ci).value = ""
    for title, fields in (("Communications", COMM_FIELDS), ("AuditLog", AUDIT_FIELDS)):
        wb.remove(wb[title])
        new = wb.create_sheet(title)
        ExcelStore._write_header(new, fields)
    wb["AuditLog"].append([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "system", "package",
                           f"Installed from package v{VERSION} ({ws.max_row - 1} members)"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build(with_data: bool) -> Path:
    DIST.mkdir(exist_ok=True)
    out = DIST / f"ICTP_CRM_v{VERSION}{'' if with_data else '_blank'}.zip"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for p in iter_sources():
            rel = p.relative_to(ROOT).as_posix()
            data = p.read_bytes()
            if p.suffix in CRLF:  # Windows batch/text files need CRLF line endings
                data = data.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
            z.writestr(f"{TOP}/{rel}", data)
        z.writestr(f"{TOP}/data/backups/", "")
        z.writestr(f"{TOP}/uploads/aadhaar/", "")
        if with_data:
            z.writestr(f"{TOP}/data/ICTr_CRM_Database.xlsx", clean_database_bytes())
    return out


if __name__ == "__main__":
    for flag in (True, False):
        path = build(flag)
        print(f"Built {path.relative_to(ROOT)}  ({path.stat().st_size // 1024} KB)")
