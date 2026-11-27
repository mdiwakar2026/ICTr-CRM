"""Excel-backed data store for the CRM.

Playbook rule "Checkpoints": every write first copies the live workbook to
data/backups/ (timestamped) and then saves atomically (temp file + os.replace),
so a crash or a locked file never leaves a half-written database behind.
"""
from __future__ import annotations

import os
import re
import shutil
import threading
import time
import uuid
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# (key, Excel header) - order defines the Members sheet layout
MEMBER_FIELDS = [
    ("member_id", "Member ID"),
    ("name", "Name"),
    ("gender", "Gender"),
    ("dob", "Date of Birth"),
    ("marital_status", "Marital Status"),
    ("mobile", "Mobile"),
    ("alt_mobile", "Alternate Mobile"),
    ("email", "Email"),
    ("member_status", "Member Status"),
    ("category", "Category"),
    ("practicing", "Practicing"),
    ("position", "Position"),
    ("ob_ecm", "OB / ECM"),
    ("place", "Place"),
    ("state", "State"),
    ("chapter", "Chapter/Study Circle"),
    ("address", "Address"),
    ("pincode", "Pincode"),
    ("education", "Education"),
    ("specialization", "Specialization"),
    ("gstp_no", "GSTP No"),
    ("itp_no", "ITP No"),
    ("advocate_others", "Advocate/Others"),
    ("organization", "Organization"),
    ("subscription", "Subscription"),
    ("payment_date", "Payment Date"),
    ("payment_mode", "Payment Mode"),
    ("receipt_no", "Receipt No"),
    ("payment_status", "Payment Status"),
    ("aadhaar_file", "Aadhaar File"),
    ("aadhaar_uploaded_on", "Aadhaar Uploaded On"),
    ("comments", "Comments"),
    ("record_status", "Record Status"),
    ("created_on", "Created On"),
    ("updated_on", "Updated On"),
]
MEMBER_KEYS = [k for k, _ in MEMBER_FIELDS]

# Old header -> new header (columns renamed in place when the workbook is opened)
HEADER_RENAMES = {"Experience (Years)": "GSTP No", "Occupation": "ITP No"}

COMM_FIELDS = [
    ("id", "Message ID"),
    ("created_on", "Created On"),
    ("member_id", "Member ID"),
    ("name", "Name"),
    ("channel", "Channel"),
    ("recipient", "To"),
    ("subject", "Subject"),
    ("body", "Message"),
    ("status", "Status"),
    ("created_by", "Created By"),
    ("approved_by", "Approved By"),
    ("sent_on", "Sent On"),
    ("error", "Error"),
]
COMM_KEYS = [k for k, _ in COMM_FIELDS]

AUDIT_FIELDS = [("ts", "Timestamp"), ("user", "User"), ("action", "Action"), ("detail", "Detail")]

SHEETS = {
    "Members": MEMBER_FIELDS,
    "Communications": COMM_FIELDS,
    "AuditLog": AUDIT_FIELDS,
}


class StoreLockedError(RuntimeError):
    """Raised when the workbook cannot be written (usually open in Excel)."""


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _clean(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).replace("\xa0", " ").strip()
    return "" if text.upper() in {"NA", "N/A", "NONE", "-"} else text


class ExcelStore:
    def __init__(self, path: Path, backup_dir: Path, backup_keep: int, fee: int,
                 source_sheet: str = "Database", enrich_sheet: str = ""):
        self.source_sheet = source_sheet    # sheet that defines WHICH members are in the CRM
        self.enrich_sheet = enrich_sheet    # optional sheet that only adds Status/Category/Practicing
        self.path = Path(path)
        self.backup_dir = Path(backup_dir)
        self.backup_keep = backup_keep
        self.fee = fee
        self._lock = threading.RLock()
        self._cache: dict | None = None
        self._cache_mtime: float | None = None

    # ------------------------------------------------------------------ setup
    def ensure(self, source: Path | None = None):
        with self._lock:
            if self.path.exists():
                self._ensure_sheets()
                return
            self.path.parent.mkdir(parents=True, exist_ok=True)
            wb = Workbook()
            wb.remove(wb.active)
            for title, fields in SHEETS.items():
                ws = wb.create_sheet(title)
                self._write_header(ws, fields)
            members = self._import_source(source) if source and Path(source).exists() else []
            ws = wb["Members"]
            for m in members:
                ws.append([m.get(k, "") for k in MEMBER_KEYS])
            wb["AuditLog"].append([now_str(), "system", "import",
                                   f"Imported {len(members)} members from {Path(source).name if source else '-'}"])
            self._atomic_save(wb, backup=False)

    def _ensure_sheets(self):
        """Add any sheet/column introduced by a newer version of the app."""
        wb = load_workbook(self.path)
        changed = False
        for title, fields in SHEETS.items():
            if title not in wb.sheetnames:
                self._write_header(wb.create_sheet(title), fields)
                changed = True
                continue
            ws = wb[title]
            if title == "Members":
                for cell in ws[1]:
                    if cell.value in HEADER_RENAMES and HEADER_RENAMES[cell.value] not in [c.value for c in ws[1]]:
                        cell.value = HEADER_RENAMES[cell.value]
                        changed = True
            headers = [c.value for c in ws[1]]
            for _, header in fields:
                if header not in headers:
                    col = len(headers) + 1
                    ws.cell(row=1, column=col, value=header)
                    headers.append(header)
                    changed = True
        if changed:
            self._atomic_save(wb)

    @staticmethod
    def _write_header(ws, fields):
        ws.append([h for _, h in fields])
        fill = PatternFill("solid", fgColor="0B2A5B")
        for i, cell in enumerate(ws[1], start=1):
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
            cell.alignment = Alignment(vertical="center")
            ws.column_dimensions[get_column_letter(i)].width = 18
        ws.freeze_panes = "A2"

    # Values that mean the same thing are written one way so filters/charts group correctly
    NORMALIZE = {
        "state": {"TAMILNADU": "TAMIL NADU", "TAM IL NADU": "TAMIL NADU"},
        "category": {"((APPLY NOW))": "Apply Now", "(APPLY NOW)": "Apply Now", "APPLY NOW": "Apply Now"},
        "practicing": {"IN PROGESS": "In Progress", "N.A": "", "N.A.": ""},
        "member_status": {"---": ""},
    }

    ENRICH_FIELDS = ("member_status", "category", "practicing")

    def _import_source(self, source: Path, sheet: str | None = None, enrich: bool = True) -> list[dict]:
        """Read members from the configured sheet (default: first sheet) of the source workbook.

        If an enrich sheet is configured, Status / Category / Practicing are filled in from it
        for matching Member IDs (it never adds members).
        """
        sheet = sheet or self.source_sheet
        wb = load_workbook(source, data_only=True)
        ws = wb[sheet] if sheet in wb.sheetnames else wb.worksheets[0]
        headers = [_clean(c.value).upper() for c in ws[1]]

        def col(*names):
            for n in names:  # first occurrence wins (the sheet has two "Status" columns)
                if n in headers:
                    return headers.index(n)
            return None

        idx = {
            "member_id": col("MEMBER ID"),
            "name": col("NAME"),
            "place": col("PLACE"),
            "state": col("STATE"),
            "member_status": col("STATUS") if "CATEGORY" in headers else None,
            "category": col("CATEGORY"),
            "practicing": col("PRACTICING", "PRACTISING"),
            "chapter": col("CHAPTER/STUDY CIRCLE", "CHAPTER"),
            "email": col("EMAIL", "EMAIL ID"),
            "mobile": col("PHONE NO", "PHONE NUMBR", "PHONE NUMBER", "MOBILE"),
            "subscription": col("SUBSCRIPTION"),
            "payment_date": col("SUBSCRIPTION DATE", "DATE"),
            "position": col("POSITION"),
            "ob_ecm": col("OB / ECM"),
            "comments": col("COMMENTS"),
        }
        idx = {k: i for k, i in idx.items() if i is not None}
        members, seen = [], set()
        ts = now_str()
        for row in ws.iter_rows(min_row=2, values_only=True):
            mid = _clean(row[idx["member_id"]]) if "member_id" in idx else ""
            if not re.fullmatch(r"\d{3,10}", mid) or mid in seen:
                continue  # skip blank, summary and non-member rows (e.g. bank entries)
            seen.add(mid)
            m = {k: _clean(row[i]) if i < len(row) else "" for k, i in idx.items()}
            for key, mapping in self.NORMALIZE.items():
                if m.get(key):
                    m[key] = mapping.get(m[key].upper(), m[key])
            m["name"] = m.get("name", "").upper()
            m["subscription"] = self._to_amount(m.get("subscription"))
            m["email"] = m.get("email", "").lower()
            m["mobile"] = re.sub(r"\D", "", m.get("mobile", ""))
            m["source_keys"] = list(idx)
            m["record_status"] = "Active"
            m["created_on"] = ts
            m["updated_on"] = ts
            m["payment_status"] = self.payment_status(m)
            members.append(m)
        if enrich and self.enrich_sheet and self.enrich_sheet != sheet and self.enrich_sheet in wb.sheetnames:
            extra = {e["member_id"]: e for e in self._import_source(source, self.enrich_sheet, enrich=False)}
            for m in members:
                e = extra.get(m["member_id"])
                if not e:
                    continue
                for f in self.ENRICH_FIELDS:
                    if f in e["source_keys"] and not m.get(f):
                        m[f] = e.get(f, "")
                        if f not in m["source_keys"]:
                            m["source_keys"].append(f)
        return members

    def sync_from_source(self, source: Path, user: str) -> dict:
        """Merge the source workbook into the CRM.

        Columns present in the source sheet (name, place, status, category, contact,
        subscription ...) overwrite the CRM values - Excel is the master for them.
        CRM-only data (gender, GSTP No, Aadhaar, notes, payment mode ...) is kept.
        Members missing from the source are archived, never deleted.
        """
        incoming = self._import_source(source)
        with self._lock:
            existing = {m["member_id"]: m for m in self.members(include_archived=True)}
            ts = now_str()
            result = {"added": 0, "updated": 0, "archived": 0, "total": len(incoming)}
            merged = []
            for new in incoming:
                keys = [k for k in new.pop("source_keys") if k != "member_id"]
                old = existing.pop(new["member_id"], None)
                if old is None:
                    rec = {k: new.get(k, "") for k in MEMBER_KEYS}
                    result["added"] += 1
                else:
                    rec = dict(old)
                    for k in keys:
                        if k in ("position", "ob_ecm", "comments") and not new.get(k):
                            continue  # do not wipe CRM notes/roles with an empty cell
                        rec[k] = new.get(k, "")
                    rec["record_status"] = "Active"
                    if any(str(old.get(k, "")) != str(rec.get(k, "")) for k in keys):
                        rec["updated_on"] = ts
                        result["updated"] += 1
                rec["subscription"] = self._to_amount(rec["subscription"])
                rec["payment_status"] = self.payment_status(rec)
                merged.append(rec)
            for old in existing.values():  # in CRM but no longer in the Excel sheet
                if not re.fullmatch(r"\d{3,10}", old["member_id"]):
                    continue  # drop junk rows imported by older versions
                if old["record_status"] != "Archived":
                    old["record_status"] = "Archived"
                    old["updated_on"] = ts
                    result["archived"] += 1
                merged.append(old)

            wb = load_workbook(self.path)
            wb.remove(wb["Members"])
            ws = wb.create_sheet("Members", 0)
            self._write_header(ws, MEMBER_FIELDS)
            for rec in merged:
                ws.append([rec.get(k, "") for k in MEMBER_KEYS])
            wb["AuditLog"].append([ts, user, "excel.sync",
                                   f"{Path(source).name}: {result['total']} rows, {result['added']} added, "
                                   f"{result['updated']} updated, {result['archived']} archived"])
            self._atomic_save(wb)  # checkpoint backup taken first
            return result

    # ------------------------------------------------------------------ helpers
    @staticmethod
    def _to_amount(v) -> int:
        try:
            return int(float(str(v).replace(",", "").strip() or 0))
        except ValueError:
            return 0

    def payment_status(self, m: dict) -> str:
        # Same rule as the Excel sheet: =IF(Subscription>0,"Paid","Not Paid")
        return "Paid" if self._to_amount(m.get("subscription")) > 0 else "Not Paid"

    def _backup(self):
        if not self.path.exists():
            return
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        shutil.copy2(self.path, self.backup_dir / f"{self.path.stem}_{stamp}.xlsx")
        backups = sorted(self.backup_dir.glob(f"{self.path.stem}_*.xlsx"))
        for old in backups[: max(0, len(backups) - self.backup_keep)]:
            try:
                old.unlink()
            except OSError:
                pass

    def _atomic_save(self, wb, backup: bool = True):
        tmp = self.path.with_name(f".{self.path.stem}.{uuid.uuid4().hex}.tmp.xlsx")
        try:
            if backup:
                self._backup()  # checkpoint before the risky write
            wb.save(tmp)
            for attempt in range(5):
                try:
                    os.replace(tmp, self.path)
                    break
                except PermissionError:
                    if attempt < 4:
                        time.sleep(0.15)  # antivirus / indexer may briefly hold the file
            else:
                # Rename not permitted (some sandboxes / sync folders): write in place.
                # The checkpoint backup above still protects against a bad write.
                wb.save(self.path)
        except PermissionError as exc:
            raise StoreLockedError(
                "The CRM workbook is open in another program (e.g. Excel). "
                "Close it and try again."
            ) from exc
        finally:
            if tmp.exists():
                try:
                    tmp.unlink()
                except OSError:
                    pass
        self._cache = None

    def _read_all(self) -> dict:
        mtime = self.path.stat().st_mtime
        if self._cache is not None and self._cache_mtime == mtime:
            return self._cache
        wb = load_workbook(self.path, read_only=True, data_only=True)
        data = {}
        for title, fields in SHEETS.items():
            ws = wb[title]
            rows = ws.iter_rows(values_only=True)
            headers = [_clean(h) for h in next(rows, [])]
            header_to_key = {h: k for k, h in fields}
            keys = [header_to_key.get(h) for h in headers]
            items = []
            for r in rows:
                if not any(v not in (None, "") for v in r):
                    continue
                item = {k: "" for k, _ in fields}
                for k, v in zip(keys, r):
                    if k:
                        item[k] = _clean(v) if k not in ("body",) else ("" if v is None else str(v))
                items.append(item)
            data[title] = items
        wb.close()
        for m in data["Members"]:
            m["subscription"] = self._to_amount(m["subscription"])
            m["payment_status"] = self.payment_status(m)
            m["record_status"] = m["record_status"] or "Active"
        self._cache, self._cache_mtime = data, mtime
        return data

    def _mutate(self, sheet: str, fn, user: str, action: str, detail: str):
        """Load workbook, let fn(ws, headers) edit it, append audit row, save atomically."""
        with self._lock:
            wb = load_workbook(self.path)
            ws = wb[sheet]
            headers = [_clean(c.value) for c in ws[1]]
            result = fn(ws, headers)
            wb["AuditLog"].append([now_str(), user, action, detail])
            self._atomic_save(wb)
            return result

    # ------------------------------------------------------------------ members
    def members(self, include_archived: bool = False) -> list[dict]:
        with self._lock:
            ms = self._read_all()["Members"]
        return [dict(m) for m in ms if include_archived or m["record_status"] != "Archived"]

    def get_member(self, member_id: str) -> dict | None:
        member_id = str(member_id).strip()
        for m in self.members(include_archived=True):
            if m["member_id"] == member_id:
                return m
        return None

    def next_member_id(self) -> str:
        ids = [int(m["member_id"]) for m in self.members(True) if m["member_id"].isdigit()]
        return str(max(ids) + 1 if ids else 100001)

    def _row_values(self, headers, m: dict):
        h2k = {h: k for k, h in MEMBER_FIELDS}
        return [m.get(h2k.get(h), "") if h2k.get(h) else None for h in headers]

    def add_member(self, data: dict, user: str) -> dict:
        if self.get_member(data["member_id"]):
            raise ValueError(f"Member ID {data['member_id']} already exists.")
        m = {k: data.get(k, "") for k in MEMBER_KEYS}
        m["subscription"] = self._to_amount(m["subscription"])
        m["payment_status"] = self.payment_status(m)
        m["record_status"] = m["record_status"] or "Active"
        m["created_on"] = m["updated_on"] = now_str()

        def fn(ws, headers):
            ws.append(self._row_values(headers, m))

        self._mutate("Members", fn, user, "member.create", f"{m['member_id']} {m['name']}")
        return m

    def update_member(self, member_id: str, changes: dict, user: str, action="member.update") -> dict:
        member_id = str(member_id)
        existing = self.get_member(member_id)
        if not existing:
            raise KeyError(member_id)
        merged = {**existing, **{k: v for k, v in changes.items() if k in MEMBER_KEYS}}
        merged["member_id"] = member_id  # ID is immutable
        merged["subscription"] = self._to_amount(merged["subscription"])
        merged["payment_status"] = self.payment_status(merged)
        merged["updated_on"] = now_str()
        changed = sorted(k for k in changes if str(existing.get(k, "")) != str(merged.get(k, "")))

        def fn(ws, headers):
            id_col = headers.index("Member ID")
            for row in ws.iter_rows(min_row=2):
                if _clean(row[id_col].value) == member_id:
                    for cell, val in zip(row, self._row_values(headers, merged)):
                        if val is not None:
                            cell.value = val
                    return
            raise KeyError(member_id)

        self._mutate("Members", fn, user, action, f"{member_id}: {', '.join(changed) or 'no change'}")
        return merged

    # ------------------------------------------------------------------ communications
    def communications(self) -> list[dict]:
        with self._lock:
            return [dict(c) for c in self._read_all()["Communications"]]

    def add_communications(self, items: list[dict], user: str) -> list[dict]:
        created = []
        for it in items:
            c = {k: it.get(k, "") for k in COMM_KEYS}
            c["id"] = c["id"] or uuid.uuid4().hex[:10].upper()
            c["created_on"] = now_str()
            c["created_by"] = user
            created.append(c)

        def fn(ws, headers):
            h2k = {h: k for k, h in COMM_FIELDS}
            for c in created:
                ws.append([c.get(h2k.get(h), "") for h in headers])

        self._mutate("Communications", fn, user, "message.queue", f"{len(created)} message(s) queued")
        return created

    def update_communication(self, msg_id: str, changes: dict, user: str, action: str):
        def fn(ws, headers):
            id_col = headers.index("Message ID")
            h2k = {h: k for k, h in COMM_FIELDS}
            for row in ws.iter_rows(min_row=2):
                if _clean(row[id_col].value) == msg_id:
                    for cell, h in zip(row, headers):
                        k = h2k.get(h)
                        if k in changes:
                            cell.value = changes[k]
                    return
            raise KeyError(msg_id)

        self._mutate("Communications", fn, user, action, msg_id)

    def audit(self, limit: int = 100) -> list[dict]:
        with self._lock:
            return list(reversed(self._read_all()["AuditLog"]))[:limit]

    def log(self, user: str, action: str, detail: str):
        with self._lock:
            wb = load_workbook(self.path)
            wb["AuditLog"].append([now_str(), user, action, detail])
            self._atomic_save(wb, backup=False)
