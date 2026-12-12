"""Safe, format-preserving Excel -> legacy JS exports for Built-app."""
from __future__ import annotations

import json
import math
import os
import re
import shutil
import tempfile
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

PROFILES = {
    "History.js": {"variable": "window.materialHistory", "stamp": "window.lastUpdate", "stamp_format": "%Y-%m-%dT%H:%M:%S", "required": ["Storage Location", "Posting Date", "Movement Type", "Material", "Material Description", "Purchase order", "Qty in unit of entry", "Unit of Entry", "Amt.in loc.cur.", "Cost Center"]},
    "PO.js": {"variable": "window.duLieuCongTy", "stamp": "window.thoiGianCapNhat", "required": ["Pur. Doc.", "Item", "Created By", "Doc. Date", "Plnt", "Supplier", "Material", "Short Text", "PO Quantity", "OUn", "Net Price", "Gross value", "Crcy"]},
    "GR.js": {"variable": "window.duLieuGR", "stamp": "window.thoiGianCapNhat", "required": ["Plant", "Storage Location", "Material Document", "Material Doc.Item", "Posting Date", "Entry Date", "Time of Entry", "Movement Type", "Special Stock", "Material", "Material Description", "Purchase order", "Item", "Qty in unit of entry", "Unit of Entry", "Amt.in loc.cur.", "Document Date", "Cost Center", "Order", "Asset", "Reference", "WBS Element", "Movement Type Text", "Trans./Event Type", "Reservation", "Bill of Lading"]},
    "Request.js": {"variable": "window.duLieuRequest", "stamp": "window.thoiGianCapNhatRequest", "required": ["File Name", "No", "Purchasing Group ", "SAP No", "Requested date", "Description", "Stock", "Reorder Point", "Lot size of reorder", "Qty need to order", "Unit", "Price(EUR)", "Amount(EUR)", "OrderType", "Note", "Supplier", "Hall", "Status", "PO No.", "Ordered date"]},
    "Database": {"required": ["Material", "Material Description"], "database": True},
    "LX02.js": {"variable": "globalThis.LX02", "object_columns": ["Material", "Material Description", "Storage Bin", "Available stock", "Base Unit of Measure"], "required": ["Material", "Material Description", "Storage Bin", "Available stock", "Base Unit of Measure"]},
    "Amount.js": {"variable": "window.amountData", "amount": True},
    "data.js": {"variable": "window.stockData", "custom": True},
    "Tuy chinh": {"variable": "window.data", "custom": True},
}

class ConversionError(ValueError):
    pass


def stringify(value: Any, keep_numbers: bool = False) -> Any:
    """Default: VBA-like text for legacy table exports; retain numbers when requested."""
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        if isinstance(value, datetime) and value.time() != time.min:
            return value.strftime("%d/%m/%Y %H:%M:%S")
        return value.strftime("%d/%m/%Y")
    if isinstance(value, time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, bool):
        return value if keep_numbers else ("TRUE" if value else "FALSE")
    if isinstance(value, (float, int)):
        if not math.isfinite(value):
            return ""
        if keep_numbers:
            return value
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)
    return str(value)


def _norm(value: Any) -> str:
    return str(value if value is not None else "").strip().casefold()


def _load_rows(source: Path, sheet: str | None = None, header_row: int = 1):
    if not source.is_file():
        raise ConversionError(f"Khong tim thay file Excel: {source}")
    if source.suffix.casefold() not in {".xlsx", ".xlsm"}:
        raise ConversionError("Chi ho tro XLSX / XLSM; file XLS can luu lai thanh XLSX.")
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        ws = book[sheet] if sheet else book.active
        iterator = ws.iter_rows(min_row=max(1, header_row), values_only=True)
        try:
            raw = next(iterator)
        except StopIteration:
            raise ConversionError("File Excel khong co dong tieu de")
        headers = [str(x).strip() if x is not None else "" for x in raw]
        while headers and not headers[-1]:
            headers.pop()
        if not headers:
            raise ConversionError("Dong tieu de trong")
        result = []
        for row in iterator:
            row = row[:len(headers)]
            if not any(v is not None and str(v) != "" for v in row):
                continue
            result.append(list(row) + [None] * (len(headers) - len(row)))
        return headers, result
    finally:
        book.close()


def _validate_headers(profile: str, headers: list[str]):
    spec = PROFILES[profile]
    required = spec.get("required", [])
    missing = [h for h in required if _norm(h) not in {_norm(x) for x in headers}]
    if missing:
        raise ConversionError("Thieu cot: " + ", ".join(missing))


def _align_rows(headers, rows, profile, strict=True):
    # PO, GR, History, Request: enforce exact schema/order, preserving whitespace in names.
    required = PROFILES[profile].get("required", [])
    if profile in {"PO.js", "GR.js", "Request.js", "History.js"}:
        if strict and len(headers) != len(required):
            raise ConversionError(f"{profile}: can {len(required)} cot; Excel co {len(headers)} cot")
        if len(headers) != len(required) or any(_norm(a) != _norm(b) for a,b in zip(headers,required)):
            if strict:
                raise ConversionError("Thu tu cot khong trung voi dinh dang JS goc. Hay chon dung file SAP hoac tat kiem tra nghiem ngat.")
            # Non-strict allows extra columns and reorders to schema.
            used=set(); indices=[]
            for name in required:
                idx=next((i for i,h in enumerate(headers) if i not in used and _norm(h)==_norm(name)),None)
                if idx is None: raise ConversionError("Thieu cot " + name)
                indices.append(idx);used.add(idx)
            rows=[[r[i] for i in indices] for r in rows]
        headers = list(required)
    return headers, rows


def convert_bytes(source: Path, profile: str, *, variable: str = "", sheet: str = "", header_row: int = 1, strict: bool = True, keep_numbers: bool = False, amount_date: str = "", amount_number_column: str = "", amount_label_column: str = "") -> tuple[bytes, int]:
    if profile not in PROFILES: raise ConversionError("Profile khong hop le")
    spec=PROFILES[profile]
    headers, rows=_load_rows(Path(source),sheet or None,header_row)
    if not spec.get("amount"):
        _validate_headers(profile,headers)
    now=datetime.now()
    if spec.get("amount"):
        # Amount exported as [date string, VND numeric, formatted label].
        if amount_number_column:
            idx=next((i for i,h in enumerate(headers) if _norm(h)==_norm(amount_number_column)),None)
            if idx is None: raise ConversionError("Khong tim thay cot gia tri Amount")
        else:
            idx=next((i for i,h in enumerate(headers) if any(k in _norm(h) for k in ("amount", "value", "total", "gia tri", "vnd"))),None)
            if idx is None: idx=0 if len(headers)==1 else 1
        try:
            valid=[r[idx] for r in rows if r[idx] is not None and str(r[idx]).strip()]
            raw=valid[-1] if valid else None
            if raw is None: raise ValueError("empty")
            if isinstance(raw,str): raw=float(raw.replace(".","").replace(",",".")) if "," in raw else float(raw)
            amount=float(raw)
            if not math.isfinite(amount): raise ValueError("invalid")
        except (ValueError, TypeError, IndexError) as exc: raise ConversionError("Khong doc duoc gia tri Amount/VND") from exc
        when=amount_date or now.strftime("%d/%m/%Y")
        formatted=f"{amount:,.2f}".replace(",","_").replace(".",",").replace("_",".")
        formatted=formatted.split(",")[0]
        value=[[when,amount,formatted+" VND"]]
        code="window.amountData = "+json.dumps(value,ensure_ascii=False)+";\n"
        return code.encode("utf-8"),1
    headers,rows=_align_rows(headers,rows,profile,strict)
    if profile=="Database":
        # Keep repeated column labels and full original ordering.
        hdr=[stringify(v) for v in headers]
        data=[[stringify(v,keep_numbers) for v in r] for r in rows]
        code=("// Auto-generated database file\n// Source: " + Path(source).name + "\n// Generated: " + now.strftime("%Y-%m-%d %H:%M:%S") + "\n\n" +
              "const DATABASE_HEADERS="+json.dumps(hdr,ensure_ascii=False,separators=(",",":"))+";\n\n"+
              "const DATABASE_DATA="+json.dumps(data,ensure_ascii=False,separators=(",",":"))+";\n")
        return code.encode("utf-8"),len(rows)
    if profile=="LX02.js":
        names=spec["object_columns"]
        ix={h: next(i for i,x in enumerate(headers) if _norm(x)==_norm(h)) for h in names}
        data=[{k:stringify(row[ix[k]],True) for k in names} for row in rows if row[ix["Material"]] is not None]
        code="globalThis.LX02 = "+json.dumps(data,ensure_ascii=False,separators=(",",":"))+";\n"
        return code.encode("utf-8"),len(data)
    if profile in ("data.js","Tuy chinh"):
        if not re.fullmatch(r"(?:window|globalThis)\.[A-Za-z_$][\w$]*", variable or ""):
            raise ConversionError("Bien JS phai co dang window.tenBien hoac globalThis.tenBien")
        arr=[headers]+[[stringify(v,keep_numbers) for v in row] for row in rows]
        code=variable+" = "+json.dumps(arr,ensure_ascii=False,separators=(",",":"))+";\n"
        return code.encode("utf-8"),len(rows)
    arr=[headers]+[[stringify(v,keep_numbers) for v in row] for row in rows]
    var=spec["variable"]
    stamp=spec.get("stamp")
    code=""
    if stamp:
        ts=now.strftime(spec.get("stamp_format","%d/%m/%Y %H:%M:%S"))
        code+=f"{stamp} = {json.dumps(ts)};\n\n"
    code+=var+" = "+json.dumps(arr,ensure_ascii=False,separators=(",",":"))+";\n"
    return code.encode("utf-8"),len(rows)


def write_atomic(source: Path, dest: Path, profile: str, **opts) -> dict:
    payload,count=convert_bytes(source,profile,**opts)
    dest=Path(dest); dest.parent.mkdir(parents=True,exist_ok=True)
    # No replacement on invalid data. Backup existing output before replacement.
    backup=None
    if dest.exists():
        backup=dest.with_name(dest.name+".bak")
        shutil.copy2(dest,backup)
    fd,tmp=tempfile.mkstemp(prefix=".sapjs_",suffix=".tmp",dir=dest.parent)
    try:
        with os.fdopen(fd,"wb") as f:
            f.write(payload);f.flush();os.fsync(f.fileno())
        os.replace(tmp,dest)
    finally:
        if os.path.exists(tmp): os.unlink(tmp)
    return {"count":count,"bytes":len(payload),"output":str(dest),"backup":str(backup) if backup else None}


def latest_source(folder: Path, pattern: str) -> Path | None:
    folder=Path(folder)
    if not folder.is_dir():return None
    found=[]
    for p in folder.glob(pattern or "*.xlsx"):
        if p.is_file() and p.suffix.casefold() in (".xlsx",".xlsm") and not p.name.startswith("~$"):
            found.append(p)
    return max(found,key=lambda p:(p.stat().st_mtime_ns,p.name)) if found else None
