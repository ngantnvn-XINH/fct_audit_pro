# -*- coding: utf-8 -*-
"""
Bộ quét Sổ Kế Toán (TK 331, 1122, 635, 641, 642, 627, 242, 211, 213, 156...)
từ nhiều file hoặc cả thư mục (.xlsx, .xls kể cả HTML/UTF-16, .csv) để phát hiện
toàn bộ nghiệp vụ có yếu tố Nhà thầu nước ngoài (FCT).
"""

from __future__ import annotations

import datetime
import os
import re
import sys
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence

# Tái sử dụng bộ đọc bảng đa định dạng (.xlsx/.xls/HTML/UTF-16/.csv) từ pit_audit_pro
_PIT_DIR = os.path.normpath(os.path.join(os.path.dirname(__file__), "..", "pit_audit_pro"))
if os.path.isdir(_PIT_DIR) and _PIT_DIR not in sys.path:
    sys.path.insert(0, _PIT_DIR)

from tabular_reader import read_tabular_sheets  # type: ignore[import-not-found]

from fct_rules import FctCategoryRule, classify_fct_transaction


SENSITIVE_ACC_PREFIXES = ("331", "1122", "635", "641", "642", "627", "242", "211", "213", "156", "241", "3388")
_ILLEGAL_XL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


@dataclass
class FctLedgerEntry:
    source_file: str
    ngay_ct: Optional[datetime.date]
    year: int
    so_ct: str
    tk_no: str
    tk_co: str
    doi_tuong: str
    dien_giai: str
    loai_tien: str
    nguyen_te: float
    so_tien_vnd: float
    rule: FctCategoryRule


def _clean_text(val: Any) -> str:
    if val is None:
        return ""
    s = _ILLEGAL_XL_RE.sub(" ", str(val))
    return re.sub(r"\s+", " ", s.replace("\xa0", " ").replace("\u200b", "")).strip()


def _to_float(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = _clean_text(val)
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if all(len(p) == 3 for p in parts[1:]):
            s = "".join(parts)
        else:
            s = s.replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and parts[0].lstrip("-").isdigit()):
            s = "".join(parts)
    try:
        return float(s)
    except ValueError:
        return 0.0


def _parse_date(val: Any) -> Optional[datetime.date]:
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    s = _clean_text(val)
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    return None


def _is_sensitive_account(tk_no: str, tk_co: str) -> bool:
    for tk in (tk_no, tk_co):
        t = tk.strip()
        if any(t.startswith(p) for p in SENSITIVE_ACC_PREFIXES):
            return True
    return False


def scan_fct_ledgers(
    paths: Sequence[str],
    year_from: Optional[int] = None,
    year_to: Optional[int] = None,
) -> List[FctLedgerEntry]:
    """Quét toàn bộ file/thư mục sổ kế toán và trích xuất các bút toán có dấu hiệu FCT."""
    files_to_scan: List[str] = []
    seen = set()
    for p in paths:
        if not p:
            continue
        if os.path.isdir(p):
            for r_dir, _, fns in os.walk(p):
                for fn in fns:
                    if fn.lower().endswith((".xlsx", ".xls", ".csv")) and not fn.startswith("~$"):
                        fp = os.path.normpath(os.path.join(r_dir, fn))
                        if fp not in seen:
                            seen.add(fp)
                            files_to_scan.append(fp)
        elif os.path.isfile(p) and p.lower().endswith((".xlsx", ".xls", ".csv")) and not os.path.basename(p).startswith("~$"):
            fp = os.path.normpath(p)
            if fp not in seen:
                seen.add(fp)
                files_to_scan.append(fp)

    entries: List[FctLedgerEntry] = []
    for fp in files_to_scan:
        try:
            sheets_map = read_tabular_sheets(fp)
        except Exception:
            continue
        if not sheets_map:
            continue

        fn_year_m = re.search(r"(20\d{2})", os.path.basename(fp))
        fn_year = int(fn_year_m.group(1)) if fn_year_m else 0

        for _sname, raw_rows in sheets_map.items():
            if not raw_rows:
                continue

            # Dò dòng tiêu đề trong 30 dòng đầu của từng sheet
            hdr_idx: Optional[int] = None
            cmap: Dict[str, int] = {}
            for idx, row in enumerate(raw_rows[:30]):
                cells = [_clean_text(c).lower() for c in row]
                has_desc = any(k in c for c in cells for k in ("diễn giải", "dien giai", "nội dung", "noi dung"))
                has_amt = any(k in c for c in cells for k in ("phát sinh", "số tiền", "so tien", "nợ", "có"))
                if has_desc and has_amt:
                    hdr_idx = idx
                    for ci, h in enumerate(cells):
                        if any(k in h for k in ("ngày ct", "ngày chứng từ", "ngày hạch toán", "ngày ghi sổ", "ngay ct")):
                            cmap.setdefault("ngay_ct", ci)
                        elif any(k in h for k in ("số ct", "số chứng từ", "số hiệu", "so ct")):
                            cmap.setdefault("so_ct", ci)
                        elif any(k in h for k in ("diễn giải", "dien giai", "nội dung", "noi dung")):
                            cmap.setdefault("dien_giai", ci)
                        elif any(k in h for k in ("đối tượng", "nhà cung cấp", "khách hàng", "tên đối tác", "doi tuong")):
                            cmap.setdefault("doi_tuong", ci)
                        elif any(k in h for k in ("tk nợ", "tài khoản nợ", "tk no")) or h == "tài khoản":
                            cmap.setdefault("tk_no", ci)
                        elif any(k in h for k in ("tk có", "tài khoản có", "tk đối ứng", "tk co", "đối ứng")):
                            cmap.setdefault("tk_co", ci)
                        elif any(k in h for k in ("loại tiền", "tiền tệ", "ngoại tệ", "currency")) and "số tiền" not in h:
                            cmap.setdefault("loai_tien", ci)
                        elif any(k in h for k in ("nguyên tệ", "số tiền nt", "ps nợ nt", "ps có nt")):
                            cmap.setdefault("nguyen_te", ci)
                        elif any(k in h for k in ("phát sinh nợ", "ps nợ", "số tiền nợ")):
                            cmap.setdefault("ps_no", ci)
                        elif any(k in h for k in ("phát sinh có", "ps có", "số tiền có")):
                            cmap.setdefault("ps_co", ci)
                        elif any(k in h for k in ("số tiền", "thành tiền", "giá trị")):
                            cmap.setdefault("so_tien", ci)
                    break

            if hdr_idx is None:
                continue

            def _g(row: Sequence[Any], k: str) -> Any:
                ci = cmap.get(k)
                return row[ci] if (ci is not None and ci < len(row)) else None

            for row in raw_rows[hdr_idx + 1:]:
                dien_giai = _clean_text(_g(row, "dien_giai"))
                doi_tuong = _clean_text(_g(row, "doi_tuong"))
                if not dien_giai and not doi_tuong:
                    continue
                if any(k in dien_giai.lower() for k in ("cộng phát sinh", "tổng cộng", "số dư đầu kỳ", "số dư cuối kỳ", "kết chuyển")):
                    continue
                tk_no = _clean_text(_g(row, "tk_no"))
                tk_co = _clean_text(_g(row, "tk_co"))
                # Bỏ qua bút toán kết chuyển cuối kỳ (TK 911)
                if tk_no.startswith("911") or tk_co.startswith("911"):
                    continue

                ps_no = abs(_to_float(_g(row, "ps_no")))
                ps_co = abs(_to_float(_g(row, "ps_co")))
                so_tien = abs(_to_float(_g(row, "so_tien"))) or max(ps_no, ps_co)
                if so_tien <= 0:
                    continue

                loai_tien = _clean_text(_g(row, "loai_tien")).upper()
                nguyen_te = abs(_to_float(_g(row, "nguyen_te")))

                # Lọc chỉ giữ bút toán liên quan tài khoản nhạy cảm (hoặc khi sổ không có cột TK thì quét theo từ khóa)
                if (tk_no or tk_co) and not _is_sensitive_account(tk_no, tk_co):
                    continue

                rule = classify_fct_transaction(dien_giai, doi_tuong, tk_no, tk_co, loai_tien)
                if rule is None:
                    continue

                ngay_ct = _parse_date(_g(row, "ngay_ct"))
                yr = ngay_ct.year if ngay_ct else fn_year
                if year_from is not None and yr and yr < year_from:
                    continue
                if year_to is not None and yr and yr > year_to:
                    continue

                entries.append(
                    FctLedgerEntry(
                        source_file=os.path.basename(fp),
                        ngay_ct=ngay_ct,
                        year=yr,
                        so_ct=_clean_text(_g(row, "so_ct")),
                        tk_no=tk_no,
                        tk_co=tk_co,
                        doi_tuong=doi_tuong,
                        dien_giai=dien_giai,
                        loai_tien=loai_tien or "VND",
                        nguyen_te=nguyen_te,
                        so_tien_vnd=so_tien,
                        rule=rule,
                    )
                )
    return entries
