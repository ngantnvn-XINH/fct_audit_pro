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

            # Dò dòng tiêu đề trong 30 dòng đầu của từng sheet (hỗ trợ cả tiêu đề 2 dòng gộp kiểu MISA/FAST/BRAVO)
            hdr_idx: Optional[int] = None
            data_start_idx: int = 0
            cmap: Dict[str, int] = {}
            for idx, row in enumerate(raw_rows[:30]):
                cells_r1 = [_clean_text(c).lower() for c in row]
                has_desc = any(k in c for c in cells_r1 for k in ("diễn giải", "dien giai", "nội dung", "noi dung"))
                has_amt = any(k in c for c in cells_r1 for k in ("phát sinh", "số tiền", "so tien", "nợ", "có"))
                if has_desc and has_amt:
                    hdr_idx = idx
                    data_start_idx = idx + 1
                    # Kiểm tra xem dòng kế tiếp có phải dòng tiêu đề con (VD: Mã | Tên | Nợ | Có) không
                    cells_combined = list(cells_r1)
                    if idx + 1 < len(raw_rows):
                        sub_cells = [_clean_text(c).lower() for c in raw_rows[idx + 1]]
                        sub_hits = sum(
                            1 for sc in sub_cells
                            if sc in ("mã", "ma", "tên", "ten", "nợ", "no", "có", "co", "số", "so", "ngày", "ngay", "vnd", "vnđ", "nguyên tệ", "quy đổi")
                            or any(k in sc for k in ("phát sinh nợ", "phát sinh có", "tên đối tượng", "mã đối tượng", "số hiệu", "ngày tháng"))
                        )
                        if sub_hits >= 2:
                            data_start_idx = idx + 2
                            max_len = max(len(cells_r1), len(sub_cells))
                            last_parent = ""
                            cells_combined = []
                            for ci in range(max_len):
                                p_txt = cells_r1[ci] if ci < len(cells_r1) else ""
                                s_txt = sub_cells[ci] if ci < len(sub_cells) else ""
                                if p_txt:
                                    last_parent = p_txt
                                elif s_txt and last_parent:
                                    p_txt = last_parent
                                cells_combined.append(f"{p_txt} {s_txt}".strip())

                    for ci, h in enumerate(cells_combined):
                        if any(k in h for k in ("ngày ct", "ngày chứng từ", "ngày hạch toán", "ngày ghi sổ", "ngay ct", "chứng từ ngày")):
                            cmap.setdefault("ngay_ct", ci)
                        elif any(k in h for k in ("số ct", "số chứng từ", "số hiệu", "so ct", "chứng từ số")):
                            cmap.setdefault("so_ct", ci)
                        elif any(k in h for k in ("diễn giải", "dien giai", "nội dung", "noi dung")):
                            cmap.setdefault("dien_giai", ci)
                        # Ưu tiên TÊN đối tượng / TÊN NCC hơn MÃ đối tượng!
                        elif any(k in h for k in (
                            "tên đối tượng", "ten doi tuong", "đối tượng tên",
                            "tên nhà cung cấp", "ten nha cung cap", "nhà cung cấp tên",
                            "tên ncc", "ten ncc", "tên khách hàng", "ten khach hang", "tên kh",
                            "tên đối tác", "tên đơn vị", "ten don vi", "vendor name", "supplier name", "partner name",
                        )):
                            cmap["doi_tuong"] = ci
                        elif any(k in h for k in ("mã đối tượng", "ma doi tuong", "mã ncc", "ma ncc", "mã kh", "đối tượng mã")):
                            cmap.setdefault("ma_doi_tuong", ci)
                        elif any(k in h for k in (
                            "đối tượng", "nhà cung cấp", "khách hàng", "đối tác", "doi tuong",
                            "kh/ncc", "ncc", "đơn vị", "người nhận", "vendor", "supplier", "partner", "payee",
                        )) and "tài khoản" not in h and "tk " not in h:
                            cmap.setdefault("doi_tuong", ci)
                        elif any(k in h for k in ("tk nợ", "tài khoản nợ", "tk no")) or h in ("tài khoản", "số hiệu tk", "tk"):
                            cmap.setdefault("tk_no", ci)
                        elif any(k in h for k in ("tk có", "tài khoản có", "tk đối ứng", "tk co", "đối ứng")):
                            cmap.setdefault("tk_co", ci)
                        elif any(k in h for k in ("loại tiền", "tiền tệ", "ngoại tệ", "currency")) and "số tiền" not in h and "phát sinh" not in h:
                            cmap.setdefault("loai_tien", ci)
                        elif any(k in h for k in ("nguyên tệ", "số tiền nt", "ps nợ nt", "ps có nt")):
                            cmap.setdefault("nguyen_te", ci)
                        elif any(k in h for k in ("phát sinh nợ", "ps nợ", "số tiền nợ")) or h in ("nợ", "số phát sinh nợ"):
                            cmap.setdefault("ps_no", ci)
                        elif any(k in h for k in ("phát sinh có", "ps có", "số tiền có")) or h in ("có", "số phát sinh có"):
                            cmap.setdefault("ps_co", ci)
                        elif any(k in h for k in ("số tiền", "thành tiền", "giá trị")):
                            cmap.setdefault("so_tien", ci)
                    break

            if hdr_idx is None:
                continue

            def _g(row: Sequence[Any], k: str) -> Any:
                ci = cmap.get(k)
                return row[ci] if (ci is not None and ci < len(row)) else None

            for row in raw_rows[data_start_idx:]:
                dien_giai = _clean_text(_g(row, "dien_giai"))
                doi_tuong = _clean_text(_g(row, "doi_tuong")) or _clean_text(_g(row, "ma_doi_tuong"))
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
                so_tien_raw = abs(_to_float(_g(row, "so_tien")))

                # LỚP 1: Chống nhân đôi theo đúng chiều kế toán (Sổ chi tiết 1 tài khoản / NKC)
                # - Nếu có cả 2 cột Phát sinh Nợ & Phát sinh Có:
                #   * Sổ tiền 1122: chỉ lấy chiều CHI TIỀN RA (Có 1122 -> ps_co > 0), bỏ chiều thu tiền vào (Nợ 1122).
                #   * Sổ chi phí / tài sản (635,641,642,627,242,211,213,156): chỉ lấy chiều GHI TĂNG (Nợ -> ps_no > 0), bỏ kết chuyển/giảm.
                #   * Sổ công nợ 331: phân biệt dòng Thanh toán (Nợ 331 / Có 112x,111x) vs dòng Ghi nhận công nợ (Có 331 / Nợ 6xx,2xx).
                sname_l = (_sname or "").lower()
                fp_l = os.path.basename(fp).lower()
                is_1122_sheet = ("1122" in sname_l or "1122" in fp_l or tk_no.startswith("1122")) and not tk_no.startswith("331")
                is_331_sheet = ("331" in sname_l or "331" in fp_l) and not tk_no.startswith(("635", "641", "642", "627", "242", "211", "213", "156"))
                is_exp_sheet = tk_no.startswith(("635", "641", "642", "627", "242", "211", "213", "156"))

                if ps_no > 0 or ps_co > 0:
                    if is_1122_sheet and not tk_co.startswith("1122"):
                        # Trên Sổ chi tiết 1122: cột TK là 1122 (hoặc TK đối ứng là 331/642), chiều chi tiền là ps_co > 0
                        if ps_co <= 0:
                            continue
                        so_tien = ps_co
                    elif is_exp_sheet and ps_no == 0 and ps_co > 0:
                        # Bỏ chiều Có chi phí (kết chuyển/điều chỉnh giảm)
                        continue
                    elif is_331_sheet and ps_no > 0 and ps_co == 0:
                        so_tien = ps_no
                    elif is_331_sheet and ps_co > 0 and ps_no == 0:
                        so_tien = ps_co
                    else:
                        so_tien = max(ps_no, ps_co)
                else:
                    so_tien = so_tien_raw

                if so_tien <= 0:
                    continue

                # Chuẩn hóa lại cặp (tk_no, tk_co) nếu là Sổ chi tiết 1 TK (cột TK đối ứng nằm ở tk_co)
                eff_tk_no, eff_tk_co = tk_no, tk_co
                if is_331_sheet and ps_co > 0 and ps_no == 0 and tk_no.startswith("331") and tk_co:
                    # Trên Sổ 331 dòng Có 331 đối ứng 642 -> thực chất là Nợ 642 / Có 331
                    eff_tk_no, eff_tk_co = tk_co, tk_no
                elif is_1122_sheet and ps_co > 0 and ps_no == 0 and tk_no.startswith("1122") and tk_co:
                    # Trên Sổ 1122 dòng Có 1122 đối ứng 331 -> thực chất là Nợ 331 / Có 1122
                    eff_tk_no, eff_tk_co = tk_co, tk_no

                loai_tien = _clean_text(_g(row, "loai_tien")).upper()
                nguyen_te = abs(_to_float(_g(row, "nguyen_te")))

                # Lọc chỉ giữ bút toán liên quan tài khoản nhạy cảm (hoặc khi sổ không có cột TK thì quét theo từ khóa)
                if (eff_tk_no or eff_tk_co) and not _is_sensitive_account(eff_tk_no, eff_tk_co):
                    continue

                rule = classify_fct_transaction(dien_giai, doi_tuong, eff_tk_no, eff_tk_co, loai_tien)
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
                        tk_no=eff_tk_no,
                        tk_co=eff_tk_co,
                        doi_tuong=doi_tuong,
                        dien_giai=dien_giai,
                        loai_tien=loai_tien or "VND",
                        nguyen_te=nguyen_te,
                        so_tien_vnd=so_tien,
                        rule=rule,
                    )
                )

    return _deduplicate_fct_ledger_entries(entries)


def _is_payment_entry(e: FctLedgerEntry) -> bool:
    """Dòng thanh toán công nợ (Nợ 331 / Có 112x, 111x) — thời điểm phát sinh nghĩa vụ FCT theo TT 103."""
    return e.tk_no.startswith("331") and e.tk_co.startswith(("111", "112", "341"))


def _is_accrual_331_entry(e: FctLedgerEntry) -> bool:
    """Dòng ghi nhận chi phí/tài sản qua công nợ (Nợ 6xx, 2xx, 15x / Có 331)."""
    return e.tk_co.startswith("331") and not e.tk_no.startswith("331")


def _deduplicate_fct_ledger_entries(entries: List[FctLedgerEntry]) -> List[FctLedgerEntry]:
    """
    Khử trùng 2 lớp để tuyệt đối KHÔNG nhân đôi số tiền nghi vấn FCT:
    - Lớp 2: Cùng chứng từ (ngày CT, số CT, số tiền VND làm tròn) xuất hiện trên nhiều sổ/sheet -> chỉ giữ 1 bản.
    - Lớp 3: Cặp bút toán Ghi nhận chi phí (Nợ 6xx/2xx - Có 331) & Thanh toán công nợ (Nợ 331 - Có 112x/111x)
      có cùng đối tượng (hoặc cùng diễn giải) & khớp số tiền (sai số tỷ giá <= 2%) trong vòng 60 ngày
      -> chỉ giữ 01 dòng Thanh toán (đúng thời điểm phát sinh nghĩa vụ FCT theo TT 103/2014).
    """
    if not entries:
        return []

    # Lớp 2: Khử trùng exact theo chứng từ
    seen_voucher: set[tuple] = set()
    uniq: List[FctLedgerEntry] = []
    for e in entries:
        amt_r = round(e.so_tien_vnd)
        so_ct_k = e.so_ct.strip().upper()
        if so_ct_k:
            v_key = (e.ngay_ct, so_ct_k, amt_r)
        else:
            v_key = (e.ngay_ct, e.doi_tuong.strip().lower(), e.dien_giai.strip().lower(), amt_r)
        if v_key in seen_voucher:
            continue
        seen_voucher.add(v_key)
        uniq.append(e)

    # Lớp 3: Loại dòng hạch toán chi phí (Có 331) đã có dòng thanh toán tương ứng (Nợ 331 / Có 112x)
    payment_indices = [i for i, e in enumerate(uniq) if _is_payment_entry(e)]
    used_pay: set[int] = set()
    drop_accrual: set[int] = set()

    for i, acc in enumerate(uniq):
        if not _is_accrual_331_entry(acc):
            continue
        acc_partner = acc.doi_tuong.strip().lower()
        for p_idx in payment_indices:
            if p_idx in used_pay:
                continue
            pay = uniq[p_idx]
            # Kiểm tra chênh lệch số tiền (cho phép sai số tỷ giá tối đa 2%)
            rel_diff = abs(acc.so_tien_vnd - pay.so_tien_vnd) / max(acc.so_tien_vnd, pay.so_tien_vnd, 1.0)
            if rel_diff > 0.02:
                continue
            # Kiểm tra khoảng thời gian (thanh toán sau hoặc cùng kỳ <= 60 ngày)
            if acc.ngay_ct and pay.ngay_ct and abs((pay.ngay_ct - acc.ngay_ct).days) > 60:
                continue
            # Kiểm tra đối tượng (nếu cả 2 đều có tên đối tượng thì phải khớp)
            pay_partner = pay.doi_tuong.strip().lower()
            if acc_partner and pay_partner and acc_partner != pay_partner and (acc_partner not in pay_partner) and (pay_partner not in acc_partner):
                continue
            # Khớp cặp Chi phí <-> Thanh toán: giữ dòng Thanh toán, bỏ dòng Ghi nhận công nợ!
            used_pay.add(p_idx)
            drop_accrual.add(i)
            break

    return [e for i, e in enumerate(uniq) if i not in drop_accrual]
