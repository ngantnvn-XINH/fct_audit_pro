# -*- coding: utf-8 -*-
"""
Động cơ đối chiếu chéo (Cross-check) giữa Sổ Kế Toán & Tờ khai 01/NTNN theo đúng 4 nhóm
tại sổ tay nghiệp vụ nha-thau-tax-audit:
- Nhóm A (An toàn - Đã kê khai khớp 01/NTNN)
- Nhóm B (Miễn thuế hợp pháp theo Điều 2 TT 103/2014 hoặc DTA)
- Nhóm C (CẢNH BÁO ĐỎ - Bỏ sót chưa kê khai 01/NTNN -> ước tính truy thu GTGT/TNDN + phạt 20% + chậm nộp)
- Nhóm D (Kê khai sai thuế suất / quên Gross-up / thiếu sắc thuế trên tờ khai 01/NTNN)
"""

from __future__ import annotations

import datetime
import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple

from fct_ledger_scanner import FctLedgerEntry
from fct_rules import calc_fct_gross, calc_fct_net
from fct_xml_parser import FctDeclContractItem


@dataclass
class FctReconciledLedgerRow:
    entry: FctLedgerEntry
    group: str                  # "A", "B", "C", "D"
    group_label: str
    matched_decl: Optional[FctDeclContractItem]
    contract_mode: str          # "NET" hoặc "GROSS"
    est_vat_tax: float
    est_cit_tax: float
    est_total_tax: float
    est_penalty_20: float
    late_days: int
    est_late_interest: float
    legal_violation: str


def _norm_tokens(s: str) -> set[str]:
    cleaned = re.sub(r"[^a-z0-9]+", " ", (s or "").lower()).strip()
    stop = {"co", "ltd", "pte", "inc", "corp", "company", "limited", "cong", "ty", "tnhh", "thanh", "toan", "phi", "dich", "vu", "hd", "so"}
    return {w for w in cleaned.split() if len(w) >= 3 and w not in stop}


def _parse_any_date(s: str) -> Optional[datetime.date]:
    if not s:
        return None
    s = s.strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    return None


def _match_entry_to_decl(
    entry: FctLedgerEntry,
    decl_items: Sequence[FctDeclContractItem],
    used_indices: set[int],
) -> Optional[Tuple[int, FctDeclContractItem]]:
    """
    Khớp 1 bút toán sổ kế toán với 1 dòng hợp đồng trên 01/NTNN dựa trên:
    - Cùng năm (hoặc lệch ngày thanh toán <= 45 ngày)
    - Số tiền khớp trong biên độ sai số tỷ giá / Gross-up (<= 15%)
    - Trùng từ khóa đối tác / hợp đồng (nếu có)
    """
    e_tokens = _norm_tokens(f"{entry.doi_tuong} {entry.dien_giai}")
    best_score = -1.0
    best_pair: Optional[Tuple[int, FctDeclContractItem]] = None

    for idx, d in enumerate(decl_items):
        if idx in used_indices:
            continue
        # Kiểm tra thời gian
        d_dt = _parse_any_date(d.ngay_tt) or d.ngay_lap
        if entry.ngay_ct and d_dt:
            day_diff = abs((entry.ngay_ct - d_dt).days)
            if day_diff > 60:
                continue
        elif entry.year and d.year and abs(entry.year - d.year) > 1:
            continue
        else:
            day_diff = 30

        # Kiểm tra số tiền (so với dt_chua_gtgt, dt_tndn, hoặc dt_gtgt trên tờ khai)
        cand_amts = [a for a in (d.dt_chua_gtgt, d.dt_tndn, d.dt_gtgt) if a > 0]
        if not cand_amts:
            continue
        min_rel_diff = min(abs(entry.so_tien_vnd - a) / max(entry.so_tien_vnd, a, 1.0) for a in cand_amts)
        if min_rel_diff > 0.15:
            continue

        # Kiểm tra trùng từ khóa tên đối tác / hợp đồng
        d_tokens = _norm_tokens(f"{d.noi_dung} {d.hop_dong} {d.ten_nganh_nghe}")
        overlap = len(e_tokens & d_tokens)
        if min_rel_diff > 0.03 and overlap == 0:
            continue

        score = (1.0 - min_rel_diff) * 100.0 + overlap * 15.0 - (day_diff * 0.2)
        if score > best_score:
            best_score = score
            best_pair = (idx, d)

    return best_pair


def _extract_decl_ym(d: FctDeclContractItem) -> Optional[Tuple[int, int]]:
    """Trích xuất (year, month) từ kỳ kê khai / ngày thanh toán của dòng tờ khai 01/NTNN."""
    dt = _parse_any_date(d.ngay_tt)
    if dt:
        return (dt.year, dt.month)
    s = (d.ky_kkhai or "").strip()
    m_d = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](20\d{2})", s)
    if m_d:
        return (int(m_d.group(3)), int(m_d.group(2)))
    m_m = re.match(r"^T?(0?[1-9]|1[0-2])[/-](20\d{2})$", s, re.IGNORECASE)
    if m_m:
        return (int(m_m.group(2)), int(m_m.group(1)))
    if d.ngay_lap:
        return (d.ngay_lap.year, d.ngay_lap.month)
    return None


def _entry_matches_decl_identity(entry: FctLedgerEntry, d: FctDeclContractItem) -> bool:
    """Kiểm tra bút toán sổ kế toán có cùng đối tác hoặc cùng nhóm dịch vụ đặc thù với dòng 01/NTNN hay không."""
    e_tokens = _norm_tokens(f"{entry.doi_tuong} {entry.dien_giai}")
    d_tokens = _norm_tokens(f"{d.noi_dung} {d.hop_dong} {d.ten_nganh_nghe}")
    if e_tokens & d_tokens:
        return True
    if (
        d.suggested_rule is not None
        and entry.rule.code == d.suggested_rule.code
        and entry.rule.code not in ("FOREIGN_UNCLASSIFIED", "EXEMPT_INCOTERMS")
    ):
        return True
    return False


def reconcile_fct_ledger_vs_declarations(
    ledger_entries: Sequence[FctLedgerEntry],
    decl_items: Sequence[FctDeclContractItem],
    default_contract_mode: str = "NET",
    cutoff_date: Optional[datetime.date] = None,
) -> Tuple[List[FctReconciledLedgerRow], Dict[str, Any]]:
    """
    So khớp 2 tầng toàn bộ bút toán nhạy cảm FCT trên sổ kế toán với các dòng hợp đồng 01/NTNN:
    - Tầng 1: So khớp 1-1 theo ngày thanh toán (<=60 ngày), số tiền (<=15%) và đối tác/hợp đồng.
    - Tầng 2: So khớp gộp Nhiều dòng sổ <-> 1 (hoặc nhiều) dòng tờ khai còn dư theo Đối tác/Nhóm dịch vụ
      cùng Tháng (01/NTNN tháng) hoặc cùng Năm -> tránh cảnh báo giả khi DN gộp nhiều hóa đơn vào 1 dòng tờ khai!
    """
    eff_cutoff = cutoff_date or datetime.date.today()
    mode = "GROSS" if str(default_contract_mode or "").strip().upper() == "GROSS" else "NET"

    n_entries = len(ledger_entries)
    resolved: List[Optional[FctReconciledLedgerRow]] = [None] * n_entries
    used_decl_indices: set[int] = set()

    # Khởi tạo số dư doanh thu còn lại của từng dòng tờ khai 01/NTNN (dùng cho Tầng 2)
    decl_rem_amt: Dict[int, float] = {
        idx: float(d.dt_chua_gtgt or d.dt_tndn or d.dt_gtgt or 0.0)
        for idx, d in enumerate(decl_items)
    }

    # --- TẦNG 1: NHÓM B (MIỄN THUẾ) & KHỚP 1-1 ---
    unmatched_indices: List[int] = []
    for idx, entry in enumerate(ledger_entries):
        if entry.rule.is_exempt:
            resolved[idx] = FctReconciledLedgerRow(
                entry=entry,
                group="B",
                group_label="Nhóm B - Miễn thuế hợp pháp (KT chứng từ giao hàng/Incoterms)",
                matched_decl=None,
                contract_mode=mode,
                est_vat_tax=0.0,
                est_cit_tax=0.0,
                est_total_tax=0.0,
                est_penalty_20=0.0,
                late_days=0,
                est_late_interest=0.0,
                legal_violation=entry.rule.legal_basis,
            )
            continue

        matched = _match_entry_to_decl(entry, decl_items, used_decl_indices)
        if matched is not None:
            m_idx, m_decl = matched
            used_decl_indices.add(m_idx)
            decl_rem_amt[m_idx] = 0.0
            if m_decl.is_issue:
                resolved[idx] = FctReconciledLedgerRow(
                    entry=entry,
                    group="D",
                    group_label=f"Nhóm D - Đã kê khai ({m_decl.file_name}) nhưng CÓ RỦI RO: {m_decl.audit_flag}",
                    matched_decl=m_decl,
                    contract_mode=mode,
                    est_vat_tax=0.0,
                    est_cit_tax=0.0,
                    est_total_tax=m_decl.suspected_diff_tax,
                    est_penalty_20=round(m_decl.suspected_diff_tax * 0.2),
                    late_days=0,
                    est_late_interest=0.0,
                    legal_violation=f"{entry.rule.legal_basis}; Điều 16 NĐ 125/2020/NĐ-CP",
                )
            else:
                resolved[idx] = FctReconciledLedgerRow(
                    entry=entry,
                    group="A",
                    group_label=f"Nhóm A - An toàn (Khớp 1-1 TK {m_decl.file_name} kỳ {m_decl.ky_kkhai})",
                    matched_decl=m_decl,
                    contract_mode=mode,
                    est_vat_tax=0.0,
                    est_cit_tax=0.0,
                    est_total_tax=0.0,
                    est_penalty_20=0.0,
                    late_days=0,
                    est_late_interest=0.0,
                    legal_violation="Đã kê khai đủ theo TT 103/2014/TT-BTC",
                )
        else:
            unmatched_indices.append(idx)

    # --- TẦNG 2A: KHỚP GỘP NHIỀU BÚT TOÁN SỔ <-> 1 DÒNG TỜ KHAI CÙNG THÁNG ---
    still_unmatched: List[int] = []
    for e_idx in unmatched_indices:
        entry = ledger_entries[e_idx]
        e_ym = (entry.ngay_ct.year, entry.ngay_ct.month) if entry.ngay_ct else None
        matched_d_idx: Optional[int] = None
        if e_ym is not None:
            for d_idx, d in enumerate(decl_items):
                if decl_rem_amt[d_idx] <= 0:
                    continue
                d_ym = _extract_decl_ym(d)
                if d_ym != e_ym:
                    continue
                if not _entry_matches_decl_identity(entry, d):
                    continue
                # Dòng tờ khai tháng còn đủ doanh thu phủ cho bút toán lẻ này (cho phép sai số tỷ giá/Gross-up 15%)
                if entry.so_tien_vnd <= decl_rem_amt[d_idx] * 1.15:
                    matched_d_idx = d_idx
                    break
        if matched_d_idx is not None:
            m_decl = decl_items[matched_d_idx]
            decl_rem_amt[matched_d_idx] = max(0.0, decl_rem_amt[matched_d_idx] - entry.so_tien_vnd)
            grp = "D" if m_decl.is_issue else "A"
            lbl = (
                f"Nhóm D - Khớp gộp tháng ({m_decl.file_name}) nhưng TK có rủi ro: {m_decl.audit_flag}"
                if m_decl.is_issue
                else f"Nhóm A - An toàn (Khớp gộp tháng với TK {m_decl.file_name} kỳ {m_decl.ky_kkhai})"
            )
            resolved[e_idx] = FctReconciledLedgerRow(
                entry=entry,
                group=grp,
                group_label=lbl,
                matched_decl=m_decl,
                contract_mode=mode,
                est_vat_tax=0.0,
                est_cit_tax=0.0,
                est_total_tax=0.0,
                est_penalty_20=0.0,
                late_days=0,
                est_late_interest=0.0,
                legal_violation="Đã kê khai gộp tháng trên 01/NTNN theo TT 103/2014/TT-BTC",
            )
        else:
            still_unmatched.append(e_idx)

    # --- TẦNG 2B: KHỚP GỘP CÙNG NĂM CHO CÁC KHOẢN THANH TOÁN / KÊ KHAI LỆCH THÁNG ---
    final_unmatched: List[int] = []
    for e_idx in still_unmatched:
        entry = ledger_entries[e_idx]
        matched_d_idx = None
        for d_idx, d in enumerate(decl_items):
            if decl_rem_amt[d_idx] <= 0:
                continue
            if entry.year and d.year and entry.year != d.year:
                continue
            if not _entry_matches_decl_identity(entry, d):
                continue
            if entry.so_tien_vnd <= decl_rem_amt[d_idx] * 1.15:
                matched_d_idx = d_idx
                break
        if matched_d_idx is not None:
            m_decl = decl_items[matched_d_idx]
            decl_rem_amt[matched_d_idx] = max(0.0, decl_rem_amt[matched_d_idx] - entry.so_tien_vnd)
            grp = "D" if m_decl.is_issue else "A"
            lbl = (
                f"Nhóm D - Khớp gộp năm {entry.year} ({m_decl.file_name}) nhưng TK có rủi ro: {m_decl.audit_flag}"
                if m_decl.is_issue
                else f"Nhóm A - An toàn (Khớp gộp năm {entry.year} với TK {m_decl.file_name} kỳ {m_decl.ky_kkhai})"
            )
            resolved[e_idx] = FctReconciledLedgerRow(
                entry=entry,
                group=grp,
                group_label=lbl,
                matched_decl=m_decl,
                contract_mode=mode,
                est_vat_tax=0.0,
                est_cit_tax=0.0,
                est_total_tax=0.0,
                est_penalty_20=0.0,
                late_days=0,
                est_late_interest=0.0,
                legal_violation="Đã kê khai gộp trong năm trên 01/NTNN (kiểm tra kỳ thanh toán)",
            )
        else:
            final_unmatched.append(e_idx)

    # --- CÒN LẠI: NHÓM C (CẢNH BÁO ĐỎ — BỎ SÓT CHƯA KÊ KHAI 01/NTNN!) ---
    for e_idx in final_unmatched:
        entry = ledger_entries[e_idx]
        vr, cr = entry.rule.vat_rate, entry.rule.cit_rate
        if mode == "NET":
            _, est_v, _, est_c, est_tot = calc_fct_net(entry.so_tien_vnd, vr, cr)
        else:
            _, est_v, _, est_c, est_tot = calc_fct_gross(entry.so_tien_vnd, vr, cr)

        pen20 = float(round(est_tot * 0.20))
        if entry.ngay_ct:
            due_dt = entry.ngay_ct + datetime.timedelta(days=10)
            late_days = max(0, (eff_cutoff - due_dt).days)
        else:
            late_days = 0
        late_int = float(round(est_tot * 0.0003 * late_days))

        resolved[e_idx] = FctReconciledLedgerRow(
            entry=entry,
            group="C",
            group_label="Nhóm C - CẢNH BÁO ĐỎ: BỎ SÓT CHƯA KÊ KHAI 01/NTNN",
            matched_decl=None,
            contract_mode=mode,
            est_vat_tax=est_v,
            est_cit_tax=est_c,
            est_total_tax=est_tot,
            est_penalty_20=pen20,
            late_days=late_days,
            est_late_interest=late_int,
            legal_violation=(
                f"{entry.rule.legal_basis}; NĐ 126/2020/NĐ-CP; "
                f"Phạt 20% Đ16 NĐ 125/2020/NĐ-CP & chậm nộp 0,03%/ngày Đ59 Luật QLT 38/2019"
            ),
        )

    results: List[FctReconciledLedgerRow] = [r for r in resolved if r is not None]
    counts = {"A": 0, "B": 0, "C": 0, "D": 0}
    tot_c_vat = 0.0
    tot_c_cit = 0.0
    tot_c_pen = 0.0
    tot_c_late = 0.0
    for r in results:
        counts[r.group] += 1
        if r.group == "C":
            tot_c_vat += r.est_vat_tax
            tot_c_cit += r.est_cit_tax
            tot_c_pen += r.est_penalty_20
            tot_c_late += r.est_late_interest

    decl_issues = sum(1 for d in decl_items if d.is_issue)
    summary = {
        "counts": counts,
        "decl_total_rows": len(decl_items),
        "decl_issues": decl_issues,
        "tot_c_vat": round(tot_c_vat),
        "tot_c_cit": round(tot_c_cit),
        "tot_c_tax": round(tot_c_vat + tot_c_cit),
        "tot_c_pen": round(tot_c_pen),
        "tot_c_late": round(tot_c_late),
        "cutoff_date": eff_cutoff,
        "contract_mode": mode,
    }
    return results, summary
