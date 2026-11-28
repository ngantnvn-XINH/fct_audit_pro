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


def reconcile_fct_ledger_vs_declarations(
    ledger_entries: Sequence[FctLedgerEntry],
    decl_items: Sequence[FctDeclContractItem],
    default_contract_mode: str = "NET",
    cutoff_date: Optional[datetime.date] = None,
) -> Tuple[List[FctReconciledLedgerRow], Dict[str, Any]]:
    """
    So khớp toàn bộ bút toán nhạy cảm FCT trên sổ kế toán với các dòng hợp đồng 01/NTNN.
    """
    eff_cutoff = cutoff_date or datetime.date.today()
    mode = "GROSS" if str(default_contract_mode or "").strip().upper() == "GROSS" else "NET"
    used_decl_indices: set[int] = set()
    results: List[FctReconciledLedgerRow] = []

    counts = {"A": 0, "B": 0, "C": 0, "D": 0}
    tot_c_vat = 0.0
    tot_c_cit = 0.0
    tot_c_pen = 0.0
    tot_c_late = 0.0

    for entry in ledger_entries:
        # 1. Nhóm B: Miễn thuế hợp pháp (Điều 2 TT 103/2014)
        if entry.rule.is_exempt:
            counts["B"] += 1
            results.append(
                FctReconciledLedgerRow(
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
            )
            continue

        # 2. So khớp với tờ khai 01/NTNN
        matched = _match_entry_to_decl(entry, decl_items, used_decl_indices)
        if matched is not None:
            m_idx, m_decl = matched
            used_decl_indices.add(m_idx)
            if m_decl.is_issue:
                counts["D"] += 1
                results.append(
                    FctReconciledLedgerRow(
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
                )
            else:
                counts["A"] += 1
                results.append(
                    FctReconciledLedgerRow(
                        entry=entry,
                        group="A",
                        group_label=f"Nhóm A - An toàn (Khớp TK {m_decl.file_name} kỳ {m_decl.ky_kkhai})",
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
                )
            continue

        # 3. Nhóm C: CẢNH BÁO ĐỎ — Bỏ sót chưa kê khai 01/NTNN!
        counts["C"] += 1
        vr, cr = entry.rule.vat_rate, entry.rule.cit_rate
        if mode == "NET":
            _, est_v, _, est_c, est_tot = calc_fct_net(entry.so_tien_vnd, vr, cr)
        else:
            _, est_v, _, est_c, est_tot = calc_fct_gross(entry.so_tien_vnd, vr, cr)

        pen20 = float(round(est_tot * 0.20))
        # Hạn nộp 01/NTNN theo lần phát sinh: 10 ngày kể từ ngày thanh toán (K3 Đ44 Luật QLT 38/2019)
        if entry.ngay_ct:
            due_dt = entry.ngay_ct + datetime.timedelta(days=10)
            late_days = max(0, (eff_cutoff - due_dt).days)
        else:
            late_days = 0
        late_int = float(round(est_tot * 0.0003 * late_days))

        tot_c_vat += est_v
        tot_c_cit += est_c
        tot_c_pen += pen20
        tot_c_late += late_int

        results.append(
            FctReconciledLedgerRow(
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
        )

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
