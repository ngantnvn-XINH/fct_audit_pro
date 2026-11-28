# -*- coding: utf-8 -*-
"""
Bộ xuất Báo cáo Excel Kiểm tra & Đối chiếu Thuế Nhà Thầu Nước Ngoài (FCT — 5 sheets cài sẵn 100% công thức động):
1. TongHop_KiemTra_FCT: Tổng hợp thuần đen-trắng (Times New Roman) sẵn sàng copy vào Biên bản Word + căn cứ pháp lý & chế tài.
2. KiemTra_ToKhai_01NTNN: Chi tiết toàn bộ hợp đồng trên 01/NTNN + công thức test nhanh tính thuế, quên Gross-up, sai tỷ lệ, DTA.
3. CanhBao_BoSot_SoKeToan: Toàn bộ bút toán nhạy cảm quét từ Sổ kế toán (Nhóm A/B/C/D) kèm công thức động NET/GROSS, truy thu & phạt 20%.
4. DoiChieu_So_vs_ToKhai: Tổng hợp theo Năm: Sổ kế toán nhạy cảm vs Tờ khai 01/NTNN đã kê khai vs Chênh lệch.
5. Bang_TyLe_TT103: Bảng tra cứu chuẩn 11 mức tỷ lệ % GTGT/TNDN & công thức NET/GROSS theo TT 103/2014/TT-BTC.
"""

from __future__ import annotations

import datetime
import os
import re
from collections import defaultdict
from typing import Any, Dict, List, Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from fct_reconciler import FctReconciledLedgerRow
from fct_rules import TT103_REFERENCE_TABLE
from fct_xml_parser import FctDeclContractItem

_ILLEGAL_XL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _safe_xl(val: Any) -> Any:
    """Lọc sạch ký tự điều khiển ẩn bất hợp pháp để openpyxl không bao giờ báo IllegalCharacterError."""
    if isinstance(val, str):
        return _ILLEGAL_XL_RE.sub(" ", val)
    return val


def export_fct_audit_excel(
    output_path: str,
    decl_items: Sequence[FctDeclContractItem],
    reconciled_rows: Sequence[FctReconciledLedgerRow],
    summary: Dict[str, Any],
    dup_decl_count: int = 0,
) -> str:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Shared styles
    f_title_bw = Font(name="Times New Roman", size=13, bold=True, color="000000")
    f_sub_bw = Font(name="Times New Roman", size=10, italic=True, color="000000")
    f_sec_bw = Font(name="Times New Roman", size=11, bold=True, color="000000")
    f_bw_hdr = Font(name="Times New Roman", size=10, bold=True, color="000000")
    f_bw_reg = Font(name="Times New Roman", size=10, color="000000")
    f_bw_bold = Font(name="Times New Roman", size=10, bold=True, color="000000")

    f_hdr_w = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    f_reg = Font(name="Calibri", size=9, color="000000")
    f_bold = Font(name="Calibri", size=9, bold=True, color="000000")
    f_err = Font(name="Calibri", size=9, bold=True, color="9C0006")

    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_tot = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_ok = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_err = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fill_warn = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_none = PatternFill(fill_type=None)

    thin = Side(style="thin", color="000000")
    b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_r = Alignment(horizontal="right", vertical="center")
    NUM = "#,##0"

    ws_sum = wb.create_sheet("TongHop_KiemTra_FCT")
    ws_decl = wb.create_sheet("KiemTra_ToKhai_01NTNN")
    ws_led = wb.create_sheet("CanhBao_BoSot_SoKeToan")
    ws_yr = wb.create_sheet("DoiChieu_So_vs_ToKhai")
    ws_ref = wb.create_sheet("Bang_TyLe_TT103")

    # =========================================================================
    # SHEET 2: KiemTra_ToKhai_01NTNN
    # =========================================================================
    h_decl = [
        "STT", "Tên file XML", "MST nộp thay", "Kỳ kê khai", "Năm", "Lần BS", "Kiểu kỳ",
        "Nội dung / Nhà thầu (1)", "Số hợp đồng (3)", "Ngày thanh toán",
        "DT chưa GTGT", "DT tính GTGT", "% GTGT", "Thuế GTGT khai",
        "DT tính TNDN", "% TNDN", "Miễn giảm DTA", "Thuế TNDN khai", "Tổng thuế khai",
        "Thuế GTGT (Test)", "Thuế TNDN (Test)", "Chênh lệch Test", "Kết quả kiểm tra tờ khai (Nhóm D)",
    ]
    ws_decl.row_dimensions[1].height = 32
    for ci, h in enumerate(h_decl, start=1):
        c = ws_decl.cell(1, ci, h)
        c.font = f_hdr_w
        c.fill = fill_hdr
        c.alignment = al_c
        c.border = b_thin

    for idx, d in enumerate(decl_items, start=1):
        r = idx + 1
        vals = [
            idx, d.file_name, d.mst, d.ky_kkhai, d.year, d.so_lan, d.ky_mode,
            d.noi_dung, d.hop_dong, d.ngay_tt,
            round(d.dt_chua_gtgt), round(d.dt_gtgt), d.ty_le_gtgt / 100.0, round(d.thue_gtgt),
            round(d.dt_tndn), d.ty_le_tndn / 100.0, round(d.mien_giam_dta), round(d.thue_tndn), round(d.tong_thue),
            f"=ROUND(L{r}*M{r},0)",
            f"=MAX(0,ROUND(O{r}*P{r}-Q{r},0))",
            f"=(T{r}+U{r})-S{r}",
            d.audit_flag,
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_decl.cell(r, ci, _safe_xl(v))
            c.font = f_err if (d.is_issue and ci == 23) else (f_bold if ci == 19 else f_reg)
            c.border = b_thin
            if ci in (3, 9):
                c.number_format = "@"
                c.alignment = al_l
            elif ci in (1, 4, 5, 6, 7, 10):
                c.alignment = al_c
            elif ci in (13, 16):
                c.number_format = "0.0%"
                c.alignment = al_r
            elif ci in (11, 12, 14, 15, 17, 18, 19, 20, 21, 22):
                c.number_format = NUM
                c.alignment = al_r
            else:
                c.alignment = al_l
            if ci == 23:
                c.fill = fill_err if d.is_issue else fill_ok

    last_decl = max(2, len(decl_items) + 1)
    r_tot_decl = last_decl + 1
    ws_decl.cell(r_tot_decl, 2, "TỔNG CỘNG (01/NTNN)").alignment = al_l
    for ci in (11, 12, 14, 15, 17, 18, 19, 20, 21, 22):
        col_l = get_column_letter(ci)
        c = ws_decl.cell(r_tot_decl, ci, f"=SUM({col_l}2:{col_l}{last_decl})" if decl_items else 0)
        c.number_format = NUM
        c.alignment = al_r
    ws_decl.cell(r_tot_decl, 23, f'=COUNTIF(W2:W{last_decl},"<>Hợp lệ")&" dòng cảnh báo"' if decl_items else "0").alignment = al_c
    for ci in range(1, 24):
        c = ws_decl.cell(r_tot_decl, ci)
        c.font = f_bold
        c.fill = fill_tot
        c.border = b_thin
    for ci, w in enumerate([6, 26, 13, 12, 7, 7, 9, 28, 22, 12, 16, 16, 8, 16, 16, 8, 15, 16, 16, 16, 16, 15, 44], start=1):
        ws_decl.column_dimensions[get_column_letter(ci)].width = w
    ws_decl.freeze_panes = "E2"

    # =========================================================================
    # SHEET 3: CanhBao_BoSot_SoKeToan (100% công thức động NET/GROSS!)
    # =========================================================================
    h_led = [
        "STT", "Ngày CT", "Số hiệu CT", "TK Nợ", "TK Có", "Đối tượng / Nhà cung cấp",
        "Diễn giải trên sổ", "Loại tiền", "Số tiền (VND)", "Nhóm ngành nghề (TT 103)",
        "Phân loại\n(A/B/C/D)", "HĐ NET / GROSS\n(Có thể đổi)", "% GTGT chuẩn", "% TNDN chuẩn",
        "Thuế GTGT nghi vấn\nbỏ sót (Công thức)", "Thuế TNDN nghi vấn\nbỏ sót (Công thức)",
        "Tổng thuế nghi vấn\nbỏ sót (=O+P)", "Phạt khai sai 20%\n(Đ16 NĐ 125)",
        "Số ngày chậm nộp\n(tạm tính)", "Tiền chậm nộp\n(0,03%/ngày)", "Kết quả đối chiếu & Căn cứ pháp lý",
    ]
    ws_led.row_dimensions[1].height = 34
    for ci, h in enumerate(h_led, start=1):
        c = ws_led.cell(1, ci, h)
        c.font = f_hdr_w
        c.fill = fill_hdr
        c.alignment = al_c
        c.border = b_thin

    for idx, row_obj in enumerate(reconciled_rows, start=1):
        r = idx + 1
        e = row_obj.entry
        # Công thức Excel động tính thuế GTGT & TNDN nghi vấn bỏ sót cho Nhóm C (đổi L='NET'/'GROSS' hay đổi % M/N tự nhảy!)
        # NET: DT_TNDN = I/(1-N), Thue_TNDN = DT_TNDN*N, DT_GTGT = DT_TNDN/(1-M), Thue_GTGT = DT_GTGT*M
        # GROSS: Thue_GTGT = I*M, Thue_TNDN = (I - Thue_GTGT)*N
        f_vat = (
            f'=IF(K{r}<>"C",0,IF(UPPER(L{r})="NET",'
            f'IF(M{r}>0,ROUND((I{r}/(1-N{r}))/(1-M{r})*M{r},0),0),'
            f'ROUND(I{r}*M{r},0)))'
        )
        f_cit = (
            f'=IF(K{r}<>"C",0,IF(UPPER(L{r})="NET",'
            f'ROUND((I{r}/(1-N{r}))*N{r},0),'
            f'ROUND((I{r}-O{r})*N{r},0)))'
        )
        vals = [
            idx, e.ngay_ct, e.so_ct, e.tk_no, e.tk_co, e.doi_tuong,
            e.dien_giai, e.loai_tien, round(e.so_tien_vnd), e.rule.name,
            row_obj.group, row_obj.contract_mode, e.rule.vat_rate, e.rule.cit_rate,
            f_vat, f_cit, f"=O{r}+P{r}", f"=ROUND(Q{r}*0.2,0)",
            row_obj.late_days, f"=ROUND(Q{r}*0.0003*S{r},0)",
            f"{row_obj.group_label} | {row_obj.legal_violation}",
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_led.cell(r, ci, _safe_xl(v))
            c.font = f_err if (row_obj.group == "C" and ci in (11, 17, 21)) else f_reg
            c.border = b_thin
            if ci == 2:
                c.number_format = "dd/mm/yyyy"
                c.alignment = al_c
            elif ci in (1, 3, 4, 5, 8, 11, 12, 19):
                c.alignment = al_c
            elif ci in (13, 14):
                c.number_format = "0.0%"
                c.alignment = al_r
            elif ci in (9, 15, 16, 17, 18, 20):
                c.number_format = NUM
                c.alignment = al_r
            else:
                c.alignment = al_l
            if ci in (12, 13, 14):
                c.fill = fill_warn
            elif ci == 11:
                c.fill = fill_ok if row_obj.group in ("A", "B") else (fill_err if row_obj.group == "C" else fill_warn)

    last_led = max(2, len(reconciled_rows) + 1)
    r_tot_led = last_led + 1
    ws_led.cell(r_tot_led, 6, "TỔNG CỘNG RỦI RO BỎ SÓT (NHÓM C)").alignment = al_l
    for ci in (9, 15, 16, 17, 18, 20):
        col_l = get_column_letter(ci)
        c = ws_led.cell(r_tot_led, ci, f"=SUM({col_l}2:{col_l}{last_led})" if reconciled_rows else 0)
        c.number_format = NUM
        c.alignment = al_r
    ws_led.cell(r_tot_led, 11, f'=COUNTIF(K2:K{last_led},"C")&" C"' if reconciled_rows else "0").alignment = al_c
    for ci in range(1, 22):
        c = ws_led.cell(r_tot_led, ci)
        c.font = f_bold
        c.fill = fill_tot
        c.border = b_thin
    for ci, w in enumerate([6, 11, 12, 9, 9, 24, 34, 9, 17, 30, 10, 12, 10, 10, 17, 17, 17, 16, 11, 16, 48], start=1):
        ws_led.column_dimensions[get_column_letter(ci)].width = w
    ws_led.freeze_panes = "G2"

    # =========================================================================
    # SHEET 4: DoiChieu_So_vs_ToKhai (Tổng hợp theo năm)
    # =========================================================================
    h_yr = [
        "STT", "Năm", "Tổng giá trị bút toán\nnhạy cảm FCT trên Sổ",
        "Tổng DT kê khai\ntrên 01/NTNN", "Tổng Thuế GTGT\nđã khai (01/NTNN)",
        "Tổng Thuế TNDN\nđã khai (01/NTNN)", "Số bút toán bỏ sót\n(Nhóm C)",
        "Ước tính Thuế bỏ sót\n(Nhóm C)", "Phạt 20% + Chậm nộp\nước tính",
    ]
    ws_yr.row_dimensions[1].height = 30
    for ci, h in enumerate(h_yr, start=1):
        c = ws_yr.cell(1, ci, h)
        c.font = f_hdr_w
        c.fill = fill_hdr
        c.alignment = al_c
        c.border = b_thin

    by_yr_led: Dict[int, float] = defaultdict(float)
    by_yr_c_cnt: Dict[int, int] = defaultdict(int)
    by_yr_c_tax: Dict[int, float] = defaultdict(float)
    by_yr_c_pen_late: Dict[int, float] = defaultdict(float)
    for r_obj in reconciled_rows:
        y = r_obj.entry.year or 0
        if not r_obj.entry.rule.is_exempt:
            by_yr_led[y] += r_obj.entry.so_tien_vnd
        if r_obj.group == "C":
            by_yr_c_cnt[y] += 1
            by_yr_c_tax[y] += r_obj.est_total_tax
            by_yr_c_pen_late[y] += r_obj.est_penalty_20 + r_obj.est_late_interest

    by_yr_dt: Dict[int, float] = defaultdict(float)
    by_yr_vg: Dict[int, float] = defaultdict(float)
    by_yr_vt: Dict[int, float] = defaultdict(float)
    for d in decl_items:
        y = d.year or 0
        by_yr_dt[y] += (d.dt_chua_gtgt or d.dt_tndn or d.dt_gtgt)
        by_yr_vg[y] += d.thue_gtgt
        by_yr_vt[y] += d.thue_tndn

    all_years = sorted({y for y in (set(by_yr_led.keys()) | set(by_yr_dt.keys())) if y > 0})
    for idx, yr in enumerate(all_years, start=1):
        r = idx + 1
        vals = [
            idx, yr, round(by_yr_led[yr]), round(by_yr_dt[yr]), round(by_yr_vg[yr]),
            round(by_yr_vt[yr]), by_yr_c_cnt[yr], round(by_yr_c_tax[yr]), round(by_yr_c_pen_late[yr]),
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws_yr.cell(r, ci, v)
            c.font = f_bold if ci in (2, 8) else f_reg
            c.border = b_thin
            if ci in (1, 2, 7):
                c.alignment = al_c
            else:
                c.number_format = NUM
                c.alignment = al_r
    for ci, w in enumerate([6, 10, 22, 22, 20, 20, 16, 20, 22], start=1):
        ws_yr.column_dimensions[get_column_letter(ci)].width = w

    # =========================================================================
    # SHEET 5: Bang_TyLe_TT103
    # =========================================================================
    ws_ref.merge_cells("A1:F1")
    ws_ref["A1"] = "MA TRẬN TỶ LỆ % THUẾ NHÀ THẦU NƯỚC NGOÀI (THÔNG TƯ 103/2014/TT-BTC)"
    ws_ref["A1"].font = Font(name="Calibri", size=12, bold=True, color="1F4E78")
    h_ref = ["STT", "Ngành nghề / Tính chất giao dịch", "% GTGT", "% TNDN", "Căn cứ điều khoản", "Ghi chú nghiệp vụ"]
    for ci, h in enumerate(h_ref, start=1):
        c = ws_ref.cell(3, ci, h)
        c.font = f_hdr_w
        c.fill = fill_hdr
        c.alignment = al_c
        c.border = b_thin
    for idx, row_t in enumerate(TT103_REFERENCE_TABLE, start=4):
        for ci, v in enumerate(row_t, start=1):
            c = ws_ref.cell(idx, ci, v)
            c.font = f_reg
            c.border = b_thin
            c.alignment = al_c if ci in (1, 3, 4) else al_l
    for ci, w in enumerate([6, 46, 12, 12, 34, 42], start=1):
        ws_ref.column_dimensions[get_column_letter(ci)].width = w

    # =========================================================================
    # SHEET 1: TongHop_KiemTra_FCT (Thuần đen-trắng để copy thẳng vào Biên bản Word)
    # =========================================================================
    ws_sum.merge_cells("A1:D1")
    ws_sum["A1"] = "BÁO CÁO TỔNG HỢP KIỂM TRA & ĐỐI CHIẾU THUẾ NHÀ THẦU NƯỚC NGOÀI (FCT)"
    ws_sum["A1"].font = f_title_bw
    ws_sum["A1"].alignment = al_c
    ws_sum.row_dimensions[1].height = 24

    cutoff_dt = summary.get("cutoff_date") or datetime.date.today()
    ws_sum.merge_cells("A2:D2")
    ws_sum["A2"] = (
        f"(Căn cứ: TT 103/2014/TT-BTC, NĐ 126/2020/NĐ-CP, TT 80/2021/TT-BTC, NĐ 125/2020/NĐ-CP | "
        f"Phương pháp ước tính mặc định: {summary.get('contract_mode', 'NET')} | Ngày chốt chậm nộp: {cutoff_dt.strftime('%d/%m/%Y')})"
    )
    ws_sum["A2"].font = f_sub_bw
    ws_sum["A2"].alignment = al_c

    ws_sum["A4"] = "I. TỔNG HỢP KẾT QUẢ RÀ SOÁT TỜ KHAI 01/NTNN & SỔ KẾ TOÁN"
    ws_sum["A4"].font = f_sec_bw
    for ci, h in enumerate(["STT", "Nội dung chỉ tiêu kiểm tra", "Số lượng / Giá trị", "Ghi chú / Căn cứ pháp lý"], start=1):
        c = ws_sum.cell(5, ci, h)
        c.font = f_bw_hdr
        c.fill = fill_none
        c.alignment = al_c
        c.border = b_thin

    counts = summary.get("counts", {"A": 0, "B": 0, "C": 0, "D": 0})
    sum_rows = [
        ("1", "Tổng số dòng hợp đồng đã kê khai trên 01/NTNN (đã loại bản trùng)", len(decl_items), f"Đã tự động loại {dup_decl_count} tờ khai trùng"),
        ("2", "Tổng số thuế GTGT nhà thầu đã kê khai trên 01/NTNN (đồng)", f"=KiemTra_ToKhai_01NTNN!N{r_tot_decl}", "Tiểu mục 1704 / 1701 (TQ_NTNN)"),
        ("3", "Tổng số thuế TNDN nhà thầu đã kê khai trên 01/NTNN (đồng)", f"=KiemTra_ToKhai_01NTNN!R{r_tot_decl}", "Tiểu mục 1056 / 1052 (TQ_NTNN)"),
        ("4", "Số dòng hợp đồng trên 01/NTNN có cảnh báo rủi ro (Nhóm D: sai thuế suất / quên Gross-up / DTA)", summary.get("decl_issues", 0), "Xem chi tiết tại sheet KiemTra_ToKhai_01NTNN"),
        ("5", "Số bút toán Sổ kế toán khớp an toàn (Nhóm A) / Miễn thuế hợp pháp (Nhóm B)", f"{counts['A']} khớp / {counts['B']} miễn", "Điều 2 TT 103/2014/TT-BTC"),
        ("6", "Số bút toán CẢNH BÁO ĐỎ bỏ sót chưa kê khai 01/NTNN (Nhóm C)", counts["C"], "Xem chi tiết từng bút toán tại CanhBao_BoSot_SoKeToan"),
        ("7", "Ước tính Thuế GTGT nhà thầu bỏ sót truy thu (Nhóm C — đồng)", f"=CanhBao_BoSot_SoKeToan!O{r_tot_led}", "Điều 12 TT 103/2014/TT-BTC"),
        ("8", "Ước tính Thuế TNDN nhà thầu bỏ sót truy thu (Nhóm C — đồng)", f"=CanhBao_BoSot_SoKeToan!P{r_tot_led}", "Điều 13 TT 103/2014/TT-BTC"),
        ("9", "TỔNG THUẾ NHÀ THẦU NGHI VẤN BỎ SÓT TRUY THU (= 7 + 8)", "=C12+C13", "Bắt buộc rà soát hợp đồng & chứng từ thanh toán"),
        ("10", "Phạt khai sai 20% trên số thuế thiếu (ước tính — đồng)", f"=CanhBao_BoSot_SoKeToan!R{r_tot_led}", "Điều 16 Nghị định 125/2020/NĐ-CP"),
        ("11", "Tiền chậm nộp 0,03%/ngày (ước tính đến ngày chốt — đồng)", f"=CanhBao_BoSot_SoKeToan!T{r_tot_led}", "Điều 59 Luật Quản lý thuế 38/2019/QH14"),
    ]
    for offset, (stt, lbl, val, note) in enumerate(sum_rows):
        rr = 6 + offset
        is_hl = stt in ("6", "9")
        ws_sum.row_dimensions[rr].height = 22
        ws_sum.cell(rr, 1, stt).alignment = al_c
        ws_sum.cell(rr, 2, lbl).alignment = al_l
        c_v = ws_sum.cell(rr, 3, val)
        if not isinstance(val, str) or val.startswith("="):
            c_v.number_format = NUM
            c_v.alignment = al_r
        else:
            c_v.alignment = al_c
        ws_sum.cell(rr, 4, note).alignment = al_l
        for ci in range(1, 5):
            c = ws_sum.cell(rr, ci)
            c.font = f_bw_bold if is_hl else f_bw_reg
            c.fill = fill_none
            c.border = b_thin

    for ci, w in enumerate([8, 52, 24, 44], start=1):
        ws_sum.column_dimensions[get_column_letter(ci)].width = w
    ws_sum.page_setup.orientation = ws_sum.ORIENTATION_LANDSCAPE

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path
