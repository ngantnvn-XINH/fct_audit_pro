# -*- coding: utf-8 -*-
"""
Bộ đọc & chuẩn hóa Tờ khai Thuế Nhà Thầu XML (01/NTNN qua cả TT 156/2013 13 cột & TT 80/2021 15 cột)
và tự động kiểm tra rủi ro ngay trên từng dòng hợp đồng của tờ khai (quên Gross-up, áp sai thuế suất,
thiếu sắc thuế, miễn giảm DTA cần kiểm tra hồ sơ).
"""

from __future__ import annotations

import datetime
import os
import sys
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Tuple

# Tái sử dụng bộ đọc XML & NTNN đã kiểm chứng thực tế từ tax_xml_to_excel (nếu cùng máy)
_TAX_XML_DIR = os.path.normpath(os.path.join(os.path.dirname(__file__), "..", "tax_xml_to_excel"))
if os.path.isdir(_TAX_XML_DIR) and _TAX_XML_DIR not in sys.path:
    sys.path.insert(0, _TAX_XML_DIR)

from ntnn_exporter import (  # type: ignore[import-not-found]
    filter_latest_ntnn_declarations,
    find_ntnn_duplicates,
    get_ntnn_contract_rows,
    is_ntnn_per_occurrence,
)
from tax_parser import TaxDeclaration, parse_tax_xml  # type: ignore[import-not-found]

from fct_rules import FctCategoryRule, calc_fct_gross, calc_fct_net, classify_fct_transaction


@dataclass
class FctDeclContractItem:
    file_name: str
    mst: str
    ten_nnt: str
    ky_kkhai: str
    year: int
    so_lan: int
    ngay_lap: Optional[datetime.date]
    ky_mode: str              # "Lần PS" hoặc "Tháng/Kỳ"
    noi_dung: str
    ten_nganh_nghe: str
    mst_nt: str
    hop_dong: str
    ngay_tt: str
    dt_chua_gtgt: float
    dt_gtgt: float
    ty_le_gtgt: float
    thue_gtgt: float
    dt_tndn: float
    ty_le_tndn: float
    mien_giam_dta: float
    thue_tndn: float
    tong_thue: float
    # Kết quả tự kiểm tra tờ khai (Nhóm D)
    suggested_rule: Optional[FctCategoryRule]
    audit_flag: str           # "Hợp lệ" hoặc cảnh báo cụ thể
    is_issue: bool
    suspected_diff_tax: float
    ngay_hd: str = ""
    schema: str = "M13_FLAT"


def _check_contract_declaration_risk(
    noi_dung: str,
    ten_nganh_nghe: str,
    dt_chua_gtgt: float,
    dt_gtgt: float,
    ty_le_gtgt: float,
    thue_gtgt: float,
    dt_tndn: float,
    ty_le_tndn: float,
    mien_giam_dta: float,
    thue_tndn: float,
    schema: str = "M13_FLAT",
) -> Tuple[Optional[FctCategoryRule], str, bool, float]:
    """
    Kiểm tra rủi ro ngay trên từng dòng hợp đồng của tờ khai 01/NTNN hoặc 03/NTNN:
    1. Kiểm tra toán học: thue_gtgt vs dt_gtgt*ty_le_gtgt% (chỉ 01/NTNN), thue_tndn vs dt_tndn*ty_le_tndn% - mien_giam_dta.
    2. Kiểm tra thiếu Gross-up (khi dt_chua_gtgt > 0, dt_tndn == dt_chua_gtgt mà có thuế TNDN > 0 và dt_gtgt == dt_chua_gtgt -> nghi vấn lấy giá NET tính thẳng!).
    3. Kiểm tra đối chiếu tỷ lệ % với Ma trận TT 103/2014 theo nội dung/ngành nghề (với 03/NTNN: nhà thầu tự khai GTGT khấu trừ nên không bắt lỗi thiếu GTGT!).
    4. Cảnh báo kiểm tra hồ sơ thông báo miễn giảm Hiệp định DTA nếu mien_giam_dta > 0.
    """
    flags: List[str] = []
    diff_tax = 0.0
    is_form_03 = schema in ("M03_TT156", "M03_TT80")

    # 1. Kiểm tra khớp toán học trên tờ khai
    if not is_form_03 and dt_gtgt > 0 and ty_le_gtgt > 0:
        exp_g = round(dt_gtgt * (ty_le_gtgt / 100.0))
        if abs(exp_g - thue_gtgt) > 1000:
            flags.append(f"Sai tính thuế GTGT (tính lại {exp_g:,.0f} vs khai {thue_gtgt:,.0f})")
            diff_tax += max(0.0, exp_g - thue_gtgt)

    if dt_tndn > 0 and ty_le_tndn > 0:
        exp_t = max(0.0, round(dt_tndn * (ty_le_tndn / 100.0) - mien_giam_dta))
        if abs(exp_t - thue_tndn) > 1000:
            flags.append(f"Sai tính thuế TNDN (tính lại {exp_t:,.0f} vs khai {thue_tndn:,.0f})")
            diff_tax += max(0.0, exp_t - thue_tndn)

    # 2. Kiểm tra nghi vấn hợp đồng NET không Gross-up (dt_gtgt == dt_tndn == dt_chua_gtgt khi cả 2 sắc thuế > 0)
    if not is_form_03 and dt_gtgt > 0 and dt_tndn > 0 and ty_le_gtgt > 0 and ty_le_tndn > 0:
        if abs(dt_gtgt - dt_tndn) <= 1000:
            flags.append("RỦI RO QUÊN GROSS-UP (DT GTGT = DT TNDN dù cả 2 thuế > 0 - KT lại Điều 12,13 TT103)")

    # 3. Đối chiếu tỷ lệ chuẩn theo ngành nghề/nội dung
    rule = classify_fct_transaction(f"{noi_dung} {ten_nganh_nghe}")
    if rule and not rule.is_exempt and rule.code != "FOREIGN_UNCLASSIFIED":
        exp_vr = round(rule.vat_rate * 100, 2)
        exp_cr = round(rule.cit_rate * 100, 2)
        if rule.code == "ROYALTY_SOFTWARE" and ty_le_tndn < 10.0 and mien_giam_dta == 0:
            flags.append(f"NGHI VẤN SAI TỶ LỆ TNDN: Bản quyền/Phần mềm chuẩn 10% (đang khai {ty_le_tndn:g}%)")
            base_amt = dt_tndn or dt_chua_gtgt
            diff_tax += max(0.0, round(base_amt * 0.10) - thue_tndn)
        elif rule.code in ("ONLINE_ADS", "CLOUD_SAAS", "SERVICES_EXPERT"):
            if ty_le_tndn < exp_cr and mien_giam_dta == 0:
                flags.append(f"NGHI VẤN THIẾU TNDN {exp_cr:g}% (đang khai {ty_le_tndn:g}%)")
                base_amt = dt_tndn or dt_chua_gtgt
                diff_tax += max(0.0, round(base_amt * rule.cit_rate) - thue_tndn)
            if not is_form_03 and ty_le_gtgt < exp_vr:
                flags.append(f"NGHI VẤN THIẾU GTGT {exp_vr:g}% (đang khai {ty_le_gtgt:g}%)")
                base_amt = dt_gtgt or dt_chua_gtgt
                diff_tax += max(0.0, round(base_amt * rule.vat_rate) - thue_gtgt)
        elif rule.code == "INTEREST" and ty_le_tndn < 5.0 and mien_giam_dta == 0:
            flags.append(f"NGHI VẤN THIẾU TNDN LÃI VAY 5% (đang khai {ty_le_tndn:g}%)")
            base_amt = dt_tndn or dt_chua_gtgt
            diff_tax += max(0.0, round(base_amt * 0.05) - thue_tndn)

    # 4. Cảnh báo miễn giảm theo Hiệp định DTA
    if mien_giam_dta > 0:
        flags.append(f"Có miễn giảm DTA ({mien_giam_dta:,.0f} đ): BẮT BUỘC KT Hồ sơ thông báo miễn giảm & Giấy chứng nhận cư trú hợp pháp hóa lãnh sự")

    if flags:
        return rule, " | ".join(flags), True, diff_tax
    return rule, "Hợp lệ", False, 0.0


def load_ntnn_xml_declarations(paths: Sequence[str], year_from: Optional[int] = None, year_to: Optional[int] = None) -> Tuple[List[TaxDeclaration], List[FctDeclContractItem], int]:
    """
    Đọc danh sách file/thư mục XML, lọc đúng tờ khai 01/NTNN, loại bản trùng theo chuẩn ntnn_exporter,
    và bóc tách chi tiết từng dòng hợp đồng kèm kết quả kiểm tra rủi ro.
    Trả về: (raw_ntnn_decls, checked_contract_items, dup_count)
    """
    xml_files: List[str] = []
    seen = set()
    for p in paths:
        if not p:
            continue
        if os.path.isdir(p):
            for r_dir, _, files in os.walk(p):
                for fn in files:
                    if fn.lower().endswith(".xml"):
                        fp = os.path.normpath(os.path.join(r_dir, fn))
                        if fp not in seen:
                            seen.add(fp)
                            xml_files.append(fp)
        elif os.path.isfile(p) and p.lower().endswith(".xml"):
            fp = os.path.normpath(p)
            if fp not in seen:
                seen.add(fp)
                xml_files.append(fp)

    raw_ntnn: List[TaxDeclaration] = []
    for fp in xml_files:
        d = parse_tax_xml(fp)
        if d.error is not None or d.tax_type != "NTNN":
            continue
        yr = d.year or (d.tu_ngay.year if d.tu_ngay else (d.ngay_lap.year if d.ngay_lap else 0))
        if year_from is not None and yr and yr < year_from:
            continue
        if year_to is not None and yr and yr > year_to:
            continue
        raw_ntnn.append(d)

    dup_notes = find_ntnn_duplicates(raw_ntnn)
    kept = filter_latest_ntnn_declarations(raw_ntnn)

    items: List[FctDeclContractItem] = []
    for d in kept:
        yr = d.year or (d.tu_ngay.year if d.tu_ngay else (d.ngay_lap.year if d.ngay_lap else 0))
        lan = int(d.so_lan) if str(d.so_lan or "").isdigit() else 0
        ky_mode = "Lần PS" if is_ntnn_per_occurrence(d) else "Tháng/Kỳ"
        crows = get_ntnn_contract_rows(d)
        for cr in crows:
            nd = str(cr.get("noi_dung") or "")
            nn = str(cr.get("ten_nganh_nghe") or "")
            dt_chua = float(cr.get("dt_chua_gtgt") or 0.0)
            dt_g = float(cr.get("dt_gtgt") or 0.0)
            tl_g = float(cr.get("ty_le_gtgt") or 0.0)
            th_g = float(cr.get("thue_gtgt") or 0.0)
            dt_t = float(cr.get("dt_tndn") or 0.0)
            tl_t = float(cr.get("ty_le_tndn") or 0.0)
            mg = float(cr.get("mien_giam") or 0.0)
            th_t = float(cr.get("thue_tndn") or 0.0)
            tot = float(cr.get("tong_thue") or (th_g + th_t))

            row_schema = str(cr.get("schema") or "M13_FLAT")
            rule, flag, is_issue, diff_tax = _check_contract_declaration_risk(
                nd, nn, dt_chua, dt_g, tl_g, th_g, dt_t, tl_t, mg, th_t, schema=row_schema
            )
            items.append(
                FctDeclContractItem(
                    file_name=d.file_name,
                    mst=d.mst or "",
                    ten_nnt=d.ten_nnt or "",
                    ky_kkhai=d.ky_kkhai or "",
                    year=yr,
                    so_lan=lan,
                    ngay_lap=d.ngay_lap,
                    ky_mode=ky_mode,
                    noi_dung=nd,
                    ten_nganh_nghe=nn,
                    mst_nt=str(cr.get("mst_nt") or ""),
                    hop_dong=str(cr.get("hop_dong") or ""),
                    ngay_tt=str(cr.get("ngay_tt") or ""),
                    dt_chua_gtgt=dt_chua,
                    dt_gtgt=dt_g,
                    ty_le_gtgt=tl_g,
                    thue_gtgt=th_g,
                    dt_tndn=dt_t,
                    ty_le_tndn=tl_t,
                    mien_giam_dta=mg,
                    thue_tndn=th_t,
                    tong_thue=tot,
                    suggested_rule=rule,
                    audit_flag=flag,
                    is_issue=is_issue,
                    suspected_diff_tax=diff_tax,
                    ngay_hd=str(cr.get("ngay_hd") or ""),
                    schema=row_schema,
                )
            )
    return raw_ntnn, items, len(dup_notes)
