# -*- coding: utf-8 -*-
"""
Động cơ pháp lý & ma trận tỷ lệ % Thuế Nhà Thầu Nước Ngoài (FCT) theo Thông tư 103/2014/TT-BTC,
Nghị định 126/2020/NĐ-CP, Thông tư 80/2021/TT-BTC và chế tài Nghị định 125/2020/NĐ-CP.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import List, Optional, Tuple


@dataclass(frozen=True)
class FctCategoryRule:
    code: str
    name: str
    vat_rate: float          # 0.0 = Không chịu GTGT / 0%
    cit_rate: float          # VD: 0.05 = 5%, 0.10 = 10%, 0.01 = 1%
    legal_basis: str
    keywords: Tuple[str, ...]
    accounts: Tuple[str, ...]
    note: str
    is_exempt: bool = False


# Ma trận 11 nhóm tỷ lệ chuẩn TT 103/2014/TT-BTC + nhóm miễn trừ Điều 2 TT 103/2014
FCT_RULES: Tuple[FctCategoryRule, ...] = (
    FctCategoryRule(
        code="EXEMPT_INCOTERMS",
        name="Hàng hóa giao cửa khẩu NN (Incoterms E/F/C - Miễn FCT)",
        vat_rate=0.0,
        cit_rate=0.0,
        legal_basis="Khoản 1 Điều 2 TT 103/2014/TT-BTC",
        keywords=("fob", "cif", "cfr", "exw", "fca", "fas", "cip", "cpt", "cửa khẩu nước ngoài"),
        accounts=("156", "152", "211", "331"),
        note="Miễn FCT nếu giao tại cửa khẩu nước ngoài và KHÔNG kèm dịch vụ lắp đặt/bảo hành tại VN.",
        is_exempt=True,
    ),
    FctCategoryRule(
        code="INTEREST",
        name="Lãi tiền vay nước ngoài (Foreign Loan Interest)",
        vat_rate=0.0,
        cit_rate=0.05,
        legal_basis="Điểm a K8 Đ4 TT 219/2013 & Điểm a K2 Đ13 TT 103/2014/TT-BTC",
        keywords=("lãi vay", "lai vay", "interest", "foreign loan", "shareholder loan", "loan interest", "lãi tiền vay"),
        accounts=("635", "338", "331", "1122"),
        note="Không chịu GTGT; chịu 5% thuế TNDN nhà thầu khi chi trả lãi vay ra nước ngoài.",
    ),
    FctCategoryRule(
        code="ROYALTY_SOFTWARE",
        name="Bản quyền, sở hữu trí tuệ, license phần mềm (Royalty)",
        vat_rate=0.0,
        cit_rate=0.10,
        legal_basis="Khoản 21 Đ4 TT 219/2013 & Điểm a K2 Đ13 TT 103/2014/TT-BTC",
        keywords=(
            "bản quyền", "ban quyen", "royalty", "license", "licence", "trademark", "franchise",
            "nhượng quyền", "phần mềm", "phan mem", "software", "oracle", "sap", "microsoft",
            "adobe", "autodesk", "atlassian", "jira", "copyright", "patent",
        ),
        accounts=("642", "641", "627", "242", "213", "331", "1122"),
        note="Phần mềm/bản quyền không chịu GTGT nhưng BẮT BUỘC nộp 10% TNDN bản quyền (hay bị bỏ quên!).",
    ),
    FctCategoryRule(
        code="ONLINE_ADS",
        name="Quảng cáo trực tuyến xuyên biên giới (Google, Meta, TikTok...)",
        vat_rate=0.05,
        cit_rate=0.05,
        legal_basis="Điểm a K2 Đ12 & Điểm a K2 Đ13 TT 103/2014/TT-BTC; Đ76-81 TT 80/2021",
        keywords=(
            "google ads", "google asia", "google ireland", "google llc",
            "facebook ads", "facebook ireland", "meta platforms", "meta ireland",
            "tiktok ads", "tiktok pte", "bytedance", "youtube ads", "linkedin ireland",
            "quảng cáo trực tuyến", "online ads", "digital marketing",
        ),
        accounts=("641", "642", "331", "1122", "111", "141"),
        note="Chịu 5% GTGT + 5% TNDN (trừ khi NCCNN đã khai nộp qua Cổng NCCNN và có chứng từ hợp lệ).",
    ),
    FctCategoryRule(
        code="CLOUD_SAAS",
        name="Thuê hạ tầng Cloud, máy chủ, dịch vụ SaaS (AWS, Azure, Zoom...)",
        vat_rate=0.05,
        cit_rate=0.05,
        legal_basis="Điểm a K2 Đ12 & Điểm a K2 Đ13 TT 103/2014/TT-BTC",
        keywords=(
            "aws", "amazon web services", "azure", "cloudflare", "cloud", "server", "hosting",
            "saas", "zoom", "canva", "chatgpt", "openai", "slack", "salesforce", "dropbox",
            "github", "máy chủ", "lưu trữ dữ liệu",
        ),
        accounts=("642", "627", "641", "242", "331", "1122"),
        note="Dịch vụ CNTT / thuê hạ tầng máy chủ nước ngoài chịu 5% GTGT + 5% TNDN.",
    ),
    FctCategoryRule(
        code="SERVICES_EXPERT",
        name="Dịch vụ tư vấn, chuyên gia, kỹ thuật, quản lý, môi giới",
        vat_rate=0.05,
        cit_rate=0.05,
        legal_basis="Điểm a K2 Đ12 & Điểm a K2 Đ13 TT 103/2014/TT-BTC",
        keywords=(
            "consulting", "tư vấn", "tu van", "expert", "chuyên gia", "chuyen gia",
            "management fee", "phí quản lý", "phi quan ly", "technical", "kỹ thuật", "ky thuat",
            "maintenance", "bảo trì", "bao tri", "commission", "hoa hồng", "hoa hong",
            "brokerage", "môi giới", "moi gioi", "service fee", "dịch vụ", "dich vu",
            "thiết kế", "design", "audit", "kiểm toán", "cho thuê máy",
        ),
        accounts=("642", "641", "627", "242", "331", "1122"),
        note="Dịch vụ tổng quát / quản lý / chuyên gia chịu 5% GTGT + 5% TNDN.",
    ),
    FctCategoryRule(
        code="CONSTRUCTION_EPC",
        name="Xây dựng, lắp đặt có bao thầu NVL / thiết bị (EPC)",
        vat_rate=0.03,
        cit_rate=0.02,
        legal_basis="Điểm b K2 Đ12 & Điểm c K2 Đ13 TT 103/2014/TT-BTC",
        keywords=(
            "epc", "lắp đặt", "lap dat", "installation", "commissioning", "chạy thử", "chay thu",
            "xây dựng", "xay dung", "thi công", "bảo hành", "warranty",
        ),
        accounts=("211", "241", "627", "331", "1122"),
        note="Xây lắp có bao thầu NVL: 3% GTGT + 2% TNDN (không bao thầu: 5% GTGT + 2% TNDN; nếu không tách riêng máy móc & DV dễ bị ấn định 5%+5%).",
    ),
    FctCategoryRule(
        code="TRANSPORT_INTL",
        name="Vận tải quốc tế (hàng hải, hàng không chiều từ VN đi)",
        vat_rate=0.03,
        cit_rate=0.02,
        legal_basis="Điểm b K2 Đ12 & Điểm c K2 Đ13 TT 103/2014/TT-BTC",
        keywords=("cước quốc tế", "cuoc quoc te", "sea freight", "air freight", "ocean freight", "vận tải quốc tế", "freight"),
        accounts=("641", "642", "156", "331", "1122"),
        note="Vận tải quốc tế chịu 3% GTGT (hoặc 0% nếu đủ ĐK VTQT) + 2% TNDN.",
    ),
    FctCategoryRule(
        code="TRADING_GROUP_D",
        name="Thương mại, phân phối hàng hóa tại VN (Incoterms nhóm D: DDP/DAP/DPU)",
        vat_rate=0.0,
        cit_rate=0.01,
        legal_basis="K2 Đ1, K1 Đ12 & Điểm c K2 Đ13 TT 103/2014/TT-BTC",
        keywords=("ddp", "dap", "dpu", "delivered at place", "delivered duty paid", "giao tại kho bên mua", "phân phối tại vn"),
        accounts=("156", "152", "211", "331", "1122"),
        note="Giao hàng nhóm D (người bán chịu rủi ro vào nội địa VN): chịu 1% TNDN thương mại (GTGT đã nộp khâu NK không thu lần 2).",
    ),
    FctCategoryRule(
        code="HOTEL_CASINO",
        name="Dịch vụ nhà hàng, khách sạn, quản lý casino",
        vat_rate=0.05,
        cit_rate=0.10,
        legal_basis="Điểm b K2 Đ12 & Điểm b K2 Đ13 TT 103/2014/TT-BTC",
        keywords=("quản lý khách sạn", "hotel management", "casino"),
        accounts=("642", "641", "331", "1122"),
        note="Quản lý khách sạn/nhà hàng/casino chịu 5% GTGT + 10% TNDN.",
    ),
    FctCategoryRule(
        code="DERIVATIVES",
        name="Dịch vụ tài chính phái sinh",
        vat_rate=0.0,
        cit_rate=0.02,
        legal_basis="Điểm a K2 Đ13 TT 103/2014/TT-BTC",
        keywords=("phái sinh", "derivative", "swap", "hoán đổi", "kỳ hạn ngoại tệ"),
        accounts=("635", "331", "1122"),
        note="Không chịu GTGT; chịu 2% TNDN.",
    ),
)

DEFAULT_FOREIGN_RULE = FctCategoryRule(
    code="FOREIGN_UNCLASSIFIED",
    name="Thanh toán ngoại tệ / đối tác nước ngoài (Cần kiểm tra HĐ)",
    vat_rate=0.05,
    cit_rate=0.05,
    legal_basis="Điều 1, Điều 12 & Điều 13 TT 103/2014/TT-BTC",
    keywords=(),
    accounts=("1122", "331"),
    note="Giao dịch ngoại tệ / đối tác nước ngoài chưa rõ tính chất — tạm ước tính theo khung dịch vụ 5% GTGT + 5% TNDN, cần kiểm tra hợp đồng/Incoterms.",
)

# Bảng tra cứu chuẩn để xuất ra sheet Bang_TyLe_TT103
TT103_REFERENCE_TABLE: List[Tuple[int, str, str, str, str, str]] = [
    (1, "Dịch vụ tổng quát, cho thuê máy móc thiết bị, bảo hiểm, quảng cáo trực tuyến, Cloud/SaaS", "5%", "5%", "Điểm a K2 Đ12 & Điểm a K2 Đ13 TT 103/2014", "Tư vấn, marketing, chuyên gia, Google/Meta/AWS/Azure..."),
    (2, "Dịch vụ nhà hàng, khách sạn, quản lý casino", "5%", "10%", "Điểm b K2 Đ12 & Điểm b K2 Đ13 TT 103/2014", ""),
    (3, "Cho thuê giàn khoan, tàu bay, tàu biển không kèm người lái", "KCT", "5%", "K1 Đ12 & Điểm a K2 Đ13 TT 103/2014", "Loại trong nước chưa sản xuất được."),
    (4, "Xây dựng, lắp đặt CÓ bao thầu nguyên vật liệu, thiết bị (EPC)", "3%", "2%", "Điểm b K2 Đ12 & Điểm c K2 Đ13 TT 103/2014", "Nếu tách được máy móc: máy móc 1% TNDN."),
    (5, "Xây dựng, lắp đặt KHÔNG bao thầu nguyên vật liệu, thiết bị", "5%", "2%", "Điểm a K2 Đ12 & Điểm c K2 Đ13 TT 103/2014", "Thuần nhân công, thi công xây lắp."),
    (6, "Sản xuất, vận tải quốc tế (hàng hải, hàng không), thương mại kèm DV", "3%", "2%", "Điểm b K2 Đ12 & Điểm c K2 Đ13 TT 103/2014", "Vận tải quốc tế chiều từ VN đi nước ngoài."),
    (7, "Kinh doanh thương mại, phân phối tại VN (Incoterms nhóm D: DDP/DAP/DPU)", "KCT / 0%", "1%", "K1 Đ12 & Điểm c K2 Đ13 TT 103/2014", "Đã nộp GTGT khâu NK không thu lần 2."),
    (8, "Chuyển nhượng quyền sở hữu trí tuệ, bản quyền (Royalty), phần mềm", "KCT", "10%", "K21 Đ4 TT 219/2013 & Điểm a K2 Đ13 TT 103/2014", "Hay bị quên 10% TNDN vì nhầm phần mềm được miễn hết."),
    (9, "Lãi tiền vay (Interest on loans) trả đối tác nước ngoài", "KCT", "5%", "Điểm a K8 Đ4 TT 219/2013 & Điểm a K2 Đ13 TT 103/2014", "Bắt buộc khấu trừ 5% TNDN khi chi trả lãi vay."),
    (10, "Chuyển nhượng chứng khoán", "KCT", "0,1%", "Điểm a K2 Đ13 TT 103/2014", "Trên tổng giá chuyển nhượng từng lần."),
    (11, "Dịch vụ tài chính phái sinh", "KCT", "2%", "Điểm a K2 Đ13 TT 103/2014", "Hợp đồng kỳ hạn, hoán đổi, quyền chọn..."),
]


def calc_fct_gross(gross_amount: float, vat_rate: float, cit_rate: float) -> Tuple[float, float, float, float, float]:
    """
    Tính thuế FCT theo hợp đồng GROSS (Điều 12 & 13 TT 103/2014):
      DT_GTGT = Gross
      Thue_GTGT = DT_GTGT * vat_rate
      DT_TNDN = DT_GTGT - Thue_GTGT
      Thue_TNDN = DT_TNDN * cit_rate
    Trả về: (dt_gtgt, thue_gtgt, dt_tndn, thue_tndn, tong_thue)
    """
    if gross_amount <= 0:
        return (0.0, 0.0, 0.0, 0.0, 0.0)
    dt_gtgt = gross_amount if vat_rate > 0 else 0.0
    thue_gtgt = round(dt_gtgt * vat_rate)
    dt_tndn = gross_amount - thue_gtgt
    thue_tndn = round(dt_tndn * cit_rate)
    return (round(dt_gtgt), float(thue_gtgt), round(dt_tndn), float(thue_tndn), float(thue_gtgt + thue_tndn))


def calc_fct_net(net_amount: float, vat_rate: float, cit_rate: float) -> Tuple[float, float, float, float, float]:
    """
    Quy đổi hợp đồng NET sang GROSS chuẩn Điều 12 & 13 TT 103/2014:
      DT_TNDN = Net / (1 - cit_rate)
      Thue_TNDN = DT_TNDN * cit_rate
      DT_GTGT = DT_TNDN / (1 - vat_rate)   (nếu vat_rate > 0)
      Thue_GTGT = DT_GTGT * vat_rate
    Trả về: (dt_gtgt, thue_gtgt, dt_tndn, thue_tndn, tong_thue)
    """
    if net_amount <= 0:
        return (0.0, 0.0, 0.0, 0.0, 0.0)
    dt_tndn = net_amount / (1.0 - cit_rate) if (0 < cit_rate < 1) else net_amount
    thue_tndn = round(dt_tndn * cit_rate)
    if 0 < vat_rate < 1:
        dt_gtgt = dt_tndn / (1.0 - vat_rate)
        thue_gtgt = round(dt_gtgt * vat_rate)
    else:
        dt_gtgt = 0.0
        thue_gtgt = 0
    return (round(dt_gtgt), float(thue_gtgt), round(dt_tndn), float(thue_tndn), float(thue_gtgt + thue_tndn))


def _kw_match(kw: str, txt: str) -> bool:
    """Khớp từ khóa an toàn: mã viết tắt ngắn (<=4 ký tự ASCII như cif, fob, ddp, aws, sap, epc) bắt buộc khớp nguyên từ."""
    if len(kw) <= 4 and kw.isascii() and kw.isalnum():
        return re.search(rf"\b{re.escape(kw)}\b", txt) is not None
    return kw in txt


_DOMESTIC_PARTNER_HINTS = (
    "công ty tnhh", "cong ty tnhh", "cty tnhh",
    "công ty cp", "cong ty cp", "công ty cổ phần", "cong ty co phan", "cty cp",
    "dntn", "doanh nghiệp tư nhân", "hộ kinh doanh", "ho kinh doanh",
    "nhà hàng", "nha hang", "khách sạn", "khach san", "siêu thị",
    "misa", "viettel", "vnpt", "fpt", "mobifone", "bkav", "vnpost",
)

_DOMESTIC_EXPENSE_HINTS = (
    "ăn uống", "an uong", "tiếp khách", "tiep khach", "cơm trưa", "nước uống",
    "đạo cụ", "dao cu", "props", "văn phòng phẩm", "in ấn", "photo",
    "tiền điện", "tiền nước", "cước điện thoại", "taxi", "xăng xe", "đổ xăng",
)

_FOREIGN_ENTITY_HINTS = (
    "pte. ltd", "pte ltd", "limited", "ltd", "inc.", "inc", "corp.", "corp",
    "gmbh", "llc", "co., ltd", "singapore", "ireland", "japan", "korea",
    "hong kong", "usa", "uk", "nước ngoài", "nuoc ngoai", "offshore",
    "asia pacific", "bytedance", "meta platforms", "google asia", "google ireland",
    "amazon web services", "microsoft regional", "oracle", "sap ", "adobe", "atlassian",
)

_GLOBAL_PLATFORMS_NO_DOMESTIC_NEEDED = (
    "google ads", "google asia", "google ireland", "facebook ads", "meta platforms",
    "meta ireland", "tiktok ads", "tiktok pte", "aws", "amazon web services",
    "azure", "cloudflare", "openai", "chatgpt", "zoom", "canva", "slack",
    "salesforce", "github", "dropbox", "oracle", "sap", "adobe", "autodesk", "atlassian",
)


def classify_fct_transaction(
    description: str,
    partner: str = "",
    debit_acc: str = "",
    credit_acc: str = "",
    currency: str = "",
) -> Optional[FctCategoryRule]:
    """
    Phân loại 1 dòng bút toán sổ kế toán theo Ma trận rủi ro FCT (TT 103/2014).
    Tự động loại trừ các chi phí / nhà cung cấp nội địa Việt Nam (ăn uống, tiếp khách, Cty TNHH/CP VN...)
    để tránh báo giả (false positive).
    """
    desc_l = (description or "").lower()
    part_l = (partner or "").lower()
    txt = f"{desc_l} {part_l}"
    accs = f"{debit_acc} {credit_acc}".strip()
    curr = (currency or "").strip().upper()

    is_foreign_currency = (curr not in ("", "VND", "VNĐ")) or ("1122" in accs)
    has_foreign_entity = any(_kw_match(w, txt) for w in _FOREIGN_ENTITY_HINTS)
    has_global_platform = any(_kw_match(w, txt) for w in _GLOBAL_PLATFORMS_NO_DOMESTIC_NEEDED)
    is_domestic_partner = (
        any(w in part_l for w in _DOMESTIC_PARTNER_HINTS)
        or (not part_l and any(w in desc_l for w in _DOMESTIC_PARTNER_HINTS))
    ) and not has_foreign_entity
    is_domestic_expense = any(w in desc_l for w in _DOMESTIC_EXPENSE_HINTS) and not has_foreign_entity and not is_foreign_currency

    # Loại ngay chi phí tiêu dùng/sản xuất nội địa (ăn uống, đạo cụ, tiếp khách...) hoặc NCC Việt Nam (Cty TNHH/CP VN)
    if is_domestic_expense:
        return None
    if is_domestic_partner and not is_foreign_currency:
        return None

    # 1. Kiểm tra miễn trừ Incoterms E/F/C trước (trừ khi kèm từ khóa lắp đặt/dịch vụ tại VN)
    exempt_rule = FCT_RULES[0]
    has_service_addon = any(_kw_match(k, txt) for k in ("lắp đặt", "lap dat", "installation", "bảo hành", "warranty", "chạy thử", "training", "dịch vụ"))
    if any(_kw_match(k, txt) for k in exempt_rule.keywords) and not has_service_addon:
        return exempt_rule

    # 2. Quét lần lượt các nhóm rủi ro đặc thù
    for rule in FCT_RULES[1:]:
        if any(_kw_match(k, txt) for k in rule.keywords):
            # Các nhóm có từ khóa tiếng Việt chung chung (dịch vụ, tư vấn, phần mềm, lãi vay, xây dựng...)
            # BẮT BUỘC phải có thêm yếu tố nước ngoài (ngoại tệ / TK 1122 / đối tác NN / nền tảng toàn cầu)
            if rule.code in ("INTEREST", "SERVICES_EXPERT", "CONSTRUCTION_EPC", "TRANSPORT_INTL", "ROYALTY_SOFTWARE", "HOTEL_CASINO", "DERIVATIVES"):
                if not (is_foreign_currency or has_foreign_entity or has_global_platform):
                    continue
            return rule

    # 3. Nếu thanh toán bằng ngoại tệ (TK 1122 hoặc cột loại tiền != VND) hoặc tên đối tác nước ngoài
    if is_foreign_currency or (has_foreign_entity and any(a in accs for a in ("331", "635", "641", "642", "627", "242", "211", "213"))):
        return DEFAULT_FOREIGN_RULE

    return None
