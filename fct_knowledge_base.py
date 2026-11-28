# -*- coding: utf-8 -*-
"""
Kho kiến thức pháp luật & nghiệp vụ thanh tra Thuế Nhà Thầu Nước Ngoài (FCT) toàn diện (1998 – 2026)
tích hợp trực tiếp trong phần mềm FCT Audit Pro (Tab Sổ tay Kiến thức & Tra cứu nhanh).
"""

from __future__ import annotations

from typing import List, Tuple


# Danh sách 8 chuyên đề kiến thức FCT chuẩn hóa: (id, tiêu_đề, nội_dung)
FCT_KNOWLEDGE_CHAPTERS: List[Tuple[str, str, str]] = [
    (
        "1_phap_ly",
        "1. Hệ thống Văn bản Pháp luật FCT qua các thời kỳ (1998 – 2026)",
        """HỆ THỐNG VĂN BẢN PHÁP LUẬT THUẾ NHÀ THẦU NƯỚC NGOÀI (FCT) QUA CÁC THỜI KỲ

1. Trước 2005: TT 169/1998/TT-BTC, TT 85-TC/TCT, TT 37-TC/TCT
   - Hình thành cơ chế thu 2 sắc thuế GTGT & TNDN đối với nhà thầu nước ngoài.

2. Giai đoạn 2005 – 2008: TT 05/2005/TT-BTC (hiệu lực 01/02/2005 – 31/12/2008)
   - Định hình 3 phương pháp nộp thuế FCT: Khấu trừ, Trực tiếp, Hỗn hợp.

3. Giai đoạn 2009 – 2012: TT 134/2008/TT-BTC, TT 197/2009/TT-BTC, Luật QLT 78/2006, TT 28/2011
   - Đồng bộ theo Luật Thuế GTGT 2008 và Luật Thuế TNDN 2008.

4. Giai đoạn 2012 – 09/2014: TT 60/2012/TT-BTC (27/05/2012 – 30/09/2014), TT 156/2013/TT-BTC
   - Bổ sung quy định phân bổ doanh thu hợp đồng EPC, máy móc kèm lắp đặt.

5. Giai đoạn 01/10/2014 – 2024:
   - Nội dung & thuế suất: THÔNG TƯ 103/2014/TT-BTC (xương sống suốt 10 năm).
   - Quản lý & mẫu biểu:
     * Trước 2022: TT 156/2013/TT-BTC — Mẫu 01/NTNN gồm 13 cột; quyết toán 02/NTNN khi kết thúc hợp đồng.
     * Từ 01/01/2022: Luật QLT 38/2019/QH14, NĐ 126/2020/NĐ-CP, TT 80/2021/TT-BTC — Mẫu 01/NTNN gồm 15 cột
       (bổ sung cột 1a MST NTNN & 1b Mã hợp đồng); vận hành Cổng TTĐT cho Nhà cung cấp nước ngoài (01/NCCNN).
     * Xử phạt VPHC: Nghị định 125/2020/NĐ-CP (phạt khai sai 20%, trốn thuế 1–3 lần).

6. ĐIỂM MỚI GIAI ĐOẠN 2025 – 2026 (BƯỚC NGOẶT LỚN):
   - Tách quy định thuế nhà thầu về đúng từng sắc thuế chuyên biệt (không gộp chung ở TT 103/2014):
     * Luật Thuế GTGT số 48/2024/QH15 (hiệu lực 01/07/2025) & TT 69/2025/TT-BTC:
       + Tăng thuế suất GTGT đối với dịch vụ số / TMĐT xuyên biên giới do NCCNN cung cấp lên 10% (từ 01/07/2025).
       + Siết chặt trách nhiệm khấu trừ, nộp thay của sàn giao dịch TMĐT & nền tảng số.
     * Luật số 56/2024/QH15 (sửa đổi Luật QLT): hoàn thiện cơ chế quản lý dòng tiền & NCCNN trên Cổng Etaxvn.
     * Luật Thuế TNDN mới, NĐ 320/2025/NĐ-CP & TT 20/2026/TT-BTC:
       + BÃI BỎ "Phương pháp hỗn hợp" đối với hợp đồng ký từ đầu năm 2026 (chỉ còn phương pháp Kê khai và Trực tiếp).
       + Miễn thuế TNDN cho DN nước ngoài bán nguyên liệu, vật tư, linh kiện tại kho ngoại quan / khu phi thuế quan
         phục vụ sản xuất, gia công hàng xuất khẩu.
""",
    ),
    (
        "2_doi_tuong_mien",
        "2. Đối tượng chịu thuế & Các trường hợp MIỄN / KHÔNG chịu thuế FCT",
        """ĐỐI TƯỢNG CHỊU THUẾ & CÁC TRƯỜNG HỢP MIỄN THUẾ FCT (ĐIỀU 1 & ĐIỀU 2 TT 103/2014/TT-BTC)

A. ĐỐI TƯỢNG CHỊU THUẾ NHÀ THẦU (Điều 1 TT 103/2014):
1. Tổ chức, cá nhân nước ngoài kinh doanh có cơ sở thường trú hoặc không có cơ sở thường trú tại VN có phát sinh
   thu nhập tại VN trên cơ sở hợp đồng, thỏa thuận, cam kết với tổ chức, cá nhân VN.
2. Cung cấp hàng hóa tại VN theo hình thức xuất nhập khẩu tại chỗ, hoặc phân phối hàng hóa tại VN, hoặc giao hàng
   theo điều kiện Incoterms nhóm D (DDP, DAP, DPU) mà người bán chịu rủi ro đến tận lãnh thổ VN.
3. Thực hiện một phần hoặc toàn bộ hoạt động phân phối hàng hóa, cung cấp dịch vụ tại VN mà tổ chức nước ngoài vẫn
   là chủ sở hữu hàng hóa hoặc chịu trách nhiệm về chi phí phân phối, quảng cáo, tiếp thị, chất lượng dịch vụ.
4. Cung cấp dịch vụ trực tuyến, quảng cáo số, nền tảng số, bản quyền phần mềm, lãi tiền vay cho tổ chức/cá nhân VN.

B. CÁC TRƯỜNG HỢP KHÔNG ÁP DỤNG / MIỄN THUẾ NHÀ THẦU (Điều 2 TT 103/2014):
1. Giao hàng tại cửa khẩu nước ngoài hoặc cửa khẩu VN theo Incoterms nhóm E, F, C (EXW, FCA, FAS, FOB, CFR, CIF,
   CPT, CIP) mà người bán KHÔNG chịu rủi ro vào sâu nội địa VN và KHÔNG kèm dịch vụ lắp đặt, chạy thử, bảo hành tại VN.
   -> LƯU Ý: Nếu hợp đồng FOB/CIF nhưng có điều khoản bảo hành bắt buộc tại VN hoặc kèm lắp đặt/đào tạo tại VN thì
      VẪN CHỊU THUẾ FCT!
2. Dịch vụ được THỰC HIỆN và TIÊU DÙNG HOÀN TOÀN NGOÀI VIỆT NAM:
   - Sửa chữa phương tiện vận tải, máy móc, thiết bị ở nước ngoài.
   - Quảng cáo, tiếp thị thuần túy ở nước ngoài (trừ quảng cáo trên internet/mạng xã hội tiếp cận người dùng tại VN).
   - Xúc tiến đầu tư và thương mại, môi giới bán hàng hóa/cung cấp dịch vụ ra nước ngoài.
   - Đào tạo trực tiếp ở nước ngoài (không bao gồm đào tạo trực tuyến).
3. Sử dụng kho ngoại quan, cảng nội địa (ICD) làm kho hàng hóa bổ trợ vận tải quốc tế, quá cảnh, chuyển khẩu, lưu trữ
   để gia công hoặc xuất khẩu tiếp.
4. Chia cước dịch vụ viễn thông quốc tế, dịch vụ cho thuê đường truyền dẫn vệ tinh/băng tần nước ngoài.
""",
    ),
    (
        "3_phuong_phap",
        "3. Ba Phương pháp nộp thuế FCT (Khấu trừ, Trực tiếp, Hỗn hợp)",
        """PHƯƠNG PHÁP NỘP THUẾ NHÀ THẦU NƯỚC NGOÀI (MỤC 1, 2, 3 CHƯƠNG II TT 103/2014)

1. PHƯƠNG PHÁP KÊ KHAI (Khấu trừ GTGT + Kê khai TNDN theo doanh thu - chi phí):
   - Điều kiện (phải đáp ứng đủ cả 3):
     (a) Có cơ sở thường trú tại VN hoặc là đối tượng cư trú tại VN;
     (b) Thời hạn kinh doanh tại VN theo hợp đồng nhà thầu từ 183 ngày trở lên;
     (c) Áp dụng chế độ kế toán Việt Nam và đã đăng ký thuế, được cấp MST.
   - Thực hiện: Nhà thầu tự kê khai, nộp thuế GTGT (khấu trừ) và TNDN (như DN Việt Nam).

2. PHƯƠNG PHÁP TRỰC TIẾP (Tỷ lệ % trên doanh thu — PHỔ BIẾN NHẤT):
   - Áp dụng khi nhà thầu nước ngoài không đáp ứng 1 trong 3 điều kiện của Phương pháp kê khai.
   - Bên Việt Nam có trách nhiệm KHẤU TRỪ, KÊ KHAI VÀ NỘP THAY thuế GTGT và thuế TNDN (tờ khai 01/NTNN) trước
     khi thanh toán tiền cho nhà thầu nước ngoài.
   - Thuế GTGT nhà thầu đã nộp thay được bên VN kê khai khấu trừ thuế GTGT đầu vào nếu phục vụ SXKD chịu thuế GTGT.

3. PHƯƠNG PHÁP HỖN HỢP (GTGT theo khấu trừ + TNDN theo tỷ lệ %):
   - Áp dụng trước 2026 nếu đáp ứng điều kiện (a), (b) và tổ chức hạch toán kế toán theo hướng dẫn của Bộ Tài chính.
   - LƯU Ý QUAN TRỌNG TỪ 2026: Theo quy định mới (NĐ 320/2025 & Luật TNDN mới), PHƯƠNG PHÁP HỖN HỢP CHÍNH THỨC
     BỊ BÃI BỎ cho các hợp đồng ký mới từ năm 2026 (chỉ còn Phương pháp Kê khai và Phương pháp Trực tiếp).
""",
    ),
    (
        "4_ty_le_thue",
        "4. Bảng Ma trận Tỷ lệ % GTGT & TNDN chuẩn theo 11 ngành nghề",
        """BẢNG MA TRẬN TỶ LỆ % THUẾ NHÀ THẦU THEO PHƯƠNG PHÁP TRỰC TIẾP (ĐIỀU 12 & 13 TT 103/2014)

STT | Ngành nghề / Tính chất giao dịch                                      | % GTGT | % TNDN
----+-----------------------------------------------------------------------+--------+--------
 1  | Dịch vụ tổng quát, tư vấn, chuyên gia, thuê máy móc, bảo hiểm,        |   5%   |   5%
    | quảng cáo trực tuyến, thuê Cloud/Server/SaaS (AWS, Azure, Zoom...)    | (*10%) |
 2  | Dịch vụ nhà hàng, khách sạn, quản lý casino                           |   5%   |  10%
 3  | Cho thuê giàn khoan, tàu bay, tàu biển không kèm người lái            |  KCT   |   5%
 4  | Xây dựng, lắp đặt CÓ bao thầu nguyên vật liệu, máy móc thiết bị (EPC) |   3%   |   2%
 5  | Xây dựng, lắp đặt KHÔNG bao thầu nguyên vật liệu, máy móc thiết bị    |   5%   |   2%
 6  | Sản xuất, vận tải quốc tế (hàng hải, hàng không), thương mại kèm DV   |   3%   |   2%
 7  | Kinh doanh thương mại, phân phối tại VN (Incoterms nhóm D: DDP/DAP)   | KCT/0% |   1%
 8  | Bản quyền (Royalty), sở hữu trí tuệ, license phần mềm, nhượng quyền   |  KCT   |  10%
 9  | Lãi tiền vay (Interest on loans) trả cho tổ chức/cá nhân nước ngoài   |  KCT   |   5%
10  | Chuyển nhượng chứng khoán                                             |  KCT   |  0,1%
11  | Dịch vụ tài chính phái sinh (hoán đổi, kỳ hạn, quyền chọn...)         |  KCT   |   2%

LƯU Ý ĐẶC BIỆT KHI ÁP TỶ LỆ:
- (*10%): Từ 01/07/2025 (Luật Thuế GTGT 48/2024/QH15), dịch vụ số / TMĐT xuyên biên giới do NCCNN cung cấp áp thuế
  suất GTGT 10% (thay vì 5% trước đây).
- Hợp đồng trọn gói (Lump sum) gồm nhiều hoạt động mà KHÔNG TÁCH RIÊNG được giá trị từng phần -> áp dụng tỷ lệ
  thuế CAO NHẤT của ngành nghề có trong hợp đồng (Khoản 2 Điều 12 & Khoản 2 Điều 13 TT 103/2014).
- Phần mềm/bản quyền: thuộc diện Không chịu thuế GTGT (Khoản 21 Điều 4 TT 219/2013) nhưng BẮT BUỘC chịu 10% TNDN!
""",
    ),
    (
        "5_cong_thuc_net_gross",
        "5. Công thức tính thuế GROSS & Quy đổi NET -> GROSS (kèm ví dụ)",
        """CÔNG THỨC TÍNH THUẾ FCT CHUẨN (ĐIỀU 12 & ĐIỀU 13 THÔNG TƯ 103/2014/TT-BTC)

================================================================================
TRƯỜNG HỢP 1: HỢP ĐỒNG GROSS (Giá hợp đồng ĐÃ BAO GỒM thuế FCT — nhà thầu chịu thuế)
================================================================================
  Bước 1: Doanh thu tính thuế GTGT = Giá trị hợp đồng (Gross)
  Bước 2: Thuế GTGT phải nộp       = DT tính thuế GTGT × % GTGT
  Bước 3: Doanh thu tính thuế TNDN = Giá trị hợp đồng (Gross) − Thuế GTGT phải nộp
  Bước 4: Thuế TNDN phải nộp       = DT tính thuế TNDN × % TNDN

  Ví dụ (Gross 100.000.000 đ, Dịch vụ 5% GTGT + 5% TNDN):
   - Thuế GTGT = 100.000.000 × 5% = 5.000.000 đ
   - DT tính TNDN = 100.000.000 − 5.000.000 = 95.000.000 đ
   - Thuế TNDN = 95.000.000 × 5% = 4.750.000 đ
   - Tổng thuế FCT = 9.750.000 đ (nhà thầu thực nhận 90.250.000 đ).

================================================================================
TRƯỜNG HỢP 2: HỢP ĐỒNG NET (Giá nhà thầu thực nhận — bên VN chịu thuế thay -> PHẢI GROSS-UP!)
================================================================================
  Bước 1: Doanh thu tính thuế TNDN = Giá trị Net / (1 − % TNDN)
  Bước 2: Thuế TNDN phải nộp       = DT tính thuế TNDN × % TNDN
  Bước 3: Doanh thu tính thuế GTGT = DT tính thuế TNDN / (1 − % GTGT)   [nếu chịu GTGT]
  Bước 4: Thuế GTGT phải nộp       = DT tính thuế GTGT × % GTGT

  Ví dụ 1 (Net 100.000.000 đ, Dịch vụ 5% GTGT + 5% TNDN):
   - DT tính TNDN = 100.000.000 / 0,95 = 105.263.158 đ  -> Thuế TNDN = 5.263.158 đ
   - DT tính GTGT = 105.263.158 / 0,95 = 110.803.324 đ  -> Thuế GTGT = 5.540.166 đ
   - Tổng thuế FCT = 10.803.324 đ (bên VN chịu; thuế TNDN nộp thay được tính vào chi phí được trừ nếu hợp đồng ghi NET!).

  Ví dụ 2 (Net 90.000.000 đ, Bản quyền phần mềm 0% GTGT + 10% TNDN):
   - DT tính TNDN = 90.000.000 / 0,90 = 100.000.000 đ   -> Thuế TNDN = 10.000.000 đ (GTGT = 0).

  Ví dụ 3 (Net 95.000.000 đ, Lãi tiền vay nước ngoài 0% GTGT + 5% TNDN):
   - DT tính TNDN = 95.000.000 / 0,95 = 100.000.000 đ   -> Thuế TNDN = 5.000.000 đ (GTGT = 0).
""",
    ),
    (
        "6_ke_khai_nccnn",
        "6. Kê khai 01/NTNN, Thời hạn nộp & Cổng Nhà cung cấp nước ngoài (NCCNN)",
        """KÊ KHAI, QUYẾT TOÁN THUẾ NHÀ THẦU & CỔNG NCCNN (NĐ 126/2020 & TT 80/2021)

1. Thời điểm phát sinh nghĩa vụ & Thời hạn nộp tờ khai 01/NTNN (Điều 44 Luật QLT 38/2019):
   - Khai theo TỪNG LẦN PHÁT SINH (mặc định): chậm nhất là NGÀY THỨ 10 kể từ ngày phát sinh nghĩa vụ thuế
     (tức ngày thanh toán tiền cho nhà thầu nước ngoài).
   - Khai theo THÁNG (nếu phát sinh nhiều lần thanh toán trong tháng và đăng ký khai tháng): chậm nhất là
     NGÀY 20 của tháng tiếp theo tháng phát sinh nghĩa vụ thuế.
   - Quyết toán thuế nhà thầu (02/NTNN): chậm nhất là ngày thứ 45 kể từ ngày kết thúc hợp đồng nhà thầu
     (chỉ áp dụng cho trường hợp khai theo phương pháp tỷ lệ % cần quyết toán tổng hợp hoặc hợp đồng EPC kéo dài).

2. Mẫu biểu 01/NTNN qua 2 giai đoạn:
   - Trước 2022 (TT 156/2013): 13 cột (1)..(13).
   - Từ 2022 đến nay (TT 80/2021): 15 cột (1a) MST NTNN, (1b) Mã hợp đồng, (2)..(14).

3. Cổng thông tin điện tử dành cho Nhà cung cấp nước ngoài (Etaxvn — Điều 76–81 TT 80/2021 & Luật 56/2024):
   - Nếu NCCNN (Google, Meta/Facebook, TikTok, Microsoft, Apple, Netflix...) ĐÃ ĐĂNG KÝ THUẾ trên Cổng NCCNN:
     NCCNN trực tiếp kê khai, nộp thuế tại VN -> Doanh nghiệp VN KHÔNG phải khấu trừ, nộp thay FCT nữa
     (nhưng phải kiểm tra đúng tên pháp nhân/MST đã đăng ký trên danh sách công khai của Tổng cục Thuế!).
   - Nếu NCCNN CHƯA ĐĂNG KÝ trên Cổng NCCNN (hoặc giao dịch ký với pháp nhân chi nhánh khác chưa đăng ký):
     Doanh nghiệp VN VẪN PHẢI khấu trừ, kê khai 01/NTNN và nộp thay đầy đủ.
""",
    ),
    (
        "7_hiep_dinh_dta",
        "7. Miễn giảm theo Hiệp định Tránh đánh thuế hai lần (DTA)",
        """NGUYÊN TẮC ÁP DỤNG HIỆP ĐỊNH TRÁNH ĐÁNH THUẾ HAI LẦN (DTA) — ĐIỀU 62 TT 80/2021/TT-BTC

1. NGUYÊN TẮC CỐT LÕI: Hiệp định DTA KHÔNG ĐƯỢC ÁP DỤNG TỰ ĐỘNG!
   - Doanh nghiệp tuyệt đối không được tự ý bỏ qua không khấu trừ thuế TNDN chỉ vì nhà thầu đến từ nước đã ký
     Hiệp định với VN (Singapore, Nhật Bản, Hàn Quốc, Mỹ, EU...).
   - Lưu ý: Hiệp định DTA CHỈ miễn/giảm THUẾ TNDN (thuế thu nhập), KHÔNG miễn thuế GTGT nhà thầu!

2. Hồ sơ thông báo thuộc diện miễn, giảm thuế theo Hiệp định (mẫu 01/HTQT — TT 80/2021):
   - Văn bản đề nghị miễn, giảm thuế theo Hiệp định (mẫu 01/HTQT).
   - Bản gốc (hoặc bản sao chứng thực) GIẤY CHỨNG NHẬN CƯ TRÚ (Certificate of Residence — COR) do cơ quan thuế
     nước ngoài cấp cho năm tính thuế (hoặc năm liền kề trước), ĐÃ ĐƯỢC HỢP PHÁP HÓA LÃNH SỰ.
   - Bản sao hợp đồng kinh tế, hợp đồng cung cấp dịch vụ, hợp đồng vay vốn... có xác nhận của người nộp thuế.
   - Giấy ủy quyền (nếu bên VN đại diện nộp hồ sơ).

3. Thời hạn nộp hồ sơ thông báo miễn giảm DTA:
   - Nộp cùng tờ khai thuế lần đầu tiên phát sinh nghĩa vụ (hoặc chậm nhất 15 ngày trước thời hạn khai thuế).
   - Nếu thiếu hồ sơ thông báo / thiếu Giấy chứng nhận cư trú hợp pháp hóa lãnh sự -> Cơ quan thuế BÁC MIỄN GIẢM,
     truy thu 100% thuế TNDN nhà thầu + phạt 20% + chậm nộp 0,03%/ngày!
""",
    ),
    (
        "8_rui_ro_che_tai",
        "8. Ma trận Rủi ro Thanh tra theo TK Kế toán & Chế tài Xử phạt",
        """MA TRẬN RỦI RO THANH TRA THUẾ NHÀ THẦU & CHẾ TÀI XỬ PHẠT

A. CÁC TÀI KHOẢN KẾ TOÁN NHẠY CẢM BẮT BUỘC PHẢI RÀ SOÁT:
- TK 635 / 3388 / 331: Lãi tiền vay nước ngoài (Foreign loan interest -> 5% TNDN).
- TK 642 / 641 / 242 / 213: Bản quyền, license phần mềm, phí nhượng quyền thương hiệu (10% TNDN — hay bỏ sót nhất!).
- TK 641 / 642 / 1122 / 141: Quảng cáo Google Ads, Facebook/Meta Ads, TikTok (đặc biệt thanh toán bằng thẻ tín dụng
  cá nhân rồi hoàn ứng cho nhân viên -> vừa bỏ sót FCT, vừa không có hóa đơn hợp lệ bị loại chi phí TNDN!).
- TK 642 / 627 / 242: Thuê Cloud, Server, SaaS (AWS, Azure, Cloudflare, Zoom, Canva, ChatGPT, Slack...).
- TK 642 / 627 / 331: Phí quản lý tập đoàn (Management fee), phí chuyên gia/tư vấn kỹ thuật nước ngoài (5% + 5%).
- TK 211 / 241 / 331: Mua máy móc thiết bị có kèm dịch vụ lắp đặt, chạy thử, đào tạo, bảo hành tại VN (hợp đồng EPC).
- TK 156 / 152 / 331: Nhập khẩu hàng hóa điều kiện Incoterms nhóm D (DDP, DAP, DPU -> 1% TNDN thương mại).

B. CHẾ TÀI XỬ PHẠT VI PHẠM HÀNH CHÍNH VỀ THUẾ NHÀ THẦU:
1. Phạt khai sai dẫn đến thiếu số thuế phải nộp (Điều 16 Nghị định 125/2020/NĐ-CP):
   -> Phạt 20% trên số tiền thuế khai thiếu.
2. Hành vi trốn thuế (không nộp hồ sơ khai thuế quá 90 ngày, cố tình không khấu trừ/kê khai — Điều 17 NĐ 125/2020):
   -> Phạt từ 1 đến 3 lần số tiền thuế trốn.
3. Tiền chậm nộp thuế (Điều 59 Luật Quản lý thuế số 38/2019/QH14):
   -> Tính bằng 0,03%/ngày tính trên số tiền thuế chậm nộp kể từ ngày tiếp theo ngày hết hạn nộp.
4. Hệ quả về Thuế TNDN của doanh nghiệp Việt Nam:
   -> Rủi ro bị LOẠI TOÀN BỘ chi phí mua dịch vụ/bản quyền nước ngoài khi tính thuế TNDN (20%) nếu không có đầy đủ
      chứng từ khấu trừ, nộp thuế nhà thầu và hóa đơn/chứng từ thanh toán không dùng tiền mặt hợp lệ!
""",
    ),
]


def search_fct_knowledge(keyword: str) -> List[Tuple[str, str, str]]:
    """Tìm kiếm nhanh các chuyên đề kiến thức FCT theo từ khóa (không phân biệt hoa thường)."""
    q = (keyword or "").strip().lower()
    if not q:
        return list(FCT_KNOWLEDGE_CHAPTERS)
    return [
        ch for ch in FCT_KNOWLEDGE_CHAPTERS
        if q in ch[1].lower() or q in ch[2].lower()
    ]
