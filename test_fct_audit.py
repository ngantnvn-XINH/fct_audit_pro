# -*- coding: utf-8 -*-
"""Bộ unit test kiểm chứng toàn diện cho FCT Audit Pro (v1.0) — 100% dữ liệu giả lập ẩn danh."""

from __future__ import annotations

import datetime
import os
import tempfile
import unittest

import openpyxl

from fct_excel_exporter import export_fct_audit_excel
from fct_ledger_scanner import scan_fct_ledgers
from fct_reconciler import reconcile_fct_ledger_vs_declarations
from fct_rules import calc_fct_gross, calc_fct_net, classify_fct_transaction
from fct_xml_parser import load_ntnn_xml_declarations


class TestFctAuditPro(unittest.TestCase):
    def test_01_net_and_gross_formulas_tt103(self) -> None:
        """Kiểm thử công thức quy đổi NET->GROSS và GROSS chuẩn Điều 12, 13 TT 103/2014."""
        # Ví dụ chuẩn TT103: NET 100,000,000 dịch vụ 5% GTGT + 5% TNDN
        dt_g, th_g, dt_t, th_t, tot = calc_fct_net(100_000_000, 0.05, 0.05)
        self.assertEqual(dt_t, 105_263_158)
        self.assertEqual(th_t, 5_263_158)
        self.assertEqual(dt_g, 110_803_324)
        self.assertEqual(th_g, 5_540_166)
        self.assertEqual(tot, 10_803_324)

        # GROSS 100,000,000 dịch vụ 5% GTGT + 5% TNDN
        dt_g2, th_g2, dt_t2, th_t2, tot2 = calc_fct_gross(100_000_000, 0.05, 0.05)
        self.assertEqual(dt_g2, 100_000_000)
        self.assertEqual(th_g2, 5_000_000)
        self.assertEqual(dt_t2, 95_000_000)
        self.assertEqual(th_t2, 4_750_000)
        self.assertEqual(tot2, 9_750_000)

        # Bản quyền phần mềm (0% GTGT, 10% TNDN) NET 90,000,000 -> DT TNDN = 100,000,000, TNDN = 10,000,000
        _, th_g3, dt_t3, th_t3, tot3 = calc_fct_net(90_000_000, 0.0, 0.10)
        self.assertEqual(th_g3, 0)
        self.assertEqual(dt_t3, 100_000_000)
        self.assertEqual(th_t3, 10_000_000)
        self.assertEqual(tot3, 10_000_000)

    def test_02_classify_fct_ledger_rules(self) -> None:
        """Kiểm thử nhận diện tự động 5 nhóm điển hình: Lãi vay NN, Bản quyền, Google Ads, Incoterms DDP, Incoterms FOB miễn."""
        r_int = classify_fct_transaction("Trả lãi vay nước ngoài USD", "Parent Pte Ltd", "635", "1122", "USD")
        self.assertIsNotNone(r_int)
        self.assertEqual((r_int.vat_rate, r_int.cit_rate), (0.0, 0.05))

        r_roy = classify_fct_transaction("Mua license phần mềm ERP", "Vendor Corp", "642", "331", "USD")
        self.assertIsNotNone(r_roy)
        self.assertEqual((r_roy.vat_rate, r_roy.cit_rate), (0.0, 0.10))

        r_ads = classify_fct_transaction("Thanh toán phí quảng cáo Google Ads", "Google Asia", "641", "1122", "VND")
        self.assertIsNotNone(r_ads)
        self.assertEqual((r_ads.vat_rate, r_ads.cit_rate), (0.05, 0.05))

        r_ddp = classify_fct_transaction("Nhập khẩu hàng hóa điều kiện DDP giao tại kho", "Supplier JP", "156", "331", "USD")
        self.assertIsNotNone(r_ddp)
        self.assertEqual((r_ddp.vat_rate, r_ddp.cit_rate), (0.0, 0.01))

        r_fob = classify_fct_transaction("Nhập khẩu hàng hóa FOB Shanghai", "Exporter CN", "156", "331", "USD")
        self.assertIsNotNone(r_fob)
        self.assertTrue(r_fob.is_exempt)

    def test_03_end_to_end_reconcile_and_excel_export(self) -> None:
        """Kiểm thử toàn trình: đọc XML 01/NTNN + quét Sổ kế toán + phân loại Nhóm A/B/C/D + xuất Excel 5 sheets."""
        xml_ntnn = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu>
  <HSoKhaiThue>
    <TTinChung>
      <TTinTKhaiThue>
        <TKhaiThue>
          <maTKhai>01/NTNN</maTKhai>
          <tenTKhai>Tờ khai thuế nhà thầu nước ngoài</tenTKhai>
          <moTaBMau>(Ban hành kèm theo Thông tư số 103/2014/TT-BTC)</moTaBMau>
          <soLan>0</soLan>
          <ngayLapTKhai>2024-06-20</ngayLapTKhai>
          <KyKKhaiThue>
            <kieuKy>D</kieuKy>
            <kyKKhai>15/06/2024</kyKKhai>
            <kyKKhaiTuNgay>2024-06-15</kyKKhaiTuNgay>
            <kyKKhaiDenNgay>2024-06-15</kyKKhaiDenNgay>
          </KyKKhaiThue>
        </TKhaiThue>
        <NNT>
          <mst>0100000088</mst>
          <tenNNT>Cong ty Test FCT</tenNNT>
        </NNT>
      </TTinTKhaiThue>
    </TTinChung>
    <CTieuTKhaiChinh>
      <CTietTKhaiChinh>
        <ct1>Consulting Service - Expert Asia Ltd</ct1>
        <ct2>9900000001</ct2>
        <ct3>HD-CONSULT-2024</ct3>
        <ct4>100000000</ct4>
        <ct5>2024-06-15</ct5>
        <ct6>110803324</ct6>
        <ct7>5</ct7>
        <ct8>5540166</ct8>
        <ct9>105263158</ct9>
        <ct10>5</ct10>
        <ct11>0</ct11>
        <ct12>5263158</ct12>
        <ct13>10803324</ct13>
      </CTietTKhaiChinh>
    </CTieuTKhaiChinh>
  </HSoKhaiThue>
</HSoThueDTu>"""

        with tempfile.TemporaryDirectory() as tmpdir:
            xml_p = os.path.join(tmpdir, "ntnn_2024_06.xml")
            with open(xml_p, "w", encoding="utf-8") as f:
                f.write(xml_ntnn)

            led_p = os.path.join(tmpdir, "SoChiTiet_2024.xlsx")
            wb_l = openpyxl.Workbook()
            ws_l = wb_l.active
            ws_l.append(["Ngày CT", "Số CT", "TK Nợ", "TK Có", "Đối tượng", "Diễn giải", "Loại tiền", "Số tiền"])
            # 1. Nhóm A: Khớp với tờ khai 01/NTNN 100tr Consulting
            ws_l.append(["15/06/2024", "UNC01", "6427", "1122", "Expert Asia Ltd", "Thanh toán phí Consulting HD-CONSULT-2024", "USD", 100_000_000])
            # 2. Nhóm B: Miễn thuế FOB
            ws_l.append(["20/06/2024", "UNC02", "156", "331", "Factory CN", "Nhập khẩu hàng hóa FOB Shanghai", "USD", 500_000_000])
            # 3. Nhóm C: Bỏ sót chưa kê khai Google Ads 50tr!
            ws_l.append(["25/06/2024", "UNC03", "6417", "1122", "Google Asia Pacific", "Thanh toán phí quảng cáo Google Ads tháng 6", "VND", 50_000_000])
            # 4. Nhóm C: Bỏ sót bản quyền phần mềm 90tr (10% TNDN)!
            ws_l.append(["28/06/2024", "UNC04", "6427", "331", "Oracle Corp", "Mua bản quyền software license 2024", "USD", 90_000_000])
            wb_l.save(led_p)

            _, decl_items, dup_c = load_ntnn_xml_declarations([xml_p])
            self.assertEqual(len(decl_items), 1)
            self.assertEqual(dup_c, 0)
            self.assertFalse(decl_items[0].is_issue)

            led_entries = scan_fct_ledgers([led_p])
            self.assertEqual(len(led_entries), 4)

            rec_rows, summary = reconcile_fct_ledger_vs_declarations(
                led_entries, decl_items, default_contract_mode="NET", cutoff_date=datetime.date(2024, 12, 31)
            )
            self.assertEqual(summary["counts"]["A"], 1)
            self.assertEqual(summary["counts"]["B"], 1)
            self.assertEqual(summary["counts"]["C"], 2)
            self.assertGreater(summary["tot_c_tax"], 15_000_000)

            out_x = os.path.join(tmpdir, "BaoCao_FCT.xlsx")
            export_fct_audit_excel(out_x, decl_items, rec_rows, summary, dup_decl_count=dup_c)
            wb_out = openpyxl.load_workbook(out_x, data_only=False)
            for s in ("TongHop_KiemTra_FCT", "KiemTra_ToKhai_01NTNN", "CanhBao_BoSot_SoKeToan", "DoiChieu_So_vs_ToKhai", "Bang_TyLe_TT103"):
                self.assertIn(s, wb_out.sheetnames)
            # Kiểm tra công thức động trên CanhBao_BoSot_SoKeToan
            ws_cb = wb_out["CanhBao_BoSot_SoKeToan"]
            self.assertIn('IF(K4<>"C"', str(ws_cb["O4"].value))
            self.assertEqual(ws_cb["Q4"].value, "=O4+P4")
            self.assertEqual(ws_cb["R4"].value, "=ROUND(Q4*0.2,0)")

    def test_04_knowledge_base_chapters_and_search(self) -> None:
        """Kiểm thử Kho kiến thức pháp luật FCT tích hợp (8 chuyên đề 1998-2026 & tìm kiếm nhanh)."""
        from fct_knowledge_base import FCT_KNOWLEDGE_CHAPTERS, search_fct_knowledge

        self.assertEqual(len(FCT_KNOWLEDGE_CHAPTERS), 8)
        self.assertGreaterEqual(len(search_fct_knowledge("48/2024")), 1)
        self.assertGreaterEqual(len(search_fct_knowledge("DTA")), 1)
        self.assertGreaterEqual(len(search_fct_knowledge("bản quyền")), 1)

    def test_05_sanitize_illegal_excel_control_chars(self) -> None:
        """Kiểm thử lọc sạch ký tự điều khiển ẩn (\\x0b, \\x1f...) để không bao giờ văng IllegalCharacterError khi xuất Excel."""
        from fct_ledger_scanner import FctLedgerEntry
        from fct_rules import FCT_RULES

        bad_entry = FctLedgerEntry(
            source_file="test.xlsx",
            ngay_ct=datetime.date(2024, 5, 10),
            year=2024,
            so_ct="PC01",
            tk_no="6417",
            tk_co="1122",
            doi_tuong="Vendor\x0bTest",
            dien_giai="Phi quang cao\x0b\x1fGoogle Ads - 100%",
            loai_tien="VND",
            nguyen_te=0.0,
            so_tien_vnd=10_000_000.0,
            rule=FCT_RULES[3],
        )
        rec_rows, summary = reconcile_fct_ledger_vs_declarations([bad_entry], [])
        with tempfile.TemporaryDirectory() as tmpdir:
            out_x = os.path.join(tmpdir, "clean_out.xlsx")
            export_fct_audit_excel(out_x, [], rec_rows, summary)
            wb = openpyxl.load_workbook(out_x)
            self.assertIn("CanhBao_BoSot_SoKeToan", wb.sheetnames)
            self.assertNotIn("\x0b", str(wb["CanhBao_BoSot_SoKeToan"]["G2"].value))

    def test_06_no_double_count_across_331_642_1122(self) -> None:
        """Kiểm thử chống nhân đôi số tiền nghi vấn khi sổ có cả hạch toán chi phí (Nợ 642/Có 331) và thanh toán (Nợ 331/Có 1122), hoặc trùng chứng từ trên nhiều sheet."""
        with tempfile.TemporaryDirectory() as tmpdir:
            p = os.path.join(tmpdir, "SoKeToan_2024.xlsx")
            wb = openpyxl.Workbook()
            # Sheet 1: Sổ chi tiết 642
            ws1 = wb.active
            ws1.title = "TK642"
            ws1.append(["Ngày CT", "Số CT", "TK Nợ", "TK Có", "Đối tượng", "Diễn giải", "Phát sinh Nợ", "Phát sinh Có"])
            ws1.append(["10/05/2024", "HD01", "6427", "331", "Cloud Vendor Pte Ltd", "Thuê máy chủ AWS tháng 5", 80_000_000, 0])
            ws1.append(["31/05/2024", "KC01", "911", "6427", "", "Kết chuyển chi phí AWS", 0, 80_000_000])

            # Sheet 2: Sổ chi tiết 331 (có CẢ dòng Có 331 ghi nhận công nợ VÀ dòng Nợ 331 thanh toán UNC!)
            ws2 = wb.create_sheet("TK331")
            ws2.append(["Ngày CT", "Số CT", "TK Nợ", "TK Có", "Đối tượng", "Diễn giải", "Phát sinh Nợ", "Phát sinh Có"])
            ws2.append(["10/05/2024", "HD01", "331", "6427", "Cloud Vendor Pte Ltd", "Thuê máy chủ AWS tháng 5", 0, 80_000_000])
            ws2.append(["15/05/2024", "UNC01", "331", "1122", "Cloud Vendor Pte Ltd", "Thanh toán tiền thuê máy chủ AWS tháng 5", 80_000_000, 0])

            # Sheet 3: Sổ tiền gửi 1122 (có dòng chi UNC01 trùng và 1 dòng thu tiền không phải chi FCT)
            ws3 = wb.create_sheet("TK1122")
            ws3.append(["Ngày CT", "Số CT", "TK Nợ", "TK Có", "Đối tượng", "Diễn giải", "Phát sinh Nợ", "Phát sinh Có"])
            ws3.append(["15/05/2024", "UNC01", "1122", "331", "Cloud Vendor Pte Ltd", "Thanh toán tiền thuê máy chủ AWS tháng 5", 0, 80_000_000])
            ws3.append(["12/05/2024", "BC01", "1122", "131", "Foreign Buyer Ltd", "Thu tiền khách hàng nước ngoài AWS", 200_000_000, 0])
            wb.save(p)

            entries = scan_fct_ledgers([p])
            # Cả 3 sheet cho 1 giao dịch AWS 80tr chỉ được giữ ĐÚNG 1 dòng 80tr (không nhân đôi thành 160tr hay 240tr; bỏ dòng thu tiền 200tr)!
            self.assertEqual(len(entries), 1)
            self.assertEqual(round(entries[0].so_tien_vnd), 80_000_000)
            self.assertEqual(entries[0].so_ct, "UNC01")

    def test_07_many_to_one_monthly_grouped_matching(self) -> None:
        """Kiểm thử Tầng 2: Nhiều bút toán lẻ trên sổ (3 lần chi Google Ads = 60tr) khớp gộp với 1 dòng tờ khai 01/NTNN tháng (60tr) -> Nhóm A, chỉ khoản thứ 4 vượt mức mới vào Nhóm C."""
        from fct_ledger_scanner import FctLedgerEntry
        from fct_rules import FCT_RULES
        from fct_xml_parser import FctDeclContractItem

        ads_rule = FCT_RULES[3]
        entries = [
            FctLedgerEntry("so.xlsx", datetime.date(2024, 6, 5), 2024, "UNC1", "6417", "1122", "Google Asia", "Google Ads đợt 1", "VND", 0, 20_000_000, ads_rule),
            FctLedgerEntry("so.xlsx", datetime.date(2024, 6, 15), 2024, "UNC2", "6417", "1122", "Google Asia", "Google Ads đợt 2", "VND", 0, 20_000_000, ads_rule),
            FctLedgerEntry("so.xlsx", datetime.date(2024, 6, 25), 2024, "UNC3", "6417", "1122", "Google Asia", "Google Ads đợt 3", "VND", 0, 20_000_000, ads_rule),
            # Khoản bản quyền 50tr hoàn toàn không có tờ khai -> PHẢI vào Nhóm C!
            FctLedgerEntry("so.xlsx", datetime.date(2024, 6, 28), 2024, "UNC4", "6427", "1122", "Oracle Corp", "Bản quyền software license", "USD", 0, 50_000_000, FCT_RULES[2]),
        ]
        decl_items = [
            FctDeclContractItem(
                file_name="01ntnn_06_2024.xml", mst="0100000011", ten_nnt="CTY TEST", ky_kkhai="06/2024",
                year=2024, so_lan=0, ngay_lap=datetime.date(2024, 7, 15), ky_mode="Tháng/Kỳ",
                noi_dung="Google Ads tháng 06/2024", ten_nganh_nghe="Quảng cáo", mst_nt="", hop_dong="GOOGLE-2024",
                ngay_tt="2024-06-30", dt_chua_gtgt=60_000_000, dt_gtgt=66_481_994, ty_le_gtgt=5.0, thue_gtgt=3_324_100,
                dt_tndn=63_157_895, ty_le_tndn=5.0, mien_giam_dta=0, thue_tndn=3_157_895, tong_thue=6_481_995,
                suggested_rule=ads_rule, audit_flag="Hợp lệ", is_issue=False, suspected_diff_tax=0.0,
            )
        ]
        rec_rows, summary = reconcile_fct_ledger_vs_declarations(entries, decl_items)
        # 3 bút toán Google Ads (20tr x 3 = 60tr) khớp gộp tháng -> Nhóm A; chỉ 1 khoản Oracle 50tr vào Nhóm C!
        self.assertEqual(summary["counts"]["A"], 3)
        self.assertEqual(summary["counts"]["C"], 1)
        self.assertIn("Khớp gộp tháng", rec_rows[0].group_label)
        self.assertEqual(rec_rows[3].group, "C")

    def test_08_ignore_domestic_expenses_and_vietnamese_suppliers(self) -> None:
        """Kiểm thử loại trừ chi phí nội địa (ăn uống + props TikTok clips, NCC Công ty TNHH VN chạy dịch vụ/phần mềm) không báo giả FCT."""
        self.assertIsNone(classify_fct_transaction("Ăn uống - Payment for daily content + Props TikTok Clips", "", "642", "111", "VND"))
        self.assertIsNone(classify_fct_transaction("Phí dịch vụ quảng cáo nội địa", "Công ty TNHH Truyền thông Mẫu VN", "641", "331", "VND"))
        self.assertIsNone(classify_fct_transaction("Mua phần mềm kế toán", "Công ty CP MISA", "642", "331", "VND"))
        # Ngược lại, Google Ads / TikTok Pte Ltd thực sự vẫn phải bắt chuẩn!
        r_tt = classify_fct_transaction("Thanh toán phí quảng cáo TikTok Ads", "TikTok Pte Ltd", "641", "1122", "VND")
        self.assertIsNotNone(r_tt)
        self.assertEqual(r_tt.code, "ONLINE_ADS")

        # Kiểm thử Sổ kế toán có tiêu đề 2 dòng gộp (Đối tượng: Mã | Tên; Số phát sinh: Nợ | Có):
        # phải lấy đúng Tên đối tượng (không lấy nhầm Mã) và loại NCC nội địa kể cả khi diễn giải có 'Google Ads'!
        with tempfile.TemporaryDirectory() as tmpdir:
            p = os.path.join(tmpdir, "So2Dong_2024.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["Ngày CT", "Số CT", "Đối tượng", None, "Diễn giải", "TK Nợ", "TK Có", "Số phát sinh", None])
            ws.append([None, None, "Mã", "Tên", None, None, None, "Nợ", "Có"])
            # NCC Việt Nam (Agency chạy Google Ads trong nước, thanh toán VND) -> PHẢI LOẠI!
            ws.append(["10/06/2024", "HD01", "NCC001", "Công ty TNHH Agency VN", "Phí dịch vụ chạy Google Ads tháng 6", "6417", "331", 40_000_000, 0])
            # NCC Nước ngoài thật sự -> PHẢI BẮT và hiển thị đúng Tên đối tượng!
            ws.append(["12/06/2024", "UNC02", "NCC999", "Google Asia Pacific Pte Ltd", "Google Ads June 2024", "6417", "1122", 60_000_000, 0])
            wb.save(p)
            entries = scan_fct_ledgers([p])
            self.assertEqual(len(entries), 1)
            self.assertEqual(entries[0].doi_tuong, "Google Asia Pacific Pte Ltd")

    def test_strict_domestic_supplier_exclusion(self):
        """Khóa cứng: MỌI nhà cung cấp nội địa Việt Nam (kể cả tên tiếng Anh có Vietnam/VN, có dấu tiếng Việt, cá nhân VN, hay hạch toán USD/Google Ads) PHẢI bị loại hoàn toàn."""
        # 1. Công ty VN đặt tên tiếng Anh (có Co., Ltd / Limited / JSC + Vietnam)
        self.assertIsNone(classify_fct_transaction(
            "Thanh toán phí quảng cáo Google Ads tháng 11",
            partner="Alpha Media Vietnam Co., Ltd",
            debit_acc="641", credit_acc="331", currency="USD",
        ))
        self.assertIsNone(classify_fct_transaction(
            "Software license fee",
            partner="Beta Tech (Vietnam) Limited",
            debit_acc="642", credit_acc="331", currency="VND",
        ))
        self.assertIsNone(classify_fct_transaction(
            "Thuê hạ tầng Cloud server",
            partner="Gamma Solutions Viet Nam JSC",
            debit_acc="642", credit_acc="331",
        ))
        # 2. Nhà cung cấp tiếng Việt có dấu (không cần chữ Công ty) & cá nhân VN
        self.assertIsNone(classify_fct_transaction(
            "Chạy quảng cáo Facebook Ads & TikTok Ads",
            partner="Truyền thông Sáng Tạo",
            debit_acc="641", credit_acc="331",
        ))
        self.assertIsNone(classify_fct_transaction(
            "Dịch vụ tư vấn kỹ thuật phần mềm",
            partner="Nguyễn Văn An",
            debit_acc="642", credit_acc="331",
        ))
        self.assertIsNone(classify_fct_transaction(
            "Dịch vụ thiết kế",
            partner="Tran Minh Khoi",
            debit_acc="642", credit_acc="331",
        ))
        # 3. Nhà cung cấp VN có chữ Công ty TNHH/CP kể cả khi diễn giải nhắc Adobe / Google / USD
        self.assertIsNone(classify_fct_transaction(
            "Mua bản quyền phần mềm Adobe Creative Cloud - USD",
            partner="Công ty TNHH Thương mại Giải pháp Số",
            debit_acc="642", credit_acc="1122", currency="USD",
        ))
        # 4. Đối tác tên tiếng Anh ngắn không có dấu hiệu pháp nhân NN & không ngoại tệ -> không quy chụp FCT
        self.assertIsNone(classify_fct_transaction(
            "Quảng cáo trực tuyến & digital marketing",
            partner="Delta Creative Studio",
            debit_acc="641", credit_acc="331", currency="VND",
        ))
        # 5. Nhà thầu nước ngoài THẬT vẫn phải bắt chính xác 100%
        r_google = classify_fct_transaction(
            "Thanh toán chi phí quảng cáo tháng 11",
            partner="Google Asia Pacific Pte Ltd",
            debit_acc="641", credit_acc="331",
        )
        self.assertIsNotNone(r_google)
        self.assertEqual(r_google.code, "ONLINE_ADS")

        r_aws = classify_fct_transaction(
            "Cloud hosting fee",
            partner="Amazon Web Services, Inc.",
            debit_acc="642", credit_acc="1122", currency="USD",
        )
        self.assertIsNotNone(r_aws)
        self.assertEqual(r_aws.code, "CLOUD_SAAS")

        r_oracle = classify_fct_transaction(
            "Annual software license",
            partner="Oracle Corporation Singapore",
            debit_acc="242", credit_acc="331",
        )
        self.assertIsNotNone(r_oracle)
        self.assertEqual(r_oracle.code, "ROYALTY_SOFTWARE")

    def test_exclude_payroll_staff_advance_and_internal_transfers(self):
        """Khóa cứng: Tạm ứng nhân viên, thanh toán lương, công tác phí, chuyển tiền nội bộ, phí NH (kể cả USD / TK 1122) TUYỆT ĐỐI không phải thuế nhà thầu."""
        # 1. Tạm ứng nhân viên nước ngoài chi bằng USD / TK 1122 / TK 141
        self.assertIsNone(classify_fct_transaction(
            "Tạm ứng nhân viên (Kim Min Jun) / Advance for staff",
            partner="Kim Min Jun",
            debit_acc="141", credit_acc="1122", currency="USD",
        ))
        self.assertIsNone(classify_fct_transaction(
            "Advance for Alex Smith - business trip",
            partner="Alex Smith",
            debit_acc="141", credit_acc="1122", currency="USD",
        ))
        # 2. Thanh toán lương / thưởng / phụ cấp (kể cả USD / TK 334 / TK 1122)
        self.assertIsNone(classify_fct_transaction(
            "Thanh toán lương tháng 11/2023 cho chuyên gia",
            partner="Kim Min Jun",
            debit_acc="334", credit_acc="1122", currency="USD",
        ))
        self.assertIsNone(classify_fct_transaction(
            "Salary payment November 2023",
            partner="John Doe",
            debit_acc="642", credit_acc="1122", currency="USD",
        ))
        # 3. Chuyển tiền nội bộ / bán ngoại tệ / phí ngân hàng
        self.assertIsNone(classify_fct_transaction(
            "Chuyển tiền nội bộ giữa các tài khoản",
            partner="",
            debit_acc="1121", credit_acc="1122", currency="USD",
        ))
        self.assertIsNone(classify_fct_transaction(
            "Phí chuyển tiền quốc tế / Bank fee",
            partner="",
            debit_acc="642", credit_acc="1122", currency="USD",
        ))

    def test_10_form_03_ntnn_verbatim_9_columns_and_accurate_cit(self) -> None:
        """Khóa cứng đọc & xuất nguyên bản 100% Mẫu 03/NTNN (9 cột (1)..(9=6x7-8)) trong FCT Audit Pro, không lệch sang GTGT."""
        xml_03 = """<?xml version="1.0" encoding="UTF-8"?>
<HSoThueDTu>
  <HSoKhaiThue>
    <TTinChung><TTinTKhaiThue>
      <TKhaiThue>
        <maTKhai>03/NTNN</maTKhai>
        <tenTKhai>Tờ khai thuế nhà thầu nước ngoài</tenTKhai>
        <soLan>0</soLan><ngayLapTKhai>2020-08-15</ngayLapTKhai>
        <KyKKhaiThue><kieuKy>D</kieuKy><kyKKhai>10/08/2020</kyKKhai>
          <kyKKhaiTuNgay>2020-08-10</kyKKhaiTuNgay><kyKKhaiDenNgay>2020-08-10</kyKKhaiDenNgay>
        </KyKKhaiThue>
      </TKhaiThue>
      <NNT><mst>0100000099</mst><tenNNT>CTY TEST 03</tenNNT></NNT>
    </TTinTKhaiThue></TTinChung>
    <CTieuTKhaiChinh>
      <BKThueNTNN>
        <ThueNTNN id="ID_1">
          <ct1>Tư vấn quản lý dự án</ct1>
          <ct2>0107778888</ct2>
          <ct3>HĐ 09/2020 ngày 01/07/2020</ct3>
          <ct4>150000000</ct4>
          <ct5>2020-08-10</ct5>
          <ThueTNDN>
            <ct6>150000000</ct6>
            <ct7>5</ct7>
            <ct8>0</ct8>
            <ct9>7500000</ct9>
          </ThueTNDN>
        </ThueNTNN>
      </BKThueNTNN>
      <tong_ct4>150000000</tong_ct4>
      <tong_ct6>150000000</tong_ct6>
      <tong_ct8>0</tong_ct8>
      <tong_ct9>7500000</tong_ct9>
    </CTieuTKhaiChinh>
  </HSoKhaiThue>
</HSoThueDTu>"""

        with tempfile.TemporaryDirectory() as tmpdir:
            p = os.path.join(tmpdir, "03ntnn.xml")
            with open(p, "w", encoding="utf-8") as f:
                f.write(xml_03)
            _, items, _ = load_ntnn_xml_declarations([p])
            self.assertEqual(len(items), 1)
            it = items[0]
            self.assertEqual(it.schema, "M03_TT156")
            self.assertEqual(it.thue_gtgt, 0.0)
            self.assertEqual(it.dt_tndn, 150_000_000.0)
            self.assertEqual(it.ty_le_tndn, 5.0)
            self.assertEqual(it.thue_tndn, 7_500_000.0)
            self.assertFalse(it.is_issue, f"Unexpected issue: {it.audit_flag}")

            out_x = os.path.join(tmpdir, "out_fct_03.xlsx")
            rec_rows, summary = reconcile_fct_ledger_vs_declarations([], items)
            export_fct_audit_excel(out_x, items, rec_rows, summary)
            wb = openpyxl.load_workbook(out_x, data_only=False)
            ws_d = wb["KiemTra_ToKhai_01NTNN"]
            self.assertEqual(
                [ws_d.cell(3, c).value for c in range(8, 17)],
                ["(1)", "(2)", "(3)", "(4)", "(5)", "(6)", "(7)", "(8)", "(9=6x7-8)"],
            )
            self.assertEqual(ws_d.cell(4, 11).value, 150_000_000)
            self.assertEqual(ws_d.cell(4, 13).value, 150_000_000)
            self.assertEqual(ws_d.cell(4, 16).value, 7_500_000)


if __name__ == "__main__":
    unittest.main()
