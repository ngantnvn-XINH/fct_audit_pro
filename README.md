# FCT Audit Pro (v1.0) — Phần Mềm Kiểm Tra & Đối Chiếu Thuế Nhà Thầu Nước Ngoài (01/NTNN)

Ứng dụng Desktop chuyên dụng hỗ trợ thanh tra, kiểm tra thuế và rà soát rủi ro **Thuế Nhà Thầu Nước Ngoài (FCT)** theo **Thông tư 103/2014/TT-BTC**, **Nghị định 126/2020/NĐ-CP**, **Thông tư 80/2021/TT-BTC** và **Nghị định 125/2020/NĐ-CP**.

## Tính năng chính
1. **Đọc & chuẩn hóa tờ khai `01/NTNN` XML:** Hỗ trợ cả mẫu TT 156/2013 (13 cột) và TT 80/2021 (15 cột), tự động loại tờ khai trùng và tự kiểm tra lỗi ngay trên tờ khai (quên Gross-up, áp sai thuế suất, thiếu sắc thuế, cảnh báo kiểm tra hồ sơ DTA).
2. **Quét Sổ kế toán đa định dạng (`.xlsx`, `.xls`, `.csv`):** Tự động lọc các tài khoản nhạy cảm (`TK 331, 1122, 635, 641, 642, 627, 242, 211, 213, 156`) và nhận diện từ khóa FCT (Google/Meta/TikTok, AWS/Azure/SaaS, bản quyền phần mềm, lãi vay nước ngoài, chuyên gia, EPC, Incoterms DDP/DAP/DPU...).
3. **So khớp chéo Sổ kế toán vs `01/NTNN` (Phân loại 4 nhóm A/B/C/D):**
   - **Nhóm A:** Khớp an toàn với tờ khai `01/NTNN`.
   - **Nhóm B:** Miễn thuế hợp pháp (Incoterms E/F/C, dịch vụ ngoài VN...).
   - **Nhóm C (Cảnh báo đỏ):** Bỏ sót chưa kê khai `01/NTNN` → tự ước tính thuế GTGT & TNDN truy thu (công thức động NET/GROSS), phạt khai sai 20% (Đ16 NĐ 125/2020) và tiền chậm nộp 0,03%/ngày.
   - **Nhóm D:** Kê khai sai tỷ lệ / quên Gross-up / thiếu sắc thuế.
4. **Xuất báo cáo Excel 5 sheets cài sẵn 100% công thức động:** `TongHop_KiemTra_FCT` (thuần đen-trắng để copy vào Biên bản Word), `KiemTra_ToKhai_01NTNN`, `CanhBao_BoSot_SoKeToan`, `DoiChieu_So_vs_ToKhai`, `Bang_TyLe_TT103`.

## Cài đặt & Chạy ứng dụng
```bash
pip install -r requirements.txt
python app.py
```

## Chạy kiểm thử (Unit Tests)
```bash
python test_fct_audit.py
```
