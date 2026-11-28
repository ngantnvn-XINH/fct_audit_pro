# -*- coding: utf-8 -*-
"""
FCT Audit Pro (v1.0) — Phần mềm chuyên dụng Kiểm tra & Đối chiếu Thuế Nhà Thầu Nước Ngoài (01/NTNN):
- Nạp file / thư mục XML tờ khai 01/NTNN (hỗ trợ cả TT 156/2013 13 cột & TT 80/2021 15 cột, tự loại bản trùng).
- Nạp file / thư mục Sổ kế toán (TK 331, 1122, 635, 641, 642, 627, 242, 211, 213, 156 — .xlsx/.xls/.csv).
- So khớp chéo Sổ kế toán vs 01/NTNN, phân loại 4 nhóm A/B/C/D theo Thông tư 103/2014/TT-BTC.
- Xuất báo cáo Excel 5 sheets cài sẵn 100% công thức động (NET/GROSS, truy thu GTGT/TNDN, phạt 20% NĐ 125, chậm nộp 0,03%/ngày).
"""

from __future__ import annotations

import datetime
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional, Tuple

from fct_excel_exporter import export_fct_audit_excel
from fct_ledger_scanner import scan_fct_ledgers
from fct_reconciler import reconcile_fct_ledger_vs_declarations
from fct_xml_parser import FctDeclContractItem, load_ntnn_xml_declarations


APP_VERSION = "v1.0"


class FctAuditProApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"FCT Audit Pro — Kiểm tra & Đối chiếu Thuế Nhà Thầu Nước Ngoài (01/NTNN) - {APP_VERSION}")
        self.root.geometry("1160x780")
        self.root.minsize(980, 640)

        self.xml_paths: List[str] = []
        self.ledger_paths: List[str] = []
        self.decl_items: List[FctDeclContractItem] = []
        self.dup_count: int = 0

        self._setup_style()
        self._build_ui()

    def _setup_style(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("vista")
        except tk.TclError:
            style.theme_use("clam")
        style.configure("Header.TLabel", font=("Segoe UI", 13, "bold"), foreground="#1F4E78")
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def _build_ui(self) -> None:
        top = ttk.Frame(self.root, padding=(12, 10, 12, 4))
        top.pack(fill=tk.X)
        ttk.Label(
            top,
            text=f"FCT AUDIT PRO — KIỂM TRA & ĐỐI CHIẾU THUẾ NHÀ THẦU NƯỚC NGOÀI ({APP_VERSION})",
            style="Header.TLabel",
        ).pack(side=tk.LEFT)

        # 1. Tờ khai 01/NTNN XML
        f1 = ttk.LabelFrame(
            self.root,
            text="1. Tờ khai Thuế Nhà Thầu XML (01/NTNN — Hỗ trợ cả TT 156/2013 13 cột & TT 80/2021 15 cột, tự loại bản trùng)",
            padding=8,
        )
        f1.pack(fill=tk.X, padx=12, pady=4)
        ttk.Button(f1, text="Chọn nhiều file XML...", command=self.add_xml_files).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(f1, text="Chọn thư mục XML (quét thư mục con)...", command=self.add_xml_folder).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(f1, text="Xóa tất cả XML", command=self.clear_xml).pack(side=tk.LEFT)
        self.lbl_xml_cnt = ttk.Label(f1, text="Tờ khai 01/NTNN: 0 dòng hợp đồng", font=("Segoe UI", 9, "bold"))
        self.lbl_xml_cnt.pack(side=tk.RIGHT)

        # 2. Sổ Kế Toán (TK 331, 1122, 635, 641, 642, 627, 242, 211, 213, 156...)
        f2 = ttk.LabelFrame(
            self.root,
            text="2. Sổ kế toán (TK 331, 1122, 635, 641, 642, 627, 242, 211, 213, 156...) — Quét phát hiện chi phí FCT bỏ sót",
            padding=8,
        )
        f2.pack(fill=tk.X, padx=12, pady=4)
        led_top = ttk.Frame(f2)
        led_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(led_top, text="Chọn nhiều file (.xlsx/.xls/.csv)...", command=self.add_ledger_files).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(led_top, text="Chọn thư mục sổ kế toán...", command=self.add_ledger_folder).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(led_top, text="Xóa mục đang chọn", command=self.remove_selected_ledgers).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(led_top, text="Xóa tất cả", command=self.clear_ledgers).pack(side=tk.LEFT)
        self.lbl_led_cnt = ttk.Label(led_top, text="Tổng: 0 file sổ kế toán", font=("Segoe UI", 9, "bold"))
        self.lbl_led_cnt.pack(side=tk.RIGHT)

        led_box = ttk.Frame(f2)
        led_box.pack(fill=tk.X)
        self.lst_ledgers = tk.Listbox(led_box, height=4, selectmode=tk.EXTENDED, font=("Segoe UI", 8))
        sb_l = ttk.Scrollbar(led_box, orient=tk.VERTICAL, command=self.lst_ledgers.yview)
        self.lst_ledgers.configure(yscrollcommand=sb_l.set)
        self.lst_ledgers.pack(side=tk.LEFT, fill=tk.X, expand=True)
        sb_l.pack(side=tk.RIGHT, fill=tk.Y)

        # 3. Tùy chọn kiểm tra & ước tính
        f3 = ttk.LabelFrame(self.root, text="3. Tùy chọn lọc năm, phương pháp quy đổi NET/GROSS & ngày tính chậm nộp", padding=8)
        f3.pack(fill=tk.X, padx=12, pady=4)

        self.var_filter_yr = tk.BooleanVar(value=False)
        ttk.Checkbutton(f3, text="Chỉ kiểm tra từ năm:", variable=self.var_filter_yr, command=self._toggle_year).pack(side=tk.LEFT, padx=(0, 4))
        self.var_y_from = tk.StringVar(value="2020")
        self.ent_y_from = ttk.Entry(f3, textvariable=self.var_y_from, width=6, state=tk.DISABLED)
        self.ent_y_from.pack(side=tk.LEFT, padx=(0, 4))
        ttk.Label(f3, text="đến:").pack(side=tk.LEFT, padx=(0, 4))
        self.var_y_to = tk.StringVar(value="2025")
        self.ent_y_to = ttk.Entry(f3, textvariable=self.var_y_to, width=6, state=tk.DISABLED)
        self.ent_y_to.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Separator(f3, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Label(f3, text="Mặc định khoản bỏ sót là HĐ:").pack(side=tk.LEFT, padx=(0, 6))
        self.var_mode = tk.StringVar(value="NET")
        ttk.Radiobutton(f3, text="NET (Quy đổi Gross-up)", variable=self.var_mode, value="NET").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(f3, text="GROSS (Đã gồm thuế)", variable=self.var_mode, value="GROSS").pack(side=tk.LEFT, padx=(0, 12))

        ttk.Separator(f3, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)
        ttk.Label(f3, text="Ngày chốt chậm nộp (dd/mm/yyyy):").pack(side=tk.LEFT, padx=(0, 4))
        self.var_cutoff = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        ttk.Entry(f3, textvariable=self.var_cutoff, width=12).pack(side=tk.LEFT)

        # Bảng xem trước các dòng hợp đồng 01/NTNN & cảnh báo nhanh Nhóm D
        tbl_f = ttk.Frame(self.root, padding=(12, 4, 12, 4))
        tbl_f.pack(fill=tk.BOTH, expand=True)
        cols = ("file", "ky", "noi_dung", "dt_gtgt", "thue_gtgt", "dt_tndn", "thue_tndn", "flag")
        self.tree = ttk.Treeview(tbl_f, columns=cols, show="headings")
        hdrs: Dict[str, Tuple[str, int, str]] = {
            "file": ("File XML 01/NTNN", 170, "w"),
            "ky": ("Kỳ KK", 85, "center"),
            "noi_dung": ("Nội dung / Nhà thầu", 220, "w"),
            "dt_gtgt": ("DT GTGT", 105, "e"),
            "thue_gtgt": ("Thuế GTGT", 95, "e"),
            "dt_tndn": ("DT TNDN", 105, "e"),
            "thue_tndn": ("Thuế TNDN", 95, "e"),
            "flag": ("Kiểm tra nhanh tờ khai (Nhóm D)", 240, "w"),
        }
        for c, (t, w, anc) in hdrs.items():
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=anc)  # type: ignore[arg-type]
        vsb = ttk.Scrollbar(tbl_f, orient=tk.VERTICAL, command=self.tree.yview)
        hsb = ttk.Scrollbar(tbl_f, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tbl_f.rowconfigure(0, weight=1)
        tbl_f.columnconfigure(0, weight=1)

        # Thanh đáy
        bottom = ttk.Frame(self.root, padding=(12, 8, 12, 12))
        bottom.pack(fill=tk.X)
        self.var_open_after = tk.BooleanVar(value=True)
        ttk.Checkbutton(bottom, text="Mở file Excel sau khi xuất", variable=self.var_open_after).pack(side=tk.LEFT, padx=(0, 12))
        self.lbl_status = ttk.Label(bottom, text="Sẵn sàng", font=("Segoe UI", 9, "italic"))
        self.lbl_status.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.btn_run = ttk.Button(
            bottom,
            text="CHẠY KIỂM TRA & XUẤT BÁO CÁO FCT",
            style="Primary.TButton",
            command=self.run_audit,
        )
        self.btn_run.pack(side=tk.RIGHT)

    def _toggle_year(self) -> None:
        st = tk.NORMAL if self.var_filter_yr.get() else tk.DISABLED
        self.ent_y_from.config(state=st)
        self.ent_y_to.config(state=st)
        self._reload_xml_preview()

    def _year_bounds(self) -> Tuple[Optional[int], Optional[int]]:
        if not self.var_filter_yr.get():
            return None, None
        yf = int(self.var_y_from.get().strip()) if self.var_y_from.get().strip().isdigit() else None
        yt = int(self.var_y_to.get().strip()) if self.var_y_to.get().strip().isdigit() else None
        return yf, yt

    def _parse_cutoff(self) -> datetime.date:
        s = self.var_cutoff.get().strip()
        for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                pass
        return datetime.date.today()

    def add_xml_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Chọn các file XML tờ khai Thuế Nhà Thầu (01/NTNN)",
            filetypes=[("XML files", "*.xml"), ("All files", "*.*")],
        )
        if paths:
            for p in paths:
                np = os.path.normpath(p)
                if np not in self.xml_paths:
                    self.xml_paths.append(np)
            self._reload_xml_preview()

    def add_xml_folder(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục chứa file XML tờ khai 01/NTNN (quét cả thư mục con)")
        if folder:
            np = os.path.normpath(folder)
            if np not in self.xml_paths:
                self.xml_paths.append(np)
            self._reload_xml_preview()

    def clear_xml(self) -> None:
        self.xml_paths.clear()
        self.decl_items.clear()
        self.dup_count = 0
        self._refresh_tree()

    def _reload_xml_preview(self) -> None:
        if not self.xml_paths:
            self.decl_items = []
            self.dup_count = 0
            self._refresh_tree()
            return
        self.lbl_status.config(text="Đang đọc tờ khai 01/NTNN...")
        self.root.update_idletasks()
        yf, yt = self._year_bounds()
        _, items, dup_c = load_ntnn_xml_declarations(self.xml_paths, year_from=yf, year_to=yt)
        self.decl_items = items
        self.dup_count = dup_c
        self._refresh_tree()
        self.lbl_status.config(text=f"Đã nạp {len(items)} dòng hợp đồng 01/NTNN (đã loại {dup_c} bản trùng).")

    def _refresh_tree(self) -> None:
        for it in self.tree.get_children():
            self.tree.delete(it)
        for d in self.decl_items:
            self.tree.insert(
                "",
                tk.END,
                values=(
                    d.file_name, d.ky_kkhai, d.noi_dung,
                    f"{d.dt_gtgt:,.0f}", f"{d.thue_gtgt:,.0f}",
                    f"{d.dt_tndn:,.0f}", f"{d.thue_tndn:,.0f}",
                    d.audit_flag,
                ),
            )
        issues = sum(1 for x in self.decl_items if x.is_issue)
        self.lbl_xml_cnt.config(text=f"01/NTNN: {len(self.decl_items)} dòng HĐ | Cảnh báo Nhóm D: {issues} | Trùng loại bỏ: {self.dup_count}")

    def add_ledger_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Chọn các file Sổ kế toán (.xlsx/.xls/.csv)",
            filetypes=[("Excel / CSV", "*.xlsx *.xls *.csv"), ("All files", "*.*")],
        )
        for p in paths:
            np = os.path.normpath(p)
            if np not in self.ledger_paths:
                self.ledger_paths.append(np)
                self.lst_ledgers.insert(tk.END, np)
        self.lbl_led_cnt.config(text=f"Tổng: {len(self.ledger_paths)} file/thư mục sổ kế toán")

    def add_ledger_folder(self) -> None:
        folder = filedialog.askdirectory(title="Chọn thư mục chứa sổ kế toán (quét cả thư mục con)")
        if folder:
            np = os.path.normpath(folder)
            if np not in self.ledger_paths:
                self.ledger_paths.append(np)
                self.lst_ledgers.insert(tk.END, f"[THƯ MỤC] {np}")
            self.lbl_led_cnt.config(text=f"Tổng: {len(self.ledger_paths)} file/thư mục sổ kế toán")

    def remove_selected_ledgers(self) -> None:
        for idx in reversed(self.lst_ledgers.curselection()):
            self.lst_ledgers.delete(idx)
            del self.ledger_paths[idx]
        self.lbl_led_cnt.config(text=f"Tổng: {len(self.ledger_paths)} file/thư mục sổ kế toán")

    def clear_ledgers(self) -> None:
        self.ledger_paths.clear()
        self.lst_ledgers.delete(0, tk.END)
        self.lbl_led_cnt.config(text="Tổng: 0 file sổ kế toán")

    def run_audit(self) -> None:
        if not self.xml_paths and not self.ledger_paths:
            messagebox.showwarning("Chú ý", "Vui lòng chọn ít nhất tờ khai 01/NTNN XML hoặc Sổ kế toán trước khi chạy kiểm tra.")
            return

        out_path = filedialog.asksaveasfilename(
            title="Lưu báo cáo Excel Kiểm tra Thuế Nhà Thầu (FCT)",
            defaultextension=".xlsx",
            initialfile="BaoCao_KiemTra_ThueNhaThau_FCT.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not out_path:
            return

        yf, yt = self._year_bounds()
        mode = self.var_mode.get()
        cutoff = self._parse_cutoff()
        open_after = self.var_open_after.get()
        xml_p = list(self.xml_paths)
        led_p = list(self.ledger_paths)

        self.btn_run.config(state=tk.DISABLED)
        self.lbl_status.config(text="Đang quét sổ kế toán, đối chiếu 01/NTNN & xuất báo cáo FCT...")
        self.root.update_idletasks()

        def worker() -> None:
            try:
                _, decl_items, dup_c = load_ntnn_xml_declarations(xml_p, year_from=yf, year_to=yt) if xml_p else ([], [], 0)
                led_entries = scan_fct_ledgers(led_p, year_from=yf, year_to=yt) if led_p else []
                rec_rows, summary = reconcile_fct_ledger_vs_declarations(
                    led_entries, decl_items, default_contract_mode=mode, cutoff_date=cutoff
                )
                export_fct_audit_excel(out_path, decl_items, rec_rows, summary, dup_decl_count=dup_c)

                def on_done() -> None:
                    self.btn_run.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Xuất báo cáo kiểm tra FCT thành công!")
                    c = summary["counts"]
                    msg = (
                        f"Đã xuất thành công báo cáo Kiểm tra Thuế Nhà Thầu:\n{out_path}\n\n"
                        f"• Tờ khai 01/NTNN: {len(decl_items)} dòng HĐ (Cảnh báo Nhóm D: {summary['decl_issues']} | Trùng đã loại: {dup_c})\n"
                        f"• Sổ kế toán nhạy cảm FCT: {len(rec_rows)} bút toán\n"
                        f"  - Nhóm A (Khớp an toàn): {c['A']}\n"
                        f"  - Nhóm B (Miễn thuế hợp pháp): {c['B']}\n"
                        f"  - Nhóm C (CẢNH BÁO ĐỎ - Bỏ sót chưa kê khai): {c['C']} bút toán\n"
                        f"    + Ước tính thuế FCT bỏ sót ({mode}): {summary['tot_c_tax']:,.0f} đ\n"
                        f"    + Phạt khai sai 20% (Đ16 NĐ 125): {summary['tot_c_pen']:,.0f} đ\n"
                        f"    + Tiền chậm nộp 0,03%/ngày: {summary['tot_c_late']:,.0f} đ"
                    )
                    messagebox.showinfo("Hoàn tất kiểm tra FCT", msg)
                    if open_after:
                        try:
                            os.startfile(out_path)
                        except Exception:
                            pass

                self.root.after(0, on_done)
            except Exception as exc:
                err_msg = str(exc)

                def on_err(m: str = err_msg) -> None:
                    self.btn_run.config(state=tk.NORMAL)
                    self.lbl_status.config(text="Có lỗi khi kiểm tra FCT!")
                    messagebox.showerror("Lỗi", f"Không thể hoàn tất kiểm tra FCT:\n{m}")

                self.root.after(0, on_err)

        threading.Thread(target=worker, daemon=True).start()


def main() -> None:
    root = tk.Tk()
    FctAuditProApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
