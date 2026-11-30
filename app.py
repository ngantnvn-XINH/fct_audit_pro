# -*- coding: utf-8 -*-
"""
FCT Audit Pro (v1.1) — Phần mềm chuyên dụng Kiểm tra, Đối chiếu & Tra cứu Pháp luật Thuế Nhà Thầu Nước Ngoài (01/NTNN):
- Tab 1: Kiểm tra & Đối chiếu 01/NTNN XML với Sổ kế toán (Nhóm A/B/C/D) & Xuất Excel 5 sheets.
- Tab 2: Sổ tay Kiến thức Pháp luật FCT (8 chuyên đề toàn diện 1998 – 2026, có tìm kiếm nhanh).
- Tab 3: Máy tính nhanh Thuế FCT (NET -> GROSS & GROSS theo 11 ngành nghề TT 103/2014 + Phạt 20% + Chậm nộp 0,03%/ngày).
"""

from __future__ import annotations

import datetime
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional, Tuple

from fct_excel_exporter import export_fct_audit_excel
from fct_knowledge_base import FCT_KNOWLEDGE_CHAPTERS, search_fct_knowledge
from fct_ledger_scanner import scan_fct_ledgers
from fct_reconciler import reconcile_fct_ledger_vs_declarations
from fct_rules import FCT_RULES, calc_fct_gross, calc_fct_net
from fct_xml_parser import FctDeclContractItem, load_ntnn_xml_declarations


APP_VERSION = "v1.1"


def _fit_window_to_screen(root: tk.Tk, pref_w: int = 1080, pref_h: int = 680) -> None:
    """Co giãn cửa sổ vừa vặn màn hình thực tế (tính cả Windows Scale 125%–150% & Taskbar) và căn giữa."""
    root.update_idletasks()
    sw = max(800, root.winfo_screenwidth())
    sh = max(600, root.winfo_screenheight())
    avail_w = max(760, sw - 40)
    avail_h = max(500, sh - 84)
    w = min(pref_w, int(sw * 0.88), avail_w)
    h = min(pref_h, int(sh * 0.83), avail_h)
    x = max(0, (sw - w) // 2)
    y = max(0, (sh - h - 40) // 2)
    root.geometry(f"{w}x{h}+{x}+{y}")
    root.minsize(min(820, avail_w), min(480, avail_h))


class FctAuditProApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"FCT Audit Pro — Kiểm tra, Đối chiếu & Sổ tay Thuế Nhà Thầu Nước Ngoài (01/NTNN) - {APP_VERSION}")
        _fit_window_to_screen(self.root, pref_w=1080, pref_h=680)

        self.xml_paths: List[str] = []
        self.ledger_paths: List[str] = []
        self.decl_items: List[FctDeclContractItem] = []
        self.dup_count: int = 0
        self.filtered_chapters: List[Tuple[str, str, str]] = list(FCT_KNOWLEDGE_CHAPTERS)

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
        top = ttk.Frame(self.root, padding=(12, 8, 12, 4))
        top.pack(fill=tk.X)
        ttk.Label(
            top,
            text=f"FCT AUDIT PRO — KIỂM TRA, ĐỐI CHIẾU & SỔ TAY THUẾ NHÀ THẦU NƯỚC NGOÀI ({APP_VERSION})",
            style="Header.TLabel",
        ).pack(side=tk.LEFT)

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=(2, 8))

        self.tab_audit = ttk.Frame(self.notebook)
        self.tab_kb = ttk.Frame(self.notebook)
        self.tab_calc = ttk.Frame(self.notebook)

        self.notebook.add(self.tab_audit, text="  1. Kiểm tra & Đối chiếu FCT  ")
        self.notebook.add(self.tab_kb, text="  2. Sổ tay Kiến thức Pháp luật FCT (1998–2026)  ")
        self.notebook.add(self.tab_calc, text="  3. Máy tính nhanh FCT (NET / GROSS)  ")

        self._build_tab_audit(self.tab_audit)
        self._build_tab_knowledge(self.tab_kb)
        self._build_tab_calculator(self.tab_calc)

    # =========================================================================
    # TAB 1: KIỂM TRA & ĐỐI CHIẾU FCT
    # =========================================================================
    def _build_tab_audit(self, parent: ttk.Frame) -> None:
        # Thanh đáy ghim cố định dưới cùng của Tab 1
        bottom = ttk.Frame(parent, padding=(8, 5, 8, 6))
        bottom.pack(side=tk.BOTTOM, fill=tk.X)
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

        # Khung thân cuộn dọc mượt mà
        scroll_wrap = ttk.Frame(parent)
        scroll_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self._audit_canvas = tk.Canvas(scroll_wrap, highlightthickness=0, borderwidth=0)
        v_scroll = ttk.Scrollbar(scroll_wrap, orient=tk.VERTICAL, command=self._audit_canvas.yview)
        self._audit_canvas.configure(yscrollcommand=v_scroll.set)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self._audit_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        body = ttk.Frame(self._audit_canvas)
        body_win = self._audit_canvas.create_window((0, 0), window=body, anchor="nw")
        body.bind("<Configure>", lambda _e: self._audit_canvas.configure(scrollregion=self._audit_canvas.bbox("all")))
        self._audit_canvas.bind("<Configure>", lambda e: self._audit_canvas.itemconfigure(body_win, width=e.width))

        def _on_mousewheel(event: tk.Event) -> None:  # type: ignore[type-arg]
            w_cls = event.widget.winfo_class() if event.widget else ""
            if w_cls in ("Treeview", "Listbox", "Text"):
                return
            self._audit_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        self.root.bind_all("<MouseWheel>", _on_mousewheel)

        # 1. Tờ khai 01/NTNN XML
        f1 = ttk.LabelFrame(
            body,
            text="1. Tờ khai Thuế Nhà Thầu XML (01/NTNN — Hỗ trợ cả TT 156/2013 13 cột & TT 80/2021 15 cột, tự loại bản trùng)",
            padding=(8, 5),
        )
        f1.pack(fill=tk.X, padx=8, pady=3)
        ttk.Button(f1, text="Chọn nhiều file XML...", command=self.add_xml_files).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(f1, text="Chọn thư mục XML (quét thư mục con)...", command=self.add_xml_folder).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(f1, text="Xóa tất cả XML", command=self.clear_xml).pack(side=tk.LEFT)
        self.lbl_xml_cnt = ttk.Label(f1, text="Tờ khai 01/NTNN: 0 dòng hợp đồng", font=("Segoe UI", 9, "bold"))
        self.lbl_xml_cnt.pack(side=tk.RIGHT)

        # 2. Sổ Kế Toán
        f2 = ttk.LabelFrame(
            body,
            text="2. Sổ kế toán (TK 331, 1122, 635, 641, 642, 627, 242, 211, 213, 156...) — Quét phát hiện chi phí FCT bỏ sót",
            padding=(8, 5),
        )
        f2.pack(fill=tk.X, padx=8, pady=3)
        led_top = ttk.Frame(f2)
        led_top.pack(fill=tk.X, pady=(0, 3))
        ttk.Button(led_top, text="Chọn nhiều file (.xlsx/.xls/.csv)...", command=self.add_ledger_files).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(led_top, text="Chọn thư mục sổ kế toán...", command=self.add_ledger_folder).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(led_top, text="Xóa mục đang chọn", command=self.remove_selected_ledgers).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(led_top, text="Xóa tất cả", command=self.clear_ledgers).pack(side=tk.LEFT)
        self.lbl_led_cnt = ttk.Label(led_top, text="Tổng: 0 file sổ kế toán", font=("Segoe UI", 9, "bold"))
        self.lbl_led_cnt.pack(side=tk.RIGHT)

        led_box = ttk.Frame(f2)
        led_box.pack(fill=tk.X)
        self.lst_ledgers = tk.Listbox(led_box, height=3, selectmode=tk.EXTENDED, font=("Segoe UI", 8))
        sb_l = ttk.Scrollbar(led_box, orient=tk.VERTICAL, command=self.lst_ledgers.yview)
        self.lst_ledgers.configure(yscrollcommand=sb_l.set)
        self.lst_ledgers.pack(side=tk.LEFT, fill=tk.X, expand=True)
        sb_l.pack(side=tk.RIGHT, fill=tk.Y)

        # 3. Tùy chọn
        f3 = ttk.LabelFrame(body, text="3. Tùy chọn lọc năm, phương pháp quy đổi NET/GROSS & ngày tính chậm nộp", padding=(8, 5))
        f3.pack(fill=tk.X, padx=8, pady=3)

        self.var_filter_yr = tk.BooleanVar(value=False)
        ttk.Checkbutton(f3, text="Chỉ kiểm tra từ năm:", variable=self.var_filter_yr, command=self._toggle_year).pack(side=tk.LEFT, padx=(0, 4))
        self.var_y_from = tk.StringVar(value="2020")
        self.ent_y_from = ttk.Entry(f3, textvariable=self.var_y_from, width=6, state=tk.DISABLED)
        self.ent_y_from.pack(side=tk.LEFT, padx=(0, 4))
        ttk.Label(f3, text="đến:").pack(side=tk.LEFT, padx=(0, 4))
        self.var_y_to = tk.StringVar(value="2025")
        self.ent_y_to = ttk.Entry(f3, textvariable=self.var_y_to, width=6, state=tk.DISABLED)
        self.ent_y_to.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Separator(f3, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Label(f3, text="Mặc định khoản bỏ sót là HĐ:").pack(side=tk.LEFT, padx=(0, 6))
        self.var_mode = tk.StringVar(value="NET")
        ttk.Radiobutton(f3, text="NET (Gross-up)", variable=self.var_mode, value="NET").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Radiobutton(f3, text="GROSS", variable=self.var_mode, value="GROSS").pack(side=tk.LEFT, padx=(0, 10))

        ttk.Separator(f3, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Label(f3, text="Ngày chốt chậm nộp:").pack(side=tk.LEFT, padx=(0, 4))
        self.var_cutoff = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        ttk.Entry(f3, textvariable=self.var_cutoff, width=11).pack(side=tk.LEFT)

        # Bảng xem trước 01/NTNN
        tbl_f = ttk.Frame(body, padding=(8, 3, 8, 6))
        tbl_f.pack(fill=tk.BOTH, expand=True)
        cols = ("file", "ky", "noi_dung", "dt_gtgt", "thue_gtgt", "dt_tndn", "thue_tndn", "flag")
        self.tree = ttk.Treeview(tbl_f, columns=cols, show="headings", height=6)
        hdrs: Dict[str, Tuple[str, int, str]] = {
            "file": ("File XML 01/NTNN", 160, "w"),
            "ky": ("Kỳ KK", 80, "center"),
            "noi_dung": ("Nội dung / Nhà thầu", 200, "w"),
            "dt_gtgt": ("DT GTGT", 100, "e"),
            "thue_gtgt": ("Thuế GTGT", 90, "e"),
            "dt_tndn": ("DT TNDN", 100, "e"),
            "thue_tndn": ("Thuế TNDN", 90, "e"),
            "flag": ("Kiểm tra nhanh tờ khai (Nhóm D)", 220, "w"),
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

    # =========================================================================
    # TAB 2: SỔ TAY KIẾN THỨC PHÁP LUẬT FCT (1998 – 2026)
    # =========================================================================
    def _build_tab_knowledge(self, parent: ttk.Frame) -> None:
        search_bar = ttk.Frame(parent, padding=(8, 8, 8, 4))
        search_bar.pack(fill=tk.X)
        ttk.Label(search_bar, text="Tìm kiếm nhanh kiến thức FCT (VD: bản quyền, lãi vay, DTA, 10%, 2026, Incoterms...):").pack(side=tk.LEFT, padx=(0, 8))
        self.var_kb_search = tk.StringVar(value="")
        ent_s = ttk.Entry(search_bar, textvariable=self.var_kb_search, width=36)
        ent_s.pack(side=tk.LEFT, padx=(0, 6))
        self.var_kb_search.trace_add("write", lambda *_: self._refresh_kb_list())
        ttk.Button(search_bar, text="Xóa lọc", command=lambda: self.var_kb_search.set("")).pack(side=tk.LEFT)

        body = ttk.PanedWindow(parent, orient=tk.HORIZONTAL)
        body.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        left_f = ttk.Frame(body, width=340)
        self.lst_kb = tk.Listbox(left_f, font=("Segoe UI", 9, "bold"), activestyle="none", selectbackground="#1F4E78", selectforeground="white")
        sb_kbl = ttk.Scrollbar(left_f, orient=tk.VERTICAL, command=self.lst_kb.yview)
        self.lst_kb.configure(yscrollcommand=sb_kbl.set)
        self.lst_kb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_kbl.pack(side=tk.RIGHT, fill=tk.Y)
        self.lst_kb.bind("<<ListboxSelect>>", self._on_kb_select)
        body.add(left_f, weight=1)

        right_f = ttk.Frame(body)
        self.txt_kb = tk.Text(right_f, wrap=tk.WORD, font=("Consolas", 10), padx=12, pady=10, bg="#FAFAFA")
        sb_kbr = ttk.Scrollbar(right_f, orient=tk.VERTICAL, command=self.txt_kb.yview)
        self.txt_kb.configure(yscrollcommand=sb_kbr.set)
        self.txt_kb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_kbr.pack(side=tk.RIGHT, fill=tk.Y)
        body.add(right_f, weight=3)

        self._refresh_kb_list()

    def _refresh_kb_list(self) -> None:
        self.filtered_chapters = search_fct_knowledge(self.var_kb_search.get())
        self.lst_kb.delete(0, tk.END)
        for _, title, _ in self.filtered_chapters:
            self.lst_kb.insert(tk.END, title)
        if self.filtered_chapters:
            self.lst_kb.selection_set(0)
            self._show_kb_chapter(0)
        else:
            self.txt_kb.config(state=tk.NORMAL)
            self.txt_kb.delete("1.0", tk.END)
            self.txt_kb.insert("1.0", "Không tìm thấy chuyên đề khớp từ khóa.")
            self.txt_kb.config(state=tk.DISABLED)

    def _on_kb_select(self, _event: object = None) -> None:
        sel = self.lst_kb.curselection()
        if sel:
            self._show_kb_chapter(sel[0])

    def _show_kb_chapter(self, idx: int) -> None:
        if 0 <= idx < len(self.filtered_chapters):
            _, _, content = self.filtered_chapters[idx]
            self.txt_kb.config(state=tk.NORMAL)
            self.txt_kb.delete("1.0", tk.END)
            self.txt_kb.insert("1.0", content.strip())
            self.txt_kb.config(state=tk.DISABLED)

    # =========================================================================
    # TAB 3: MÁY TÍNH NHANH THUẾ FCT (NET / GROSS)
    # =========================================================================
    def _build_tab_calculator(self, parent: ttk.Frame) -> None:
        inp_f = ttk.LabelFrame(parent, text="Nhập thông số giao dịch Nhà thầu nước ngoài", padding=12)
        inp_f.pack(fill=tk.X, padx=12, pady=10)

        self.calc_rules = [r for r in FCT_RULES if not r.is_exempt]
        rule_labels = [f"{r.name} (GTGT {r.vat_rate*100:g}% | TNDN {r.cit_rate*100:g}%)" for r in self.calc_rules]

        ttk.Label(inp_f, text="Ngành nghề (TT 103/2014):").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 8))
        self.var_calc_rule = tk.StringVar(value=rule_labels[3] if len(rule_labels) > 3 else rule_labels[0])
        self.cmb_rule = ttk.Combobox(inp_f, textvariable=self.var_calc_rule, values=rule_labels, width=72, state="readonly")
        self.cmb_rule.grid(row=0, column=1, columnspan=3, sticky="we", pady=4)
        self.cmb_rule.bind("<<ComboboxSelected>>", self._on_calc_rule_change)

        ttk.Label(inp_f, text="Giá trị thanh toán (VND):").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 8))
        self.var_calc_amt = tk.StringVar(value="100000000")
        ttk.Entry(inp_f, textvariable=self.var_calc_amt, width=22).grid(row=1, column=1, sticky="w", pady=4)

        ttk.Label(inp_f, text="Loại hợp đồng:").grid(row=1, column=2, sticky="e", pady=4, padx=(12, 8))
        self.var_calc_mode = tk.StringVar(value="NET")
        m_f = ttk.Frame(inp_f)
        m_f.grid(row=1, column=3, sticky="w")
        ttk.Radiobutton(m_f, text="NET (Bên VN chịu thuế)", variable=self.var_calc_mode, value="NET").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(m_f, text="GROSS (Đã gồm thuế)", variable=self.var_calc_mode, value="GROSS").pack(side=tk.LEFT)

        ttk.Label(inp_f, text="Tỷ lệ % GTGT (có thể sửa):").grid(row=2, column=0, sticky="w", pady=4, padx=(0, 8))
        self.var_calc_vat = tk.StringVar(value="5")
        ttk.Entry(inp_f, textvariable=self.var_calc_vat, width=10).grid(row=2, column=1, sticky="w", pady=4)

        ttk.Label(inp_f, text="Tỷ lệ % TNDN (có thể sửa):").grid(row=2, column=2, sticky="e", pady=4, padx=(12, 8))
        self.var_calc_cit = tk.StringVar(value="5")
        ttk.Entry(inp_f, textvariable=self.var_calc_cit, width=10).grid(row=2, column=3, sticky="w", pady=4)

        ttk.Label(inp_f, text="Số ngày chậm nộp (nếu có):").grid(row=3, column=0, sticky="w", pady=4, padx=(0, 8))
        self.var_calc_days = tk.StringVar(value="0")
        ttk.Entry(inp_f, textvariable=self.var_calc_days, width=10).grid(row=3, column=1, sticky="w", pady=4)

        ttk.Button(inp_f, text="TÍNH THUẾ FCT NGAY", style="Primary.TButton", command=self._run_quick_calc).grid(row=3, column=3, sticky="e", pady=6)

        res_f = ttk.LabelFrame(parent, text="Kết quả tính thuế FCT & Chế tài tham chiếu", padding=8)
        res_f.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 8))
        self.txt_calc_res = tk.Text(res_f, font=("Consolas", 10), bg="#FAFAFA", padx=10, pady=8, height=10)
        sb_calc = ttk.Scrollbar(res_f, orient=tk.VERTICAL, command=self.txt_calc_res.yview)
        self.txt_calc_res.configure(yscrollcommand=sb_calc.set)
        self.txt_calc_res.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_calc.pack(side=tk.RIGHT, fill=tk.Y)
        self._on_calc_rule_change()
        self._run_quick_calc()

    def _on_calc_rule_change(self, _event: object = None) -> None:
        idx = self.cmb_rule.current()
        if 0 <= idx < len(self.calc_rules):
            r = self.calc_rules[idx]
            self.var_calc_vat.set(f"{r.vat_rate * 100:g}")
            self.var_calc_cit.set(f"{r.cit_rate * 100:g}")

    def _run_quick_calc(self) -> None:
        try:
            amt = float(self.var_calc_amt.get().replace(",", "").replace(".", "").strip() or "0")
            vr = float(self.var_calc_vat.get().replace(",", ".").strip() or "0") / 100.0
            cr = float(self.var_calc_cit.get().replace(",", ".").strip() or "0") / 100.0
            days = int(float(self.var_calc_days.get().strip() or "0"))
        except ValueError:
            messagebox.showwarning("Chú ý", "Vui lòng nhập số hợp lệ.")
            return
        mode = self.var_calc_mode.get()
        if mode == "NET":
            dt_g, th_g, dt_t, th_t, tot = calc_fct_net(amt, vr, cr)
        else:
            dt_g, th_g, dt_t, th_t, tot = calc_fct_gross(amt, vr, cr)
        pen20 = round(tot * 0.20)
        late = round(tot * 0.0003 * max(0, days))
        idx = self.cmb_rule.current()
        rule_basis = self.calc_rules[idx].legal_basis if 0 <= idx < len(self.calc_rules) else "TT 103/2014/TT-BTC"

        out = (
            f"=== KẾT QUẢ TÍNH THUẾ NHÀ THẦU ({mode}) ===\n"
            f"• Giá trị hợp đồng đầu vào : {amt:>18,.0f} đ\n"
            f"• Tỷ lệ áp dụng            : GTGT {vr*100:g}%  |  TNDN {cr*100:g}%\n"
            f"------------------------------------------------------\n"
            f"1. Doanh thu tính thuế TNDN: {dt_t:>18,.0f} đ\n"
            f"2. Thuế TNDN nhà thầu      : {th_t:>18,.0f} đ\n"
            f"3. Doanh thu tính thuế GTGT: {dt_g:>18,.0f} đ\n"
            f"4. Thuế GTGT nhà thầu      : {th_g:>18,.0f} đ\n"
            f"======================================================\n"
            f"5. TỔNG THUẾ FCT PHẢI NỘP  : {tot:>18,.0f} đ\n"
            f"------------------------------------------------------\n"
            f"• Phạt khai sai 20% (Đ16 NĐ 125/2020)     : {pen20:>15,.0f} đ\n"
            f"• Tiền chậm nộp 0,03%/ngày ({days} ngày)   : {late:>15,.0f} đ\n"
            f"• Tổng truy thu + phạt + chậm nộp         : {tot + pen20 + late:>15,.0f} đ\n\n"
            f"Căn cứ pháp lý: {rule_basis}"
        )
        self.txt_calc_res.config(state=tk.NORMAL)
        self.txt_calc_res.delete("1.0", tk.END)
        self.txt_calc_res.insert("1.0", out)
        self.txt_calc_res.config(state=tk.DISABLED)

    # =========================================================================
    # LOGIC XỬ LÝ TAB 1
    # =========================================================================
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
