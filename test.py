import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def col_letter_to_idx(col_str: str) -> int:
    """将 Excel 列字母（如 F, H, AA）转换为 0 起始的列索引"""
    col_str = col_str.strip().upper()
    if not col_str:
        raise ValueError("列号不能为空")
    idx = 0
    for ch in col_str:
        if not ("A" <= ch <= "Z"):
            raise ValueError(f"无效的 Excel 列号: {col_str}")
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def clean_numeric(series: pd.Series) -> pd.Series:
    """支持千分位、货币符号及财务括号负数 (1,200.00) / （1,200.00）的数值清洗"""
    s = series.astype(str).str.strip()
    # 兼容半角与全角括号负数
    s = s.str.replace("（", "(", regex=False).str.replace("）", ")", regex=False)
    is_paren_neg = s.str.startswith("(") & s.str.endswith(")")
    s = s.str.lstrip("(").str.rstrip(")")
    for ch in (",", "，", "¥", "￥", "$", " "):
        s = s.str.replace(ch, "", regex=False)
    nums = pd.to_numeric(s, errors="coerce").fillna(0.0)
    return nums.where(~is_paren_neg, -nums)


class SalesAvgPriceApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("销售关联 / 非关联交易均价统计工具（离线版 · 手动勾选关联方）")
        self.root.geometry("1220x820")
        self.root.minsize(1020, 680)

        # 核心数据状态
        self.excel_file_obj = None
        self.df_sales = pd.DataFrame()
        # 存储每个销售方下的购买方统计: {seller: [{"buyer": b, "tx_count": n, "qty": q, "amount": a}, ...]}
        self.seller_buyers_map = {}
        # 用户勾选的关联组合集合: {(seller, buyer), ...}
        self.related_pairs = set()
        self.current_seller = None

        # 统计结果缓存
        self.df_summary = pd.DataFrame()
        self.df_detail_type = pd.DataFrame()
        self.df_audit = pd.DataFrame()

        # 界面变量绑定
        self.sales_path_var = tk.StringVar()
        self.sheet_name_var = tk.StringVar()

        self.col_seller_var = tk.StringVar(value="F")
        self.col_buyer_var = tk.StringVar(value="H")
        self.col_type_var = tk.StringVar(value="L")
        self.col_qty_var = tk.StringVar(value="O")
        self.col_amt_var = tk.StringVar(value="Q")

        self.has_header_var = tk.BooleanVar(value=True)
        self.buyer_search_var = tk.StringVar()
        self.filter_type_var = tk.StringVar(value="全部物品类型")
        self.precision_var = tk.StringVar(value="4")
        self.status_var = tk.StringVar(
            value="就绪：请导入销售数据 Excel 文件（或点击“生成示例销售表”），随后为每个销售方勾选关联购买方。"
        )

        self._setup_style()
        self._build_ui()

    def _setup_style(self):
        style = ttk.Style()
        available_themes = style.theme_names()
        for preferred in ("vista", "aqua", "clam"):
            if preferred in available_themes:
                style.theme_use(preferred)
                break
        style.configure("Treeview", rowheight=25, font=("Microsoft YaHei UI", 9))
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"))
        style.configure("Accent.TButton", font=("Microsoft YaHei UI", 9, "bold"))
        style.configure("Buyer.TCheckbutton", font=("Microsoft YaHei UI", 9))

    def _build_ui(self):
        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # =====================================================================
        # 1. 顶部区：销售数据导入与列映射设置
        # =====================================================================
        top_frame = ttk.LabelFrame(main_frame, text="1. 导入销售数据表与列映射（支持 .xlsx / .xls）", padding=8)
        top_frame.pack(fill=tk.X, pady=(0, 8))

        row1 = ttk.Frame(top_frame)
        row1.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(row1, text="销售数据文件：").pack(side=tk.LEFT)
        ttk.Entry(row1, textvariable=self.sales_path_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 6)
        )
        ttk.Button(row1, text="选择文件...", command=self._select_sales_file).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(row1, text="工作表(Sheet)：").pack(side=tk.LEFT)
        self.sheet_combo = ttk.Combobox(
            row1, textvariable=self.sheet_name_var, state="readonly", width=18
        )
        self.sheet_combo.pack(side=tk.LEFT, padx=(4, 8))
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda e: self.load_and_parse_sales())

        ttk.Button(row1, text="生成示例销售表", command=self.generate_sample_file).pack(side=tk.LEFT)

        row2 = ttk.Frame(top_frame)
        row2.pack(fill=tk.X)

        mapping_items = [
            ("销售方列：", self.col_seller_var),
            ("购买方列：", self.col_buyer_var),
            ("物品类型列：", self.col_type_var),
            ("数量列：", self.col_qty_var),
            ("总金额列：", self.col_amt_var),
        ]
        for label_text, var in mapping_items:
            ttk.Label(row2, text=label_text).pack(side=tk.LEFT)
            ttk.Entry(row2, textvariable=var, width=4, justify=tk.CENTER).pack(
                side=tk.LEFT, padx=(2, 12)
            )

        ttk.Checkbutton(
            row2, text="首行为表头（跳过第1行）", variable=self.has_header_var
        ).pack(side=tk.LEFT, padx=(6, 12))

        ttk.Button(
            row2, text="重新读取解析", command=self.load_and_parse_sales
        ).pack(side=tk.LEFT)

        # =====================================================================
        # 2. 中部与下部采用上下可调分割面板
        # =====================================================================
        paned = ttk.PanedWindow(main_frame, orient=tk.VERTICAL)
        paned.pack(fill=tk.BOTH, expand=True)

        # ---------------------------------------------------------------------
        # 区域 2：按销售方手动勾选关联购买方（左右分栏）
        # ---------------------------------------------------------------------
        rel_frame = ttk.LabelFrame(
            paned,
            text="2. 手动勾选关联购买方（左侧点击销售方 → 右侧勾选有关联的购买方，未勾选默认视为【非关联】）",
            padding=8,
        )
        paned.add(rel_frame, weight=1)

        rel_split = ttk.Frame(rel_frame)
        rel_split.pack(fill=tk.BOTH, expand=True)
        rel_split.columnconfigure(0, weight=4)
        rel_split.columnconfigure(1, weight=6)
        rel_split.rowconfigure(0, weight=1)

        # 左侧：销售方列表
        left_box = ttk.Frame(rel_split)
        left_box.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        left_box.rowconfigure(1, weight=1)
        left_box.columnconfigure(0, weight=1)

        left_header = ttk.Frame(left_box)
        left_header.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Label(left_header, text="销售方列表（点击切换）：", font=("Microsoft YaHei UI", 9, "bold")).pack(
            side=tk.LEFT
        )
        ttk.Button(
            left_header, text="清空全部勾选", command=self._clear_all_selections
        ).pack(side=tk.RIGHT)

        self.tree_sellers = ttk.Treeview(
            left_box,
            columns=("seller", "checked_info", "tx_cnt"),
            show="headings",
            selectmode="browse",
        )
        self.tree_sellers.heading("seller", text="销售方名称")
        self.tree_sellers.heading("checked_info", text="已勾选关联购买方")
        self.tree_sellers.heading("tx_cnt", text="总交易笔数")
        self.tree_sellers.column("seller", width=180, anchor=tk.W)
        self.tree_sellers.column("checked_info", width=115, anchor=tk.CENTER)
        self.tree_sellers.column("tx_cnt", width=85, anchor=tk.E)

        seller_vsb = ttk.Scrollbar(left_box, orient="vertical", command=self.tree_sellers.yview)
        self.tree_sellers.configure(yscrollcommand=seller_vsb.set)
        self.tree_sellers.grid(row=1, column=0, sticky="nsew")
        seller_vsb.grid(row=1, column=1, sticky="ns")
        self.tree_sellers.bind("<<TreeviewSelect>>", self._on_seller_selected)

        # 右侧：当前销售方的购买方复选框列表
        right_box = ttk.Frame(rel_split)
        right_box.grid(row=0, column=1, sticky="nsew")
        right_box.rowconfigure(1, weight=1)
        right_box.columnconfigure(0, weight=1)

        right_toolbar = ttk.Frame(right_box)
        right_toolbar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))

        self.current_seller_label = ttk.Label(
            right_toolbar,
            text="请先导入销售数据文件",
            font=("Microsoft YaHei UI", 9, "bold"),
            foreground="#1D4ED8",
        )
        self.current_seller_label.pack(side=tk.LEFT)

        ttk.Button(
            right_toolbar, text="清空当前", command=self._uncheck_current_seller
        ).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(
            right_toolbar, text="全选当前", command=self._check_all_current_seller
        ).pack(side=tk.RIGHT, padx=(6, 0))

        search_entry = ttk.Entry(right_toolbar, textvariable=self.buyer_search_var, width=16)
        search_entry.pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Label(right_toolbar, text="筛选购买方：").pack(side=tk.RIGHT)
        self.buyer_search_var.trace_add("write", lambda *args: self._render_buyer_checkboxes())

        # 可滚动复选框画布容器
        canvas_container = ttk.Frame(right_box, relief=tk.SOLID, borderwidth=1)
        canvas_container.grid(row=1, column=0, sticky="nsew")
        canvas_container.rowconfigure(0, weight=1)
        canvas_container.columnconfigure(0, weight=1)

        self.buyer_canvas = tk.Canvas(canvas_container, bg="#FFFFFF", highlightthickness=0)
        buyer_vsb = ttk.Scrollbar(canvas_container, orient="vertical", command=self.buyer_canvas.yview)
        self.buyer_inner_frame = tk.Frame(self.buyer_canvas, bg="#FFFFFF")

        self.buyer_inner_frame.bind(
            "<Configure>",
            lambda e: self.buyer_canvas.configure(scrollregion=self.buyer_canvas.bbox("all")),
        )
        self.buyer_canvas_window = self.buyer_canvas.create_window(
            (0, 0), window=self.buyer_inner_frame, anchor="nw"
        )
        self.buyer_canvas.bind(
            "<Configure>",
            lambda e: self.buyer_canvas.itemconfig(self.buyer_canvas_window, width=e.width),
        )
        self.buyer_canvas.configure(yscrollcommand=buyer_vsb.set)

        self.buyer_canvas.grid(row=0, column=0, sticky="nsew")
        buyer_vsb.grid(row=0, column=1, sticky="ns")

        # 鼠标滚轮支持（仅在光标位于右侧购买方列表时激活）
        self.buyer_canvas.bind("<Enter>", self._bind_mousewheel)
        self.buyer_canvas.bind("<Leave>", self._unbind_mousewheel)

        # ---------------------------------------------------------------------
        # 区域 3：均价计算结果展示与导出
        # ---------------------------------------------------------------------
        res_frame = ttk.LabelFrame(
            paned,
            text="3. 关联与非关联交易均价统计结果（均价 = 符合条件的交易总金额之和 ÷ 数量之和）",
            padding=8,
        )
        paned.add(res_frame, weight=2)

        filter_bar = ttk.Frame(res_frame)
        filter_bar.pack(fill=tk.X, pady=(0, 6))

        ttk.Button(
            filter_bar,
            text="导出统计结果到 Excel",
            style="Accent.TButton",
            command=self.export_results,
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(filter_bar, text="按物品类型(L列)筛选：").pack(side=tk.LEFT)
        self.type_combo = ttk.Combobox(
            filter_bar,
            textvariable=self.filter_type_var,
            state="readonly",
            width=20,
            values=["全部物品类型"],
        )
        self.type_combo.pack(side=tk.LEFT, padx=(4, 14))
        self.type_combo.bind("<<ComboboxSelected>>", lambda e: self.recalculate_and_render())

        ttk.Label(filter_bar, text="均价小数位：").pack(side=tk.LEFT)
        prec_combo = ttk.Combobox(
            filter_bar,
            textvariable=self.precision_var,
            state="readonly",
            width=5,
            values=["2", "4", "6"],
        )
        prec_combo.pack(side=tk.LEFT, padx=(4, 0))
        prec_combo.bind("<<ComboboxSelected>>", lambda e: self.recalculate_and_render())

        # 多视图结果标签页
        self.notebook = ttk.Notebook(res_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        tab1 = ttk.Frame(self.notebook, padding=2)
        self.notebook.add(tab1, text="  按销售方汇总均价  ")
        self.tree_summary = self._create_treeview(
            tab1,
            columns=[
                "销售方",
                "关联购买方数",
                "关联交易笔数",
                "关联总数量",
                "关联总金额",
                "关联均价",
                "非关联购买方数",
                "非关联交易笔数",
                "非关联总数量",
                "非关联总金额",
                "非关联均价",
                "均价差异率",
            ],
        )

        tab2 = ttk.Frame(self.notebook, padding=2)
        self.notebook.add(tab2, text="  按销售方 + 物品类型(L列)明细  ")
        self.tree_detail = self._create_treeview(
            tab2,
            columns=[
                "销售方",
                "物品类型",
                "关联交易笔数",
                "关联总数量",
                "关联总金额",
                "关联均价",
                "非关联交易笔数",
                "非关联总数量",
                "非关联总金额",
                "非关联均价",
                "均价差异率",
            ],
        )

        tab3 = ttk.Frame(self.notebook, padding=2)
        self.notebook.add(tab3, text="  逐笔交易关系核对明细  ")
        self.tree_audit = self._create_treeview(
            tab3,
            columns=["原始行号", "销售方", "购买方", "物品类型", "数量", "总金额", "单笔折算单价", "关系判定"],
        )

        # 底部状态栏
        status_bar = ttk.Label(
            main_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W, padding=(6, 3)
        )
        status_bar.pack(fill=tk.X, pady=(6, 0))

    def _create_treeview(self, parent, columns):
        container = ttk.Frame(parent)
        container.pack(fill=tk.BOTH, expand=True)

        tree = ttk.Treeview(container, columns=columns, show="headings")
        vsb = ttk.Scrollbar(container, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(container, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        for col in columns:
            tree.heading(col, text=col)
            anchor = tk.W if col in {"销售方", "购买方", "物品类型", "关系判定"} else tk.E
            width = 145 if col in {"销售方", "购买方", "物品类型"} else 108
            tree.column(col, width=width, anchor=anchor)

        return tree

    def _bind_mousewheel(self, event):
        self.buyer_canvas.bind_all("<MouseWheel>", self._on_mousewheel)
        self.buyer_canvas.bind_all("<Button-4>", self._on_mousewheel)
        self.buyer_canvas.bind_all("<Button-5>", self._on_mousewheel)

    def _unbind_mousewheel(self, event):
        self.buyer_canvas.unbind_all("<MouseWheel>")
        self.buyer_canvas.unbind_all("<Button-4>")
        self.buyer_canvas.unbind_all("<Button-5>")

    def _on_mousewheel(self, event):
        if event.num == 4:
            self.buyer_canvas.yview_scroll(-1, "units")
        elif event.num == 5:
            self.buyer_canvas.yview_scroll(1, "units")
        else:
            self.buyer_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    # =========================================================================
    # 数据加载与销售方-购买方分组提取
    # =========================================================================
    def _select_sales_file(self):
        path = filedialog.askopenfilename(
            title="选择销售数据 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.sales_path_var.set(path)
        try:
            self.excel_file_obj = pd.ExcelFile(path)
            sheets = self.excel_file_obj.sheet_names
            self.sheet_combo["values"] = sheets
            if sheets:
                self.sheet_name_var.set(sheets[0])
            self.load_and_parse_sales()
        except Exception as e:
            messagebox.showerror("读取失败", f"无法打开 Excel 文件：\n{e}")

    def load_and_parse_sales(self):
        sales_path = self.sales_path_var.get().strip()
        if not sales_path or not os.path.exists(sales_path):
            messagebox.showwarning("提示", "请先选择有效的【销售数据文件】！")
            return

        try:
            idx_seller = col_letter_to_idx(self.col_seller_var.get())
            idx_buyer = col_letter_to_idx(self.col_buyer_var.get())
            idx_type = col_letter_to_idx(self.col_type_var.get())
            idx_qty = col_letter_to_idx(self.col_qty_var.get())
            idx_amt = col_letter_to_idx(self.col_amt_var.get())
            max_idx = max(idx_seller, idx_buyer, idx_type, idx_qty, idx_amt)

            header_opt = 0 if self.has_header_var.get() else None
            sheet_to_read = self.sheet_name_var.get() or 0
            df_raw = pd.read_excel(sales_path, sheet_name=sheet_to_read, header=header_opt)

            if df_raw.shape[1] <= max_idx:
                raise ValueError(
                    f"当前工作表共有 {df_raw.shape[1]} 列，不足以读取指定的第 {max_idx + 1} 列！"
                )

            start_excel_row = 2 if self.has_header_var.get() else 1
            df = pd.DataFrame(
                {
                    "原始行号": range(start_excel_row, start_excel_row + len(df_raw)),
                    "销售方": df_raw.iloc[:, idx_seller].fillna("").astype(str).str.strip(),
                    "购买方": df_raw.iloc[:, idx_buyer].fillna("").astype(str).str.strip(),
                    "物品类型": df_raw.iloc[:, idx_type].fillna("未分类").astype(str).str.strip(),
                    "数量": clean_numeric(df_raw.iloc[:, idx_qty]),
                    "总金额": clean_numeric(df_raw.iloc[:, idx_amt]),
                }
            )

            # 过滤掉销售方为空的空行
            df = df[df["销售方"] != ""].copy()
            df.loc[df["购买方"] == "", "购买方"] = "(未填购买方)"
            df.loc[df["物品类型"] == "", "物品类型"] = "未分类"

            self.df_sales = df
            self.related_pairs.clear()
            self.buyer_search_var.set("")

            # 按销售方汇总其所有购买方信息
            self.seller_buyers_map = {}
            for seller, grp in df.groupby("销售方", sort=True):
                buyer_list = []
                for buyer, b_grp in grp.groupby("购买方", sort=True):
                    buyer_list.append(
                        {
                            "buyer": buyer,
                            "tx_count": len(b_grp),
                            "qty": float(b_grp["数量"].sum()),
                            "amount": float(b_grp["总金额"].sum()),
                        }
                    )
                self.seller_buyers_map[seller] = buyer_list

            # 更新物品类型下拉框
            item_types = ["全部物品类型"] + sorted(df["物品类型"].unique().tolist())
            self.type_combo["values"] = item_types
            self.filter_type_var.set("全部物品类型")

            # 刷新左侧销售方列表并默认选中第一个
            self._refresh_seller_tree(select_first=True)
            self.recalculate_and_render()

            self.status_var.set(
                f"解析成功：共读取 {len(df)} 条交易，识别出 {len(self.seller_buyers_map)} 个销售方。请在中间区域为各销售方勾选关联购买方。"
            )
        except Exception as e:
            messagebox.showerror("解析出错", f"读取销售数据时发生错误：\n{e}")

    # =========================================================================
    # 销售方与购买方手动勾选交互逻辑
    # =========================================================================
    def _refresh_seller_tree(self, select_first=False):
        selected_id = self.current_seller
        self.tree_sellers.delete(*self.tree_sellers.get_children())

        sellers = list(self.seller_buyers_map.keys())
        for seller in sellers:
            buyers = self.seller_buyers_map[seller]
            total_b = len(buyers)
            checked_b = sum(1 for item in buyers if (seller, item["buyer"]) in self.related_pairs)
            total_tx = sum(item["tx_count"] for item in buyers)
            self.tree_sellers.insert(
                "",
                tk.END,
                iid=seller,
                values=(seller, f"{checked_b} / {total_b} 家", total_tx),
            )

        if not sellers:
            self.current_seller = None
            self._render_buyer_checkboxes()
            return

        if select_first or selected_id not in self.seller_buyers_map:
            target = sellers[0]
        else:
            target = selected_id

        self.tree_sellers.selection_set(target)
        self.tree_sellers.focus(target)
        self.current_seller = target
        self._render_buyer_checkboxes()

    def _on_seller_selected(self, event):
        sel = self.tree_sellers.selection()
        if not sel:
            return
        seller = sel[0]
        if seller != self.current_seller:
            self.current_seller = seller
            self._render_buyer_checkboxes()

    def _render_buyer_checkboxes(self):
        for widget in self.buyer_inner_frame.winfo_children():
            widget.destroy()

        if not self.current_seller or self.current_seller not in self.seller_buyers_map:
            self.current_seller_label.config(text="请先导入销售数据文件")
            tk.Label(
                self.buyer_inner_frame,
                text="暂无数据，请点击上方“选择文件...”导入销售数据 Excel",
                bg="#FFFFFF",
                fg="#64748B",
                font=("Microsoft YaHei UI", 9),
                pady=30,
            ).pack()
            return

        seller = self.current_seller
        buyers = self.seller_buyers_map[seller]
        checked_cnt = sum(1 for item in buyers if (seller, item["buyer"]) in self.related_pairs)
        self.current_seller_label.config(
            text=f"当前销售方：【{seller}】（已勾选 {checked_cnt}/{len(buyers)} 家为关联方）"
        )

        keyword = self.buyer_search_var.get().strip().lower()
        filtered_buyers = [
            b for b in buyers if not keyword or keyword in b["buyer"].lower()
        ]

        if not filtered_buyers:
            tk.Label(
                self.buyer_inner_frame,
                text="没有匹配筛选关键词的购买方",
                bg="#FFFFFF",
                fg="#64748B",
                font=("Microsoft YaHei UI", 9),
                pady=20,
            ).pack()
            return

        for idx, item in enumerate(filtered_buyers):
            buyer = item["buyer"]
            is_checked = (seller, buyer) in self.related_pairs
            var = tk.BooleanVar(value=is_checked)

            row_bg = "#FFFBEB" if is_checked else ("#FFFFFF" if idx % 2 == 0 else "#F8FAFC")
            row_frame = tk.Frame(self.buyer_inner_frame, bg=row_bg, pady=5, padx=8)
            row_frame.pack(fill=tk.X, expand=True)

            cb = tk.Checkbutton(
                row_frame,
                text=buyer,
                variable=var,
                bg=row_bg,
                activebackground=row_bg,
                font=("Microsoft YaHei UI", 9, "bold" if is_checked else "normal"),
                fg="#92400E" if is_checked else "#1E293B",
                anchor="w",
                cursor="hand2",
                command=lambda s=seller, b=buyer, v=var: self._on_buyer_toggled(s, b, v.get()),
            )
            cb.pack(side=tk.LEFT, fill=tk.X, expand=True)

            tag_text = "【关联】" if is_checked else "非关联"
            tag_fg = "#B45309" if is_checked else "#64748B"
            info_text = (
                f"{tag_text}  |  交易 {item['tx_count']} 笔  |  "
                f"数量: {item['qty']:,.2f}  |  金额: {item['amount']:,.2f}"
            )
            info_lbl = tk.Label(
                row_frame,
                text=info_text,
                bg=row_bg,
                fg=tag_fg,
                font=("Microsoft YaHei UI", 8),
            )
            info_lbl.pack(side=tk.RIGHT)
            # 点击右侧统计文字也可切换勾选状态
            info_lbl.bind(
                "<Button-1>",
                lambda e, s=seller, b=buyer, v=var: self._toggle_from_label(s, b, v),
            )

    def _toggle_from_label(self, seller: str, buyer: str, var: tk.BooleanVar):
        new_val = not var.get()
        var.set(new_val)
        self._on_buyer_toggled(seller, buyer, new_val)

    def _on_buyer_toggled(self, seller: str, buyer: str, checked: bool):
        if checked:
            self.related_pairs.add((seller, buyer))
        else:
            self.related_pairs.discard((seller, buyer))

        self._refresh_seller_tree(select_first=False)
        self.recalculate_and_render()

    def _check_all_current_seller(self):
        if not self.current_seller or self.current_seller not in self.seller_buyers_map:
            return
        seller = self.current_seller
        for item in self.seller_buyers_map[seller]:
            self.related_pairs.add((seller, item["buyer"]))
        self._refresh_seller_tree(select_first=False)
        self.recalculate_and_render()

    def _uncheck_current_seller(self):
        if not self.current_seller or self.current_seller not in self.seller_buyers_map:
            return
        seller = self.current_seller
        for item in self.seller_buyers_map[seller]:
            self.related_pairs.discard((seller, item["buyer"]))
        self._refresh_seller_tree(select_first=False)
        self.recalculate_and_render()

    def _clear_all_selections(self):
        if not self.related_pairs:
            return
        self.related_pairs.clear()
        self._refresh_seller_tree(select_first=False)
        self.recalculate_and_render()

    # =========================================================================
    # 核心加权均价计算引擎
    # =========================================================================
    def recalculate_and_render(self):
        if self.df_sales.empty:
            return

        prec = int(self.precision_var.get() or 4)
        df = self.df_sales.copy()

        # 根据用户勾选状态标记每笔交易为“关联”或“非关联”
        df["关系判定"] = [
            "关联" if (s, b) in self.related_pairs else "非关联"
            for s, b in zip(df["销售方"], df["购买方"])
        ]
        df["单笔折算单价"] = df.apply(
            lambda r: round(r["总金额"] / r["数量"], prec) if r["数量"] != 0 else None,
            axis=1,
        )

        # 按物品类型筛选
        selected_type = self.filter_type_var.get()
        if selected_type and selected_type != "全部物品类型":
            df_filtered = df[df["物品类型"] == selected_type].copy()
        else:
            df_filtered = df.copy()

        self.df_audit = df_filtered

        # 1. 按销售方汇总
        self.df_summary = self._aggregate_by_group(df_filtered, ["销售方"], prec, include_buyer_cnt=True)
        summary_cols = [
            "销售方",
            "关联购买方数",
            "关联交易笔数",
            "关联总数量",
            "关联总金额",
            "关联均价",
            "非关联购买方数",
            "非关联交易笔数",
            "非关联总数量",
            "非关联总金额",
            "非关联均价",
            "均价差异率",
        ]
        self._populate_tree(self.tree_summary, self.df_summary[summary_cols], prec)

        # 2. 按销售方 + 物品类型明细
        self.df_detail_type = self._aggregate_by_group(
            df_filtered, ["销售方", "物品类型"], prec, include_buyer_cnt=False
        )
        detail_cols = [
            "销售方",
            "物品类型",
            "关联交易笔数",
            "关联总数量",
            "关联总金额",
            "关联均价",
            "非关联交易笔数",
            "非关联总数量",
            "非关联总金额",
            "非关联均价",
            "均价差异率",
        ]
        self._populate_tree(self.tree_detail, self.df_detail_type[detail_cols], prec)

        # 3. 逐笔交易核对明细
        audit_cols = ["原始行号", "销售方", "购买方", "物品类型", "数量", "总金额", "单笔折算单价", "关系判定"]
        self._populate_tree(self.tree_audit, df_filtered[audit_cols], prec)

        rel_tx_cnt = int((df_filtered["关系判定"] == "关联").sum())
        nonrel_tx_cnt = int((df_filtered["关系判定"] == "非关联").sum())
        self.status_var.set(
            f"统计已实时更新：当前筛选范围内共 {len(df_filtered)} 笔交易（其中关联 {rel_tx_cnt} 笔，非关联 {nonrel_tx_cnt} 笔）。"
        )

    def _aggregate_by_group(
        self, df_sub: pd.DataFrame, group_cols: list, prec: int, include_buyer_cnt: bool = False
    ) -> pd.DataFrame:
        if df_sub.empty:
            return pd.DataFrame()

        base_groups = df_sub[group_cols].drop_duplicates().sort_values(by=group_cols)

        rel_sub = df_sub[df_sub["关系判定"] == "关联"]
        nonrel_sub = df_sub[df_sub["关系判定"] == "非关联"]

        rel_agg = rel_sub.groupby(group_cols, as_index=False).agg(
            关联购买方数=("购买方", "nunique"),
            关联交易笔数=("数量", "count"),
            关联总数量=("数量", "sum"),
            关联总金额=("总金额", "sum"),
        )

        nonrel_agg = nonrel_sub.groupby(group_cols, as_index=False).agg(
            非关联购买方数=("购买方", "nunique"),
            非关联交易笔数=("数量", "count"),
            非关联总数量=("数量", "sum"),
            非关联总金额=("总金额", "sum"),
        )

        res = base_groups.merge(rel_agg, on=group_cols, how="left").merge(
            nonrel_agg, on=group_cols, how="left"
        )

        zero_cols = [
            "关联购买方数",
            "关联交易笔数",
            "关联总数量",
            "关联总金额",
            "非关联购买方数",
            "非关联交易笔数",
            "非关联总数量",
            "非关联总金额",
        ]
        for col in zero_cols:
            res[col] = res[col].fillna(0)

        for int_col in ["关联购买方数", "关联交易笔数", "非关联购买方数", "非关联交易笔数"]:
            res[int_col] = res[int_col].astype(int)

        # 加权均价 = 符合条件的交易总金额之和 / 数量之和
        res["关联均价"] = res.apply(
            lambda r: round(r["关联总金额"] / r["关联总数量"], prec) if r["关联总数量"] != 0 else None,
            axis=1,
        )
        res["非关联均价"] = res.apply(
            lambda r: round(r["非关联总金额"] / r["非关联总数量"], prec) if r["非关联总数量"] != 0 else None,
            axis=1,
        )

        def calc_diff_rate(r):
            if pd.notna(r["关联均价"]) and pd.notna(r["非关联均价"]) and r["非关联均价"] != 0:
                rate = (r["关联均价"] - r["非关联均价"]) / r["非关联均价"] * 100
                return f"{rate:+.2f}%"
            return "-"

        res["均价差异率"] = res.apply(calc_diff_rate, axis=1)

        for num_col in ["关联总数量", "关联总金额", "非关联总数量", "非关联总金额"]:
            res[num_col] = res[num_col].round(4)

        if not include_buyer_cnt:
            res = res.drop(columns=["关联购买方数", "非关联购买方数"])

        return res

    @staticmethod
    def _populate_tree(tree: ttk.Treeview, df: pd.DataFrame, prec: int):
        tree.delete(*tree.get_children())
        if df.empty:
            return
        avg_cols = {"关联均价", "非关联均价", "单笔折算单价"}
        for _, row in df.iterrows():
            vals = []
            for col in df.columns:
                v = row[col]
                if pd.isna(v) or v is None:
                    vals.append("-")
                elif isinstance(v, float):
                    if col in avg_cols:
                        vals.append(f"{v:,.{prec}f}")
                    else:
                        vals.append(f"{v:,.4f}".rstrip("0").rstrip("."))
                else:
                    vals.append(v)
            tree.insert("", tk.END, values=vals)

    # =========================================================================
    # 结果导出与示例文件生成
    # =========================================================================
    def export_results(self):
        if self.df_summary.empty:
            messagebox.showinfo("提示", "当前没有可导出的统计结果，请先导入销售数据。")
            return

        save_path = filedialog.asksaveasfilename(
            title="保存统计结果 Excel",
            defaultextension=".xlsx",
            initialfile="销售关联与非关联均价统计结果.xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
        )
        if not save_path:
            return

        try:
            # 整理关联关系勾选清单 Sheet
            rel_records = []
            for seller, buyers in self.seller_buyers_map.items():
                for item in buyers:
                    b = item["buyer"]
                    rel_records.append(
                        {
                            "销售方": seller,
                            "购买方": b,
                            "勾选关系判定": "关联" if (seller, b) in self.related_pairs else "非关联",
                            "交易笔数": item["tx_count"],
                            "交易总数量": round(item["qty"], 4),
                            "交易总金额": round(item["amount"], 4),
                        }
                    )
            df_rel_export = pd.DataFrame(rel_records)

            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                self.df_summary.to_excel(writer, sheet_name="销售方均价汇总", index=False)
                self.df_detail_type.to_excel(writer, sheet_name="按销售方及物品类型明细", index=False)
                df_rel_export.to_excel(writer, sheet_name="关联购买方勾选清单", index=False)
                self.df_audit.to_excel(writer, sheet_name="逐笔交易核对明细", index=False)

                header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
                header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
                body_font = Font(name="微软雅黑", size=10)
                thin_side = Side(border_style="thin", color="D9D9D9")
                border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

                for sheet_name, ws in writer.sheets.items():
                    ws.freeze_panes = "A2"
                    ws.row_dimensions[1].height = 24
                    for r_idx, row in enumerate(ws.iter_rows(), start=1):
                        for cell in row:
                            cell.border = border
                            if r_idx == 1:
                                cell.font = header_font
                                cell.fill = header_fill
                                cell.alignment = Alignment(horizontal="center", vertical="center")
                            else:
                                cell.font = body_font
                                if isinstance(cell.value, float):
                                    cell.number_format = "#,##0.0000"

                    for col in ws.columns:
                        max_len = 0
                        col_letter = col[0].column_letter
                        for cell in col:
                            val_str = str(cell.value or "")
                            width = sum(2.1 if ord(ch) > 127 else 1.1 for ch in val_str)
                            if width > max_len:
                                max_len = width
                        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 42)

            messagebox.showinfo("导出成功", f"统计结果（含 4 个工作表）已保存至：\n{save_path}")
        except Exception as e:
            messagebox.showerror("导出失败", f"保存 Excel 文件时出错：\n{e}")

    def generate_sample_file(self):
        """生成符合 F/H/L/O/Q 列结构的示例销售数据文件并自动加载"""
        target_dir = filedialog.askdirectory(title="选择存放示例销售 Excel 文件的文件夹")
        if not target_dir:
            return

        try:
            sales_file = os.path.join(target_dir, "示例_销售数据表.xlsx")

            # 构造 17 列（A 到 Q）示例销售数据：
            # F(第6列)=销售方, H(第8列)=购买方, L(第12列)=物品类型, O(第15列)=数量, Q(第17列)=总金额
            headers = [f"占位列_{chr(65 + i)}" for i in range(17)]
            headers[0] = "订单编号(A列)"
            headers[5] = "销售方(F列)"
            headers[7] = "购买方(H列)"
            headers[11] = "物品类型(L列)"
            headers[14] = "数量(O列)"
            headers[16] = "每笔交易总金额(Q列)"

            sample_rows = [
                ("华东精密制造有限公司", "星辰控股集团", "钢材", 100, 500000.00),
                ("华东精密制造有限公司", "星辰控股集团", "钢材", 300, 1420000.00),
                ("华东精密制造有限公司", "星辰控股集团", "铝合金", 50, 900000.00),
                ("华东精密制造有限公司", "远洋重工股份", "钢材", 200, 1040000.00),
                ("华东精密制造有限公司", "宏达机械厂", "钢材", 150, 780000.00),
                ("华东精密制造有限公司", "远洋重工股份", "铝合金", 80, 1520000.00),
                ("华南智造科技股份", "创想电子有限公司", "芯片模组", 1000, 250000.00),
                ("华南智造科技股份", "创想电子有限公司", "芯片模组", 2000, 470000.00),
                ("华南智造科技股份", "蓝海供应链", "芯片模组", 500, 140000.00),
                ("华南智造科技股份", "蓝海供应链", "传感器", 800, 120000.00),
                ("西部新材料集团", "北方建设集团", "复合材料", 60, 360000.00),
                ("西部新材料集团", "北方建设集团", "复合材料", 40, 260000.00),
            ]

            data = []
            for idx, (s, b, t, q, amt) in enumerate(sample_rows, start=1):
                row = [""] * 17
                row[0] = f"SO-2026-{idx:04d}"
                row[5] = s
                row[7] = b
                row[11] = t
                row[14] = q
                row[16] = amt
                data.append(row)

            df_sales_sample = pd.DataFrame(data, columns=headers)
            df_sales_sample.to_excel(sales_file, index=False)

            self.sales_path_var.set(sales_file)
            self.excel_file_obj = pd.ExcelFile(sales_file)
            self.sheet_combo["values"] = self.excel_file_obj.sheet_names
            self.sheet_name_var.set(self.excel_file_obj.sheet_names[0])
            self.load_and_parse_sales()

            messagebox.showinfo(
                "生成并加载成功",
                f"示例销售表已生成并加载：\n{sales_file}\n\n请在中间区域为各销售方勾选关联购买方（例如勾选“星辰控股集团”、“创想电子有限公司”）。",
            )
        except Exception as e:
            messagebox.showerror("生成失败", f"生成示例文件时出错：\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = SalesAvgPriceApp(root)
    root.mainloop()