import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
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


def format_num_compact(val: float, max_decimals: int = 4) -> str:
    """将浮点数格式化为带千分位的紧凑字符串（自动去除尾部多余 0 和 -0）"""
    if abs(val) < 1e-12:
        val = 0.0
    s = f"{val:,.{max_decimals}f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def clean_numeric_with_stats(series: pd.Series):
    """
    支持千分位、货币符号、货币前缀及财务括号负数 (1,200.00) / （1,200.00）的数值清洗。
    返回 (清洗后的 float Series, 无法解析为数字的非空单元格数量)。
    """
    raw_str = series.fillna("").astype(str).str.strip()
    non_empty_mask = raw_str != ""
    # 兼容半角与全角括号、全角负号；先清除货币符号、空白符与千分位再识别括号负数
    s = (
        raw_str.str.replace("（", "(", regex=False)
        .str.replace("）", ")", regex=False)
        .str.replace("－", "-", regex=False)
    )
    for ch in (",", "，", "¥", "￥", "$", "RMB", "CNY", "rmb", "cny", " ", "\u3000", "\xa0", "\t", "\r", "\n"):
        s = s.str.replace(ch, "", regex=False)
    is_paren_neg = s.str.startswith("(") & s.str.endswith(")")
    s = s.str.lstrip("(").str.rstrip(")")
    parsed = pd.to_numeric(s, errors="coerce")
    invalid_cnt = int((non_empty_mask & parsed.isna()).sum())
    nums = parsed.replace([float("inf"), float("-inf")], 0.0).fillna(0.0).astype(float)
    return nums.where(~is_paren_neg, -nums), invalid_cnt


def clean_numeric(series: pd.Series) -> pd.Series:
    """数值清洗快捷封装"""
    nums, _ = clean_numeric_with_stats(series)
    return nums


def clean_text_value(val) -> str:
    """清洗文本字段，去除首尾空格及不可见零宽字符"""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except TypeError:
        pass
    s = str(val)
    for ch in ("\u200b", "\u200c", "\u200d", "\ufeff"):
        s = s.replace(ch, "")
    return s.strip()


TOTAL_ROW_KEYWORDS = {"合计", "总计", "小计", "合 计", "总 计", "小 计", "total", "subtotal"}


class SalesAvgPriceApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("销售关联 / 非关联交易均价统计工具（离线版 · 手动勾选关联方）")
        # 适配 Win7 常见的 1366x768 等中小分辨率屏幕
        self.root.geometry("1160x710")
        self.root.minsize(980, 600)

        # 核心数据状态
        self._last_loaded_source = None
        self._last_parse_skip_str = ""
        self._last_sheet_max_row = 0
        self.df_sales = pd.DataFrame()
        # 存储每个销售方下的购买方统计: {seller: [{"buyer": b, "tx_count": n, "qty": q, "amount": a}, ...]}
        self.seller_buyers_map = {}
        # Treeview 安全 IID 双向映射，避免销售方名称含特殊字符引发 Tcl 异常
        self.seller_iid_to_name = {}
        self.seller_name_to_iid = {}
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

        # 数据起始行（默认第 2 行，即第 1 行为表头）
        self.start_row_var = tk.StringVar(value="2")
        self.ignore_hidden_rows_var = tk.BooleanVar(value=True)
        self.skip_total_rows_var = tk.BooleanVar(value=True)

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
                side=tk.LEFT, padx=(2, 7)
            )

        ttk.Label(row2, text="起始行：").pack(side=tk.LEFT, padx=(2, 0))
        ttk.Spinbox(
            row2, from_=1, to=9999, textvariable=self.start_row_var, width=5, justify=tk.CENTER
        ).pack(side=tk.LEFT, padx=(2, 10))

        ttk.Checkbutton(
            row2, text="忽略隐藏/筛选行", variable=self.ignore_hidden_rows_var
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Checkbutton(
            row2, text="过滤合计/总计行", variable=self.skip_total_rows_var
        ).pack(side=tk.LEFT, padx=(0, 10))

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
        self.seller_list_header_label = ttk.Label(
            left_header, text="销售方列表（点击切换）：", font=("Microsoft YaHei UI", 9, "bold")
        )
        self.seller_list_header_label.pack(side=tk.LEFT)
        ttk.Button(
            left_header, text="清空全部勾选", command=self._clear_all_selections
        ).pack(side=tk.RIGHT)

        self.tree_sellers = ttk.Treeview(
            left_box,
            columns=("seller", "checked_info", "tx_cnt", "qty_sum"),
            show="headings",
            selectmode="browse",
        )
        self.tree_sellers.heading("seller", text="销售方名称")
        self.tree_sellers.heading("checked_info", text="已勾选关联方")
        self.tree_sellers.heading("tx_cnt", text="交易笔数")
        self.tree_sellers.heading("qty_sum", text="交易总数量")
        self.tree_sellers.column("seller", width=155, anchor=tk.W)
        self.tree_sellers.column("checked_info", width=95, anchor=tk.CENTER)
        self.tree_sellers.column("tx_cnt", width=72, anchor=tk.E)
        self.tree_sellers.column("qty_sum", width=90, anchor=tk.E)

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

        self.btn_uncheck_current = ttk.Button(
            right_toolbar, text="清空当前", command=self._uncheck_current_seller
        )
        self.btn_uncheck_current.pack(side=tk.RIGHT, padx=(4, 0))

        self.btn_check_all_current = ttk.Button(
            right_toolbar, text="全选当前", command=self._check_all_current_seller
        )
        self.btn_check_all_current.pack(side=tk.RIGHT, padx=(6, 0))

        ttk.Button(
            right_toolbar, text="✕", width=3, command=lambda: self.buyer_search_var.set("")
        ).pack(side=tk.RIGHT, padx=(2, 0))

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

        # 鼠标滚轮支持（绑定在外层容器，避免鼠标移入子复选框时滚动失效）
        canvas_container.bind("<Enter>", self._bind_mousewheel)
        canvas_container.bind("<Leave>", self._unbind_mousewheel)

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

        tree.tag_configure("total_row", background="#EFF6FF", font=("Microsoft YaHei UI", 9, "bold"))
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
        elif getattr(event, "delta", 0) != 0:
            step = int(-1 * (event.delta / 120))
            if step == 0:
                step = -1 if event.delta > 0 else 1
            self.buyer_canvas.yview_scroll(step, "units")

    # =========================================================================
    # 数据加载与销售方-购买方分组提取
    # =========================================================================
    def _get_sheet_names(self, path: str) -> list:
        """读取工作表名称列表并立即关闭文件句柄，避免锁定 Excel 文件"""
        ext = os.path.splitext(path)[1].lower()
        if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                return list(wb.sheetnames)
            finally:
                wb.close()
        with pd.ExcelFile(path) as ef:
            return list(ef.sheet_names)

    def _select_sales_file(self):
        path = filedialog.askopenfilename(
            title="选择销售数据 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xls *.xlsm"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.sales_path_var.set(path)
        try:
            sheets = self._get_sheet_names(path)
            self.sheet_combo["values"] = sheets
            if sheets:
                self.sheet_name_var.set(sheets[0])
            self.load_and_parse_sales()
        except Exception as e:
            messagebox.showerror("读取失败", f"无法打开 Excel 文件：\n{e}")

    def _read_sales_rows(
        self,
        sales_path: str,
        sheet_to_read: str,
        start_row: int,
        idx_seller: int,
        idx_buyer: int,
        idx_type: int,
        idx_qty: int,
        idx_amt: int,
    ):
        """
        读取原始行并保留真实的 Excel 行号：
        - .xlsx/.xlsm 使用 openpyxl 直接读取真实物理行号及行隐藏状态
        - .xls 使用 pandas(header=None) 兼容读取
        """
        max_idx = max(idx_seller, idx_buyer, idx_type, idx_qty, idx_amt)
        ext = os.path.splitext(sales_path)[1].lower()
        ignore_hidden = self.ignore_hidden_rows_var.get()
        skip_total = self.skip_total_rows_var.get()

        records = []
        stats = {
            "total_scanned": 0,
            "skipped_hidden": 0,
            "skipped_empty": 0,
            "skipped_total": 0,
            "invalid_qty": 0,
            "invalid_amt": 0,
            "sheet_max_row": 0,
        }

        if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            wb = openpyxl.load_workbook(sales_path, data_only=True, read_only=False)
            try:
                ws = wb[sheet_to_read] if (sheet_to_read and sheet_to_read in wb.sheetnames) else wb.active
                stats["sheet_max_row"] = ws.max_row or 0
                if (ws.max_column or 0) <= max_idx:
                    raise ValueError(
                        f"当前工作表共有 {ws.max_column or 0} 列，不足以读取指定的第 {max_idx + 1} 列！"
                    )
                if start_row <= stats["sheet_max_row"]:
                    row_iter = ws.iter_rows(
                        min_row=start_row,
                        max_row=stats["sheet_max_row"],
                        min_col=1,
                        max_col=max_idx + 1,
                        values_only=True,
                    )
                    for row_idx, row_vals in enumerate(row_iter, start=start_row):
                        stats["total_scanned"] += 1
                        dim = ws.row_dimensions.get(row_idx)
                        is_hidden = bool(dim and dim.hidden)
                        if ignore_hidden and is_hidden:
                            stats["skipped_hidden"] += 1
                            continue

                        seller = clean_text_value(row_vals[idx_seller])
                        buyer = clean_text_value(row_vals[idx_buyer])
                        item_type = clean_text_value(row_vals[idx_type])

                        if not seller:
                            stats["skipped_empty"] += 1
                            continue
                        if skip_total and (
                            seller.lower() in TOTAL_ROW_KEYWORDS
                            or buyer.lower() in TOTAL_ROW_KEYWORDS
                        ):
                            stats["skipped_total"] += 1
                            continue

                        records.append(
                            {
                                "原始行号": row_idx,
                                "销售方": seller,
                                "购买方": buyer if buyer else "(未填购买方)",
                                "物品类型": item_type if item_type else "未分类",
                                "数量_raw": row_vals[idx_qty],
                                "总金额_raw": row_vals[idx_amt],
                            }
                        )
            finally:
                wb.close()
        else:
            df_raw = pd.read_excel(sales_path, sheet_name=sheet_to_read or 0, header=None)
            stats["sheet_max_row"] = len(df_raw)
            if df_raw.shape[1] <= max_idx:
                raise ValueError(
                    f"当前工作表共有 {df_raw.shape[1]} 列，不足以读取指定的第 {max_idx + 1} 列！"
                )
            for idx in range(start_row - 1, len(df_raw)):
                stats["total_scanned"] += 1
                row_idx = idx + 1
                seller = clean_text_value(df_raw.iat[idx, idx_seller])
                buyer = clean_text_value(df_raw.iat[idx, idx_buyer])
                item_type = clean_text_value(df_raw.iat[idx, idx_type])

                if not seller:
                    stats["skipped_empty"] += 1
                    continue
                if skip_total and (
                    seller.lower() in TOTAL_ROW_KEYWORDS or buyer.lower() in TOTAL_ROW_KEYWORDS
                ):
                    stats["skipped_total"] += 1
                    continue

                records.append(
                    {
                        "原始行号": row_idx,
                        "销售方": seller,
                        "购买方": buyer if buyer else "(未填购买方)",
                        "物品类型": item_type if item_type else "未分类",
                        "数量_raw": df_raw.iat[idx, idx_qty],
                        "总金额_raw": df_raw.iat[idx, idx_amt],
                    }
                )

        if records:
            df = pd.DataFrame(records)
            df["数量"], stats["invalid_qty"] = clean_numeric_with_stats(df["数量_raw"])
            df["总金额"], stats["invalid_amt"] = clean_numeric_with_stats(df["总金额_raw"])
            df = df.drop(columns=["数量_raw", "总金额_raw"])
        else:
            df = pd.DataFrame(columns=["原始行号", "销售方", "购买方", "物品类型", "数量", "总金额"])

        return df, stats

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

            try:
                start_row = int(self.start_row_var.get().strip())
                if start_row < 1:
                    raise ValueError
            except ValueError:
                raise ValueError("数据起始行必须为大于等于 1 的整数（默认第 2 行，即第 1 行为表头）！")

            # 若用户手动修改了文件路径，自动刷新工作表下拉列表
            sheets = self._get_sheet_names(sales_path)
            self.sheet_combo["values"] = sheets
            sheet_to_read = self.sheet_name_var.get()
            if sheets and sheet_to_read not in sheets:
                sheet_to_read = sheets[0]
                self.sheet_name_var.set(sheet_to_read)

            df, stats = self._read_sales_rows(
                sales_path=sales_path,
                sheet_to_read=sheet_to_read,
                start_row=start_row,
                idx_seller=idx_seller,
                idx_buyer=idx_buyer,
                idx_type=idx_type,
                idx_qty=idx_qty,
                idx_amt=idx_amt,
            )

            self.df_sales = df
            self._last_sheet_max_row = stats["sheet_max_row"]

            # 记录跳过/清洗提示，供状态栏持续展示
            skip_notes = []
            if stats["skipped_hidden"] > 0:
                skip_notes.append(f"跳过隐藏行 {stats['skipped_hidden']}")
            if stats["skipped_empty"] > 0:
                skip_notes.append(f"跳过空行 {stats['skipped_empty']}")
            if stats["skipped_total"] > 0:
                skip_notes.append(f"跳过合计行 {stats['skipped_total']}")
            if stats["invalid_qty"] > 0:
                skip_notes.append(f"非数字数量按0处理 {stats['invalid_qty']} 处")
            if stats["invalid_amt"] > 0:
                skip_notes.append(f"非数字金额按0处理 {stats['invalid_amt']} 处")
            self._last_parse_skip_str = f"（{'；'.join(skip_notes)}）" if skip_notes else ""

            # 如果是同一个文件与工作表重新解析，保留仍然存在的勾选状态；否则清空
            current_source = (os.path.abspath(sales_path), sheet_to_read)
            valid_pairs = set(zip(df["销售方"], df["购买方"])) if not df.empty else set()
            if self._last_loaded_source == current_source:
                self.related_pairs = self.related_pairs.intersection(valid_pairs)
            else:
                self.related_pairs = set()
            self._last_loaded_source = current_source

            # 按销售方汇总其所有购买方信息（dropna=False 确保不遗漏任何记录）
            self.seller_buyers_map = {}
            if not df.empty:
                for seller, grp in df.groupby("销售方", sort=True, dropna=False):
                    buyer_list = []
                    for buyer, b_grp in grp.groupby("购买方", sort=True, dropna=False):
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
            item_types = ["全部物品类型"] + (
                sorted(df["物品类型"].unique().tolist()) if not df.empty else []
            )
            self.type_combo["values"] = item_types
            self.filter_type_var.set("全部物品类型")

            # 刷新左侧销售方列表并重新计算结果
            self._refresh_seller_tree(select_first=(self.current_seller not in self.seller_buyers_map))
            self.recalculate_and_render()

            if df.empty:
                self.status_var.set(
                    f"解析完成：未读取到有效数据（工作表总行数 {stats['sheet_max_row']}，请检查数据起始行与列映射）。"
                )
        except Exception as e:
            messagebox.showerror("解析出错", f"读取销售数据时发生错误：\n{e}")

    # =========================================================================
    # 销售方与购买方手动勾选交互逻辑
    # =========================================================================
    def _refresh_seller_tree(self, select_first=False):
        selected_seller = self.current_seller
        self.tree_sellers.delete(*self.tree_sellers.get_children())
        self.seller_iid_to_name.clear()
        self.seller_name_to_iid.clear()

        sellers = list(self.seller_buyers_map.keys())
        grand_tx = 0
        grand_qty = 0.0
        for idx, seller in enumerate(sellers):
            iid = f"seller_{idx}"
            self.seller_iid_to_name[iid] = seller
            self.seller_name_to_iid[seller] = iid

            buyers = self.seller_buyers_map[seller]
            total_b = len(buyers)
            checked_b = sum(1 for item in buyers if (seller, item["buyer"]) in self.related_pairs)
            total_tx = sum(item["tx_count"] for item in buyers)
            total_qty = sum(item["qty"] for item in buyers)
            grand_tx += total_tx
            grand_qty += total_qty
            qty_str = format_num_compact(total_qty, 4)
            self.tree_sellers.insert(
                "",
                tk.END,
                iid=iid,
                values=(seller, f"{checked_b} / {total_b} 家", total_tx, qty_str),
            )

        if sellers:
            grand_qty_str = format_num_compact(grand_qty, 4)
            self.seller_list_header_label.config(
                text=f"销售方列表（全表 {len(sellers)} 家 · 共 {grand_tx} 笔 / 数量 {grand_qty_str}）："
            )
        else:
            self.seller_list_header_label.config(text="销售方列表（点击切换）：")

        if not sellers:
            self.current_seller = None
            self._render_buyer_checkboxes()
            return

        if select_first or selected_seller not in self.seller_buyers_map:
            target_seller = sellers[0]
        else:
            target_seller = selected_seller

        target_iid = self.seller_name_to_iid[target_seller]
        self.tree_sellers.selection_set(target_iid)
        self.tree_sellers.focus(target_iid)
        self.current_seller = target_seller
        self._render_buyer_checkboxes()

    def _on_seller_selected(self, event):
        sel = self.tree_sellers.selection()
        if not sel:
            return
        seller = self.seller_iid_to_name.get(sel[0])
        if seller and seller != self.current_seller:
            self.current_seller = seller
            self.buyer_canvas.yview_moveto(0)
            self._render_buyer_checkboxes()

    def _get_visible_buyers_for_current_seller(self) -> list:
        """获取当前销售方下、符合右侧筛选关键词的可见购买方列表"""
        if not self.current_seller or self.current_seller not in self.seller_buyers_map:
            return []
        buyers = self.seller_buyers_map[self.current_seller]
        keyword = self.buyer_search_var.get().strip().lower()
        if not keyword:
            return buyers
        return [b for b in buyers if keyword in b["buyer"].lower()]

    def _render_buyer_checkboxes(self):
        for widget in self.buyer_inner_frame.winfo_children():
            widget.destroy()

        if not self.current_seller or self.current_seller not in self.seller_buyers_map:
            self.current_seller_label.config(text="请先导入销售数据文件")
            self.btn_check_all_current.config(text="全选当前", state=tk.DISABLED)
            self.btn_uncheck_current.config(text="清空当前", state=tk.DISABLED)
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

        keyword = self.buyer_search_var.get().strip()
        filtered_buyers = self._get_visible_buyers_for_current_seller()

        # 动态更新按钮文案与状态，明确告知作用范围（全部 vs 当前筛选）
        if keyword:
            self.btn_check_all_current.config(
                text=f"全选筛选({len(filtered_buyers)})",
                state=tk.NORMAL if filtered_buyers else tk.DISABLED,
            )
            self.btn_uncheck_current.config(
                text=f"清空筛选({len(filtered_buyers)})",
                state=tk.NORMAL if filtered_buyers else tk.DISABLED,
            )
        else:
            self.btn_check_all_current.config(text="全选当前", state=tk.NORMAL)
            self.btn_uncheck_current.config(text="清空当前", state=tk.NORMAL)

        if not filtered_buyers:
            tk.Label(
                self.buyer_inner_frame,
                text=f"没有匹配筛选关键词“{keyword}”的购买方",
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
                f"数量: {format_num_compact(item['qty'], 4)}  |  金额: {item['amount']:,.2f}"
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
        """勾选当前销售方下、当前筛选可见的所有购买方"""
        visible_buyers = self._get_visible_buyers_for_current_seller()
        if not visible_buyers:
            return
        seller = self.current_seller
        for item in visible_buyers:
            self.related_pairs.add((seller, item["buyer"]))
        self._refresh_seller_tree(select_first=False)
        self.recalculate_and_render()

    def _uncheck_current_seller(self):
        """取消勾选当前销售方下、当前筛选可见的所有购买方"""
        visible_buyers = self._get_visible_buyers_for_current_seller()
        if not visible_buyers:
            return
        seller = self.current_seller
        for item in visible_buyers:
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
            self.df_summary = pd.DataFrame()
            self.df_detail_type = pd.DataFrame()
            self.df_audit = pd.DataFrame()
            self.tree_summary.delete(*self.tree_summary.get_children())
            self.tree_detail.delete(*self.tree_detail.get_children())
            self.tree_audit.delete(*self.tree_audit.get_children())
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

        if df_filtered.empty:
            self.df_summary = pd.DataFrame()
            self.df_detail_type = pd.DataFrame()
            self.df_audit = pd.DataFrame()
            self.tree_summary.delete(*self.tree_summary.get_children())
            self.tree_detail.delete(*self.tree_detail.get_children())
            self.tree_audit.delete(*self.tree_audit.get_children())
            self.status_var.set("当前筛选条件下无交易记录。")
            return

        # 1. 按销售方汇总（附带底部【全部合计】行）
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
        summary_total_row = self._build_total_row(df_filtered, ["销售方"], prec, include_buyer_cnt=True)
        df_summary_view = pd.concat(
            [self.df_summary[summary_cols], pd.DataFrame([summary_total_row])[summary_cols]],
            ignore_index=True,
        )
        self._populate_tree(self.tree_summary, df_summary_view, prec, highlight_last_row=True)

        # 2. 按销售方 + 物品类型明细（附带底部【全部合计】行）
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
        detail_total_row = self._build_total_row(
            df_filtered, ["销售方", "物品类型"], prec, include_buyer_cnt=False
        )
        df_detail_view = pd.concat(
            [self.df_detail_type[detail_cols], pd.DataFrame([detail_total_row])[detail_cols]],
            ignore_index=True,
        )
        self._populate_tree(self.tree_detail, df_detail_view, prec, highlight_last_row=True)

        # 3. 逐笔交易核对明细
        audit_cols = ["原始行号", "销售方", "购买方", "物品类型", "数量", "总金额", "单笔折算单价", "关系判定"]
        self.df_audit = df_filtered[audit_cols].copy()
        self._populate_tree(self.tree_audit, self.df_audit, prec, highlight_last_row=False)

        # 自动对账核验：验证所有销售方汇总之和与当前筛选明细完全相等
        sum_seller_tx = int(self.df_summary["关联交易笔数"].sum() + self.df_summary["非关联交易笔数"].sum())
        sum_seller_qty = float(self.df_summary["关联总数量"].sum() + self.df_summary["非关联总数量"].sum())
        actual_tx = len(df_filtered)
        actual_qty = float(df_filtered["数量"].sum())
        rel_tx_cnt = int((df_filtered["关系判定"] == "关联").sum())
        nonrel_tx_cnt = int((df_filtered["关系判定"] == "非关联").sum())
        min_r = int(df_filtered["原始行号"].min())
        max_r = int(df_filtered["原始行号"].max())

        qty_str = format_num_compact(actual_qty, 4)
        scope_note = (
            f"当前按【{selected_type}】筛选（全表共 {len(self.df_sales)} 笔）"
            if selected_type and selected_type != "全部物品类型"
            else "全表范围"
        )
        check_ok = (sum_seller_tx == actual_tx) and (
            abs(sum_seller_qty - actual_qty) <= 1e-3 * max(1, len(self.df_summary))
        )
        check_tag = "对账一致" if check_ok else f"注意：对账偏差(明细{actual_tx}笔/汇总{sum_seller_tx}笔)"

        self.status_var.set(
            f"{check_tag} | {scope_note}共 {actual_tx} 笔（关联 {rel_tx_cnt} + 非关联 {nonrel_tx_cnt}），"
            f"总数量(O列) {qty_str}，Excel行号 {min_r}~{max_r}（表最大行 {self._last_sheet_max_row}）"
            f"{self._last_parse_skip_str}"
        )

    def _compute_metrics_dict(self, grp: pd.DataFrame, prec: int, include_buyer_cnt: bool = False) -> dict:
        """对单个分组或全表计算严格互补的关联/非关联汇总指标，杜绝空分组合并丢行或错位"""
        rel_mask = grp["关系判定"] == "关联"
        nonrel_mask = ~rel_mask

        rel_grp = grp.loc[rel_mask]
        nonrel_grp = grp.loc[nonrel_mask]

        rel_cnt = int(len(rel_grp))
        rel_qty = float(rel_grp["数量"].sum()) if rel_cnt > 0 else 0.0
        rel_amt = float(rel_grp["总金额"].sum()) if rel_cnt > 0 else 0.0

        nonrel_cnt = int(len(nonrel_grp))
        nonrel_qty = float(nonrel_grp["数量"].sum()) if nonrel_cnt > 0 else 0.0
        nonrel_amt = float(nonrel_grp["总金额"].sum()) if nonrel_cnt > 0 else 0.0

        raw_rel_avg = (rel_amt / rel_qty) if rel_qty != 0 else None
        raw_nonrel_avg = (nonrel_amt / nonrel_qty) if nonrel_qty != 0 else None

        if raw_rel_avg is not None and raw_nonrel_avg is not None and raw_nonrel_avg != 0:
            diff_rate = f"{(raw_rel_avg - raw_nonrel_avg) / raw_nonrel_avg * 100:+.2f}%"
        else:
            diff_rate = "-"

        row_dict = {
            "关联交易笔数": rel_cnt,
            "关联总数量": round(rel_qty, 4),
            "关联总金额": round(rel_amt, 4),
            "关联均价": round(raw_rel_avg, prec) if raw_rel_avg is not None else None,
            "非关联交易笔数": nonrel_cnt,
            "非关联总数量": round(nonrel_qty, 4),
            "非关联总金额": round(nonrel_amt, 4),
            "非关联均价": round(raw_nonrel_avg, prec) if raw_nonrel_avg is not None else None,
            "均价差异率": diff_rate,
        }
        if include_buyer_cnt:
            row_dict["关联购买方数"] = int(rel_grp["购买方"].nunique()) if rel_cnt > 0 else 0
            row_dict["非关联购买方数"] = int(nonrel_grp["购买方"].nunique()) if nonrel_cnt > 0 else 0
        return row_dict

    def _build_total_row(
        self, df_sub: pd.DataFrame, group_cols: list, prec: int, include_buyer_cnt: bool = False
    ) -> dict:
        """构建底部【全部合计】汇总行（使用原始未舍入总金额/总数量计算整体加权均价）"""
        row = self._compute_metrics_dict(df_sub, prec, include_buyer_cnt=include_buyer_cnt)
        row["销售方"] = f"【全部合计（{df_sub['销售方'].nunique()}家）】"
        if "物品类型" in group_cols:
            row["物品类型"] = "全部"
        if include_buyer_cnt:
            # 合计行的购买方数按各销售方关联/非关联购买方数之和展示，与上方明细列可直接加总核对
            rel_pairs_cnt = int(
                df_sub.loc[df_sub["关系判定"] == "关联", ["销售方", "购买方"]].drop_duplicates().shape[0]
            )
            nonrel_pairs_cnt = int(
                df_sub.loc[df_sub["关系判定"] == "非关联", ["销售方", "购买方"]].drop_duplicates().shape[0]
            )
            row["关联购买方数"] = rel_pairs_cnt
            row["非关联购买方数"] = nonrel_pairs_cnt
        return row

    def _aggregate_by_group(
        self, df_sub: pd.DataFrame, group_cols: list, prec: int, include_buyer_cnt: bool = False
    ) -> pd.DataFrame:
        """单次 groupby 聚合计算，严格保证各分组笔数、数量、金额之和与总表完全一致"""
        if df_sub.empty:
            return pd.DataFrame()

        rows = []
        for keys, grp in df_sub.groupby(group_cols, sort=True, dropna=False):
            row = self._compute_metrics_dict(grp, prec, include_buyer_cnt=include_buyer_cnt)
            if len(group_cols) == 1:
                # 兼容 Pandas 2.x/3.x 单列 groupby 返回标量或单元素元组
                key_val = keys[0] if isinstance(keys, tuple) else keys
                row[group_cols[0]] = key_val
            else:
                for col_name, key_val in zip(group_cols, keys):
                    row[col_name] = key_val
            rows.append(row)

        return pd.DataFrame(rows)

    @staticmethod
    def _populate_tree(tree: ttk.Treeview, df: pd.DataFrame, prec: int, highlight_last_row: bool = False):
        tree.delete(*tree.get_children())
        if df.empty:
            return
        avg_cols = {"关联均价", "非关联均价", "单笔折算单价"}
        total_rows = len(df)
        for row_num, (_, row) in enumerate(df.iterrows()):
            vals = []
            for col in df.columns:
                v = row[col]
                if pd.isna(v) or v is None:
                    vals.append("-")
                elif isinstance(v, float):
                    if col in avg_cols:
                        vals.append(f"{v:,.{prec}f}")
                    else:
                        vals.append(format_num_compact(v, 4))
                else:
                    vals.append(v)
            tags = ("total_row",) if (highlight_last_row and row_num == total_rows - 1) else ()
            tree.insert("", tk.END, values=vals, tags=tags)

    # =========================================================================
    # 导出统计结果与生成示例销售表
    # =========================================================================
    def export_results(self):
        """导出 4 个工作表的统计结果（含汇总、物品类型明细、关联勾选清单、逐笔核对明细）"""
        if self.df_summary.empty or self.df_audit.empty:
            messagebox.showinfo("提示", "当前没有可导出的统计结果，请先导入销售数据表。")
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
            prec = int(self.precision_var.get() or 4)

            # 基于当前生效的数据范围（self.df_audit）构建《关联购买方勾选清单》，保证 4 张表口径完全一致
            rel_rows = []
            for (seller, buyer), b_grp in self.df_audit.groupby(
                ["销售方", "购买方"], sort=True, dropna=False
            ):
                is_rel = (seller, buyer) in self.related_pairs
                rel_rows.append(
                    {
                        "销售方": seller,
                        "购买方": buyer,
                        "关系判定": "关联" if is_rel else "非关联",
                        "交易笔数": int(len(b_grp)),
                        "总数量": round(float(b_grp["数量"].sum()), 4),
                        "总金额": round(float(b_grp["总金额"].sum()), 4),
                    }
                )
            df_rel_export = pd.DataFrame(
                rel_rows, columns=["销售方", "购买方", "关系判定", "交易笔数", "总数量", "总金额"]
            )
            if not df_rel_export.empty:
                df_rel_export = df_rel_export.sort_values(
                    by=["销售方", "关系判定", "购买方"], ascending=[True, True, True]
                )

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
            summary_total = self._build_total_row(self.df_audit, ["销售方"], prec, include_buyer_cnt=True)
            detail_total = self._build_total_row(
                self.df_audit, ["销售方", "物品类型"], prec, include_buyer_cnt=False
            )
            df_summary_export = pd.concat(
                [self.df_summary[summary_cols], pd.DataFrame([summary_total])[summary_cols]],
                ignore_index=True,
            )
            df_detail_export = pd.concat(
                [self.df_detail_type[detail_cols], pd.DataFrame([detail_total])[detail_cols]],
                ignore_index=True,
            )

            avg_num_fmt = "#,##0." + ("0" * prec)
            avg_headers = {"关联均价", "非关联均价", "单笔折算单价"}
            int_headers = {
                "原始行号",
                "关联购买方数",
                "关联交易笔数",
                "非关联购买方数",
                "非关联交易笔数",
                "交易笔数",
            }

            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                df_summary_export.to_excel(writer, sheet_name="销售方均价汇总", index=False)
                df_detail_export.to_excel(writer, sheet_name="按销售方及物品类型明细", index=False)
                df_rel_export.to_excel(writer, sheet_name="关联购买方勾选清单", index=False)
                self.df_audit.to_excel(writer, sheet_name="逐笔交易核对明细", index=False)

                header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
                header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
                total_font = Font(name="微软雅黑", size=10, bold=True, color="1E3A8A")
                total_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
                body_font = Font(name="微软雅黑", size=10)
                thin_side = Side(border_style="thin", color="D9D9D9")
                border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

                for sheet_name, ws in writer.sheets.items():
                    ws.freeze_panes = "A2"
                    ws.row_dimensions[1].height = 24
                    col_headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
                    has_total_row = sheet_name in {"销售方均价汇总", "按销售方及物品类型明细"}
                    max_r = ws.max_row
                    for r_idx, row in enumerate(ws.iter_rows(), start=1):
                        is_total_r = has_total_row and r_idx == max_r and max_r > 1
                        for c_idx, cell in enumerate(row):
                            cell.border = border
                            if r_idx == 1:
                                cell.font = header_font
                                cell.fill = header_fill
                                cell.alignment = Alignment(horizontal="center", vertical="center")
                            else:
                                cell.font = total_font if is_total_r else body_font
                                if is_total_r:
                                    cell.fill = total_fill
                                col_name = col_headers[c_idx]
                                if isinstance(cell.value, (int, float)):
                                    if col_name in int_headers:
                                        cell.number_format = "#,##0"
                                    elif col_name in avg_headers:
                                        cell.number_format = avg_num_fmt
                                    else:
                                        cell.number_format = "#,##0.00"

                    for col in ws.columns:
                        max_len = 0
                        col_letter = col[0].column_letter
                        for cell in col:
                            val_str = "" if cell.value is None else str(cell.value)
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

            # 严格对齐：F(第6列)=销售方, H(第8列)=购买方, L(第12列)=物品类型, O(第15列)=数量, Q(第17列)=总金额
            headers = [
                "订单编号",       # A
                "交易日期",       # B
                "销售大区",       # C
                "业务员",         # D
                "合同号",         # E
                "销售方",         # F (核心列)
                "销售方编码",     # G
                "购买方",         # H (核心列)
                "客户地区",       # I
                "发货仓库",       # J
                "物料编码",       # K
                "物品类型",       # L (核心列)
                "规格型号",       # M
                "单位",           # N
                "数量",           # O (核心列)
                "参考单价",       # P
                "每笔交易总金额", # Q (核心列)
            ]

            sample_rows = [
                ("2026-01-10", "华东精密制造有限公司", "星辰控股集团", "钢材", 100, 500000.00),
                ("2026-02-15", "华东精密制造有限公司", "星辰控股集团", "钢材", 300, 1420000.00),
                ("2026-03-08", "华东精密制造有限公司", "星辰控股集团", "铝合金", 50, 900000.00),
                ("2026-01-22", "华东精密制造有限公司", "远洋重工股份", "钢材", 200, 1040000.00),
                ("2026-03-19", "华东精密制造有限公司", "宏达机械厂", "钢材", 150, 780000.00),
                ("2026-04-02", "华东精密制造有限公司", "远洋重工股份", "铝合金", 80, 1520000.00),
                ("2026-01-18", "华南智造科技股份", "创想电子有限公司", "芯片模组", 1000, 250000.00),
                ("2026-02-27", "华南智造科技股份", "创想电子有限公司", "芯片模组", 2000, 470000.00),
                ("2026-03-12", "华南智造科技股份", "蓝海供应链", "芯片模组", 500, 140000.00),
                ("2026-04-11", "华南智造科技股份", "蓝海供应链", "传感器", 800, 120000.00),
                ("2026-02-05", "西部新材料集团", "北方建设集团", "复合材料", 60, 360000.00),
                ("2026-03-28", "西部新材料集团", "北方建设集团", "复合材料", 40, 260000.00),
            ]

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "销售明细"
            ws.append(headers)

            for idx, (dt, seller, buyer, item_type, qty, amt) in enumerate(sample_rows, start=1):
                unit_price = round(amt / qty, 2) if qty else 0.0
                ws.append(
                    [
                        f"SO-2026-{idx:04d}",
                        dt,
                        "默认大区",
                        "业务员",
                        f"HT-{idx:03d}",
                        seller,
                        f"S-{idx:03d}",
                        buyer,
                        "默认地区",
                        "一号仓",
                        f"MAT-{idx:03d}",
                        item_type,
                        "标准型",
                        "件/吨",
                        qty,
                        unit_price,
                        amt,
                    ]
                )

            wb.save(sales_file)
            wb.close()

            # 自动加载刚生成的示例文件
            self.sales_path_var.set(sales_file)
            sheets = self._get_sheet_names(sales_file)
            self.sheet_combo["values"] = sheets
            if sheets:
                self.sheet_name_var.set(sheets[0])
            self.load_and_parse_sales()

            messagebox.showinfo(
                "生成成功",
                f"示例销售表已生成并自动加载：\n{sales_file}\n\n请在步骤 2 中勾选各销售方的关联购买方查看实时均价。",
            )
        except Exception as e:
            messagebox.showerror("生成失败", f"生成示例销售表时出错：\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = SalesAvgPriceApp(root)
    root.mainloop()
