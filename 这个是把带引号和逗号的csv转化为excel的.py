import csv
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook

EXCEL_MAX_ROWS = 1_048_576  # Excel 单sheet最大行数

class CsvToXlsxApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CSV -> Excel 转换器（带预览）")
        self.geometry("980x600")

        self.csv_path_var = tk.StringVar()
        self.xlsx_path_var = tk.StringVar()

        # 你从 SQL Wizard 勾 Unicode 导出的，通常就是 utf-16
        self.encoding_var = tk.StringVar(value="utf-16")
        self.delim_var = tk.StringVar(value=",")
        self.quote_mode_var = tk.StringVar(value="double_quote")  # double_quote / none
        self.quotechar_var = tk.StringVar(value='"')
        self.preview_rows_var = tk.IntVar(value=50)
        self.sheet_name_var = tk.StringVar(value="Sheet1")
        self.split_sheets_var = tk.BooleanVar(value=True)

        self._build_ui()

    def _build_ui(self):
        frm = ttk.Frame(self, padding=10)
        frm.pack(fill="both", expand=True)

        # === 文件选择区 ===
        file_box = ttk.LabelFrame(frm, text="文件", padding=10)
        file_box.pack(fill="x")

        ttk.Label(file_box, text="CSV：").grid(row=0, column=0, sticky="w")
        ttk.Entry(file_box, textvariable=self.csv_path_var, width=90).grid(row=0, column=1, sticky="we", padx=6)
        ttk.Button(file_box, text="选择...", command=self.pick_csv).grid(row=0, column=2)

        ttk.Label(file_box, text="输出 XLSX：").grid(row=1, column=0, sticky="w", pady=(8,0))
        ttk.Entry(file_box, textvariable=self.xlsx_path_var, width=90).grid(row=1, column=1, sticky="we", padx=6, pady=(8,0))
        ttk.Button(file_box, text="另存为...", command=self.pick_xlsx).grid(row=1, column=2, pady=(8,0))

        file_box.columnconfigure(1, weight=1)

        # === 参数区 ===
        opt_box = ttk.LabelFrame(frm, text="参数", padding=10)
        opt_box.pack(fill="x", pady=(10,0))

        ttk.Label(opt_box, text="编码：").grid(row=0, column=0, sticky="w")
        enc = ttk.Combobox(opt_box, textvariable=self.encoding_var, width=18, state="readonly",
                           values=["utf-16", "utf-8-sig", "utf-8", "gb18030", "cp936"])
        enc.grid(row=0, column=1, sticky="w", padx=(6,14))

        ttk.Label(opt_box, text="分隔符：").grid(row=0, column=2, sticky="w")
        sep = ttk.Combobox(opt_box, textvariable=self.delim_var, width=10, state="readonly",
                           values=[",", "\t", ";", "|"])
        sep.grid(row=0, column=3, sticky="w", padx=(6,14))

        ttk.Label(opt_box, text="文本限定符：").grid(row=0, column=4, sticky="w")
        qm = ttk.Combobox(opt_box, textvariable=self.quote_mode_var, width=14, state="readonly",
                          values=["double_quote", "none"])
        qm.grid(row=0, column=5, sticky="w", padx=(6,6))
        ttk.Label(opt_box, text='(double_quote="，none=无)').grid(row=0, column=6, sticky="w")

        ttk.Label(opt_box, text="预览行数：").grid(row=1, column=0, sticky="w", pady=(8,0))
        ttk.Spinbox(opt_box, from_=5, to=500, textvariable=self.preview_rows_var, width=10).grid(row=1, column=1, sticky="w", padx=(6,14), pady=(8,0))

        ttk.Label(opt_box, text="Sheet 名：").grid(row=1, column=2, sticky="w", pady=(8,0))
        ttk.Entry(opt_box, textvariable=self.sheet_name_var, width=18).grid(row=1, column=3, sticky="w", padx=(6,14), pady=(8,0))

        ttk.Checkbutton(opt_box, text="超过 Excel 行数上限时自动分 Sheet（推荐）",
                        variable=self.split_sheets_var).grid(row=1, column=4, columnspan=3, sticky="w", pady=(8,0))

        # === 按钮区 ===
        btn_box = ttk.Frame(frm)
        btn_box.pack(fill="x", pady=(10,0))

        ttk.Button(btn_box, text="预览", command=self.preview).pack(side="left")
        ttk.Button(btn_box, text="转换为 Excel", command=self.convert).pack(side="left", padx=8)

        self.progress = ttk.Progressbar(btn_box, mode="indeterminate")
        self.progress.pack(side="left", fill="x", expand=True, padx=(12,0))

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(btn_box, textvariable=self.status_var).pack(side="right")

        # === 预览表格 ===
        preview_box = ttk.LabelFrame(frm, text="预览（前N行）", padding=10)
        preview_box.pack(fill="both", expand=True, pady=(10,0))

        self.tree = ttk.Treeview(preview_box, show="headings")
        vsb = ttk.Scrollbar(preview_box, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(preview_box, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.pack(side="top", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")

    def pick_csv(self):
        path = filedialog.askopenfilename(
            title="选择 CSV 文件",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if path:
            self.csv_path_var.set(path)
            if not self.xlsx_path_var.get():
                base, _ = os.path.splitext(path)
                self.xlsx_path_var.set(base + ".xlsx")

    def pick_xlsx(self):
        path = filedialog.asksaveasfilename(
            title="保存为 XLSX",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if path:
            self.xlsx_path_var.set(path)

    def _csv_reader(self, f):
        delim = self.delim_var.get()
        quote_mode = self.quote_mode_var.get()

        if quote_mode == "none":
            # 没有文本限定符：尽量不让引号参与解析
            return csv.reader(f, delimiter=delim, quoting=csv.QUOTE_NONE, escapechar="\\")
        else:
            # 默认双引号
            qc = self.quotechar_var.get() or '"'
            qc = qc[0]  # 保证单字符
            return csv.reader(f, delimiter=delim, quotechar=qc, quoting=csv.QUOTE_MINIMAL)

    def _reset_tree(self, headers):
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = list(range(len(headers)))

        for i, h in enumerate(headers):
            self.tree.heading(i, text=h)
            self.tree.column(i, width=min(max(80, len(str(h))*9), 240), stretch=True)

    def preview(self):
        csv_path = self.csv_path_var.get().strip()
        if not csv_path or not os.path.exists(csv_path):
            messagebox.showerror("错误", "请先选择一个存在的 CSV 文件")
            return

        enc = self.encoding_var.get().strip() or "utf-16"
        nrows = int(self.preview_rows_var.get())

        try:
            with open(csv_path, "r", encoding=enc, newline="") as f:
                reader = self._csv_reader(f)
                rows = []
                for idx, row in enumerate(reader):
                    rows.append(row)
                    if idx >= nrows:
                        break

            if not rows:
                messagebox.showinfo("提示", "文件为空或无法读取到内容")
                return

            headers = rows[0]
            data = rows[1:]

            self._reset_tree(headers)
            for r in data:
                # 行长度不足补空，过长截断
                r2 = (r + [""] * len(headers))[:len(headers)]
                self.tree.insert("", "end", values=r2)

            self.status_var.set(f"已预览 {len(data)} 行")
        except UnicodeError as e:
            messagebox.showerror("编码错误", f"用编码 {enc} 读取失败。\n\n建议：如果是 SQL Wizard 勾 Unicode 导出的，选 utf-16。\n\n详情：{e}")
        except Exception as e:
            messagebox.showerror("错误", str(e))

    def convert(self):
        csv_path = self.csv_path_var.get().strip()
        xlsx_path = self.xlsx_path_var.get().strip()

        if not csv_path or not os.path.exists(csv_path):
            messagebox.showerror("错误", "请先选择一个存在的 CSV 文件")
            return
        if not xlsx_path:
            messagebox.showerror("错误", "请设置输出 XLSX 路径")
            return

        # 后台线程，防止界面卡死
        t = threading.Thread(target=self._convert_worker, daemon=True)
        t.start()

    def _convert_worker(self):
        self._ui_busy(True, "转换中...")

        csv_path = self.csv_path_var.get().strip()
        xlsx_path = self.xlsx_path_var.get().strip()
        enc = self.encoding_var.get().strip() or "utf-16"
        sheet_base = (self.sheet_name_var.get().strip() or "Sheet1")[:31]
        split = bool(self.split_sheets_var.get())

        try:
            wb = Workbook(write_only=True)

            def new_sheet(name):
                return wb.create_sheet(title=name[:31])

            with open(csv_path, "r", encoding=enc, newline="") as f:
                reader = self._csv_reader(f)

                header = next(reader, None)
                if header is None:
                    raise RuntimeError("CSV 文件为空")

                sheet_idx = 1
                ws = new_sheet(sheet_base)
                ws.append(header)

                row_in_sheet = 2  # 已写 header，占第一行
                total_rows = 1

                for row in reader:
                    # 超过单 sheet 行数上限：新建 sheet，并重写表头
                    if split and row_in_sheet > EXCEL_MAX_ROWS:
                        sheet_idx += 1
                        ws = new_sheet(f"{sheet_base}_{sheet_idx}")
                        ws.append(header)
                        row_in_sheet = 2

                    # 直接写入（保持文本原样）
                    ws.append(row)
                    row_in_sheet += 1
                    total_rows += 1

                    if total_rows % 20000 == 0:
                        self._ui_status(f"已写入 {total_rows:,} 行...")

            # 如果 Workbook(write_only=True) 生成了默认空sheet的情况，一般不会，但保险起见可以忽略
            wb.save(xlsx_path)

            self._ui_busy(False, f"完成：{xlsx_path}")
            messagebox.showinfo("完成", f"转换完成！\n\n输出：{xlsx_path}")
        except UnicodeError as e:
            self._ui_busy(False, "失败：编码不匹配")
            messagebox.showerror("编码错误", f"用编码 {enc} 读取失败。\n\n如果是 SQL Wizard 勾 Unicode 导出的，选 utf-16。\n\n详情：{e}")
        except Exception as e:
            self._ui_busy(False, "失败")
            messagebox.showerror("错误", str(e))

    def _ui_busy(self, busy: bool, status: str):
        def _apply():
            self.status_var.set(status)
            if busy:
                self.progress.start(10)
            else:
                self.progress.stop()
        self.after(0, _apply)

    def _ui_status(self, status: str):
        self.after(0, lambda: self.status_var.set(status))


if __name__ == "__main__":
    app = CsvToXlsxApp()
    app.mainloop()
