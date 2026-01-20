import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import duckdb
import pandas as pd
from openpyxl import load_workbook


def safe_label(s: str) -> str:
    # 用于列名前缀显示（保留中文/字母数字/下划线/短横线）
    s = s.strip()
    if not s:
        return "table"
    return re.sub(r"[^\w\u4e00-\u9fff\-]+", "_", s)


def file_stem(path: str) -> str:
    return os.path.splitext(os.path.basename(path))[0]


def list_sheets_xlsx(path: str) -> list[str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return wb.sheetnames
    finally:
        wb.close()


def read_columns_fast(path: str, sheet: str | None) -> list[str]:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        df0 = pd.read_excel(path, sheet_name=sheet, nrows=0, engine="openpyxl")
        return [str(c) for c in df0.columns.tolist()]
    elif ext == ".csv":
        df0 = pd.read_csv(path, nrows=0)
        return [str(c) for c in df0.columns.tolist()]
    else:
        raise ValueError("仅支持 .xlsx 或 .csv")


def duckdb_load_view(con: duckdb.DuckDBPyConnection, view_name: str, path: str, sheet: str | None):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xlsx":
        # 需要 DuckDB excel 扩展（首次可能会下载扩展；若环境离线，建议先转 CSV）
        con.execute("INSTALL excel;")
        con.execute("LOAD excel;")
        if sheet:
            con.execute(
                f'CREATE OR REPLACE VIEW {view_name} AS '
                f"SELECT * FROM read_xlsx('{path}', sheet='{sheet}', header=true);"
            )
        else:
            con.execute(f"CREATE OR REPLACE VIEW {view_name} AS SELECT * FROM read_xlsx('{path}', header=true);")
    elif ext == ".csv":
        con.execute(f"CREATE OR REPLACE VIEW {view_name} AS SELECT * FROM read_csv_auto('{path}', header=true);")
    else:
        raise ValueError("仅支持 .xlsx 或 .csv")


def quote_ident(name: str) -> str:
    # 双引号转义
    return '"' + name.replace('"', '""') + '"'


def build_join_sql(
    left_view: str,
    right_view: str,
    left_cols: list[str],
    right_cols: list[str],
    left_label: str,
    right_label: str,
    left_keys: list[str],
    right_keys: list[str],
    join_type: str,
    drop_right_keys: bool,
):
    # 生成：SELECT l."c" AS "L-c", r."d" AS "R-d" FROM ... JOIN ... ON ...
    l_alias = "l"
    r_alias = "r"

    left_label = safe_label(left_label)
    right_label = safe_label(right_label)

    select_parts = []
    for c in left_cols:
        select_parts.append(
            f"{l_alias}.{quote_ident(c)} AS {quote_ident(f'{left_label}-{c}')}"
        )

    right_key_set = set(right_keys)
    for c in right_cols:
        if drop_right_keys and c in right_key_set:
            continue
        select_parts.append(
            f"{r_alias}.{quote_ident(c)} AS {quote_ident(f'{right_label}-{c}')}"
        )

    if not left_keys or not right_keys or len(left_keys) != len(right_keys):
        raise ValueError("Join 键选择有误：左右键数量必须一致，且不能为空。")

    on_parts = []
    for lk, rk in zip(left_keys, right_keys):
        on_parts.append(f"{l_alias}.{quote_ident(lk)} = {r_alias}.{quote_ident(rk)}")
    on_clause = " AND ".join(on_parts)

    jt = join_type.upper().strip()
    if jt not in ["INNER", "LEFT", "RIGHT", "FULL"]:
        raise ValueError("Join 类型必须是 INNER/LEFT/RIGHT/FULL")

    sql = (
        "SELECT\n  " + ",\n  ".join(select_parts) +
        f"\nFROM {left_view} {l_alias}\n{jt} JOIN {right_view} {r_alias}\nON {on_clause}"
    )
    return sql


class TwoTableJoinGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("两表 JOIN 小工具（DuckDB）")
        self.geometry("860x560")

        # Vars
        self.left_path = tk.StringVar()
        self.right_path = tk.StringVar()
        self.left_sheet = tk.StringVar()
        self.right_sheet = tk.StringVar()
        self.left_label = tk.StringVar()
        self.right_label = tk.StringVar()

        self.join_type = tk.StringVar(value="LEFT")
        self.drop_right_keys = tk.BooleanVar(value=True)

        self.out_path = tk.StringVar(value=os.path.join("output", "result.xlsx"))

        self.left_cols: list[str] = []
        self.right_cols: list[str] = []

        self.left_key = tk.StringVar()
        self.right_key = tk.StringVar()

        self._build_ui()

    def _build_ui(self):
        pad = {"padx": 10, "pady": 6}

        top = ttk.Frame(self)
        top.pack(fill="x", **pad)

        # Left file
        lf = ttk.LabelFrame(top, text="左表")
        lf.pack(fill="x", **pad)
        self._file_row(lf, self.left_path, self.on_pick_left, "选择左表文件")
        self.left_sheet_box = self._sheet_row(lf, "Sheet（xlsx）", self.left_sheet)
        self._label_row(lf, "左表名前缀", self.left_label)

        # Right file
        rf = ttk.LabelFrame(top, text="右表")
        rf.pack(fill="x", **pad)
        self._file_row(rf, self.right_path, self.on_pick_right, "选择右表文件")
        self.right_sheet_box = self._sheet_row(rf, "Sheet（xlsx）", self.right_sheet)
        self._label_row(rf, "右表名前缀", self.right_label)

        mid = ttk.Frame(self)
        mid.pack(fill="x", **pad)

        # Join settings
        jf = ttk.LabelFrame(mid, text="JOIN 设置")
        jf.pack(fill="x", side="left", expand=True, **pad)

        row1 = ttk.Frame(jf)
        row1.pack(fill="x", **pad)

        ttk.Label(row1, text="Join 类型").pack(side="left")
        ttk.Combobox(row1, textvariable=self.join_type, values=["INNER", "LEFT", "RIGHT", "FULL"], width=8, state="readonly")\
            .pack(side="left", padx=8)

        ttk.Checkbutton(row1, text="去掉右表 join key 列（避免重复）", variable=self.drop_right_keys)\
            .pack(side="left", padx=12)

        # Key selectors
        row2 = ttk.Frame(jf)
        row2.pack(fill="x", **pad)

        ttk.Label(row2, text="左键").pack(side="left")
        self.left_key_box = ttk.Combobox(row2, textvariable=self.left_key, values=[], width=30, state="readonly")
        self.left_key_box.pack(side="left", padx=8)

        ttk.Label(row2, text="右键").pack(side="left")
        self.right_key_box = ttk.Combobox(row2, textvariable=self.right_key, values=[], width=30, state="readonly")
        self.right_key_box.pack(side="left", padx=8)

        # Output
        of = ttk.LabelFrame(mid, text="输出")
        of.pack(fill="x", side="right", expand=True, **pad)

        outrow = ttk.Frame(of)
        outrow.pack(fill="x", **pad)
        ttk.Entry(outrow, textvariable=self.out_path).pack(side="left", fill="x", expand=True)
        ttk.Button(outrow, text="选择输出路径", command=self.on_pick_output).pack(side="left", padx=8)

        # Run
        runrow = ttk.Frame(self)
        runrow.pack(fill="x", **pad)
        self.run_btn = ttk.Button(runrow, text="运行 JOIN 并导出", command=self.on_run)
        self.run_btn.pack(side="left")
        ttk.Button(runrow, text="读取列名/刷新键下拉框", command=self.refresh_columns).pack(side="left", padx=10)

        # Log
        logf = ttk.LabelFrame(self, text="日志")
        logf.pack(fill="both", expand=True, **pad)
        self.log = tk.Text(logf, height=12)
        self.log.pack(fill="both", expand=True, padx=10, pady=10)

    def _file_row(self, parent, var, cmd, btn_text):
        row = ttk.Frame(parent)
        row.pack(fill="x", padx=10, pady=6)
        ttk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text=btn_text, command=cmd).pack(side="left", padx=8)

    def _sheet_row(self, parent, label, var):
        row = ttk.Frame(parent)
        row.pack(fill="x", padx=10, pady=6)
        ttk.Label(row, text=label, width=12).pack(side="left")
        box = ttk.Combobox(row, textvariable=var, values=[], width=30, state="readonly")
        box.pack(side="left", padx=8)
        return box

    def _label_row(self, parent, label, var):
        row = ttk.Frame(parent)
        row.pack(fill="x", padx=10, pady=6)
        ttk.Label(row, text=label, width=12).pack(side="left")
        ttk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True)

    def log_line(self, s: str):
        self.log.insert("end", s + "\n")
        self.log.see("end")
        self.update_idletasks()

    def on_pick_left(self):
        path = filedialog.askopenfilename(filetypes=[("Excel/CSV", "*.xlsx *.csv")])
        if not path:
            return
        self.left_path.set(path)
        self.left_label.set(self.left_label.get() or file_stem(path))
        self._update_sheet_box(path, self.left_sheet_box, self.left_sheet)
        self.refresh_columns()

    def on_pick_right(self):
        path = filedialog.askopenfilename(filetypes=[("Excel/CSV", "*.xlsx *.csv")])
        if not path:
            return
        self.right_path.set(path)
        self.right_label.set(self.right_label.get() or file_stem(path))
        self._update_sheet_box(path, self.right_sheet_box, self.right_sheet)
        self.refresh_columns()

    def _update_sheet_box(self, path, box: ttk.Combobox, var: tk.StringVar):
        ext = os.path.splitext(path)[1].lower()
        if ext == ".xlsx":
            try:
                sheets = list_sheets_xlsx(path)
            except Exception as e:
                sheets = []
                self.log_line(f"读取 Sheet 失败：{e}")
            box["values"] = sheets
            if sheets:
                var.set(sheets[0])
            box.configure(state="readonly")
        else:
            box["values"] = []
            var.set("")
            box.configure(state="disabled")

    def on_pick_output(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")]
        )
        if path:
            self.out_path.set(path)

    def refresh_columns(self):
        lp, rp = self.left_path.get().strip(), self.right_path.get().strip()
        if not lp or not rp:
            return

        try:
            self.left_cols = read_columns_fast(lp, self.left_sheet.get() or None)
            self.right_cols = read_columns_fast(rp, self.right_sheet.get() or None)

            self.left_key_box["values"] = self.left_cols
            self.right_key_box["values"] = self.right_cols

            # 默认把同名列当 join key（如果存在）
            common = [c for c in self.left_cols if c in set(self.right_cols)]
            if common and not self.left_key.get():
                self.left_key.set(common[0])
            if common and not self.right_key.get():
                self.right_key.set(common[0])

            self.log_line(f"左表列数：{len(self.left_cols)}，右表列数：{len(self.right_cols)}（已刷新键下拉框）")
        except Exception as e:
            messagebox.showerror("读取列名失败", str(e))

    def on_run(self):
        # 基本校验
        lp, rp = self.left_path.get().strip(), self.right_path.get().strip()
        if not lp or not rp:
            messagebox.showwarning("缺少输入", "请先选择左表和右表文件。")
            return
        if not self.left_key.get() or not self.right_key.get():
            messagebox.showwarning("缺少 Join 键", "请选择左键和右键。")
            return

        out_path = self.out_path.get().strip()
        if not out_path:
            messagebox.showwarning("缺少输出", "请选择输出路径。")
            return

        self.run_btn.config(state="disabled")
        self.log_line("开始执行...")

        def worker():
            try:
                # 生成 SQL
                sql = build_join_sql(
                    left_view="v_left",
                    right_view="v_right",
                    left_cols=self.left_cols,
                    right_cols=self.right_cols,
                    left_label=self.left_label.get() or file_stem(lp),
                    right_label=self.right_label.get() or file_stem(rp),
                    left_keys=[self.left_key.get()],
                    right_keys=[self.right_key.get()],
                    join_type=self.join_type.get(),
                    drop_right_keys=self.drop_right_keys.get(),
                )

                # 执行 JOIN
                os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
                con = duckdb.connect(database=":memory:")
                try:
                    self.log_line("加载两张表到 DuckDB（创建视图）...")
                    duckdb_load_view(con, "v_left", lp, self.left_sheet.get() or None)
                    duckdb_load_view(con, "v_right", rp, self.right_sheet.get() or None)

                    self.log_line("执行 JOIN...")
                    ext = os.path.splitext(out_path)[1].lower()
                    if ext == ".csv":
                        con.execute(f"COPY ({sql}) TO '{out_path}' (HEADER, DELIMITER ',');")
                    elif ext == ".xlsx":
                        df = con.execute(sql).fetchdf()
                        df.to_excel(out_path, index=False)
                    else:
                        raise ValueError("输出只支持 .csv 或 .xlsx")

                    # 行数提示
                    cnt = con.execute(f"SELECT COUNT(*) FROM ({sql}) t").fetchone()[0]
                    self.log_line(f"完成！输出行数：{cnt}")
                finally:
                    con.close()

                messagebox.showinfo("完成", f"已输出：\n{out_path}")
            except Exception as e:
                self.log_line(f"失败：{e}")
                messagebox.showerror("失败", str(e))
            finally:
                self.run_btn.config(state="normal")

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    app = TwoTableJoinGUI()
    app.mainloop()
