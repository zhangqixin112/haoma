# -*- coding: utf-8 -*-
"""
Phone-to-sheet lookup GUI for Excel workbooks.

Usage:
    1) Install dependencies (one-time):
       pip install pandas openpyxl

    2) Run:
       python phone_lookup_tk.py

    3) In the app, click “选择Excel” to choose your workbook (e.g., 10月边缘.xlsx),
       then enter a手机号 and press “查询”.
"""
import os
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd

def build_index(xlsx_path: str):
    """
    Read all sheets and build a dict: number -> list of sheet names that contain it.
    Treats all cells as strings; strips whitespace.
    """
    index = {}
    try:
        xls = pd.ExcelFile(xlsx_path)
    except Exception as e:
        raise RuntimeError(f"无法读取Excel文件：{e}")
    for sh in xls.sheet_names:
        try:
            df = pd.read_excel(xlsx_path, sheet_name=sh, dtype=str, header=0)
        except Exception as e:
            # Try without header if header inference fails
            df = pd.read_excel(xlsx_path, sheet_name=sh, dtype=str, header=None)
        # normalize: strip spaces
        df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
        # flatten to set of strings
        values = set()
        for col in df.columns:
            col_vals = df[col].dropna().astype(str).str.strip().tolist()
            values.update(col_vals)
        for v in values:
            if not v:
                continue
            index.setdefault(v, []).append(sh)
    return index

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("号码归属工作表查询")
        self.geometry("560x260")
        self.resizable(False, False)

        self.xlsx_path = tk.StringVar(value="")
        self.number_var = tk.StringVar(value="")

        # File row
        frm_file = tk.Frame(self)
        frm_file.pack(fill="x", padx=12, pady=8)
        tk.Label(frm_file, text="Excel 文件：").pack(side="left")
        tk.Entry(frm_file, textvariable=self.xlsx_path, width=48).pack(side="left", padx=6)
        tk.Button(frm_file, text="选择Excel", command=self.choose_file).pack(side="left")

        # Input row
        frm_in = tk.Frame(self)
        frm_in.pack(fill="x", padx=12, pady=8)
        tk.Label(frm_in, text="手机号：").pack(side="left")
        ent = tk.Entry(frm_in, textvariable=self.number_var, width=30)
        ent.pack(side="left", padx=6)
        ent.bind("<Return>", lambda e: self.on_query())
        tk.Button(frm_in, text="查询", command=self.on_query, width=10).pack(side="left")

        # Result
        frm_res = tk.Frame(self, bd=1, relief="groove")
        frm_res.pack(fill="both", expand=True, padx=12, pady=10)
        tk.Label(frm_res, text="查询结果：").pack(anchor="w")
        self.txt = tk.Text(frm_res, height=7, wrap="word")
        self.txt.pack(fill="both", expand=True)

        # internal cache
        self._index = None
        self._cached_path = None

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="选择Excel工作簿",
            filetypes=[("Excel 工作簿", "*.xlsx *.xls")],
        )
        if path:
            self.xlsx_path.set(path)
            self._index = None  # reset

    def _ensure_index(self):
        path = self.xlsx_path.get().strip()
        if not path:
            raise RuntimeError("请先选择一个Excel文件。")
        if not os.path.exists(path):
            raise RuntimeError(f"文件不存在：{path}")
        if (self._index is None) or (self._cached_path != path):
            self.txt.delete("1.0", "end")
            self.txt.insert("end", "正在读取并建立索引，请稍候...\n")
            self.update_idletasks()
            self._index = build_index(path)
            self._cached_path = path
        return self._index

    def on_query(self):
        number = self.number_var.get().strip()
        if not number:
            messagebox.showwarning("提示", "请输入要查询的号码。")
            return
        try:
            index = self._ensure_index()
        except Exception as e:
            messagebox.showerror("错误", str(e))
            return

        sheets = index.get(number)
        self.txt.delete("1.0", "end")
        if sheets:
            # remove duplicates while preserving order
            seen = set()
            unique = []
            for s in sheets:
                if s not in seen:
                    seen.add(s)
                    unique.append(s)
            workbook = os.path.basename(self.xlsx_path.get())
            self.txt.insert("end", f"号码 {number} 出现在以下工作表：\n")
            for s in unique:
                self.txt.insert("end", f"  • {s}\n")
        else:
            self.txt.insert("end", f"未在所选Excel中找到号码：{number}\n")

if __name__ == "__main__":
    App().mainloop()
