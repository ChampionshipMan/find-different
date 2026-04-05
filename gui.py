"""
合同工具箱 GUI
- 文档对比：比较两个 docx，红色标出差异
- 金额校验：（预留）校验数字金额与大写金额是否一致
"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path


class DocCompareTab(ttk.Frame):
    """文档对比功能页"""

    def __init__(self, parent):
        super().__init__(parent, padding=20)
        self._build_ui()

    def _build_ui(self):
        # 基准文档
        ttk.Label(self, text="基准文档:").grid(row=0, column=0, sticky="w", pady=(0, 5))
        self.file1_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.file1_var, width=60).grid(row=0, column=1, padx=5, pady=(0, 5))
        ttk.Button(self, text="选择", command=lambda: self._pick_file(self.file1_var)).grid(row=0, column=2, pady=(0, 5))

        # 对比文档
        ttk.Label(self, text="对比文档:").grid(row=1, column=0, sticky="w", pady=(0, 5))
        self.file2_var = tk.StringVar()
        ttk.Entry(self, textvariable=self.file2_var, width=60).grid(row=1, column=1, padx=5, pady=(0, 5))
        ttk.Button(self, text="选择", command=lambda: self._pick_file(self.file2_var)).grid(row=1, column=2, pady=(0, 5))

        # 输出文件
        ttk.Label(self, text="输出文件:").grid(row=2, column=0, sticky="w", pady=(0, 15))
        self.output_var = tk.StringVar(value="对比结果.docx")
        ttk.Entry(self, textvariable=self.output_var, width=60).grid(row=2, column=1, padx=5, pady=(0, 15))
        ttk.Button(self, text="选择", command=self._pick_output).grid(row=2, column=2, pady=(0, 15))

        # 执行按钮
        self.run_btn = ttk.Button(self, text="开始对比", command=self._run)
        self.run_btn.grid(row=3, column=0, columnspan=3, pady=(0, 10))

        # 状态
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(self, textvariable=self.status_var, foreground="gray").grid(row=4, column=0, columnspan=3)

    def _pick_file(self, var):
        path = filedialog.askopenfilename(
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")]
        )
        if path:
            var.set(path)

    def _pick_output(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
        )
        if path:
            self.output_var.set(path)

    def _run(self):
        file1 = self.file1_var.get().strip()
        file2 = self.file2_var.get().strip()
        output = self.output_var.get().strip()

        if not file1 or not file2:
            messagebox.showwarning("提示", "请选择基准文档和对比文档")
            return
        if not Path(file1).exists():
            messagebox.showerror("错误", f"文件不存在: {file1}")
            return
        if not Path(file2).exists():
            messagebox.showerror("错误", f"文件不存在: {file2}")
            return
        if not output:
            messagebox.showwarning("提示", "请指定输出文件路径")
            return

        self.run_btn.config(state="disabled")
        self.status_var.set("对比中...")

        def task():
            try:
                from main import compare_docs
                compare_docs(file1, file2, output)
                self.after(0, lambda: self._done(output))
            except Exception as e:
                self.after(0, lambda: self._error(str(e)))

        threading.Thread(target=task, daemon=True).start()

    def _done(self, output):
        self.run_btn.config(state="normal")
        self.status_var.set("对比完成")
        messagebox.showinfo("完成", f"对比结果已保存到:\n{output}")

    def _error(self, msg):
        self.run_btn.config(state="normal")
        self.status_var.set("出错")
        messagebox.showerror("错误", msg)


class AmountCheckTab(ttk.Frame):
    """金额校验功能页（预留）"""

    def __init__(self, parent):
        super().__init__(parent, padding=20)
        self._build_ui()

    def _build_ui(self):
        ttk.Label(
            self,
            text="功能开发中...\n\n将支持校验合同中数字金额与大写金额是否一致\n例如: 190 vs 壹佰玖拾",
            justify="center",
            foreground="gray",
        ).pack(expand=True)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("合同工具箱")
        self.geometry("700x300")
        self.resizable(False, False)

        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)

        notebook.add(DocCompareTab(notebook), text="  文档对比  ")
        notebook.add(AmountCheckTab(notebook), text="  金额校验  ")


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
