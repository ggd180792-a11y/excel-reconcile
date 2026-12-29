"""Simple local GUI for non-technical users (Tkinter, stdlib only).

No network, no telemetry. Pick two files, click 对账， get a report.
Also launched by double-clicking the Windows .exe with no arguments,
or `excel-reconcile --gui`.
"""
from __future__ import annotations

from decimal import Decimal, InvalidOperation
from pathlib import Path


def launch() -> int:
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk
    except ImportError:
        print("图形界面需要 Tkinter（Python 自带组件）。"
              "请改用命令行：excel-reconcile 银行流水.xlsx 账本.csv")
        return 2

    from .cli import run
    from .report import summary_text

    root = tk.Tk()
    root.title("excel-reconcile 本地对账（数据不出本机）")
    root.geometry("640x520")
    root.minsize(560, 460)

    bank_var, ledger_var, out_var = tk.StringVar(), tk.StringVar(), tk.StringVar(value="对账报告.xlsx")
    window_var, tol_var = tk.StringVar(value="3"), tk.StringVar(value="0")
    mask_var, nonames_var = tk.BooleanVar(value=True), tk.BooleanVar(value=False)

    def pick(var, title):
        path = filedialog.askopenfilename(
            title=title, filetypes=[("Excel/CSV", "*.xlsx *.xlsm *.csv *.tsv"), ("所有文件", "*.*")])
        if path:
            var.set(path)

    def pick_out():
        path = filedialog.asksaveasfilename(
            title="报告保存为", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")], initialfile="对账报告.xlsx")
        if path:
            out_var.set(path)

    frame = ttk.Frame(root, padding=16)
    frame.pack(fill="both", expand=True)
    ttk.Label(frame, text="银行流水和账本在本机逐笔勾对。纯本地运行，不联网、不上传。",
              wraplength=580).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 12))

    rows = [("银行流水文件", bank_var, lambda: pick(bank_var, "选择银行流水")),
            ("账本文件", ledger_var, lambda: pick(ledger_var, "选择账本")),
            ("报告保存为", out_var, pick_out)]
    for i, (label, var, cmd) in enumerate(rows, start=1):
        ttk.Label(frame, text=label).grid(row=i, column=0, sticky="w", pady=4)
        ttk.Entry(frame, textvariable=var, width=52).grid(row=i, column=1, sticky="ew", pady=4)
        ttk.Button(frame, text="选择…", command=cmd).grid(row=i, column=2, padx=(8, 0), pady=4)
    frame.columnconfigure(1, weight=1)

    opts = ttk.Frame(frame)
    opts.grid(row=4, column=0, columnspan=3, sticky="w", pady=10)
    ttk.Label(opts, text="日期窗口(天)").pack(side="left")
    ttk.Entry(opts, textvariable=window_var, width=5).pack(side="left", padx=(4, 14))
    ttk.Label(opts, text="金额容差(元)").pack(side="left")
    ttk.Entry(opts, textvariable=tol_var, width=7).pack(side="left", padx=(4, 14))
    ttk.Checkbutton(opts, text="报告脱敏", variable=mask_var).pack(side="left")
    ttk.Checkbutton(opts, text="不含对方名称", variable=nonames_var).pack(side="left", padx=(10, 0))

    status = tk.Text(frame, height=12, wrap="word")
    status.grid(row=6, column=0, columnspan=3, sticky="nsew", pady=(10, 0))
    frame.rowconfigure(6, weight=1)
    status.insert("end", "提示：也可以把两个文件一起拖到程序图标上直接对账。\n"
                         "报告里带输入文件的 SHA-256 指纹，方便核对是哪份文件。")
    status.configure(state="disabled")

    def show(text):
        status.configure(state="normal")
        status.delete("1.0", "end")
        status.insert("end", text)
        status.configure(state="disabled")

    def do_run():
        if not bank_var.get() or not ledger_var.get():
            messagebox.showwarning("还差文件", "请先选择银行流水和账本两个文件。")
            return
        try:
            window = int(window_var.get())
            tolerance = Decimal(tol_var.get() or "0")
        except (ValueError, InvalidOperation):
            messagebox.showwarning("参数不对", "日期窗口填整数天数，金额容差填数字，如 0.05。")
            return
        try:
            result, bank, ledger, out = run(
                bank_var.get(), ledger_var.get(), output=out_var.get(),
                window=window, tolerance=tolerance,
                mask=mask_var.get(), no_names=nonames_var.get())
        except Exception as exc:  # show plain error, no row contents
            messagebox.showerror("对账失败", str(exc))
            return
        show(summary_text(result, len(bank), len(ledger)) + f"\n  报告 report: {Path(out).resolve()}")
        messagebox.showinfo("完成", f"报告已生成：{out}")

    ttk.Button(frame, text="开始对账", command=do_run).grid(
        row=5, column=0, columnspan=3, sticky="ew", pady=4)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(launch())
