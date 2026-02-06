# -*- coding: utf-8 -*-
"""
Excel 汇总工具 - 图形界面入口。
选择目录后递归汇总该目录及子目录下所有 xlsx/xls 的「序号」「姓名」列。
"""
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path

from excel_merge import run_merge


def main():
    root = tk.Tk()
    root.title("Excel 汇总工具")
    root.geometry("560x320")
    root.resizable(True, True)

    selected_dir = tk.StringVar(value="")

    # 选择目录
    def choose_dir():
        d = filedialog.askdirectory(title="选择要汇总的目录")
        if d:
            selected_dir.set(d)

    # 开始汇总
    def do_merge():
        dir_path = selected_dir.get().strip()
        if not dir_path:
            messagebox.showwarning("提示", "请先选择目录。")
            return
        p = Path(dir_path)
        if not p.is_dir():
            messagebox.showerror("错误", f"目录不存在：{dir_path}")
            return
        include_source = var_include_source.get()
        try:
            out_path, missing = run_merge(p, include_source_file=include_source)
        except Exception as e:
            messagebox.showerror("错误", f"汇总失败：{e}")
            return
        # 提示结果
        msg = f"汇总完成，已保存为：\n{out_path.name}\n\n路径：\n{out_path}"
        if missing:
            msg += "\n\n以下文件未找到「序号」或「姓名」列：\n"
            for f in missing:
                try:
                    rel = f.relative_to(p)
                except ValueError:
                    rel = f.name
                msg += f"  · {rel}\n"
        messagebox.showinfo("汇总完成", msg)

    # 界面布局
    f_top = tk.Frame(root, padx=12, pady=10)
    f_top.pack(fill=tk.X)

    tk.Label(f_top, text="目录：").pack(anchor=tk.W)
    f_dir = tk.Frame(f_top)
    f_dir.pack(fill=tk.X, pady=4)
    tk.Entry(f_dir, textvariable=selected_dir, width=50).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
    tk.Button(f_dir, text="选择目录", command=choose_dir).pack(side=tk.RIGHT)

    var_include_source = tk.BooleanVar(value=False)
    tk.Checkbutton(
        f_top,
        text="包含来源文件列（汇总表中多一列「来源文件」）",
        variable=var_include_source,
    ).pack(anchor=tk.W, pady=6)

    tk.Button(f_top, text="开始汇总", command=do_merge, width=12).pack(anchor=tk.W, pady=8)

    # 底部说明
    tip = "将递归扫描所选目录及子目录下所有 .xlsx、.xls，提取「序号」「姓名」列并汇总到该目录下的 汇总表_日期_时间.xlsx。"
    tk.Label(root, text=tip, wraplength=520, justify=tk.LEFT, fg="gray").pack(padx=12, pady=8, anchor=tk.W)

    root.mainloop()


if __name__ == "__main__":
    main()
