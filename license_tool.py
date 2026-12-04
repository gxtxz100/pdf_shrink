#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF律卷王 · 发码工具（管理员专用）
一人一码批量生成，勿随律师安装包分发。
"""

from __future__ import annotations

import csv
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from license_core import (
    LICENSE_DEFAULT_EXPIRY,
    get_machine_id,
    make_license_code,
    verify_license_code,
)

TOOL_NAME = "PDF律卷王 · 发码工具"
TOOL_VERSION = "2.2.1"
TOOL_NOTE = "仅供律所管理员使用；请勿发给律师同事。"


def emit_row(user_id: str, name: str, expiry: str) -> dict[str, str]:
    code = make_license_code(user_id, expiry)
    uid, exp = verify_license_code(code)
    return {
        "id": uid,
        "name": (name or "").strip() or uid,
        "expiry": exp,
        "code": code,
    }


def run_gui() -> int:
    root = tk.Tk()
    root.title(f"{TOOL_NAME} v{TOOL_VERSION}")
    root.minsize(640, 480)

    main = ttk.Frame(root, padding=14)
    main.pack(fill=tk.BOTH, expand=True)

    ttk.Label(
        main,
        text=f"{TOOL_NAME}\n{TOOL_NOTE}\n默认到期日：{LICENSE_DEFAULT_EXPIRY}",
        justify=tk.LEFT,
    ).pack(anchor=tk.W)

    form = ttk.LabelFrame(main, text="单人发码", padding=10)
    form.pack(fill=tk.X, pady=(12, 0))

    id_var = tk.StringVar()
    name_var = tk.StringVar()
    expiry_var = tk.StringVar(value=LICENSE_DEFAULT_EXPIRY)
    code_var = tk.StringVar()

    ttk.Label(form, text="用户编号").grid(row=0, column=0, sticky=tk.W, pady=4)
    ttk.Entry(form, textvariable=id_var, width=28).grid(
        row=0, column=1, sticky=tk.W, padx=(8, 0), pady=4
    )
    ttk.Label(form, text="字母数字，如工号/拼音", foreground="#666666").grid(
        row=0, column=2, sticky=tk.W, padx=(8, 0)
    )

    ttk.Label(form, text="使用人").grid(row=1, column=0, sticky=tk.W, pady=4)
    ttk.Entry(form, textvariable=name_var, width=28).grid(
        row=1, column=1, sticky=tk.W, padx=(8, 0), pady=4
    )

    ttk.Label(form, text="到期日").grid(row=2, column=0, sticky=tk.W, pady=4)
    ttk.Entry(form, textvariable=expiry_var, width=28).grid(
        row=2, column=1, sticky=tk.W, padx=(8, 0), pady=4
    )
    ttk.Label(form, text="YYYY-MM-DD", foreground="#666666").grid(
        row=2, column=2, sticky=tk.W, padx=(8, 0)
    )

    ttk.Label(form, text="注册码").grid(row=3, column=0, sticky=tk.W, pady=4)
    ttk.Entry(form, textvariable=code_var, width=44).grid(
        row=3, column=1, columnspan=2, sticky=tk.W, padx=(8, 0), pady=4
    )

    rows: list[dict[str, str]] = []

    result = ttk.LabelFrame(main, text="发码记录", padding=8)
    result.pack(fill=tk.BOTH, expand=True, pady=(12, 0))
    cols = ("name", "id", "expiry", "code")
    tree = ttk.Treeview(result, columns=cols, show="headings", height=10)
    tree.heading("name", text="使用人")
    tree.heading("id", text="编号")
    tree.heading("expiry", text="到期日")
    tree.heading("code", text="注册码")
    tree.column("name", width=90)
    tree.column("id", width=90)
    tree.column("expiry", width=100)
    tree.column("code", width=280)
    scroll = ttk.Scrollbar(result, orient=tk.VERTICAL, command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    scroll.pack(side=tk.RIGHT, fill=tk.Y)

    def refresh_tree() -> None:
        tree.delete(*tree.get_children())
        for row in rows:
            tree.insert(
                "",
                tk.END,
                values=(row["name"], row["id"], row["expiry"], row["code"]),
            )

    def add_row(row: dict[str, str]) -> None:
        rows.append(row)
        refresh_tree()
        code_var.set(row["code"])

    def gen_one() -> None:
        try:
            row = emit_row(id_var.get(), name_var.get(), expiry_var.get())
        except ValueError as exc:
            messagebox.showerror(TOOL_NAME, str(exc), parent=root)
            return
        add_row(row)

    def copy_code() -> None:
        text = code_var.get().strip()
        if not text and tree.selection():
            item = tree.item(tree.selection()[0])
            vals = item.get("values") or []
            text = str(vals[-1]) if vals else ""
        if not text:
            messagebox.showinfo(TOOL_NAME, "请先生成注册码。", parent=root)
            return
        root.clipboard_clear()
        root.clipboard_append(text)
        messagebox.showinfo(TOOL_NAME, "注册码已复制。", parent=root)

    def import_csv() -> None:
        path = filedialog.askopenfilename(
            title="选择律师名单 CSV",
            filetypes=[("CSV", "*.csv"), ("全部", "*.*")],
        )
        if not path:
            return
        try:
            with open(path, encoding="utf-8-sig", newline="") as fh:
                reader = csv.DictReader(fh)
                field_map = {
                    (k or "").strip().lower(): k for k in (reader.fieldnames or [])
                }
                id_key = (
                    field_map.get("id")
                    or field_map.get("userid")
                    or field_map.get("工号")
                    or field_map.get("编号")
                )
                name_key = (
                    field_map.get("name")
                    or field_map.get("姓名")
                    or field_map.get("user")
                    or field_map.get("律师")
                )
                if not id_key:
                    raise ValueError("CSV 需要 id / 工号 / 编号 列")
                count = 0
                for raw in reader:
                    uid = str(raw.get(id_key) or "").strip()
                    if not uid:
                        continue
                    uname = str(raw.get(name_key) or "").strip() if name_key else ""
                    add_row(emit_row(uid, uname, expiry_var.get()))
                    count += 1
            messagebox.showinfo(TOOL_NAME, f"已生成 {count} 条注册码。", parent=root)
        except Exception as exc:
            messagebox.showerror(TOOL_NAME, f"导入失败：{exc}", parent=root)

    def export_csv() -> None:
        if not rows:
            messagebox.showinfo(TOOL_NAME, "还没有可导出的记录。", parent=root)
            return
        path = filedialog.asksaveasfilename(
            title="导出注册码 CSV",
            defaultextension=".csv",
            initialfile="PDF律卷王-注册码.csv",
            filetypes=[("CSV", "*.csv")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=["id", "name", "expiry", "code"])
            writer.writeheader()
            writer.writerows(rows)
        messagebox.showinfo(TOOL_NAME, f"已导出 {len(rows)} 条到：\n{path}", parent=root)

    def clear_rows() -> None:
        if rows and not messagebox.askyesno(TOOL_NAME, "清空当前发码记录？", parent=root):
            return
        rows.clear()
        refresh_tree()
        code_var.set("")

    btns = ttk.Frame(main)
    btns.pack(fill=tk.X, pady=(10, 0))
    ttk.Button(btns, text="生成注册码", command=gen_one).pack(side=tk.LEFT)
    ttk.Button(btns, text="复制注册码", command=copy_code).pack(side=tk.LEFT, padx=(8, 0))
    ttk.Button(btns, text="批量导入 CSV", command=import_csv).pack(
        side=tk.LEFT, padx=(8, 0)
    )
    ttk.Button(btns, text="导出 CSV", command=export_csv).pack(side=tk.LEFT, padx=(8, 0))
    ttk.Button(btns, text="清空记录", command=clear_rows).pack(side=tk.LEFT, padx=(8, 0))

    foot = ttk.Frame(main)
    foot.pack(fill=tk.X, pady=(10, 0))
    mid = get_machine_id()
    ttk.Label(
        foot,
        text=f"本机编号（调试用）：{mid}",
        foreground="#666666",
    ).pack(side=tk.LEFT)

    root.mainloop()
    return 0


def main(argv: list[str] | None = None) -> int:
    raw = list(sys.argv[1:] if argv is None else argv)
    if raw in ([], ["--gui"]):
        return run_gui()
    # 兼容命令行：转调 scripts/gen_license 逻辑
    import argparse

    parser = argparse.ArgumentParser(description=TOOL_NAME)
    parser.add_argument("--id")
    parser.add_argument("--name", default="")
    parser.add_argument("--expiry", default=LICENSE_DEFAULT_EXPIRY)
    parser.add_argument("--gui", action="store_true")
    args = parser.parse_args(raw)
    if args.gui or not args.id:
        return run_gui()
    row = emit_row(args.id, args.name, args.expiry)
    print(f"{row['name']}\t{row['id']}\t{row['expiry']}\t{row['code']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
