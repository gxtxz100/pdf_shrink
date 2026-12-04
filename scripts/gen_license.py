#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
为 PDF律卷王 批量生成「一人一码」注册码（管理员专用，勿随安装包分发给律师）。

更推荐使用图形发码工具：python3 license_tool.py

用法示例：
  python scripts/gen_license.py --id ZS001 --name 张三
  python scripts/gen_license.py --id LS002 --name 李四 --expiry 2027-03-01
  python scripts/gen_license.py --batch lawyers.csv --out codes.csv
"""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from license_core import (  # noqa: E402
    LICENSE_DEFAULT_EXPIRY,
    get_machine_id,
    make_license_code,
    verify_license_code,
)


def emit_one(user_id: str, name: str, expiry: str) -> dict[str, str]:
    code = make_license_code(user_id, expiry)
    uid, exp = verify_license_code(code)
    return {
        "id": uid,
        "name": (name or "").strip() or uid,
        "expiry": exp,
        "code": code,
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="生成 PDF律卷王 一人一码注册码（默认到期日 2027-03-01）"
    )
    parser.add_argument("--id", help="用户编号（字母数字，如工号/拼音）")
    parser.add_argument("--name", default="", help="使用人姓名（仅记录，不写入校验）")
    parser.add_argument(
        "--expiry",
        default=LICENSE_DEFAULT_EXPIRY,
        help=f"到期日 YYYY-MM-DD（默认 {LICENSE_DEFAULT_EXPIRY}）",
    )
    parser.add_argument("--batch", type=Path, help="批量 CSV：需含 id 列，可选 name 列")
    parser.add_argument("--out", type=Path, help="将结果写入 CSV（默认打印到终端）")
    parser.add_argument(
        "--show-machine",
        action="store_true",
        help="显示当前电脑的本机编号",
    )
    args = parser.parse_args()

    if args.show_machine:
        print(f"本机编号: {get_machine_id()}")
        if not args.id and not args.batch:
            return 0

    rows: list[dict[str, str]] = []
    if args.batch:
        with args.batch.open(encoding="utf-8-sig", newline="") as fh:
            reader = csv.DictReader(fh)
            for raw in reader:
                key_map = {(k or "").strip().lower(): k for k in raw.keys()}
                id_key = (
                    key_map.get("id")
                    or key_map.get("userid")
                    or key_map.get("工号")
                    or key_map.get("编号")
                )
                name_key = (
                    key_map.get("name")
                    or key_map.get("姓名")
                    or key_map.get("user")
                    or key_map.get("律师")
                )
                if not id_key:
                    print("CSV 需要 id/工号/编号 列", file=sys.stderr)
                    return 1
                uid = str(raw.get(id_key) or "").strip()
                if not uid:
                    continue
                uname = str(raw.get(name_key) or "").strip() if name_key else ""
                rows.append(emit_one(uid, uname, args.expiry))
    elif args.id:
        rows.append(emit_one(args.id, args.name, args.expiry))
    else:
        parser.error("请指定 --id 或 --batch")

    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        with args.out.open("w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=["id", "name", "expiry", "code"])
            writer.writeheader()
            writer.writerows(rows)
        print(f"已写入 {len(rows)} 条 → {args.out}")
    else:
        for row in rows:
            print(f"{row['name']}\t{row['id']}\t{row['expiry']}\t{row['code']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
