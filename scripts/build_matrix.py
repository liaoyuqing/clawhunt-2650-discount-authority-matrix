#!/usr/bin/env python3
"""从唯一数据源 data/matrix.yaml 生成折扣权限矩阵工作簿。

用法：
    python scripts/build_matrix.py --out deliverables/discount-authority-matrix.xlsx
    python scripts/build_matrix.py --out out.xlsx --data data/matrix.yaml

本脚本不写死任何业务数字：所有角色、产品、上限、加成、权益与算例都来自 YAML。
生成的工作簿同时包含「02-空白模板」与「03-虚构示例版」两个工作表，另有说明、权益、
折算演示与报价校核表，共 6 个工作表。
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.excel import build_workbook  # noqa: E402
from src.model import load_policy  # noqa: E402


def _rel(path) -> str:
    """打印用相对路径：仓库内文件显示相对仓库根的路径，仓库外仍显示原路径。"""
    try:
        return Path(path).resolve().relative_to(ROOT).as_posix()
    except ValueError:
        return str(path)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成折扣权限矩阵 xlsx（空白模板 + 虚构示例版）")
    parser.add_argument("--data", default=str(ROOT / "data" / "matrix.yaml"), help="唯一数据源 YAML 路径")
    parser.add_argument("--out", default=str(ROOT / "deliverables" / "discount-authority-matrix.xlsx"),
                        help="输出 xlsx 路径")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    data_path = Path(args.data)
    if not data_path.is_file():
        print("[build] 找不到数据源: " + str(data_path), file=sys.stderr)
        return 2
    policy = load_policy(data_path)
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = build_workbook(policy)
    workbook.save(out_path)
    size = out_path.stat().st_size
    print("[build] 数据源 " + _rel(data_path))
    print("[build] 工作表 " + str(len(workbook.sheetnames)) + " 个: " + ", ".join(workbook.sheetnames))
    print("[build] 已写出 " + _rel(out_path) + " (" + str(size) + " 字节)")
    print("[build] 角色 " + str(len(policy.roles)) + " 个, 空间产品 " + str(len(policy.products))
          + " 类, 矩阵单元格 " + str(len(policy.roles) * len(policy.products)) + " 个")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
