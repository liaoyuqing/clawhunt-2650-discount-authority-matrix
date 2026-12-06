#!/usr/bin/env python3
"""读一张 YAML 报价单，逐行输出等效折扣率、超出基点与整单审批层级。

用法：python scripts/check_quote.py --quote data/quote-example.yaml
输出同时以 JSON 写一份（--json 指定路径），便于和系统侧接口对拍。
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.model import evaluate_quote, line_inputs, load_policy  # noqa: E402
from src.pricing import format_pct, money_cents_text, money_yuan  # noqa: E402


def render(policy, quote: dict) -> str:
    verdict = evaluate_quote(policy, quote["role"], line_inputs(quote), quote.get("special_terms") or [])
    lines = []
    lines.append("报价单 " + str(quote.get("id", "-")) + "｜报价角色：" + policy.role(quote["role"]).name
                 + "｜行数 " + str(len(verdict.lines)))
    lines.append("")
    head = "行 产品            租期 数量 目录额(分)      折扣率  免租 等效折扣率 该行上限 超出(bp) 该行审批"
    lines.append(head)
    for item in verdict.lines:
        comp = verdict.computation.lines[item.index - 1]
        lines.append(
            str(item.index).ljust(2)
            + policy.product(item.product_code).name.ljust(14)
            + str(item.months).rjust(4)
            + str(comp.line.quantity).rjust(4)
            + money_cents_text(comp.list_cents).rjust(14)
            + format_pct(comp.line.discount_bps / 10000).rjust(9)
            + str(comp.line.free_rent_days).rjust(4)
            + format_pct(item.effective_bps / 10000).rjust(10)
            + format_pct(item.limit_bps / 10000).rjust(9)
            + str(item.excess_bps).rjust(8)
            + "  " + policy.role(item.required_role).name
        )
    lines.append("")
    lines.append("目录总额 " + money_cents_text(verdict.computation.list_cents) + " 分（"
                 + money_yuan(verdict.computation.list_cents) + " 元），实收总额 "
                 + money_cents_text(verdict.computation.net_cents) + " 分（"
                 + money_yuan(verdict.computation.net_cents) + " 元），整单等效折扣率 "
                 + format_pct(verdict.computation.equivalent_rate) + "。")
    lines.append("定级行：第 " + str(verdict.governing_line) + " 行，超出最多 "
                 + str(verdict.max_excess_bps) + " 基点 → 所需审批："
                 + ("线下特批（系统内不予提交）" if verdict.offline else policy.role(verdict.required_role).name)
                 + "。")
    if verdict.benefit_overrun:
        lines.append("注意：赠送权益超出该角色上限，须一并升档审批。")
    if verdict.special_terms:
        names = [policy.term(code).name for code in verdict.special_terms]
        lines.append("特殊条款：" + "、".join(names) + "（不改变折扣率，但抬高起始审批层级）。")
    return chr(10).join(lines)


def payload(policy, quote: dict) -> dict:
    verdict = evaluate_quote(policy, quote["role"], line_inputs(quote), quote.get("special_terms") or [])
    return {
        "id": quote.get("id"),
        "role": verdict.role_code,
        "list_cents": int(verdict.computation.list_cents),
        "net_cents": int(verdict.computation.net_cents),
        "equivalent_bps": __import__("src.pricing", fromlist=["bps_of"]).bps_of(
            verdict.computation.equivalent_rate),
        "governing_line": verdict.governing_line,
        "max_excess_bps": verdict.max_excess_bps,
        "required_role": verdict.required_role,
        "offline": verdict.offline,
        "benefit_overrun": verdict.benefit_overrun,
        "special_terms": list(verdict.special_terms),
        "lines": [
            {
                "index": item.index,
                "product": item.product_code,
                "months": item.months,
                "limit_bps": item.limit_bps,
                "effective_bps": item.effective_bps,
                "excess_bps": item.excess_bps,
                "required_role": item.required_role,
            }
            for item in verdict.lines
        ],
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="报价单校核")
    parser.add_argument("--quote", default=str(ROOT / "data" / "quote-example.yaml"))
    parser.add_argument("--data", default=str(ROOT / "data" / "matrix.yaml"))
    parser.add_argument("--json", default="")
    args = parser.parse_args(argv)
    policy = load_policy(args.data)
    with open(args.quote, "r", encoding="utf-8") as handle:
        quote = yaml.safe_load(handle)
    print(render(policy, quote))
    if args.json:
        Path(args.json).write_text(json.dumps(payload(policy, quote), ensure_ascii=False, indent=2),
                                   encoding="utf-8", newline=chr(10))
        print("")
        print("JSON 已写出：" + args.json)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
