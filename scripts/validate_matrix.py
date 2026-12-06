#!/usr/bin/env python3
"""对 4 条验收标准做机器校验，逐条打印 PASS/FAIL 并给出实际值。

用法：python scripts/validate_matrix.py [--xlsx deliverables/discount-authority-matrix.xlsx]
退出码：0 = 全部 PASS；1 = 至少一条 FAIL；2 = 交付物缺失。
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import openpyxl  # noqa: E402

from src.model import evaluate_quote, line_inputs, load_policy  # noqa: E402
from src.pricing import money_cents_text, format_pct  # noqa: E402

ROLE_LABELS = ["1·业务员", "2·资深业务员", "3·招商主管", "4·运营总监", "5·总经理"]
PRODUCT_LABELS = ["开放工位", "固定工位", "独立办公室", "整层定制", "会议室与活动场地"]


class Report:
    def __init__(self) -> None:
        self.failures = 0

    def check(self, name: str, ok: bool, detail: str) -> bool:
        print(("PASS  " if ok else "FAIL  ") + name)
        for line in detail.splitlines():
            print("      " + line)
        if not ok:
            self.failures += 1
        return ok


def _sheet_block(ws, first_row: int):
    """取一个 5×5 区块：B..F 列、连续 5 行，返回 {产品表头: {角色标签: 值}}。"""
    headers = [ws.cell(row=first_row - 1, column=col).value for col in range(2, 7)]
    table = {}
    for offset in range(5):
        row = first_row + offset
        role = ws.cell(row=row, column=1).value
        for col_index, product in enumerate(headers, start=2):
            table.setdefault(product, {})[role] = ws.cell(row=row, column=col_index).value
    return table


def check_ac1(rep: Report, wb, policy) -> None:
    names = wb.sheetnames
    blank = wb["02-空白模板"]
    demo = wb["03-虚构示例版"]
    demo_block = _sheet_block(demo, 6)
    blank_block = _sheet_block(blank, 6)

    filled = 0
    problems: list[str] = []
    for product in PRODUCT_LABELS:
        for role in ROLE_LABELS:
            value = demo_block.get(product, {}).get(role)
            if isinstance(value, (int, float)) and not isinstance(value, bool) and 0 < float(value) < 1:
                filled += 1
            else:
                problems.append("示例版 " + str(role) + " / " + str(product) + " = " + repr(value))
    blank_cells = sum(1 for product in PRODUCT_LABELS for role in ROLE_LABELS
                      if blank_block.get(product, {}).get(role) in (None, ""))
    ok = filled == 25 and blank_cells == 25 and set(names) == set([
        "01-图示与说明", "02-空白模板", "03-虚构示例版", "04-赠送权益与条款", "05-等效折扣率演示", "06-报价校核表"])
    detail = ("工作表 " + str(len(names)) + " 个： " + "，".join(names) + "\n"
              + "示例版 5×5 有效折扣率单元格：" + str(filled) + " / 25（要求 25）\n"
              + "空白模板留空单元格：" + str(blank_cells) + " / 25（要求 25，确认模板未预填值）\n"
              + "角色标签：" + "、".join(ROLE_LABELS) )
    if problems:
        detail += "\n问题单元格：" + "；".join(problems)
    rep.check("AC1 矩阵 5 角色 × 5 产品 = 25 格，示例版全部填入虚构值", ok, detail)


def check_ac2(rep: Report, doc: str, policy) -> None:
    has_formula = ("1 − 实收总额 ÷ 目录总额" in doc) and ("免租折算" in doc)
    with_free = [item for item in policy.examples
                 if any(int(line["free_rent_days"]) > 0 for line in item["lines"])]
    recomputed: list[str] = []
    all_match = True
    for example in with_free:
        verdict = evaluate_quote(policy, example["role"], line_inputs(example))
        for comp in verdict.computation.lines:
            if comp.line.free_rent_days <= 0:
                continue
            needles = [money_cents_text(comp.free_rent_cents), money_cents_text(comp.net_cents),
                       format_pct(comp.equivalent_rate)]
            missing = [needle for needle in needles if needle not in doc]
            found = not missing
            all_match = all_match and found
            recomputed.append(str(example["id"]) + " 第 " + str(comp.line.product) + " 行：免租折算 "
                              + needles[0] + " 分，实收 " + needles[1] + " 分，等效 " + needles[2]
                              + ("（文档中全部出现）" if found else "（文档缺少 " + "、".join(missing) + "）"))
    ok = has_formula and len(with_free) >= 2 and all_match
    detail = ("文档含等效折扣率公式（1 − 实收总额 ÷ 目录总额）：" + ("是" if has_formula else "否") + "\n"
              + "含免租期的折算示例个数：" + str(len(with_free)) + "（要求 ≥ 2）\n"
              + "\n".join(recomputed))
    rep.check("AC2 文档写明等效折扣率公式，并附 2 个含免租期的折算示例", ok, detail)


def check_ac3(rep: Report, doc: str, policy) -> None:
    has_rule = ("超出上限最多的一行" in doc) and ("超出最多的一行" in doc)
    multi = [item for item in policy.examples if len(item["lines"]) > 1]
    detail_lines: list[str] = []
    ok_verdict = True
    for example in multi:
        verdict = evaluate_quote(policy, example["role"], line_inputs(example))
        excess = [(item.index, item.excess_bps) for item in verdict.lines]
        worst = max(excess, key=lambda pair: pair[1])
        base_bps = [item.excess_bps for item in verdict.lines]
        ok_verdict = ok_verdict and worst[1] > min(base_bps)
        detail_lines.append(str(example["id"]) + " 各行超出基点 " + str(excess)
                             + "，定级行 = 第 " + str(verdict.governing_line)
                             + "（最大超出 " + str(worst[1]) + " 基点），所需审批 = " + verdict.required_role_name(policy))
    ok = has_rule and bool(multi) and ok_verdict
    detail = ("文档写明「整单审批层级由超出上限最多的一行决定」：" + ("是" if has_rule else "否") + "\n"
              + "\n".join(detail_lines))
    rep.check("AC3 文档写明多行报价时由超出最多的一行决定审批层级", ok, detail)


def check_ac4(rep: Report, wb, policy) -> None:
    demo = wb["03-虚构示例版"]
    blocks = [("基础上限", 6), ("租期加成后", 16)]
    detail_lines: list[str] = []
    ok = True
    for title, first_row in blocks:
        table = _sheet_block(demo, first_row)
        for product in PRODUCT_LABELS:
            series = [table.get(product, {}).get(role) for role in ROLE_LABELS]
            if any(not isinstance(value, (int, float)) or isinstance(value, bool) for value in series):
                ok = False
                detail_lines.append(title + " / " + product + " 存在非数值单元格：" + repr(series))
                continue
            pairs = list(zip(series, series[1:]))
            broken = [(ROLE_LABELS[i], ROLE_LABELS[i + 1], pairs[i]) for i in range(len(pairs))
                      if pairs[i][1] <= pairs[i][0]]
            if broken:
                ok = False
                detail_lines.append(title + " / " + product + " 非递增：" + str(broken))
            else:
                detail_lines.append(title + " / " + product + "："
                                    + " → ".join(format_pct(value, 0) for value in series) + "（严格递增）")
    # 同一产品列的示例值必须与数据源一致，防止有人手改 Excel 后与 YAML 脱节。
    drift: list[str] = []
    base = _sheet_block(demo, 6)
    for product in PRODUCT_LABELS:
        product_code = next(item.code for item in policy.products if item.name == product)
        for role in ROLE_LABELS:
            expected = policy.base_limit_bps(policy.sorted_roles()[ROLE_LABELS.index(role)].code, product_code)
            actual = raw = base[product][role]
            if abs(float(actual) * 10000 - expected) > 0.5:
                drift.append(product + " / " + role + " Excel=" + str(actual) + " YAML=" + str(expected) + "bp")
    if drift:
        ok = False
        detail_lines.append("与 data/matrix.yaml 不一致：" + "；".join(drift))
    else:
        detail_lines.append("25 格数值与 data/matrix.yaml 的 limits_bps 完全一致")
    rep.check("AC4 同一产品列上限随角色层级递增，无下级高于上级", ok, "\n".join(detail_lines))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="校验 4 条验收标准")
    parser.add_argument("--xlsx", default=str(ROOT / "deliverables" / "discount-authority-matrix.xlsx"))
    parser.add_argument("--data", default=str(ROOT / "data" / "matrix.yaml"))
    parser.add_argument("--docs", default=str(ROOT / "docs" / "discount-authority-rules.md"))
    args = parser.parse_args(argv)

    xlsx = Path(args.xlsx)
    docs = Path(args.docs)
    missing = [str(item) for item in (xlsx, docs, Path(args.data)) if not item.exists()]
    if missing:
        print("FAIL  交付物缺失：" + "，".join(missing))
        print("先运行 python scripts/build_matrix.py 与 python scripts/build_docs.py")
        return 2

    policy = load_policy(args.data)
    wb = openpyxl.load_workbook(xlsx)
    doc = docs.read_text(encoding="utf-8")

    print("校验对象：" + xlsx.name + "（" + str(len(wb.sheetnames)) + " 工作表）、"
          + docs.name + "（" + str(len(doc)) + " 字符）、数据源 v" + policy.version)
    print("")
    rep = Report()
    check_ac1(rep, wb, policy)
    print("")
    check_ac2(rep, doc, policy)
    print("")
    check_ac3(rep, doc, policy)
    print("")
    check_ac4(rep, wb, policy)
    print("")
    total = 4
    passed = total - rep.failures
    print("结果：" + str(passed) + " / " + str(total) + " 条 PASS，失败 " + str(rep.failures) + " 条")
    return 0 if rep.failures == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
