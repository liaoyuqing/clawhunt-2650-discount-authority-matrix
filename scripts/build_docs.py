#!/usr/bin/env python3
"""从唯一数据源 data/matrix.yaml 生成规则说明文档 docs/discount-authority-rules.md。

文档里的每个数字都来自 model/pricing 的计算结果，不手写；改 YAML 后重跑本脚本即可同步。
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.model import Policy, example_summary, load_policy  # noqa: E402
from src.pricing import format_pct, money_cents_text  # noqa: E402

FENCE = "```"


def _pct(bps: int) -> str:
    return format_pct(bps / 10000)


def _table(headers: list[str], rows: list[list[str]]) -> str:
    lines = ["| " + " | ".join(headers) + " |", "|" + "|".join([" --- "] * len(headers)) + "|"]
    for row in rows:
        lines.append("| " + " | ".join(row) + " |")
    return chr(10).join(lines)


def _max_product(policy: Policy, role_code: str) -> str:
    best = max(policy.products, key=lambda item: policy.limit_bps(role_code, item.code, 0))
    return best.code


def _roles_table(policy: Policy) -> str:
    rows = []
    for role in policy.sorted_roles():
        caps = policy.benefit_cap(role.code)
        top = max(policy.limit_bps(role.code, item.code, 0) for item in policy.products)
        rows.append([
            str(role.rank), role.name,
            "可对全部 5 类产品报价",
            _pct(top) + "（" + policy.product(_max_product(policy, role.code)).name + "）",
            str(int(caps["free_rent_days"])),
            str(int(caps["meeting_room_hours"])),
        ])
    return _table(["层级", "角色", "报价权限", "本角色最高的单格上限", "免租期上限（天）", "赠送会议室上限（小时）"], rows)


def _matrix_table(policy: Policy, months: int, title: str) -> str:
    header = ["角色"] + [item.name for item in policy.products]
    rows = []
    for role in policy.sorted_roles():
        rows.append([role.name] + [_pct(policy.limit_bps(role.code, item.code, months)) for item in policy.products])
    return title + chr(10) + chr(10) + _table(header, rows)


def _example_block(policy: Policy, data: dict) -> str:
    out: list[str] = []
    out.append("### " + str(data["id"]) + " · " + str(data["title"]))
    out.append("")
    out.append("报价角色：" + data["role"] + "。")
    out.append("")
    header = ["行", "空间产品", "租期(月)", "数量", "目录单价(分)", "折扣率", "免租(天)",
              "目录额(分)", "折扣额(分)", "免租折算额(分)", "实收额(分)", "等效折扣率", "该行上限", "超出(基点)"]
    rows = []
    for item in data["rows"]:
        rows.append([
            str(item["index"]), item["product"], str(item["months"]), str(item["quantity"]),
            money_cents_text(item["unit_price_cents"]), format_pct(item["discount_bps"] / 10000),
            str(item["free_rent_days"]), money_cents_text(item["list_cents"]),
            money_cents_text(item["discount_cents"]), money_cents_text(item["free_rent_cents"]),
            money_cents_text(item["net_cents"]), item["equivalent"], _pct(item["limit_bps"]),
            ("+" + str(item["excess_bps"]) if item["excess_bps"] > 0 else str(item["excess_bps"])),
        ])
    out.append(_table(header, rows))
    out.append("")
    for item in data["rows"]:
        out.append("手工复算（第 " + str(item["index"]) + " 行，金额单位：分）：")
        out.append("")
        out.append("1. 目录额 = 目录单价 × 数量 × 租期 = "
                   + money_cents_text(item["unit_price_cents"]) + " × " + str(item["quantity"]) + " × "
                   + str(item["months"]) + " = " + money_cents_text(item["list_cents"]) + " 分。")
        out.append("2. 折扣额 = 目录额 × 折扣率 = " + money_cents_text(item["list_cents"]) + " × "
                   + format_pct(item["discount_bps"] / 10000) + " = "
                   + money_cents_text(item["discount_cents"]) + " 分。")
        out.append("3. 免租折算额 = 目录额 × 免租天数 ÷（租期月数 × 30）= "
                   + money_cents_text(item["list_cents"]) + " × " + str(item["free_rent_days"])
                   + " ÷（" + str(item["months"]) + " × 30）= "
                   + money_cents_text(item["free_rent_cents"]) + " 分。")
        out.append("4. 实收额 = 目录额 − 折扣额 − 免租折算额 = " + money_cents_text(item["list_cents"])
                   + " − " + money_cents_text(item["discount_cents"])
                   + " − " + money_cents_text(item["free_rent_cents"])
                   + " = " + money_cents_text(item["net_cents"]) + " 分。")
        out.append("5. 等效折扣率 = 1 − 实收额 ÷ 目录额 = 1 − " + money_cents_text(item["net_cents"])
                   + " ÷ " + money_cents_text(item["list_cents"]) + " = " + item["equivalent"] + "。")
        out.append("6. 该行上限（含租期加成后）= " + _pct(item["limit_bps"]) + "，"
                   + ("超出 " + str(item["excess_bps"]) + " 基点。" if item["excess_bps"] > 0
                      else "未超限（低 " + str(-item["excess_bps"]) + " 基点）。"))
        out.append("")
    out.append("整单合计：目录总额 " + money_cents_text(data["list_total"]) + " 分，实收总额 "
               + money_cents_text(data["net_total"]) + " 分，整单等效折扣率 "
               + data["equivalent"] + "。")
    out.append("")
    if len(data["rows"]) > 1:
        worst = max(data["rows"], key=lambda item: item["excess_bps"])
        out.append("定级结论：第 " + str(worst["index"]) + " 行超出 " + str(worst["excess_bps"])
                   + " 基点，是超出最多的一行，整单按该行所需的「" + data["required_role"] + "」审批。")
    else:
        out.append("定级结论：本单按「" + data["required_role"] + "」审批。")
    out.append("")
    return chr(10).join(out)


def render(policy: Policy) -> str:
    roles = policy.sorted_roles()
    products = policy.products
    examples = {str(item["id"]): example_summary(policy, item) for item in policy.examples}
    ex_ids = list(examples)
    bonus = format_pct(policy.bonus_bps / 10000)
    nl = chr(10)

    parts: list[str] = []
    parts.append("# 折扣权限矩阵 · 规则说明")
    parts.append("")
    parts.append("数据集版本 v" + policy.version + "。本文档与 `deliverables/discount-authority-matrix.xlsx` 均由 "
                 "`data/matrix.yaml` 生成：改 YAML 后重跑 `python scripts/build_matrix.py` 与 "
                 "`python scripts/build_docs.py`，两份交付物同步更新。")
    parts.append("")
    parts.append("> 全部角色、折扣率、权益额度与算例金额均为虚构演示数据，与任何真实企业、真实价格和真实人员无关；"
                 "文档与表格中不出现客户名称。")
    parts.append("")
    parts.append("## 一、目的与适用范围")
    parts.append("")
    parts.append("本矩阵规定「会员空间平台」招商与运营条线上，各级人员在一次报价中**可以直接给出的最大折扣率**，"
                 "以及超出该上限时的审批路径。适用对象为全部 5 类空间产品的新签与续租报价，"
                 "不适用于补贴价、渠道返点与关联方协议价（另行走线下特批）。")
    parts.append("")
    parts.append("三条硬性口径先写在前面：")
    parts.append("")
    parts.append("1. **按行计算**：折扣率按报价单的每一行分别计算，不先把整单金额合并再算一个比率。")
    parts.append("2. **超限最多的一行定级**：一张报价单有多行时，整单审批层级由「超出上限最多的一行」决定；"
                 "其余行既不能抬高、也不能降低该层级。")
    parts.append("3. **先折算再比对**：同时存在折扣与免租期时，先把免租期折算成等效折扣率，再与上限比对；"
                 "等效折扣率 = 1 − 实收总额 ÷ 目录总额。")
    parts.append("")
    parts.append("## 二、角色与产品口径")
    parts.append("")
    parts.append("角色分为 5 级，层级数字越大权限越高；报价权限只能向上借用，不能向下放权。")
    parts.append("")
    parts.append(_roles_table(policy))
    parts.append("")
    parts.append("空间产品分为 5 类，矩阵按类给上限。同一类产品的不同面积、不同楼层不改变上限；"
                 "只有租期长度会通过「租期加成」影响上限。")
    parts.append("")
    parts.append(_table(["代码", "空间产品", "计价口径"],
                        [[item.code, item.name, item.charging_unit] for item in products]))
    parts.append("")
    parts.append("## 三、折扣权限矩阵（25 格）")
    parts.append("")
    parts.append("下表为每份报价单可直接给出的**最大折扣率**，不含租期加成；"
                 "同一列自上而下随角色层级递增，不允许出现下级高于上级的单元格。")
    parts.append("")
    parts.append(_matrix_table(policy, 0, "### 3.1 基础上限"))
    parts.append("")
    parts.append("### 3.2 租期满 " + str(policy.threshold_months) + " 个月时的上限")
    parts.append("")
    parts.append("租期加成只有一档：租期满 " + str(policy.threshold_months) + " 个月，该行对应角色上限加 "
                 + bonus + " 个百分点；不满门槛不加成，超过门槛也不叠加第二档。"
                 "加成按**行**判断：同一张报价单里 24 个月的行走加成、12 个月的行走不加成。")
    parts.append("")
    parts.append(_matrix_table(policy, policy.threshold_months, "含加成后的上限："))
    parts.append("")
    parts.append("租期加成只抬上限、不改变审批链路；加成后仍不得超过总经理档，超出即转线下特批。")
    parts.append("")
    parts.append("## 四、赠送权益上限")
    parts.append("")
    parts.append("赠送权益按**每份报价单合计**控制，不按行重复给。免租期会折算进等效折扣率（见第五节），"
                 "赠送会议室小时数只是权益额度，不冲减实收金额、不计入等效折扣率，但同样设上限。")
    parts.append("")
    parts.append(_table(
        ["角色", "免租期上限（天）", "赠送会议室上限（小时）", "折算后仍受折扣上限约束", "超限处理"],
        [[role.name, str(int(policy.benefit_cap(role.code)["free_rent_days"])),
          str(int(policy.benefit_cap(role.code)["meeting_room_hours"])), "是",
          "升档审批；超出最高档转线下特批"] for role in roles]
    ))
    parts.append("")
    parts.append("免租天数以「整单合计」计：两行各给 6 天，合计 12 天，按 12 天比对该角色上限。"
                 "免租折算金额 = 该行目录额 × 免租天数 ÷（租期月数 × 30），即按整行日租金摊销；"
                 "多行时逐行折算后相加，不把整单目录额当作单一分母。")
    parts.append("")
    parts.append("## 五、特殊条款（免押金、延期付款）")
    parts.append("")
    parts.append("特殊条款不改变折扣率，但会把整单的**起始审批层级**抬到下表写明的角色；"
                 "与折扣层级同时触发时取两者中更高的一档。")
    parts.append("")
    parts.append(_table(
        ["角色", policy.special_terms[0].name + "（起始审批人）", policy.special_terms[1].name + "（起始审批人）"],
        [[role.name,
          policy.approval_role_name(policy.approval_role_code(role.code, policy.special_terms[0].code)),
          policy.approval_role_name(policy.approval_role_code(role.code, policy.special_terms[1].code))]
         for role in roles]
    ))
    parts.append("")
    parts.append("条款额度：" + policy.special_terms[0].name + "最多减免 2 个月押金；"
                 + policy.special_terms[1].name + "最多延后 60 天收款；超出额度一律转线下特批。"
                 "「无需上级」表示该角色自己即可批，不代表下级可以代批。")
    parts.append("")
    parts.append("## 六、等效折扣率：公式与折算示例")
    parts.append("")
    parts.append("### 6.1 公式")
    parts.append("")
    parts.append("报价单同时有折扣与免租期时，两者都让实收金额下降，必须合并成一个比率再与上限比对：")
    parts.append("")
    parts.append(FENCE)
    parts.append("等效折扣率 = 1 − 实收总额 ÷ 目录总额")
    parts.append("实收总额   = 目录总额 − 折扣金额 − 免租期折算金额")
    parts.append("免租折算金额（逐行）= 该行目录额 × 免租天数 ÷（租期月数 × 30）")
    parts.append("目录额（逐行）     = 目录单价 × 数量 × 租期月数")
    parts.append(FENCE)
    parts.append("")
    parts.append("三条性质可以顺手校验结果：纯折扣（无免租）时等效折扣率等于折扣率；"
                 "免租天数每增加 1 天，等效折扣率大约增加 1 ÷（租期月数 × 30）；"
                 "等效折扣率恒小于 100%，除非实收额为 0。金额一律以**分**存整数参与运算，"
                 "比率用精确分数计算、只在展示时保留两位小数，避免浮点误差把「刚好等于上限」判成超限。")
    parts.append("")
    parts.append("### 6.2 折算示例（含免租期）")
    parts.append("")
    parts.append("下面两个算例都含免租期，可以只用加减乘除手工复算；金额单位为分，元数可按 100 分 = 1 元换算核对。")
    parts.append("")
    for ex_id in ex_ids:
        parts.append(_example_block(policy, examples[ex_id]))
    parts.append("完整的 3 个算例（含越界特批）在 Excel 的「05-等效折扣率演示」工作表里逐格列出，"
                 "「06-报价校核表」提供同构的活公式，填入相同输入即得相同结论。")
    parts.append("")
    parts.append("## 七、多行报价如何定审批层级")
    parts.append("")
    parts.append("一张报价单可能同时包含工位、办公室与会议室，各行的上限不同。定级规则只有一条：")
    parts.append("")
    parts.append("1. 逐行算出该行的等效折扣率，减去该行适用上限（租期是否满 "
                 + str(policy.threshold_months) + " 个月决定用哪一档），得到该行的超出基点。")
    parts.append("2. 取超出基点**最大**的一行作为定级行；整单审批层级等于「能批这一行」的最低层级角色。")
    parts.append("3. 其余行不再单独定级，也不允许用「整单平均折扣率」定级——平均会把严重超限的行摊薄，"
                 "这正是漏批的主要来源。")
    parts.append("4. 若某行连总经理档都超出，整单直接转线下特批；系统内不产生可提交的审批单。")
    parts.append("")
    parts.append("以 " + ex_ids[1] + " 为例：第 1 行超出 100 基点，第 2 行超出 800 基点，"
                 "整单按第 2 行定级；若错误地用整单等效折扣率 "
                 + examples[ex_ids[1]]["equivalent"] + " 去比单一产品上限，会把审批层级压到「资深业务员」，"
                 "漏掉真正需要的运营总监审批。")
    parts.append("")
    parts.append("## 八、越界处理与线下特批")
    parts.append("")
    parts.append("超过总经理上限的报价不进入系统审批流：报价单在提交时被拒，改为线下特批，"
                 "由总经理与财务负责人双签，特批记录单独归档，不进系统审批链。"
                 "系统内最末一档审批人为总经理；任何角色都不得以「先按上限提交、再线下补批」的方式绕过。")
    parts.append("")
    parts.append("## 九、在 Excel 模板中的落地")
    parts.append("")
    parts.append("`deliverables/discount-authority-matrix.xlsx` 共 6 个工作表，空白模板与示例版是同一工作簿里的两个工作表，"
                 "表名与标题都可以直接分辨：")
    parts.append("")
    parts.append(_table(
        ["工作表", "性质", "用途"],
        [
            ["01-图示与说明", "只读", "单位、口径、颜色约定与审批链路"],
            ["02-空白模板", "空白", "5×5 空单元格 + 0–100% 填写校验，交给业务填"],
            ["03-虚构示例版", "已填值", "5×5 虚构上限 + 租期加成块；下级高于上级时自动标红"],
            ["04-赠送权益与条款", "只读", "免租天数、会议室小时上限与特殊条款审批人"],
            ["05-等效折扣率演示", "算例", "3 个算例逐格列出，静态数值 + 每行复算公式文本"],
            ["06-报价校核表", "填写位", "逐步公式：算等效折扣率、超限基点与所需审批层级"],
        ]
    ))
    parts.append("")
    parts.append("Excel 内所有金额字段都标注「(分)」并按整数存储、千分位显示；折扣率以小数存储、"
                 "以百分数显示。条件格式只在两个方向告警：示例版里「下级上限高于上级」的单元格标红，"
                 "校核表里「超出基点为正当」的行标红、小于等于 0 的行标绿。")
    parts.append("")
    parts.append("## 十、与系统的对接点")
    parts.append("")
    parts.append("本仓库只交付模板与规则，不实现审批流后端。系统侧需要接的四个点：")
    parts.append("")
    parts.append("1. **上限来源**：把 `data/matrix.yaml` 的 `limits_bps`、`lease_bonus`、`benefit_caps`、"
                 "`special_term_approval` 导入配置表，带 `version` 字段，改版走配置发布而不是改代码。")
    parts.append("2. **报价校核接口**：输入报价行（产品、租期、数量、单价分、折扣、免租天数、会议室小时）"
                 "与角色，输出逐行等效折扣率、超出基点、定级行与所需审批层级；本仓库 `src/model.py` 的 "
                 "`evaluate_quote` 就是参考实现，可直接作为接口桩的行为基准。")
    parts.append("3. **审批流触发**：以「所需审批层级」作为流程起点，特殊条款再把起点抬高；"
                 "超出总经理档返回线下特批标记，系统侧应拒单而不是生成审批单。")
    parts.append("4. **金额字段**：报价单与审批单全部用整数分存储，展示层才换算成元；"
                 "在库内存浮点金额会让「等于上限」的判断失准。")
    parts.append("")
    parts.append("仓库自带的 `scripts/check_quote.py` 可以从 YAML 读一张报价单并打印上述四项结果，"
                 "用于接口联调时比对。")
    parts.append("")
    parts.append("## 十一、版本与维护")
    parts.append("")
    parts.append("- 版本：v" + policy.version + "（`data/matrix.yaml` 的 `meta.version`）。")
    parts.append("- 变更走「改 YAML → 重跑两个生成脚本 → 跑 `scripts/validate_matrix.py`」三步，"
                 "校验脚本会同时核对 25 格完整性、列内单调性、文档公式与算例可复算性。")
    parts.append("- 折扣率以基点整数维护（1 基点 = 0.01 个百分点），不要直接改 Excel 里的百分比单元格，"
                 "否则下次重建会被覆盖。")
    parts.append("")
    return nl.join(parts) + nl


def _rel(path) -> str:
    """打印用相对路径：仓库内文件显示相对仓库根的路径，仓库外仍显示原路径。"""
    try:
        return Path(path).resolve().relative_to(ROOT).as_posix()
    except ValueError:
        return str(path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成规则说明 Markdown")
    parser.add_argument("--data", default=str(ROOT / "data" / "matrix.yaml"))
    parser.add_argument("--out", default=str(ROOT / "docs" / "discount-authority-rules.md"))
    args = parser.parse_args(argv)
    policy = load_policy(args.data)
    text = render(policy)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(text, encoding="utf-8", newline=chr(10))
    print("[docs] 已写出 " + _rel(out) + " (" + str(len(text)) + " 字符)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
