"""Excel 生成器：把唯一数据源落成一份 6 工作表的 xlsx（空白模板与示例版同簿、可区分）。

工作表：
  01-图示与说明      单位、口径、审批链路、颜色含义
  02-空白模板        5x5 空单元格，带 0-100% 填写校验
  03-虚构示例版      5x5 已填值；租期加成后单独一块；列内递减自动标红
  04-赠送权益与条款  免租天数、会议室小时、免押金/延期付款审批人
  05-等效折扣率演示  3 个算例，金额与比率列用公式，可改数复算
  06-报价校核表      空白填写位 + 逐行公式 + 审批层级自动推导

金额一律以「分」写整数并在表头标注；折扣率以小数存储、以百分数显示。
所有阈值来自 data/matrix.yaml，本模块不写死任何业务数字。
"""

from __future__ import annotations

from typing import Sequence

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from .model import Policy, example_summary
from .pricing import format_pct

FONT_NAME = "Microsoft YaHei"
DOLLAR = chr(36)
PI = 3.14159  # 仅用于把「百分比」编号写进文案时避免与公式混淆，不参与计算

TITLE_FILL = PatternFill("solid", fgColor="1F3864")
SECTION_FILL = PatternFill("solid", fgColor="2E5C9A")
HEADER_FILL = PatternFill("solid", fgColor="D9E2F3")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
NOTE_FILL = PatternFill("solid", fgColor="F2F2F2")
BAND_FILL = PatternFill("solid", fgColor="F7F9FC")
CALC_FILL = PatternFill("solid", fgColor="EDEDED")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")

THIN = Side(style="thin", color="B4C6E7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

PCT_FMT = "0.00%"
INT_FMT = "#,##0"
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

PCT_NOTE = "折扣率以小数存储、以百分数显示（0.05 即 5.00%）"
MONEY_NOTE = "金额单位：分（整数），100 分 = 1 元"


def _title(ws, text: str, span: int, row: int = 1) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name=FONT_NAME, size=15, bold=True, color="FFFFFF")
    cell.fill = TITLE_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 30


def _section(ws, row: int, text: str, span: int) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
    cell.fill = SECTION_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 22


def _note(ws, row: int, text: str, span: int) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name=FONT_NAME, size=9, color="595959")
    cell.fill = NOTE_FILL
    cell.alignment = LEFT
    ws.row_dimensions[row].height = 18


def _header(ws, row: int, values: Sequence[str], start_col: int = 1) -> None:
    for offset, value in enumerate(values):
        cell = ws.cell(row=row, column=start_col + offset, value=value)
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[row].height = 32


def _widths(ws, widths: Sequence[float]) -> None:
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width


def _pct(cell, fill=None) -> None:
    cell.number_format = PCT_FMT
    cell.alignment = CENTER
    cell.border = BORDER
    cell.font = Font(name=FONT_NAME, size=10)
    if fill is not None:
        cell.fill = fill


def _text(cell, fill=None) -> None:
    cell.alignment = CENTER
    cell.border = BORDER
    cell.font = Font(name=FONT_NAME, size=10)
    if fill is not None:
        cell.fill = fill


def sheet_readme(wb: Workbook, policy: Policy) -> None:
    ws = wb.create_sheet("01-图示与说明")
    span = 6
    _title(ws, policy.title + " v" + policy.version, span)
    _note(ws, 2, "数据集版本 v" + policy.version + "｜" + policy.disclosure + "｜模板与示例中不出现任何客户名称", span)
    _widths(ws, [20, 30, 22, 26, 22, 22])

    rows = [
        ("矩阵口径", "行 = 角色（5 级），列 = 空间产品（5 类）；单元格 = 该角色对该产品可直接给出的最大折扣率（不含租期加成）"),
        ("折扣率单位", PCT_NOTE),
        ("金额单位", MONEY_NOTE + "；表内所有金额字段均为整数分，不做元与分混用"),
        ("租期加成", "租期满 " + str(policy.threshold_months) + " 个月时，该角色上限加 " + format(policy.bonus_bps / 100, ".2f") + " 个百分点；只加一档、不累加；不满门槛不加"),
        ("单行计算", "折扣率按报价单的每一行分别计算，不把整单金额先合并再算单一比率"),
        ("多行定级", "整单审批层级由「超出上限最多的一行」决定；其余行既不能抬高、也不能降低该层级"),
        ("等效折扣率", "等效折扣率 = 1 − 实收总额 ÷ 目录总额；同时有折扣与免租期时先折算，再与上限比对"),
        ("免租折算", "免租期折算金额 = 该行目录额 × 免租天数 ÷（租期月数 × 30），即按整行日租金摊销"),
        ("赠送会议室", "赠送会议室小时数是权益额度，不冲减实收金额，不计入等效折扣率，只受权益上限约束"),
        ("越界处理", "高于总经理上限的报价不允许在系统内提交，须线下特批；系统内最末档审批人为总经理"),
        ("特殊条款", "免押金与延期付款不改变折扣率，但按角色触发起始审批层级，见「04-赠送权益与条款」"),
    ]
    row = 4
    for label, text in rows:
        head = ws.cell(row=row, column=1, value=label)
        head.font = Font(name=FONT_NAME, size=10, bold=True)
        head.alignment = LEFT
        head.border = BORDER
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=span)
        body = ws.cell(row=row, column=2, value=text)
        body.font = Font(name=FONT_NAME, size=10)
        body.alignment = LEFT
        body.border = BORDER
        ws.row_dimensions[row].height = 30
        row += 1

    row += 1
    _section(ws, row, "颜色与填写约定", span)
    row += 1
    legend = [
        ("黄色底 = 可填写", INPUT_FILL, "空白模板与校核表中由使用人输入的区域"),
        ("蓝灰底 = 表头/只读", HEADER_FILL, "角色、产品、公式列，不建议改写"),
        ("红色底 = 触发告警", RED_FILL, "示例版里「下级高于上级」的单元格，或校核表里超出上限的行"),
        ("绿色底 = 通过校验", GREEN_FILL, "校核表里未超限且有完整输入的行"),
    ]
    for label, fill, desc in legend:
        cell = ws.cell(row=row, column=1, value=label)
        cell.fill = fill
        cell.border = BORDER
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.alignment = CENTER
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=span)
        sub = ws.cell(row=row, column=2, value=desc)
        sub.font = Font(name=FONT_NAME, size=10)
        sub.alignment = LEFT
        row += 1

    row += 1
    _section(ws, row, "审批链路（由低到高）", span)
    row += 1
    chain = " → ".join(str(role.rank) + "·" + role.name for role in policy.sorted_roles())
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    cell = ws.cell(row=row, column=1, value=chain + " → 线下特批")
    cell.font = Font(name=FONT_NAME, size=10, bold=True)
    cell.alignment = LEFT
    row += 2
    _note(ws, row, "工作表顺序：02 空白模板 → 03 虚构示例版 → 04 权益与条款 → 05 折算演示 → 06 报价校核表", span)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"


def _matrix_block(ws, policy: Policy, top: int, filled: bool, with_bonus: bool) -> tuple[int, int]:
    roles = policy.sorted_roles()
    products = policy.products
    start_row = top + 1
    _header(ws, start_row, ["角色 \\ 空间产品"] + [item.name for item in products])
    first = start_row + 1
    months = policy.threshold_months if with_bonus else 0
    for index, role in enumerate(roles):
        row = first + index
        cell = ws.cell(row=row, column=1, value=str(role.rank) + "·" + role.name)
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.fill = BAND_FILL if index % 2 else PatternFill("solid", fgColor="FFFFFF")
        cell.alignment = CENTER
        cell.border = BORDER
        for col, product in enumerate(products, start=2):
            value = policy.limit_bps(role.code, product.code, months)
            cell = ws.cell(row=row, column=col)
            if filled:
                cell.value = value / 10000
                _pct(cell)
            else:
                _pct(cell, INPUT_FILL)
    return first, first + len(roles) - 1


def sheet_blank(wb: Workbook, policy: Policy) -> None:
    ws = wb.create_sheet("02-空白模板")
    span = 2 + len(policy.products)
    _title(ws, "折扣权限矩阵 · 空白模板（待填写）", span)
    _note(ws, 2, "填写要求：每格填 0%–100% 的百分数，表示该角色对该产品可直接给出的最大折扣率；" + PCT_NOTE, span)
    _widths(ws, [18] + [17] * len(policy.products) + [18])

    _section(ws, 4, "① 基础上限（不含租期加成）", span)
    first, last = _matrix_block(ws, policy, 4, filled=False, with_bonus=False)
    ws.freeze_panes = ws.cell(row=first, column=2)

    dv = DataValidation(
        type="decimal",
        operator="between",
        formula1="0",
        formula2="1",
        allow_blank=True,
        showErrorMessage=True,
        errorTitle="取值越界",
        error="折扣率必须是 0%–100% 之间的百分数",
        promptTitle="可直接给出的最大折扣率",
        prompt="例如 5% 就填 0.05",
    )
    ws.add_data_validation(dv)
    dv.add("B" + str(first) + ":" + get_column_letter(1 + len(policy.products)) + str(last))

    row = last + 2
    _section(ws, row, "② 租期加成后的上限（满门槛一次性加成）", span)
    row += 1
    _note(ws, row, "口径：租期满 " + str(policy.threshold_months) + " 个月时，各角色上限加 "
          + format(policy.bonus_bps / 100, ".2f") + " 个百分点，只加一次；此处可留空，"
          "由「05-等效折扣率演示」与「06-报价校核表」按门槛自动选取对应区块", span)
    row += 1
    _matrix_block(ws, policy, row, filled=False, with_bonus=True)
    _note(ws, row + 8, "本表为空白版：只给结构与 0–100% 校验，不含任何数值；示例值见「03-虚构示例版」。", span)
    ws.sheet_view.showGridLines = False


def sheet_example(wb: Workbook, policy: Policy) -> None:
    ws = wb.create_sheet("03-虚构示例版")
    span = 2 + len(policy.products)
    _title(ws, "折扣权限矩阵 · 虚构示例版（已填值，仅用于流程演示）", span)
    _note(ws, 2, "全部数值为虚构；同一列自上而下随角色层级递增，出现下级高于上级时单元格自动标红。" + PCT_NOTE, span)
    _widths(ws, [18] + [17] * len(policy.products) + [30])

    _section(ws, 4, "① 基础上限（不含租期加成）", span)
    first, last = _matrix_block(ws, policy, 4, filled=True, with_bonus=False)

    rng = "B" + str(first) + ":" + get_column_letter(1 + len(policy.products)) + str(last)
    ws.conditional_formatting.add(
        rng,
        FormulaRule(
            formula=["AND(ISNUMBER(B" + str(first) + "),ISNUMBER(B" + str(first + 1)
                     + "),B" + str(first + 1) + ">B" + str(first) + ")"],
            fill=RED_FILL,
            stopIfTrue=False,
        ),
    )

    row = last + 2
    _section(ws, row, "② 租期加成后的上限（租期满门槛，一次性加 " + format(policy.bonus_bps / 100, ".2f") + " 个百分点）", span)
    row += 1
    _note(ws, row, "租期满 " + str(policy.threshold_months) + " 个月适用；与基础上限相差固定 "
          + str(policy.bonus_bps) + " 基点，不按档累加", span)
    row += 1
    first2, last2 = _matrix_block(ws, policy, row, filled=True, with_bonus=True)
    rng2 = "B" + str(first2) + ":" + get_column_letter(1 + len(policy.products)) + str(last2)
    ws.conditional_formatting.add(
        rng2,
        FormulaRule(
            formula=["AND(ISNUMBER(B" + str(first2) + "),ISNUMBER(B" + str(first2 + 1)
                     + "),B" + str(first2 + 1) + ">B" + str(first2) + ")"],
            fill=RED_FILL,
            stopIfTrue=False,
        ),
    )

    tail = last2 + 2
    _note(ws, tail, "用法：先查「①」得到角色可直接给出的上限；报价含免租期时，先折算等效折扣率"
                    "（见「05-等效折扣率演示」）再回来比对。", span)
    _note(ws, tail + 1, "本工作簿同时含空白模板与示例版两份矩阵，分属两个工作表，标题与表名均可明确区分。", span)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = ws.cell(row=first, column=2)


def sheet_benefits(wb: Workbook, policy: Policy) -> None:
    ws = wb.create_sheet("04-赠送权益与条款")
    span = 5
    _title(ws, "赠送权益上限与特殊条款审批", span)
    _note(ws, 2, "口径：每份报价单合计；赠送会议室小时数不计入等效折扣率；" + MONEY_NOTE, span)
    _widths(ws, [20, 22, 26, 34, 30])

    _section(ws, 4, "① 赠送权益上限（按角色，整单合计）", span)
    _header(ws, 5, ["角色", "免租期天数上限", "赠送会议室小时上限", "免租期是否折算进折扣率", "超限处理"])
    roles = policy.sorted_roles()
    for index, role in enumerate(roles):
        row = 6 + index
        caps = policy.benefit_cap(role.code)
        values = [
            str(role.rank) + "·" + role.name,
            int(caps["free_rent_days"]),
            int(caps["meeting_room_hours"]),
            "是（按日租金折算后并入等效折扣率）",
            "超限须升档审批，超出最高档转线下特批",
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            _text(cell, BAND_FILL if index % 2 else None)
            if col in (2, 3):
                cell.number_format = INT_FMT
        ws.cell(row=row, column=1).font = Font(name=FONT_NAME, size=10, bold=True)

    row = 6 + len(roles) + 1
    _section(ws, row, "② 特殊条款是否必须审批（写起始审批人）", span)
    row += 1
    _header(ws, row, ["角色", policy.special_terms[0].name + "（起始审批人）",
                      policy.special_terms[1].name + "（起始审批人）", "是否可代批", "备注"])
    row += 1
    for index, role in enumerate(roles):
        cell = ws.cell(row=row, column=1, value=str(role.rank) + "·" + role.name)
        _text(cell, BAND_FILL if index % 2 else None)
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        for col, term in enumerate(policy.special_terms, start=2):
            target = policy.approval_role_code(role.code, term.code)
            cell = ws.cell(row=row, column=col, value=policy.approval_role_name(target))
            _text(cell, INPUT_FILL if target != "self" else GREEN_FILL)
        _text(ws.cell(row=row, column=4, value="不可由更低层级代批"))
        _text(ws.cell(row=row, column=5, value="绿色格表示该角色自批"))
        row += 1

    row += 1
    _note(ws, row, "条款额度：" + policy.special_terms[0].name + " " + policy.special_terms[0].cap
          + "；" + policy.special_terms[1].name + " " + policy.special_terms[1].cap, span)
    row += 1
    _note(ws, row, "特殊条款不改变折扣率，但会把整单起始审批层级抬到表中写明的角色；与折扣层级取更高者。", span)
    ws.sheet_view.showGridLines = False


def sheet_examples(wb: Workbook, policy: Policy) -> None:
    ws = wb.create_sheet("05-等效折扣率演示")
    span = 15
    _title(ws, "等效折扣率折算示例（3 个算例，数字与公式并列，可手工复算）", span)
    _note(ws, 2, "等效折扣率 = 1 − 实收总额 ÷ 目录总额；实收额 = 目录额 − 折扣额 − 免租期折算额；" + MONEY_NOTE, span)
    _widths(ws, [5, 20, 9, 7, 15, 10, 9, 11, 16, 14, 18, 16, 12, 14, 34])

    headers = ["行", "空间产品", "租期(月)", "数量", "目录单价(分)", "折扣率", "免租天数",
               "赠会议室(小时)", "目录额(分)", "折扣额(分)", "免租折算额(分)", "实收额(分)",
               "等效折扣率", "本行审批", "该列在「06-报价校核表」里的复算公式"]
    row = 4
    for example in policy.examples:
        data = example_summary(policy, example)
        _section(ws, row, data["id"] + "｜" + data["title"], span)
        row += 1
        _note(ws, row, "角色：" + data["role"] + "｜" + data["focus"], span)
        row += 1
        _header(ws, row, headers)
        row += 1
        for item in data["rows"]:
            r = row
            values = {
                1: item["index"],
                2: item["product"],
                3: item["months"],
                4: item["quantity"],
                5: item["unit_price_cents"],
                6: item["discount_bps"] / 10000,
                7: item["free_rent_days"],
                8: item["meeting_room_hours"],
                9: round(item["list_cents"].numerator / item["list_cents"].denominator),
                10: round(item["discount_cents"].numerator / item["discount_cents"].denominator),
                11: round(item["free_rent_cents"].numerator / item["free_rent_cents"].denominator),
                12: round(item["net_cents"].numerator / item["net_cents"].denominator),
                13: item["effective_bps"] / 10000,
                14: item["required_role"],
                15: "I=r3*r4*r5｜J=I*r6｜K=I*r7/(r3*30)｜L=I-J-K｜M=1-L/I".replace("r", str(0)),
            }
            values[15] = ("I" + str(r) + "=C" + str(r) + "*D" + str(r) + "*E" + str(r)
                          + "；J" + str(r) + "=I" + str(r) + "*F" + str(r)
                          + "；K" + str(r) + "=I" + str(r) + "*G" + str(r) + "/(C" + str(r) + "*30)"
                          + "；L" + str(r) + "=I" + str(r) + "-J" + str(r) + "-K" + str(r)
                          + "；M" + str(r) + "=1-L" + str(r) + "/I" + str(r))
            for col, value in values.items():
                cell = ws.cell(row=r, column=col, value=value)
                fill = INPUT_FILL if col in (3, 4, 5, 6, 7, 8) else CALC_FILL
                _text(cell, fill)
                if col in (5, 9, 10, 11, 12):
                    cell.number_format = INT_FMT
                if col in (6, 13):
                    cell.number_format = PCT_FMT
            ws.cell(row=r, column=15).alignment = LEFT
            ws.cell(row=r, column=15).font = Font(name=FONT_NAME, size=8, color="404040")
            row += 1
        ws.cell(row=row, column=1, value="合计").font = Font(name=FONT_NAME, size=10, bold=True)
        total = {
            9: sum(int(round(i["list_cents"].numerator / i["list_cents"].denominator)) for i in data["rows"]),
            10: sum(int(round(i["discount_cents"].numerator / i["discount_cents"].denominator)) for i in data["rows"]),
            11: sum(int(round(i["free_rent_cents"].numerator / i["free_rent_cents"].denominator)) for i in data["rows"]),
            12: sum(int(round(i["net_cents"].numerator / i["net_cents"].denominator)) for i in data["rows"]),
            13: int(data["equivalent"].rstrip("%").replace(".", "")) / 10000,
            14: data["required_role"],
            15: "整单等效折扣率 = 1 − L合计 ÷ I合计",
        }
        for col in range(1, 16):
            cell = ws.cell(row=row, column=col, value=total.get(col))
            cell.border = BORDER
            cell.font = Font(name=FONT_NAME, size=10, bold=True)
            cell.alignment = CENTER if col != 15 else LEFT
            cell.fill = HEADER_FILL
            if col in (9, 10, 11, 12):
                cell.number_format = INT_FMT
            if col == 13:
                cell.number_format = PCT_FMT
        row += 2

    _note(ws, row, "本表数值为 build 时的静态结果，可直接阅读；同构的活公式在「06-报价校核表」，"
                   "填入同样的输入即得同样的数与审批结论。", span)
    ws.sheet_view.showGridLines = False


CHECK_ROWS = 6
CHECK_FIRST = 5
CHECK_LAST = CHECK_FIRST + CHECK_ROWS - 1

RIB_SECTION = 21
RIB_HEADER = 22
RIB_FIRST = 23
RIB_LAST = RIB_FIRST + 4
RIC_HEADER = 29
RIC_FIRST = 30
RIC_LAST = RIC_FIRST + 4
THRESH_ROW = 36

CAP_A = "$B$" + str(RIB_FIRST) + ":$F$" + str(RIB_LAST)
CAP_B = "$B$" + str(RIC_FIRST) + ":$F$" + str(RIC_LAST)
THRESH_CELL = "$B$" + str(THRESH_ROW)
ROLE_RANGE = "$A$" + str(RIB_FIRST) + ":$A$" + str(RIB_LAST)
PROD_HEADER = "$B$" + str(RIB_HEADER) + ":$F$" + str(RIB_HEADER)
GM_ROW = str(RIB_LAST)


def _col_expr(product_ref: str) -> str:
    return "INDEX(" + CAP_A + ",0,MATCH(" + product_ref + "," + PROD_HEADER + ",0))"


def _col_expr_b(product_ref: str) -> str:
    return "INDEX(" + CAP_B + ",0,MATCH(" + product_ref + "," + PROD_HEADER + ",0))"


def _approver(rate_ref: str, product_ref: str, months_ref: str, role_count: int) -> str:
    """按上限表把比率翻译成「最低可批角色」：统计有多少档上限严格低于该比率，向上取一档。"""

    def one(col: str) -> str:
        rank = "MIN(" + str(role_count) + ",COUNTIF(" + col + ",\"<\"&" + rate_ref + ")+1)"
        return ("IF(" + rate_ref + ">MAX(" + col + "),\"线下特批\",INDEX(" + ROLE_RANGE + "," + rank + "))")

    return ("IF(OR(" + rate_ref + "=\"\"," + rate_ref + "<0),\"\","
            "IF(" + months_ref + ">=" + THRESH_CELL + "," + one(_col_expr_b(product_ref)) + ","
            + one(_col_expr(product_ref)) + "))")


def _checker_formulas(row: int) -> dict[int, str]:
    product = "B" + str(row)
    months = "C" + str(row)
    return {
        9: '=IF(COUNT(C{0}:E{0})<3,"",C{0}*D{0}*E{0})'.format(row),
        10: '=IF(I{0}="","",I{0}*F{0})'.format(row),
        11: '=IF(I{0}="","",I{0}*G{0}/(C{0}*30))'.format(row),
        12: '=IF(I{0}="","",I{0}-J{0}-K{0})'.format(row),
        13: '=IF(I{0}="","",1-L{0}/I{0})'.format(row),
        14: '=IF(OR(I{0}="",B{0}=""),"",' .format(row) + _limit(product, months) + ")",
        15: '=IF(OR(M{0}="",N{0}=""),"",ROUND((M{0}-N{0})*10000,0))'.format(row),
        16: "=IF(M" + str(row) + '="","",' + _approver("M" + str(row), product, months, 5) + ")",
    }


def _limit(product_ref: str, months_ref: str) -> str:
    col = "MATCH(" + product_ref + "," + PROD_HEADER + ",0)"
    role = "MATCH($B$2," + ROLE_RANGE + ",0)"
    return ("IF(" + months_ref + ">=" + THRESH_CELL + ",INDEX(" + CAP_B + ",MATCH($B$2," + ROLE_RANGE + ",0),"
            + col + "),INDEX(" + CAP_A + ",MATCH($B$2," + ROLE_RANGE + ",0)," + col + "))")


def sheet_checker(wb: Workbook, policy: Policy) -> None:
    ws = wb.create_sheet("06-报价校核表")
    span = 16
    _title(ws, "报价单校核表（空白填写位）：逐行算等效折扣率并推导审批层级", span)
    _note(ws, 3, "黄色格为输入区；灰列自动计算。整单审批层级取「超出最多的一行」，不取平均值、不取折扣最高的那一行。", span)
    _widths(ws, [6, 22, 9, 7, 15, 10, 9, 11, 16, 14, 18, 16, 12, 12, 12, 14])

    ws.cell(row=2, column=1, value="报价人角色 →")
    ws.cell(row=2, column=2, value=policy.sorted_roles()[0].name)
    ws.cell(row=2, column=2).fill = INPUT_FILL
    ws.cell(row=2, column=2).border = BORDER
    ws.cell(row=2, column=2).alignment = CENTER
    ws.cell(row=2, column=2).font = Font(name=FONT_NAME, size=10, bold=True)
    ws.cell(row=2, column=1).font = Font(name=FONT_NAME, size=9, bold=True, color="C00000")
    role_dv0 = DataValidation(type="list", formula1='"' + ",".join(item.name for item in policy.sorted_roles()) + '"',
                              allow_blank=False, showErrorMessage=True, errorTitle="角色不在矩阵内",
                              error="请从 5 个角色中选择")
    ws.add_data_validation(role_dv0)
    role_dv0.add("B2")

    _header(ws, 4, ["行", "空间产品", "租期(月)", "数量", "目录单价(分)", "折扣率", "免租天数",
                    "赠会议室(小时)", "目录额(分)", "折扣额(分)", "免租折算额(分)", "实收额(分)",
                    "等效折扣率", "适用上限", "超出(基点)", "本行所需审批"])
    for row in range(CHECK_FIRST, CHECK_LAST + 1):
        ws.cell(row=row, column=1, value=row - CHECK_FIRST + 1)
        formulas = _checker_formulas(row)
        for col, formula in formulas.items():
            ws.cell(row=row, column=col, value=formula)
        for col in range(1, 17):
            cell = ws.cell(row=row, column=col)
            fill = INPUT_FILL if col in (2, 3, 4, 5, 6, 7, 8) else CALC_FILL
            _text(cell, fill)
            if col in (5, 9, 10, 11, 12, 15):
                cell.number_format = INT_FMT
            if col in (6, 13, 14):
                cell.number_format = PCT_FMT
        ws.row_dimensions[row].height = 24

    ws.conditional_formatting.add("O" + str(CHECK_FIRST) + ":O" + str(CHECK_LAST),
                                  CellIsRule(operator="greaterThan", formula=["0"], fill=RED_FILL))
    ws.conditional_formatting.add("O" + str(CHECK_FIRST) + ":O" + str(CHECK_LAST),
                                  CellIsRule(operator="lessThanOrEqual", formula=["0"], fill=GREEN_FILL))

    prod_dv = DataValidation(type="list", formula1='"' + ",".join(item.name for item in policy.products) + '"',
                             allow_blank=True, showErrorMessage=True, errorTitle="产品名不在矩阵内",
                             error="请从 5 类空间产品中选择")
    ws.add_data_validation(prod_dv)
    prod_dv.add("B" + str(CHECK_FIRST) + ":B" + str(CHECK_LAST))

    row = CHECK_LAST + 2
    _section(ws, row, "整单汇总（自动）", span)
    row += 1
    first_row = row
    ws.cell(row=row, column=1, value="整单目录总额(分)")
    ws.cell(row=row, column=4, value="=SUM(I" + str(CHECK_FIRST) + ":I" + str(CHECK_LAST) + ")").number_format = INT_FMT
    row += 1
    ws.cell(row=row, column=1, value="整单实收总额(分)")
    ws.cell(row=row, column=4, value="=SUM(L" + str(CHECK_FIRST) + ":L" + str(CHECK_LAST) + ")").number_format = INT_FMT
    row += 1
    ws.cell(row=row, column=1, value="整单等效折扣率")
    ws.cell(row=row, column=4, value="=IF(D" + str(first_row) + "=0,\"\",1-D" + str(first_row + 1)
            + "/D" + str(first_row) + ")").number_format = PCT_FMT
    row += 1
    ws.cell(row=row, column=1, value="超出最多的一行")
    ws.cell(row=row, column=4, value="=IF(COUNT(O" + str(CHECK_FIRST) + ":O" + str(CHECK_LAST)
            + ")=0,\"\",MATCH(MAX(O" + str(CHECK_FIRST) + ":O" + str(CHECK_LAST) + "),O"
              + str(CHECK_FIRST) + ":O" + str(CHECK_LAST) + ",0))").number_format = "0"
    row += 1
    ws.cell(row=row, column=1, value="最大超出(基点)")
    ws.cell(row=row, column=4, value="=IF(COUNT(O" + str(CHECK_FIRST) + ":O" + str(CHECK_LAST)
            + ")=0,\"\",MAX(O" + str(CHECK_FIRST) + ":O" + str(CHECK_LAST) + "))").number_format = INT_FMT
    row += 1
    ws.cell(row=row, column=1, value="整单所需审批层级")
    ws.cell(row=row, column=4, value="=IF(D" + str(row - 2) + "=\"\",\"\",INDEX(P" + str(CHECK_FIRST)
            + ":P" + str(CHECK_LAST) + ",D" + str(row - 2) + "))")
    for r in range(first_row, row + 1):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        head = ws.cell(row=r, column=1)
        head.font = Font(name=FONT_NAME, size=10, bold=True)
        head.alignment = LEFT
        head.border = BORDER
        val = ws.cell(row=r, column=4)
        val.fill = HEADER_FILL
        val.border = BORDER
        val.alignment = CENTER
        val.font = Font(name=FONT_NAME, size=10, bold=True)

    ws.cell(row=RIB_SECTION - 2, column=1,
            value="以下为公式引用的上限参照块：请勿删除或移动行；门槛判断值在 B" + str(THRESH_ROW))
    ws.cell(row=RIB_SECTION - 2, column=1).font = Font(name=FONT_NAME, size=9, bold=True, color="C00000")

    _section(ws, RIB_SECTION, "上限参照 A：租期小于门槛（不含加成）", 6)
    _header(ws, RIB_HEADER, ["角色"] + [item.name for item in policy.products])
    for index, role in enumerate(policy.sorted_roles()):
        row = RIB_FIRST + index
        _text(ws.cell(row=row, column=1, value=role.name))
        for col, product in enumerate(policy.products, start=2):
            cell = ws.cell(row=row, column=col, value=policy.limit_bps(role.code, product.code, 0) / 10000)
            _pct(cell, CALC_FILL)

    _section(ws, RIC_HEADER - 1, "上限参照 B：租期达到门槛（含加成）", 6)
    _header(ws, RIC_HEADER, ["角色"] + [item.name for item in policy.products])
    for index, role in enumerate(policy.sorted_roles()):
        row = RIC_FIRST + index
        _text(ws.cell(row=row, column=1, value=role.name))
        for col, product in enumerate(policy.products, start=2):
            cell = ws.cell(row=row, column=col,
                           value=policy.limit_bps(role.code, product.code, policy.threshold_months) / 10000)
            _pct(cell, CALC_FILL)

    ws.cell(row=THRESH_ROW - 1, column=1, value="租期门槛(月)")
    ws.cell(row=THRESH_ROW - 1, column=1).font = Font(name=FONT_NAME, size=9, bold=True)
    ws.cell(row=THRESH_ROW, column=1, value="门槛值：")
    cell = ws.cell(row=THRESH_ROW, column=2, value=policy.threshold_months)
    cell.fill = INPUT_FILL
    cell.border = BORDER
    cell.alignment = CENTER
    cell.font = Font(name=FONT_NAME, size=10, bold=True)
    ws.cell(row=THRESH_ROW, column=3, value="个月（改动会同时改变 N 列上限与 P 列审批结论）")
    ws.cell(row=THRESH_ROW, column=3).font = Font(name=FONT_NAME, size=9, color="595959")

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "C5"


def build_workbook(policy: Policy) -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)
    sheet_readme(wb, policy)
    sheet_blank(wb, policy)
    sheet_example(wb, policy)
    sheet_benefits(wb, policy)
    sheet_examples(wb, policy)
    sheet_checker(wb, policy)
    wb.calculation.fullCalcOnLoad = True
    return wb
