# 会员空间平台 · 折扣权限矩阵模板

五级角色 × 五类空间产品的折扣权限矩阵模板：一份可填写/可演示的 Excel 工作簿 + 一份可执行的规则说明，
全部由 `data/matrix.yaml` 一个数据源生成，改数就重建，避免表格与文档两份数字打架。

## 交付物

| 文件 | 说明 |
| --- | --- |
| `deliverables/discount-authority-matrix.xlsx` | 6 个工作表：图示说明、空白模板、虚构示例版、权益与条款、等效折扣率演示、报价校核表 |
| `docs/discount-authority-rules.md` | 规则说明：角色/产品口径、25 格矩阵（基础与租期加成两档）、赠送权益、特殊条款、等效折扣率公式与算例、多行定级、越界特批 |
| `data/matrix.yaml` | 唯一数据源（角色、产品、25 格上限、租期加成、权益上限、条款审批映射、算例） |
| `data/quote-example.yaml` | 一张两行报价单的输入样例，用于跑通校核脚本 |
| `data/schema.sql` | 落库参考：配置表与报价表的字段约定（含 7 个公共字段） |

所有角色、折扣率、额度与算例金额均为**虚构演示数据**，与任何真实企业、真实价格、真实人员无关；
交付物中不出现客户名称，也不含任何真实凭据。

## 快速开始

```bash
python -m pip install -r requirements.txt

# 1. 从数据源重建 Excel（空白模板 + 示例版）
python scripts/build_matrix.py

# 2. 从数据源重建规则说明
python scripts/build_docs.py

# 3. 机器校验 4 条验收标准（EXIT 0 = 全 PASS）
python scripts/validate_matrix.py

# 4. 跑一张报价单，看逐行等效折扣率与审批层级
python scripts/check_quote.py --quote data/quote-example.yaml

# 5. 规则内核回归测试
python -m pytest tests -q
```

依赖：Python 3.9+、openpyxl、PyYAML；测试另需 pytest。不需要网络、不需要 Office，也不调用任何外部服务。

## 目录结构

```text
data/           唯一数据源、报价样例、落库参考 DDL
src/pricing.py  金额与折扣的精确运算内核（整数分 + 分数比率）
src/model.py    策略模型：上限查询、等效折扣率判定、多行定级、越界识别
src/excel.py    openpyxl 渲染：条件格式、数据校验、公式列
scripts/        build_matrix.py / build_docs.py / validate_matrix.py / check_quote.py
tests/          pytest 回归用例
docs/           生成的规则说明
deliverables/   生成的 Excel 工作簿
```

## 规则要点（详见 docs/discount-authority-rules.md）

1. 折扣率按报价单的**每一行**分别计算，不先把整单金额合并成一个比率。
2. 一单多行时，整单审批层级由**超出上限最多的一行**决定，其余行不参与定级。
3. 同时有折扣与免租期时，先折算：等效折扣率 = 1 − 实收总额 ÷ 目录总额，再与上限比对；
   免租折算金额 = 该行目录额 × 免租天数 ÷（租期月数 × 30）。
4. 租期满 24 个月时该角色上限加 2 个百分点，只加一档、不累加。
5. 超过总经理上限的折扣不允许在系统内提交，转线下特批。

金额一律以**分**存整数（100 分 = 1 元），比率用精确分数运算，只在展示时保留两位小数。

## 验收标准对应

| 验收点 | 在哪检查 | 机器校验 |
| --- | --- | --- |
| 5 角色 × 5 产品共 25 格，示例版全部填值 | `03-虚构示例版` 的 B6:F10 | `validate_matrix.py` 的 AC1 |
| 等效折扣率公式 + 2 个含免租期算例 | `docs/discount-authority-rules.md` 第六节 | AC2（用内核复算算例数字，回查文档是否出现同值） |
| 多行由超出最多的一行定级 | 文档第七节 + `data/quote-example.yaml` 跑出来的结论 | AC3（复算两行超出基点，核对定级行） |
| 同列上限随层级递增 | `03-虚构示例版` 两个区块（基础/加成后） | AC4（逐列比较，并核对与 YAML 是否一致） |

`python scripts/validate_matrix.py` 会逐条打印 PASS/FAIL、实际值与失败明细，退出码 0/1/2。

## 假设与已知限制

- 模板与规则只覆盖「会员空间平台」的招商报价场景，不含政府补贴价、渠道返点与关联方协议价。
- 折扣率上限、租期加成、权益额度均为虚构演示值，落库前须替换为业务确认值。
- Excel 的「05-等效折扣率演示」写的是生成时的静态数值，另附公式文本列；「06-报价校核表」才是活公式，
  打开后按填写位输入即可自动算。仓库侧不做公式重算（不依赖 Excel/LibreOffice）。
- 特殊条款额度（押金减免月数、延期天数）写在文档与 YAML 里，未在 Excel 内做逐月校验。
- 不含审批流后端与账号体系，只提供规则内核 `evaluate_quote` 作为接口桩的行为基准。

## 与系统对接点

- **上限来源**：导入 `data/matrix.yaml` 的 `limits_bps`、`lease_bonus`、`benefit_caps`、`special_term_approval`，
  带版本号发布，改版不改代码。
- **校核接口**：输入报价行与角色，输出逐行等效折扣率、超出基点、定级行、所需审批层级；
  返回值形状见 `scripts/check_quote.py --json` 的输出。
- **落库字段**：见 `data/schema.sql`，配置表与报价表都带 id / org_id / site_id / created_at / created_by /
  updated_at / deleted_at 7 个公共字段，删除一律软删除，金额列用整数分。
- **配置与密钥**：仓库不存任何凭据；如后续接入真实服务，连接参数只从环境变量读取。
