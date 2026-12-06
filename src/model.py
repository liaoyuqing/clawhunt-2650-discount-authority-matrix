"""权限模型：从 data/matrix.yaml 读取唯一数据源，提供上限查询、租期加成、审批层级判定。

本模块不写任何数字常量：所有阈值都来自 YAML，改数据源即可整体重建文档与 Excel。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from fractions import Fraction
from pathlib import Path
from typing import Any, Mapping, Sequence

import yaml

from .pricing import (
    LineInput,
    QuoteComputation,
    QuoteError,
    bps_of,
    compute_quote,
    format_pct,
    fraction_from_bps,
)

SELF = "self"
OFFLINE = "offline"


@dataclass(frozen=True)
class Role:
    code: str
    name: str
    rank: int


@dataclass(frozen=True)
class Product:
    code: str
    name: str
    charging_unit: str


@dataclass(frozen=True)
class SpecialTerm:
    code: str
    name: str
    cap: str


@dataclass
class Policy:
    version: str
    title: str
    disclosure: str
    roles: list[Role]
    products: list[Product]
    limits: dict[str, dict[str, int]]
    threshold_months: int
    bonus_bps: int
    benefit_caps: dict[str, dict[str, int]]
    special_terms: list[SpecialTerm]
    special_approval: dict[str, dict[str, str]]
    examples: list[dict[str, Any]]
    raw: dict[str, Any] = field(default_factory=dict)

    # ---------- 基础查询 ----------
    def role(self, code: str) -> Role:
        for item in self.roles:
            if item.code == code:
                return item
        raise KeyError(f"未知角色 {code}")

    def product(self, code: str) -> Product:
        for item in self.products:
            if item.code == code:
                return item
        raise KeyError(f"未知空间产品 {code}")

    def term(self, code: str) -> SpecialTerm:
        for item in self.special_terms:
            if item.code == code:
                return item
        raise KeyError(f"未知特殊条款 {code}")

    def rank_of(self, code: str) -> int:
        return self.role(code).rank

    def role_by_rank(self, rank: int) -> Role:
        for item in self.roles:
            if item.rank == rank:
                return item
        raise KeyError(f"未知层级 {rank}")

    def sorted_roles(self) -> list[Role]:
        return sorted(self.roles, key=lambda item: item.rank)

    def base_limit_bps(self, role_code: str, product_code: str) -> int:
        """单元格值：不含租期加成的最大折扣率（基点）。"""
        return int(self.limits[role_code][product_code])

    def limit_bps(self, role_code: str, product_code: str, months: int) -> int:
        """实际适用上限：租期满门槛时加一次固定加成，不按档累加。"""
        base = self.base_limit_bps(role_code, product_code)
        return base + self.bonus_bps if months >= self.threshold_months else base

    def benefit_cap(self, role_code: str) -> Mapping[str, int]:
        return self.benefit_caps[role_code]

    def approval_role_code(self, role_code: str, term_code: str) -> str:
        return self.special_approval[role_code][term_code]

    def approval_role_name(self, role_code: str) -> str:
        """把审批映射里的角色代号渲染成人名，自身即可审批时返回「无需上级」。"""
        return "无需上级" if role_code == SELF else self.role(role_code).name

    # ---------- 审批层级 ----------
    def lowest_cover_role(self, product_code: str, rate_bps: int, months: int) -> str:
        """给定产品与等效折扣率，返回可批的最高（最低层级）角色；无人可批时返回 offline。"""
        for role in self.sorted_roles():
            if self.limit_bps(role.code, product_code, months) >= rate_bps:
                return role.code
        return OFFLINE

    def lowest_cover_cap_role(self, field_name: str, value: int) -> str:
        """赠送权益按角色上限找最低可批层级；超出最高档返回 offline。"""
        for role in self.sorted_roles():
            if int(self.benefit_caps[role.code][field_name]) >= value:
                return role.code
        return OFFLINE


@dataclass(frozen=True)
class LineVerdict:
    index: int
    product_code: str
    product_name: str
    months: int
    limit_bps: int
    base_limit_bps: int
    effective_bps: int
    excess_bps: int
    required_role: str


@dataclass(frozen=True)
class QuoteVerdict:
    role_code: str
    computation: QuoteComputation
    lines: Sequence[LineVerdict]
    max_excess_bps: int
    governing_line: int
    required_role: str
    benefit_overrun: bool
    special_terms: Sequence[str]
    offline: bool

    def required_role_name(self, policy: Policy) -> str:
        return "线下特批" if self.offline else policy.role(self.required_role).name


def load_policy(path: str | Path) -> Policy:
    """读取唯一数据源并做结构自检，避免半截 YAML 静默生成残缺矩阵。"""
    with open(path, "r", encoding="utf-8") as handle:
        raw = yaml.safe_load(handle)
    meta = raw.get("meta") or {}
    roles = [Role(**item) for item in raw["roles"]]
    products = [Product(**item) for item in raw["products"]]
    limits = {code: dict(row) for code, row in raw["limits_bps"].items()}
    if len(roles) != 5 or len(products) != 5:
        raise ValueError(f"矩阵约定为 5 角色 × 5 产品，数据源给出 {len(roles)} × {len(products)}")
    if set(limits) != {item.code for item in roles}:
        raise ValueError("limits_bps 的角色集合与 roles 不一致")
    for role in roles:
        if set(limits[role.code]) != {item.code for item in products}:
            raise ValueError(f"角色 {role.code} 的产品列不完整")
    bonus = raw["lease_bonus"]
    policy = Policy(
        version=str(meta.get("version", "")),
        title=str(meta.get("title", "")),
        disclosure=str(meta.get("disclosure", "")),
        roles=roles,
        products=products,
        limits=limits,
        threshold_months=int(bonus["threshold_months"]),
        bonus_bps=int(bonus["bonus_bps"]),
        benefit_caps={code: dict(row) for code, row in raw["benefit_caps"].items()},
        special_terms=[SpecialTerm(**item) for item in raw["special_terms"]],
        special_approval={code: dict(row) for code, row in raw["special_term_approval"].items()},
        examples=list(raw.get("examples") or []),
        raw=raw,
    )
    return policy


def line_inputs(example: Mapping[str, Any]) -> list[LineInput]:
    return [LineInput(**item) for item in example["lines"]]


def evaluate_quote(policy: Policy, role_code: str, lines: Sequence[LineInput],
                   special_terms: Sequence[str] = ()) -> QuoteVerdict:
    """整单判定：逐行算等效折扣率 → 找出超限最多的一行 → 合并权益与特殊条款 → 得出审批层级。"""
    computation = compute_quote(lines)
    verdicts: list[LineVerdict] = []
    for index, item in enumerate(computation.lines, start=1):
        line = item.line
        limit = policy.limit_bps(role_code, line.product, line.months)
        effective = bps_of(item.equivalent_rate)
        required = policy.lowest_cover_role(line.product, effective, line.months)
        verdicts.append(
            LineVerdict(
                index=index,
                product_code=line.product,
                product_name=policy.product(line.product).name,
                months=line.months,
                limit_bps=limit,
                base_limit_bps=policy.base_limit_bps(role_code, line.product),
                effective_bps=effective,
                excess_bps=effective - limit,
                required_role=required,
            )
        )
    worst = max(verdicts, key=lambda item: item.excess_bps)
    required_role = worst.required_role
    offline = required_role == OFFLINE
    if not offline:
        for item in verdicts:
            if item.required_role == OFFLINE:
                offline = True
                break
            required_role = _max_role(policy, required_role, item.required_role)
    if offline:
        required_role = OFFLINE
    caps = policy.benefit_cap(role_code)
    overrun = (computation.free_rent_days > int(caps["free_rent_days"])
               or computation.meeting_room_hours > int(caps["meeting_room_hours"]))
    if overrun:
        by_days = policy.lowest_cover_cap_role("free_rent_days", computation.free_rent_days)
        by_hours = policy.lowest_cover_cap_role("meeting_room_hours", computation.meeting_room_hours)
        if OFFLINE in (by_days, by_hours):
            offline = True
            required_role = OFFLINE
        else:
            required_role = _max_role(policy, required_role, by_days, by_hours)
    for term in special_terms:
        target = policy.approval_role_code(role_code, term)
        if target != SELF:
            required_role = _max_role(policy, required_role, target)
    return QuoteVerdict(
        role_code=role_code,
        computation=computation,
        lines=verdicts,
        max_excess_bps=worst.excess_bps,
        governing_line=worst.index,
        required_role=required_role,
        benefit_overrun=overrun,
        special_terms=list(special_terms),
        offline=offline,
    )


def _max_role(policy: Policy, *codes: str) -> str:
    ranks = [policy.rank_of(code) for code in codes if code != OFFLINE]
    if not ranks:
        return OFFLINE
    return policy.role_by_rank(max(ranks)).code


def example_summary(policy: Policy, example: Mapping[str, Any]) -> dict[str, Any]:
    """把一个 YAML 算例跑成文档可直接引用的数据块，保证文档数字与代码结果同源。"""
    inputs = line_inputs(example)
    verdict = evaluate_quote(policy, str(example["role"]), inputs,
                             example.get("special_terms") or ())
    rows = []
    for item, computed in zip(verdict.lines, verdict.computation.lines):
        rows.append({
            "index": item.index,
            "product": item.product_name,
            "months": item.months,
            "quantity": computed.line.quantity,
            "unit_price_cents": computed.line.unit_price_cents,
            "discount_bps": computed.line.discount_bps,
            "list_cents": computed.list_cents,
            "discount_cents": computed.discount_cents,
            "free_rent_days": computed.line.free_rent_days,
            "meeting_room_hours": computed.line.meeting_room_hours,
            "free_rent_cents": computed.free_rent_cents,
            "net_cents": computed.net_cents,
            "limit_bps": item.limit_bps,
            "base_limit_bps": item.base_limit_bps,
            "effective_bps": item.effective_bps,
            "excess_bps": item.excess_bps,
            "equivalent": format_pct(computed.equivalent_rate),
            "required_role": "线下特批" if item.required_role == OFFLINE else policy.role(item.required_role).name,
        })
    return {
        "id": example.get("id"),
        "title": example.get("title"),
        "focus": example.get("focus"),
        "role": policy.role(str(example["role"])).name,
        "role_code": str(example["role"]),
        "rows": rows,
        "list_total": verdict.computation.list_cents,
        "net_total": verdict.computation.net_cents,
        "equivalent": format_pct(verdict.computation.equivalent_rate),
        "governing_line": verdict.governing_line,
        "max_excess_bps": verdict.max_excess_bps,
        "required_role": verdict.required_role_name(policy),
        "required_role_code": verdict.required_role,
        "free_rent_days": verdict.computation.free_rent_days,
        "meeting_room_hours": verdict.computation.meeting_room_hours,
        "benefit_overrun": verdict.benefit_overrun,
    }


def limit_table_bps(policy: Policy, months: int = 0) -> list[list[int]]:
    """按角色 × 产品顺序导出上限表（供 Excel 与文档表格共用，months 传门槛值即含加成）。"""
    return [
        [policy.limit_bps(role.code, product.code, months) for product in policy.products]
        for role in policy.sorted_roles()
    ]

