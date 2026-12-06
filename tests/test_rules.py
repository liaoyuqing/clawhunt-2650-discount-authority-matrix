"""规则内核的回归测试：覆盖等价折扣率、租期加成、多行定级与越界判定。"""

from __future__ import annotations

import sys
from fractions import Fraction
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.model import OFFLINE, evaluate_quote, load_policy  # noqa: E402
from src.pricing import LineInput, bps_of, compute_line, format_pct  # noqa: E402

DATA = ROOT / "data" / "matrix.yaml"


@pytest.fixture(scope="module")
def policy():
    return load_policy(DATA)


def test_matrix_is_5x5(policy):
    assert len(policy.roles) == 5 and len(policy.products) == 5
    cells = [policy.base_limit_bps(role.code, product.code)
             for role in policy.roles for product in policy.products]
    assert len(cells) == 25 and all(value > 0 for value in cells)


def test_columns_increase_with_rank(policy):
    for product in policy.products:
        series = [policy.base_limit_bps(role.code, product.code) for role in policy.sorted_roles()]
        assert series == sorted(series) and len(set(series)) == len(series)


def test_lease_bonus_applies_once_at_threshold(policy):
    base = policy.base_limit_bps("sales", "open_desk")
    assert policy.limit_bps("sales", "open_desk", policy.threshold_months - 1) == base
    assert policy.limit_bps("sales", "open_desk", policy.threshold_months) == base + policy.bonus_bps
    assert policy.limit_bps("sales", "open_desk", policy.threshold_months * 3) == base + policy.bonus_bps


def test_free_rent_converts_to_rate():
    comp = compute_line(LineInput(product="private_office", months=24, quantity=1,
                                  unit_price_cents=480000, discount_bps=800, free_rent_days=9))
    assert comp.list_cents == 11520000
    assert comp.discount_cents == 921600
    assert comp.free_rent_cents == 144000
    assert comp.net_cents == 10454400
    assert comp.equivalent_rate == Fraction(37, 400)
    assert format_pct(comp.equivalent_rate) == "9.25%"


def test_pure_discount_equals_discount_rate():
    comp = compute_line(LineInput(product="open_desk", months=12, quantity=5,
                                  unit_price_cents=100000, discount_bps=700))
    assert bps_of(comp.equivalent_rate) == 700


def test_governing_line_is_max_excess(policy):
    lines = [
        LineInput(product="open_desk", months=12, quantity=10, unit_price_cents=120000, discount_bps=400),
        LineInput(product="meeting_room", months=6, quantity=4, unit_price_cents=90000,
                  discount_bps=900, free_rent_days=9),
    ]
    verdict = evaluate_quote(policy, "sales", lines)
    assert [item.excess_bps for item in verdict.lines] == [100, 800]
    assert verdict.governing_line == 2
    assert verdict.max_excess_bps == 800
    assert verdict.required_role == "operations_director"
    assert not verdict.offline


def test_offline_when_above_top_limit(policy):
    lines = [LineInput(product="meeting_room", months=12, quantity=2,
                       unit_price_cents=100000, discount_bps=2600)]
    verdict = evaluate_quote(policy, "general_manager", lines)
    assert verdict.offline and verdict.required_role == OFFLINE
    assert verdict.required_role_name(policy) == "线下特批"


def test_at_limit_is_not_over(policy):
    limit = policy.base_limit_bps("investment_manager", "private_office")
    lines = [LineInput(product="private_office", months=12, quantity=1,
                       unit_price_cents=1000000, discount_bps=limit)]
    verdict = evaluate_quote(policy, "investment_manager", lines)
    assert verdict.max_excess_bps == 0 and not verdict.offline


def test_special_term_raises_floor(policy):
    lines = [LineInput(product="open_desk", months=12, quantity=1,
                       unit_price_cents=100000, discount_bps=100)]
    plain = evaluate_quote(policy, "sales", lines)
    with_term = evaluate_quote(policy, "sales", lines, ["deposit_waiver"])
    assert policy.rank_of(with_term.required_role) >= policy.rank_of(plain.required_role)
    assert with_term.required_role == "operations_director"


def test_benefit_overrun_detected(policy):
    lines = [LineInput(product="meeting_room", months=6, quantity=1, unit_price_cents=100000,
                       discount_bps=100, free_rent_days=20)]
    verdict = evaluate_quote(policy, "sales", lines)
    assert verdict.benefit_overrun
