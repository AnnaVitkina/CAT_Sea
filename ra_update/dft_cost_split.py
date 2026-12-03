"""
DFT period-fee lane-leak alternative: slice a covering BAF Fee / EU ETS Fee
(DFT or period-only) instead of splitting lanes.
"""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass, field, replace
from datetime import date, timedelta

from openpyxl.styles import PatternFill

from .config import CHANGED_FILL_HEX, DATA_START_ROW, HEADER_COST_ROW
from .cost_map import CostColumn, match_period_fee_columns, parse_cost_header, period_fee_header
from .dates import format_ra_date, period_inside, periods_equal
from .lane_add import partition_periods_to_segments
from .lane_split import (
    compute_safe_write_validity,
    cost_update_leaks_outside_update,
)
from .period_fees import create_period_cost_column

GREEN = PatternFill(start_color=CHANGED_FILL_HEX, end_color=CHANGED_FILL_HEX, fill_type="solid")

# Weight DFT charges that may sit on a wider covering period cost
DFT_PERIOD_FEE_NAMES = frozenset({"BAF Fee", "EU ETS Fee"})
DFT_COST_SPLIT_CHARGE_TYPES = frozenset({"DFTBAF", "DFTEU_ETS"})


@dataclass
class QualifiedDftLeak:
    """One ETSBAF DFT write that would lane-split due to a covering period cost."""

    key: str
    lane_row: int
    lane_no: str
    lane_from: date
    lane_to: date
    update_from: date
    update_to: date
    covering: CostColumn
    costs: list[CostColumn]
    projected_new_rows: int
    charge_type: str = "DFTBAF"


@dataclass
class DftCostSplitDecision:
    prefer_cost_split: bool
    projected_new_rows: int
    qualified_count: int
    notes: list[str] = field(default_factory=list)


def is_dft_period_cost(cost: CostColumn) -> bool:
    """True for BAF/EU ETS Fee with DFT equipment or period-only (Sea FR)."""
    if cost.fee_name not in DFT_PERIOD_FEE_NAMES:
        return False
    if cost.valid_from is None or cost.valid_to is None:
        return False
    eq = (cost.equipment or "").strip().upper() or None
    return eq is None or eq == "DFT"


def costs_are_dft_period_only(costs: list[CostColumn]) -> bool:
    return bool(costs) and all(is_dft_period_cost(c) for c in costs)


# Back-compat aliases
is_dft_baf_cost = is_dft_period_cost
costs_are_dft_baf_only = costs_are_dft_period_only


def covering_dft_period_cost(
    costs: list[CostColumn],
    update_from: date,
    update_to: date,
) -> CostColumn | None:
    """Single DFT/period-only BAF or EU ETS Fee that fully contains the update."""
    containers = [
        c
        for c in costs
        if is_dft_period_cost(c)
        and c.valid_from is not None
        and c.valid_to is not None
        and period_inside(update_from, update_to, c.valid_from, c.valid_to)
    ]
    if len(containers) == 1:
        return containers[0]
    if len(containers) > 1:
        return max(
            containers,
            key=lambda c: (c.valid_to - c.valid_from).days,  # type: ignore[operator]
        )
    return None


covering_dft_baf_cost = covering_dft_period_cost


def projected_new_lane_rows(
    lane_from: date,
    lane_to: date,
    target_from: date,
    target_to: date,
) -> int:
    """How many *new* lane rows ensure_exact_validity_lane would add."""
    if periods_equal(lane_from, lane_to, target_from, target_to):
        return 0
    has_before = target_from > lane_from
    has_after = target_to < lane_to
    if not has_before:
        return 1 if has_after else 0
    n = 1  # duplicate target
    if has_after:
        n += 1
    return n


def simulate_projected_new_rows(
    leaks: list[QualifiedDftLeak],
) -> int:
    """
    Walk qualified leaks in order, simulating lane validity cuts, and sum
    duplicate rows that would be created.
    """
    seen_targets: set[tuple[int, date, date]] = set()
    lane_state: dict[int, list[tuple[date, date]]] = {}
    total = 0

    for leak in leaks:
        segs = lane_state.setdefault(
            leak.lane_row, [(leak.lane_from, leak.lane_to)]
        )
        host_i = None
        for i, (a, b) in enumerate(segs):
            if period_inside(leak.update_from, leak.update_to, a, b):
                host_i = i
                break
        if host_i is None:
            continue
        a, b = segs[host_i]

        class _Lane:
            valid_from = a
            valid_to = b

        t_from, t_to = compute_safe_write_validity(
            _Lane(), leak.costs, leak.update_from, leak.update_to  # type: ignore[arg-type]
        )
        key = (leak.lane_row, t_from, t_to)
        if key in seen_targets:
            continue
        seen_targets.add(key)
        n = projected_new_lane_rows(a, b, t_from, t_to)
        total += n
        new_segs: list[tuple[date, date]] = []
        for i, (x, y) in enumerate(segs):
            if i != host_i:
                new_segs.append((x, y))
                continue
            if t_from > x:
                new_segs.append((x, t_from - timedelta(days=1)))
            new_segs.append((t_from, t_to))
            if t_to < y:
                new_segs.append((t_to + timedelta(days=1), y))
        lane_state[leak.lane_row] = new_segs

    return total


def build_cost_split_segments(
    covering: CostColumn,
    update_periods: list[tuple[date, date]],
) -> list[tuple[date, date]]:
    """
    Abutting slices of the covering cost using update windows as cut points.

    Example: cover 01.07-31.10 + update 01.10-31.10
      → 01.07-30.09 | 01.10-31.10
    """
    if covering.valid_from is None or covering.valid_to is None:
        return []
    periods = [(covering.valid_from, covering.valid_to)]
    for u in update_periods:
        if period_inside(u[0], u[1], covering.valid_from, covering.valid_to):
            periods.append(u)
    return partition_periods_to_segments(periods)


def copy_cost_values_across_rows(ra, source: CostColumn, dest: CostColumn) -> int:
    """Copy currency / flat / punit cell values from source block to dest for all data rows."""
    ws = ra.ws
    pairs: list[tuple[int, int]] = []
    if source.currency_col and dest.currency_col:
        pairs.append((source.currency_col, dest.currency_col))
    if source.flat_col and dest.flat_col:
        pairs.append((source.flat_col, dest.flat_col))
    if source.punit_col and dest.punit_col:
        pairs.append((source.punit_col, dest.punit_col))
    if not pairs:
        return 0
    n = 0
    for row in range(DATA_START_ROW, ws.max_row + 1):
        for sc, dc in pairs:
            val = ws.cell(row, sc).value
            if val is None or val == "":
                continue
            cell = ws.cell(row, dc)
            cell.value = val
            src = ws.cell(row, sc)
            if src.has_style:
                cell.font = copy(src.font)
                cell.border = copy(src.border)
                cell.fill = copy(src.fill)
                cell.number_format = src.number_format
            n += 1
    return n


def retarget_period_cost_column(
    ra,
    cost: CostColumn,
    *,
    valid_from: date,
    valid_to: date,
) -> CostColumn:
    """
    Shrink/repurpose an existing period cost in place: update header + validity
    metadata, keep cell rates where they are.
    """
    fee_name = cost.fee_name or "BAF Fee"
    eq = cost.equipment
    header = period_fee_header(fee_name, eq, valid_from, valid_to)
    ws = ra.ws
    start = cost.start_col

    ws.cell(HEADER_COST_ROW, start).value = header
    ws.cell(HEADER_COST_ROW, start).fill = GREEN

    applies = ws.cell(4, start).value
    new_validity = (
        f"Validity period: from {format_ra_date(valid_from)} "
        f"to {format_ra_date(valid_to)}"
    )
    if isinstance(applies, str) and "Validity period:" in applies:
        lines = applies.splitlines()
        replaced = False
        out_lines: list[str] = []
        for line in lines:
            if (not replaced) and line.strip().lower().startswith("validity period:"):
                out_lines.append(new_validity)
                replaced = True
            else:
                out_lines.append(line)
        if not replaced:
            out_lines.insert(0, new_validity)
        ws.cell(4, start).value = "\n".join(out_lines)
    else:
        ws.cell(4, start).value = new_validity
    ws.cell(4, start).fill = GREEN

    fee, parsed_eq, v_from, v_to = parse_cost_header(header)
    updated = replace(
        cost,
        header=header,
        fee_name=fee or fee_name,
        equipment=parsed_eq,
        valid_from=v_from or valid_from,
        valid_to=v_to or valid_to,
    )
    # CostColumn is frozen — swap the entry in ra.cost_columns
    for i, c in enumerate(ra.cost_columns):
        if c.start_col == cost.start_col:
            ra.cost_columns[i] = updated
            break
    else:
        ra.cost_columns.append(updated)
    return updated


def apply_dft_period_cost_split(
    ra,
    covering: CostColumn,
    update_periods: list[tuple[date, date]],
) -> tuple[list[CostColumn], list[str]]:
    """
    Split a covering BAF/EU ETS period cost:
      - retarget the existing column to the first abutting segment
      - append new columns for the remaining segments (rates copied from original)

    Example: 01.07-31.10 + update 01.10-31.10
      → existing becomes 01.07-30.09; new column 01.10-31.10 at the end.
    """
    notes: list[str] = []
    fee_name = covering.fee_name or "BAF Fee"
    old_header = covering.header
    segments = build_cost_split_segments(covering, update_periods)
    if not segments:
        return [], ["DFT cost split: no segments for covering cost"]

    eq = covering.equipment  # None for period-only Sea FR
    created: list[CostColumn] = []

    first_from, first_to = segments[0]
    working = covering
    if not periods_equal(
        covering.valid_from, covering.valid_to, first_from, first_to
    ):
        working = retarget_period_cost_column(
            ra, covering, valid_from=first_from, valid_to=first_to
        )
        notes.append(
            f"DFT cost split: retargeted {old_header!r} → {working.header!r}"
        )
    created.append(working)

    for seg_from, seg_to in segments[1:]:
        existing = match_period_fee_columns(
            ra.cost_columns,
            fee_name=fee_name,
            equipment=eq,
            valid_from=seg_from,
            valid_to=seg_to,
        )
        if existing:
            col = existing[0]
        else:
            col = create_period_cost_column(
                ra,
                fee_name=fee_name,
                equipment=eq or "",
                valid_from=seg_from,
                valid_to=seg_to,
                template=working,
                prolong_from=working,
                rate_by=None,
            )
            # Rates still live on the (now retargeted) original column cells
            copied = copy_cost_values_across_rows(ra, working, col)
            notes.append(
                f"DFT cost split: created {col.header!r} "
                f"(copied {copied} cell values from retargeted {working.header!r})"
            )
        created.append(col)

    notes.append(
        f"DFT cost split: {old_header!r} → "
        + ", ".join(
            f"{format_ra_date(a)}-{format_ra_date(b)}" for a, b in segments
        )
        + " (first segment kept in place; later segments appended)"
    )
    return created, notes


apply_dft_baf_cost_split = apply_dft_period_cost_split


def prompt_dft_lane_vs_cost_split(
    *,
    projected_new_rows: int,
    qualified_count: int,
    interactive: bool,
    fee_labels: str | None = None,
) -> DftCostSplitDecision:
    """
    Ask once per run whether to split lanes or DFT period costs (BAF / EU ETS)
    whenever any qualified lane-leak cases exist. Shows how many new lane rows
    would be created. Non-interactive default: lane split.
    """
    if projected_new_rows <= 0 and qualified_count <= 0:
        return DftCostSplitDecision(
            prefer_cost_split=False,
            projected_new_rows=0,
            qualified_count=0,
            notes=[],
        )

    fees = fee_labels or "BAF Fee / EU ETS Fee DFT / period-only"

    print()
    print("-" * 72)
    print(
        f"ETSBAF *DFTBAF / *DFTEU_ETS: {qualified_count} lane-leak write(s) "
        f"would create about {projected_new_rows} new lane row(s) "
        f"(covering {fees} is wider than the update windows)."
    )
    print("Choose how to handle these cases:")
    print(
        f"  [1] Split lanes — create about {projected_new_rows} new lane row(s) "
        "(current behaviour)"
    )
    print(
        "  [2] Split the DFT BAF / EU ETS cost column(s) instead "
        "(keep lane validity)"
    )
    print("-" * 72)

    if not interactive:
        print("  Non-interactive: defaulting to [1] split lanes")
        return DftCostSplitDecision(
            prefer_cost_split=False,
            projected_new_rows=projected_new_rows,
            qualified_count=qualified_count,
            notes=[
                f"DFT BAF lane vs cost split: non-interactive default = lane split "
                f"(projected {projected_new_rows} new lane rows, {qualified_count} cases)"
            ],
        )

    from .baf_create import _tty_prompt

    raw = _tty_prompt("Choice", default="1")
    prefer_cost = str(raw).strip() == "2"
    choice_txt = "cost split" if prefer_cost else "lane split"
    return DftCostSplitDecision(
        prefer_cost_split=prefer_cost,
        projected_new_rows=projected_new_rows,
        qualified_count=qualified_count,
        notes=[
            f"DFT BAF lane vs cost split: user chose {choice_txt} "
            f"(projected {projected_new_rows} new lane rows, {qualified_count} cases)"
        ],
    )


def qualify_leak_for_cost_split(
    *,
    key: str,
    lane,
    costs: list[CostColumn],
    update_from: date,
    update_to: date,
    charge_type: str = "DFTBAF",
) -> QualifiedDftLeak | None:
    """Return a qualified leak when lane split would be DFT period-cover-only."""
    if lane.valid_from is None or lane.valid_to is None:
        return None
    if not period_inside(update_from, update_to, lane.valid_from, lane.valid_to):
        return None
    if periods_equal(update_from, update_to, lane.valid_from, lane.valid_to):
        return None
    if not costs_are_dft_period_only(costs):
        return None
    if not cost_update_leaks_outside_update(lane, costs, update_from, update_to):
        return None
    covering = covering_dft_period_cost(costs, update_from, update_to)
    if covering is None:
        return None
    t_from, t_to = compute_safe_write_validity(
        lane, costs, update_from, update_to
    )
    n = projected_new_lane_rows(lane.valid_from, lane.valid_to, t_from, t_to)
    if n <= 0:
        return None
    return QualifiedDftLeak(
        key=key,
        lane_row=lane.row,
        lane_no=str(lane.lane_no),
        lane_from=lane.valid_from,
        lane_to=lane.valid_to,
        update_from=update_from,
        update_to=update_to,
        covering=covering,
        costs=list(costs),
        projected_new_rows=n,
        charge_type=(charge_type or "DFTBAF").upper(),
    )
