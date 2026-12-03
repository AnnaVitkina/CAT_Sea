from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, timedelta

from .dates import format_ra_date, period_inside, periods_equal
from .lane_identity import locations_match
from .parsing import split_multi, value_in_multi
from .ra_model import RaLane, RateCardWorkbook

# Insert _BU after the OC_* service token: ...-OC_CNTR_CY-CY-GB... → ...-OC_CNTR_CY-CY_BU-GB...
_BU_INSERT_RE = re.compile(r"(OC_[A-Z0-9]+_[A-Z0-9]+-[A-Z0-9]+)-", re.IGNORECASE)

# SPOT service token ↔ contract service token embedded in KEY / SERVICE__C
# Longer contract tokens first when converting contract → SPOT.
_SPOT_CONTRACT_PAIRS: tuple[tuple[str, str], ...] = (
    ("OC_CNTR_SPOT", "OC_CNTR_CY-CY"),
    ("OC_RRBB_SPOT", "OC_RRBB"),
    ("OC_LOLO_SPOT", "OC_LOLO"),
)


def non_bu_key(key: str) -> str:
    """ONEY-...-CY-CY_BU-GBSOU-... → ONEY-...-CY-CY-GBSOU-..."""
    return (key or "").replace("_BU-", "-", 1)


def bu_key(key: str) -> str | None:
    """ONEY-...-CY-CY-GBSOU-... → ONEY-...-CY-CY_BU-GBSOU-... (None if already BU)."""
    k = (key or "").strip()
    if not k or "_BU-" in k:
        return None
    m = _BU_INSERT_RE.search(k)
    if not m:
        return None
    return k[: m.end(1)] + "_BU" + k[m.end(1) :]


def service_without_bu(service_c: str) -> str:
    """OC_CNTR_CY-CY_BU → OC_CNTR_CY-CY"""
    s = (service_c or "").strip()
    if s.upper().endswith("_BU"):
        return s[: -len("_BU")]
    return s.replace("_BU", "")


def _replace_service_token(key: str, old: str, new: str) -> str | None:
    """Replace one OC_* service token in a KEY; None if token not found."""
    k = (key or "").strip()
    if not k:
        return None
    upper = k.upper()
    token = old.upper()
    idx = upper.find(token)
    if idx < 0:
        return None
    end = idx + len(token)
    # Require token boundaries at start/- and end/- (avoid partial hits)
    left_ok = idx == 0 or k[idx - 1] == "-"
    right_ok = end == len(k) or k[end] in "-/"
    if not left_ok or not right_ok:
        return None
    return k[:idx] + new + k[end:]


def non_spot_key(key: str) -> str | None:
    """
    SPOT KEY → contract sibling.
    WLWH-OC_RRBB_SPOT-USGLS-ZADUR → WLWH-OC_RRBB-USGLS-ZADUR
    """
    k = (key or "").strip()
    if not k:
        return None
    for spot, contract in _SPOT_CONTRACT_PAIRS:
        hit = _replace_service_token(k, spot, contract)
        if hit is not None:
            return hit
    return None


def spot_key(key: str) -> str | None:
    """
    Contract KEY → SPOT sibling (BU stripped first so CY-CY_BU → OC_CNTR_SPOT).
    WLWH-OC_RRBB-USGLS-ZADUR → WLWH-OC_RRBB_SPOT-USGLS-ZADUR
    """
    k = (key or "").strip()
    if not k:
        return None
    if non_spot_key(k) is not None:
        return None
    base = non_bu_key(k) if "_BU-" in k else k
    for spot, contract in sorted(
        _SPOT_CONTRACT_PAIRS, key=lambda p: len(p[1]), reverse=True
    ):
        hit = _replace_service_token(base, contract, spot)
        if hit is not None:
            return hit
    return None


def service_contract_form(service_c: str) -> str:
    """
    Canonical contract SERVICE__C for SPOT↔contract (+ BU) family matching.
    OC_RRBB_SPOT → OC_RRBB; OC_CNTR_SPOT → OC_CNTR_CY-CY; OC_CNTR_CY-CY_BU → OC_CNTR_CY-CY.
    """
    s = service_without_bu(service_c).strip()
    if not s:
        return s
    su = s.upper()
    for spot, contract in _SPOT_CONTRACT_PAIRS:
        if su == spot.upper() or su == contract.upper():
            return contract
    return s


def _spot_family_keys(key: str) -> list[str]:
    """Related SPOT/contract/BU KEY strings for sibling lookup (excluding ``key``)."""
    out: list[str] = []
    seen: set[str] = {key}

    def _add(candidate: str | None) -> None:
        if not candidate or candidate in seen:
            return
        seen.add(candidate)
        out.append(candidate)

    ns = non_spot_key(key)
    if ns:
        _add(ns)
        _add(bu_key(ns))
    sp = spot_key(key)
    _add(sp)
    # Contract update may also need the BU form of its SPOT sibling's contract
    # (already covered). If key is SPOT, ns handles contract + BU.
    return out


def find_lanes_for_key(ra: RateCardWorkbook, key: str) -> tuple[list[RaLane], str | None]:
    """
    Resolve RA lanes for an update KEY.

    Collects *all* related lanes (do not stop at the first exact KEY hit):
      1) Exact KEY (including a part of slash-combined KEY cells)
      2) Slash rows with BU↔non-BU / SPOT↔contract siblings
      3) Standalone BU / SPOT sibling lanes

    Exact + SPOT sibling must both be returned when a contract remainder lane
    was added beside an existing SPOT lane — otherwise ETSBAF periods that fall
    inside the SPOT window only see the new contract lane and fail.

    When any returned lane still lacks the exact KEY, caller should slash-append
    and apply BU / SPOT preference write rules as applicable.
    """
    key = (key or "").strip()
    if not key:
        return [], None

    sibling_non_bu = non_bu_key(key) if "_BU-" in key else None
    sibling_bu = bu_key(key) if "_BU-" not in key else None
    spot_family = _spot_family_keys(key)

    def _dedupe(lanes: list[RaLane]) -> list[RaLane]:
        seen: set[int] = set()
        out: list[RaLane] = []
        for lane in lanes:
            if lane.row in seen:
                continue
            seen.add(lane.row)
            out.append(lane)
        return out

    hits: list[RaLane] = list(ra.find_by_key(key))
    via_spot = False
    via_bu = False

    # Slash-combined KEY rows containing this key or BU / SPOT siblings
    for lane in ra.lanes:
        if "/" not in (lane.key_raw or ""):
            continue
        parts = set(lane.keys)
        if key in parts:
            hits.append(lane)
            continue
        if sibling_non_bu and sibling_non_bu in parts:
            hits.append(lane)
            via_bu = True
            continue
        if sibling_bu and sibling_bu in parts:
            hits.append(lane)
            via_bu = True
            continue
        if "_BU-" not in key:
            matched_bu_part = False
            for part in parts:
                if "_BU-" in part and non_bu_key(part) == key:
                    hits.append(lane)
                    via_bu = True
                    matched_bu_part = True
                    break
            if matched_bu_part:
                continue
        if any(sib in parts for sib in spot_family):
            hits.append(lane)
            via_spot = True

    # Standalone BU siblings
    if sibling_non_bu:
        hits.extend(ra.find_by_key(sibling_non_bu))
        if ra.find_by_key(sibling_non_bu):
            via_bu = True
    if sibling_bu:
        hits.extend(ra.find_by_key(sibling_bu))
        if ra.find_by_key(sibling_bu):
            via_bu = True

    # Standalone SPOT ↔ contract siblings
    for sib in spot_family:
        sib_lanes = ra.find_by_key(sib)
        if sib_lanes:
            hits.extend(sib_lanes)
            via_spot = True

    lanes = _dedupe(hits)
    if not lanes:
        return [], None

    # Lanes that do not already carry this exact KEY need slash-append / notes
    needs_alias = [lane for lane in lanes if key not in lane.keys]
    if not needs_alias:
        return lanes, None

    if via_spot or any(
        any(sib in lane.keys for sib in spot_family) for lane in needs_alias
    ):
        via = next(
            (
                sib
                for sib in spot_family
                if any(sib in lane.keys for lane in needs_alias)
            ),
            spot_family[0] if spot_family else key,
        )
        return lanes, (
            f"KEY resolved via SPOT sibling {via} "
            f"(slash-append KEY/SERVICE for SPOT↔contract)"
        )

    if via_bu or sibling_non_bu or sibling_bu:
        via = sibling_non_bu or sibling_bu or key
        return lanes, (
            f"KEY resolved via {'non-BU' if sibling_non_bu else 'BU'} sibling {via} "
            f"(apply BU preference vs non-BU keys)"
        )

    return lanes, (
        f"KEY resolved via slash-combined KEY row (matched {key}; "
        f"apply BU preference vs non-BU keys)"
    )


@dataclass
class MatchResult:
    lanes: list[RaLane]
    ok: bool
    reason: str | None
    # When True: period BAF/ETS may be written on overlapping lane(s) even when
    # the update/cost window is not fully inside a single lane (and no contiguous
    # cover). Cost headers keep their period; effective days are the intersection
    # with lane validity (see cost_applies_on_lane).
    ets_wider_than_lane: bool = False


def lanes_overlapping_update(
    update_from: date,
    update_to: date,
    candidates: list[RaLane],
) -> list[RaLane]:
    """Lanes whose validity overlaps the update period (any shared days)."""
    out: list[RaLane] = []
    for lane in candidates:
        if lane.valid_from is None or lane.valid_to is None:
            continue
        if lane.valid_from <= update_to and lane.valid_to >= update_from:
            out.append(lane)
    out.sort(key=lambda l: (l.valid_from, l.valid_to, l.row))
    return out


def _country_ok(update_val: str, ra_val: str) -> bool:
    if not update_val:
        return True
    return update_val.strip().upper() == (ra_val or "").strip().upper()


def _origin_ok(update_origin: str, lane: RaLane) -> bool:
    """Origin from update may match Origin Port or Origin Postal (incl. aliases)."""
    return locations_match(update_origin, lane.origin_port, lane.origin_postal)


def _dest_ok(update_dest: str, lane: RaLane) -> bool:
    """Dest from update may match Destination Port or Postal (incl. aliases)."""
    return locations_match(update_dest, lane.dest_port, lane.dest_postal)


def validate_lane_details_excluding_validity(
    lane: RaLane,
    *,
    carrier: str,
    service_c: str,
    origin_country: str,
    dest_country: str,
    origin_code: str,
    dest_code: str,
) -> tuple[bool, str | None]:
    if carrier and lane.carrier and carrier.strip().upper() != lane.carrier.strip().upper():
        return False, f"Carrier mismatch: update={carrier!r} ra={lane.carrier!r}"

    if service_c and lane.service_c:
        if not value_in_multi(service_c, lane.service_c) and service_c.strip() != lane.service_c.strip():
            # BU ↔ non-BU and SPOT ↔ contract are the same lane family
            # (slash-append KEY/SERVICE later)
            u = service_contract_form(service_c).strip().upper()
            ra_norm = {
                service_contract_form(p).strip().upper()
                for p in split_multi(lane.service_c)
            }
            if not u or u not in ra_norm:
                return False, f"SERVICE__C mismatch: update={service_c!r} ra={lane.service_c!r}"

    if not _country_ok(origin_country, lane.origin_country):
        return False, (
            f"ORIGIN_COUNTRY mismatch: update={origin_country!r} ra={lane.origin_country!r}"
        )

    if not _country_ok(dest_country, lane.dest_country):
        return False, (
            f"DESTINATION_COUNTRY mismatch: update={dest_country!r} ra={lane.dest_country!r}"
        )

    if not _origin_ok(origin_code, lane):
        return False, (
            f"Origin mismatch: update={origin_code!r} "
            f"ra_port={lane.origin_port!r} ra_postal={lane.origin_postal!r}"
        )

    if not _dest_ok(dest_code, lane):
        return False, (
            f"Destination mismatch: update={dest_code!r} "
            f"ra_port={lane.dest_port!r} ra_postal={lane.dest_postal!r}"
        )

    if lane.valid_from is None or lane.valid_to is None:
        return False, "RA lane missing Valid from/Valid to"

    return True, None


def lanes_cover_without_gaps(
    update_from: date,
    update_to: date,
    candidates: list[RaLane],
) -> list[RaLane] | None:
    """
    Select lanes fully inside the update period whose validities cover it
    without gaps (including lanes created by prior splits/cuts).
    """
    inside = [
        lane
        for lane in candidates
        if lane.valid_from is not None
        and lane.valid_to is not None
        and period_inside(lane.valid_from, lane.valid_to, update_from, update_to)
    ]
    if not inside:
        return None

    inside.sort(key=lambda l: (l.valid_from, l.valid_to, l.row))

    selected: list[RaLane] = []
    covered_until: date | None = None

    for lane in inside:
        assert lane.valid_from is not None and lane.valid_to is not None
        if covered_until is None:
            if lane.valid_from > update_from:
                return None
            selected.append(lane)
            covered_until = lane.valid_to
        else:
            if lane.valid_from > covered_until + timedelta(days=1):
                return None
            if lane.valid_to <= covered_until:
                continue
            selected.append(lane)
            covered_until = lane.valid_to

        if covered_until >= update_to:
            return selected

    return None


def select_lane(
    candidates: list[RaLane],
    *,
    carrier: str,
    service_c: str,
    origin_country: str,
    dest_country: str,
    origin_code: str,
    dest_code: str,
    update_from,
    update_to,
    mode: str,
) -> MatchResult:
    """
    Match one or more RA lanes for an update.

    Order:
      1) exact validity match
      2) contiguous set of lanes inside the update that cover it without gaps
      3) single wider lane that contains the update (caller will cut/duplicate)
    """
    if not candidates:
        return MatchResult([], False, "No such lane (KEY not found in Rate Card)")

    if update_from is None or update_to is None:
        return MatchResult([], False, "Update row missing RATE_EFFECTIVE/EXPIRATION dates")

    detail_ok: list[RaLane] = []
    detail_failures: list[str] = []
    for lane in candidates:
        ok, reason = validate_lane_details_excluding_validity(
            lane,
            carrier=carrier,
            service_c=service_c,
            origin_country=origin_country,
            dest_country=dest_country,
            origin_code=origin_code,
            dest_code=dest_code,
        )
        if ok:
            detail_ok.append(lane)
        else:
            detail_failures.append(f"lane#{lane.lane_no}: {reason}")

    if not detail_ok:
        joined = " | ".join(detail_failures[:5])
        extra = "" if len(detail_failures) <= 5 else f" (+{len(detail_failures) - 5} more)"
        return MatchResult(
            [],
            False,
            f"KEY found but details did not match: {joined}{extra}",
        )

    # 1) Exact validity match
    exact = [
        lane
        for lane in detail_ok
        if periods_equal(update_from, update_to, lane.valid_from, lane.valid_to)
    ]
    if len(exact) == 1:
        return MatchResult(exact, True, None)
    if len(exact) > 1:
        nos = ", ".join(m.lane_no for m in exact)
        return MatchResult(
            [],
            False,
            f"Ambiguous: multiple RA lanes with identical validity ({nos})",
        )

    mode_u = mode.upper()

    # 2) Multi-lane cover without gaps (lanes fully inside the update)
    covered = lanes_cover_without_gaps(update_from, update_to, detail_ok)
    if covered:
        return MatchResult(covered, True, None)

    # 3) Update lies inside a single wider lane -> caller cuts/duplicates
    inside_one = [
        lane
        for lane in detail_ok
        if period_inside(update_from, update_to, lane.valid_from, lane.valid_to)
        and not periods_equal(update_from, update_to, lane.valid_from, lane.valid_to)
    ]
    if len(inside_one) == 1:
        return MatchResult(inside_one, True, None)
    if len(inside_one) > 1:
        nos = ", ".join(m.lane_no for m in inside_one)
        return MatchResult(
            [],
            False,
            f"Ambiguous: multiple RA lanes contain update period ({nos})",
        )

    # Explain failure
    validity_bits = []
    for lane in detail_ok:
        validity_bits.append(
            f"lane#{lane.lane_no}: {format_ra_date(lane.valid_from)}..{format_ra_date(lane.valid_to)}"
        )
    joined = " | ".join(validity_bits[:5])
    extra = "" if len(validity_bits) <= 5 else f" (+{len(validity_bits) - 5} more)"
    if mode_u == "BASE":
        return MatchResult(
            [],
            False,
            (
                f"BASE validity not identical, no contiguous lane cover, and update not "
                f"inside a single wider lane; update={update_from}..{update_to}: {joined}{extra}"
            ),
        )
    return MatchResult(
        [],
        False,
        (
            f"ETSBAF update not inside a single lane and no contiguous lane set covers "
            f"update={update_from}..{update_to}: {joined}{extra}"
        ),
    )
