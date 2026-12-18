"""Bounded rechecks for transfer dates whose ordering overlaps source pages."""
from collections import Counter
from itertools import groupby, zip_longest
from os import getenv
from pathlib import Path
from typing import Any, Callable

from common import _pagination_total, billing_unconfirmed
from page_checkpoint import (
    BATCH_ENV, CheckpointUnavailable, _observation_day, checkpoint_source, open_page_checkpoint,
)
from patent_transfer_counterparty import recheck_counterparty

TRANSFER_TOOL = "patent_bigdata_transfer_info"
MAX_TRANSFER_RECHECK_PAGES = 100
_SKILL_DIR = Path(__file__).absolute().parents[1]
_NEARBY_PAGE_SIZE_DELTAS = (-1, -3, 1, -4, 3, -6, -7, -9, -10)
_RECHECK_PAGE_SIZE_DELTAS = (-1, -13, -3, -2, -19, 1, -4, 3, -6, -7, -9, -10, -21, -16, -23)
_NO_GAIN_PAGES = 12
_MIN_PAGE_SIZES_PER_DATE = 3


def _date_windows(keys, total):
    """Return complete date intervals with duplicated event identities."""
    windows = {}
    start = 0
    for date, events in groupby(keys, lambda key: key[1]):
        records = list(events)
        end = start + len(records)
        deficit = len(records) - len(set(records))
        if deficit and (end < len(keys) or end == total):
            windows[date] = (start, end, deficit)
        start = end
    return windows


def _candidate_pages(size, observed_rows, total, windows, page_sizes=()):
    # Start with sizes near the original, then shift page boundaries further.
    # Within each length, prioritize dates with the largest remaining gaps.
    alternatives = page_sizes or tuple(size + delta for delta in _NEARBY_PAGE_SIZE_DELTAS)
    for other in alternatives:
        if not 1 <= other <= 50:
            continue
        candidates: dict[int, dict[str, int]] = {}
        for date, (start, end, deficit) in windows.items():
            for page in range(start // other + 1, (end - 1) // other + 2):
                if min(page * other, total) <= observed_rows:
                    candidates.setdefault(page, {})[date] = deficit
        for page in sorted(candidates, key=lambda page: (-sum(candidates[page].values()), page)):
            yield other, page, candidates[page]


def _prioritized_pages(size, keys, total, windows):
    """Spread the first probes across lengths and favor earlier duplicate positions."""
    alternatives = tuple(dict.fromkeys(
        length for delta in _RECHECK_PAGE_SIZE_DELTAS if 1 <= (length := size + delta) <= 50
    ))
    repeated = {}
    for date, (start, end, _) in windows.items():
        seen = set()
        positions = []
        for position in range(start, end):
            key = keys[position]
            if key in seen:
                positions.append(position)
            seen.add(key)
        repeated[date] = positions

    def score(candidate, *, favor_tail):
        length, page, targets = candidate
        first, last = (page - 1) * length, page * length
        duplicates = sum(first <= position < last for date in targets for position in repeated[date])
        changed_cuts = int(first % size != 0) + int(last % size != 0)
        tail_slots = 0
        for date in targets:
            start, end, _ = windows[date]
            tail_start = end - max(1, (end - start) * 3 // 10)
            tail_slots += max(0, min(last, end) - max(first, tail_start))
        return (-tail_slots if favor_tail else -duplicates, -changed_cuts,
                -duplicates if favor_tail else -tail_slots, -sum(targets.values()), page)

    lanes: dict[int, list[tuple[int, int, dict[str, int]]]] = {length: [] for length in alternatives}
    for candidate in _candidate_pages(size, len(keys), total, windows, alternatives):
        lanes[candidate[0]].append(candidate)
    queues = [sorted(lane, key=lambda candidate: score(candidate, favor_tail=i % 3 == 1))
              for i, lane in enumerate(lanes.values())]
    for rank in zip_longest(*queues):
        yield from (candidate for candidate in rank if candidate is not None)


def _validated_page(response, total, expected_dates, event_identity, read_rows, is_error):
    if billing_unconfirmed(response):
        return "billing_unconfirmed", None, [], []
    if not isinstance(response, dict) or is_error(response):
        return "error", None, [], []
    latest = _pagination_total(response.get("total"))
    meta = response.get("meta")
    if isinstance(meta, dict) and (meta.get("totalCapped") or meta.get("truncated")):
        return "capped_total", None, [], []
    if latest is None:
        return "missing_total", None, [], []
    if latest != total:
        return "total_changed", latest, [], []
    raw_rows = response.get("resultList")
    rows = read_rows(response)
    if not isinstance(raw_rows, list) or len(rows) != len(raw_rows) or len(rows) != len(expected_dates):
        return "short_page", latest, [], []
    keys = [event_identity(row) for row in rows]
    if not all(keys):
        return "unverified_transfer_identity", latest, [], []
    if [key[1] for key in keys] != expected_dates:
        return "date_position_changed", latest, [], []
    return "validated", latest, rows, keys


def recheck_transfers(
    report: dict, *, call: Callable, arguments: dict, budget: int, day: str,
    event_identity: Callable, read_rows: Callable, is_error: Callable, page_sizes=(), counterparty_budget=0,
) -> None:
    """Extend a verified contiguous prefix with distinct events from the same dates."""
    info = report["_pagination"]
    total, size = info["upstream_total"], info["page_size"]
    base = list(report["resultList"])
    expected_short = [info["pages_succeeded"]] if len(base) % size else []
    if (total is None or not base or info["stop_reason"] not in ("total_exhausted", "max_pages")
            or info["missing_total_pages"] or info["sampled_pages"] != list(range(1, info["pages_succeeded"] + 1))
            or info["short_pages"] != expected_short
            or len(base) != min(total, info["pages_succeeded"] * size)):
        return
    keys = [event_identity(row) for row in base]
    if not all(keys):
        return
    dates = [key[1] for key in keys]
    if dates != sorted(dates, reverse=True):
        return
    windows = _date_windows(keys, total)
    if not windows:
        return

    known = set(keys)
    counts = Counter(key[1] for key in known)
    primary_counts = counts.copy()
    day_slots = Counter(dates)
    if len(base) < total:
        # The last date may continue past the observed prefix.
        del day_slots[dates[-1]]
    evidence: dict[str, Any] = {
        "method": "same_date_page_size_recheck", "date": day, "call_budget": budget,
        "candidate_dates": list(windows), "pages": [], "pages_requested": 0, "rows_added": 0,
        "stop_reason": "candidate_pages_exhausted", "matched_reported_total": False,
    }
    info["transfer_recheck"] = evidence
    source = checkpoint_source(_SKILL_DIR, TRANSFER_TOOL) if getenv(BATCH_ENV) else TRANSFER_TOOL
    prioritized = not page_sizes and size >= 10
    candidates = (_prioritized_pages(size, keys, total, windows) if prioritized
                  else _candidate_pages(size, len(base), total, windows, page_sizes))
    evidence["planning"] = "duplicate_positions" if prioritized else "page_size_order"
    misses = 0
    tried_without_gain: dict[str, set[int]] = {date: set() for date in windows}
    covered_suffix_lengths: dict[int, int] = {}
    for other, page, targets in candidates if budget else ():
        open_dates = {date for date in targets if counts[date] < windows[date][1] - windows[date][0]}
        if not open_dates:
            continue
        cut = page * other
        if _observation_day() != day:
            evidence["stop_reason"] = "observation_date_changed"
            break

        args = {**arguments, "pageIndex": page, "pageSize": other}
        expected = dates[(page - 1) * other : page * other]
        entry = {"page_index": page, "page_size": other, "target_dates": sorted(open_dates, reverse=True),
                 "rows_added": 0, "reused": False}
        evidence["pages"].append(entry)
        try:
            with open_page_checkpoint(
                _SKILL_DIR, source=source,
                tool=TRANSFER_TOOL, arguments=args, page_size=other,
            ) as checkpoint:
                response = checkpoint.load(page) if checkpoint is not None else None
                entry["reused"] = response is not None
                writing = checkpoint if response is None else None
                if writing is not None:
                    billing_hold = writing.billing_page is not None
                    if billing_hold or writing.interrupted_page is not None:
                        status = "billing_unconfirmed" if billing_hold else "checkpoint_interrupted"
                        entry["status"] = evidence["stop_reason"] = status
                        break
                if response is None:
                    if prioritized and cut <= total and covered_suffix_lengths.get(cut, 0) >= other:
                        evidence["pages"].pop()
                        continue
                    if evidence["pages_requested"] >= budget:
                        evidence["pages"].pop()
                        evidence["stop_reason"] = "recheck_page_budget"
                        break
                    if _observation_day() != day:
                        entry["status"] = evidence["stop_reason"] = "observation_date_changed"
                        break
                    if writing is not None:
                        writing.begin(page)
                    evidence["pages_requested"] += 1
                    try:
                        response = call(TRANSFER_TOOL, args)
                    except Exception:
                        entry["status"] = evidence["stop_reason"] = "error"
                        break
                status, latest, rows, returned = _validated_page(
                    response, total, expected, event_identity, read_rows, is_error,
                )
                if status != "billing_unconfirmed" and _observation_day() != day:
                    status = "observation_date_changed"
                newly_seen = {key: row for key, row in zip(returned, rows) if key not in known}
                newly_seen_counts = Counter(key[1] for key in newly_seen)
                if any(counts[date] + count > day_slots[date]
                       for date, count in newly_seen_counts.items() if date in day_slots):
                    status = "date_count_conflict"
                if writing is not None:
                    if status == "billing_unconfirmed":
                        writing.mark_billing(page)
                    elif status == "validated":
                        writing.save(page, {"total": total, "resultList": rows}, total=total)
                    elif status in ("total_changed", "date_position_changed", "date_count_conflict"):
                        writing.invalidate()
                    elif status != "error":
                        writing.finish(page)
                elif checkpoint is not None and status in ("total_changed", "date_position_changed", "date_count_conflict"):
                    checkpoint.invalidate()
        except CheckpointUnavailable:
            entry["status"] = evidence["stop_reason"] = "checkpoint_interrupted"
            break

        entry["status"] = status
        if status == "total_changed":
            info.update(latest_total=latest, remaining_rows=None, unfetched_rows=None, remaining_pages=None)
        if status != "validated":
            evidence["stop_reason"] = status
            break
        added = {key: row for key, row in newly_seen.items() if key[1] in open_dates}
        known.update(added)
        counts.update(key[1] for key in added)
        report["resultList"].extend(added.values())
        entry["rows_added"] = len(added)
        entry["rows_verified"] = len(rows)
        evidence["rows_added"] += len(added)
        if prioritized:
            covered_suffix_lengths[cut] = max(covered_suffix_lengths.get(cut, 0), other)
            if added:
                misses = 0
                for page_lengths in tried_without_gain.values():
                    page_lengths.clear()
            else:
                misses += 1
                for date in open_dates:
                    tried_without_gain[date].add(other)
        if all(counts[date] == end - start for date, (start, end, _) in windows.items()):
            evidence["stop_reason"] = "target_dates_reconciled"
            break
        if prioritized and misses >= _NO_GAIN_PAGES and all(
            counts[date] == end - start or len(tried_without_gain[date]) >= _MIN_PAGE_SIZES_PER_DATE
            for date, (start, end, _) in windows.items()
        ):
            evidence["stop_reason"] = "no_additional_events"
            break

    if counterparty_budget and evidence["stop_reason"] in {
        "candidate_pages_exhausted", "recheck_page_budget", "no_additional_events",
    }:
        cross, added = recheck_counterparty(
            rows=report["resultList"], event_identity=event_identity, arguments=arguments, windows=windows,
            counts=counts, read_rows=read_rows, is_error=is_error, call=call, budget=counterparty_budget, day=day,
            skill_dir=_SKILL_DIR, source=source, tool=TRANSFER_TOOL,
        )
        evidence["counterparty"] = cross
        known.update(added)
        counts.update(key[1] for key in added)
        report["resultList"].extend(added.values())
    evidence["matched_reported_total"] = len(known) == total
    evidence["date_details"] = {
        date: {"expected_events": end - start, "primary_events": primary_counts[date],
               "verified_events": counts[date], "remaining_events": end - start - counts[date]}
        for date, (start, end, _) in windows.items()
    }
    evidence["remaining_events"] = sum(item["remaining_events"] for item in evidence["date_details"].values())
    evidence["validated_page_sizes"] = list(dict.fromkeys(
        item["page_size"] for item in evidence["pages"] if item["status"] == "validated"
    ))
    if evidence["rows_added"] or evidence.get("counterparty", {}).get("rows_added"):
        def by_date_and_event(row):
            key = event_identity(row)
            return key[1], key

        report["resultList"].sort(key=by_date_and_event, reverse=True)
