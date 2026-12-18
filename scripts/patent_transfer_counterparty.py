"""Verify missing transfer events using the same service under a known counterparty."""
from itertools import zip_longest
import re

from common import _pagination_total, billing_unconfirmed
from page_checkpoint import CheckpointUnavailable, _observation_day, open_page_checkpoint
from patent_hygiene import norm_key


MAX_TRANSFER_COUNTERPARTY_PAGES = 20
_COMPANY = re.compile(r"^[\w\s()（）·.&＆-]{4,160}(?:有限公司|有限责任公司|股份公司|公司)$")


def _select(rows, event_identity, subject, windows, counts):
    known: dict[tuple[str, str, str], set[tuple[str, ...]]] = {}
    queries: dict[tuple[str, str, str], dict[str, set[str]]] = {}
    for row in rows:
        event = event_identity(row)
        if not event or event[1] not in windows:
            continue
        _, date, transferor, assignee = event
        if counts[date] >= windows[date][1] - windows[date][0]:
            continue
        if transferor == subject and assignee != subject:
            field, opposite = "assigneeList", assignee
        elif assignee == subject and transferor != subject:
            field, opposite = "transferorList", transferor
        else:
            continue
        items = row.get(field)
        items = items if isinstance(items, list) else [items]
        for item in items:
            name = (item.get("name") or item.get("entName") or item.get("companyName")
                    if isinstance(item, dict) else item)
            if not isinstance(name, str) or norm_key(name) != opposite or not _COMPANY.fullmatch(name.strip()):
                continue
            scope = (date, transferor, assignee)
            known.setdefault(scope, set()).add(event)
            name_id = item.get("nameId") if isinstance(item, dict) else None
            options = queries.setdefault(scope, {"names": set(), "ids": set()})
            options["names"].add(name.strip())
            if isinstance(name_id, str) and re.fullmatch(r"[A-Za-z0-9_-]{4,80}", name_id):
                options["ids"].add(name_id)
            break
    eligible = [scope for scope, events in known.items() if len(events) >= 2]
    if not eligible:
        return None
    scope = max(eligible, key=lambda k: (windows[k[0]][1] - windows[k[0]][0] - counts[k[0]], len(known[k]), k))
    options = queries[scope]
    if len(options["ids"]) == 1:
        query = {"keywordType": "nameId", "matchKeyword": next(iter(options["ids"]))}
    else:
        query = {"keywordType": "name", "matchKeyword": min(options["names"])}
    return scope, query, known[scope]


def _alternate_windows(first, last, total):
    # The two cuts straddle the start of the last quarter. A narrower page
    # can place the same part of the date nearer the opposite page boundary.
    middle = first + (last - first) * 2 // 3
    tail = first + (last - first) * 9 // 10
    cuts: dict[int, int] = {page * 50: 50 for page in range(first // 50 + 1, last // 50 + 2)}
    lengths = (37, 32, 42, 46, 48, 41, 43, 39, 49, 34, 35, 36, 29, 31, 33)
    remaining = []
    for length in lengths:
        low, high = first // length + 1, min(last, total - 1) // length + 1

        def priority(page, target):
            overlap = min(page * length, last + 1) - max((page - 1) * length, first)
            return (overlap * 2 < length, abs(page * length - target), -overlap, page)

        pages = range(low, high + 1)
        selected = tuple(dict.fromkeys(min(pages, key=lambda p: priority(p, target)) for target in (tail, middle)))
        for page in selected:
            if cuts.get(page * length, 0) < length:
                cuts[page * length] = length
                yield length, page
        remaining.append([(length, page) for page in reversed(pages) if page not in selected])
    for probes in zip_longest(*remaining):
        for probe in probes:
            if probe is None:
                continue
            length, page = probe
            if cuts.get(page * length, 0) < length:
                cuts[page * length] = length
                yield length, page


def recheck_counterparty(*, rows, event_identity, arguments, windows, counts, read_rows, is_error,
                         call, budget, day, skill_dir, source, tool):
    evidence = {"call_budget": budget, "pages_requested": 0, "rows_added": 0, "pages": [],
                "stop_reason": "no_verified_counterparty", "matched_events": 0}
    if arguments.get("keywordType") != "name":
        return evidence, {}
    subject = norm_key(arguments.get("matchKeyword"))
    selection = _select(rows, event_identity, subject, windows, counts)
    if selection is None:
        return evidence, {}
    scope, query, known = selection
    target = scope[0]
    known_applications = {key[0] for row in rows if (key := event_identity(row))}
    available = windows[target][1] - windows[target][0] - counts[target]
    evidence.update(date=target, direction="transferor" if subject == scope[1] else "assignee",
                    basis_events=len(known))
    candidates: dict[tuple[str, ...], dict] = {}
    overlap = set()
    date_positions: dict[int, str] = {}
    source_total = None
    first_position = last_position = None
    reason = "counterparty_window_read"

    def fetch(size, number):
        nonlocal source_total
        if _observation_day() != day:
            return "observation_date_changed", []
        request = {**query, "pageSize": size, "pageIndex": number}
        entry = {"page_size": size, "page_index": number, "reused": False}
        evidence["pages"].append(entry)
        try:
            with open_page_checkpoint(skill_dir, source=source, tool=tool, arguments=request, page_size=size) as cp:
                result = cp.load(number) if cp else None
                entry["reused"] = result is not None
                writing = cp if result is None else None
                if writing and writing.billing_page is not None:
                    return "billing_unconfirmed", []
                if writing and writing.interrupted_page is not None:
                    return "checkpoint_interrupted", []
                if result is None:
                    if evidence["pages_requested"] >= budget:
                        evidence["pages"].pop()
                        return "counterparty_page_budget", []
                    if writing:
                        writing.begin(number)
                    evidence["pages_requested"] += 1
                    try:
                        result = call(tool, request)
                    except Exception:
                        return "checkpoint_interrupted" if writing else "error", []
                if billing_unconfirmed(result):
                    if writing:
                        writing.mark_billing(number)
                    return "billing_unconfirmed", []
                if _observation_day() != day:
                    return "observation_date_changed", []
                total = _pagination_total(result.get("total")) if isinstance(result, dict) else None
                if total is not None and source_total is not None and total != source_total:
                    if cp:
                        cp.invalidate()
                    return "counterparty_total_changed", []
                if not isinstance(result, dict) or is_error(result) or total is None:
                    return "error", []
                meta = result.get("meta")
                offset = (number - 1) * size
                raw = result.get("resultList")
                records = read_rows(result)
                if (isinstance(meta, dict) and any(meta.get(k) for k in ("limitReached", "totalCapped", "truncated"))
                        or not isinstance(raw, list) or len(raw) != len(records)
                        or len(records) != min(size, max(0, total - offset))):
                    if cp:
                        cp.invalidate()
                    return "counterparty_page_invalid", []
                events = [event_identity(row) for row in records]
                if not all(events):
                    if cp:
                        cp.invalidate()
                    return "counterparty_page_invalid", []
                position_dates = {offset + i: e[1] for i, e in enumerate(events)}
                combined = {**date_positions, **position_dates}
                if (any(date_positions[p] != value for p, value in position_dates.items() if p in date_positions)
                        or list(value for _, value in sorted(combined.items())) != sorted(combined.values(), reverse=True)):
                    if cp:
                        cp.invalidate()
                    return "counterparty_date_changed", []
                if writing:
                    writing.save(number, {"total": total, "resultList": records}, total=total)
                date_positions.update(position_dates)
                source_total = total
                return "validated", list(zip(events, records))
        except CheckpointUnavailable:
            return "checkpoint_interrupted", []

    def collect(size, number):
        prior_entries = len(evidence["pages"])
        status, found = fetch(size, number)
        if len(evidence["pages"]) > prior_entries:
            evidence["pages"][-1]["status"] = status
        if status != "validated":
            return status, []
        for event, row in found:
            if event[1:] == scope:
                if event in known:
                    overlap.add(event)
                elif event[0] not in known_applications:
                    candidates.setdefault(event, row)
        if overlap and len(candidates) > available:
            return "counterparty_date_count_conflict", []
        return status, [event[1] for event, _ in found]

    # Use consecutive first-pass pages until the selected date is bracketed.
    for page in range(1, budget + 1):
        status, dates = collect(50, page)
        if status != "validated":
            reason = status
            break
        hits = [(page - 1) * 50 + i for i, date in enumerate(dates) if date == target]
        if hits:
            first_position = hits[0] if first_position is None else first_position
            last_position = hits[-1]
        if not dates or dates[-1] < target or (source_total is not None and page * 50 >= source_total):
            break
    if (reason == "counterparty_window_read" and first_position is not None and last_position is not None
            and source_total is not None and (not overlap or len(candidates) < available)):
        for size, page in _alternate_windows(first_position, last_position, source_total):
            status, _ = collect(size, page)
            if status != "validated":
                reason = status
                break
            if overlap and len(candidates) == available:
                break
    if reason in {"counterparty_window_read", "counterparty_page_budget"}:
        if not overlap:
            reason = "counterparty_overlap_missing"
        else:
            evidence["matched_events"] = len(overlap)
            evidence["rows_added"] = len(candidates)
            if candidates and len(candidates) == available:
                reason = "counterparty_date_reconciled"
            evidence["stop_reason"] = reason
            return evidence, candidates
    evidence["stop_reason"] = reason
    return evidence, {}
