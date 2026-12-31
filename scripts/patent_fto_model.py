#!/usr/bin/env python3
"""Patent Tech Portfolio, Topic Track Landscape, Legal Status & FTO Screening model for patent-skill."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Optional


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    t = " ".join(str(v).split())
    return t or default


def _i(v: Any) -> Optional[int]:
    if v in (None, "", "-", "—", []) or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v)
    m = re.search(r"-?\d+", str(v).replace(",", ""))
    return int(m.group()) if m else None


def build_patent_fto_model(payload: Mapping[str, Any], *, dry_run: bool = False) -> Dict[str, Any]:
    """Build patent stock, topic landscape, legal validity, and FTO screening model."""
    subj = payload.get("subject") or {}
    core = payload.get("core_analysis") or {}
    mode = str(subj.get("mode") or "enterprise")
    is_topic = mode == "topic_landscape"
    canon = _s(subj.get("enterprise") or subj.get("keywords") or subj.get("match_raw"), "技术领域检索" if is_topic else "目标企业")
    requires_confirm = bool(subj.get("requires_confirmation"))

    stats_kv = dict(core.get("patent_stats") or {})
    type_stat = [dict(r) for r in (core.get("type_stat") or []) if isinstance(r, Mapping)]
    validity_stat = [dict(r) for r in (core.get("validity_stat") or []) if isinstance(r, Mapping)]
    status_stat = [dict(r) for r in (core.get("status_stat") or []) if isinstance(r, Mapping)]
    apply_trend = [dict(r) for r in (core.get("apply_trend") or []) if isinstance(r, Mapping)]
    grant_trend = [dict(r) for r in (core.get("grant_trend") or []) if isinstance(r, Mapping)]
    search_records = [dict(r) for r in (core.get("search_records") or []) if isinstance(r, Mapping)]
    applicant_leaderboard = [dict(r) for r in (core.get("applicant_leaderboard") or []) if isinstance(r, Mapping)]
    ipc_dist = [dict(r) for r in (core.get("ipc_dist") or []) if isinstance(r, Mapping)]
    topic_stats = dict(core.get("topic_stats") or {}) if isinstance(core.get("topic_stats"), Mapping) else {}

    ds_en = ((payload.get("data_source") or {}).get("enabled_modules") or {}) if isinstance(payload.get("data_source"), Mapping) else {}
    ext_on = bool(ds_en.get("extended_enabled", True))
    pledge_records = [dict(r) for r in (core.get("pledge_records") or []) if isinstance(r, Mapping)] if ext_on else []
    fee_records = [dict(r) for r in (core.get("fee_records") or []) if isinstance(r, Mapping)] if ext_on else []
    transfer_records = [dict(r) for r in (core.get("transfer_records") or []) if isinstance(r, Mapping)] if ext_on else []
    rejection_records = [dict(r) for r in (core.get("rejection_records") or []) if isinstance(r, Mapping)] if ext_on else []

    if is_topic:
        disclaimer = (
            "本技术领域全景与 FTO 初筛清单基于公开专利检索样本汇总申请人格局、类型结构、法律状态与 IPC 技术分支，"
            "供研发立项与自由实施风险初筛参考，不构成正式法律意见书；核心阻断专利仍须逐件比对权利要求书。"
        )
    elif ext_on:
        disclaimer = (
            "本清单与诊断看板仅作公开专利存量、法律状态及质押/缴费/转让/驳回线索初筛，不构成正式 FTO（自由实施）法律意见书；"
            "授权存量与申请存量口径对应不同申请批次，不直接相除推算“授权率/通过率”。"
        )
    else:
        disclaimer = (
            "本清单与诊断看板仅作公开专利存量、类型分布及法律状态初筛，不构成正式 FTO（自由实施）法律意见书；"
            "授权存量与申请存量口径对应不同申请批次，不直接相除推算“授权率/通过率”。"
        )

    ext_counts = (
        [
            {"dimension": "专利质押登记线索", "count": len(pledge_records)},
            {"dimension": "专利缴费明细线索", "count": len(fee_records)},
            {"dimension": "专利转让流转线索", "count": len(transfer_records)},
            {"dimension": "专利驳回失效线索", "count": len(rejection_records)},
        ]
        if ext_on
        else []
    )

    return {
        "mode": mode,
        "topic": _s(subj.get("topic") or canon),
        "subject_name": canon,
        "dry_run": dry_run,
        "extended_enabled": ext_on,
        "requires_confirmation": requires_confirm,
        "generated_at": _s((payload.get("data_source") or {}).get("generated_at"), dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        "fto_disclaimer": disclaimer,
        "stats_kv": stats_kv,
        "type_stat": type_stat,
        "validity_stat": validity_stat,
        "status_stat": status_stat,
        "apply_trend": apply_trend,
        "grant_trend": grant_trend,
        "search_records": search_records,
        "applicant_leaderboard": applicant_leaderboard,
        "ipc_dist": ipc_dist,
        "topic_stats": topic_stats,
        "kpis": [dict(m) for m in (payload.get("metrics") or []) if isinstance(m, Mapping)],
        "pledge_records": pledge_records,
        "fee_records": fee_records,
        "transfer_records": transfer_records,
        "rejection_records": rejection_records,
        "ext_counts": ext_counts,
    }
