#!/usr/bin/env python3
"""Executive Conclusion Synthesis Engine for patent-skill (Severity x Confidence ranked, sample-gated)."""
from __future__ import annotations

import re
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

_SEV_WEIGHT = {
    "P0红线": 100.0,
    "P0阻断": 100.0,
    "高关注": 86.0,
    "合规核查(控股/管理)": 82.0,
    "合规核查(集团关联)": 74.0,
    "合规核查": 74.0,
    "中关注": 66.0,
    "核心发现": 58.0,
    "样本观察": 48.0,
    "提示参考": 42.0,
}

_PROTECTED_PHRASES = (
    "未提供当事人角色",
    "未按事件去重",
    "跨产品数量不可相加",
    "不代表独立案件数",
    "负面舆情提示",
    "主体未确认",
    "未返回下游行业",
    "不作违法定性",
    "采购侧统计为空，不能据此宣称该企业存在采购需求",
)

_PROTECTED_FEATURES = (
    "司法记录核验",
    "关联投资与司法暴露",
    "扩张活动与司法暴露",
    "扩张活动交叉线索",
    "采购与中标角色区分",
    "负面舆情提示",
)

_GAP_PREFIXES = ("主体解析受阻", "数据缺口", "数据状态", "输入未唯一")

_HEDGE_ONLY_RE = re.compile(
    r"(仅描述|仅表示|仅为|仅说明|仅按|不能据此|不代表|不等同|不直接|不作|不推断|不足以)"
)
_ACTION_RE = re.compile(r"(建议|优先|应当|核查|核验|跟进|重点|立即|纳入|锁定|预警|排查|切入|拓展)")


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _is_blocked_or_empty(report: Mapping[str, Any]) -> bool:
    subj = report.get("subject") or {}
    ds = report.get("data_source") or {}
    qr = ds.get("quality_report") or {}
    if subj.get("blocked_reason") or subj.get("requires_confirmation") or ds.get("blocked_reason"):
        return True
    if subj.get("resolved") is False:
        return True
    if "populated_sections" in qr and int(qr.get("populated_sections") or 0) == 0:
        return True
    return False


def _pagination_gate(report: Mapping[str, Any]) -> Dict[str, Any]:
    ds = report.get("data_source") or {}
    pag = ds.get("pagination") or {}
    hyg = ds.get("data_hygiene") or {}
    truncated: List[Tuple[str, int, int]] = []
    max_total = 0
    total_fetched = 0
    items = pag.items() if isinstance(pag, Mapping) else []
    for lbl, info in items:
        if not isinstance(info, Mapping):
            continue
        f = int(info.get("fetched") or info.get("count") or 0)
        t = int(info.get("total") or 0)
        total_fetched += f
        max_total = max(max_total, t)
        if t > f and f > 0:
            truncated.append((str(lbl), f, t))
    clean_n = int(hyg.get("clean_records") or hyg.get("clean_rows") or hyg.get("raw_records") or hyg.get("raw_total") or total_fetched or 0)
    small_truncated = any(f < 30 and t > f for _, f, t in truncated)
    return {
        "clean_n": clean_n,
        "max_total": max_total,
        "truncated": truncated,
        "small_truncated": small_truncated,
    }


def _detail_conf(sample_n: int, gate: Mapping[str, Any], *, is_stats: bool = False, is_deep: bool = False) -> Tuple[str, float]:
    if is_deep:
        return "高置信(多维核验)", 1.0
    if is_stats:
        return "高置信(全量统计)", 0.95
    trunc = gate.get("truncated") or []
    if sample_n >= 30:
        return f"中置信(样本{sample_n}条)", 0.85
    if trunc and sample_n > 0:
        _, f, t = trunc[0]
        return f"样本观察({f}/{t}条，可扩样复核)", 0.68
    if sample_n > 0:
        return f"样本观察(样本{sample_n}条)", 0.72
    return "线索观察(待补采)", 0.60


def _mk(
    severity: str,
    confidence: str,
    conf_score: float,
    layer: str,
    headline: str,
    evidence: str,
    action: str,
) -> Dict[str, Any]:
    sev = severity.strip() or "核心发现"
    w = _SEV_WEIGHT.get(sev, 52.0) * max(0.5, min(1.0, conf_score))
    act = action.strip().rstrip("。")
    if not act.startswith("建议"):
        act = "建议" + act
    hl = headline.strip().rstrip("。")
    ev = evidence.strip().rstrip("。")
    return {
        "severity": sev,
        "confidence": confidence,
        "score": round(w, 1),
        "layer": layer,
        "headline": hl,
        "evidence": ev,
        "action": act + "。",
        "summary_line": f"【{sev}｜{confidence}】{hl}；{act}。",
    }


def _apply_conclusions(
    report: Dict[str, Any],
    forensics_key: str,
    findings: List[Dict[str, Any]],
    *,
    consolidated_limit_note: str = "",
) -> Dict[str, Any]:
    if not findings:
        return report

    seen: set[str] = set()
    uniq: List[Dict[str, Any]] = []
    for item in sorted(findings, key=lambda x: (-float(x.get("score") or 0), x.get("headline", ""))):
        key = re.sub(r"\s+", "", item.get("headline", ""))[:26]
        if not key or key in seen:
            continue
        seen.add(key)
        uniq.append(item)

    top = uniq[:6]
    for idx, item in enumerate(top, 1):
        item["rank"] = idx

    core = report.setdefault("core_analysis", {})
    fobj = core.get(forensics_key)
    if isinstance(fobj, dict):
        fobj["synthesized_conclusions"] = top
    else:
        report["synthesized_conclusions"] = top

    existing_exec = list(report.get("executive_summary") or [])
    gap_lines = [str(x) for x in existing_exec if any(str(x).startswith(p) for p in _GAP_PREFIXES)]
    new_exec = gap_lines + [c["summary_line"] for c in top[:5]]
    report["executive_summary"] = list(dict.fromkeys(new_exec))

    old_insights = [x for x in (report.get("insights") or []) if isinstance(x, Mapping)]
    protected: List[Dict[str, Any]] = []
    other_informative: List[Dict[str, Any]] = []
    for ins in old_insights:
        feat = str(ins.get("feature") or "")
        blob = f"{feat} {ins.get('evidence', '')} {ins.get('interpretation', '')}"
        if feat in _PROTECTED_FEATURES or any(p in blob for p in _PROTECTED_PHRASES):
            protected.append(dict(ins))
        elif _ACTION_RE.search(str(ins.get("interpretation") or "")) and not _HEDGE_ONLY_RE.search(str(ins.get("interpretation") or "")):
            other_informative.append(dict(ins))

    synth_insights: List[Dict[str, Any]] = [
        {
            "feature": f"[{c['severity']}] {c['layer']}",
            "evidence": f"{c['evidence']}（{c['confidence']}）。",
            "interpretation": f"{c['headline']}；{c['action']}",
        }
        for c in top[:5]
    ]
    report["insights"] = synth_insights + protected + other_informative[:2]

    caliber = report.get("caliber")
    if isinstance(caliber, dict):
        gate = _pagination_gate(report)
        extra_bits: List[str] = []
        if consolidated_limit_note and consolidated_limit_note not in str(caliber.get("limit") or ""):
            extra_bits.append(consolidated_limit_note)
        if gate["small_truncated"]:
            lbl, f, t = gate["truncated"][0]
            gate_txt = f"采样边界提示：{lbl}当前采集 {f}/{t} 条，明细规律按样本观察解读，可按需扩大记录采集范围复核。"
            if "采样边界提示" not in str(caliber.get("limit") or ""):
                extra_bits.append(gate_txt)
        if extra_bits:
            caliber["limit"] = (str(caliber.get("limit") or "").rstrip("；。") + "；" + "；".join(extra_bits)).lstrip("；")

    return report


def _extract_findings(report: Mapping[str, Any]) -> List[Dict[str, Any]]:
    subj = report.get("subject") or {}
    core = report.get("core_analysis") or {}
    ds_en = (report.get("data_source") or {}).get("enabled_modules") or {}
    f = core.get("patent_forensics") or {}
    deep_on = bool(f.get("deep_probe_enabled") if "deep_probe_enabled" in f else ds_en.get("deep_probe_enabled", True))
    ext_on = bool(f.get("extended_enabled") if "extended_enabled" in f else ds_en.get("extended_enabled", True))
    gate = _pagination_gate(report)
    fk = f.get("summary_kpis") or {}
    out: List[Dict[str, Any]] = []

    if subj.get("mode") == "topic_landscape":
        sample_n = len(core.get("search_records") or [])
        conf, cs = _detail_conf(sample_n, gate)
        for tf in (f.get("topic_findings") or [])[:5]:
            out.append(_mk(
                str(tf.get("severity") or "核心发现"), conf, cs,
                str(tf.get("category") or "技术领域态势"),
                str(tf.get("title") or "-"),
                str(tf.get("detail") or "-"),
                str(tf.get("action") or "针对核心有效专利逐件核查权利要求并制定规避设计方案"),
            ))
        return out

    moat = _s(f.get("moat_note"), "")
    if moat and moat != "-":
        conf, cs = _detail_conf(0, gate, is_stats=True)
        out.append(_mk(
            "核心发现", conf, cs, "发明专利授权情况",
            moat.split("；")[0],
            f"发明授权 {fk.get('invention_grant_count', '-')} 件 / 累计授权 {fk.get('granted_total', '-')} 件（占比 {fk.get('invention_grant_share_pct', '-')}），申请与授权严格分列",
            "聚焦核心主营技术领域的有效发明授权专利开展 FTO 自由实施与侵权规避排查",
        ))

    risks = list(f.get("lifecycle_risks") or []) if ext_on else []
    if risks:
        r0 = risks[0]
        conf, cs = _detail_conf(len(core.get("search_records") or []), gate)
        risk_action = (
            "复核质押登记当前状态、年费状态及高价值专利转让去向（区分集团内部划转与对外出让）"
            if deep_on
            else "复核质押登记当前状态、年费缴纳状态及高价值专利转让登记明细"
        )
        out.append(_mk(
            "中关注", conf, cs, str(r0.get("category") or "专利生命周期风险"),
            f"识别 {len(risks)} 类权属/生命周期信号，首要：{r0.get('category', '-')}（{r0.get('count', 0)} 条）",
            str(r0.get("detail") or "-"),
            risk_action,
        ))

    ob = f.get("ownership_breakdown") if isinstance(f.get("ownership_breakdown"), Mapping) else {}
    ag = list(f.get("agency_concentration") or [])
    if ob or ag:
        conf, cs = _detail_conf(len(core.get("search_records") or []), gate)
        ag_txt = f"；头部代理机构「{ag[0].get('agency')}」占比 {ag[0].get('share_pct', '-')}" if ag else ""
        out.append(_mk(
            "核心发现", conf, cs, "权属独立性与代理集中度",
            f"样本独立申请 {ob.get('sole_count', 0)} 件 / 共同申请 {ob.get('joint_count', 0)} 件（共申比 {ob.get('joint_ratio_pct', '-')}）{ag_txt}",
            f"共申方线索：{ob.get('top_co_applicants', '-')}",
            "若存在高校或外部共同申请人，并购/合作前须核验排他许可与商业化权益归属",
        ))

    cps = list(f.get("counterparty_matrix") or []) if deep_on else []
    if cps:
        conf, cs = _detail_conf(len(cps), gate, is_deep=True)
        c0 = cps[0]
        out.append(_mk(
            "核心发现", conf, cs, "专利关联方与受让方核查",
            f"核查工商与股权记录 {len(cps)} 家权属对手方，首家：{c0.get('name', '-')}（{c0.get('ip_role', '-')} {c0.get('count', 0)} 件，{c0.get('affiliation', '-')}）",
            f"关联证据：{c0.get('evidence_chain', '-')}",
            "核实集团内划转与外部受让方背景，防范核心专利资产外流或隐性关联交易",
        ))
    return out


def synthesize_patent_conclusions(report: Dict[str, Any]) -> Dict[str, Any]:
    """Synthesize top ranked, numbered, confidence-tagged, actionable conclusions."""
    if not isinstance(report, dict) or _is_blocked_or_empty(report):
        return report
    findings = _extract_findings(report)
    if not findings:
        return report
    return _apply_conclusions(
        report,
        "patent_forensics",
        findings,
        consolidated_limit_note="各项指标的统计范围、资料来源和未披露事项见本附录。",
    )
