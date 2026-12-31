#!/usr/bin/env python3
"""Patent Moat Quality, Topic Landscape, Agency Concentration, Fee/Pledge & Affiliate IP Forensics for patent-skill."""
from __future__ import annotations

import re
from typing import Any, Dict, List, Mapping, Optional


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _i(v: Any) -> Optional[int]:
    if v in (None, "", "-", "—", []) or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v)
    m = re.search(r"-?\d+", str(v).replace(",", ""))
    return int(m.group()) if m else None


def extract_ip_counterparties(
    subject_name: str,
    search_records: List[Mapping[str, Any]],
    transfer_records: List[Mapping[str, Any]],
    pledge_records: List[Mapping[str, Any]],
) -> List[Dict[str, Any]]:
    """Extract unique corporate joint-applicants, transfer assignees/assignors & pledgees from patent data."""
    counts: Dict[tuple[str, str], int] = {}
    short_subj = re.sub(r"(?:股份有限公司|有限责任公司|有限公司)$", "", subject_name or "").strip()

    def _bump(raw_names: Any, role: str) -> None:
        if isinstance(raw_names, list):
            for entry in raw_names:
                if isinstance(entry, Mapping):
                    _bump(entry.get("name") or entry.get("entName") or entry.get("companyName"), role)
                else:
                    _bump(entry, role)
            return
        if isinstance(raw_names, Mapping):
            _bump(raw_names.get("name") or raw_names.get("entName") or raw_names.get("companyName"), role)
            return
        txt = _s(raw_names, "")
        if not txt or txt == "-":
            return
        for part in re.split(r"[;,，、；\n]+", txt):
            nm = part.strip()
            if not nm or nm == subject_name or (short_subj and len(short_subj) >= 4 and nm == short_subj):
                continue
            if len(nm) <= 4 and not any(k in nm for k in ("公司", "集团", "大学", "学院", "所", "院", "局", "中心", "银行")):
                continue
            counts[(nm, role)] = counts.get((nm, role), 0) + 1

    for r in search_records:
        _bump(r.get("申请人"), "联合申请人")
    for r in transfer_records:
        for k in ("assigneeList", "transferorList", "受让人", "转让人", "assignee", "assignor", "transferTarget", "afterRightHolder", "beforeRightHolder", "rightHolder", "专利权人"):
            if k in r and r[k]:
                role_lbl = "转让人" if k in ("transferorList", "转让人", "assignor", "beforeRightHolder") else "转让受让人"
                _bump(r[k], role_lbl)
        if not any(k in r for k in ("assigneeList", "transferorList", "受让人", "转让人", "assignee", "afterRightHolder")):
            for k, v in r.items():
                if any(tok in str(k) for tok in ("受让", "转让", "权利人", "主体")) and v:
                    _bump(v, "转让交易方")
    for r in pledge_records:
        for k in ("patentPledgee", "pledgeeList", "pledgorList", "质权人", "出质人", "pledgee", "iprPledgeeName", "pledgeeName"):
            if k in r and r[k]:
                _bump(r[k], "专利质权/出质方")

    merged: Dict[str, Dict[str, Any]] = {}
    for (nm, role), cnt in sorted(counts.items(), key=lambda x: (-x[1], x[0][0])):
        if nm not in merged:
            merged[nm] = {"name": nm, "role": role, "count": cnt}
        else:
            if role not in merged[nm]["role"]:
                merged[nm]["role"] += f" / {role}"
            merged[nm]["count"] += cnt
    return sorted(merged.values(), key=lambda x: (-x["count"], x["name"]))


def _dry_run_patent_forensics(
    subject_name: str,
    *,
    deep_probe_enabled: bool = True,
    extended_enabled: bool = True,
) -> Dict[str, Any]:
    lifecycle_risks = (
        [
            {"category": "专利质押融资", "count": 1, "detail": "核心授权专利存在质权担保登记，并购/授权前需核查主债权履约状态"},
            {"category": "专利权属转让", "count": 1, "detail": "存在向内部子公司权属转移记录，需确认权属链完整性"},
            {"category": "驳回或未缴年费失效", "count": 1, "detail": "样本含已驳回/未缴年费终止线索，核查是否为非核心边缘方案"},
        ]
        if extended_enabled
        else []
    )
    counterparty_matrix = (
        [
            {
                "name": f"{subject_name[:6]}精密控制子公司",
                "ip_role": "联合申请人 / 转让交易方" if extended_enabled else "联合申请人",
                "count": 2 if extended_enabled else 1,
                "oper_status": "存续",
                "affiliation": "内部关联方/集团实体",
                "evidence_chain": "直接控股子公司（100%持股）",
                "is_affiliate": True,
            },
            *(
                [
                    {
                        "name": "示例商业银行科技支行",
                        "ip_role": "专利质权/出质方",
                        "count": 1,
                        "oper_status": "存续",
                        "affiliation": "外部第三方主体",
                        "evidence_chain": "未发现1–4级共同股权、实控人或高管交叉",
                        "is_affiliate": False,
                    }
                ]
                if extended_enabled
                else []
            ),
        ]
        if deep_probe_enabled
        else []
    )
    if deep_probe_enabled and extended_enabled:
        methodology = "结合发明含金量与联合研发、代理集中度、质押失效核查，以及对共研、受让与质权人内部集团归属与外部商业化区分。"
    elif extended_enabled:
        methodology = "结合发明含金量与联合研发、代理集中度，以及专利质押、年费、转让与驳回记录核查。"
    elif deep_probe_enabled:
        methodology = "结合发明含金量与联合研发、代理集中度，以及对联合申请人内部集团归属与外部合作方识别。"
    else:
        methodology = "结合发明含金量与联合研发、代理集中度，以及专利法律状态与申请授权趋势统计。"

    summary_kpis: Dict[str, Any] = {
        "granted_total": 35,
        "invention_grant_count": 20,
        "invention_grant_share_pct": "57.1%",
        "joint_app_ratio_pct": "10.0%",
        "top_agency": "示例知识产权代理有限公司(60.0%)",
    }
    if deep_probe_enabled:
        summary_kpis["probed_counterparties"] = 3 if extended_enabled else 1
        summary_kpis["affiliate_counterparties"] = 1
    if extended_enabled:
        summary_kpis["pledge_transfer_alerts"] = 2

    return {
        "mode": "enterprise",
        "dry_run": True,
        "deep_probe_enabled": bool(deep_probe_enabled),
        "extended_enabled": bool(extended_enabled),
        "summary_kpis": summary_kpis,
        "moat_note": "发明授权占有效/授权存量结构比 57.1%（严格分列发明申请与发明授权，不直接相除计算授权通过率）。",
        "ownership_breakdown": {
            "sole_count": 9,
            "joint_count": 1,
            "joint_ratio_pct": "10.0%",
            "top_co_applicants": "示例工业自动化研究院(1件)",
        },
        "agency_concentration": [
            {"agency": "示例知识产权代理有限公司", "count": 6, "share_pct": "60.0%"},
            {"agency": "示例华南专利代理事务所", "count": 3, "share_pct": "30.0%"},
        ],
        "lifecycle_risks": lifecycle_risks,
        "counterparty_matrix": counterparty_matrix,
        "probe_errors": [],
        "methodology": methodology,
    }


def _build_topic_landscape_forensics(core: Mapping[str, Any], topic_name: str, *, dry_run: bool) -> Dict[str, Any]:
    records = [r for r in (core.get("search_records") or []) if isinstance(r, Mapping)]
    applicants = [r for r in (core.get("applicant_leaderboard") or []) if isinstance(r, Mapping)]
    ipc_dist = [r for r in (core.get("ipc_dist") or []) if isinstance(r, Mapping)]
    tstats = dict(core.get("topic_stats") or {}) if isinstance(core.get("topic_stats"), Mapping) else {}
    sample_n = len(records)

    agency_counts: Dict[str, int] = {}
    for r in records:
        ag = _s(r.get("代理机构"), "")
        if ag and ag != "-":
            agency_counts[ag] = agency_counts.get(ag, 0) + 1
    agency_rows = [
        {"agency": k, "count": v, "share_pct": f"{v / max(1, sample_n) * 100:.1f}%"}
        for k, v in sorted(agency_counts.items(), key=lambda x: (-x[1], x[0]))[:8]
    ]
    top_agency_lbl = f"{agency_rows[0]['agency']}({agency_rows[0]['share_pct']})" if agency_rows else "-"

    valid_n = int(tstats.get("valid_count") or 0)
    pending_n = int(tstats.get("pending_count") or 0)
    inactive_n = int(tstats.get("inactive_count") or 0)
    inv_n = int(tstats.get("invention_count") or 0)
    cr3_pct = float(tstats.get("applicant_cr3_pct") or 0.0)
    tot_matches = int(tstats.get("total_matches") or sample_n)

    topic_findings: List[Dict[str, Any]] = []
    if applicants and sample_n > 0:
        top1 = applicants[0]
        top3_txt = "、".join(f"{a['applicant']}({a['count']}件/{a['share_pct']})" for a in applicants[:3])
        topic_findings.append({
            "category": "头部申请人竞争格局",
            "severity": "中关注" if cr3_pct >= 45 else "核心发现",
            "title": f"该领域公开专利 {tot_matches:,} 件，样本前 3 申请人合计占约 {cr3_pct:.1f}%（Top1「{top1['applicant']}」占 {top1['share_pct']}）",
            "detail": f"共识别 {len(applicants)} 家活跃申请主体；前三梯队：{top3_txt}。",
            "action": "围绕头部申请人持有的有效授权专利开展重点权利要求比对，评估专利交叉许可或绕道设计方案。",
        })

    if sample_n > 0:
        valid_pct = valid_n / sample_n * 100.0
        pend_pct = pending_n / sample_n * 100.0
        inact_pct = inactive_n / sample_n * 100.0
        topic_findings.append({
            "category": "FTO 法律有效性分层",
            "severity": "高关注" if valid_pct >= 45 else ("中关注" if valid_n > 0 else "核心发现"),
            "title": f"样本有效在权专利 {valid_n} 件（约 {valid_pct:.1f}%）、审查中 {pending_n} 件（{pend_pct:.1f}%）、失效/驳回 {inactive_n} 件（{inact_pct:.1f}%）",
            "detail": f"其中有效在权构成直接 FTO 排查重点，审查中需跟踪授权动态，已失效/驳回部分可作为公有技术方案借鉴。",
            "action": "优先对有效在权与实质审查阶段的核心专利逐件展开独立权利要求侵权风险排查。",
        })

    if sample_n > 0:
        inv_pct = inv_n / sample_n * 100.0
        ipc_txt = "、".join(f"{x['ipc']}({x['count']}件)" for x in ipc_dist[:4]) if ipc_dist else "样本未披露 IPC 分类"
        topic_findings.append({
            "category": "技术壁垒与 IPC 分支聚集",
            "severity": "核心发现",
            "title": f"发明型专利占比约 {inv_pct:.1f}%（{inv_n}/{sample_n} 件），核心 IPC 分支聚焦于 {ipc_dist[0]['ipc'] if ipc_dist else '-'}",
            "detail": f"主要 IPC 分类：{ipc_txt}；该领域活跃代理机构首位为「{top_agency_lbl}」。",
            "action": "高发明占比意味底层材料/工艺壁垒较强，新产品研发立项前应在主力 IPC 小类开展精细化检索与规避设计。",
        })

    peak_year = _s(tstats.get("peak_year"), "-")
    peak_cnt = int(tstats.get("peak_year_count") or 0)
    if peak_year != "-" and peak_cnt > 0:
        topic_findings.append({
            "category": "该领域申请活跃节奏",
            "severity": "提示参考",
            "title": f"样本申请高峰出现在 {peak_year} 年（{peak_cnt} 件），覆盖 {int(tstats.get('year_span_count') or 0)} 个年度",
            "detail": "受发明专利 18 个月早期公开滞后影响，近一年公开量可能低于实际提交量。",
            "action": "对近 18 个月未公开申请窗口保持持续季度监测，防范潜艇专利突发授权冲击。",
        })

    moat_note = (
        f"围绕「{topic_name}」检索公开专利 {tot_matches:,} 件，采样 {sample_n} 件中发明型占 {inv_n / max(1, sample_n) * 100:.1f}%、"
        f"有效在权占 {valid_n / max(1, sample_n) * 100:.1f}%，前 3 申请人集中度 CR3 约 {cr3_pct:.1f}%。"
    )

    return {
        "mode": "topic_landscape",
        "dry_run": bool(dry_run),
        "deep_probe_enabled": False,
        "summary_kpis": {
            "total_matches": tot_matches,
            "sample_count": sample_n,
            "valid_count": valid_n,
            "pending_count": pending_n,
            "inactive_count": inactive_n,
            "invention_share_pct": f"{inv_n / max(1, sample_n) * 100:.1f}%" if sample_n else "-",
            "applicant_cr3_pct": f"{cr3_pct:.1f}%",
            "top_agency": top_agency_lbl,
            "granted_total": valid_n,
            "invention_grant_count": inv_n,
            "invention_grant_share_pct": f"{inv_n / max(1, sample_n) * 100:.1f}%" if sample_n else "-",
            "probed_counterparties": 0,
            "affiliate_counterparties": 0,
            "pledge_transfer_alerts": valid_n,
        },
        "moat_note": moat_note,
        "topic_findings": topic_findings,
        "ownership_breakdown": {
            "sole_count": sample_n,
            "joint_count": 0,
            "joint_ratio_pct": "-",
            "top_co_applicants": "该领域多主体全景检索",
        },
        "agency_concentration": agency_rows,
        "lifecycle_risks": [
            {"category": f["category"], "count": sample_n, "detail": f"{f['title']}；{f['detail']}"}
            for f in topic_findings
        ],
        "counterparty_matrix": [],
        "probe_errors": [],
        "methodology": "基于技术领域公开专利检索样本，汇总头部申请人梯队、发明型技术壁垒占比、法律有效性 FTO 分层、年度申请趋势与 IPC 技术分支分布。",
    }


def build_patent_forensics(
    payload_or_model: Mapping[str, Any],
    *,
    probe_result: Optional[Mapping[str, Any]] = None,
    dry_run: bool = False,
    deep_probe_enabled: Optional[bool] = None,
    extended_enabled: Optional[bool] = None,
) -> Dict[str, Any]:
    """Compute invention quality, topic landscape, ownership, agency concentration & counterparty matrix."""
    core = payload_or_model.get("core_analysis") if "core_analysis" in payload_or_model else payload_or_model
    core = core if isinstance(core, Mapping) else {}
    subj = payload_or_model.get("subject") if isinstance(payload_or_model.get("subject"), Mapping) else {}
    ds_en = ((payload_or_model.get("data_source") or {}).get("enabled_modules") or {}) if isinstance(payload_or_model.get("data_source"), Mapping) else {}
    mode = str(subj.get("mode") or payload_or_model.get("mode") or "enterprise")
    subject_name = _s(payload_or_model.get("subject_name") or subj.get("enterprise") or subj.get("match_raw"), "目标企业")
    deep_on = bool(ds_en.get("deep_probe_enabled", True)) if deep_probe_enabled is None else bool(deep_probe_enabled)
    ext_on = bool(ds_en.get("extended_enabled", True)) if extended_enabled is None else bool(extended_enabled)

    if mode == "topic_landscape":
        return _build_topic_landscape_forensics(core, subject_name, dry_run=dry_run)

    if dry_run:
        return _dry_run_patent_forensics(subject_name, deep_probe_enabled=deep_on, extended_enabled=ext_on)

    type_stat = [r for r in (core.get("type_stat") or []) if isinstance(r, Mapping)]
    status_stat = [r for r in (core.get("status_stat") or []) if isinstance(r, Mapping)]
    search_records = [r for r in (core.get("search_records") or []) if isinstance(r, Mapping)]
    pledge_records = [r for r in (core.get("pledge_records") or []) if isinstance(r, Mapping)] if ext_on else []
    fee_records = [r for r in (core.get("fee_records") or []) if isinstance(r, Mapping)] if ext_on else []
    transfer_records = [r for r in (core.get("transfer_records") or []) if isinstance(r, Mapping)] if ext_on else []
    rejection_records = [r for r in (core.get("rejection_records") or []) if isinstance(r, Mapping)] if ext_on else []

    # 1. Patent quality within granted stock ONLY
    type_counts: Dict[str, int] = {}
    for r in type_stat:
        k = _s(r.get("名称/类型/状态/年份"), "")
        c = _i(r.get("数量"))
        if k and c is not None:
            type_counts[k] = c
    inv_grant = type_counts.get("发明授权", 0)
    utility = type_counts.get("实用新型", 0)
    design = type_counts.get("外观设计", 0)
    granted_stock = inv_grant + utility + design
    grant_share_pct = f"{(inv_grant / granted_stock) * 100:.1f}%" if granted_stock > 0 else "-"
    moat_note = (
        f"按累计授权/非纯申请存量结构测算：发明授权 {inv_grant} 件占（发明授权+实用新型+外观={granted_stock} 件）的 {grant_share_pct}；"
        "严格遵循『申请与授权分列，不跨批次直接相除计算授权通过率』规范。"
        if granted_stock > 0
        else "未获取完整的分类型授权存量结构，未做发明授权占比推算。"
    )

    # 2. Sole vs Joint ownership + Agency concentration
    sole_cnt = 0
    joint_cnt = 0
    agency_counts: Dict[str, int] = {}
    co_counts: Dict[str, int] = {}
    for r in search_records:
        appl = _s(r.get("申请人"), "")
        parts = [p.strip() for p in re.split(r"[;,，、；\n]+", appl) if p.strip() and p.strip() != "-"]
        if len(parts) >= 2:
            joint_cnt += 1
            for p in parts:
                if p != subject_name and subject_name not in p:
                    co_counts[p] = co_counts.get(p, 0) + 1
        elif len(parts) == 1:
            sole_cnt += 1
        ag = _s(r.get("代理机构"), "")
        if ag and ag != "-":
            agency_counts[ag] = agency_counts.get(ag, 0) + 1

    sample_n = max(1, len(search_records))
    joint_ratio = f"{(joint_cnt / sample_n) * 100:.1f}%" if search_records else "-"
    agency_rows = [
        {"agency": k, "count": v, "share_pct": f"{(v / sample_n) * 100:.1f}%"}
        for k, v in sorted(agency_counts.items(), key=lambda x: (-x[1], x[0]))[:8]
    ]
    top_agency_lbl = f"{agency_rows[0]['agency']}({agency_rows[0]['share_pct']})" if agency_rows else "-"

    # 3. Lifecycle / Fee / Pledge / Transfer / Rejection risks
    terminated_cnt = 0
    for st in status_stat:
        sname = _s(st.get("名称/类型/状态/年份"), "")
        cnt = _i(st.get("数量")) or 0
        if any(k in sname for k in ("终止", "失效", "驳回", "撤回", "未缴年费")):
            terminated_cnt += cnt

    lifecycle_risks: List[Dict[str, Any]] = []
    if ext_on and pledge_records:
        try:
            from risk_time_split import split_patent_pledge_by_recency
            pl_sp = split_patent_pledge_by_recency(pledge_records)
            pl_cur, pl_hist = int(pl_sp.get("current_count") or 0), int(pl_sp.get("historical_count") or 0)
            pl_detail = (
                f"采集到 {len(pledge_records)} 条专利质押记录（近期登记 {pl_cur} 条、历史登记 {pl_hist} 条），"
                "涉及相关专利的交易应逐件核验质押登记当前状态"
            )
        except Exception:
            pl_detail = f"采集到 {len(pledge_records)} 条专利质押记录，需排查质权担保是否影响许可或并购交割"
        lifecycle_risks.append({"category": "专利质押登记（时效分层）", "count": len(pledge_records), "detail": pl_detail})
    if ext_on and fee_records:
        overdue_n = sum(1 for r in fee_records if _i(r.get("patentPaidRemainDateNum")) is not None and (_i(r.get("patentPaidRemainDateNum")) or 0) < 0)
        urgent90_n = sum(1 for r in fee_records if _i(r.get("patentPaidRemainDateNum")) is not None and 0 <= (_i(r.get("patentPaidRemainDateNum")) or 0) <= 90)
        lifecycle_risks.append({
            "category": "专利年费续期与逾期预警",
            "count": len(fee_records),
            "detail": f"采集年费队列 {len(fee_records)} 条，其中已逾期/宽限期（<0天）{overdue_n} 条、90天内紧急续费 {urgent90_n} 条，建议优先核验高价值发明授权续缴状态",
        })
    if ext_on and transfer_records:
        tr_tail = "，需结合下表区分集团内部划转或外部受让/转让" if deep_on else "，建议逐件核对专利权转移登记与受让主体"
        lifecycle_risks.append({"category": "专利权属转让", "count": len(transfer_records), "detail": f"采集到 {len(transfer_records)} 条专利转让记录{tr_tail}"})
    if ext_on and (rejection_records or terminated_cnt > 0):
        lifecycle_risks.append({"category": "驳回复审与失效终止", "count": len(rejection_records) or terminated_cnt, "detail": f"采集驳回复审记录 {len(rejection_records)} 条 / 累计终止失效状态 {terminated_cnt} 件，建议结合代理机构分布与复审期限核查核心技术保护"})

    # 4. Classified Counterparty Matrix (only when deep_probe_enabled)
    probe_result = probe_result or {}
    cp_matrix: List[Dict[str, Any]] = []
    if deep_on:
        cp_matrix = list(probe_result.get("classified_counterparties") or [])
        if not cp_matrix:
            for raw_cp in extract_ip_counterparties(subject_name, search_records, transfer_records, pledge_records)[:10]:
                cp_matrix.append({
                    "name": raw_cp["name"],
                    "ip_role": raw_cp["role"],
                    "count": raw_cp["count"],
                    "oper_status": "-",
                    "affiliation": "待工商穿透核验",
                    "evidence_chain": "未完成关联主体穿透",
                    "is_affiliate": False,
                })

    aff_cnt = sum(1 for r in cp_matrix if r.get("is_affiliate"))
    summary_kpis: Dict[str, Any] = {
        "granted_total": granted_stock,
        "invention_grant_count": inv_grant,
        "invention_grant_share_pct": grant_share_pct,
        "joint_app_ratio_pct": joint_ratio,
        "top_agency": top_agency_lbl,
    }
    if deep_on:
        summary_kpis["probed_counterparties"] = int(probe_result.get("probed_count") or 0)
        summary_kpis["affiliate_counterparties"] = aff_cnt
    if ext_on:
        summary_kpis["pledge_transfer_alerts"] = len(pledge_records) + len(transfer_records) + len(rejection_records)

    if deep_on and ext_on:
        methodology = "结合发明授权结构占比（严守申请与授权分列口径）、共同申请与代理集中度、质押转让驳回画像，以及对专利交易与共研方内部关联属性识别。"
    elif ext_on:
        methodology = "结合发明授权结构占比（严守申请与授权分列口径）、共同申请与代理集中度，以及专利质押、年费、转让与驳回记录核查。"
    elif deep_on:
        methodology = "结合发明授权结构占比（严守申请与授权分列口径）、共同申请与代理集中度，以及对联合申请人内部关联属性识别。"
    else:
        methodology = "结合发明授权结构占比（严守申请与授权分列口径）、共同申请与代理集中度，以及专利法律状态与申请授权趋势统计。"

    return {
        "mode": "enterprise",
        "dry_run": False,
        "deep_probe_enabled": bool(deep_on),
        "extended_enabled": bool(ext_on),
        "summary_kpis": summary_kpis,
        "moat_note": moat_note,
        "ownership_breakdown": {
            "sole_count": sole_cnt,
            "joint_count": joint_cnt,
            "joint_ratio_pct": joint_ratio,
            "top_co_applicants": "、".join(f"{k}({v}件)" for k, v in sorted(co_counts.items(), key=lambda x: -x[1])[:5]) or "样本均为独立申请",
        },
        "agency_concentration": agency_rows,
        "lifecycle_risks": lifecycle_risks,
        "counterparty_matrix": cp_matrix,
        "probe_errors": list(probe_result.get("errors") or []) if deep_on else [],
        "methodology": methodology,
    }
