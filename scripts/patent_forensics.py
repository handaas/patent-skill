#!/usr/bin/env python3
"""L3 Patent Moat Quality, Agency Concentration & Fee/Pledge Forensics + L4 Affiliate IP Classification for patent-skill."""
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
            # Filter out natural persons / short noise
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
        # Generic scan when normalized Chinese keys used
        if not any(k in r for k in ("assigneeList", "transferorList", "受让人", "转让人", "assignee", "afterRightHolder")):
            for k, v in r.items():
                if any(tok in str(k) for tok in ("受让", "转让", "权利人", "主体")) and v:
                    _bump(v, "转让交易方")
    for r in pledge_records:
        for k in ("pledgeeList", "pledgorList", "质权人", "出质人", "pledgee", "iprPledgeeName", "pledgeeName"):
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


def _dry_run_patent_forensics(subject_name: str) -> Dict[str, Any]:
    return {
        "dry_run": True,
        "summary_kpis": {
            "granted_total": 35,
            "invention_grant_count": 20,
            "invention_grant_share_pct": "57.1%",
            "joint_app_ratio_pct": "10.0%",
            "top_agency": "示例知识产权代理有限公司(60.0%)",
            "probed_counterparties": 3,
            "affiliate_counterparties": 1,
            "pledge_transfer_alerts": 2,
        },
        "moat_note": "【样例演练】发明授权占有效/授权存量结构比 57.1%（严格分列发明申请与发明授权，绝不直接相除计算授权通过率）。",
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
        "lifecycle_risks": [
            {"category": "专利质押融资", "count": 1, "detail": "核心授权专利存在质权担保登记，并购/授权前需核查主债权履约状态"},
            {"category": "专利权属转让", "count": 1, "detail": "存在向内部子公司权属转移记录，需确认权属链完整性"},
            {"category": "驳回或未缴年费失效", "count": 1, "detail": "样本含已驳回/未缴年费终止线索，核查是否为非核心边缘方案"},
        ],
        "counterparty_matrix": [
            {
                "name": f"{subject_name[:6]}精密控制子公司（样例）",
                "ip_role": "联合申请人 / 转让交易方",
                "count": 2,
                "oper_status": "存续",
                "affiliation": "内部关联方/集团实体",
                "evidence_chain": "【样例演练】直接控股子公司（100%持股）",
                "is_affiliate": True,
            },
            {
                "name": "示例商业银行科技支行",
                "ip_role": "专利质权/出质方",
                "count": 1,
                "oper_status": "存续",
                "affiliation": "外部第三方主体",
                "evidence_chain": "未发现1–4级共同股权、实控人或高管交叉",
                "is_affiliate": False,
            },
        ],
        "probe_errors": [],
        "methodology": "【样例演练】结合 L3 发明含金量与联合研发/代理集中度/质押失效核查，以及 L4 跨企业 MCP 对共研/受让/质权人内部集团归属与外部商业化区分。",
    }


def build_patent_forensics(
    payload_or_model: Mapping[str, Any],
    *,
    probe_result: Optional[Mapping[str, Any]] = None,
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Compute L3 invention quality, ownership, agency concentration & lifecycle risks + L4 counterparty matrix."""
    core = payload_or_model.get("core_analysis") if "core_analysis" in payload_or_model else payload_or_model
    core = core if isinstance(core, Mapping) else {}
    subj = payload_or_model.get("subject") if isinstance(payload_or_model.get("subject"), Mapping) else {}
    subject_name = _s(payload_or_model.get("subject_name") or subj.get("enterprise") or subj.get("match_raw"), "目标企业")
    if dry_run:
        return _dry_run_patent_forensics(subject_name)

    type_stat = [r for r in (core.get("type_stat") or []) if isinstance(r, Mapping)]
    status_stat = [r for r in (core.get("status_stat") or []) if isinstance(r, Mapping)]
    search_records = [r for r in (core.get("search_records") or []) if isinstance(r, Mapping)]
    pledge_records = [r for r in (core.get("pledge_records") or []) if isinstance(r, Mapping)]
    fee_records = [r for r in (core.get("fee_records") or []) if isinstance(r, Mapping)]
    transfer_records = [r for r in (core.get("transfer_records") or []) if isinstance(r, Mapping)]
    rejection_records = [r for r in (core.get("rejection_records") or []) if isinstance(r, Mapping)]

    # L3 Check 1: Patent quality within granted stock ONLY (never divide 发明授权 by 发明申请!)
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
        "严格遵循『申请与授权分列，禁止跨批次直接相除计算授权通过率』规范。"
        if granted_stock > 0
        else "上游未返回完整的分类型授权存量结构，未做发明授权占比推算。"
    )

    # L3 Check 2: Sole vs Joint ownership + Agency concentration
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

    # L3 Check 3: Lifecycle / Fee / Pledge / Transfer / Rejection risks
    terminated_cnt = 0
    for st in status_stat:
        sname = _s(st.get("名称/类型/状态/年份"), "")
        cnt = _i(st.get("数量")) or 0
        if any(k in sname for k in ("终止", "失效", "驳回", "撤回", "未缴年费")):
            terminated_cnt += cnt

    lifecycle_risks: List[Dict[str, Any]] = []
    if pledge_records:
        lifecycle_risks.append({"category": "专利质押登记", "count": len(pledge_records), "detail": f"采集到 {len(pledge_records)} 条专利质押记录，需排查质权担保是否影响许可或并购交割"})
    if transfer_records:
        lifecycle_risks.append({"category": "专利权属转让", "count": len(transfer_records), "detail": f"采集到 {len(transfer_records)} 条专利转让记录，需结合下表区分集团内部划转或外部受让/转让"})
    if rejection_records or terminated_cnt > 0:
        lifecycle_risks.append({"category": "驳回与年费失效", "count": len(rejection_records) or terminated_cnt, "detail": f"驳回记录 {len(rejection_records)} 条 / 终止失效状态累计 {terminated_cnt} 件，建议结合缴费明细排除核心产品保护真空"})
    if fee_records:
        lifecycle_risks.append({"category": "专利年费维系明细", "count": len(fee_records), "detail": f"采集到 {len(fee_records)} 条缴费明细线索，可用于核对核心专利年费实缴持续性"})

    # L4 Classified Counterparty Matrix
    probe_result = probe_result or {}
    cp_matrix = list(probe_result.get("classified_counterparties") or [])
    if not cp_matrix:
        # Fallback unprobed list from L3 extraction so counterparties still remain visible
        for raw_cp in extract_ip_counterparties(subject_name, search_records, transfer_records, pledge_records)[:10]:
            cp_matrix.append({
                "name": raw_cp["name"],
                "ip_role": raw_cp["role"],
                "count": raw_cp["count"],
                "oper_status": "-",
                "affiliation": "待跨工商穿透核验",
                "evidence_chain": "未开启或未完成 L4 跨工商穿透",
                "is_affiliate": False,
            })

    aff_cnt = sum(1 for r in cp_matrix if r.get("is_affiliate"))
    return {
        "dry_run": False,
        "summary_kpis": {
            "granted_total": granted_stock,
            "invention_grant_count": inv_grant,
            "invention_grant_share_pct": grant_share_pct,
            "joint_app_ratio_pct": joint_ratio,
            "top_agency": top_agency_lbl,
            "probed_counterparties": int(probe_result.get("probed_count") or 0),
            "affiliate_counterparties": aff_cnt,
            "pledge_transfer_alerts": len(pledge_records) + len(transfer_records) + len(rejection_records),
        },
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
        "probe_errors": list(probe_result.get("errors") or []),
        "methodology": "结合 L3 发明授权结构占比（严守申请与授权分列口径）、共同申请与代理集中度、质押转让驳回画像，以及 L4 跨企业 MCP 对 IP 交易/共研方内部关联属性识别。",
    }
