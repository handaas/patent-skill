#!/usr/bin/env python3
"""Patent FTO Initial Screening & Topic Track Landscape Markdown Memo generator for patent-skill."""
from __future__ import annotations

from typing import Any, List, Mapping

from patent_fto_model import build_patent_fto_model
from patent_forensics import build_patent_forensics


def render_patent_fto_markdown(payload: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    model = core.get("patent_fto") or build_patent_fto_model(
        payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
    )
    forensics = core.get("patent_forensics") or build_patent_forensics(
        payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
    )

    if model.get("mode") == "topic_landscape":
        lines: List[str] = [
            f"# 技术赛道专利全景与 FTO 初筛简报 · {model.get('subject_name', '-')}",
            "",
            f"> **声明与口径边界**：{model.get('fto_disclaimer', '-')}",
            "",
            "## 一、赛道核心指标",
            "",
        ]
        for m in (model.get("kpis") or []):
            lines.append(f"- **{m.get('label', '-')}**：{m.get('value', '-')}（{m.get('hint', '')}）")
        lines.extend(["", "## 二、头部申请人竞争榜单 Top 10", ""])
        for i, a in enumerate((model.get("applicant_leaderboard") or [])[:10], start=1):
            lines.append(
                f"{i}. **{a.get('applicant', '-')}**：样本 {a.get('count', 0)} 件（{a.get('share_pct', '-')}）｜有效在权 {a.get('valid', 0)} 件｜发明型 {a.get('invention', 0)} 件｜最新申请 {a.get('latest_year', '-')}"
            )
        lines.extend(["", "## 三、FTO 法律有效性分桶", ""])
        for v in (model.get("validity_stat") or []):
            lines.append(f"- **{v.get('有效性', '-')}**：{v.get('数量', '-')} 件")
        lines.extend(["", "## 四、重点检索专利 Top 10", ""])
        records = model.get("search_records") or []
        if records:
            for i, r in enumerate(records[:10], start=1):
                lines.append(
                    f"{i}. **{r.get('专利名称', '-')}**（`{r.get('申请号', '-')}`）｜{r.get('申请人', '-')}｜{r.get('专利类型', '-')}｜{r.get('法律状态', '-')}｜{r.get('FTO风险初判', '-')}"
                )
        else:
            lines.append("- 当前未返回专利检索逐件记录。")
        lines.extend([
            "",
            "---",
            f"注：{forensics.get('methodology', '')} 完整 50 件 FTO 筛查台账与交互图谱请查阅同目录 `.xlsx` 与 `.html`。",
        ])
        return "\n".join(lines).rstrip() + "\n"

    lines = [
        f"# 专利布局与 FTO 初筛简报 · {model.get('subject_name', '-')}",
        "",
        f"> **声明与口径边界**：{model.get('fto_disclaimer', '-')}",
        "",
        "## 一、累计专利存量概况（申请与授权分列）",
        "",
    ]
    for k, v in (model.get("stats_kv") or {}).items():
        lines.append(f"- **{k}**：{v}")
    lines.extend(["", "## 二、法律有效性结构", ""])
    for v in (model.get("validity_stat") or []):
        lines.append(f"- **{v.get('有效性', '-')}**：{v.get('数量', '-')} 件")
    lines.extend(["", "## 三、质押 / 缴费 / 转让 / 驳回扩展线索", ""])
    for e in (model.get("ext_counts") or []):
        lines.append(f"- **{e['dimension']}**：{e['count']} 条")
    lines.extend(["", "## 四、检索代表专利 Top 10", ""])
    records = model.get("search_records") or []
    if records:
        for i, r in enumerate(records[:10], start=1):
            lines.append(f"{i}. **{r.get('专利名称', '-')}**（`{r.get('申请号', '-')}`）｜{r.get('专利类型', '-')}｜{r.get('法律状态', '-')}｜申请日 {r.get('申请日期', '-')}")
    else:
        lines.append("- 当前未返回专利检索逐件记录。")

    fkpis = forensics.get("summary_kpis") or {}
    ds_enabled = (payload.get("data_source") or {}).get("enabled_modules") or {}
    deep_on = bool(
        forensics.get("deep_probe_enabled")
        if "deep_probe_enabled" in forensics
        else ds_enabled.get("deep_probe_enabled", True)
    )
    own = forensics.get("ownership_breakdown") or {}
    lines.extend([
        "",
        "## 五、专利质量护城河、权属归属与关联流转核查" if deep_on else "## 五、专利质量护城河与代理结构",
        "",
        f"- **技术含金量（仅授权存量口径）**：{forensics.get('moat_note', '-')}",
        f"- **独立 vs 联合申请**：独权 {own.get('sole_count', 0)} 件｜联合研发 {own.get('joint_count', 0)} 件（联合占比 {own.get('joint_ratio_pct', '-')}；主要合作方：{own.get('top_co_applicants', '-')}）",
        f"- **代理机构集中度**：主导代理机构 `{fkpis.get('top_agency', '-')}`",
    ])
    if deep_on:
        lines.append(
            f"- **专利相对方关联区分（已核查 {fkpis.get('probed_counterparties', 0)} 家 / 内部关联 {fkpis.get('affiliate_counterparties', 0)} 家）**："
        )
        for cp in (forensics.get("counterparty_matrix") or [])[:6]:
            lines.append(
                f"  - [{cp.get('affiliation')}] **{cp.get('name')}**（{cp.get('ip_role')}，{cp.get('count', 1)} 项）：{cp.get('evidence_chain')}"
            )

    lines.extend([
        "",
        "---",
        f"注：{forensics.get('methodology', '')} 完整年度走势与权属表格请查阅同目录 `.xlsx` 与 `.html`。",
    ])
    return "\n".join(lines).rstrip() + "\n"
