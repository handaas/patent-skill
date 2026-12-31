#!/usr/bin/env python3
"""V3 Step 2 — Compile data.json (+ optional ai_insights.json) into mode-specific final deliverables.

Mode-specific final deliverable matrix (`DELIVERABLE_MATRIX`):
  - `enterprise`      : Word (.docx) + Excel (.xlsx) + data.json (ZERO .html / .md / .pdf)
  - `compare`         : Word (.docx) + Excel (.xlsx) + data.json (ZERO .html / .md / .pdf)
  - `ip_audit`        : Word (.docx) + Excel (.xlsx) + data.json (ZERO .html / .md / .pdf)
  - `topic_landscape` : HTML看板 (.html) + Word (.docx) + Excel (.xlsx) + data.json (ZERO .md / .pdf)

For `emit_html=False` modes, chart HTML/SVG is rendered strictly in memory solely to rasterize
2x Retina PNG figures into the Word deliverable so ZERO `.html` files ever land on disk.
`--pdf` is retained as a harmless CLI compatibility no-op.
Automatically executes `verify_gate.py` at completion.
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import pathlib
import re
import sys
from typing import Any, Dict, List, Mapping, Optional

from common import json_dumps, print_json
from deliver_patent_diag import render_patent_diag_html
from deliver_patent_scenarios import (
    build_compare_workbook,
    build_ip_audit_workbook,
    build_patent_enterprise_docx,
    build_patent_scenario_docx,
    build_patent_topic_docx,
    render_compare_html,
    render_ip_audit_html,
)
from deliver_patent_workbook import build_patent_workbook
from patent_fto_model import build_patent_fto_model
from patent_scenarios import get_scenario_meta, resolve_scenario_mode
from v2_visual_kit import enhance_flagship_html, sanitize_scope_copy
from verify_gate import verify_directory


DELIVERABLE_MATRIX: Dict[str, Dict[str, bool]] = {
    "enterprise": {"emit_html": False, "emit_docx": True, "emit_xlsx": True, "emit_md": False, "emit_pdf": False},
    "compare": {"emit_html": False, "emit_docx": True, "emit_xlsx": True, "emit_md": False, "emit_pdf": False},
    "ip_audit": {"emit_html": False, "emit_docx": True, "emit_xlsx": True, "emit_md": False, "emit_pdf": False},
    "topic_landscape": {"emit_html": True, "emit_docx": True, "emit_xlsx": True, "emit_md": False, "emit_pdf": False},
}


def get_deliverable_spec(mode: str) -> Dict[str, bool]:
    key = str(mode or "enterprise").strip().lower()
    return dict(DELIVERABLE_MATRIX.get(key, DELIVERABLE_MATRIX["enterprise"]))


def _safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "").strip()).strip("_")
    return (cleaned or "企业分析")[:40]


def _purge_stale_outputs(out_dir: pathlib.Path, keep_paths: set[pathlib.Path]) -> None:
    resolved_keep = {p.resolve() for p in keep_paths}
    for legacy_name in ("report.html", "report.md"):
        leg = out_dir / legacy_name
        if leg.is_file():
            leg.unlink()
    for ext in ("*.html", "*.md", "*.pdf", "*.pptx", "*.xlsx", "*.docx"):
        for f in out_dir.glob(ext):
            if f.is_file() and f.resolve() not in resolved_keep:
                f.unlink()


def _merge_ai_insights(payload: Dict[str, Any], insights: Mapping[str, Any]) -> Dict[str, Any]:
    out = copy.deepcopy(payload)
    if isinstance(insights, Mapping) and isinstance(insights.get("data_insights"), list) and insights.get("data_insights"):
        out["data_insights"] = list(insights["data_insights"])
        out["data_insights_source"] = "ai_override"
    ds = out.setdefault("data_source", {})
    exec_hl = insights.get("executive_highlights")
    if isinstance(exec_hl, list) and exec_hl:
        out["executive_highlights"] = [dict(c) for c in exec_hl if isinstance(c, Mapping) and c.get("body")][:4]
    if isinstance(insights.get("executive_summary"), list) and insights["executive_summary"]:
        out["executive_summary"] = [str(x) for x in insights["executive_summary"] if str(x).strip()]
    if isinstance(insights.get("insights"), list) and insights["insights"]:
        out["insights"] = [dict(x) for x in insights["insights"] if isinstance(x, Mapping)]
    if insights.get("summary"):
        out["summary"] = str(insights["summary"])
    ds["ai_insights_applied"] = True
    ds["ai_insights_at"] = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    return out


_LEGACY_PLEDGE_COPY = (
    ("当前无新增或存续期质押负担，历史质押已注销，整体专利权属负担清洁", "融资、许可或并购前应逐件核验质押登记当前状态"),
    ("当前无存续期高危质押，历史质押已注销或超12个月窗口", "融资、许可或并购前应逐件核验质押登记当前状态"),
    ("当前存续有效质押须在融资、许可或并购交割前核验主债权与解押安排", "融资、许可或并购前应逐件核验质押登记当前状态"),
    ("不构成当前存续权利负担", "涉及相关专利的交易应核验质押登记当前状态"),
    ("核查已质押专利解押条件", "复核质押登记当前状态"),
    ("需优先核查当前有效质权担保是否影响许可或并购交割", "许可或并购交割前核验质押登记当前状态"),
    ("高紧迫关注（存在当前逾期宽限期年费、紧迫复审截止或有效质押，须优先处置）", "高紧迫关注（需核对年费或复审期限及样本质押登记状态）"),
    ("当前清洁 · 仅存历史记录（当前无在列高危质押与逾期风险，历史注销/终止已归档）", "已采记录包含历史事项，涉及相关专利的交易应核验质押登记当前状态"),
    ("低风险清洁（当前及历史公开维度均未检出异常质押或年费逾期线索）", "已采记录未见需优先处置的事项"),
    ("12个月前或已注销/终止专利质押", "历史组专利质押登记"),
    ("当前存续或近12月专利质押", "关注组专利质押登记"),
    ("历史/已注销专利质押", "历史专利质押登记"),
    ("有效/近期专利质押", "需复核的专利质押登记"),
    ("当前有效/近12个月质押", "质押关注组"),
    ("当前有效/近12月质押", "质押关注组"),
    ("当前有效质押", "质押关注组"),
    ("历史注销质押", "质押历史组"),
    ("历史/已注销质押", "质押历史组"),
    ("有效/近期质押", "质押关注组"),
    ("有效质押合计", "质押关注组合计"),
)


def _repair_pledge_copy(text: str, key: str) -> str:
    # Frozen bucket counts and legal status remain as recorded. Repair the
    # generated labels, which previously equated a date bucket with status.
    if key == "时效分层":
        return {"当前有效/近12月": "关注组", "历史/已注销": "历史组"}.get(text, text)
    if "质押" not in text:
        return text
    for old, new in _LEGACY_PLEDGE_COPY:
        text = text.replace(old, new)
    text = re.sub(r"当前有效/近12月 (?=\d)", "关注组 ", text)
    text = re.sub(r"历史(?:/已注销|已注销|注销) (?=\d)", "历史组 ", text)
    return re.sub(r"专利质押当前有效 (?=\d)", "专利质押关注组 ", text)


_REPORT_COPY = (
    ('高频专利质押反映知识产权融资活跃度或流动性需求；高频转出/转入体现技术资产剥离或外部引进。', '分别记录质押、转入和转出的登记日期及当事人。交易目的需结合相关合同核实。'),
    ('所有口径局限与样本边界已统一收口至本附录，结论严格基于已获取客观数据与标注置信度。', '各项指标的统计范围、资料来源和未披露事项见本附录。'),
    ('高驳回率或大面积因未缴年费终止专利提示技术布局质量波动或研发投入收缩。', '驳回与未缴年费终止属于不同处理结果，按公告分别统计。'),
    ('专利法律状态与效期/年费/质押风险双轨核查', '专利法律状态、年费及质押登记'),
    ('反映企业 IP 管理的规范化与核心合作通道', '可据此查找主要受托机构'),
    ('技术赛道专利全景与 FTO 初筛', '专利分布与 FTO 初筛'),
    ('是衡量核心技术壁垒的最关键指标。', '用于说明专利类型和有效状态的分布。'),
    ('构筑现实排他壁垒的核心在权资产', '记录显示权利有效，保护范围需核对权利要求'),
    ('核心底层技术护城河深度与持续', '发明专利分布与后续'),
    ('专利含金量与护城河口径提示', '授权专利类型占比'),
    ('生命周期与运营风控信号', '专利状态与相关事项'),
    ('高频 IPC 技术分支', '主要 IPC 分类'),
    ('风险时效分层综合研判', '按记录日期核查风险'),
    ('授权含金量与核心指标', '专利授权构成及主要指标'),
    ('发明专利护城河结构', '发明专利授权情况'),
    ('授权发明专利含金量', '有效发明专利占比'),
    ('质押风险双轨核查', '质押登记与变更记录'),
    ('核心底层技术壁垒', '相关技术领域'),
    ('或集团内资产腾挪', '或集团内的权利变更'),
    ('FTO 初筛研判', 'FTO 初筛结果'),
    ('侵权阻断研判口径', '需核对的权利范围'),
    ('赛道申请活跃节奏', '分年专利申请量'),
    ('赛道活跃代理机构', '主要代理机构'),
    ('技术赛道专利检索', '专利检索'),
    ('全景及FTO初筛', '分布及FTO初筛'),
    ('法律有效性分桶', '法律状态'),
    ('可执行落地举措', '后续安排'),
    ('量化事实与研判', '事实与说明'),
    ('核心技术壁垒', '专利保护情况'),
    ('实务推进上应', '建议'),
    ('实质排他壁垒', '权利保护范围'),
    ('技术护城河', '专利保护范围'),
    ('技术赛道', '技术领域'),
    ('专利全景', '专利分布'),
    ('趋势研判', '年度比较'),
    ('优势印证', '比较结果'),
    ('研判维度', '分析项目'),
    ('历史陈案', '历史案件'),
    ('护城河', '专利布局'),
    ('赛道', '该领域'),
)
_REPORT_FIELDS = frozenset({
    "summary", "abstract", "executive_summary", "headline", "body", "feature", "evidence",
    "interpretation", "topic", "sentence", "conclusion", "tag", "scope_note", "data_scope",
    "attention_points", "attention_text", "reference_basis", "limit", "hint", "label", "match_type",
    "action", "summary_text", "summary_line", "action_takeaway", "methodology_note", "fto_disclaimer",
    "executive_judgment", "source_tag", "pool_tag", "处理方式", "发现情况", "问题类型",
    'detail', 'layer', 'category', 'methodology',
})


def _refresh_report_copy(bundle: Dict[str, Any]) -> None:
    """Update earlier report prose only. Keep record titles, source text, codes and totals intact."""
    def rewrite(value, field):
        if isinstance(value, str) and field in _REPORT_FIELDS:
            for old, new in _REPORT_COPY:
                value = value.replace(old, new)
            return value
        if isinstance(value, list):
            for index, item in enumerate(value):
                value[index] = rewrite(item, field)
            return value
        if isinstance(value, dict):
            for key, item in value.items():
                value[key] = rewrite(item, key)
            return value
        return value

    # Titles in original records (news, patents, projects) and all identifier fields stay as supplied.
    for key in ("title", "subtitle", "summary", "abstract", "executive_summary", "executive_highlights",
                "insights", "data_insights", "decision_evidence", "metrics", "caliber", "caliber_formal",
                "synthesized_conclusions", "core_analysis"):
        if key in bundle:
            bundle[key] = rewrite(bundle[key], "headline" if key in ("title", "subtitle") else key)
    analysis = (bundle.get("core_analysis") or {}).get("patent_forensics") or {}
    for item in analysis.get("topic_findings") or []:
        if isinstance(item, dict) and "title" in item:
            item["title"] = rewrite(item["title"], "headline")
    for item in bundle.get("executive_highlights") or []:
        if isinstance(item, dict) and "title" in item:
            item["title"] = rewrite(item["title"], "headline")
    for key in ("quality_report", "data_hygiene"):
        source = bundle.get("data_source") or {}
        if key in source:
            source[key] = rewrite(source[key], key)


def _scrub_user_copy(obj: Any, *, key: str = "") -> Any:
    if key in (
        "mcp_server", "mcp_servers", "server", "server_name", "server_dir",
        "tool", "tools", "analysis_mode", "scenario_mode", "keywordType",
        "schema_version", "report_type", "domain", "kind", "path", "url",
        "product_id", "patentApplicationNum", "patentPubNum", "patentId", "_id",
        "pledge_records", "calPatentLegalStatus", "法律状态",
    ):
        return obj
    if key == "products" and isinstance(obj, list):
        return [_scrub_user_copy(x) for x in obj]
    if isinstance(obj, str):
        return sanitize_scope_copy(_repair_pledge_copy(obj, key))
    if isinstance(obj, list):
        return [_scrub_user_copy(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _scrub_user_copy(v, key=str(k)) for k, v in obj.items()}
    return obj


def _clean_v3_bundle(payload: Mapping[str, Any]) -> Dict[str, Any]:
    out = _scrub_user_copy(copy.deepcopy(dict(payload)))
    out["schema_version"] = "v3"
    ds = out.setdefault("data_source", {})
    ds.pop("semantic_review", None)
    scen_mode = resolve_scenario_mode(out)
    ds["scenario_mode"] = scen_mode
    core = out.setdefault("core_analysis", {})
    core["scenario_mode"] = scen_mode

    en = ds.get("enabled_modules") if isinstance(ds.get("enabled_modules"), Mapping) else {}
    pf = core.get("patent_forensics") if isinstance(core.get("patent_forensics"), dict) else None
    deep_on = bool(
        pf.get("deep_probe_enabled")
        if (isinstance(pf, Mapping) and "deep_probe_enabled" in pf)
        else en.get("deep_probe_enabled", scen_mode != "topic_landscape")
    )
    ext_on = bool(
        pf.get("extended_enabled")
        if (isinstance(pf, Mapping) and "extended_enabled" in pf)
        else en.get("extended_enabled", True)
    )
    if scen_mode == "enterprise":
        if not ext_on:
            for ckey in ("pledge_records", "fee_records", "transfer_records", "rejection_records"):
                core.pop(ckey, None)
            out.pop("risk_dual_track", None)
            core.pop("patent_fto", None)
            if isinstance(pf, dict):
                pf["extended_enabled"] = False
                pf["lifecycle_risks"] = []
                if isinstance(pf.get("summary_kpis"), dict):
                    pf["summary_kpis"].pop("pledge_transfer_alerts", None)
        if not deep_on and isinstance(pf, dict):
            pf["deep_probe_enabled"] = False
            pf["counterparty_matrix"] = []
            if isinstance(pf.get("summary_kpis"), dict):
                pf["summary_kpis"].pop("probed_counterparties", None)
                pf["summary_kpis"].pop("affiliate_counterparties", None)
    elif scen_mode == "ip_audit" and not deep_on:
        ia = core.get("ip_audit")
        if isinstance(ia, dict) and isinstance(ia.get("transfer_audit"), dict):
            ia["transfer_audit"]["counterparty_matrix"] = []

    if scen_mode in ("enterprise", "topic_landscape") and "patent_fto" not in core:
        core["patent_fto"] = build_patent_fto_model(out, dry_run=bool(ds.get("dry_run")))
    for k in ("abstract", "summary"):
        if out.get(k):
            out[k] = sanitize_scope_copy(out[k])
    if isinstance(out.get("executive_summary"), list):
        out["executive_summary"] = [sanitize_scope_copy(x) for x in out["executive_summary"]]
    if isinstance(out.get("caliber"), dict) and out["caliber"].get("limit"):
        out["caliber"]["limit"] = sanitize_scope_copy(out["caliber"]["limit"])
    return out


def compile_deliverables(
    payload: Mapping[str, Any],
    output_dir: pathlib.Path,
    *,
    ai_insights: Optional[Mapping[str, Any]] = None,
    emit_pdf: bool = False,
) -> Dict[str, Any]:
    _ = emit_pdf  # Retained as harmless CLI compatibility no-op under V3 (standalone .pdf retired)
    _ndg_dir = str(pathlib.Path(__file__).resolve().parent)
    if _ndg_dir not in sys.path:
        sys.path.insert(0, _ndg_dir)
    from no_data_guard import abort_if_no_data as _abort_if_no_data
    _abort_if_no_data(payload, domain_slug="patent-skill", domain_label="专利布局与知产运营")

    out_dir = pathlib.Path(output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    _purge_stale_outputs(out_dir, set())

    bundle = _clean_v3_bundle(payload)
    if isinstance(ai_insights, Mapping) and ai_insights:
        bundle = _merge_ai_insights(bundle, ai_insights)

    from report_evidence import enrich_report
    enrich_report(bundle, "patent")
    _refresh_report_copy(bundle)

    if bundle.get("data_insights_source") != "ai_override":
        from data_insights_engine import build_data_insights as _build_di
        bundle["data_insights"] = _build_di(bundle)

    scen_mode = resolve_scenario_mode(bundle)
    spec = get_deliverable_spec(scen_mode)
    meta = get_scenario_meta(scen_mode)
    subj = bundle.get("subject") or {}
    safe_name = _safe_filename(
        str(subj.get("enterprise") or subj.get("keywords") or subj.get("matchKeyword") or subj.get("match_raw") or meta["label"])
    )

    html_path = out_dir / f"{meta['html_prefix']}_{safe_name}.html"
    xlsx_path = out_dir / f"{meta['xlsx_prefix']}_{safe_name}.xlsx"
    docx_path = out_dir / f"{meta['docx_prefix']}_{safe_name}.docx"
    data_path = out_dir / "data.json"

    if scen_mode == "ip_audit":
        # Render chart HTML strictly in memory solely to rasterize high-DPI PNG charts into Word
        in_memory_html = render_ip_audit_html(bundle)
        build_ip_audit_workbook(bundle, xlsx_path)
        build_patent_scenario_docx(bundle, docx_path, flagship_html=in_memory_html)
    elif scen_mode == "compare":
        in_memory_html = render_compare_html(bundle)
        build_compare_workbook(bundle, xlsx_path)
        build_patent_scenario_docx(bundle, docx_path, flagship_html=in_memory_html)
    elif scen_mode == "topic_landscape":
        raw_html = render_patent_diag_html(bundle)
        final_html = enhance_flagship_html(raw_html, bundle)
        if spec["emit_html"]:
            html_path.write_text(final_html, encoding="utf-8")
        build_patent_workbook(bundle, xlsx_path)
        build_patent_topic_docx(bundle, docx_path, flagship_html=final_html)
    else:  # enterprise
        in_memory_html = render_patent_diag_html(bundle)
        build_patent_workbook(bundle, xlsx_path)
        build_patent_enterprise_docx(bundle, docx_path, flagship_html=in_memory_html)

    from report_layout_flow import apply_institutional_docx_flow as _apply_docx_flow
    _apply_docx_flow(docx_path, bundle)

    deliverables: List[Dict[str, str]] = []
    keep_paths: set[pathlib.Path] = set()
    if spec["emit_html"]:
        deliverables.append({"kind": "cockpit_html", "title": f"{meta['html_prefix']}（交互+打印A4）", "path": str(html_path)})
        keep_paths.add(html_path)
    if spec["emit_docx"]:
        deliverables.append({"kind": "docx", "title": f"{meta['docx_prefix']}（Word可编辑专报）", "path": str(docx_path)})
        keep_paths.add(docx_path)
    if spec["emit_xlsx"]:
        deliverables.append({"kind": "xlsx", "title": f"{meta['xlsx_prefix']}（Excel台账）", "path": str(xlsx_path)})
        keep_paths.add(xlsx_path)
    deliverables.append({"kind": "data_json", "title": "结构化分析数据包", "path": str(data_path)})

    # Final purge guarantee: zero retired or stale files remain in out_dir
    _purge_stale_outputs(out_dir, keep_paths)

    bundle["deliverables"] = deliverables
    data_path.write_text(json_dumps(bundle, pretty=True), encoding="utf-8")

    from workbook_metric_sheet import add_workbook_metrics
    add_workbook_metrics(deliverables, bundle, sanitize_scope_copy=sanitize_scope_copy)

    from html_report_style import apply_html_style
    apply_html_style(deliverables, bundle)

    from workbook_style import style_deliverables
    style_deliverables(deliverables, bundle)

    gate = verify_directory(out_dir)
    return {
        "ok": gate["ok"],
        "scenario_mode": scen_mode,
        "output_dir": str(out_dir),
        "ai_insights_applied": bool((bundle.get("data_source") or {}).get("ai_insights_applied")),
        "deliverables": deliverables,
        "verify_gate": gate,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="V3 Step 2: Compile data.json (+ optional ai_insights.json) into mode-specific final deliverables.")
    parser.add_argument("--input", required=True, help="Input data.json path")
    parser.add_argument("--insights", help="Optional ai_insights.json from host AI agent")
    parser.add_argument("--output-dir", required=True, help="Output directory")
    parser.add_argument("--pdf", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()

    payload = json.loads(pathlib.Path(args.input).expanduser().resolve().read_text(encoding="utf-8"))
    ai_ins = json.loads(pathlib.Path(args.insights).expanduser().resolve().read_text(encoding="utf-8")) if args.insights else None
    res = compile_deliverables(payload, pathlib.Path(args.output_dir), ai_insights=ai_ins, emit_pdf=args.pdf)
    print_json(res)
    if not res["ok"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
