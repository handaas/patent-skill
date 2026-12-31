#!/usr/bin/env python3
"""Bespoke V2 multi-format deliverables for `ip_audit` and `compare` patent scenarios.

Generates four synchronized outputs per scenario (100% self-contained in `patent-skill`):
  1. Single Flagship Dual-Mode HTML (Interactive Board + Offline ECharts SVG + Native @media print A4/PDF)
  2. Multi-Sheet Excel Workbook (.xlsx) with DataValidation & color-coded urgency tiers
  3. Editable Word Report (.docx) with full-bleed Navy/Gold cover & 2x Retina Playwright figures
  4. Executive IM Markdown Brief (.md)
"""
from __future__ import annotations

import html as _html
import io
import json
import pathlib
import re
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

import docx
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from collections import Counter
from patent_scenarios import _IPC4_LABELS, display_fee_queue_total, get_scenario_meta, resolve_scenario_mode
from risk_time_split import render_risk_dual_track_html
from static_charts import embed_static_charts
from v2_visual_kit import (
    V2_ENHANCE_CSS,
    _extract_caliber,
    _extract_hygiene_summary,
    highlight_conclusion_html,
    highlight_conclusion_markdown,
    sanitize_scope_copy,
)

# --------------------------------------------------------------------------- #
# Scenario glossaries
# --------------------------------------------------------------------------- #

_SCENARIO_GLOSSARY: Dict[str, List[Tuple[str, str]]] = {
    "enterprise": [
        ("发明型占比与发明授权占非申存量比", "发明型占比为（发明申请+发明授权）/专利总数；发明授权占非申存量比为发明授权/（发明授权+实用新型+外观设计）。申请与授权分属不同审查批次，严禁直接相除作为“授权通过率”。"),
        ("专利有效率", "计算口径为 有效/（有效+失效+审查中+失败），分母自动剔除转移、著录变更等程序性状态，衡量存量专利的真实在权比例与维护意愿。"),
        ("FTO（自由实施初筛）", "Freedom to Operate，聚焦有效在权发明授权专利与实质审查在途申请，辅助识别核心专利保护范围与产品出海/立项潜在侵权风险，正式结论仍须比对独立权利要求书。"),
        ("年费滞纳宽限期与复审倒计时", "专利年费逾期后有 6 个月（约 180 天）滞纳金宽限期，期内补缴仍可保权；发明专利申请被驳回后 3 个月内可请求复审，超期将丧失救济窗口。"),
        ("18个月早期公开滞后", "依据《专利法》规定，发明专利自申请日起满 18 个月公开，因此近 1–2 个在途年度的公开申请量通常低于实际提交量，年度比较以完整年度为基准。"),
        ("权属关联与代理集中度", "通过核查联合申请人、受让方与质权方工商股权关系区分集团内部产业协同与外部技术交易，并量化专利代理机构承接集中度与驳回分布。"),
    ],
    "topic_landscape": [
        ("技术领域头部集中度（CR3）", "前三大专利申请人样本专利件数合计占该领域已采总样本的比例，用于衡量该技术领域属于寡头垄断、双强主导还是充分分散格局。"),
        ("FTO 阻断风险分层", "将该领域样本按法律有效性划分为高关注（有效在权，构成直接侵权排查对象）、中关注（实质审查/公开在途，须持续跟踪授权动态）与低风险（已失效/驳回，可作公有技术借鉴）。"),
        ("IPC 核心技术分支", "国际专利分类号（International Patent Classification），通过 4 位小类或大组聚类识别材料体系、器件结构、制造工艺与监测算法等核心攻防阵地。"),
        ("规避设计（Design-Around）", "在明确在先有效专利独立权利要求保护范围后，通过替换关键技术特征、调整材料配方或改变工艺路径以避开专利保护边界的研发策略。"),
        ("潜艇专利与 18 个月公开窗口", "发明专利自申请日起通常满 18 个月才公开，高活跃该领域近 18 个月内已提交但未公开的专利申请构成潜在“潜艇专利”，需建立季度常态化跟踪机制。"),
        ("交叉许可与产学研转化", "针对头部企业核心阻断专利可通过专利池或交叉许可降低侵权成本；针对高校/科研院所高价值有效专利，可探索独占/普通实施许可或权属受让合作。"),
    ],
    "ip_audit": [
        ("年费滞纳宽限期（-180至-1天）", "依据《专利法实施细则》，专利年费逾期未缴后有 6 个月（约 180 天）宽限期，期间补缴年费并缴纳相应比例滞纳金仍可维持有效；超过 6 个月将导致专利权终止。"),
        ("90天内紧急续费窗口", "年费预警数据源聚焦滞纳宽限期与未来 90 天内应缴专利，便于知产团队提前 1–3 个月对发明授权、实用新型与外观设计进行续费/放弃价值分级评审。"),
        ("共权调整与内部流转", "集团母子公司之间通过增减共同专利权人或向生产制造基地转移专利权，属于内部资产统筹配置，与面向外部第三方的技术收购/出让存在本质区别。"),
        ("驳回复审请求期限", "依据《专利法》第 41 条，发明专利申请被驳回后，申请人自收到驳回决定之日起 3 个月内可请求复审；倒计时剩余天数用于调度代理所紧急答辩。"),
        ("代理机构驳回集中度", "统计驳回复审样本中各专利代理机构承接案件占比，用于识别撰写质量或审查意见答辩表现波动，辅助年度代理所绩效考核。"),
        ("质押时效分层", "质押登记按采集时的关注组与历史组展示。融资、许可或并购前逐件核验质押登记当前状态。"),
    ],
    "compare": [
        ("发明型占比与非申存量比", "发明型占比为（发明申请+发明授权）/专利总数；发明授权占非申存量比为发明授权/（发明授权+实用新型+外观设计）。严守申请与授权分列纪律，不直接相除作为通过率。"),
        ("专利有效率", "计算口径为 有效/（有效+失效+审查中+失败），分母剔除转移、著录变更等程序性状态，反映存量专利的实际在权质量与持续维护意愿。"),
        ("五维竞争力相对雷达", "以参与横向对标企业中各维度最大值为 100 分进行相对归一化计算的对照视图，直观呈现同行间相对强弱结构，不代表全行业绝对评分。"),
        ("IPC 技术路线分化", "基于国际专利分类（IPC）4 位小类对各企业多页公开专利明细进行技术聚类（自动剔除无 IPC 编码的外观设计），还原电池本体、整车电驱、BMS 检测等路线差异。"),
        ("18个月早期公开滞后", "发明专利通常自申请日起满 18 个月才公开，因此近 1–2 个在途年度的公开申请量可能低于实际提交量，趋势增速对比严格基于完整年度测算。"),
        ("资产运营动态对标", "平行比较各同行累计专利权转让量、待缴年费预警队列规模、驳回总量与质押登记线索，评估资产流转与维护情况。"),
    ],
}

# --------------------------------------------------------------------------- #
# Shared HTML & JS helpers
# --------------------------------------------------------------------------- #

_INTERACTIVE_JS = r"""
function filterTableRows(inputId, bodyId, sel1Id, sel1Col, sel2Id, sel2Col){
  var q = (document.getElementById(inputId) ? document.getElementById(inputId).value : '').trim().toLowerCase();
  var s1 = (sel1Id && document.getElementById(sel1Id)) ? document.getElementById(sel1Id).value : '';
  var s2 = (sel2Id && document.getElementById(sel2Id)) ? document.getElementById(sel2Id).value : '';
  var tbody = document.getElementById(bodyId);
  if(!tbody) return;
  var filtering = !!(q || s1 || s2);
  var shown = 0;
  tbody.querySelectorAll('tr').forEach(function(tr){
    if(tr.classList.contains('empty-row')) return;
    var okQ = !q || tr.textContent.toLowerCase().indexOf(q) >= 0;
    var ok1 = true, ok2 = true;
    if(s1 && typeof sel1Col === 'number'){
      var td1 = tr.children[sel1Col];
      ok1 = td1 ? td1.textContent.trim().indexOf(s1) >= 0 : false;
    }
    if(s2 && typeof sel2Col === 'number'){
      var td2 = tr.children[sel2Col];
      ok2 = td2 ? td2.textContent.trim().indexOf(s2) >= 0 : false;
    }
    var okFold = filtering || tr.getAttribute('data-expanded') === '1' || !tr.classList.contains('row-extra');
    var vis = okQ && ok1 && ok2 && okFold;
    tr.style.display = vis ? 'table-row' : 'none';
    if(vis) shown++;
  });
  var pill = document.getElementById(bodyId + '_cnt');
  if(pill) pill.textContent = '当前显示 ' + shown + ' 条';
}

function toggleFoldRows(bodyId, btn){
  var tbody = document.getElementById(bodyId);
  if(!tbody) return;
  var nextOpen = btn.getAttribute('data-open') !== '1';
  btn.setAttribute('data-open', nextOpen ? '1' : '0');
  tbody.querySelectorAll('tr.row-extra').forEach(function(tr){
    tr.setAttribute('data-expanded', nextOpen ? '1' : '0');
    tr.style.display = nextOpen ? 'table-row' : 'none';
  });
  var tot = btn.getAttribute('data-total') || '';
  var lim = btn.getAttribute('data-limit') || '25';
  btn.textContent = nextOpen ? ('收起至前 ' + lim + ' 条') : ('展开全部 ' + tot + ' 条');
  var vis = 0;
  tbody.querySelectorAll('tr').forEach(function(tr){
    if(!tr.classList.contains('empty-row') && window.getComputedStyle(tr).display !== 'none') vis++;
  });
  var pill = document.getElementById(bodyId + '_cnt');
  if(pill) pill.textContent = '当前显示 ' + vis + ' 条';
}

function exportTableCsv(tableId, filename){
  var tbl = document.getElementById(tableId);
  if(!tbl) return;
  var rows = [];
  tbl.querySelectorAll('tr').forEach(function(tr){
    if(tr.classList.contains('empty-row')) return;
    if(tr.style.display === 'none' && !tr.classList.contains('row-extra')) return;
    var cols = [];
    tr.querySelectorAll('th,td').forEach(function(cell){
      var t = (cell.textContent || '').replace(/\s+/g, ' ').trim().replace(/"/g, '""');
      cols.push('"' + t + '"');
    });
    if(cols.length) rows.push(cols.join(','));
  });
  var blob = new Blob(['\uFEFF' + rows.join('\n')], {type: 'text/csv;charset=utf-8;'});
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(function(){ URL.revokeObjectURL(a.href); a.remove(); }, 300);
}

(function(){
  if(typeof echarts === 'undefined' || typeof handaasChartOption !== 'function') return;
  var charts = [];
  document.querySelectorAll('.chart-frame').forEach(function(frame){
    var c = frame.querySelector('.chart-canvas');
    if(!c) return;
    try{
      var spec = JSON.parse(c.getAttribute('data-spec') || 'null');
      var opt = handaasChartOption(spec);
      if(!opt) return;
      var inst = echarts.init(c, null, {renderer: 'svg'});
      inst.setOption(opt);
      frame.setAttribute('data-chart-state', 'ready');
      charts.push(inst);
    }catch(e){}
  });
  if(charts.length){
    window.addEventListener('resize', function(){
      charts.forEach(function(ch){ try{ ch.resize(); }catch(e){} });
    });
  }
})();
"""


def _esc(val: Any) -> str:
    return _html.escape(sanitize_scope_copy(val if val is not None else "-"), quote=True)


def _options_html(items: Sequence[str]) -> str:
    return "".join(f'<option value="{_esc(x)}">{_esc(x)}</option>' for x in items)


def _sec_head(num: str, title: str, subtitle: str, badge: str) -> str:
    return (
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">{_esc(num)}</span><h2 class="bv-sec-h2">{_esc(title)}</h2></div>'
        f'<p class="bv-sec-sub">{_esc(subtitle)}</p>'
        f'</div><span class="v2-badge">{_esc(badge)}</span></div>'
    )


def _chart_card(title: str, subtitle: str, spec: Mapping[str, Any]) -> str:
    spec_json = _html.escape(json.dumps(spec, ensure_ascii=False), quote=True)
    sub = f'<div class="chart-sub">{_esc(subtitle)}</div>' if subtitle else ""
    return (
        '<div class="chart-card">'
        f'<div class="panel-title"><span>{_esc(title)}</span><span class="badge">矢量图表</span></div>'
        f'{sub}'
        f'<div class="chart-canvas" data-chart="{_esc(spec.get("type", "bar"))}" data-spec="{spec_json}"></div>'
        '</div>'
    )


def _render_common_top_sections(payload: Mapping[str, Any], tag_label: str) -> str:
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    cards = payload.get("executive_highlights") or []
    ec_html = "".join(
        f'<article class="exec-card tone-{_esc(c.get("tone") or "navy")}">'
        f'<div class="exec-head"><span class="exec-tag">{_esc(c.get("tag") or "核心研判")}</span>'
        f'<strong class="exec-title">{_esc(c.get("title") or "")}</strong></div>'
        f'<div class="exec-body">{highlight_conclusion_html(c.get("body") or "")}</div>'
        '</article>'
        for c in cards[:4]
    )
    exec_html = (
        '<section class="exec-strip" id="v2-exec">'
        '<div class="exec-strip-head">'
        f'<span class="exec-strip-pill">{_esc(tag_label)}</span>'
        f'<span class="exec-strip-meta">数据生成日期：{_esc(gen_date)} ｜ 多维度交叉核验</span>'
        '</div>'
        f'<div class="exec-grid">{ec_html}</div>'
        '</section>'
    )

    # 01. Formal Bento Caliber (always non-empty 需要注意的点)
    cal_raw = payload.get("caliber") or {}
    cal = _extract_caliber(payload)
    raw_lim = sanitize_scope_copy(cal_raw.get("limit") or "").strip()
    attn_pts: List[str] = []
    if raw_lim and raw_lim != "-":
        parts = [p.strip() for p in re.split(r"(?:^|\s+)\d+\.\s+", raw_lim) if p.strip()]
        if len(parts) >= 2:
            attn_pts = parts[:4]
    if not attn_pts:
        attn_pts = list(cal["attention_points"])
    attn_cards = "".join(
        f'<div class="bv-attn-item"><span class="bv-attn-num">{i:02d}</span><span>{highlight_conclusion_html(pt)}</span></div>'
        for i, pt in enumerate(attn_pts, start=1)
    )
    cal_html = (
        '<section class="v2-sec" id="v2-caliber">'
        + _sec_head("01", "口径与边界", "明确本次分析的数据范围、公开参考依据以及阅读与使用边界。", "数据范围 · 参考依据 · 注意事项")
        + '<div class="bv-bento-caliber">'
        '<div class="bv-cal-top">'
        f'<div class="bv-cal-box"><div class="bv-cal-k">数据范围</div><div class="bv-cal-v">{highlight_conclusion_html(cal["data_scope"])}</div></div>'
        f'<div class="bv-cal-box ref"><div class="bv-cal-k">参考依据</div><div class="bv-cal-v">{highlight_conclusion_html(cal["reference_basis"])}</div></div>'
        '</div>'
        f'<div class="bv-cal-attn"><div class="bv-cal-k">需要注意的点</div><div class="bv-attn-grid">{attn_cards}</div></div>'
        '</div></section>'
    )

    # 02. Data Hygiene
    hyg = _extract_hygiene_summary(payload)
    funnel_html = (
        '<div class="bv-funnel">'
        f'<div class="bv-fcard"><div class="bv-flbl">原始采集记录</div><div class="bv-fval">{hyg["raw_count"]} 条</div></div>'
        f'<div class="bv-fcard ok"><div class="bv-flbl">清洗有效可用</div><div class="bv-fval">{hyg["clean_count"]} 条</div></div>'
        f'<div class="bv-fcard info"><div class="bv-flbl">去重归并拦截</div><div class="bv-fval">{hyg["dedup_removed"]} 条</div></div>'
        f'<div class="bv-fcard warn"><div class="bv-flbl">校准/标记异常</div><div class="bv-fval">{hyg["anomaly_count"]} 处</div></div>'
        '</div>'
    ) if (hyg["raw_count"] or hyg["clean_count"]) else ""
    issue_cards = "".join(
        '<article class="bv-issue-card">'
        f'<div class="bv-issue-head"><span class="bv-issue-title">{_esc(it.get("问题类型") or "数据核查")}</span><span class="bv-issue-badge">已核查处理</span></div>'
        f'<div class="bv-issue-find"><strong>发现情况：</strong>{highlight_conclusion_html(it.get("发现情况") or "-")}</div>'
        f'<div class="bv-issue-fix"><strong>处理方式：</strong>{highlight_conclusion_html(it.get("处理方式") or "-")}</div>'
        '</article>'
        for it in hyg["findings"]
    )
    issues_html = (
        '<section class="v2-sec" id="v2-issues">'
        + _sec_head("02", "数据问题发现以及处理方式", hyg["summary_text"], "透明披露 · 自动净化")
        + f'{funnel_html}<div class="bv-issue-grid">{issue_cards}</div></section>'
    )

    # 03. Risk Dual Track (when non-empty)
    dual = payload.get("risk_dual_track") or {}
    dual_inner = render_risk_dual_track_html(dual) if isinstance(dual, Mapping) else ""
    dual_html = (
        '<section class="v2-sec" id="v2-risk-dual">'
        + _sec_head("03", "风险时效分层（近期事项与历史记录）", "优先复核年费与复审期限，并按登记记录逐件核验质押登记当前状态。", "当前紧迫 · 历史归档双轨")
        + dual_inner
        + '</section>'
    ) if dual_inner else ""

    return exec_html + cal_html + issues_html + dual_html


def _resolve_patent_switches(payload: Optional[Mapping[str, Any]]) -> Tuple[bool, bool]:
    if not isinstance(payload, Mapping):
        return True, True
    ds_en = ((payload.get("data_source") or {}).get("enabled_modules") or {}) if isinstance(payload.get("data_source"), Mapping) else {}
    pf = ((payload.get("core_analysis") or {}).get("patent_forensics") or {}) if isinstance(payload.get("core_analysis"), Mapping) else {}
    deep_on = bool(pf.get("deep_probe_enabled") if "deep_probe_enabled" in pf else ds_en.get("deep_probe_enabled", True))
    ext_on = bool(pf.get("extended_enabled") if "extended_enabled" in pf else ds_en.get("extended_enabled", True))
    return deep_on, ext_on


def _get_scenario_glossary(mode: str, payload: Optional[Mapping[str, Any]] = None) -> List[Tuple[str, str]]:
    items = list(_SCENARIO_GLOSSARY.get(mode, _SCENARIO_GLOSSARY["ip_audit"]))
    deep_on, ext_on = _resolve_patent_switches(payload)
    if mode == "enterprise":
        out: List[Tuple[str, str]] = []
        for t, d in items:
            if not ext_on and t == "年费滞纳宽限期与复审倒计时":
                continue
            if t == "权属关联与代理集中度":
                if not deep_on:
                    out.append(("专利代理集中度", "量化各专利代理机构承接样本专利的集中度，便于识别核心委托渠道与日常管理规范度。"))
                    continue
                if not ext_on:
                    out.append(("权属关联与代理集中度", "通过核查联合申请人工商股权关系区分集团内部产业协同与外部合作研发，并量化专利代理机构承接集中度。"))
                    continue
            out.append((t, d))
        return out
    return items


def _render_glossary_section(mode: str, subject_name: str, gen_date: str, payload: Optional[Mapping[str, Any]] = None) -> str:
    items = _get_scenario_glossary(mode, payload)
    gloss_html = "".join(
        f'<div class="bv-gloss-item"><div class="bv-gloss-term">{_esc(t)}</div><div class="bv-gloss-def">{_esc(d)}</div></div>'
        for t, d in items
    )
    meta = get_scenario_meta(mode)
    return (
        '<section class="v2-sec" id="v2-glossary">'
        + _sec_head("注释", "指标口径与专业术语注释", "对本看板涉及的法律期限、计算公式与分类标准做统一说明，便于管理层与知产法务准确解读。", "阅读说明与术语表")
        + f'<div class="bv-gloss-grid">{gloss_html}</div>'
        '</section>'
        f'<footer class="v2-print-footer">{_esc(subject_name)} · {_esc(meta["label"])}（A4 打印视图） · 生成日期 {_esc(gen_date)}</footer>'
    )


def _html_shell(
    *,
    title: str,
    hero_h1: str,
    hero_pill: str,
    hero_sub: str,
    nav_links: Sequence[Tuple[str, str]],
    body_html: str,
    csv_btn_js: str = "",
    csv_btn_label: str = "",
) -> str:
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""
    nav_html = (
        '<nav class="v2-quicknav" aria-label="板块直达"><div class="v2-quicknav-in">'
        '<span style="font-size:11.5px;font-weight:700;color:var(--muted,#64748b);">板块直达：</span>'
        + "".join(f'<a class="v2-qlink" href="{h}">{_esc(l)}</a>' for h, l in nav_links)
        + '</div></nav>'
    )
    csv_btn = f'<button class="btn" onclick="{csv_btn_js}" type="button">{_esc(csv_btn_label)}</button>' if csv_btn_js else ""
    doc = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(title)}</title>
<style>
:root {{
  --bg:#f4f7fb; --card:#ffffff; --ink:#0f172a; --muted:#64748b;
  --navy:#0f3a6e; --accent:#0284c7; --border:#dbe5f0; --badge:#e8f2fc; --badge-fg:#0b4f94;
}}
body.theme-dark {{
  --bg:#09111f; --card:#101c30; --ink:#e2e8f0; --muted:#94a3b8;
  --navy:#1d4ed8; --accent:#38bdf8; --border:#1e304d; --badge:#172b4d; --badge-fg:#93c5fd;
}}
*{{box-sizing:border-box;}}
html{{scroll-behavior:smooth;}}
body{{margin:0;font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;background:var(--bg);color:var(--ink);line-height:1.55;}}
.topbar{{background:linear-gradient(120deg,#082040,#0f4c81 62%,#0284c7);color:#fff;padding:20px 26px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:14px;}}
.topbar-title-row{{display:flex;align-items:center;gap:10px;flex-wrap:wrap;}}
.topbar h1{{margin:0;font-size:21px;letter-spacing:.2px;}}
.hero-pill{{background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.32);color:#fff;padding:2px 10px;border-radius:999px;font-size:11px;font-weight:700;}}
.sub{{font-size:12px;opacity:.9;margin-top:5px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}
.btn{{border:1px solid rgba(255,255,255,.35);background:rgba(255,255,255,.12);color:#fff;padding:7px 12px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn:hover{{background:rgba(255,255,255,.24);}}
.btn-primary{{background:#ffffff;color:#0b2952;border-color:#ffffff;font-weight:700;}}
.btn-mini{{border:1px solid var(--border);background:var(--bg);color:var(--ink);padding:4px 10px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn-mini:hover{{background:var(--navy);color:#fff;border-color:var(--navy);}}
.wrap{{max-width:1380px;margin:0 auto;padding:18px 20px 44px;display:flex;flex-direction:column;gap:16px;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(205px,1fr));gap:12px;}}
.kpi{{background:var(--card);border:1px solid var(--border);border-top:3px solid var(--navy);border-radius:10px;padding:13px 15px;}}
.kpi .label{{font-size:12px;color:var(--muted);font-weight:600;}}
.kpi .val{{font-size:20px;font-weight:800;color:var(--navy);margin:4px 0;font-variant-numeric:tabular-nums;}}
body.theme-dark .kpi .val{{color:var(--accent);}}
.kpi .hint{{font-size:11.5px;color:var(--muted);line-height:1.45;}}
.chart-grid{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px;}}
@media (max-width:920px){{.chart-grid{{grid-template-columns:1fr;}}}}
.chart-card{{background:var(--card);border:1px solid var(--border);border-radius:11px;padding:15px 17px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:6px;border-bottom:2px solid var(--border);padding-bottom:6px;display:flex;justify-content:space-between;align-items:center;gap:8px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-sub{{font-size:11.5px;color:var(--muted);margin-bottom:6px;}}
.chart-canvas{{width:100%;height:300px;}}
.filter-bar{{display:flex;gap:10px;flex-wrap:wrap;align-items:end;margin:10px 0;}}
.fgroup{{display:flex;flex-direction:column;gap:4px;min-width:145px;}}
.fgroup label{{font-size:11.5px;color:var(--muted);font-weight:600;}}
select,input{{padding:6px 10px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:12px;}}
.tbl-wrap{{overflow-x:auto;}}
table{{width:100%;border-collapse:collapse;font-size:12px;}}
th{{background:var(--navy);color:#fff;text-align:left;padding:8px 10px;white-space:nowrap;}}
td{{padding:8px 10px;border-bottom:1px solid var(--border);vertical-align:top;}}
tr:nth-child(even) td{{background:rgba(15,58,110,.025);}}
.row-extra{{display:none;}}tr.row-extra[data-expanded="1"],tr.row-extra[data-open="1"]{{display:table-row;}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11px;font-weight:700;white-space:nowrap;}}
.badge-red{{background:#fee2e2;color:#b91c1c;}}
.badge-amber{{background:#fef3c7;color:#b45309;}}
.badge-green{{background:#dcfce7;color:#15803d;}}
.badge-slate{{background:#e2e8f0;color:#334155;}}
.sub-grid-2{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px;}}
@media (max-width:920px){{.sub-grid-2{{grid-template-columns:1fr;}}}}
.fold-bar{{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-top:8px;flex-wrap:wrap;}}
{V2_ENHANCE_CSS}
@media print{{
  .row-extra{{display:table-row !important;}}
  .fold-bar,.btn-mini{{display:none !important;}}
  .chart-grid,.sub-grid-2{{grid-template-columns:repeat(2,minmax(0,1fr)) !important;gap:10px !important;}}
}}
</style>
</head>
<body>
<header class="topbar">
  <div>
    <div class="topbar-title-row"><h1>{_esc(hero_h1)}</h1><span class="hero-pill">{_esc(hero_pill)}</span></div>
    <div class="sub">{_esc(hero_sub)}</div>
  </div>
  <div class="actions">
    <button class="btn" onclick="document.body.classList.toggle('theme-dark')" type="button">深浅切换</button>
    {csv_btn}
    <button class="btn btn-primary" onclick="window.print()" type="button">打印 / 存PDF</button>
  </div>
</header>
{nav_html}
<main class="wrap">
{body_html}
</main>
<script>{vendor_js}</script>
<script>{_INTERACTIVE_JS}</script>
</body>
</html>"""
    return embed_static_charts(doc, vendor_path)


# --------------------------------------------------------------------------- #
# 1. HTML Renderer: `ip_audit`
# --------------------------------------------------------------------------- #

def render_ip_audit_html(payload: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    ia = core.get("ip_audit") or {}
    ent = str(ia.get("enterprise") or (payload.get("subject") or {}).get("enterprise") or "目标企业")
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    fa = ia.get("fee_audit") or {}
    ta = ia.get("transfer_audit") or {}
    ra = ia.get("rejection_audit") or {}
    pa = ia.get("pledge_audit") or {}
    port = ia.get("portfolio") or {}

    fee_total = display_fee_queue_total(fa.get("total_upstream", 0))
    fee_unavailable = fa.get("total_upstream", 0) is None and not fa.get("sample_count")
    top_html = _render_common_top_sections(payload, "专利资产运营审计 · 核心决策研判")

    # KPI Strip
    kpi_html = '<div class="kpi-grid">' + "".join(
        f'<div class="kpi"><div class="label">{_esc(m.get("label"))}</div>'
        f'<div class="val">{_esc(m.get("value"))}</div>'
        f'<div class="hint">{_esc(m.get("hint"))}</div></div>'
        for m in (payload.get("metrics") or [])
    ) + '</div>'

    # Charts (6 ECharts SVGs)
    t5 = list(fa.get("tier5_rows") or [])
    tier_colors = ["#dc2626", "#991b1b", "#d97706", "#0284c7", "#0891b2", "#059669"]
    c1 = _chart_card(
        "年费续期紧迫度分层（件）",
        f"实采年费预警队列 {fa.get('sample_count', 0):,} / 上游 {fee_total}，按剩余天数倒计时分层",
        {
            "type": "bar",
            "orient": "v",
            "names": [r["tier"].split(" ")[0] for r in t5],
            "values": [int(r["count"]) for r in t5],
            "colors": tier_colors[: len(t5)],
        },
    )
    ftypes = list(fa.get("type_breakdown") or [])
    c2 = _chart_card(
        "年费预警队列专利类型构成",
        f"其中已逾期发明授权 {fa.get('overdue_invention_count', 0)} 件、90天内紧急续费发明授权 {fa.get('urgent_90_invention_count', 0)} 件",
        {
            "type": "pie",
            "donut": True,
            "data": [{"name": r["type"], "value": int(r["count"])} for r in ftypes] or [{"name": "无数据", "value": 0}],
        },
    )
    t_dirs = list(ta.get("direction_breakdown") or [])
    c3 = _chart_card(
        "专利权属转让方向与内外部结构（样本）",
        f"累计转让 {ta.get('total_upstream', 0):,} 件；近样本 {ta.get('sample_count', 0)} 件中集团内部占 {ta.get('internal_share_pct', 0):.1f}%、外部占 {ta.get('external_share_pct', 0):.1f}%",
        {
            "type": "bar",
            "orient": "v",
            "names": [d["direction"] for d in t_dirs] + ["集团内部流转", "外部第三方交易"],
            "values": [int(d["count"]) for d in t_dirs] + [int(ta.get("internal_count") or 0), int(ta.get("external_count") or 0)],
            "colors": ["#0b5ca8", "#0284c7", "#0b3768", "#059669", "#d97706"][: len(t_dirs) + 2],
        },
    )
    top_to = list(ta.get("top_assignees") or [])[:8][::-1]
    if not top_to:
        top_to = list(ta.get("top_transferors") or [])[:8][::-1]
    c4 = _chart_card(
        "专利转让主要承接/对手主体排行 TOP8（样本件数）",
        "展示近期专利权属转移高频承接/受让主体分布",
        {
            "type": "bar",
            "orient": "h",
            "names": [str(x["name"]) for x in top_to] or ["暂无"],
            "values": [int(x["count"]) for x in top_to] or [0],
        },
    )
    ags = list(ra.get("agency_distribution") or [])[:8][::-1]
    c5 = _chart_card(
        "专利驳回代理机构集中度 TOP8（件）",
        f"累计驳回 {ra.get('total_upstream', 0)} 件（本次核查 {ra.get('sample_count', 0)} 件" + (f"，申请至驳回均期 {ra.get('avg_prosecution_months')} 个月" if ra.get("avg_prosecution_months") else "") + "）",
        {
            "type": "bar",
            "orient": "h",
            "names": [str(a["agency"]) for a in ags] or ["暂无"],
            "values": [int(a["count"]) for a in ags] or [0],
            "colors": ["#0b5ca8"] * max(1, len(ags)),
        },
    )
    rbks = list(ra.get("countdown_buckets") or [])
    c6 = _chart_card(
        "发明专利驳回复审倒计时分层（件）",
        "依据法定 3 个月复审请求期限统计当前样本剩余天数分布",
        {
            "type": "bar",
            "orient": "v",
            "names": [b["bucket"] for b in rbks] or ["暂无"],
            "values": [int(b["count"]) for b in rbks] or [0],
            "colors": ["#dc2626", "#d97706", "#0284c7", "#059669", "#64748b"][: max(1, len(rbks))],
        },
    )

    # Section 04: Annual Fee Countdown & Lapse Audit Table
    fee_recs = list(fa.get("records") or [])
    fee_display = fee_recs[:200]
    fee_types_opt = sorted({str(r.get("专利类型") or "") for r in fee_display if r.get("专利类型") and r.get("专利类型") != "-"})
    fee_tiers_opt = [t["tier"] for t in t5 if t["count"] > 0]
    fee_trs = []
    for idx, r in enumerate(fee_display):
        extra_cls = ' class="row-extra"' if idx >= 25 else ""
        rem_n = r.get("剩余天数数值", 99999)
        b_cls = "badge-red" if rem_n < 0 else ("badge-amber" if rem_n <= 30 else ("badge" if rem_n <= 90 else "badge-green"))
        fee_trs.append(
            f'<tr{extra_cls}>'
            f'<td><span class="badge {b_cls}">{_esc(r.get("剩余天数"))}</span></td>'
            f'<td>{_esc(r.get("紧迫度分层"))}</td>'
            f'<td><strong>{_esc(r.get("专利名称"))}</strong></td>'
            f'<td><code>{_esc(r.get("申请号"))}</code></td>'
            f'<td><span class="badge">{_esc(r.get("专利类型"))}</span></td>'
            f'<td>{_esc(r.get("应缴日期"))}</td>'
            f'<td>{_esc(r.get("法律状态"))}</td>'
            f'<td>{_esc(r.get("处置建议"))}</td></tr>'
        )
    fee_empty_text = "年费明细待确认。" if fee_unavailable else "当前未检出待缴或逾期年费专利记录。"
    fee_tbody = "".join(fee_trs) or f'<tr class="empty-row"><td colspan="8" style="color:#64748b;">{fee_empty_text}</td></tr>'
    fee_fold_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(fee_display)}" data-limit="25" onclick="toggleFoldRows(\'feeBody\', this)" type="button">展开全部 {len(fee_display)} 条</button>'
        if len(fee_display) > 25 else ""
    )

    t4_trs = "".join(
        f'<tr><td><strong>{_esc(x["tier"])}</strong></td><td><strong>{x["count"]:,}</strong></td><td>{_esc(x["share_pct"])}</td>'
        f'<td>{x["inv_lic"]:,}</td><td>{x["utility"]:,}</td><td>{x["design"]:,}</td><td>{x["inv_app"]:,}</td></tr>'
        for x in (fa.get("tier4_rows") or [])
    ) or '<tr class="empty-row"><td colspan="7" style="color:#64748b;">暂无分档数据。</td></tr>'

    sec_fee = (
        '<section class="v2-sec" id="sec-fee">'
        + _sec_head(
            "04",
            "年费续期倒计时与专利失效审计",
            f"实采年费预警队列 {fa.get('sample_count', 0):,} 件（上游总计 {fee_total}）；按剩余天数四档分层与专利类型交叉排查，优先防堵高价值发明授权意外失效。",
            "年费明细待确认" if fee_unavailable else f"已逾期 {fa.get('overdue_total', 0)} 件 · 90天内 {fa.get('urgent_90_total', 0):,} 件",
        )
        + ('' if fee_unavailable else f'<div class="chart-grid" style="margin-bottom:14px;">{c1}{c2}</div>')
        + '<div class="tbl-wrap" style="margin-bottom:14px;"><table>'
        '<thead><tr><th>紧迫度四级分档</th><th>合计件数</th><th>队列占比</th><th>发明授权</th><th>实用新型</th><th>外观设计</th><th>发明申请</th></tr></thead>'
        f'<tbody>{t4_trs}</tbody></table></div>'
        '<div class="filter-bar">'
        f'<div class="fgroup"><label>紧迫度分层</label><select id="fFeeTier" onchange="filterTableRows(\'fFeeKw\',\'feeBody\',\'fFeeTier\',1,\'fFeeType\',4)"><option value="">全部分层</option>{_options_html(fee_tiers_opt)}</select></div>'
        f'<div class="fgroup"><label>专利类型</label><select id="fFeeType" onchange="filterTableRows(\'fFeeKw\',\'feeBody\',\'fFeeTier\',1,\'fFeeType\',4)"><option value="">全部类型</option>{_options_html(fee_types_opt)}</select></div>'
        '<div class="fgroup" style="flex:1;"><label>关键词搜索</label><input id="fFeeKw" type="text" oninput="filterTableRows(\'fFeeKw\',\'feeBody\',\'fFeeTier\',1,\'fFeeType\',4)" placeholder="输入专利名称、申请号、法律状态..."></div>'
        '<button class="btn-mini" onclick="exportTableCsv(\'feeTbl\', \'年费预警与失效专利清单.csv\')" type="button">导出年费 CSV</button>'
        '</div>'
        '<div class="tbl-wrap"><table id="feeTbl">'
        '<thead><tr><th>倒计时</th><th>紧迫度分层</th><th>专利名称</th><th>申请号</th><th>类型</th><th>应缴日期</th><th>法律状态</th><th>挽救与处置建议</th></tr></thead>'
        f'<tbody id="feeBody">{fee_tbody}</tbody></table></div>'
        f'<div class="fold-bar"><span id="feeBody_cnt" class="badge">当前显示 {min(25, len(fee_display))} 条（共展示前 {len(fee_display)} 条高优先项，全量见 Excel）</span>{fee_fold_btn}</div>'
        '</section>'
    )

    # Section 05: Transfer Flow & Internal vs External Counterparties
    tr_recs = list(ta.get("records") or [])
    tr_display = tr_recs[:150]
    tr_dirs_opt = sorted({str(r.get("流转方向") or "") for r in tr_display if r.get("流转方向")})
    tr_rel_opt = sorted({str(r.get("交易属性") or "") for r in tr_display if r.get("交易属性")})
    tr_trs = []
    for idx, r in enumerate(tr_display):
        extra_cls = ' class="row-extra"' if idx >= 20 else ""
        rel_cls = "badge-amber" if r.get("交易属性") == "外部第三方交易" else "badge-green"
        tr_trs.append(
            f'<tr{extra_cls}><td>{_esc(r.get("转让日期"))}</td><td><span class="badge">{_esc(r.get("流转方向"))}</span></td>'
            f'<td><span class="badge {rel_cls}">{_esc(r.get("交易属性"))}</span></td>'
            f'<td><strong>{_esc(r.get("专利名称"))}</strong><br><code style="font-size:11px;color:var(--muted);">{_esc(r.get("申请号"))}</code></td>'
            f'<td>{_esc(r.get("专利类型"))}</td><td>{_esc(r.get("转出方"))}</td><td>{_esc(r.get("受让方"))}</td></tr>'
        )
    tr_tbody = "".join(tr_trs) or '<tr class="empty-row"><td colspan="7" style="color:#64748b;">当前未检出专利权属转让记录。</td></tr>'
    tr_fold_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(tr_display)}" data-limit="20" onclick="toggleFoldRows(\'trBody\', this)" type="button">展开全部 {len(tr_display)} 条</button>'
        if len(tr_display) > 20 else ""
    )

    deep_on, _ = _resolve_patent_switches(payload)
    cp_matrix = list(ta.get("counterparty_matrix") or []) if deep_on else []
    cp_trs = "".join(
        f'<tr><td><strong>{_esc(c.get("name"))}</strong></td><td>{_esc(c.get("ip_role"))}</td><td>{c.get("count", 0)}</td>'
        f'<td>{_esc(c.get("oper_status"))}</td><td><span class="badge {"badge-green" if c.get("is_affiliate") else "badge-amber"}">{_esc(c.get("affiliation"))}</span></td>'
        f'<td>{_esc(c.get("evidence_chain"))}</td></tr>'
        for c in cp_matrix[:12]
    ) or '<tr class="empty-row"><td colspan="6" style="color:#64748b;">当前样本未检出需核验的外部交易对手方记录。</td></tr>'
    cp_block_html = (
        '<div class="tbl-wrap" style="margin-bottom:14px;"><div class="panel-title"><span>高频交易/质押对手方工商四级股权核验证据链</span></div><table>'
        '<thead><tr><th>对手主体名称</th><th>角色</th><th>频次</th><th>工商状态</th><th>关联归属定性</th><th>股权/实控人/高管证据链</th></tr></thead>'
        f'<tbody>{cp_trs}</tbody></table></div>'
        if deep_on
        else ""
    )

    from_trs = "".join(
        f'<tr><td>{i}</td><td><strong>{_esc(x["name"])}</strong></td><td>{x["count"]}</td><td>{_esc(x["share_pct"])}</td><td><span class="badge">{_esc(x["nature"])}</span></td></tr>'
        for i, x in enumerate((ta.get("top_transferors") or [])[:8], 1)
    ) or '<tr class="empty-row"><td colspan="5" style="color:#64748b;">样本中无其他转出来源方。</td></tr>'
    to_trs = "".join(
        f'<tr><td>{i}</td><td><strong>{_esc(x["name"])}</strong></td><td>{x["count"]}</td><td>{_esc(x["share_pct"])}</td><td><span class="badge">{_esc(x["nature"])}</span></td></tr>'
        for i, x in enumerate((ta.get("top_assignees") or [])[:8], 1)
    ) or '<tr class="empty-row"><td colspan="5" style="color:#64748b;">样本中无其他受让去向方。</td></tr>'

    sec_transfer = (
        '<section class="v2-sec" id="sec-transfer">'
        + _sec_head(
            "05",
            "专利转让流向与内外部关联定性",
            f"累计转让 {ta.get('total_upstream', 0):,} 件，近样本 {ta.get('sample_count', 0)} 件；精准拆分集团内部产业协同划转（{ta.get('internal_share_pct', 0):.1f}%）与外部第三方技术交易（{ta.get('external_share_pct', 0):.1f}%）。",
            f"内部 {ta.get('internal_count', 0)} 件 · 外部 {ta.get('external_count', 0)} 件",
        )
        + f'<div class="chart-grid" style="margin-bottom:14px;">{c3}{c4}</div>'
        '<div class="sub-grid-2" style="margin-bottom:14px;">'
        '<div class="tbl-wrap"><div class="panel-title"><span>受让来源主体 TOP8（转入本企）</span></div><table><thead><tr><th>#</th><th>转出方名称</th><th>件数</th><th>占比</th><th>关联属性</th></tr></thead>'
        f'<tbody>{from_trs}</tbody></table></div>'
        '<div class="tbl-wrap"><div class="panel-title"><span>转出/共同受让去向 TOP8</span></div><table><thead><tr><th>#</th><th>受让方名称</th><th>件数</th><th>占比</th><th>关联属性</th></tr></thead>'
        f'<tbody>{to_trs}</tbody></table></div>'
        '</div>'
        f'{cp_block_html}'
        '<div class="filter-bar">'
        f'<div class="fgroup"><label>流转方向</label><select id="fTrDir" onchange="filterTableRows(\'fTrKw\',\'trBody\',\'fTrDir\',1,\'fTrRel\',2)"><option value="">全部方向</option>{_options_html(tr_dirs_opt)}</select></div>'
        f'<div class="fgroup"><label>内外部属性</label><select id="fTrRel" onchange="filterTableRows(\'fTrKw\',\'trBody\',\'fTrDir\',1,\'fTrRel\',2)"><option value="">全部属性</option>{_options_html(tr_rel_opt)}</select></div>'
        '<div class="fgroup" style="flex:1;"><label>关键词搜索</label><input id="fTrKw" type="text" oninput="filterTableRows(\'fTrKw\',\'trBody\',\'fTrDir\',1,\'fTrRel\',2)" placeholder="输入专利名称、申请号、转出方、受让方..."></div>'
        '<button class="btn-mini" onclick="exportTableCsv(\'trTbl\', \'专利转让流转明细.csv\')" type="button">导出转让 CSV</button>'
        '</div>'
        '<div class="tbl-wrap"><table id="trTbl">'
        '<thead><tr><th>转让日期</th><th>流转方向</th><th>交易属性</th><th>专利名称与申请号</th><th>类型</th><th>转出方</th><th>受让方</th></tr></thead>'
        f'<tbody id="trBody">{tr_tbody}</tbody></table></div>'
        f'<div class="fold-bar"><span id="trBody_cnt" class="badge">当前显示 {min(20, len(tr_display))} 条</span>{tr_fold_btn}</div>'
        '</section>'
    )

    # Section 06: Rejection & Agency Audit
    rej_recs = list(ra.get("records") or [])
    rej_trs = []
    for idx, r in enumerate(rej_recs):
        extra_cls = ' class="row-extra"' if idx >= 15 else ""
        rem_n = r.get("复审剩余数值", 99999)
        b_cls = "badge-red" if rem_n <= 7 else ("badge-amber" if rem_n <= 15 else "badge")
        rej_trs.append(
            f'<tr{extra_cls}><td><span class="badge {b_cls}">{_esc(r.get("复审剩余天数"))}</span></td>'
            f'<td><strong>{_esc(r.get("专利名称"))}</strong><br><code style="font-size:11px;color:var(--muted);">{_esc(r.get("申请号"))}</code></td>'
            f'<td>{_esc(r.get("代理机构"))}</td><td>{_esc(r.get("申请日期"))}</td><td>{_esc(r.get("驳回日期"))}</td>'
            f'<td>{_esc(r.get("审查周期(月)"))} 月</td><td>{_esc(r.get("法律状态"))}</td></tr>'
        )
    rej_tbody = "".join(rej_trs) or '<tr class="empty-row"><td colspan="7" style="color:#64748b;">当前未检出专利驳回复审记录。</td></tr>'
    rej_fold_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(rej_recs)}" data-limit="15" onclick="toggleFoldRows(\'rejBody\', this)" type="button">展开全部 {len(rej_recs)} 条</button>'
        if len(rej_recs) > 15 else ""
    )

    sec_rej = (
        '<section class="v2-sec" id="sec-rejection">'
        + _sec_head(
            "06",
            "专利驳回复审倒计时与代理机构考核",
            f"累计驳回 {ra.get('total_upstream', 0)} 件（本次核查 {ra.get('sample_count', 0)} 件），按法定复审截止剩余天数降紧迫度排列，并量化代理机构驳回集中度。",
            f"累计驳回 {ra.get('total_upstream', 0)} 件",
        )
        + f'<div class="chart-grid" style="margin-bottom:14px;">{c5}{c6}</div>'
        '<div class="tbl-wrap"><table id="rejTbl">'
        '<thead><tr><th>复审倒计时</th><th>专利名称与申请号</th><th>委托代理机构</th><th>申请日期</th><th>驳回日期</th><th>审查历时</th><th>当前状态</th></tr></thead>'
        f'<tbody id="rejBody">{rej_tbody}</tbody></table></div>'
        f'<div class="fold-bar"><span id="rejBody_cnt" class="badge">当前显示 {min(15, len(rej_recs))} 条</span>{rej_fold_btn}</div>'
        '</section>'
    )

    # Section 07: Pledge Recency Table
    pl_recs = list(pa.get("records") or [])
    pl_trs = "".join(
        f'<tr><td><span class="badge {"badge-red" if "当前" in str(r.get("时效分层")) else "badge-slate"}">{_esc(r.get("时效分层"))}</span></td>'
        f'<td><strong>{_esc(r.get("专利名称"))}</strong></td><td><code>{_esc(r.get("申请号"))}</code></td>'
        f'<td>{_esc(r.get("专利类型"))}</td><td>{_esc(r.get("质权人"))}</td><td>{_esc(r.get("质押登记日"))}</td><td>{_esc(r.get("法律状态"))}</td></tr>'
        for r in pl_recs
    ) or '<tr class="empty-row"><td colspan="7" style="color:#64748b;">本次采集未见专利质押登记明细。</td></tr>'

    sec_pledge = (
        '<section class="v2-sec" id="sec-pledge">'
        + _sec_head(
            "07",
            "专利权质押时效分层核查",
            f"共检出质押记录 {pa.get('total_upstream', 0)} 条（去重涉及 {pa.get('unique_patents', 0)} 件专利），关注组 {pa.get('active_count', 0)} 条，历史组 {pa.get('historical_count', 0)} 条。",
            f"关注组 {pa.get('active_count', 0)} · 历史组 {pa.get('historical_count', 0)}",
        )
        + '<div class="tbl-wrap"><table>'
        '<thead><tr><th>时效分层</th><th>专利名称</th><th>申请号</th><th>类型</th><th>质权人</th><th>登记日期</th><th>法律状态</th></tr></thead>'
        f'<tbody>{pl_trs}</tbody></table></div></section>'
    )

    body = top_html + kpi_html + sec_fee + sec_transfer + sec_rej + sec_pledge + _render_glossary_section("ip_audit", ent, gen_date, payload)
    nav_links = [
        ("#v2-exec", "核心决策研判"),
        ("#v2-caliber", "口径与边界"),
        ("#v2-issues", "数据核查处理"),
        ("#sec-fee", "年费续期预警"),
        ("#sec-transfer", "转让流向分析"),
        ("#sec-rejection", "驳回与代理考核"),
        ("#sec-pledge", "质押时效分层"),
        ("#v2-glossary", "术语注释"),
    ]
    return _html_shell(
        title=f"{ent} · 专利资产运营与年费预警审计看板",
        hero_h1=f"{ent} · 专利资产运营与年费预警审计看板",
        hero_pill="IP 资产运营 · 年费预警 · 权属流转",
        hero_sub=f"专利总量 {port.get('total_patents', 0):,} 件 ｜ 年费预警队列 {fa.get('sample_count', 0):,}/{fee_total} ｜ 转让样本 {ta.get('sample_count', 0)}/{ta.get('total_upstream', 0):,} 件 ｜ 驳回 {ra.get('sample_count', 0)}/{ra.get('total_upstream', 0)} 件",
        nav_links=nav_links,
        body_html=body,
        csv_btn_js="exportTableCsv('feeTbl', '年费预警与失效专利清单.csv')",
        csv_btn_label="导出年费预警 CSV",
    )


# --------------------------------------------------------------------------- #
# 2. HTML Renderer: `compare`
# --------------------------------------------------------------------------- #

def _fee_sample_note(peer: Mapping[str, Any]) -> str:
    return f"（首样本逾期 {peer['fee_overdue_sample']} 件）" if peer["fee_queue_total"] is not None or peer.get("fee_sample") else ""


def render_compare_html(payload: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    pc = core.get("peer_compare") or {}
    peers = list(pc.get("peers") or [])
    short_label = str(pc.get("short_label") or (payload.get("subject") or {}).get("enterprise") or "多企专利对标")
    full_label = str(pc.get("full_label") or short_label)
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    years = list(pc.get("years") or [])
    apply_m = list(pc.get("apply_trend_matrix") or [])
    grant_m = list(pc.get("grant_trend_matrix") or [])
    ipc_m = list(pc.get("ipc_matrix") or [])
    samples = list(pc.get("sample_patents") or [])
    radar = pc.get("radar") or {}

    top_html = _render_common_top_sections(payload, "多企专利布局与技术路线对标 · 核心研判")
    kpi_html = '<div class="kpi-grid">' + "".join(
        f'<div class="kpi"><div class="label">{_esc(m.get("label"))}</div>'
        f'<div class="val">{_esc(m.get("value"))}</div>'
        f'<div class="hint">{_esc(m.get("hint"))}</div></div>'
        for m in (payload.get("metrics") or [])
    ) + '</div>'

    p_names = [p["short_name"] for p in peers]
    # 6 ECharts SVGs
    c1 = _chart_card(
        "五维专利竞争力相对雷达图",
        "以参与对标企业中各维度最高值为 100 分做相对归一化，直观定位研发广度与深度差异",
        {
            "type": "radar",
            "indicators": radar.get("indicators") or [{"name": "专利总量", "max": 100}],
            "series": radar.get("series") or [],
        },
    )
    c2 = _chart_card(
        "分类型专利累计存量横向对比（件）",
        "严守申请与授权分列口径，直观比较发明授权、发明申请、实用新型与外观设计结构",
        {
            "type": "bar",
            "orient": "v",
            "names": p_names or ["暂无"],
            "series": [
                {"name": "发明授权", "data": [int(p["inv_lic"]) for p in peers]},
                {"name": "发明申请", "data": [int(p["inv_app"]) for p in peers]},
                {"name": "实用新型", "data": [int(p["utility"]) for p in peers]},
                {"name": "外观设计", "data": [int(p["design"]) for p in peers]},
            ],
        },
    )
    c3 = _chart_card(
        "近 10 年年度专利申请走势多企对比（件）",
        f"覆盖 {years[0] if years else '-'}–{years[-1] if years else '-'} 年度公开申请量（在途年受 18 个月公开滞后影响）",
        {
            "type": "line",
            "x": years or ["-"],
            "showLabel": False,
            "series": [{"name": pn, "data": [int(r.get(pn, 0)) for r in apply_m]} for pn in p_names],
        },
    )
    c4 = _chart_card(
        "近 10 年年度专利授权走势多企对比（件）",
        "各年度公开授权总件数对照（反映持续转化与审查通过产出节奏）",
        {
            "type": "line",
            "x": years or ["-"],
            "showLabel": False,
            "series": [{"name": pn, "data": [int(r.get(pn, 0)) for r in grant_m]} for pn in p_names],
        },
    )
    c5 = _chart_card(
        "专利有效率与发明型占比横向对比（%）",
        "有效率=有效/(有效+失效+审查中+失败)；发明型占比=(发明申请+发明授权)/总数",
        {
            "type": "bar",
            "orient": "v",
            "unit": "%",
            "names": p_names or ["暂无"],
            "series": [
                {"name": "专利有效率", "data": [float(p["validity_rate_pct"]) for p in peers]},
                {"name": "发明型占比", "data": [float(p["invention_share_pct"]) for p in peers]},
                {"name": "发明授权占非申存量比", "data": [float(p["granted_inv_share_pct"]) for p in peers]},
            ],
        },
    )
    c6 = _chart_card(
        "专利运营动态对比（转让总量 / 年费预警队列 / 驳回总量）",
        "平行呈现 IP 权属流转规模、年费维护队列体量及驳回审查压力",
        {
            "type": "bar",
            "orient": "v",
            "names": p_names or ["暂无"],
            "series": [
                {"name": "来源披露转让条数", "data": [int(p["transfer_total"]) for p in peers]},
                {"name": "待缴年费预警队列", "data": [p["fee_queue_total"] for p in peers]},
                {"name": "累计驳回总量", "data": [int(p["rejection_total"]) for p in peers]},
            ],
        },
    )

    # Section 04: Peer Matrix
    pm_trs = "".join(
        f'<tr><td><strong>{_esc(p["enterprise"])}</strong><br><span class="badge">{_esc(p["short_name"])}</span></td>'
        f'<td><strong>{p["total_patents"]:,}</strong></td><td>{p["inv_lic"]:,}</td><td>{p["inv_app"]:,}</td><td>{p["utility"]:,}</td><td>{p["design"]:,}</td>'
        f'<td><strong>{p["invention_share_pct"]:.1f}%</strong></td><td>{p["granted_inv_share_pct"]:.1f}%</td>'
        f'<td><span class="badge {"badge-green" if p["validity_rate_pct"] >= 55 else "badge-amber"}">{p["validity_rate_pct"]:.1f}%</span></td>'
        f'<td>{_esc(p["peak_app_year"])} ({p["peak_app_count"]:,})</td></tr>'
        for p in peers
    ) or '<tr class="empty-row"><td colspan="10" style="color:#64748b;">暂无对标企业数据。</td></tr>'

    sec_matrix = (
        '<section class="v2-sec" id="sec-matrix">'
        + _sec_head("04", "多企专利规模、结构与有效性横向对标矩阵", "平行呈现各同行专利存量、四类构成、发明含金量、有效率与 10 年申请峰值。", f"{len(peers)} 家同行平行对比")
        + f'<div class="chart-grid" style="margin-bottom:14px;">{c1}{c2}</div>'
        '<div class="tbl-wrap"><table id="peerTbl">'
        '<thead><tr><th>对标企业</th><th>专利总数</th><th>发明授权</th><th>发明申请</th><th>实用新型</th><th>外观设计</th><th>发明型占比</th><th>发明占非申比</th><th>专利有效率</th><th>峰值申请年(件)</th></tr></thead>'
        f'<tbody>{pm_trs}</tbody></table></div></section>'
    )

    # Section 05: 10-Year Trend & Quality
    yr_hdrs = "".join(f"<th>{_esc(pn)}申请</th><th>{_esc(pn)}授权</th>" for pn in p_names)
    yr_trs = []
    for y in years:
        ar: Mapping[str, Any] = next((r for r in apply_m if r["年份"] == y), {})
        gr: Mapping[str, Any] = next((r for r in grant_m if r["年份"] == y), {})
        cells = "".join(f'<td>{int(ar.get(pn, 0)):,}</td><td>{int(gr.get(pn, 0)):,}</td>' for pn in p_names)
        yr_trs.append(f'<tr><td><strong>{_esc(y)}{"（在途）" if y == pc.get("partial_year") else ""}</strong></td>{cells}</tr>')
    yr_tbody = "".join(yr_trs) or f'<tr class="empty-row"><td colspan="{1 + 2 * max(1, len(p_names))}" style="color:#64748b;">暂无年度走势数据。</td></tr>'

    sec_trend = (
        '<section class="v2-sec" id="sec-trend">'
        + _sec_head("05", "近 10 年研发申请与授权走势及有效率对标", "直观观察各同行研发投入节奏演进、授权兑现周期及专利有效维持率差异。", "10 年趋势 · 质量对标")
        + f'<div class="chart-grid" style="margin-bottom:14px;">{c3}{c4}</div>'
        f'<div class="chart-grid" style="margin-bottom:14px;">{c5}{c6}</div>'
        f'<div class="tbl-wrap"><table><thead><tr><th>年度</th>{yr_hdrs}</tr></thead><tbody>{yr_tbody}</tbody></table></div></section>'
    )

    # Section 06: Technical Route (IPC) Differentiation & Operations Compare
    ipc_hdrs = "".join(f"<th>{_esc(pn)}（件 / 样本占比）</th>" for pn in p_names)
    ipc_trs = []
    for row in ipc_m:
        cells = "".join(
            f'<td><strong>{row["per_peer"].get(pn, {}).get("count", 0)}</strong> 件（{row["per_peer"].get(pn, {}).get("share_pct", 0.0):.1f}%）</td>'
            for pn in p_names
        )
        ipc_trs.append(f'<tr><td><code><strong>{_esc(row["ipc4"])}</strong></code></td><td>{_esc(row["domain"])}</td>{cells}</tr>')
    ipc_tbody = "".join(ipc_trs) or f'<tr class="empty-row"><td colspan="{2 + max(1, len(p_names))}" style="color:#64748b;">当前样本未披露 IPC 技术分支。</td></tr>'

    ops_trs = "".join(
        f'<tr><td><strong>{_esc(p["short_name"])}</strong></td><td>{p["transfer_total"]:,} 件（内转约 {p["transfer_internal_pct"]:.1f}%）</td>'
        f'<td>{_esc(display_fee_queue_total(p["fee_queue_total"]))}{_esc(_fee_sample_note(p))}</td>'
        f'<td>{p["rejection_total"]:,} 件</td><td>{_esc(p["top_rejection_agency"])}</td>'
        f'<td>关注组 {p["pledge_active"]} / 历史组 {p["pledge_historical"]}（共 {p["pledge_total"]}）</td>'
        f'<td>{_esc(p["route_summary"])}</td></tr>'
        for p in peers
    ) or '<tr class="empty-row"><td colspan="7" style="color:#64748b;">暂无运营对比数据。</td></tr>'

    sec_route = (
        '<section class="v2-sec" id="sec-route">'
        + _sec_head("06", "IPC 技术路线分化与资产运营横向对比", "基于多页含 IPC 编码专利样本聚类技术路线差异，并平行对比转让、年费、驳回与质押运营表现。", f"Top {len(ipc_m)} 核心 IPC 该领域")
        + f'<div class="tbl-wrap" style="margin-bottom:14px;"><div class="panel-title"><span>核心 IPC 技术分支横向覆盖矩阵（排除无 IPC 编码的外观设计）</span></div><table><thead><tr><th>IPC 4位小类</th><th>技术领域解读</th>{ipc_hdrs}</tr></thead><tbody>{ipc_tbody}</tbody></table></div>'
        '<div class="tbl-wrap"><div class="panel-title"><span>专利资产运营（转让 / 年费 / 驳回 / 质押）与主打路线总表</span></div><table>'
        '<thead><tr><th>企业简称</th><th>转让总量（内部占比）</th><th>待缴年费预警队列</th><th>累计驳回</th><th>驳回集中代理机构</th><th>质押（关注组/历史组）</th><th>核心 IPC 技术路线</th></tr></thead>'
        f'<tbody>{ops_trs}</tbody></table></div></section>'
    )

    # Section 07: Interactive Sample Patent Explorer
    type_opts = sorted({str(r.get("专利类型") or "") for r in samples if r.get("专利类型") and r.get("专利类型") != "-"})
    sp_trs = []
    for idx, r in enumerate(samples):
        extra_cls = ' class="row-extra"' if idx >= 20 else ""
        sp_trs.append(
            f'<tr{extra_cls}><td><span class="badge">{_esc(r.get("企业"))}</span></td>'
            f'<td><strong>{_esc(r.get("专利名称"))}</strong></td><td><code>{_esc(r.get("申请号"))}</code></td>'
            f'<td><span class="badge">{_esc(r.get("专利类型"))}</span></td><td><code>{_esc(r.get("IPC分类号"))}</code></td>'
            f'<td>{_esc(r.get("申请日期"))}</td><td>{_esc(r.get("法律状态"))}</td></tr>'
        )
    sp_tbody = "".join(sp_trs) or '<tr class="empty-row"><td colspan="7" style="color:#64748b;">暂无代表专利样本记录。</td></tr>'
    sp_fold_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(samples)}" data-limit="20" onclick="toggleFoldRows(\'spBody\', this)" type="button">展开全部 {len(samples)} 条</button>'
        if len(samples) > 20 else ""
    )

    sec_samples = (
        '<section class="v2-sec" id="sec-samples">'
        + _sec_head("07", "各对标企业代表专利样本检视", f"均衡抽取各企业含 IPC 技术特征的代表专利 {len(samples)} 件，支持按企业、专利类型及技术关键词交互筛选。", f"共 {len(samples)} 件样本")
        + '<div class="filter-bar">'
        f'<div class="fgroup"><label>对标企业</label><select id="fSpPeer" onchange="filterTableRows(\'fSpKw\',\'spBody\',\'fSpPeer\',0,\'fSpType\',3)"><option value="">全部企业</option>{_options_html(p_names)}</select></div>'
        f'<div class="fgroup"><label>专利类型</label><select id="fSpType" onchange="filterTableRows(\'fSpKw\',\'spBody\',\'fSpPeer\',0,\'fSpType\',3)"><option value="">全部类型</option>{_options_html(type_opts)}</select></div>'
        '<div class="fgroup" style="flex:1;"><label>技术/IPC 关键词</label><input id="fSpKw" type="text" oninput="filterTableRows(\'fSpKw\',\'spBody\',\'fSpPeer\',0,\'fSpType\',3)" placeholder="搜索专利名称、IPC、申请号、法律状态..."></div>'
        '<button class="btn-mini" onclick="exportTableCsv(\'spTbl\', \'多企代表专利对标样本.csv\')" type="button">导出样本 CSV</button>'
        '</div>'
        '<div class="tbl-wrap"><table id="spTbl">'
        '<thead><tr><th>企业</th><th>专利名称</th><th>申请号</th><th>专利类型</th><th>IPC 分类号</th><th>申请日期</th><th>法律状态</th></tr></thead>'
        f'<tbody id="spBody">{sp_tbody}</tbody></table></div>'
        f'<div class="fold-bar"><span id="spBody_cnt" class="badge">当前显示 {min(20, len(samples))} 条</span>{sp_fold_btn}</div>'
        '</section>'
    )

    body = top_html + kpi_html + sec_matrix + sec_trend + sec_route + sec_samples + _render_glossary_section("compare", short_label, gen_date, payload)
    nav_links = [
        ("#v2-exec", "核心研判"),
        ("#v2-caliber", "口径与边界"),
        ("#v2-issues", "数据核查处理"),
        ("#sec-matrix", "规模结构矩阵"),
        ("#sec-trend", "10年趋势与有效率"),
        ("#sec-route", "IPC路线与运营"),
        ("#sec-samples", "代表专利样本"),
        ("#v2-glossary", "术语注释"),
    ]
    return _html_shell(
        title=f"{short_label} · 多企专利布局与技术路线对标看板",
        hero_h1=f"{short_label} · 多企专利布局与技术路线对标看板",
        hero_pill=f"{len(peers)} 家同行对标 · 10年趋势 · IPC 路线",
        hero_sub=f"对标主体：{full_label} ｜ 多页明细样本合计 {sum(p['search_sample'] for p in peers)} 件 ｜ 覆盖 10 年申请授权走势与运营全维度",
        nav_links=nav_links,
        body_html=body,
        csv_btn_js="exportTableCsv('peerTbl', '多企专利对标核心矩阵.csv')",
        csv_btn_label="导出对标矩阵 CSV",
    )


# --------------------------------------------------------------------------- #
# 3. Multi-Sheet Excel Workbooks (`ip_audit` & `compare`)
# --------------------------------------------------------------------------- #

_NAVY_FILL = PatternFill("solid", fgColor="FF0B3768")
_WHITE_FILL = PatternFill("solid", fgColor="FFFFFFFF")
_ZEBRA_FILL = PatternFill("solid", fgColor="FFF8FBFF")
_RED_FILL = PatternFill("solid", fgColor="FFFEE2E2")
_AMBER_FILL = PatternFill("solid", fgColor="FFFEF3C7")
_BLUE_FILL = PatternFill("solid", fgColor="FFE0F2FE")
_GREEN_FILL = PatternFill("solid", fgColor="FFDCFCE7")

_HEADER_FONT = Font(name="PingFang SC", size=10, bold=True, color="FFFFFFFF")
_TITLE_FONT = Font(name="PingFang SC", size=13, bold=True, color="FF0B3768")
_SEC_FONT = Font(name="PingFang SC", size=11, bold=True, color="FF0B3768")
_BODY_FONT = Font(name="PingFang SC", size=10, color="FF1E293B")
_BOLD_FONT = Font(name="PingFang SC", size=10, bold=True, color="FF0F172A")
_MUTED_FONT = Font(name="PingFang SC", size=9, color="FF64748B")
_RED_FONT = Font(name="PingFang SC", size=10, bold=True, color="FF991B1B")
_AMBER_FONT = Font(name="PingFang SC", size=10, bold=True, color="FF92400E")
_GREEN_FONT = Font(name="PingFang SC", size=10, bold=True, color="FF166534")
_THIN = Side(style="thin", color="FFCBD5E1")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _xl_safe(v: Any) -> Any:
    if v in (None, "", [], {}):
        return "-"
    if isinstance(v, (bool, int, float)):
        return v
    return sanitize_scope_copy(str(v))


def _xl_banner(ws, cols: int, title: str, subtitle: str) -> int:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=cols)
    c1 = ws.cell(1, 1, sanitize_scope_copy(title))
    c1.font = _TITLE_FONT
    c1.alignment = Alignment(vertical="center")
    c2 = ws.cell(2, 1, sanitize_scope_copy(subtitle))
    c2.font = _MUTED_FONT
    c2.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 24
    return 4


def _xl_table(
    ws,
    start_row: int,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths: Sequence[float],
    *,
    wrap_cols: set[int] | None = None,
    center_cols: set[int] | None = None,
) -> int:
    wrap_cols = wrap_cols or set()
    center_cols = center_cols or set()
    ws.row_dimensions[start_row].height = 25
    for idx, (h, w) in enumerate(zip(headers, widths), 1):
        ws.column_dimensions[get_column_letter(idx)].width = w
        c = ws.cell(start_row, idx, h)
        c.fill = _NAVY_FILL
        c.font = _HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDER
    if not rows:
        ws.merge_cells(start_row=start_row + 1, start_column=1, end_row=start_row + 1, end_column=len(headers))
        c = ws.cell(start_row + 1, 1, "当前维度无符合条件记录。")
        c.fill = _ZEBRA_FILL
        c.font = _MUTED_FONT
        for idx in range(1, len(headers) + 1):
            ws.cell(start_row + 1, idx).border = _BORDER
        ws.row_dimensions[start_row + 1].height = 22
        return start_row + 3
    cur = start_row + 1
    for r_i, row in enumerate(rows):
        zebra = r_i % 2 == 1
        max_lines = 1
        for c_i, val in enumerate(row, 1):
            sv = _xl_safe(val)
            cell = ws.cell(cur, c_i, sv)
            st = str(sv)
            if any(label in st for label in ("已逾期", "已过应缴日", "≤7天", "距复审截止不超过 7 天", "当前有效")):
                cell.fill = _RED_FILL
                cell.font = _RED_FONT
            elif any(label in st for label in ("30天内", "30 天内", "8–15天", "8–15 天", "外部第三方")):
                cell.fill = _AMBER_FILL
                cell.font = _AMBER_FONT
            elif "集团内部" in st or "距到期超过 180 天" in st:
                cell.fill = _GREEN_FILL
                cell.font = _GREEN_FONT
            else:
                cell.fill = _ZEBRA_FILL if zebra else _WHITE_FILL
                cell.font = _BOLD_FONT if c_i == 1 else _BODY_FONT
            horiz = "center" if c_i in center_cols else ("right" if isinstance(sv, (int, float)) and not isinstance(sv, bool) else "left")
            cell.alignment = Alignment(horizontal=horiz, vertical="top" if c_i in wrap_cols else "center", wrap_text=(c_i in wrap_cols))
            cell.border = _BORDER
            if c_i in wrap_cols and len(st) > 12:
                max_lines = max(max_lines, min(6, max(1, int(len(st) * 1.8 / max(10, widths[c_i - 1])) + 1)))
        ws.row_dimensions[cur].height = max(21, min(95, max_lines * 15 + 7))
        cur += 1
    return cur + 1


def _xl_patent_copy(value: Any) -> str:
    text = sanitize_scope_copy(value).replace(
        "具体覆盖条数与统计口径详见「口径与边界」",
        "覆盖条数和统计方法见「数据范围与口径」",
    )
    phrases = {
        "高紧迫 · 年费宽限挽救": "逾期年费",
        "年费维护状态良好": "缴费期限",
        "资产运营 · 权属流转": "专利权转让",
        "审查质量 · 代理考核": "驳回与代理机构",
        "质押风控 · 时效分层": "质押登记",
        "规模梯队 · 专利存量": "专利总量",
        "质量壁垒 · 发明与有效率": "发明型专利占比与有效率",
        "研发路线 · IPC 分化": "IPC 技术分类",
        "IP 运营 · 转让与质押": "转让与质押",
        "本次纳入全量/深度分析": "本次纳入",
        "实采核查": "本次核查",
        "实采 ": "本次纳入 ",
        " / 上游 ": " / 披露 ",
        "上游总量": "来源披露",
        "接口原始精度": "原始披露精度",
        "待缴年费预警队列": "待缴年费记录",
        "年费预警队列": "待缴年费记录",
        "高价值发明授权": "发明授权",
        "宽限期可补缴挽救": "宽限期内可申请补缴",
        "宽限期可挽救": "处于宽限期",
        "补缴年费及滞纳金挽救专利权": "核实补缴年费和滞纳金的要求",
        "补缴年费+滞纳金挽救": "补缴年费和滞纳金维持专利权",
        "紧急！已超应缴日 ": "已过应缴日 ",
        "天，须在6个月宽限期内": "天，应在六个月宽限期内",
        "30天内极速续费": "30 天内到期",
        "30 天内极速续费": "30 天内到期",
        "31–90天内紧急续费": "31–90 天内到期",
        "90天内紧急续费": "90 天内到期",
        "90 天内紧急续费": "90 天内到期",
        "90 天内到期窗口": "90 天内应缴年费",
        "91–180天内中期预警 (91–180天)": "91–180 天内到期",
        "180天内预警 (91–180天)": "91–180 天内到期",
        ">180天安全在期 (>180天)": "距到期超过 180 天",
        "安全在期 (>180天)": "距到期超过 180 天",
        "状态安全，按常规年度周期维护": "按到期日安排日常维护",
        "已逾期失效 (<0天)": "已过应缴日（含宽限期和已终止）",
        "15 天内复审截止极急案件": "距复审截止不超过 15 天的记录",
        "≤7天极急复审": "距复审截止不超过 7 天",
        "8–15天紧急复审": "距复审截止 8–15 天",
        "总量领跑": "专利总量最多",
        "头部代理占样本": "代理件数最多的机构占样本",
        "均处发明实审驳回复审窗口": "均为发明专利实质审查后的驳回复审记录",
        "全量专利存量统计": "专利存量统计",
        "全量专利类型统计": "专利类型统计",
        "工商股权穿透记录": "多层工商股权登记",
        "质押登记按采集时的关注组与历史组展示": "质押登记按核查时的分组列出",
        "内部协同占约": "样本中集团内转让占约",
        "，研发路线差异显著": "",
        "主攻 ": "样本常见分类包括 ",
        "，体现以集团产业基地协同配置为主、辅以定向外部收购的 IP 运营格局。": "。",
        "。严格遵循申请与授权分列口径，可直观识别全产业链广度布局与细分专精聚焦的规模差异。": "。",
        "。高发明占比与高有效率共同反映发明专利分布与后续年费维护意愿。": "。",
        "，研发立项与竞品防御应按核心 IPC 该领域精准对标。": "。",
    }
    segments = re.split(r"(「[^」]*」|“[^”]*”)", text)
    for index in range(0, len(segments), 2):
        for before, after in phrases.items():
            segments[index] = segments[index].replace(before, after)
    return "".join(segments)


def _xl_scope_copy(value: Any) -> str:
    text = _xl_patent_copy(value)
    text = re.sub(r"上游 total=([\d,]+)", r"公开查询共 \1 条", text)
    text = text.replace("上游 total=未返回有效总量", "来源未披露记录总数")
    text = text.replace("实际请求 ", "本次查阅 ")
    text = text.replace("采集不完整，", "").replace("已完整采集，", "")
    reasons = {
        "max_pages": "已达本次查阅页数上限",
        "total_exhausted": "已查阅至末页",
        "missing_total": "来源未披露记录总数",
        "capped_total": "来源限制可查条数",
        "billing_unconfirmed": "服务费用状态待确认",
        "total_changed": "查询期间记录总数发生变化",
        "cumulative_window_drift": "分页期间记录范围发生变化",
    }
    return re.sub(
        r"停止原因[:： ]+([a-z_]+)",
        lambda match: reasons.get(match[1], "部分记录暂未核实"),
        text,
    )


def _xl_append_caliber_sheet(wb: openpyxl.Workbook, payload: Mapping[str, Any], mode: str) -> None:
    ws = wb.create_sheet("数据范围与口径")
    cal = _extract_caliber(payload)
    cal_raw = payload.get("caliber") or {}
    r = _xl_banner(ws, 3, "数据范围与统计方法", "")
    ws.cell(r, 1, "一、来源与覆盖范围").font = _SEC_FONT
    attn_txt = _xl_scope_copy(cal_raw.get("limit") or cal["attention_text"])
    r = _xl_table(
        ws, r + 1,
        ["口径项", "正式说明", "补充备注"],
        [
            ["数据范围", _xl_scope_copy(cal["data_scope"]), ""],
            ["参考依据", _xl_scope_copy(cal["reference_basis"]), ""],
            ["需要注意的点", attn_txt, ""],
        ],
        [20, 68, 28],
        wrap_cols={2, 3},
    )
    ws.cell(r, 1, "二、术语与指标口径").font = _SEC_FONT
    gloss_rows = [[_xl_patent_copy(t), _xl_patent_copy(d), "口径说明"] for t, d in _get_scenario_glossary(mode, payload)]
    _xl_table(ws, r + 1, ["专业术语", "定义与业务含义", "适用范围"], gloss_rows, [26, 68, 22], wrap_cols={2})
    ws.freeze_panes = "A5"


def build_ip_audit_workbook(payload: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    wb = openpyxl.Workbook()
    ia = (payload.get("core_analysis") or {}).get("ip_audit") or {}
    ent = str(ia.get("enterprise") or "目标企业")
    fa = ia.get("fee_audit") or {}
    ta = ia.get("transfer_audit") or {}
    ra = ia.get("rejection_audit") or {}
    pa = ia.get("pledge_audit") or {}

    # Sheet 1: 专利运营概览
    ws1 = wb.active
    ws1.title = "专利运营概览"
    r = _xl_banner(ws1, 4, f"{ent} · 专利年费、权属转让与质押", _xl_patent_copy(payload.get("abstract") or ""))
    ws1.cell(r, 1, "一、专利与运营指标").font = _SEC_FONT
    r = _xl_table(ws1, r + 1, ["指标", "数值", "口径说明"], [[_xl_patent_copy(m.get("label")), m.get("value"), _xl_patent_copy(m.get("hint"))] for m in (payload.get("metrics") or [])], [24, 24, 52], wrap_cols={3}, center_cols={2})
    ws1.cell(r, 1, "二、按距应缴日天数统计专利年费").font = _SEC_FONT
    r = _xl_table(ws1, r + 1, ["缴费期限", "件数", "样本占比", "发明授权 / 实用 / 外观"], [[_xl_patent_copy(x["tier"]), x["count"], x["share_pct"], f"发明授权 {x['inv_lic']} / 实用 {x['utility']} / 外观 {x['design']}"] for x in (fa.get("tier4_rows") or [])], [28, 16, 14, 46], center_cols={2, 3})
    ws1.cell(r, 1, "三、主要发现").font = _SEC_FONT
    _xl_table(ws1, r + 1, ["事项", "主要发现", "数据与说明"], [[_xl_patent_copy(c.get(key)) for key in ("tag", "title", "body")] for c in (payload.get("executive_highlights") or [])], [24, 30, 58], wrap_cols={2, 3})
    ws1.freeze_panes = "A5"

    # Sheet 2: 年费预警与失效专利清单 (REQUIRED SHEET NAME!)
    ws2 = wb.create_sheet("年费预警与失效专利清单")
    fee_recs = list(fa.get("records") or [])
    r2 = _xl_banner(ws2, 10, f"{ent} · 年费预警与失效专利清单（共 {len(fee_recs):,} 条，按剩余天数升序）", "J 列记录续费复核结果。负数表示已过应缴日，具体状态见法律状态列。")
    fee_rows = [
        [
            x.get("剩余天数"), _xl_patent_copy(x.get("紧迫度分层")), x.get("专利名称"), x.get("申请号"),
            x.get("专利类型"), x.get("应缴日期"), x.get("法律状态"), x.get("申请日期"),
            _xl_patent_copy(x.get("处置建议")), "待复核",
        ]
        for x in fee_recs[:1800]
    ]
    _xl_table(ws2, r2, ["剩余天数", "紧迫度分层", "专利名称", "申请号", "专利类型", "应缴日期", "法律状态", "申请日期", "年费处理建议", "续费复核"], fee_rows, [16, 22, 34, 20, 12, 13, 18, 13, 36, 16], wrap_cols={3, 9}, center_cols={1, 4, 5, 6, 8, 10})
    if fee_rows:
        dv = DataValidation(type="list", formula1='"待复核,需确认能否补缴,安排续缴,评估放弃,已终止归档"', allow_blank=True)
        ws2.add_data_validation(dv)
        dv.add(f"J5:J{4 + len(fee_rows)}")
    ws2.freeze_panes = "A5"

    # Sheet 3: 专利转让流向与交易对手
    deep_on, _ = _resolve_patent_switches(payload)
    ws3 = wb.create_sheet("专利转让流向与交易对手")
    r3 = _xl_banner(ws3, 7, f"{ent} · 专利权属转让流向与内外部交易台账", f"累计转让 {ta.get('total_upstream', 0):,} 件，近样本 {ta.get('sample_count', 0)} 件（集团内部约 {ta.get('internal_share_pct', 0):.1f}%｜外部约 {ta.get('external_share_pct', 0):.1f}%）")
    if deep_on:
        ws3.cell(r3, 1, "一、交易对手方及股权关联").font = _SEC_FONT
        cp_rows = [[c.get("name"), c.get("ip_role"), c.get("count"), c.get("oper_status"), c.get("affiliation"), c.get("evidence_chain"), "-"] for c in (ta.get("counterparty_matrix") or [])]
        r3 = _xl_table(ws3, r3 + 1, ["对手主体名称", "专利角色", "频次", "工商状态", "关联定性", "股权/高管证据链", "备注"], cp_rows, [30, 18, 10, 12, 20, 42, 10], wrap_cols={1, 6}, center_cols={3, 4, 5})
        ws3.cell(r3, 1, "二、近期专利权属转让逐件明细").font = _SEC_FONT
    else:
        ws3.cell(r3, 1, "一、近期专利权属转让逐件明细").font = _SEC_FONT
    tr_rows = [[x.get("转让日期"), x.get("流转方向"), x.get("交易属性"), x.get("专利名称"), x.get("申请号"), x.get("转出方"), x.get("受让方")] for x in (ta.get("records") or [])]
    _xl_table(ws3, r3 + 1, ["转让日期", "流转方向", "交易属性", "专利名称", "申请号", "转出方", "受让方"], tr_rows, [13, 18, 16, 32, 20, 28, 28], wrap_cols={4, 6, 7}, center_cols={1, 2, 3, 5})
    ws3.freeze_panes = "A5"

    # Sheet 4: 驳回复审与代理机构
    ws4 = wb.create_sheet("驳回复审与代理机构")
    r4 = _xl_banner(ws4, 7, f"{ent} · 发明专利驳回复审倒计时与代理机构分布", f"累计驳回 {ra.get('total_upstream', 0)} 件，本次核查 {ra.get('sample_count', 0)} 件")
    ws4.cell(r4, 1, "一、按代理机构统计驳回件数（前十）").font = _SEC_FONT
    ag_rows = [[i, a["agency"], a["count"], a["share_pct"], "", "", ""] for i, a in enumerate((ra.get("agency_distribution") or []), 1)]
    r4 = _xl_table(ws4, r4 + 1, ["排名", "专利代理机构", "样本驳回件数", "样本占比", "管理建议", "", ""], ag_rows, [8, 38, 15, 12, 36, 8, 8], wrap_cols={2, 5}, center_cols={1, 3, 4})
    ws4.cell(r4, 1, "二、驳回复审期限").font = _SEC_FONT
    rej_rows = [[x.get("复审剩余天数"), _xl_patent_copy(x.get("复审紧迫度")), x.get("专利名称"), x.get("申请号"), x.get("代理机构"), x.get("申请日期"), x.get("驳回日期")] for x in (ra.get("records") or [])]
    _xl_table(ws4, r4 + 1, ["复审倒计时", "紧迫度", "专利名称", "申请号", "委托代理机构", "申请日期", "驳回日期"], rej_rows, [15, 16, 34, 20, 30, 13, 13], wrap_cols={3, 5}, center_cols={1, 2, 4, 6, 7})
    ws4.freeze_panes = "A5"

    # Sheet 5: 专利质押登记
    ws5 = wb.create_sheet("专利质押登记")
    r5 = _xl_banner(ws5, 7, f"{ent} · 专利权质押登记时效分层核查", f"关注组 {pa.get('active_count', 0)} 条｜历史组 {pa.get('historical_count', 0)} 条")
    pl_rows = [[x.get("时效分层"), x.get("专利名称"), x.get("申请号"), x.get("专利类型"), x.get("质权人"), x.get("质押登记日"), x.get("法律状态")] for x in (pa.get("records") or [])]
    _xl_table(ws5, r5, ["时效分层", "专利名称", "申请号", "类型", "质权人", "登记日期", "法律状态"], pl_rows, [18, 36, 20, 12, 30, 13, 24], wrap_cols={2, 5, 7}, center_cols={1, 3, 4, 6})
    ws5.freeze_panes = "A5"

    # Sheet 6: 数据范围与口径
    _xl_append_caliber_sheet(wb, payload, "ip_audit")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


def build_compare_workbook(payload: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    wb = openpyxl.Workbook()
    pc = (payload.get("core_analysis") or {}).get("peer_compare") or {}
    peers = list(pc.get("peers") or [])
    short_label = str(pc.get("short_label") or "多企专利对标")
    p_names = [p["short_name"] for p in peers]

    # Sheet 1: 企业专利对比
    ws1 = wb.active
    ws1.title = "企业专利对比"
    comparison_title = "、".join(p_names) or short_label
    r = _xl_banner(ws1, 10, f"{comparison_title} · 企业专利指标对比", _xl_patent_copy(payload.get("abstract") or ""))
    ws1.cell(r, 1, "一、各企业专利指标").font = _SEC_FONT
    pm_rows = [
        [p["enterprise"], p["total_patents"], p["inv_lic"], p["inv_app"], p["utility"], p["design"], f"{p['invention_share_pct']:.1f}%", f"{p['granted_inv_share_pct']:.1f}%", f"{p['validity_rate_pct']:.1f}%", f"{p['peak_app_year']} ({p['peak_app_count']})"]
        for p in peers
    ]
    r = _xl_table(ws1, r + 1, ["企业全称", "专利总数", "发明授权", "发明申请", "实用新型", "外观设计", "发明型占比", "发明授权占比（见口径）", "专利有效率", "申请峰值年"], pm_rows, [32, 12, 12, 12, 12, 12, 13, 14, 13, 18], wrap_cols={1}, center_cols={7, 8, 9, 10})
    ws1.cell(r, 1, "二、主要发现").font = _SEC_FONT
    _xl_table(ws1, r + 1, ["事项", "主要发现", "对比依据"], [[_xl_patent_copy(c.get(key)) for key in ("tag", "title", "body")] for c in (payload.get("executive_highlights") or [])], [22, 32, 64], wrap_cols={2, 3})
    ws1.freeze_panes = "A5"

    # Sheet 2: 十年申请与授权走势对比
    ws2 = wb.create_sheet("十年申请与授权走势对比")
    years = list(pc.get("years") or [])
    apply_m = list(pc.get("apply_trend_matrix") or [])
    grant_m = list(pc.get("grant_trend_matrix") or [])
    r2 = _xl_banner(ws2, 1 + len(p_names), f"{short_label} · 近 10 年年度专利申请与授权走势对比", "申请量与授权量独立成表，在途年度受 18 个月公开滞后影响")
    ws2.cell(r2, 1, "一、近 10 年年度申请量对比（件）").font = _SEC_FONT
    a_rows = [[y] + [int(next((r.get(pn, 0) for r in apply_m if r["年份"] == y), 0)) for pn in p_names] for y in years]
    r2 = _xl_table(ws2, r2 + 1, ["年度"] + p_names, a_rows, [14] + [18] * len(p_names), center_cols={1})
    ws2.cell(r2, 1, "二、近 10 年年度授权量对比（件）").font = _SEC_FONT
    g_rows = [[y] + [int(next((r.get(pn, 0) for r in grant_m if r["年份"] == y), 0)) for pn in p_names] for y in years]
    _xl_table(ws2, r2 + 1, ["年度"] + p_names, g_rows, [14] + [18] * len(p_names), center_cols={1})
    ws2.freeze_panes = "A5"

    # Sheet 3: 类型结构与法律有效性对比
    ws3 = wb.create_sheet("类型结构与法律有效性对比")
    r3 = _xl_banner(ws3, 9, f"{short_label} · 专利类型与法律状态对比", "有效率分母=有效+失效+审查中+失败（不含程序性状态）")
    v_rows = [
        [p["short_name"], p["valid_count"], p["pending_count"], p["invalid_count"], p["failed_count"], f"{p['validity_rate_pct']:.1f}%", f"{p['adverse_rate_pct']:.1f}%", f"{p['invention_share_pct']:.1f}%", f"{p['granted_inv_share_pct']:.1f}%"]
        for p in peers
    ]
    _xl_table(ws3, r3, ["企业简称", "有效(件)", "审查中(件)", "失效(件)", "失败(件)", "专利有效率", "失效失败率", "发明型占比", "发明授权占比（见口径）"], v_rows, [18, 13, 13, 13, 13, 13, 13, 13, 14], center_cols={6, 7, 8, 9})
    ws3.freeze_panes = "A5"

    # Sheet 4: IPC技术路线与代表专利
    ws4 = wb.create_sheet("IPC技术路线与代表专利")
    ipc_m = list(pc.get("ipc_matrix") or [])
    r4 = _xl_banner(ws4, max(7, 2 + len(p_names)), f"{short_label} · IPC 分类与代表专利", "基于多页公开检索样本汇总（不含无 IPC 编码的外观设计）")
    ws4.cell(r4, 1, "一、核心 IPC 技术分支横向对比").font = _SEC_FONT
    ipc_rows = [
        [row["ipc4"], row["domain"]] + [f"{row['per_peer'].get(pn, {}).get('count', 0)} 件 ({row['per_peer'].get(pn, {}).get('share_pct', 0.0):.1f}%)" for pn in p_names]
        for row in ipc_m
    ]
    r4 = _xl_table(ws4, r4 + 1, ["IPC 4位小类", "技术领域解读"] + p_names, ipc_rows, [16, 28] + [20] * len(p_names), center_cols={1})
    ws4.cell(r4, 1, "二、各企业代表专利样本清单").font = _SEC_FONT
    sp_rows = [[x.get("企业"), x.get("专利名称"), x.get("申请号"), x.get("专利类型"), x.get("IPC分类号"), x.get("申请日期"), x.get("法律状态")] for x in (pc.get("sample_patents") or [])]
    _xl_table(ws4, r4 + 1, ["企业", "专利名称", "申请号", "专利类型", "IPC分类号", "申请日期", "法律状态"], sp_rows, [14, 34, 20, 12, 22, 13, 18], wrap_cols={2, 5}, center_cols={1, 3, 4, 6})
    ws4.freeze_panes = "A5"

    # Sheet 5: 转让、质押、年费与驳回
    ws5 = wb.create_sheet("转让、质押、年费与驳回")
    r5 = _xl_banner(ws5, 8, f"{short_label} · 专利资产运营与质押时效横向对比", "列出各企业的转让、待缴年费、驳回和质押登记情况。")
    ops_rows = [
        [p["enterprise"], p["transfer_total"], f"{p['transfer_internal_pct']:.1f}%",
         p["fee_queue_total"] if p["fee_queue_total"] is not None else "待确认",
         p["fee_overdue_sample"] if _fee_sample_note(p) else "待确认",
         p["rejection_total"], p["top_rejection_agency"], f"关注组 {p['pledge_active']} / 历史组 {p['pledge_historical']}"]
        for p in peers
    ]
    _xl_table(ws5, r5, ["企业全称", "披露转让数", "样本中集团内转让占比", "待缴年费数", "首页样本逾期数", "驳回总量", "驳回集中代理机构", "质押（关注组/历史组）"], ops_rows, [32, 14, 13, 14, 12, 12, 32, 25], wrap_cols={1, 7}, center_cols={3, 8})
    ws5.freeze_panes = "A5"

    # Sheet 6: 数据范围与口径
    _xl_append_caliber_sheet(wb, payload, "compare")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


# --------------------------------------------------------------------------- #
# 4. Editable Word Report (.docx) with Full-Bleed Cover & 2x Retina Figures
# --------------------------------------------------------------------------- #

_D_NAVY = "0B3768"
_D_ACCENT = "0369A1"
_D_INK = "0F172A"
_D_SLATE = "334155"
_D_MUTED = "64748B"
_D_ZEBRA = "F8FBFF"
_D_LIGHT = "E8F1FA"


def _d_set_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def _d_set_margins(cell, *, top: int = 65, bottom: int = 65, left: int = 95, right: int = 95) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(old)
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _d_set_tbl_borders(table, border_hex: str = "CBD5E1") -> None:
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    tbl_pr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{_D_NAVY}"/>'
        '<w:left w:val="none"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{_D_NAVY}"/>'
        '<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        '</w:tblBorders>'
    ))


def _d_clean_text(text: Any) -> str:
    txt = sanitize_scope_copy("" if text is None else str(text))
    txt = re.sub(r"\*\*([^*\n]{1,120})\*\*", r"\1", txt)
    return txt


def _d_run(p, text: str, *, size: float = 9.0, bold: bool = False, color: str = _D_INK):
    r = p.add_run(_d_clean_text(text))
    r.font.name = "PingFang SC"
    r_pr = r._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for k in ("ascii", "hAnsi", "eastAsia"):
        r_fonts.set(qn(f"w:{k}"), "PingFang SC")
    r.font.size = Pt(size)
    r.bold = bold
    r.font.color.rgb = RGBColor.from_string(color)
    return r


def _d_callout(doc: docx.Document, label: str, text: str, *, fill_hex: str = _D_LIGHT, border_hex: str = _D_NAVY) -> None:
    if not str(text or "").strip():
        return
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl_pr = tbl._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    tbl_pr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '</w:tblBorders>'
    ))
    c = tbl.rows[0].cells[0]
    c.width = Cm(17.2)
    _d_set_shading(c, fill_hex)
    _d_set_margins(c, top=70, bottom=70, left=110, right=110)
    tbl.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.28
    _d_run(p, f"{label}：", size=8.6, bold=True, color=border_hex)
    _d_run(p, text, size=8.5, bold=False, color=_D_SLATE)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _d_heading(doc: docx.Document, title: str, subtitle: str = "") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    _d_run(p, title, size=11.5, bold=True, color=_D_NAVY)
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="3" w:color="{_D_NAVY}"/></w:pBdr>'
    ))
    if subtitle:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.keep_with_next = True
        _d_run(sp, subtitle, size=8.5, color=_D_MUTED)


def _d_table(doc: docx.Document, headers: Sequence[str], rows: Sequence[Sequence[Any]], widths_cm: Sequence[float]) -> None:
    if not rows:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        _d_run(p, "• 当前维度无符合条件记录。", size=8.6, color=_D_MUTED)
        return
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _d_set_tbl_borders(tbl)
    hr = tbl.rows[0]
    hr._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    hr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for i, h in enumerate(headers):
        c = hr.cells[i]
        c.width = Cm(widths_cm[i])
        _d_set_shading(c, _D_NAVY)
        _d_set_margins(c, top=70, bottom=70, left=85, right=85)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        _d_run(p, str(h), size=8.6, bold=True, color="FFFFFF")
    for r_i, rv in enumerate(rows):
        row = tbl.rows[r_i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        bg = _D_ZEBRA if r_i % 2 == 1 else "FFFFFF"
        for c_i, val in enumerate(rv):
            c = row.cells[c_i]
            c.width = Cm(widths_cm[c_i])
            _d_set_shading(c, bg)
            _d_set_margins(c, top=55, bottom=55, left=85, right=85)
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            _d_run(p, str(val if val not in (None, "") else "-"), size=8.2, bold=(c_i == 0), color=_D_INK)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _extract_chart_svgs(flagship_html: str) -> List[Tuple[str, str, str, int]]:
    out: List[Tuple[str, str, str, int]] = []
    if not flagship_html or "<svg" not in flagship_html:
        return out
    for idx, m in enumerate(
        re.finditer(
            r'<div class="chart-card">[\s\S]*?<div class="panel-title">(?:<span>)?([^<]+)(?:</span>)?[\s\S]*?(<svg[\s\S]*?</svg>)',
            flagship_html,
        ),
        start=1,
    ):
        title = _html.unescape(m.group(1)).strip()
        out.append((f"fig_{idx}", title, m.group(2), 920))
    return out


from chart_evidence import bind_chart_sources, launch_chart_browser


@bind_chart_sources
def _rasterize_svgs(items: Sequence[Tuple[str, str, int]]) -> Dict[str, bytes]:
    if not items:
        return {}
    blocks = []
    for idx, (key, svg, wpx) in enumerate(items):
        blocks.append(
            f'<div id="svg_{idx}" style="display:inline-block;background:#ffffff;padding:6px 8px;width:{int(wpx)}px;box-sizing:border-box;">{svg}</div>'
        )
    doc_html = (
        "<!doctype html><html><head><meta charset='utf-8'><style>"
        "body{margin:0;padding:10px;background:#fff;font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;}"
        "svg{display:block;width:100%;height:auto;}</style></head><body>" + "".join(blocks) + "</body></html>"
    )
    from playwright.sync_api import sync_playwright
    pngs: Dict[str, bytes] = {}
    with sync_playwright() as p:
        browser = launch_chart_browser(p)
        try:
            ctx = browser.new_context(viewport={"width": 1080, "height": 1400}, device_scale_factor=2)
            page = ctx.new_page()
            page.set_content(doc_html, wait_until="load")
            for idx, (key, _, _) in enumerate(items):
                pngs[key] = page.locator(f"#svg_{idx}").screenshot(type="png")
        finally:
            browser.close()
    return pngs


def _build_cover_banner_svg(title: str, subtitle: str, tag: str, gen_date: str) -> str:
    t_esc = _html.escape(sanitize_scope_copy(title)[:48], quote=True)
    s_esc = _html.escape(sanitize_scope_copy(subtitle)[:76], quote=True)
    tag_esc = _html.escape(sanitize_scope_copy(tag), quote=True)
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 920 260" width="920" height="260">'
        '<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1">'
        '<stop offset="0%" stop-color="#081E3B"/><stop offset="60%" stop-color="#0F3A6E"/><stop offset="100%" stop-color="#0284C7"/>'
        '</linearGradient></defs>'
        '<rect x="0" y="0" width="920" height="260" rx="12" fill="url(#g)"/>'
        '<rect x="0" y="0" width="220" height="8" fill="#D4AF6A"/>'
        '<rect x="220" y="0" width="700" height="8" fill="#38BDF8"/>'
        '<circle cx="835" cy="90" r="140" fill="none" stroke="#93C5FD" stroke-opacity="0.14" stroke-width="1.5"/>'
        '<circle cx="835" cy="90" r="95" fill="none" stroke="#D4AF6A" stroke-opacity="0.18" stroke-width="1.2"/>'
        f'<rect x="34" y="34" width="{min(520, max(220, len(tag_esc) * 14))}" height="28" rx="14" fill="#FFFFFF" fill-opacity="0.16"/>'
        f'<text x="48" y="53" fill="#FDE68A" font-size="13" font-weight="700" font-family="PingFang SC,Microsoft YaHei,sans-serif">{tag_esc}</text>'
        f'<text x="34" y="122" fill="#FFFFFF" font-size="25" font-weight="800" font-family="PingFang SC,Microsoft YaHei,sans-serif">{t_esc}</text>'
        f'<text x="34" y="162" fill="#DBEAFE" font-size="13.5" font-family="PingFang SC,Microsoft YaHei,sans-serif">{s_esc}</text>'
        f'<line x1="34" y1="204" x2="886" y2="204" stroke="#FFFFFF" stroke-opacity="0.22" stroke-width="1"/>'
        f'<text x="34" y="232" fill="#CBD5E1" font-size="12" font-family="PingFang SC,Microsoft YaHei,sans-serif">生成日期：{gen_date} ｜ 公开专利与工商股权多维交叉核验</text>'
        '</svg>'
    )


def _d_add_figure(doc: docx.Document, title: str, png_bytes: bytes) -> None:
    tbl = doc.add_table(rows=2, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _d_set_tbl_borders(tbl, border_hex="CBD5E1")
    r0, r1 = tbl.rows[0], tbl.rows[1]
    r0._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    r1._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    c0, c1 = r0.cells[0], r1.cells[0]
    c0.width = Cm(17.2)
    c1.width = Cm(17.2)
    _d_set_shading(c0, _D_LIGHT)
    _d_set_margins(c0, top=55, bottom=55, left=100, right=100)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(0)
    p0.paragraph_format.keep_with_next = True
    _d_run(p0, title, size=9.0, bold=True, color=_D_NAVY)
    _d_set_shading(c1, "FFFFFF")
    _d_set_margins(c1, top=70, bottom=70, left=70, right=70)
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(0)
    p1.add_run().add_picture(io.BytesIO(png_bytes), width=Cm(16.2))
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _d_append_clean_appendix(doc: docx.Document, payload: Mapping[str, Any], mode: str) -> None:
    """Append clean institutional bottom appendix (ONLY 口径与边界 + 指标口径与专业术语注释)."""
    _, ext_on = _resolve_patent_switches(payload)
    cal = _extract_caliber(payload)
    cal_raw = payload.get("caliber") or {}
    attn_txt = sanitize_scope_copy(cal_raw.get("limit") or cal["attention_text"])
    if not attn_txt or attn_txt.strip() in ("-", "—", "无", "暂无"):
        attn_txt = (
            "公开专利检索与统计记录用于前期研判与 FTO 初筛，正式法律意见及缴费核对请结合官方登记簿与独立权利要求书复核。"
            if (mode != "enterprise" or ext_on)
            else "公开专利检索与统计记录用于前期研判与 FTO 初筛，正式法律意见请结合官方登记簿与独立权利要求书复核。"
        )
    _d_heading(doc, "附录一：口径与边界", "明确本次分析的数据范围、公开参考依据及阅读与使用边界")
    _d_table(
        doc,
        ["口径项", "详细说明"],
        [
            ["数据范围", cal["data_scope"]],
            ["参考依据", cal["reference_basis"]],
            ["需要注意的点", attn_txt],
        ],
        [3.4, 13.8],
    )
    _d_heading(doc, "附录二：指标口径与专业术语注释", "便于管理层、研发及知产法务团队统一解读本专报统计口径")
    _d_table(
        doc,
        ["专业术语", "定义与业务含义"],
        [[t, d] for t, d in _get_scenario_glossary(mode, payload)],
        [4.2, 13.0],
    )


def _ipc_domain_desc(code: str) -> str:
    raw = str(code or "").strip().upper()
    if not raw or raw == "-":
        return "综合技术领域"
    p4 = raw[:4]
    if p4 in _IPC4_LABELS:
        return _IPC4_LABELS[p4]
    sec_map = {
        "A": "人类生活必需与医药健康",
        "B": "作业运输与成型制造",
        "C": "化学材料与冶金工艺",
        "D": "纺织造纸材料",
        "E": "固定建筑物与工程结构",
        "F": "机械工程、照明与热控",
        "G": "物理测试、计算与算法控制",
        "H": "电学、电池与电子半导体",
    }
    return sec_map.get(raw[:1], "其他细分技术方向")


def _cluster_patent_themes(records: Sequence[Mapping[str, Any]]) -> List[Tuple[str, str, int, str]]:
    """Derive transparent technical cluster distribution from patent titles when IPC codes are absent."""
    buckets = [
        ("动力电池与电化学储能", "电池 / 电芯 / 极片 / 电解液 / 隔膜 / 模组 / 储能", ("电池", "电芯", "正极", "负极", "电解", "隔膜", "模组", "储能", "极片", "固态")),
        ("电驱电机与功率半导体", "电机 / 电控 / 逆变 / IGBT / 半导体 / 芯片 / 功率", ("电机", "电驱", "逆变", "半导体", "芯片", "功率", "碳化硅", "电路", "变换器", "驱动")),
        ("整车架构、底盘与热管理", "车辆 / 车体 / 底盘 / 悬架 / 制动 / 空调 / 热管理", ("车辆", "汽车", "车身", "底盘", "悬架", "制动", "转向", "热管理", "空调", "冷却", "散热", "车门", "座椅")),
        ("智能驾驶、网联与算法控制", "智驾 / 雷达 / 感知 / 控制方法 / 神经网络 / 升级", ("驾驶", "感知", "雷达", "控制", "算法", "神经网络", "系统", "终端", "通信", "监测", "升级", "轨道", "列车")),
        ("基础材料、化工与制造工艺", "复合材料 / 合金 / 制备 / 焊接 / 涂布 / 模具 / 设备", ("制备", "材料", "合金", "树脂", "镀", "焊接", "工艺", "模具", "工装", "装置", "设备", "封装")),
    ]
    counts: Dict[str, int] = {b[0]: 0 for b in buckets}
    other = 0
    total = 0
    for r in records:
        name = str(r.get("专利名称") or r.get("patentName") or "").strip()
        if not name or name == "-":
            continue
        total += 1
        matched = False
        for lbl, _, kws in buckets:
            if any(k in name for k in kws):
                counts[lbl] += 1
                matched = True
                break
        if not matched:
            other += 1
    out: List[Tuple[str, str, int, str]] = []
    if total == 0:
        return out
    for lbl, kw_desc, _ in buckets:
        c = counts[lbl]
        if c > 0:
            out.append((lbl, kw_desc, c, f"{c / total * 100:.1f}%"))
    if other > 0:
        out.append(("外观造型及其他通用结构", "工业外观设计及其他细分组件", other, f"{other / total * 100:.1f}%"))
    out.sort(key=lambda x: -x[2])
    return out


def build_patent_enterprise_docx(
    payload: Mapping[str, Any],
    output_path: pathlib.Path,
    *,
    flagship_html: str = "",
) -> pathlib.Path:
    """Build bespoke institutional editable Word report (.docx) for `enterprise` mode."""
    from patent_forensics import build_patent_forensics
    from patent_fto_model import build_patent_fto_model

    meta = get_scenario_meta("enterprise")
    ds = payload.get("data_source") or {}
    core = payload.get("core_analysis") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    subj = payload.get("subject") or {}
    target = str(subj.get("enterprise") or subj.get("match_raw") or "目标企业")
    model = core.get("patent_fto") or build_patent_fto_model(payload, dry_run=bool(ds.get("dry_run")))
    forensics = core.get("patent_forensics") or build_patent_forensics(payload, dry_run=bool(ds.get("dry_run")))
    deep_on, ext_on = _resolve_patent_switches(payload)
    fkpis = forensics.get("summary_kpis") or {}
    own = forensics.get("ownership_breakdown") or {}

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(1.8)
    sec0.bottom_margin = Cm(1.8)
    sec0.left_margin = Cm(1.9)
    sec0.right_margin = Cm(1.9)

    figs = _extract_chart_svgs(flagship_html)
    cover_svg = _build_cover_banner_svg(
        title=f"{target} · {meta['label']}",
        subtitle=__import__("docx_report_kit")._fit_complete_clauses(str(payload.get("abstract") or payload.get("summary") or f"{target} 专利存量结构、研发壁垒与法律状态全景评估"), max_chars=180, end_period=True),
        tag=meta["cover_tag"],
        gen_date=gen_date,
    )
    rast_items: List[Tuple[str, str, int]] = [("_cover", cover_svg, 920)] + [(k, svg, w) for k, _, svg, w in figs]
    png_map = _rasterize_svgs(rast_items)

    # Cover Banner + Metadata
    p_cov = doc.add_paragraph()
    p_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cov.paragraph_format.space_after = Pt(6)
    if "_cover" in png_map:
        p_cov.add_run().add_picture(io.BytesIO(png_map["_cover"]), width=Cm(17.2))
    p_tag = doc.add_paragraph()
    p_tag.paragraph_format.space_after = Pt(6)
    _d_run(p_tag, f"【{meta['cover_tag']}】分析对象：{target} ｜ 生成日期：{gen_date}", size=9.2, bold=True, color=_D_NAVY)

    # Chapter 1: 专利规模、专利授权构成及主要指标总览
    _d_heading(doc, "一、专利规模、专利授权构成及主要指标总览", "量化评估企业累计专利存量、发明含金量与在权有效率（申请与授权严格分列）")
    kpi_rows = [
        [m.get("label"), m.get("value"), m.get("hint") or "-"]
        for m in (payload.get("metrics") or [])
        if isinstance(m, Mapping)
    ]
    if fkpis.get("invention_grant_share_pct") and not any("非申存量" in str(r[0]) for r in kpi_rows):
        kpi_rows.append([
            "发明授权占非申存量比",
            str(fkpis.get("invention_grant_share_pct")),
            f"发明授权 {fkpis.get('invention_grant_count', 0):,} / 授权及外观存量 {fkpis.get('granted_total', 0):,} 件",
        ])
    _d_table(doc, ["核心指标", "当前统计值", "统计口径与业务解读"], kpi_rows, [4.6, 3.6, 9.0])
    if forensics.get("moat_note"):
        _d_callout(doc, "授权专利类型占比", str(forensics.get("moat_note")))
    for key, title, _, _ in figs[:2]:
        if key in png_map:
            _d_add_figure(doc, title, png_map[key])

    # Chapter 2: 发明/实用/外观结构、申请授权走势与核心技术聚类
    _d_heading(doc, "二、专利类型结构、申请授权节奏与核心技术聚类", "透视专利类型组合演变、年度申请/授权公开节奏及 IPC 或核心技术领域聚集")
    type_stat = list(model.get("type_stat") or [])
    type_total = sum(int(r.get("数量") or 0) for r in type_stat) or 1
    type_rows = [
        [
            str(r.get("名称/类型/状态/年份") or "-"),
            f"{int(r.get('数量') or 0):,} 件",
            f"{int(r.get('数量') or 0) / type_total * 100:.1f}%",
            "相关技术领域" if "发明授权" in str(r.get("名称/类型/状态/年份"))
            else ("在途技术储备管线" if "发明申请" in str(r.get("名称/类型/状态/年份"))
                  else ("工程结构与工艺改良" if "实用" in str(r.get("名称/类型/状态/年份")) else "工业设计与产品外观保护")),
        ]
        for r in type_stat
    ]
    _d_table(doc, ["专利类型", "累计件数", "结构占比", "业务价值定位"], type_rows, [3.6, 3.0, 2.4, 8.2])

    for key, title, _, _ in figs[2:4]:
        if key in png_map:
            _d_add_figure(doc, title, png_map[key])

    apply_trend = list(model.get("apply_trend") or [])
    grant_trend = list(model.get("grant_trend") or [])
    if apply_trend:
        g_by_y = {str(r.get("年份")): r for r in grant_trend}
        t_rows = []
        for r in apply_trend[-8:]:
            y = str(r.get("年份") or "-")
            a_inv_app = int(r.get("发明申请") or 0)
            a_inv_lic = int(r.get("发明授权") or 0)
            a_util = int(r.get("实用新型") or 0)
            a_des = int(r.get("外观设计") or 0)
            a_tot = a_inv_app + a_inv_lic + a_util + a_des
            gr = g_by_y.get(y) or {}
            g_tot = sum(int(gr.get(k) or 0) for k in ("发明授权", "实用新型", "外观设计", "发明申请"))
            t_rows.append([y, f"{a_tot:,}", f"{a_inv_app + a_inv_lic:,}", f"{a_util:,}", f"{a_des:,}", f"{g_tot:,}" if gr else "-"])
        _d_table(doc, ["年度", "申请公开合计", "发明类申请", "实用新型", "外观设计", "当年授权公开合计"], t_rows, [2.0, 3.0, 3.0, 2.6, 2.6, 4.0])

    # IPC Core Tech Clusters (or transparent title-based tech clustering when IPC is absent in summary records)
    ipc_dist = list(model.get("ipc_dist") or [])
    if ipc_dist:
        tot_ipc = sum(int(x.get("count") or 0) for x in ipc_dist) or 1
        ipc_rows = [
            [str(x.get("ipc") or "-"), _ipc_domain_desc(str(x.get("ipc") or "")), f"{int(x.get('count') or 0):,} 件", f"{int(x.get('count') or 0) / tot_ipc * 100:.1f}%"]
            for x in ipc_dist[:10]
        ]
        _d_table(doc, ["IPC 核心小类", "技术领域解读", "样本件数", "样本占比"], ipc_rows, [3.0, 7.6, 3.2, 3.4])
    else:
        combined_for_cluster = (
            (
                list(model.get("fee_records") or [])
                + list(model.get("transfer_records") or [])
                + list(model.get("rejection_records") or [])
                + list(model.get("search_records") or [])
            )
            if ext_on
            else list(model.get("search_records") or [])
        )
        clusters = _cluster_patent_themes(combined_for_cluster)
        if clusters:
            _d_table(
                doc,
                ["核心技术聚类方向（样本主题聚类）", "代表性技术关键词", "样本命中件数", "样本占比"],
                [[lbl, kw, f"{cnt:,} 件", pct] for lbl, kw, cnt, pct in clusters],
                [4.6, 7.2, 2.8, 2.6],
            )

    # Chapter 3: 研发协同、发明人/代理机构集中度与权属交易对手核查
    if deep_on:
        _d_heading(doc, "三、研发协同格局、代理机构集中度与权属交易对手核查", "评估独权/联合研发集中度、核心委托代理机构分布及集团内外权属流转特征" if ext_on else "评估独权/联合研发集中度、核心委托代理机构分布及共研方关联归属")
    else:
        _d_heading(doc, "三、研发协同格局与代理机构集中度", "评估独权/联合研发集中度与核心委托代理机构分布特征")
    # Check if inventor field exists in search_records
    inv_counter: Counter[str] = Counter()
    for r in (model.get("search_records") or []):
        raw_inv = r.get("发明人") or r.get("inventor") or r.get("inventors")
        if raw_inv and str(raw_inv).strip() not in ("", "-"):
            for part in re.split(r"[;；,，、]+", str(raw_inv)):
                nm = part.strip()
                if nm:
                    inv_counter[nm] += 1
    agency_note = (
        "高集中度反映 IP 代理管理规范化，需同步考核答辩驳回质量"
        if ext_on
        else "高集中度反映 IP 代理管理规范化，便于评估核心委托服务渠道"
    )
    if deep_on:
        inv_fallback = "公开摘要记录未单列发明人字段，以下以集团关联研发主体协同度替代呈现"
        inv_note = (
            f"已核查权属/流转交易对手 {fkpis.get('probed_counterparties', 0)} 家，其中集团内部关联实体 {fkpis.get('affiliate_counterparties', 0)} 家"
            if ext_on
            else f"已核查联合申请相对方 {fkpis.get('probed_counterparties', 0)} 家，其中集团内部关联实体 {fkpis.get('affiliate_counterparties', 0)} 家"
        )
    else:
        inv_fallback = "公开摘要记录未单列发明人字段，研发主体特征以申请人构成与代理机构分布呈现"
        inv_note = "基于公开专利检索样本的申请人与代理机构字段统计"
    rd_rows = [
        ["权属研发模式（独权 vs 联合研发）", f"独权 {own.get('sole_count', 0)} 件 / 共研 {own.get('joint_count', 0)} 件（共研比 {own.get('joint_ratio_pct', '-')}）", f"主要联合主体：{own.get('top_co_applicants', '-')}"],
        ["主导合作专利代理机构", str(fkpis.get("top_agency") or "-"), agency_note],
        [
            "发明人 / 研发团队集中度",
            "；".join(f"{nm}({cnt}件)" for nm, cnt in inv_counter.most_common(5)) if inv_counter else inv_fallback,
            inv_note,
        ],
    ]
    _d_table(doc, ["研发与 IP 治理维度", "量化结构特征", "业务核查要点"], rd_rows, [4.2, 6.2, 6.8])

    ag_list = list(forensics.get("agency_concentration") or [])
    if ag_list:
        _d_table(
            doc,
            ["核心合作专利代理机构 TOP8", "代理样本件数", "占样本比重"],
            [[a.get("agency"), f"{int(a.get('count') or 0):,} 件", a.get("share_pct")] for a in ag_list[:8]],
            [10.0, 3.6, 3.6],
        )

    cp_list = list(forensics.get("counterparty_matrix") or []) if deep_on else []
    if cp_list:
        _d_table(
            doc,
            ["关联研发/受让/质权对手方" if ext_on else "共同申请对手方", "专利角色", "频次", "关联归属定性", "股权与工商证据链"],
            [[c.get("name"), c.get("ip_role"), c.get("count"), c.get("affiliation"), c.get("evidence_chain")] for c in cp_list[:10]],
            [4.2, 2.5, 1.3, 3.2, 6.0],
        )

    # Chapter 4: 专利法律状态、效期年费与质押登记与变更记录
    if ext_on:
        _d_heading(doc, "四、专利法律状态、年费及质押登记", "核对年费与复审期限，并按登记记录逐件核验质押登记当前状态")
        dual = payload.get("risk_dual_track") or {}
        if isinstance(dual, Mapping) and (dual.get("current_items") or dual.get("historical_items")):
            _d_callout(doc, "按记录日期核查风险", f"切分日期：{dual.get('cutoff_date', '-')} ｜ {dual.get('verdict', '-')}", fill_hex="FEF2F2" if "高" in str(dual.get("verdict")) else _D_LIGHT, border_hex="B91C1C" if "高" in str(dual.get("verdict")) else _D_NAVY)
            r_rows = (
                [["当前存续 / 紧急窗口", x.get("category"), x.get("label")] for x in (dual.get("current_items") or [])]
                + [["历史 / 已结归档", x.get("category"), x.get("label")] for x in (dual.get("historical_items") or [])]
            )
            _d_table(doc, ["时效分层", "风险维度", "量化事实与处置建议"], r_rows, [3.2, 4.2, 9.8])
    else:
        _d_heading(doc, "四、专利法律状态与有效性结构", "统计有效、审查中、失效与失败专利构成，评估存量权利维护质量")

    val_stat = list(model.get("validity_stat") or [])
    if val_stat:
        v_tot = sum(int(r.get("数量") or 0) for r in val_stat) or 1
        _d_table(
            doc,
            ["法律状态", "累计件数", "占可比存量比", "资产状态解读"],
            [
                [
                    str(r.get("有效性") or "-"),
                    f"{int(r.get('数量') or 0):,} 件",
                    f"{int(r.get('数量') or 0) / v_tot * 100:.1f}%",
                    "记录显示权利有效，保护范围需核对权利要求" if str(r.get("有效性")) == "有效"
                    else ("待授权技术储备，关注实审与复审进展" if str(r.get("有效性")) == "审查中"
                          else "已届满、放弃或驳回，退出排他保护池"),
                ]
                for r in val_stat
            ],
            [3.2, 3.0, 2.8, 8.2],
        )

    lr_list = list(forensics.get("lifecycle_risks") or []) if ext_on else []
    if lr_list:
        _d_table(
            doc,
            ["专利状态与相关事项", "涉及记录数", "核查详情与关注要点"],
            [[x.get("category"), f"{int(x.get('count') or 0):,} 条", x.get("detail")] for x in lr_list],
            [4.0, 2.6, 10.6],
        )

    # Chapter 5: 高价值核心专利样本清单
    _d_heading(
        doc,
        "五、高价值核心专利样本与重点在权清单",
        "优先遴选有效发明授权、核心技术转移及重点预警队列中的高价值专利样本" if ext_on else "优先遴选公开检索样本中的有效发明授权与代表性专利清单",
    )
    core_samples: List[List[str]] = []
    seen_app: set[str] = set()
    # 1) Prioritize active granted invention patents from fee_records (richest technical names & CN grant numbers)
    for r in (model.get("fee_records") or [] if ext_on else []):
        if "发明授权" not in str(r.get("patentType") or ""):
            continue
        app_no = str(r.get("patentApplicationNum") or "-")
        if app_no in seen_app:
            continue
        seen_app.add(app_no)
        rem = r.get("patentPaidRemainDateNum")
        note = f"应缴日 {r.get('patentPaidDate') or '-'}（逾期 {abs(int(rem))} 天）" if isinstance(rem, (int, float)) and rem < 0 else f"应缴日 {r.get('patentPaidDate') or '-'}"
        core_samples.append([
            str(r.get("patentName") or "-"),
            app_no,
            str(r.get("patentType") or "-"),
            str(r.get("patentApplicationDate") or "-"),
            str(r.get("calPatentLegalStatus") or "-"),
            note,
        ])
        if len(core_samples) >= 8:
            break
    # 2) Add granted inventions from transfer_records
    for r in (model.get("transfer_records") or [] if ext_on else []):
        if "发明授权" not in str(r.get("patentType") or ""):
            continue
        app_no = str(r.get("patentApplicationNum") or "-")
        if app_no in seen_app:
            continue
        seen_app.add(app_no)
        core_samples.append([
            str(r.get("patentName") or "-"),
            app_no,
            str(r.get("patentType") or "-"),
            str(r.get("patentTransferDate") or "-"),
            "权属转移/协同归集",
            "核心发明权属流转样本",
        ])
        if len(core_samples) >= 13:
            break
    # 3) Add granted inventions & top records from search_records
    sr_sorted = sorted(
        list(model.get("search_records") or []),
        key=lambda x: (0 if "发明授权" in str(x.get("专利类型")) else (1 if "发明" in str(x.get("专利类型")) else (2 if "实用" in str(x.get("专利类型")) else 3))),
    )
    for r in sr_sorted:
        app_no = str(r.get("申请号") or "-")
        if app_no in seen_app:
            continue
        seen_app.add(app_no)
        core_samples.append([
            str(r.get("专利名称") or "-"),
            app_no,
            str(r.get("专利类型") or "-"),
            str(r.get("申请日期") or "-"),
            str(r.get("法律状态") or "-"),
            str(r.get("代理机构") or "-"),
        ])
        if len(core_samples) >= 18:
            break
    _d_table(
        doc,
        ["核心专利名称", "申请号", "类型", "关键日期", "法律状态", "来源/核查备注"],
        core_samples,
        [5.0, 2.8, 1.8, 2.1, 2.5, 3.0],
    )

    # Clean bottom appendix (ONLY 附录一：口径与边界 + 附录二：指标口径与专业术语注释)
    _d_append_clean_appendix(doc, payload, "enterprise")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def build_patent_topic_docx(
    payload: Mapping[str, Any],
    output_path: pathlib.Path,
    *,
    flagship_html: str = "",
) -> pathlib.Path:
    """Build bespoke institutional editable Word report (.docx) for `topic_landscape` mode."""
    from patent_forensics import build_patent_forensics
    from patent_fto_model import build_patent_fto_model

    meta = get_scenario_meta("topic_landscape")
    ds = payload.get("data_source") or {}
    core = payload.get("core_analysis") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    subj = payload.get("subject") or {}
    target = str(subj.get("enterprise") or subj.get("keywords") or subj.get("match_raw") or "技术领域")
    model = core.get("patent_fto") or build_patent_fto_model(payload, dry_run=bool(ds.get("dry_run")))
    forensics = core.get("patent_forensics") or build_patent_forensics(payload, dry_run=bool(ds.get("dry_run")))
    applicants = list(model.get("applicant_leaderboard") or [])
    ipc_dist = list(model.get("ipc_dist") or [])
    records = list(model.get("search_records") or [])
    topic_findings = list(forensics.get("topic_findings") or [])
    val_stat = list(model.get("validity_stat") or [])
    apply_trend = list(model.get("apply_trend") or [])
    fkpis = forensics.get("summary_kpis") or {}

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(1.8)
    sec0.bottom_margin = Cm(1.8)
    sec0.left_margin = Cm(1.9)
    sec0.right_margin = Cm(1.9)

    figs = _extract_chart_svgs(flagship_html)
    cover_svg = _build_cover_banner_svg(
        title=f"「{target}」· {meta['label']}",
        subtitle=__import__("docx_report_kit")._fit_complete_clauses(str(payload.get("abstract") or f"{target} 该领域专利申请态势、头部权属格局与 FTO 阻断专利初筛"), max_chars=180, end_period=True),
        tag=meta["cover_tag"],
        gen_date=gen_date,
    )
    rast_items: List[Tuple[str, str, int]] = [("_cover", cover_svg, 920)] + [(k, svg, w) for k, _, svg, w in figs]
    png_map = _rasterize_svgs(rast_items)

    # Cover Banner + Metadata
    p_cov = doc.add_paragraph()
    p_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cov.paragraph_format.space_after = Pt(6)
    if "_cover" in png_map:
        p_cov.add_run().add_picture(io.BytesIO(png_map["_cover"]), width=Cm(17.2))
    p_tag = doc.add_paragraph()
    p_tag.paragraph_format.space_after = Pt(6)
    _d_run(p_tag, f"【{meta['cover_tag']}】技术领域：{target} ｜ 生成日期：{gen_date}", size=9.2, bold=True, color=_D_NAVY)

    # Chapter 1: 技术领域全景概览与 FTO 初筛核心指标
    _d_heading(doc, "一、技术领域全景概览与 FTO 初筛核心指标", "汇总该领域公开专利规模、有效阻断存量、发明技术壁垒与竞争集中度")
    kpi_rows = [
        [m.get("label"), m.get("value"), m.get("hint") or "-"]
        for m in (payload.get("metrics") or [])
        if isinstance(m, Mapping)
    ]
    _d_table(doc, ["该领域核心指标", "当前统计值", "统计口径与 FTO 含义"], kpi_rows, [4.6, 3.6, 9.0])
    if topic_findings:
        _d_table(
            doc,
            ["分析项目", "关注级别", "量化结论与事实依据", "FTO 与研发立项建议"],
            [[f.get("category"), f.get("severity"), f"{f.get('title', '')}。{f.get('detail', '')}", f.get("action")] for f in topic_findings],
            [2.8, 1.8, 6.8, 5.8],
        )
    for key, title, _, _ in figs[:2]:
        if key in png_map:
            _d_add_figure(doc, title, png_map[key])

    # Chapter 2: 头部专利权人竞争格局与集中度分析
    _d_heading(doc, "二、头部专利权人竞争格局与集中度分析", f"覆盖样本活跃申请主体 {len(applicants)} 家，前三大申请人集中度 CR3 约 {fkpis.get('applicant_cr3_pct', '-')}")
    app_rows = [
        [
            str(idx),
            str(a.get("applicant") or "-"),
            f"{int(a.get('count') or 0)} 件",
            str(a.get("share_pct") or "-"),
            f"{int(a.get('valid') or 0)} 件",
            f"{int(a.get('pending') or 0)} 件",
            f"{int(a.get('invention') or 0)} 件",
            str(a.get("latest_year") or "-"),
        ]
        for idx, a in enumerate(applicants[:15], 1)
    ]
    _d_table(
        doc,
        ["排名", "头部专利权人 / 申请人", "样本件数", "占比", "有效在权", "审查中", "发明型", "最新年"],
        app_rows,
        [1.1, 5.7, 1.8, 1.6, 1.8, 1.8, 1.8, 1.6],
    )
    ag_list = list(forensics.get("agency_concentration") or [])
    if ag_list:
        _d_table(
            doc,
            ["该领域活跃专利代理机构 TOP8", "代理样本件数", "占样本比重"],
            [[a.get("agency"), f"{int(a.get('count') or 0)} 件", a.get("share_pct")] for a in ag_list[:8]],
            [10.0, 3.6, 3.6],
        )

    # Chapter 3: IPC 核心技术热点演进与年度申请态势
    _d_heading(doc, "三、IPC 核心技术热点分布与年度申请演进", "识别高密度研发攻防小类与技术周期活跃度，定位规避设计关键切入点")
    for key, title, _, _ in figs[2:5]:
        if key in png_map:
            _d_add_figure(doc, title, png_map[key])
    if ipc_dist:
        tot_ipc = sum(int(x.get("count") or 0) for x in ipc_dist) or 1
        ipc_rows = [
            [
                str(x.get("ipc") or "-"),
                _ipc_domain_desc(str(x.get("ipc") or "")),
                f"{int(x.get('count') or 0)} 件",
                f"{int(x.get('count') or 0) / tot_ipc * 100:.1f}%",
                "高密度阻断区，立项必查" if idx <= 3 else "重点关联技术分支",
            ]
            for idx, x in enumerate(ipc_dist[:12], 1)
        ]
        _d_table(doc, ["IPC 技术分支", "核心技术领域解读", "出现频次", "占比", "FTO 排查优先级"], ipc_rows, [2.6, 5.6, 2.2, 2.0, 4.8])

    if apply_trend:
        tr_rows = []
        for r in apply_trend[-8:]:
            tot_y = sum(int(r.get(k) or 0) for k in ("发明申请", "发明授权", "实用新型", "外观设计"))
            tr_rows.append([
                str(r.get("年份") or "-"),
                f"{tot_y} 件",
                f"{int(r.get('发明申请') or 0)} 件",
                f"{int(r.get('发明授权') or 0)} 件",
                f"{int(r.get('实用新型') or 0)} 件",
                f"{int(r.get('外观设计') or 0)} 件",
            ])
        _d_table(doc, ["申请年份", "年度样本合计", "发明申请", "发明授权", "实用新型", "外观设计"], tr_rows, [2.4, 3.0, 3.0, 3.0, 2.9, 2.9])

    # Chapter 4: 高风险阻断/FTO 在先专利重点清单
    _d_heading(doc, "四、高风险阻断与 FTO 在先专利重点清单", "按 FTO 阻断优先级排序（优先列出有效在权高风险专利，其次为实质审查在途核心专利）")
    if val_stat:
        v_tot = sum(int(r.get("数量") or 0) for r in val_stat) or 1
        _d_table(
            doc,
            ["FTO 法律状态", "样本件数", "样本占比", "需核对的权利范围"],
            [
                [
                    str(r.get("有效性") or "-"),
                    f"{int(r.get('数量') or 0)} 件",
                    f"{int(r.get('数量') or 0) / v_tot * 100:.1f}%",
                    "高阻断风险：已授权在权，须逐件开展独立权利要求侵权比对" if "有效" in str(r.get("有效性"))
                    else ("中阻断关注：实质审查在途，须跟踪审查意见与授权动态" if "审查" in str(r.get("有效性"))
                          else "低阻断风险：已失效/驳回，可纳入公有技术方案池参考"),
                ]
                for r in val_stat
            ],
            [3.2, 2.4, 2.4, 9.2],
        )

    def _fto_rank(rec: Mapping[str, Any]) -> Tuple[int, str]:
        f_txt = str(rec.get("FTO风险初判") or "")
        dt = str(rec.get("申请日期") or "")
        # Invert date string lexicographically so newest high-priority blocking patents appear first
        inv_dt = "".join(chr(0xFFFF - ord(ch)) for ch in dt) if dt else "zzzz"
        if "高" in f_txt or "重点排查" in f_txt or str(rec.get("有效性分桶")) == "有效":
            return (0, inv_dt)
        if "中" in f_txt or "持续跟踪" in f_txt or str(rec.get("有效性分桶")) == "审查中":
            return (1, inv_dt)
        return (2, inv_dt)

    fto_sorted = sorted(records, key=_fto_rank)
    valid_in_records = sum(
        1 for r in records
        if "高" in str(r.get("FTO风险初判") or "") or "重点排查" in str(r.get("FTO风险初判") or "") or str(r.get("有效性分桶")) == "有效"
    )
    fto_limit = min(len(fto_sorted), max(40, min(valid_in_records, 45)))
    fto_slice = fto_sorted[:fto_limit]
    fto_rows = [
        [
            str(r.get("专利名称") or "-"),
            str(r.get("申请号") or "-"),
            str(r.get("申请人") or "-"),
            str(r.get("专利类型") or r.get("类型") or "-"),
            str(r.get("IPC分类号") or "-"),
            str(r.get("申请日期") or "-"),
            str(r.get("法律状态") or "-"),
            str(r.get("FTO风险初判") or "-"),
        ]
        for r in fto_slice
    ]
    if fto_rows:
        valid_covered = min(valid_in_records, len(fto_rows))
        cov_txt = (
            f"完整覆盖样本内全部 {valid_in_records} 件有效在权高阻断专利"
            if valid_in_records > 0 and valid_in_records <= len(fto_rows)
            else f"优先覆盖样本内 {valid_covered}/{valid_in_records} 件有效在权高阻断专利"
        )
        p_fto_note = doc.add_paragraph()
        p_fto_note.paragraph_format.space_before = Pt(2)
        p_fto_note.paragraph_format.space_after = Pt(4)
        p_fto_note.paragraph_format.keep_with_next = True
        _d_run(
            p_fto_note,
            f"下表按 FTO 侵权阻断优先级与最新申请日排序，列示高关注代表在先专利前 {len(fto_rows)} 件"
            f"（{cov_txt}，该领域总样本共 {len(records):,} 件；全量 {len(records):,} 件逐件清单及交互检索见配套 Excel 初筛台账与交互看板）。",
            size=8.3,
            color=_D_MUTED,
        )
    _d_table(
        doc,
        ["高关注在先专利名称", "申请号", "申请人", "类型", "主力 IPC", "申请日", "法律状态", "FTO 初判"],
        fto_rows,
        [3.5, 2.3, 2.3, 1.4, 2.1, 1.7, 1.9, 2.0],
    )

    # Chapter 5: 规避设计（Design-Around）、交叉许可与研发立项建议
    _d_heading(doc, "五、规避设计（Design-Around）、许可策略与立项建议", "结合该领域权属结构、主力 IPC 壁垒与法律状态分桶制定可执行知产应对路径")
    top3_apps = "、".join(str(a.get("applicant") or "") for a in applicants[:3] if a.get("applicant")) or "该领域头部申请人"
    uni_apps = [str(a.get("applicant") or "") for a in applicants if any(k in str(a.get("applicant") or "") for k in ("大学", "学院", "研究院", "实验室", "研究所"))]
    uni_txt = "、".join(uni_apps[:3]) if uni_apps else "该领域高校与科研院所"
    top_ipcs = "、".join(str(x.get("ipc") or "") for x in ipc_dist[:3] if x.get("ipc")) or "主力 IPC 分支"
    valid_cnt = int(fkpis.get("valid_count") or 0)
    pend_cnt = int(fkpis.get("pending_count") or 0)
    inact_cnt = int(fkpis.get("inactive_count") or 0)

    rec_rows = [
        [
            "P0 · 有效阻断专利权利要求比对",
            f"聚焦样本内 {valid_cnt} 件有效在权专利（重点覆盖 {top3_apps}），组织专利代理师按独立权利要求逐项拆分技术特征，出具正式 FTO 侵权风险评估表。",
            "阻断核心产品上市前的实质侵权隐患",
        ],
        [
            "P0 · 主力 IPC 规避设计（Design-Around）",
            f"针对高频聚集小类（{top_ipcs}），在研发立项阶段即避开头部权属人的核心材料配方/工艺参数区间，通过替代组分或差异化结构路径形成自主外围防御包。",
            "降低底层专利墙封锁，构建自有专利壁垒",
        ],
        [
            "P1 · 交叉许可与高校产学研受让",
            f"对难以绕开的底层基础专利，评估与头部企业开展交叉许可可行性；同时重点接洽 {uni_txt} 等高有效率学术主体，探索专利独占/普通许可或联合攻关转化。",
            "以较低商务成本补齐核心基础专利短板",
        ],
        [
            "P1 · 在途审查跟踪与潜艇专利季度预警",
            f"对 {pend_cnt} 件审查中在途专利建立季度法律状态追踪与公众意见/无效预案；同步梳理 {inact_cnt} 件已失效/驳回方案纳入公有技术参考库，并警惕近 18 个月未公开申请窗口。",
            "提前化解潜艇专利突发授权冲击",
        ],
    ]
    _d_table(doc, ["战略优先级与应对方向", "后续安排（基于本该领域实测格局）", "预期风控与研发成效"], rec_rows, [4.2, 8.6, 4.4])

    # Clean bottom appendix (ONLY 附录一：口径与边界 + 附录二：指标口径与专业术语注释)
    _d_append_clean_appendix(doc, payload, "topic_landscape")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def build_patent_scenario_docx(
    payload: Mapping[str, Any],
    output_path: pathlib.Path,
    *,
    flagship_html: str = "",
) -> pathlib.Path:
    mode = resolve_scenario_mode(payload)
    if mode == "enterprise":
        return build_patent_enterprise_docx(payload, output_path, flagship_html=flagship_html)
    if mode == "topic_landscape":
        return build_patent_topic_docx(payload, output_path, flagship_html=flagship_html)
    meta = get_scenario_meta(mode)
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    subj = payload.get("subject") or {}
    target = str(subj.get("enterprise") or subj.get("match_raw") or "目标企业")

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(1.8)
    sec0.bottom_margin = Cm(1.8)
    sec0.left_margin = Cm(1.9)
    sec0.right_margin = Cm(1.9)

    # Batch rasterize cover banner + all ECharts SVGs in ONE Playwright session
    figs = _extract_chart_svgs(flagship_html)
    cover_svg = _build_cover_banner_svg(
        title=f"{target} · {meta['label']}",
        subtitle=__import__("docx_report_kit")._fit_complete_clauses(str(payload.get("abstract") or ""), max_chars=180, end_period=True),
        tag=meta["cover_tag"],
        gen_date=gen_date,
    )
    rast_items: List[Tuple[str, str, int]] = [("_cover", cover_svg, 920)] + [(k, svg, w) for k, _, svg, w in figs]
    png_map = _rasterize_svgs(rast_items)

    # Top Cover Header + Metadata
    p_cov = doc.add_paragraph()
    p_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cov.paragraph_format.space_after = Pt(6)
    if "_cover" in png_map:
        p_cov.add_run().add_picture(io.BytesIO(png_map["_cover"]), width=Cm(17.2))
    p_tag = doc.add_paragraph()
    p_tag.paragraph_format.space_after = Pt(6)
    _d_run(p_tag, f"【{meta['cover_tag']}】分析对象：{target} ｜ 生成日期：{gen_date}", size=9.2, bold=True, color=_D_NAVY)

    # The shared opening section already presents the findings.
    _d_heading(doc, "一、主要指标", "申请、授权和当前权利状态按各自的统计范围列示")

    # Metrics Table
    _d_table(
        doc,
        ["核心量化指标", "当前值", "统计口径说明"],
        [[m.get("label"), m.get("value"), m.get("hint")] for m in (payload.get("metrics") or [])],
        [4.2, 4.2, 8.8],
    )

    # Risk Dual Track
    dual = payload.get("risk_dual_track") or {}
    if isinstance(dual, Mapping) and (dual.get("current_items") or dual.get("historical_items")):
        _d_heading(doc, "二、风险时效分层（近期事项与历史记录）", f"切分点：{dual.get('cutoff_date', '-')} ｜ {dual.get('verdict', '-')}")
        r_rows = (
            [["当前存续/紧急", x.get("category"), x.get("label")] for x in (dual.get("current_items") or [])]
            + [["历史/已结归档", x.get("category"), x.get("label")] for x in (dual.get("historical_items") or [])]
        )
        _d_table(doc, ["时效分层", "风险维度", "事实与说明"], r_rows, [3.0, 4.2, 10.0])

    # Scenario-Specific Chapters + Embedded Retina Figures
    if mode == "ip_audit":
        ia = (payload.get("core_analysis") or {}).get("ip_audit") or {}
        fa = ia.get("fee_audit") or {}
        ta = ia.get("transfer_audit") or {}
        ra = ia.get("rejection_audit") or {}
        pa = ia.get("pledge_audit") or {}

        fee_chart_count = 0 if fa.get("total_upstream", 0) is None and not fa.get("sample_count") else 2
        _d_heading(doc, "三、年费续期倒计时与失效专利审计", f"实采队列 {fa.get('sample_count', 0):,} / 上游 {display_fee_queue_total(fa.get('total_upstream', 0))}")
        for key, title, _, _ in figs[:fee_chart_count]:
            if key in png_map:
                _d_add_figure(doc, title, png_map[key])
        _d_table(
            doc,
            ["四级紧迫度分档", "合计件数", "占比", "发明授权", "实用新型", "外观设计"],
            [[x["tier"], x["count"], x["share_pct"], x["inv_lic"], x["utility"], x["design"]] for x in (fa.get("tier4_rows") or [])],
            [5.2, 2.4, 2.2, 2.4, 2.5, 2.5],
        )
        _d_table(
            doc,
            ["倒计时", "专利名称", "申请号", "类型", "应缴日期", "法律状态"],
            [[x["剩余天数"], x["专利名称"], x["申请号"], x["专利类型"], x["应缴日期"], x["法律状态"]] for x in (fa.get("records") or [])[:15]],
            [2.4, 5.4, 3.0, 1.8, 2.1, 2.5],
        )

        _d_heading(doc, "四、专利转让流向、驳回复审与质押核查", f"累计转让 {ta.get('total_upstream', 0):,} 件｜驳回 {ra.get('total_upstream', 0)} 件｜质押 {pa.get('total_upstream', 0)} 条")
        for key, title, _, _ in figs[fee_chart_count:]:
            if key in png_map:
                _d_add_figure(doc, title, png_map[key])
        deep_on_ia, _ = _resolve_patent_switches(payload)
        cp_ia = list(ta.get("counterparty_matrix") or []) if deep_on_ia else []
        if deep_on_ia and cp_ia:
            _d_table(
                doc,
                ["高频对手方名称", "角色", "频次", "关联定性", "工商证据链"],
                [[c.get("name"), c.get("ip_role"), c.get("count"), c.get("affiliation"), c.get("evidence_chain")] for c in cp_ia[:10]],
                [4.2, 2.5, 1.4, 3.1, 6.0],
            )
        _d_table(
            doc,
            ["驳回代理机构 TOP8", "样本驳回件数", "样本占比"],
            [[a["agency"], a["count"], a["share_pct"]] for a in (ra.get("agency_distribution") or [])[:8]],
            [10.2, 3.5, 3.5],
        )
    else:
        pc = (payload.get("core_analysis") or {}).get("peer_compare") or {}
        peers = list(pc.get("peers") or [])
        ipc_m = list(pc.get("ipc_matrix") or [])
        p_names = [p["short_name"] for p in peers]

        _d_heading(doc, "三、多企专利规模、质量与 10 年走势对标", f"对标企业：{pc.get('full_label', target)}")
        for key, title, _, _ in figs[:4]:
            if key in png_map:
                _d_add_figure(doc, title, png_map[key])
        _d_table(
            doc,
            ["企业简称", "专利总数", "发明授权", "实用新型", "外观", "发明型占比", "专利有效率", "峰值年"],
            [[p["short_name"], f"{p['total_patents']:,}", f"{p['inv_lic']:,}", f"{p['utility']:,}", f"{p['design']:,}", f"{p['invention_share_pct']:.1f}%", f"{p['validity_rate_pct']:.1f}%", p["peak_app_year"]] for p in peers],
            [2.6, 2.2, 2.2, 2.2, 1.8, 2.1, 2.1, 2.0],
        )

        _d_heading(doc, "四、IPC 技术路线分化与资产运营横向对标", "对比研发主航道 IPC 聚集度及转让/年费/驳回/质押运营表现")
        for key, title, _, _ in figs[4:6]:
            if key in png_map:
                _d_add_figure(doc, title, png_map[key])
        _d_table(
            doc,
            ["IPC小类", "技术领域解读"] + p_names,
            [[row["ipc4"], row["domain"]] + [f"{row['per_peer'].get(pn, {}).get('count', 0)}件 ({row['per_peer'].get(pn, {}).get('share_pct', 0.0):.1f}%)" for pn in p_names] for row in ipc_m[:8]],
            [2.0, 4.6] + [round(10.6 / max(1, len(p_names)), 2)] * len(p_names),
        )
        _d_table(
            doc,
            ["企业简称", "披露转让条数", "待缴年费队列", "驳回总量", "质押（关注组/历史组）", "核心技术路线"],
            [[p["short_name"], f"{p['transfer_total']:,}", display_fee_queue_total(p["fee_queue_total"], suffix=""), f"{p['rejection_total']:,}", f"{p['pledge_active']}/{p['pledge_historical']}", p["route_summary"][:42]] for p in peers],
            [2.4, 2.2, 2.4, 2.0, 2.4, 5.8],
        )

    # Clean bottom appendix (ONLY 附录一：口径与边界 + 附录二：指标口径与专业术语注释)
    _d_append_clean_appendix(doc, payload, mode)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


# --------------------------------------------------------------------------- #
# 5. Executive IM Markdown Brief (`ip_audit` & `compare`)
# --------------------------------------------------------------------------- #

def render_patent_scenario_brief_md(payload: Mapping[str, Any]) -> str:
    mode = resolve_scenario_mode(payload)
    meta = get_scenario_meta(mode)
    subj = payload.get("subject") or {}
    target = str(subj.get("enterprise") or subj.get("match_raw") or meta["label"])
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    cal = _extract_caliber(payload)
    cal_raw = payload.get("caliber") or {}
    hyg = _extract_hygiene_summary(payload)
    attn_txt = sanitize_scope_copy(cal_raw.get("limit") or cal["attention_text"])

    lines: List[str] = [
        f"# {meta['brief_prefix']} · {target}",
        "",
        "## 一、核心决策研判",
        "",
    ]
    for c in (payload.get("executive_highlights") or []):
        lines.append(f"- **【{sanitize_scope_copy(c.get('tag'))}】{sanitize_scope_copy(c.get('title'))}**：{highlight_conclusion_markdown(c.get('body'))}")

    lines.extend([
        "",
        "## 二、核心量化指标一览",
        "",
        "| 指标 | 数值 | 口径说明 |",
        "| --- | --- | --- |",
    ])
    for m in (payload.get("metrics") or []):
        lines.append(f"| **{sanitize_scope_copy(m.get('label'))}** | `{sanitize_scope_copy(m.get('value'))}` | {sanitize_scope_copy(m.get('hint'))} |")

    if mode == "ip_audit":
        ia = (payload.get("core_analysis") or {}).get("ip_audit") or {}
        fa = ia.get("fee_audit") or {}
        ta = ia.get("transfer_audit") or {}
        ra = ia.get("rejection_audit") or {}
        pa = ia.get("pledge_audit") or {}
        lines.extend([
            "",
            "## 三、年费续期紧迫度四级分档",
            "",
            "| 紧迫度分档 | 合计件数 | 占比 | 发明授权 | 实用新型 | 外观设计 |",
            "| --- | ---: | ---: | ---: | ---: | ---: |",
        ])
        for x in (fa.get("tier4_rows") or []):
            lines.append(f"| {x['tier']} | {x['count']:,} | {x['share_pct']} | {x['inv_lic']:,} | {x['utility']:,} | {x['design']:,} |")
        lines.extend([
            "",
            "## 四、专利转让流向与代理机构驳回要点",
            "",
            f"- **转让内外部结构**：累计转让 `{ta.get('total_upstream', 0):,}` 件，近样本 `{ta.get('sample_count', 0)}` 件中集团内部流转约 **{ta.get('internal_share_pct', 0):.1f}%**（{ta.get('internal_count', 0)} 件），外部第三方交易 **{ta.get('external_count', 0)} 件**。",
            f"- **驳回代理集中度 Top 3**：" + ("；".join(f"「{a['agency']}」{a['count']} 件（{a['share_pct']}）" for a in (ra.get("agency_distribution") or [])[:3]) or "暂无"),
            f"- **质押时效分层**：关注组质押 `{pa.get('active_count', 0)}` 条，历史组质押 `{pa.get('historical_count', 0)}` 条（累计 `{pa.get('total_upstream', 0)}` 条）。",
        ])
    else:
        pc = (payload.get("core_analysis") or {}).get("peer_compare") or {}
        peers = list(pc.get("peers") or [])
        lines.extend([
            "",
            "## 三、多企专利核心指标横向对标",
            "",
            "| 企业简称 | 专利总数 | 发明授权 | 实用新型 | 发明型占比 | 专利有效率 | 转让总量 | 待缴年费队列 | 质押（关注组/历史组） |",
            "| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | :---: |",
        ])
        for p in peers:
            lines.append(
                f"| **{p['short_name']}** | {p['total_patents']:,} | {p['inv_lic']:,} | {p['utility']:,} | {p['invention_share_pct']:.1f}% | {p['validity_rate_pct']:.1f}% | {p['transfer_total']:,} | {display_fee_queue_total(p['fee_queue_total'], suffix='')} | {p['pledge_active']}/{p['pledge_historical']} |"
            )
        lines.extend(["", "## 四、各企业主打 IPC 技术路线分化", ""])
        for p in peers:
            lines.append(f"- **{p['short_name']}**：{p['route_summary']}（10 年峰值申请年：{p['peak_app_year']} 年，{p['peak_app_count']:,} 件）")

    dual = payload.get("risk_dual_track") or {}
    if isinstance(dual, Mapping) and (dual.get("current_items") or dual.get("historical_items")):
        lines.extend([
            "",
            "## 五、风险时效分层（近期事项与历史记录）",
            "",
            f"- **综合研判**：{dual.get('verdict', '-')}（窗口切分点：{dual.get('cutoff_date', '-')}）",
        ])
        cur = dual.get("current_items") or []
        hist = dual.get("historical_items") or []
        lines.append("- **当前存续 / 紧急窗口**：" + ("；".join(str(x.get("label") or "") for x in cur[:5]) if cur else "未检出当前紧急风险"))
        lines.append("- **历史 / 已结归档**：" + ("；".join(str(x.get("label") or "") for x in hist[:5]) if hist else "未检出历史风险归档"))

    lines.extend([
        "",
        "## 六、口径与边界",
        "",
        f"- **数据范围**：{highlight_conclusion_markdown(cal['data_scope'])}",
        f"- **参考依据**：{cal['reference_basis']}",
        f"- **需要注意的点**：{attn_txt}",
        "",
        "## 七、数据问题发现以及处理方式",
        "",
        f"- **核查总览**：{highlight_conclusion_markdown(hyg['summary_text'])}",
    ])
    for it in hyg["findings"]:
        lines.append(f"- **{it.get('问题类型', '-')}**：{highlight_conclusion_markdown(it.get('发现情况', '-'))} → 处理方式：{highlight_conclusion_markdown(it.get('处理方式', '-'))}")

    lines.extend(["", "## 八、指标口径与专业术语注释", ""])
    for term, defn in _get_scenario_glossary(mode, payload):
        lines.append(f"- **{term}**：{defn}")
    lines.extend([
        "",
        "---",
        f"注：完整交互看板、离线矢量图表、A4 排版 PDF、多 Sheet Excel 台账与可编辑 Word 专报请查看同目录文件（生成日期：{gen_date}）。",
    ])
    return sanitize_scope_copy("\n".join(lines).rstrip() + "\n")
