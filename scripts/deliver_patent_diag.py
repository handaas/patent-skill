#!/usr/bin/env python3
"""Offline interactive Patent Portfolio, Topic Track Landscape & FTO Screening Board HTML generator."""
from __future__ import annotations

import html
import json
import pathlib
from typing import Any, Dict, List, Mapping

from patent_fto_model import build_patent_fto_model
from patent_forensics import build_patent_forensics
from static_charts import embed_static_charts


def _esc(val: Any) -> str:
    return html.escape("" if val is None else str(val), quote=True)


def _chart_block(title: str, chart_type: str, spec: Dict[str, Any]) -> str:
    spec_json = html.escape(json.dumps(spec, ensure_ascii=False), quote=True)
    return (
        '<div class="chart-card">'
        f'<div class="panel-title">{_esc(title)}</div>'
        f'<div class="chart-canvas" data-chart="{_esc(chart_type)}" data-spec="{spec_json}"></div>'
        '</div>'
    )


def _render_topic_landscape_html(payload: Mapping[str, Any], model: Mapping[str, Any], forensics: Mapping[str, Any]) -> str:
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""

    applicants = list(model.get("applicant_leaderboard") or [])
    type_stat = list(model.get("type_stat") or [])
    val_stat = list(model.get("validity_stat") or [])
    apply_trend = list(model.get("apply_trend") or [])
    ipc_dist = list(model.get("ipc_dist") or [])
    records = list(model.get("search_records") or [])
    topic_findings = list(forensics.get("topic_findings") or [])

    charts: List[str] = []
    if applicants:
        top_a = applicants[:10][::-1]
        charts.append(
            _chart_block(
                "头部申请人专利排行 TOP10（样本件数）",
                "bar",
                {"type": "bar", "orient": "h", "names": [str(a["applicant"]) for a in top_a], "values": [int(a["count"]) for a in top_a]},
            )
        )
    if type_stat:
        charts.append(
            _chart_block(
                "该领域专利类型构成（样本件数）",
                "pie",
                {"type": "pie", "donut": True, "data": [{"name": str(r.get("名称/类型/状态/年份")), "value": int(r.get("数量") or 0)} for r in type_stat]},
            )
        )
    if val_stat:
        charts.append(
            _chart_block(
                "样本专利法律状态分布",
                "bar",
                {"type": "bar", "orient": "v", "names": [str(r.get("有效性")) for r in val_stat], "values": [float(r.get("数量") or 0) for r in val_stat]},
            )
        )
    if apply_trend:
        totals = [
            sum(int(r.get(k) or 0) for k in ("发明申请", "发明授权", "实用新型", "外观设计"))
            for r in apply_trend
        ]
        charts.append(
            _chart_block(
                "该领域样本年度专利申请走势",
                "line",
                {
                    "type": "line",
                    "area": True,
                    "x": [str(r.get("年份")) for r in apply_trend],
                    "series": [{"name": "年度申请量", "data": totals}],
                },
            )
        )
    if ipc_dist:
        top_i = ipc_dist[:10][::-1]
        charts.append(
            _chart_block(
                "核心 IPC 技术分支分布 TOP10（件数）",
                "bar",
                {"type": "bar", "orient": "h", "names": [str(x["ipc"]) for x in top_i], "values": [int(x["count"]) for x in top_i]},
            )
        )
    if not charts:
        charts.append(
            _chart_block(
                "技术领域专利检索状态",
                "gauge",
                {"type": "gauge", "value": 0, "max": 100, "level": "当前检索条件暂无命中专利"},
            )
        )
    charts_html = f'<div class="chart-grid">{"".join(charts)}</div>'

    kpi_html = "".join(
        f'<div class="kpi"><div class="kl">{_esc(k["label"])}</div>'
        f'<div class="kv">{_esc(k["value"])}</div>'
        f'<div class="kh">{_esc(k["hint"])}</div></div>'
        for k in model.get("kpis") or []
    )

    findings_html = ""
    if topic_findings:
        tf_tr = "".join(
            f'<tr><td><span class="badge">{_esc(f.get("category"))}</span></td><td><strong>{_esc(f.get("title"))}</strong></td>'
            f'<td>{_esc(f.get("severity"))}</td><td>{_esc(f.get("detail"))}</td><td>{_esc(f.get("action"))}</td></tr>'
            for f in topic_findings
        )
        findings_html = (
            '<section class="card"><div class="panel-title">技术领域竞争态势与 FTO 初筛结果</div>'
            f'<table><thead><tr><th>分析维度</th><th>量化结论</th><th>关注级别</th><th>事实依据</th><th>FTO 与研发建议</th></tr></thead><tbody>{tf_tr}</tbody></table></section>'
        )

    app_rows = "".join(
        f'<tr><td>{idx}</td><td><strong>{_esc(a["applicant"])}</strong></td><td><strong>{a["count"]}</strong></td>'
        f'<td>{_esc(a["share_pct"])}</td><td>{a["valid"]}</td><td>{a["pending"]}</td><td>{a["invention"]}</td><td>{_esc(a["latest_year"])}</td></tr>'
        for idx, a in enumerate(applicants, 1)
    ) or '<tr><td colspan="8" style="color:#64748b;">当前样本未汇总申请人榜单。</td></tr>'

    types_opt = sorted({str(r.get("专利类型") or "") for r in records if r.get("专利类型") and r.get("专利类型") != "-"})
    fto_opt = sorted({str(r.get("FTO风险初判") or "") for r in records if r.get("FTO风险初判") and r.get("FTO风险初判") != "-"})
    init_rows_list: List[str] = []
    for idx_r, r in enumerate(records):
        extra_cls = ' class="row-extra"' if idx_r >= 25 else ''
        init_rows_list.append(
            f'<tr{extra_cls}><td><strong>{_esc(r.get("专利名称"))}</strong></td>'
            f'<td><code>{_esc(r.get("申请号"))}</code></td>'
            f'<td>{_esc(r.get("申请人"))}</td>'
            f'<td><span class="badge">{_esc(r.get("专利类型"))}</span></td>'
            f'<td><code>{_esc(r.get("IPC分类号"))}</code></td>'
            f'<td>{_esc(r.get("申请日期"))}</td>'
            f'<td>{_esc(r.get("法律状态"))}</td>'
            f'<td><span class="badge">{_esc(r.get("FTO风险初判"))}</span></td></tr>'
        )
    init_rows = "".join(init_rows_list) or '<tr><td colspan="8" style="color:#64748b;">当前未返回逐件专利检索明细。</td></tr>'
    fold_btn_html = (
        f'<div class="fold-bar"><span id="patShownTip" class="fold-tip">默认展示前 25 条，共 {len(records)} 条</span>'
        f'<button class="btn-mini" id="btnFoldPat" data-open="0" data-total="{len(records)}" data-limit="25" type="button">展开全部 {len(records)} 条</button></div>'
        if len(records) > 25 else ""
    )

    pat_json = json.dumps({"subject": model.get("subject_name"), "records": records}, ensure_ascii=False).replace("</", "<\\/")

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(model.get('subject_name'))} · 专利分布与 FTO 初筛看板</title>
<style>
:root{{--bg:#f4f7fb;--card:#fff;--ink:#0f172a;--muted:#475569;--navy:#0b3768;--accent:#0284c7;--border:#dbe3ef;--amber-bg:#fef3c7;--amber-fg:#92400e;--badge:#e8f1fa;--badge-fg:#0b3768;}}
body.theme-dark{{--bg:#0b1220;--card:#111a2e;--ink:#e2e8f0;--muted:#94a3b8;--navy:#1e3a5f;--accent:#38bdf8;--border:#24324d;--amber-bg:#3b2d12;--amber-fg:#fcd34d;--badge:#1b2c48;--badge-fg:#93c5fd;}}
*{{box-sizing:border-box;}}body{{margin:0;background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;line-height:1.55;}}
.topbar{{background:var(--navy);color:#fff;padding:18px 28px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;}}
.topbar h1{{margin:0;font-size:20px;}} .topbar .sub{{font-size:12px;opacity:.85;margin-top:4px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}
.btn{{border:1px solid rgba(255,255,255,.3);background:rgba(255,255,255,.12);color:#fff;padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;}}
.wrap{{max-width:1280px;margin:0 auto;padding:20px;display:flex;flex-direction:column;gap:16px;}}
.notice{{background:var(--amber-bg);color:var(--amber-fg);border-left:4px solid #d97706;padding:10px 14px;border-radius:8px;font-size:12.5px;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px;}}
.kpi{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px;}}
.kl{{font-size:12px;color:var(--muted);}}.kv{{font-size:21px;font-weight:700;color:var(--navy);margin:4px 0;}}body.theme-dark .kv{{color:var(--accent);}}.kh{{font-size:11.5px;color:var(--muted);}}
.card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:16px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:10px;border-bottom:2px solid var(--border);padding-bottom:6px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:16px;}}
.chart-card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px;}}
.chart-canvas{{width:100%;height:300px;}}
.filter-bar{{display:flex;gap:12px;flex-wrap:wrap;align-items:end;margin-bottom:10px;}}
.fgroup{{display:flex;flex-direction:column;gap:4px;min-width:150px;}} .fgroup label{{font-size:11.5px;color:var(--muted);}}
select,input{{padding:6px 9px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:12px;}}
table{{width:100%;border-collapse:collapse;font-size:12px;}} th{{background:var(--navy);color:#fff;text-align:left;padding:8px 10px;}}
td{{padding:8px 10px;border-bottom:1px solid var(--border);vertical-align:top;}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11px;font-weight:600;}}
.row-extra{{display:none;}}
.fold-bar{{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-top:10px;padding-top:8px;border-top:1px dashed var(--border);}}
.fold-tip{{font-size:11.5px;color:var(--muted);}}
.btn-mini{{border:1px solid var(--border);background:var(--bg);color:var(--ink);padding:5px 12px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn-mini:hover{{background:var(--navy);color:#fff;border-color:var(--navy);}}
@media print{{.actions,.filter-bar,.fold-bar{{display:none !important;}} .row-extra{{display:table-row !important;}}}}
</style>
</head>
<body>
<header class="topbar">
  <div>
    <h1>「{_esc(model.get('subject_name'))}」· 专利分布与 FTO 初筛看板</h1>
    <div class="sub">纳入分析样本：{len(records)} 件 ｜ 覆盖申请人：{len(applicants)} 家 ｜ 核心 IPC 分支：{len(ipc_dist)} 项 ｜ 离线自包含</div>
  </div>
  <div class="actions">
    <button class="btn" id="btnTheme" type="button">切换显示主题</button>
    <button class="btn" id="btnCsv" type="button">导出专利初筛 CSV</button>
    <button class="btn" onclick="window.print()" type="button">打印视图</button>
  </div>
</header>
<main class="wrap">
  <div class="notice"><strong>专利实施自由（FTO）初筛范围：</strong>{_esc(model.get('fto_disclaimer'))}</div>
  <div class="kpi-grid">{kpi_html}</div>
  {charts_html}
  {findings_html}
  <section class="card">
    <div class="panel-title">样本主要申请人（按专利件数排序）</div>
    <div style="overflow-x:auto;">
      <table>
        <thead><tr><th>排名</th><th>申请人名称</th><th>样本专利数</th><th>样本占比</th><th>有效在权</th><th>审查中</th><th>发明型件数</th><th>最新申请年</th></tr></thead>
        <tbody>{app_rows}</tbody>
      </table>
    </div>
  </section>
  <section class="card">
    <div class="panel-title">该领域专利实施自由（FTO）初筛清单（<span id="patCnt">{len(records)}</span> 件）</div>
    <div class="filter-bar">
      <div class="fgroup"><label>专利类型</label><select id="fTyp"><option value="">全部类型</option>{"".join(f"<option value='{_esc(t)}'>{_esc(t)}</option>" for t in types_opt)}</select></div>
      <div class="fgroup"><label>FTO 初判</label><select id="fSt"><option value="">全部初判</option>{"".join(f"<option value='{_esc(s)}'>{_esc(s)}</option>" for s in fto_opt)}</select></div>
      <div class="fgroup" style="flex:1;"><label>关键词过滤</label><input id="fKw" type="text" placeholder="专利名称、申请号、申请人、IPC..."></div>
    </div>
    <div style="overflow-x:auto;">
      <table>
        <thead><tr><th>专利名称</th><th>申请号</th><th>申请人</th><th>类型</th><th>IPC分类号</th><th>申请日期</th><th>法律状态</th><th>FTO风险初判</th></tr></thead>
        <tbody id="patBody">{init_rows}</tbody>
      </table>
    </div>
    {fold_btn_html}
  </section>
</main>
<script>
const PAT_DATA = {pat_json};
(function(){{
  const fTyp=document.getElementById('fTyp'), fSt=document.getElementById('fSt'), fKw=document.getElementById('fKw'), tbody=document.getElementById('patBody');
  const foldBtn=document.getElementById('btnFoldPat'), foldTip=document.getElementById('patShownTip');
  const FOLD_LIMIT=25;
  let isExpanded=false;
  function esc(s){{return String(s??'').replace(/[&<>"]/g,c=>({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}}[c]));}}
  function render(){{
    const typ=fTyp.value, st=fSt.value, kw=fKw.value.trim().toLowerCase();
    const filtering=!!(typ||st||kw);
    const rows=PAT_DATA.records.filter(r=>{{
      if(typ && r['专利类型']!==typ) return false;
      if(st && r['FTO风险初判']!==st) return false;
      if(kw && !(String(r['专利名称']||'')+' '+String(r['申请号']||'')+' '+String(r['申请人']||'')+' '+String(r['IPC分类号']||'')).toLowerCase().includes(kw)) return false;
      return true;
    }});
    document.getElementById('patCnt').textContent=rows.length;
    const showAll=filtering||isExpanded;
    tbody.innerHTML=rows.length ? rows.map((r,idx)=>{{
      const extra=(!showAll && idx>=FOLD_LIMIT) ? ' class="row-extra"' : '';
      return '<tr'+extra+'><td><strong>'+esc(r['专利名称'])+'</strong></td><td><code>'+esc(r['申请号'])+'</code></td><td>'+esc(r['申请人'])+'</td><td><span class="badge">'+esc(r['专利类型'])+'</span></td><td><code>'+esc(r['IPC分类号'])+'</code></td><td>'+esc(r['申请日期'])+'</td><td>'+esc(r['法律状态'])+'</td><td><span class="badge">'+esc(r['FTO风险初判'])+'</span></td></tr>';
    }}).join('') : '<tr><td colspan="8" style="color:#64748b;">当前筛选条件下无专利记录。</td></tr>';
    if(foldBtn){{
      if(filtering || rows.length<=FOLD_LIMIT){{
        foldBtn.style.display='none';
        if(foldTip) foldTip.textContent='当前命中 '+rows.length+' 条';
      }}else{{
        foldBtn.style.display='inline-block';
        foldBtn.setAttribute('data-open', isExpanded ? '1' : '0');
        foldBtn.textContent=isExpanded ? ('收起至前 '+FOLD_LIMIT+' 条') : ('展开全部 '+rows.length+' 条');
        if(foldTip) foldTip.textContent=isExpanded ? ('已展开全部 '+rows.length+' 条') : ('默认展示前 '+FOLD_LIMIT+' 条，共 '+rows.length+' 条');
      }}
    }}
  }}
  if(foldBtn){{
    foldBtn.addEventListener('click',function(){{ isExpanded=!isExpanded; render(); }});
  }}
  fTyp.addEventListener('input',render); fSt.addEventListener('input',render); fKw.addEventListener('input',render);
  document.getElementById('btnTheme').onclick=()=>document.body.classList.toggle('theme-dark');
  document.getElementById('btnCsv').onclick=()=>{{
    const head=['专利名称','申请号','公开/公告号','申请人','专利类型','IPC分类号','申请日期','法律状态','FTO风险初判','代理机构'];
    const lines=[head.join(',')].concat(PAT_DATA.records.map(r=>head.map(k=>'"'+String(r[k]??'').replace(/"/g,'""')+'"').join(',')));
    const blob=new Blob(['\\uFEFF'+lines.join('\\n')],{{type:'text/csv;charset=utf-8;'}});
    const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=(PAT_DATA.subject||'技术领域')+'_专利FTO初筛台账.csv'; a.click();
  }};
}})();
</script>
<script>{vendor_js}</script>
<script>
(function(){{
  if(typeof echarts==='undefined'||typeof handaasChartOption!=='function') return;
  document.querySelectorAll('.chart-frame').forEach(function(frame){{
    var el=frame.querySelector('.chart-canvas'); if(!el) return;
    try{{var spec=JSON.parse(el.getAttribute('data-spec')||'{{}}');var opt=handaasChartOption(spec);if(!opt)return;var ch=echarts.init(el,null,{{renderer:'svg'}});ch.setOption(opt);frame.setAttribute('data-chart-state','ready');var st=frame.querySelector('.chart-status');if(st)st.textContent='交互视图已就绪';}}catch(e){{}}
  }});
}})();
</script>
</body>
</html>"""
    return embed_static_charts(html_doc, vendor_path)


def render_patent_diag_html(payload: Mapping[str, Any]) -> str:
    """Render standalone offline interactive Patent FTO Screening & Topic Landscape Board HTML."""
    core = payload.get("core_analysis") or {}
    model = core.get("patent_fto") or build_patent_fto_model(
        payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
    )
    forensics = core.get("patent_forensics") or build_patent_forensics(
        payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
    )
    if model.get("mode") == "topic_landscape":
        return _render_topic_landscape_html(payload, model, forensics)

    fkpis = forensics.get("summary_kpis") or {}
    ds_enabled = (payload.get("data_source") or {}).get("enabled_modules") or {}
    deep_on = bool(
        forensics.get("deep_probe_enabled")
        if "deep_probe_enabled" in forensics
        else ds_enabled.get("deep_probe_enabled", True)
    )
    ext_on = bool(
        forensics.get("extended_enabled")
        if "extended_enabled" in forensics
        else ds_enabled.get("extended_enabled", True)
    )
    own = forensics.get("ownership_breakdown") or {}
    ag_rows_html = "".join(
        f'<tr><td>{_esc(a.get("agency"))}</td><td>{a.get("count", 0)} 件</td><td>{_esc(a.get("share_pct"))}</td></tr>'
        for a in (forensics.get("agency_concentration") or [])[:6]
    ) or '<tr><td colspan="3" style="color:#64748b;">样本未返回专利代理机构信息。</td></tr>'
    if deep_on:
        cp_rows_html = "".join(
            f'<tr><td><strong>{_esc(c.get("name"))}</strong></td><td>{_esc(c.get("ip_role"))}</td>'
            f'<td>{c.get("count", 1)}</td><td><span class="badge">{_esc(c.get("affiliation"))}</span></td>'
            f'<td>{_esc(c.get("evidence_chain"))}</td></tr>'
            for c in (forensics.get("counterparty_matrix") or [])[:12]
        ) or '<tr><td colspan="5" style="color:#64748b;">样本中暂未发现外部联合申请人、受让人或质权交易方。</td></tr>'
        cp_kpi_card = f'<div style="border:1px solid var(--border);border-radius:8px;padding:10px;"><div style="font-size:11px;color:var(--muted);">专利交易/共研相对方核查</div><div style="font-size:16px;font-weight:700;color:var(--accent);">已探 {fkpis.get("probed_counterparties", 0)} / 关联 {fkpis.get("affiliate_counterparties", 0)}</div><div style="font-size:11px;color:var(--muted);">区分内部集团划转与外部转化</div></div>'
        cp_table = f'<div style="overflow-x:auto;"><table><thead><tr><th>{"共研/受让/质权方" if ext_on else "共同申请方"}</th><th>角色</th><th>次数</th><th>关联定性</th><th>穿透证据链</th></tr></thead><tbody>{cp_rows_html}</tbody></table></div>'
    else:
        cp_kpi_card = ""
        cp_table = ""
    if ext_on:
        ext_kpi_card = f'<div style="border:1px solid var(--border);border-radius:8px;padding:10px;"><div style="font-size:11px;color:var(--muted);">质押 / 转让 / 驳回信号</div><div style="font-size:16px;font-weight:700;color:#d97706;">{fkpis.get("pledge_transfer_alerts", 0)} 条</div><div style="font-size:11px;color:var(--muted);">核心代理：{_esc(fkpis.get("top_agency", "-"))}</div></div>'
    else:
        ext_kpi_card = f'<div style="border:1px solid var(--border);border-radius:8px;padding:10px;"><div style="font-size:11px;color:var(--muted);">主导专利代理机构</div><div style="font-size:16px;font-weight:700;color:var(--navy);">{_esc(fkpis.get("top_agency", "-"))}</div><div style="font-size:11px;color:var(--muted);">基于基础专利检索样本统计</div></div>'
    if deep_on and ext_on:
        f_title = "深度专利排查：发明授权含金量 · 代理机构集中度 · 权属与关联方流转核查"
    elif deep_on:
        f_title = "深度专利排查：发明授权含金量 · 代理机构集中度 · 共研方关联核查"
    elif ext_on:
        f_title = "深度专利排查：发明授权含金量 · 代理机构集中度 · 生命周期风险"
    else:
        f_title = "深度专利排查：发明授权含金量 · 代理机构集中度 · 研发独立性"
    forensic_panel_html = f"""
  <section class="card">
    <div class="panel-title">{f_title}</div>
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;margin-bottom:10px;">
      <div style="border:1px solid var(--border);border-radius:8px;padding:10px;"><div style="font-size:11px;color:var(--muted);">发明授权占非申存量比</div><div style="font-size:16px;font-weight:700;color:var(--navy);">{_esc(fkpis.get('invention_grant_share_pct', '-'))}</div><div style="font-size:11px;color:var(--muted);">发明授权 {fkpis.get('invention_grant_count', 0)} / 授权及外观 {fkpis.get('granted_total', 0)}</div></div>
      <div style="border:1px solid var(--border);border-radius:8px;padding:10px;"><div style="font-size:11px;color:var(--muted);">联合研发比例（独权/共研）</div><div style="font-size:16px;font-weight:700;color:var(--navy);">{_esc(own.get('joint_ratio_pct', '-'))}</div><div style="font-size:11px;color:var(--muted);">独权 {own.get('sole_count', 0)} / 共研 {own.get('joint_count', 0)} 件</div></div>
      {ext_kpi_card}
      {cp_kpi_card}
    </div>
    <div style="font-size:12px;color:var(--muted);margin-bottom:10px;">{_esc(forensics.get('moat_note'))}</div>
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(360px,1fr));gap:12px;">
      <div style="overflow-x:auto;"><table><thead><tr><th>合作代理机构</th><th>代理件数</th><th>样本占比</th></tr></thead><tbody>{ag_rows_html}</tbody></table></div>
      {cp_table}
    </div>
  </section>"""
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""

    type_stat = list(model.get("type_stat") or [])
    val_stat = list(model.get("validity_stat") or [])
    apply_trend = list(model.get("apply_trend") or [])
    grant_trend = list(model.get("grant_trend") or [])
    records = list(model.get("search_records") or [])

    charts: List[str] = []
    if type_stat:
        charts.append(
            _chart_block(
                "专利类型累计分布（件）",
                "pie",
                {"type": "pie", "donut": True, "data": [{"name": str(r.get("名称/类型/状态/年份")), "value": int(r.get("数量") or 0)} for r in type_stat]},
            )
        )
    if val_stat:
        charts.append(
            _chart_block(
                "专利法律状态（不含程序性状态）",
                "bar",
                {"type": "bar", "orient": "v", "names": [str(r.get("有效性")) for r in val_stat], "values": [float(r.get("数量") or 0) for r in val_stat]},
            )
        )
    if apply_trend:
        series_names = [k for k in ("发明申请", "发明授权", "实用新型", "外观设计") if any(k in r for r in apply_trend)]
        if series_names:
            charts.append(
                _chart_block(
                    "分类型年度专利申请走势",
                    "line",
                    {
                        "type": "line",
                        "x": [str(r.get("年份")) for r in apply_trend],
                        "series": [{"name": s, "data": [float(r.get(s) or 0) for r in apply_trend]} for s in series_names],
                    },
                )
            )
    if grant_trend:
        g_series = [k for k in ("发明授权", "实用新型", "外观设计", "发明申请") if any(k in r for r in grant_trend)]
        if g_series:
            charts.append(
                _chart_block(
                    "分类型年度专利授权公开走势",
                    "line",
                    {
                        "type": "line",
                        "x": [str(r.get("年份")) for r in grant_trend],
                        "series": [{"name": s, "data": [float(r.get(s) or 0) for r in grant_trend]} for s in g_series],
                    },
                )
            )
    if not charts:
        qr = (payload.get("data_source") or {}).get("quality_report") or {}
        cov = int(qr.get("coverage_pct") or 0)
        pop, tot = qr.get("populated_sections", 0), qr.get("total_sections", 0)
        charts.append(
            _chart_block(
                "专利维度证据覆盖度（公开初筛不替代权利要求比对）",
                "gauge",
                {"type": "gauge", "value": cov, "max": 100, "level": f"覆盖 {cov}%（{pop}/{tot} 节）"},
            )
        )
    charts_html = f'<div class="chart-grid">{"".join(charts)}</div>'

    types_opt = sorted({str(r.get("专利类型") or "") for r in records if r.get("专利类型") and r.get("专利类型") != "-"})
    status_opt = sorted({str(r.get("法律状态") or "") for r in records if r.get("法律状态") and r.get("法律状态") != "-"})
    init_rows = "".join(
        f'<tr><td><strong>{_esc(r.get("专利名称"))}</strong></td>'
        f'<td><code>{_esc(r.get("申请号"))}</code></td>'
        f'<td><span class="badge">{_esc(r.get("专利类型"))}</span></td>'
        f'<td>{_esc(r.get("申请日期"))}</td>'
        f'<td>{_esc(r.get("法律状态"))}</td>'
        f'<td>{_esc(r.get("申请人"))}</td>'
        f'<td>{_esc(r.get("代理机构"))}</td></tr>'
        for r in records
    ) or '<tr><td colspan="7" style="color:#64748b;">当前未返回逐件专利检索明细。</td></tr>'

    pat_json = json.dumps({"subject": model.get("subject_name"), "records": records}, ensure_ascii=False).replace("</", "<\\/")

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(model.get('subject_name'))} · 专利技术组合与FTO初筛看板</title>
<style>
:root{{--bg:#f4f7fb;--card:#fff;--ink:#0f172a;--muted:#475569;--navy:#0b3768;--accent:#0284c7;--border:#dbe3ef;--amber-bg:#fef3c7;--amber-fg:#92400e;--badge:#e8f1fa;--badge-fg:#0b3768;}}
body.theme-dark{{--bg:#0b1220;--card:#111a2e;--ink:#e2e8f0;--muted:#94a3b8;--navy:#1e3a5f;--accent:#38bdf8;--border:#24324d;--amber-bg:#3b2d12;--amber-fg:#fcd34d;--badge:#1b2c48;--badge-fg:#93c5fd;}}
*{{box-sizing:border-box;}}body{{margin:0;background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;line-height:1.55;}}
.topbar{{background:var(--navy);color:#fff;padding:18px 28px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;}}
.topbar h1{{margin:0;font-size:20px;}} .topbar .sub{{font-size:12px;opacity:.85;margin-top:4px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}
.btn{{border:1px solid rgba(255,255,255,.3);background:rgba(255,255,255,.12);color:#fff;padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;}}
.wrap{{max-width:1280px;margin:0 auto;padding:20px;display:flex;flex-direction:column;gap:16px;}}
.notice{{background:var(--amber-bg);color:var(--amber-fg);border-left:4px solid #d97706;padding:10px 14px;border-radius:8px;font-size:12.5px;}}
.card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:16px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:10px;border-bottom:2px solid var(--border);padding-bottom:6px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:16px;}}
.chart-card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px;}}
.chart-canvas{{width:100%;height:300px;}}
.filter-bar{{display:flex;gap:12px;flex-wrap:wrap;align-items:end;margin-bottom:10px;}}
.fgroup{{display:flex;flex-direction:column;gap:4px;min-width:150px;}} .fgroup label{{font-size:11.5px;color:var(--muted);}}
select,input{{padding:6px 9px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:12px;}}
table{{width:100%;border-collapse:collapse;font-size:12px;}} th{{background:var(--navy);color:#fff;text-align:left;padding:8px 10px;}}
td{{padding:8px 10px;border-bottom:1px solid var(--border);vertical-align:top;}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11px;font-weight:600;}}
.row-extra{{display:none;}}
.fold-bar{{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-top:10px;padding-top:8px;border-top:1px dashed var(--border);}}
.fold-tip{{font-size:11.5px;color:var(--muted);}}
.btn-mini{{border:1px solid var(--border);background:var(--bg);color:var(--ink);padding:5px 12px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn-mini:hover{{background:var(--navy);color:#fff;border-color:var(--navy);}}
@media print{{.actions,.filter-bar,.fold-bar{{display:none !important;}} .row-extra{{display:table-row !important;}}}}
</style>
</head>
<body>
<header class="topbar">
  <div>
    <h1>{_esc(model.get('subject_name'))} · 专利技术组合与 FTO 初筛诊断看板</h1>
    <div class="sub">逐件检索样本：{len(records)} 条 ｜ {f"扩展探测（质押/缴费/转让/驳回）：{sum(int(x['count']) for x in (model.get('ext_counts') or []))} 条" if ext_on else "基础专利统计与法律状态初筛"}</div>
  </div>
  <div class="actions">
    <button class="btn" id="btnTheme" type="button">切换显示主题</button>
    <button class="btn" id="btnCsv" type="button">导出专利检索 CSV</button>
    <button class="btn" onclick="window.print()" type="button">打印 / 存PDF</button>
  </div>
</header>
<main class="wrap">
  <div class="notice"><strong>专利实施自由（FTO）初筛范围：</strong>{_esc(model.get('fto_disclaimer'))}</div>
  {charts_html}
  {forensic_panel_html}
  <section class="card">
    <div class="panel-title">专利检索与 FTO 人工初筛台账（<span id="patCnt">{len(records)}</span> 条）</div>
    <div class="filter-bar">
      <div class="fgroup"><label>专利类型</label><select id="fTyp"><option value="">全部类型</option>{"".join(f"<option value='{_esc(t)}'>{_esc(t)}</option>" for t in types_opt)}</select></div>
      <div class="fgroup"><label>法律状态</label><select id="fSt"><option value="">全部状态</option>{"".join(f"<option value='{_esc(s)}'>{_esc(s)}</option>" for s in status_opt)}</select></div>
      <div class="fgroup" style="flex:1;"><label>关键词过滤</label><input id="fKw" type="text" placeholder="专利名称、申请号、代理机构..."></div>
    </div>
    <div style="overflow-x:auto;">
      <table>
        <thead><tr><th>专利名称</th><th>申请号</th><th>类型</th><th>申请日期</th><th>法律状态</th><th>申请人</th><th>代理机构</th></tr></thead>
        <tbody id="patBody">{init_rows}</tbody>
      </table>
    </div>
  </section>
</main>
<script>
const PAT_DATA = {pat_json};
(function(){{
  const fTyp=document.getElementById('fTyp'), fSt=document.getElementById('fSt'), fKw=document.getElementById('fKw'), tbody=document.getElementById('patBody');
  function esc(s){{return String(s??'').replace(/[&<>"]/g,c=>({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}}[c]));}}
  function render(){{
    const typ=fTyp.value, st=fSt.value, kw=fKw.value.trim().toLowerCase();
    const rows=PAT_DATA.records.filter(r=>{{
      if(typ && r['专利类型']!==typ) return false;
      if(st && r['法律状态']!==st) return false;
      if(kw && !(String(r['专利名称']||'')+' '+String(r['申请号']||'')+' '+String(r['代理机构']||'')).toLowerCase().includes(kw)) return false;
      return true;
    }});
    document.getElementById('patCnt').textContent=rows.length;
    tbody.innerHTML=rows.length ? rows.map(r=>'<tr><td><strong>'+esc(r['专利名称'])+'</strong></td><td><code>'+esc(r['申请号'])+'</code></td><td><span class="badge">'+esc(r['专利类型'])+'</span></td><td>'+esc(r['申请日期'])+'</td><td>'+esc(r['法律状态'])+'</td><td>'+esc(r['申请人'])+'</td><td>'+esc(r['代理机构'])+'</td></tr>').join('') : '<tr><td colspan="7" style="color:#64748b;">当前筛选条件下无专利记录。</td></tr>';
  }}
  fTyp.addEventListener('input',render); fSt.addEventListener('input',render); fKw.addEventListener('input',render);
  document.getElementById('btnTheme').onclick=()=>document.body.classList.toggle('theme-dark');
  document.getElementById('btnCsv').onclick=()=>{{
    const head=['专利名称','申请号','专利类型','申请日期','法律状态','申请人','代理机构'];
    const lines=[head.join(',')].concat(PAT_DATA.records.map(r=>head.map(k=>'"'+String(r[k]??'').replace(/"/g,'""')+'"').join(',')));
    const blob=new Blob(['\\uFEFF'+lines.join('\\n')],{{type:'text/csv;charset=utf-8;'}});
    const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=(PAT_DATA.subject||'企业')+'_专利FTO初筛台账.csv'; a.click();
  }};
}})();
</script>
<script>{vendor_js}</script>
<script>
(function(){{
  if(typeof echarts==='undefined'||typeof handaasChartOption!=='function') return;
  document.querySelectorAll('.chart-frame').forEach(function(frame){{
    var el=frame.querySelector('.chart-canvas'); if(!el) return;
    try{{var spec=JSON.parse(el.getAttribute('data-spec')||'{{}}');var opt=handaasChartOption(spec);if(!opt)return;var ch=echarts.init(el,null,{{renderer:'svg'}});ch.setOption(opt);frame.setAttribute('data-chart-state','ready');var st=frame.querySelector('.chart-status');if(st)st.textContent='交互视图已就绪';}}catch(e){{}}
  }});
}})();
</script>
</body>
</html>"""
    return embed_static_charts(html_doc, vendor_path)
