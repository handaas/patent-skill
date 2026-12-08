#!/usr/bin/env python3
"""Generate Patent Portfolio, Topic Track Landscape & FTO Screening Excel Workbook (.xlsx)."""
from __future__ import annotations

import math
import pathlib
import unicodedata
from typing import Any, List, Mapping, Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from patent_fto_model import build_patent_fto_model
from patent_forensics import build_patent_forensics


_NAVY_FILL = PatternFill("solid", fgColor="FF0B3768")
_WHITE_FILL = PatternFill("solid", fgColor="FFFFFFFF")
_ZEBRA_FILL = PatternFill("solid", fgColor="FFF8FBFF")
_RED_FILL = PatternFill("solid", fgColor="FFFEE2E2")
_AMBER_FILL = PatternFill("solid", fgColor="FFFEF3C7")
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


def _vw(text: str) -> float:
    return sum(2.05 if unicodedata.east_asian_width(ch) in ("W", "F") else 1.0 for ch in text)


def _lines(text: str, width: float) -> int:
    if not text:
        return 1
    usable = max(8.0, width - 2.5)
    return max(1, sum(max(1, math.ceil((_vw(ln) * 1.08) / usable)) for ln in str(text).split("\n")))


def _excel_safe(val: Any) -> Any:
    if val in (None, "", [], {}):
        return "-"
    if isinstance(val, (bool, int, float, str)):
        return val
    if isinstance(val, Mapping):
        for k in ("name", "title", "label", "text", "enterprise", "value"):
            v = val.get(k)
            if v not in (None, "", [], {}):
                return _excel_safe(v)
        parts = [f"{k}: {_excel_safe(v)}" for k, v in val.items() if v not in (None, "", [], {})]
        return "；".join(parts) if parts else "-"
    if isinstance(val, (list, tuple, set)):
        parts = [str(_excel_safe(x)) for x in val if x not in (None, "", [], {})]
        return "、".join(parts) if parts else "-"
    return str(val)


def _banner(ws, max_col: int, title: str, subtitle: str) -> int:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = _TITLE_FONT
    c1.alignment = Alignment(vertical="center")
    c2 = ws.cell(2, 1, subtitle)
    c2.font = _MUTED_FONT
    c2.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 24
    return 4


def _table(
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
    ws.row_dimensions[start_row].height = 26
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
        c = ws.cell(start_row, idx, h)
        c.fill = _NAVY_FILL
        c.font = _HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDER
    if not rows:
        ws.merge_cells(start_row=start_row + 1, start_column=1, end_row=start_row + 1, end_column=len(headers))
        c = ws.cell(start_row + 1, 1, "当前未返回明细记录。")
        c.fill = _ZEBRA_FILL
        c.font = _MUTED_FONT
        for idx in range(1, len(headers) + 1):
            ws.cell(start_row + 1, idx).border = _BORDER
        ws.row_dimensions[start_row + 1].height = 24
        return start_row + 3

    cur = start_row + 1
    for r_i, row in enumerate(rows):
        zebra = r_i % 2 == 1
        max_ln = 1
        for c_i, val in enumerate(row, start=1):
            safe_val = _excel_safe(val)
            cell = ws.cell(cur, c_i, safe_val)
            sval = str(safe_val)
            if sval.startswith("重点排查"):
                cell.fill = _RED_FILL
                cell.font = _RED_FONT
            elif sval.startswith("持续跟踪"):
                cell.fill = _AMBER_FILL
                cell.font = _AMBER_FONT
            elif sval.startswith("低风险"):
                cell.fill = _GREEN_FILL
                cell.font = _GREEN_FONT
            else:
                cell.fill = _ZEBRA_FILL if zebra else _WHITE_FILL
                cell.font = _BOLD_FONT if c_i == 1 else _BODY_FONT
            horiz = "center" if c_i in center_cols else ("right" if isinstance(safe_val, (int, float)) and not isinstance(safe_val, bool) else "left")
            cell.alignment = Alignment(horizontal=horiz, vertical="top" if c_i in wrap_cols else "center", wrap_text=(c_i in wrap_cols))
            cell.border = _BORDER
            if c_i in wrap_cols:
                max_ln = max(max_ln, _lines(str(cell.value), widths[c_i - 1]))
        ws.row_dimensions[cur].height = max(22, min(110, max_ln * 15 + 8))
        cur += 1
    return cur + 1


def _build_topic_landscape_workbook(payload: Mapping[str, Any], model: Mapping[str, Any], forensics: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    wb = openpyxl.Workbook()

    # Sheet 1: 技术赛道全景总览
    ws1 = wb.active
    ws1.title = "技术赛道全景总览"
    r = _banner(ws1, 3, f"「{model['subject_name']}」· 技术赛道专利全景与 FTO 初筛总览", model["fto_disclaimer"])
    ws1.cell(r, 1, "一、技术赛道核心指标").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["指标名称", "当前值", "口径说明"],
        [[k["label"], k["value"], k["hint"]] for k in (model.get("kpis") or [])],
        [24, 24, 56],
        wrap_cols={3},
    )
    ws1.cell(r, 1, "二、专利类型与 FTO 有效性分桶").font = _SEC_FONT
    t_rows = [[x.get("名称/类型/状态/年份"), x.get("数量"), "专利类型构成"] for x in (model.get("type_stat") or [])]
    v_rows = [[x.get("有效性"), x.get("数量"), "FTO 法律有效性分桶"] for x in (model.get("validity_stat") or [])]
    r = _table(ws1, r + 1, ["分类/有效性维度", "样本件数", "统计属性"], t_rows + v_rows, [26, 16, 48], center_cols={2})
    ws1.cell(r, 1, "三、技术赛道态势与 FTO 初筛结论").font = _SEC_FONT
    tf_rows = [
        [f"[{f.get('severity')}] {f.get('category')}", f"{f.get('title')}；{f.get('detail')}", f.get("action")]
        for f in (forensics.get("topic_findings") or [])
    ]
    _table(ws1, r + 1, ["维度", "客观依据与结论", "FTO 与研发建议"], tf_rows, [24, 48, 48], wrap_cols={2, 3})
    ws1.freeze_panes = "A6"

    # Sheet 2: 逐件检索与FTO核验 (up to 50 patents)
    ws2 = wb.create_sheet("逐件检索与FTO核验")
    records = list(model.get("search_records") or [])
    r2 = _banner(ws2, 11, f"「{model['subject_name']}」· 赛道专利逐件 FTO 初筛台账（{len(records)} 件）", "可在 K 列切换人工 FTO 复核结论（公开法律状态初判不替代权利要求比对）。")
    sr_rows = [
        [
            x.get("专利名称"), x.get("申请号"), x.get("公开/公告号"), x.get("申请人"),
            x.get("专利类型"), x.get("IPC分类号"), x.get("申请日期"), x.get("法律状态"),
            x.get("FTO风险初判"), x.get("代理机构"), "待复核",
        ]
        for x in records
    ]
    _table(
        ws2, r2,
        ["专利名称", "申请号", "公开/公告号", "申请人", "专利类型", "IPC分类号", "申请日期", "法律状态", "FTO风险初判", "代理机构", "人工FTO复核"],
        sr_rows,
        [32, 18, 16, 26, 12, 22, 13, 18, 18, 22, 15],
        wrap_cols={1, 4, 6, 10},
        center_cols={2, 3, 5, 7, 9, 11},
    )
    if sr_rows:
        dv = DataValidation(type="list", formula1='"待复核,高危阻断,需规避设计,无冲突风险,公有可借鉴"', allow_blank=True)
        ws2.add_data_validation(dv)
        dv.add(f"K5:K{4 + len(sr_rows)}")
    ws2.freeze_panes = "A5"

    # Sheet 3: 头部申请人竞争榜单
    ws3 = wb.create_sheet("头部申请人竞争榜单")
    apps = list(model.get("applicant_leaderboard") or [])
    r3 = _banner(ws3, 8, f"「{model['subject_name']}」· 头部申请人竞争梯队榜单", f"共统计前 {len(apps)} 家活跃申请主体（按样本件数与有效在权件数降序）")
    _table(
        ws3, r3,
        ["排名", "申请人名称", "样本专利数", "样本占比", "有效在权件数", "审查中件数", "发明型件数", "最新申请年"],
        [[i, a["applicant"], a["count"], a["share_pct"], a["valid"], a["pending"], a["invention"], a["latest_year"]] for i, a in enumerate(apps, 1)],
        [8, 36, 14, 12, 14, 12, 12, 12],
        wrap_cols={2},
        center_cols={1, 3, 4, 5, 6, 7, 8},
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: 年度申请与IPC技术分支
    ws4 = wb.create_sheet("年度申请与IPC技术分支")
    r4 = _banner(ws4, 5, f"「{model['subject_name']}」· 样本年度申请趋势与核心 IPC 技术分支", "近一年受 18 个月公开滞后影响，数据以当前公开样本为准")
    ws4.cell(r4, 1, "一、样本年度专利申请趋势（分类型）").font = _SEC_FONT
    app_rows = [[x.get("年份"), x.get("发明申请"), x.get("发明授权"), x.get("实用新型"), x.get("外观设计")] for x in (model.get("apply_trend") or [])]
    r4 = _table(ws4, r4 + 1, ["年份", "发明申请", "发明授权", "实用新型", "外观设计"], app_rows, [14, 16, 16, 16, 16], center_cols={1, 2, 3, 4, 5})
    ws4.cell(r4, 1, "二、核心 IPC 技术分支分布 TOP12").font = _SEC_FONT
    ipc_rows = [[x["ipc"], x["count"], x["share_pct"], "样本涉及该技术分支专利数", ""] for x in (model.get("ipc_dist") or [])]
    _table(ws4, r4 + 1, ["IPC 技术分支", "样本件数", "样本占比", "说明", ""], ipc_rows, [18, 14, 14, 34, 10], center_cols={1, 2, 3})
    ws4.freeze_panes = "A5"

    # Sheet 5: 法律状态与代理机构分布
    ws5 = wb.create_sheet("法律状态与代理机构分布")
    r5 = _banner(ws5, 3, f"「{model['subject_name']}」· 细粒度法律状态与赛道活跃代理机构", "基于当前检索样本汇总")
    ws5.cell(r5, 1, "一、细粒度法律状态分布").font = _SEC_FONT
    st_rows = [[x.get("名称/类型/状态/年份"), x.get("数量"), "原始公开法律状态"] for x in (model.get("status_stat") or [])]
    r5 = _table(ws5, r5 + 1, ["法律状态", "样本件数", "说明"], st_rows, [38, 14, 32], wrap_cols={1}, center_cols={2})
    ws5.cell(r5, 1, "二、赛道活跃专利代理机构排行").font = _SEC_FONT
    ag_rows = [[a.get("agency"), int(a.get("count") or 0), a.get("share_pct")] for a in (forensics.get("agency_concentration") or [])]
    _table(ws5, r5 + 1, ["代理机构名称", "代理件数", "样本占比"], ag_rows, [42, 16, 16], wrap_cols={1}, center_cols={2, 3})
    ws5.freeze_panes = "A5"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


def build_patent_workbook(payload: Mapping[str, Any], output_path: str | pathlib.Path) -> pathlib.Path:
    """Write Patent Tech Portfolio or Topic Landscape FTO Screening Excel Workbook (.xlsx)."""
    out = pathlib.Path(output_path)
    core = payload.get("core_analysis") or {}
    model = core.get("patent_fto") or build_patent_fto_model(
        payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
    )
    forensics = core.get("patent_forensics") or build_patent_forensics(
        payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
    )
    if model.get("mode") == "topic_landscape":
        return _build_topic_landscape_workbook(payload, model, forensics, out)

    wb = openpyxl.Workbook()

    # Sheet 1: 专利结构与FTO初筛总览
    ws1 = wb.active
    ws1.title = "专利结构与FTO初筛总览"
    r = _banner(ws1, 4, f"{model['subject_name']} · 专利资产存量与 FTO 初筛总览", model["fto_disclaimer"])
    ws1.cell(r, 1, "一、累计专利存量统计（申请/授权严格独立）").font = _SEC_FONT
    r += 1
    skv_rows = [[k, v] for k, v in (model.get("stats_kv") or {}).items()]
    r = _table(ws1, r, ["统计维度", "数值"], skv_rows, [28, 32])
    ws1.cell(r, 1, "二、专利类型结构").font = _SEC_FONT
    r += 1
    t_rows = [[x.get("名称/类型/状态/年份"), x.get("数量")] for x in (model.get("type_stat") or [])]
    r = _table(ws1, r, ["专利类型", "累计件数"], t_rows, [28, 22], center_cols={2})
    ws1.cell(r, 1, "三、质押 / 缴费 / 转让 / 驳回扩展探测计次").font = _SEC_FONT
    r += 1
    ec_rows = [[x.get("dimension"), x.get("count")] for x in (model.get("ext_counts") or [])]
    _table(ws1, r, ["扩展风控线索", "已采条数"], ec_rows, [28, 22], center_cols={2})
    ws1.freeze_panes = "A5"

    # Sheet 2: 逐件检索与FTO人工核验
    ws2 = wb.create_sheet("逐件检索与FTO核验")
    r = _banner(ws2, 8, f"{model['subject_name']} · 专利明细检索与人工 FTO 比对清单", "可在 H 列切换专利代理师/法务人工 FTO 初筛结论（公开字段不替代权利要求比对）。")
    sr_rows = [
        [x.get("专利名称"), x.get("申请号"), x.get("申请人"), x.get("专利类型"), x.get("申请日期"), x.get("法律状态"), x.get("代理机构"), "待初筛"]
        for x in (model.get("search_records") or [])
    ]
    _table(ws2, r, ["专利名称", "申请号", "申请人", "专利类型", "申请日期", "法律状态", "代理机构", "FTO人工初筛状态"], sr_rows, [32, 20, 26, 14, 14, 16, 22, 18], wrap_cols={1, 3, 7}, center_cols={2, 4, 5, 8})
    if sr_rows:
        dv = DataValidation(type="list", formula1='"待初筛,核心关联,需规避设计,无冲突风险,已失效"', allow_blank=True)
        ws2.add_data_validation(dv)
        dv.add(f"H5:H{4 + len(sr_rows)}")
    ws2.freeze_panes = "A5"

    # Sheet 3: 申请与授权年度趋势
    ws3 = wb.create_sheet("申请与授权年度趋势")
    r = _banner(ws3, 5, f"{model['subject_name']} · 年度申请趋势与年度授权趋势（独立统计）", "两者属于不同申请批次队列，不逐行相除作为转化率或授权率。")
    ws3.cell(r, 1, "一、专利年度申请公开趋势").font = _SEC_FONT
    r += 1
    app_rows = [[x.get("年份"), x.get("发明申请"), x.get("发明授权"), x.get("实用新型"), x.get("外观设计")] for x in (model.get("apply_trend") or [])]
    r = _table(ws3, r, ["年份", "发明申请", "发明授权", "实用新型", "外观设计"], app_rows, [14, 16, 16, 16, 16], center_cols={1, 2, 3, 4, 5})
    ws3.cell(r, 1, "二、专利年度授权公开趋势").font = _SEC_FONT
    r += 1
    gr_rows = [[x.get("年份"), x.get("发明申请"), x.get("发明授权"), x.get("实用新型"), x.get("外观设计")] for x in (model.get("grant_trend") or [])]
    _table(ws3, r, ["年份", "发明申请", "发明授权", "实用新型", "外观设计"], gr_rows, [14, 16, 16, 16, 16], center_cols={1, 2, 3, 4, 5})
    ws3.freeze_panes = "A5"

    # Sheet 4: 法律状态与有效性分桶
    ws4 = wb.create_sheet("法律状态与有效性分桶")
    r = _banner(ws4, 3, f"{model['subject_name']} · 专利有效性分桶与细粒度法律状态", "有效率分母剔除转移/变更等程序性状态。")
    ws4.cell(r, 1, "一、有效性分桶统计").font = _SEC_FONT
    r += 1
    v_rows = [[x.get("有效性"), x.get("数量")] for x in (model.get("validity_stat") or [])]
    r = _table(ws4, r, ["有效性分桶", "件数"], v_rows, [26, 18], center_cols={2})
    ws4.cell(r, 1, "二、细粒度法律状态分布").font = _SEC_FONT
    r += 1
    st_rows = [[x.get("名称/类型/状态/年份"), x.get("数量")] for x in (model.get("status_stat") or [])]
    _table(ws4, r, ["原始法律状态", "件数"], st_rows, [38, 18], wrap_cols={1}, center_cols={2})
    ws4.freeze_panes = "A5"

    # Sheet 5: 质押转让缴费与驳回线索
    ws5 = wb.create_sheet("质押转让缴费与驳回线索")
    r = _banner(ws5, 5, f"{model['subject_name']} · 专利质押 / 年费 / 权属转让 / 驳回失效专项线索", "来自专利专项扩展数据实采记录。")
    ext_rows: List[List[Any]] = []
    for tag, items in (
        ("专利质押", model.get("pledge_records")),
        ("专利转让", model.get("transfer_records")),
        ("专利缴费", model.get("fee_records")),
        ("专利驳回", model.get("rejection_records")),
    ):
        for item in (items or []):
            kvs = [(k, _excel_safe(v)) for k, v in item.items() if v not in (None, "", [], {})]
            ext_rows.append([
                tag,
                kvs[0][1] if len(kvs) > 0 else "-",
                kvs[1][1] if len(kvs) > 1 else "-",
                kvs[2][1] if len(kvs) > 2 else "-",
                "｜".join(f"{k}: {v}" for k, v in kvs[3:6]) or "-",
            ])
    _table(ws5, r, ["线索类型", "专利号/名称", "关键主体/状态", "日期/费用", "补充详情"], ext_rows, [16, 26, 26, 20, 38], wrap_cols={2, 3, 5}, center_cols={1})
    ws5.freeze_panes = "A5"

    # Sheet 6: 专利质量护城河与权属关联核查
    ds_enabled = (payload.get("data_source") or {}).get("enabled_modules") or {}
    deep_on = bool(
        forensics.get("deep_probe_enabled")
        if "deep_probe_enabled" in forensics
        else ds_enabled.get("deep_probe_enabled", True)
    )
    fkpis = forensics.get("summary_kpis") or {}
    own = forensics.get("ownership_breakdown") or {}
    ws6 = wb.create_sheet("专利质量护城河与权属核查" if deep_on else "专利质量护城河与代理结构")
    r = _banner(
        ws6,
        6 if deep_on else 5,
        f"{model['subject_name']} · 专利含金量、代理集中度" + ("及权属相对方关联核查" if deep_on else "及生命周期风险画像"),
        str(forensics.get("moat_note") or ""),
    )

    ws6.cell(r, 1, "一、专利质量护城河与权属核心指标（严守申请与授权分列口径）").font = _SEC_FONT
    r += 1
    row3_note = (
        f"已核查相对方 {fkpis.get('probed_counterparties', 0)} 家（内部关联 {fkpis.get('affiliate_counterparties', 0)} 家）"
        if deep_on
        else "统计范围基于专利质押、转让及驳回记录"
    )
    meta_rows = [
        ["授权及非纯申请存量基数", str(fkpis.get("granted_total", 0)), "发明授权占授权存量比", _excel_safe(fkpis.get("invention_grant_share_pct", "-")), "仅授权与有效/外观对比，不直接用发明授权除发明申请"],
        ["独权申请 / 联合研发", f"独权 {own.get('sole_count', 0)} / 共研 {own.get('joint_count', 0)}", "联合研发占比", _excel_safe(own.get('joint_ratio_pct', '-')), _excel_safe(f"主要共同申请人：{own.get('top_co_applicants', '-')}")],
        ["主导专利代理机构", _excel_safe(fkpis.get("top_agency", "-")), "质押/转让/驳回信号数", str(fkpis.get("pledge_transfer_alerts", 0)), _excel_safe(row3_note)],
    ]
    r = _table(ws6, r, ["核心指标", "统计/内容", "结构指标", "数值/比例", "合规口径与核验备注"], meta_rows, [24, 24, 22, 16, 48], wrap_cols={2, 5}, center_cols={4})

    ws6.cell(r, 1, "二、专利代理机构集中度与生命周期风险画像").font = _SEC_FONT
    r += 1
    ag_rows = [[_excel_safe(a.get("agency")), int(a.get("count") or 0), _excel_safe(a.get("share_pct"))] for a in (forensics.get("agency_concentration") or [])]
    r = _table(ws6, r, ["合作专利代理机构", "代理专利件数（样本）", "占样本比重"], ag_rows, [42, 22, 18], wrap_cols={1}, center_cols={2, 3})

    lr_rows = [[_excel_safe(x.get("category")), int(x.get("count") or 0), _excel_safe(x.get("detail"))] for x in (forensics.get("lifecycle_risks") or [])]
    r = _table(ws6, r, ["生命周期/质押风险维", "涉及记录数", "核查关注要点"], lr_rows, [24, 16, 72], wrap_cols={3}, center_cols={2})

    if deep_on:
        ws6.cell(r, 1, "三、联合申请/受让/质权交易方工商关联核查（内部集团流转 vs 外部第三方）").font = _SEC_FONT
        r += 1
        cp_rows = [
            [
                _excel_safe(c.get("name")),
                _excel_safe(c.get("ip_role")),
                int(c.get("count") or 1),
                _excel_safe(c.get("oper_status")),
                _excel_safe(c.get("affiliation")),
                _excel_safe(c.get("evidence_chain")),
            ]
            for c in (forensics.get("counterparty_matrix") or [])
        ]
        _table(ws6, r, ["相对方主体名称", "专利关系角色", "共现/交易次数", "工商状态", "关联归属定性", "1–4级股权/实控人/高管证据链"], cp_rows, [32, 20, 14, 14, 22, 42], wrap_cols={1, 6}, center_cols={2, 3, 4, 5})
    ws6.freeze_panes = "A5"

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out
