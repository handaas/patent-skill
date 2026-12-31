#!/usr/bin/env python3
"""Generate Patent Portfolio, Topic Track Landscape & FTO Screening Excel Workbook (.xlsx)."""
from __future__ import annotations

import math
import pathlib
import re
import unicodedata
from typing import Any, List, Mapping, Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from patent_fto_model import build_patent_fto_model
from patent_forensics import build_patent_forensics


_FTO_REVIEW_OPTIONS = '"待复核,需比对权利要求,需评估替代方案,暂未发现相关权利要求,需复核权利状态"'
_FTO_SCREENING_LABELS = {
    "重点排查(有效在权)": "有效，需比对权利要求",
    "持续跟踪(审查中)": "审查中，待确认授权状态",
    "低风险(已失效/驳回)": "已失效或驳回，需核对法律状态",
}


def _lifecycle_detail(value: Any) -> str:
    text = str(value or "")
    text = re.sub(r"^采集到 (\d+ 条专利(?:质押|转让)记录)", r"本次纳入 \1", text)
    text = text.replace("采集年费队列", "本次纳入年费记录")
    text = text.replace("已逾期/宽限期（<0天）", "已过应缴日 ")
    text = text.replace("90天内紧急续费", "90 天内到期")
    text = text.replace("建议优先核验高价值发明授权续缴状态", "可先核实发明授权专利的缴费状态。")
    text = text.replace("采集驳回复审记录", "本次纳入驳回复审记录")
    text = text.replace(" / 累计终止失效状态 ", "，累计终止或失效的专利 ")
    return text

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
        c = ws.cell(start_row + 1, 1, "本次无明细记录。")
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
            if sval == _FTO_SCREENING_LABELS["重点排查(有效在权)"]:
                cell.fill = _RED_FILL
                cell.font = _RED_FONT
            elif sval == _FTO_SCREENING_LABELS["持续跟踪(审查中)"]:
                cell.fill = _AMBER_FILL
                cell.font = _AMBER_FONT
            elif sval == _FTO_SCREENING_LABELS["低风险(已失效/驳回)"]:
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

    # Sheet 1: 领域专利概览
    ws1 = wb.active
    ws1.title = "领域专利概览"
    r = _banner(ws1, 3, f"「{model['subject_name']}」· 专利分布与 FTO 初筛", "基于公开检索样本。自由实施风险须由专利专业人员比对权利要求。")
    ws1.cell(r, 1, "一、检索与样本统计").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["指标名称", "当前值", "口径说明"],
        [[
            "前 3 位申请人合计占比" if k["label"] == "头部申请人CR3" else k["label"],
            k["value"],
            str(k.get("hint") or "").replace("检索命中的公开专利总数", "查得的公开专利总数"),
        ] for k in (model.get("kpis") or [])],
        [24, 24, 56],
        wrap_cols={3},
    )
    ws1.cell(r, 1, "二、样本类型与法律状态").font = _SEC_FONT
    t_rows = [[x.get("名称/类型/状态/年份"), x.get("数量"), "专利类型构成"] for x in (model.get("type_stat") or [])]
    v_rows = [[x.get("有效性"), x.get("数量"), "专利法律状态"] for x in (model.get("validity_stat") or [])]
    r = _table(ws1, r + 1, ["分类/有效性维度", "样本件数", "统计属性"], t_rows + v_rows, [26, 16, 48], center_cols={2})
    ws1.cell(r, 1, "三、FTO 初筛要点").font = _SEC_FONT
    topic_categories = {
        "头部申请人竞争格局": ("申请人分布", "优先比对申请量较多的申请人持有的有效专利。"),
        "FTO 法律有效性分层": ("样本法律状态", "核对有效专利的权利要求，并跟踪审查中的申请。"),
        "技术壁垒与 IPC 分支聚集": ("发明类型与 IPC 分类", "按产品涉及的 IPC 小类补充检索，核对相关权利要求。"),
        "该领域申请活跃节奏": ("年度申请分布", "后续有新公开记录时更新近年统计。"),
        "分年专利申请量": ("分年专利申请量", "后续有新公开记录时更新近年统计。"),
    }
    tf_rows = []
    for finding in forensics.get("topic_findings") or []:
        category, action = topic_categories.get(finding.get("category"), (finding.get("category"), finding.get("action")))
        summary = str(finding.get("title") or "")
        detail = str(finding.get("detail") or "")
        if finding.get("category") == "FTO 法律有效性分层":
            detail = "法律状态只能用于确定复核顺序。"
        summary = summary.replace("（Top1「", "（第一位「")
        detail = detail.replace("前三梯队：", "前三位：")
        tf_rows.append([category, "。".join(part for part in (summary, detail) if part), action])
    _table(ws1, r + 1, ["维度", "客观依据与结论", "FTO 与研发建议"], tf_rows, [24, 48, 48], wrap_cols={2, 3})
    ws1.freeze_panes = "A6"

    # Sheet 2: 逐件检索与FTO核验 (up to 50 patents)
    ws2 = wb.create_sheet("逐件检索与FTO核验")
    records = list(model.get("search_records") or [])
    r2 = _banner(ws2, 11, f"「{model['subject_name']}」· 该领域专利逐件 FTO 初筛台账（{len(records)} 件）", "K 列记录人工复核结果。自由实施风险须比对权利要求。")
    sr_rows = [
        [
            x.get("专利名称"), x.get("申请号"), x.get("公开/公告号"), x.get("申请人"),
            x.get("专利类型"), x.get("IPC分类号"), x.get("申请日期"), x.get("法律状态"),
            _FTO_SCREENING_LABELS.get(x.get("FTO风险初判"), x.get("FTO风险初判")), x.get("代理机构"), "待复核",
        ]
        for x in records
    ]
    _table(
        ws2, r2,
        ["专利名称", "申请号", "公开/公告号", "申请人", "专利类型", "IPC分类号", "申请日期", "法律状态", "待核对事项", "代理机构", "FTO 复核结果"],
        sr_rows,
        [32, 18, 16, 26, 12, 22, 13, 18, 18, 22, 15],
        wrap_cols={1, 4, 6, 10},
        center_cols={2, 3, 5, 7, 9, 11},
    )
    if sr_rows:
        dv = DataValidation(type="list", formula1=_FTO_REVIEW_OPTIONS, allow_blank=True)
        ws2.add_data_validation(dv)
        dv.add(f"K5:K{4 + len(sr_rows)}")
    ws2.freeze_panes = "A5"

    # Sheet 3: 申请人排名
    ws3 = wb.create_sheet("申请人排名")
    apps = list(model.get("applicant_leaderboard") or [])
    r3 = _banner(ws3, 8, f"「{model['subject_name']}」· 样本专利申请人排名", f"列出 {len(apps)} 家申请人，按样本件数、有效专利件数排序。")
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
    ws4.cell(r4, 1, "二、样本中最常见的 12 个 IPC 技术分支").font = _SEC_FONT
    ipc_rows = [[x["ipc"], x["count"], x["share_pct"], "样本涉及该技术分支专利数", ""] for x in (model.get("ipc_dist") or [])]
    _table(ws4, r4 + 1, ["IPC 技术分支", "样本件数", "样本占比", "说明", ""], ipc_rows, [18, 14, 14, 34, 10], center_cols={1, 2, 3})
    ws4.freeze_panes = "A5"

    # Sheet 5: 法律状态与代理机构分布
    ws5 = wb.create_sheet("法律状态与代理机构分布")
    r5 = _banner(ws5, 3, f"「{model['subject_name']}」· 法律状态与该领域活跃代理机构", "基于当前检索样本汇总")
    ws5.cell(r5, 1, "一、法律状态分布").font = _SEC_FONT
    st_rows = [[x.get("名称/类型/状态/年份"), x.get("数量"), "原始公开法律状态"] for x in (model.get("status_stat") or [])]
    r5 = _table(ws5, r5 + 1, ["法律状态", "样本件数", "说明"], st_rows, [38, 14, 32], wrap_cols={1}, center_cols={2})
    ws5.cell(r5, 1, "二、该领域活跃专利代理机构排行").font = _SEC_FONT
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

    wb = openpyxl.Workbook()

    # Sheet 1: 专利结构与FTO初筛总览
    ws1 = wb.active
    ws1.title = "专利结构与FTO初筛总览"
    r = _banner(ws1, 4, f"{model['subject_name']} · 专利存量与 FTO 初筛", "按公开登记统计。自由实施风险须由专利专业人员比对权利要求。")
    ws1.cell(r, 1, "一、累计专利数").font = _SEC_FONT
    r += 1
    skv_rows = [[k, v] for k, v in (model.get("stats_kv") or {}).items()]
    r = _table(ws1, r, ["统计维度", "数值"], skv_rows, [28, 32])
    ws1.cell(r, 1, "二、专利类型结构").font = _SEC_FONT
    r += 1
    t_rows = [[x.get("名称/类型/状态/年份"), x.get("数量")] for x in (model.get("type_stat") or [])]
    r = _table(ws1, r, ["专利类型", "累计件数"], t_rows, [28, 22], center_cols={2})
    if ext_on:
        ws1.cell(r, 1, "三、质押、年费、转让和驳回记录").font = _SEC_FONT
        r += 1
        ec_rows = [[x.get("dimension"), x.get("count")] for x in (model.get("ext_counts") or [])]
        _table(ws1, r, ["事项", "本次纳入条数"], ec_rows, [28, 22], center_cols={2})
    ws1.freeze_panes = "A5"

    # Sheet 2: 逐件检索与FTO人工核验
    ws2 = wb.create_sheet("逐件检索与FTO核验")
    r = _banner(ws2, 8, f"{model['subject_name']} · 专利明细检索与人工 FTO 比对清单", "H 列记录专利代理师或法务的复核结果。自由实施风险须比对权利要求。")
    sr_rows = [
        [x.get("专利名称"), x.get("申请号"), x.get("申请人"), x.get("专利类型"), x.get("申请日期"), x.get("法律状态"), x.get("代理机构"), "待复核"]
        for x in (model.get("search_records") or [])
    ]
    _table(ws2, r, ["专利名称", "申请号", "申请人", "专利类型", "申请日期", "法律状态", "代理机构", "FTO 复核进度"], sr_rows, [32, 20, 26, 14, 14, 16, 22, 18], wrap_cols={1, 3, 7}, center_cols={2, 4, 5, 8})
    if sr_rows:
        dv = DataValidation(type="list", formula1=_FTO_REVIEW_OPTIONS, allow_blank=True)
        ws2.add_data_validation(dv)
        dv.add(f"H5:H{4 + len(sr_rows)}")
    ws2.freeze_panes = "A5"

    # Sheet 3: 申请与授权年度趋势
    ws3 = wb.create_sheet("申请与授权年度趋势")
    r = _banner(ws3, 5, f"{model['subject_name']} · 年度申请趋势与年度授权趋势（独立统计）", "申请量按申请年份统计，授权量按授权年份统计。计算授权率须追踪同批申请。")
    ws3.cell(r, 1, "一、专利年度申请公开趋势").font = _SEC_FONT
    r += 1
    app_rows = [[x.get("年份"), x.get("发明申请"), x.get("发明授权"), x.get("实用新型"), x.get("外观设计")] for x in (model.get("apply_trend") or [])]
    r = _table(ws3, r, ["年份", "发明申请", "发明授权", "实用新型", "外观设计"], app_rows, [14, 16, 16, 16, 16], center_cols={1, 2, 3, 4, 5})
    ws3.cell(r, 1, "二、专利年度授权公开趋势").font = _SEC_FONT
    r += 1
    gr_rows = [[x.get("年份"), x.get("发明申请"), x.get("发明授权"), x.get("实用新型"), x.get("外观设计")] for x in (model.get("grant_trend") or [])]
    _table(ws3, r, ["年份", "发明申请", "发明授权", "实用新型", "外观设计"], gr_rows, [14, 16, 16, 16, 16], center_cols={1, 2, 3, 4, 5})
    ws3.freeze_panes = "A5"

    # Sheet 4: 专利法律状态
    ws4 = wb.create_sheet("专利法律状态")
    r = _banner(ws4, 3, f"{model['subject_name']} · 专利有效性与法律状态", "计算有效率时，基数排除专利转移、变更等程序性记录。")
    ws4.cell(r, 1, "一、按有效性统计").font = _SEC_FONT
    r += 1
    v_rows = [[x.get("有效性"), x.get("数量")] for x in (model.get("validity_stat") or [])]
    r = _table(ws4, r, ["有效性", "件数"], v_rows, [26, 18], center_cols={2})
    ws4.cell(r, 1, "二、法律状态分布").font = _SEC_FONT
    r += 1
    st_rows = [[x.get("名称/类型/状态/年份"), x.get("数量")] for x in (model.get("status_stat") or [])]
    _table(ws4, r, ["原始法律状态", "件数"], st_rows, [38, 18], wrap_cols={1}, center_cols={2})
    ws4.freeze_panes = "A5"

    # Sheet 5: 质押、转让、年费与驳回 (only when extended_enabled)
    if ext_on:
        ws5 = wb.create_sheet("质押、转让、年费与驳回")
        r = _banner(ws5, 5, f"{model['subject_name']} · 专利质押、年费、权属转让与驳回记录", "记录来自公开专利登记。")
        ext_rows: List[List[Any]] = []
        for item in (model.get("pledge_records") or []):
            ext_rows.append([
                "专利质押",
                f"{_excel_safe(item.get('patentName'))}（{_excel_safe(item.get('patentApplicationNum'))}）",
                f"质权人：{_excel_safe(item.get('patentPledgee'))}｜状态：{_excel_safe(item.get('calPatentLegalStatus'))}",
                _excel_safe(item.get("pledgeRegDate")),
                f"类型：{_excel_safe(item.get('patentType'))}｜申请日：{_excel_safe(item.get('patentApplicationDate'))}",
            ])
        for item in (model.get("fee_records") or [])[:300]:
            rem = item.get("patentPaidRemainDateNum")
            rem_lbl = f"已逾期 {abs(int(rem))} 天" if isinstance(rem, (int, float)) and rem < 0 else (f"剩余 {int(rem)} 天" if isinstance(rem, (int, float)) else "-")
            ext_rows.append([
                "专利年费",
                f"{_excel_safe(item.get('patentName'))}（{_excel_safe(item.get('patentApplicationNum'))}）",
                f"类型：{_excel_safe(item.get('patentType'))}｜状态：{_excel_safe(item.get('calPatentLegalStatus'))}",
                f"应缴日：{_excel_safe(item.get('patentPaidDate'))}（{rem_lbl}）",
                f"公开号：{_excel_safe(item.get('patentPubNum'))}｜申请日：{_excel_safe(item.get('patentApplicationDate'))}",
            ])
        for item in (model.get("transfer_records") or [])[:300]:
            ext_rows.append([
                "专利转让",
                f"{_excel_safe(item.get('patentName'))}（{_excel_safe(item.get('patentApplicationNum'))}）",
                f"转出：{_excel_safe(item.get('transferorList'))} → 受让：{_excel_safe(item.get('assigneeList'))}",
                _excel_safe(item.get("patentTransferDate")),
                f"类型：{_excel_safe(item.get('patentType'))}｜状态：{_excel_safe(item.get('calPatentLegalStatus'))}",
            ])
        for item in (model.get("rejection_records") or [])[:200]:
            rem = item.get("patentRejectedRemainDateNum")
            rem_lbl = f"复审剩余 {int(rem)} 天" if isinstance(rem, (int, float)) else "-"
            ext_rows.append([
                "专利驳回",
                f"{_excel_safe(item.get('patentName'))}（{_excel_safe(item.get('patentApplicationNum'))}）",
                f"代理：{_excel_safe(item.get('patentAgency'))}｜状态：{_excel_safe(item.get('calPatentLegalStatus'))}",
                f"驳回日：{_excel_safe(item.get('patentRejectedDate'))}（{rem_lbl}）",
                f"类型：{_excel_safe(item.get('patentType'))}｜申请日：{_excel_safe(item.get('patentApplicationDate'))}",
            ])
        _table(ws5, r, ["线索类型", "专利名称与申请号", "关键主体/状态", "日期与倒计时", "补充详情"], ext_rows, [14, 34, 34, 24, 34], wrap_cols={2, 3, 4, 5}, center_cols={1})
        ws5.freeze_panes = "A5"

    # Sheet 6: 专利构成与权属关联核查
    fkpis = forensics.get("summary_kpis") or {}
    own = forensics.get("ownership_breakdown") or {}
    ws6 = wb.create_sheet("专利构成与权属核查" if deep_on else "专利构成与代理结构")
    sheet6_tail = (
        "及权属相对方关联核查"
        if deep_on
        else ("与权利维护记录" if ext_on else "与研发独立性")
    )
    r = _banner(
        ws6,
        6 if deep_on else 5,
        f"{model['subject_name']} · 授权专利构成、代理机构分布{sheet6_tail}",
        "累计申请和授权可能来自不同批次，不能用两者相除计算授权率。",
    )

    ws6.cell(r, 1, "一、专利构成与权属核心指标（申请与授权分别列示）").font = _SEC_FONT
    r += 1
    if ext_on:
        row3_note = (
            f"已核查相对方 {fkpis.get('probed_counterparties', 0)} 家（内部关联 {fkpis.get('affiliate_counterparties', 0)} 家）"
            if deep_on
            else "统计范围基于专利质押、转让及驳回记录"
        )
        row3 = ["代理件数最多的机构", _excel_safe(fkpis.get("top_agency", "-")), "质押、转让与驳回记录数", str(fkpis.get("pledge_transfer_alerts", 0)), _excel_safe(row3_note)]
    elif deep_on:
        row3 = ["代理件数最多的机构", _excel_safe(fkpis.get("top_agency", "-")), "已核查相对方家数", str(fkpis.get("probed_counterparties", 0)), f"其中内部关联 {fkpis.get('affiliate_counterparties', 0)} 家"]
    else:
        row3 = ["代理件数最多的机构", _excel_safe(fkpis.get("top_agency", "-")), "样本检索明细数", str(len(model.get("search_records") or [])), "基于基础专利统计与公开检索样本汇总"]

    meta_rows = [
        ["发明授权、实用新型与外观设计合计", str(fkpis.get("granted_total", 0)), "发明授权占比", _excel_safe(fkpis.get("invention_grant_share_pct", "-")), "发明授权件数除以本行所列三类专利合计。"],
        ["独立申请与共同申请", f"独立 {own.get('sole_count', 0)} 件 / 共同 {own.get('joint_count', 0)} 件", "共同申请占比", _excel_safe(own.get('joint_ratio_pct', '-')), _excel_safe(f"主要共同申请人：{own.get('top_co_applicants', '-')}")],
        row3,
    ]
    r = _table(ws6, r, ["核心指标", "统计/内容", "结构指标", "数值/比例", "统计说明"], meta_rows, [24, 24, 22, 16, 48], wrap_cols={2, 5}, center_cols={4})

    ws6.cell(r, 1, "二、代理机构分布与专利权利维护" if ext_on else "二、代理机构分布").font = _SEC_FONT
    r += 1
    ag_rows = [[_excel_safe(a.get("agency")), int(a.get("count") or 0), _excel_safe(a.get("share_pct"))] for a in (forensics.get("agency_concentration") or [])]
    r = _table(ws6, r, ["合作专利代理机构", "代理专利件数（样本）", "占样本比重"], ag_rows, [42, 22, 18], wrap_cols={1}, center_cols={2, 3})

    if ext_on:
        lr_rows = [[_excel_safe(x.get("category")), int(x.get("count") or 0), _lifecycle_detail(x.get("detail"))] for x in (forensics.get("lifecycle_risks") or [])]
        if lr_rows:
            r = _table(ws6, r, ["事项", "涉及记录数", "记录说明"], lr_rows, [24, 16, 72], wrap_cols={3}, center_cols={2})

    if deep_on:
        ws6.cell(r, 1, "三、共同申请人、受让方及质权人的工商关系" if ext_on else "三、共同申请人的工商关系").font = _SEC_FONT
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
        _table(ws6, r, ["相对方主体名称", "专利关系角色", "共现/交易次数", "工商状态", "关联归属定性", "股权、实控人及高管关联依据"], cp_rows, [32, 20, 14, 14, 22, 42], wrap_cols={1, 6}, center_cols={2, 3, 4, 5})
    ws6.freeze_panes = "A5"

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out
