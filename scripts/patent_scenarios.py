#!/usr/bin/env python3
"""Multi-scenario analytical models for patent-skill (100% single-MCP closed loop).

Supports two high-value specialized scenarios beyond standard Enterprise & Topic Landscape:
  1. `ip_audit` — Patent Asset Operation, Annual Fee Countdown/Lapse, Transfer Flow,
                  Agency Rejection & Pledge Recency Audit (`--mode ip_audit`)
  2. `compare`  — Multi-Peer R&D Technical Route (IPC), 10-Year Application/Grant Trend,
                  Invention vs Utility Mix, Validity Rate, Transfer & Pledge Benchmarking (`--compare`)

Also provides the smart cumulative-aware `collect_fee_pages` helper shared with `compose_report.py`.
"""
from __future__ import annotations

import datetime as dt
import os
import re
from collections import Counter
from typing import Any, Callable, Dict, List, Mapping, Optional, Sequence, Tuple

from common import _page_intervals, _pagination_total, attach_pagination, billing_unconfirmed, collect_detail_pages
from common import large_page_plan, paid_call_scope
from page_checkpoint import _observation_day
from patent_cross_probe import probe_ip_counterparties
from patent_hygiene import clean_patent_payload, norm_key, summarize_hygiene
from patent_transfer_counterparty import MAX_TRANSFER_COUNTERPARTY_PAGES
from patent_transfer_recheck import MAX_TRANSFER_RECHECK_PAGES, TRANSFER_TOOL, recheck_transfers
from risk_time_split import parse_date_str, split_patent_pledge_by_recency
from v2_visual_kit import sanitize_scope_copy

# --------------------------------------------------------------------------- #
# Scenario metadata & filename registry
# --------------------------------------------------------------------------- #

SCENARIO_META: Dict[str, Dict[str, str]] = {
    "enterprise": {
        "label": "企业专利布局与 FTO 初筛",
        "html_prefix": "专利技术图谱与法律状态看板",
        "xlsx_prefix": "专利布局与FTO初筛台账",
        "docx_prefix": "专利布局与FTO初筛专报",
        "brief_prefix": "专利FTO风险初筛简报",
        "cover_tag": "企业专利布局与 FTO 初筛 · 专项决策报告",
    },
    "topic_landscape": {
        "label": "专利分布与 FTO 初筛",
        "html_prefix": "技术赛道专利全景与FTO看板",
        "xlsx_prefix": "技术赛道专利全景与FTO初筛台账",
        "docx_prefix": "技术赛道专利全景与FTO专报",
        "brief_prefix": "技术赛道专利FTO初筛简报",
        "cover_tag": "专利分布与 FTO 初筛 · 专项决策报告",
    },
    "ip_audit": {
        "label": "专利资产运营、年费续期与权属流转专项审计",
        "html_prefix": "专利资产运营与年费预警审计看板",
        "xlsx_prefix": "专利资产运营与年费预警审计台账",
        "docx_prefix": "专利资产运营与年费预警审计专报",
        "brief_prefix": "专利资产运营审计速报",
        "cover_tag": "专利资产运营、年费预警与权属流转 · 专项决策报告",
    },
    "compare": {
        "label": "多企专利布局与技术路线横向对标",
        "html_prefix": "多企专利布局与技术路线对标看板",
        "xlsx_prefix": "多企专利布局与技术路线对标台账",
        "docx_prefix": "多企专利布局与技术路线对标专报",
        "brief_prefix": "多企专利对标速报",
        "cover_tag": "多企专利布局与技术路线对标 · 专项决策报告",
    },
}


def resolve_scenario_mode(payload: Mapping[str, Any]) -> str:
    ds = payload.get("data_source") or {}
    core = payload.get("core_analysis") or {}
    subj = payload.get("subject") or {}
    raw = str(ds.get("scenario_mode") or core.get("scenario_mode") or subj.get("mode") or "").strip().lower()
    if raw in SCENARIO_META:
        return raw
    if core.get("ip_audit"):
        return "ip_audit"
    if core.get("peer_compare"):
        return "compare"
    if core.get("applicant_leaderboard") or subj.get("topic"):
        return "topic_landscape"
    return "enterprise"


def get_scenario_meta(mode: str) -> Dict[str, str]:
    return dict(SCENARIO_META.get(mode, SCENARIO_META["enterprise"]))


# --------------------------------------------------------------------------- #
# Helpers & domain dictionaries
# --------------------------------------------------------------------------- #

_IPC4_LABELS: Dict[str, str] = {
    "H01M": "电化学电池与电芯/模组",
    "B60L": "电动车辆动力电驱与能量控制",
    "B60R": "车辆电气布置与车身系统",
    "B60K": "车辆动力总成与整车布置",
    "B60H": "车辆热管理与空调系统",
    "B60W": "智能驾驶与整车协同控制",
    "B62D": "车辆底盘、车身结构与转向",
    "H02J": "供配电、充放电与储能管理",
    "H02M": "电力电子变换与逆变控制",
    "H02K": "电机本体与电磁结构",
    "H02P": "电机驱动与变频控制",
    "H05K": "电子电路封装与控制壳体",
    "H01R": "高压连接器与电连接组件",
    "H01L": "半导体器件与功率芯片",
    "H10K": "有机半导体与光电器件",
    "G01R": "电性能测试与 BMS 监测诊断",
    "G01M": "机械与整车可靠性测试",
    "G01N": "材料理化特性检测分析",
    "G01K": "温度传感与热监测",
    "G06F": "数字计算、BMS 算法与控制软件",
    "G06Q": "能源调度与数字化运营管理",
    "C01B": "无机非金属及电解质材料",
    "C01G": "过渡金属正极前驱体材料",
    "C08J": "高分子复合材料与隔膜工艺",
    "C08L": "高分子材料配方与改性",
    "C08F": "聚合反应与粘结剂材料",
    "B23K": "极耳/壳体激光焊接工艺",
    "F16H": "变速传动与齿轮机构",
    "F16F": "减振悬架与缓冲结构",
}

_SHORT_NAME_STRIP = (
    "新能源科技股份有限公司",
    "科技股份有限公司",
    "技术股份有限公司",
    "电子股份有限公司",
    "股份有限公司",
    "集团有限公司",
    "有限责任公司",
    "有限公司",
)

_PROTECTED_BRAND_PREFIXES = ("宁德时代", "上海电气", "中国中车", "中国石化", "中国石油", "中国移动", "中国电信", "中国联通", "中国平安", "中国建筑")

_TREND_TYPE_KEYS = (
    ("inventionAppPatentCount", "发明申请"),
    ("inventionLicPatentCount", "发明授权"),
    ("utilityModelPatentCount", "实用新型"),
    ("appearanceDesignPatentCount", "外观设计"),
)

_VALIDITY_BUCKETS = [
    ("失败", ("驳回", "撤回")),
    ("失效", ("终止", "放弃", "无效")),
    ("有效", ("授权",)),
    ("审查中", ("公布", "实质审查")),
]

# Known corporate group sub-brand tokens for fallback internal-transfer tagging when
# tail counterparties fall outside the 4-level equity probe limit.
_GROUP_BRAND_ALIASES: Dict[str, Tuple[str, ...]] = {
    "比亚迪": ("比亚迪", "弗迪", "腾势", "仰望", "方程豹"),
    "宁德时代": ("宁德时代", "时代新能源", "时代吉利", "时代上汽", "时代广汽", "时代一汽", "瑞庆时代", "福鼎时代", "四川时代", "邦普"),
    "亿纬": ("亿纬", "金能", "荆门亿纬", "湖北亿纬"),
    "华为": ("华为", "海思", "引望", "哈勃"),
    "吉利": ("吉利", "极氪", "领克", "威睿", "耀宁"),
}


def short_enterprise_name(name: str) -> str:
    s = str(name or "").strip()
    if len(s) <= 8:
        return s
    s2 = s
    if not any(s.startswith(bp) for bp in _PROTECTED_BRAND_PREFIXES):
        s2 = re.sub(r"^(?:惠州|深圳|上海|北京|广州|杭州|苏州|合肥|武汉|成都|南京|重庆|中国)", "", s)
    for suf in _SHORT_NAME_STRIP:
        if s2.endswith(suf) and len(s2) - len(suf) >= 2:
            return s2[: -len(suf)]
    for suf in _SHORT_NAME_STRIP:
        if s.endswith(suf) and len(s) - len(suf) >= 2:
            return s[: -len(suf)]
    return s[:10]


def _text(val: Any, default: str = "-") -> str:
    if val in (None, "", [], {}):
        return default
    s = " ".join(str(val).split())
    return s or default


def _int(val: Any) -> Optional[int]:
    if val in (None, "", "-", "—", []) or isinstance(val, bool):
        return None
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        return int(val)
    m = re.search(r"-?\d+", str(val).replace(",", ""))
    return int(m.group(0)) if m else None


def _is_err(val: Any) -> bool:
    if not isinstance(val, Mapping):
        return False
    return bool(val.get("_error") or val.get("isError") is True or val.get("success") is False)


def _extract_list(val: Any) -> List[Dict[str, Any]]:
    if _is_err(val):
        return []
    if isinstance(val, list):
        return [x for x in val if isinstance(x, dict)]
    if isinstance(val, Mapping):
        for k in ("resultList", "pledgePatentList", "rejectionPatentList", "list", "items", "records", "data"):
            v = val.get(k)
            if isinstance(v, list):
                return [x for x in v if isinstance(x, dict)]
    return []


def _extract_names(val: Any) -> List[str]:
    out: List[str] = []
    if isinstance(val, list):
        for item in val:
            if isinstance(item, Mapping):
                n = _text(item.get("name") or item.get("entName") or item.get("companyName"), "")
            else:
                n = _text(item, "")
            for p in re.split(r"[;,，、；\n]+", n):
                p = p.strip()
                if p and p != "-" and p not in out:
                    out.append(p)
    elif isinstance(val, Mapping):
        return _extract_names(val.get("name") or val.get("entName"))
    elif isinstance(val, str):
        for p in re.split(r"[;,，、；\n]+", val):
            p = p.strip()
            if p and p != "-" and p not in out:
                out.append(p)
    return out


def _bucket_validity(label: str) -> str:
    if not label or label == "-":
        return "其他"
    for bucket, tokens in _VALIDITY_BUCKETS:
        if any(tok in label for tok in tokens):
            return bucket
    return "其他"


def _ipc4_label(code: str) -> str:
    c = str(code or "").strip().upper()[:4]
    return _IPC4_LABELS.get(c, "其他工程与工艺分支")


def _extract_group_tokens(subject_name: str) -> Tuple[str, ...]:
    tokens: List[str] = []
    short = short_enterprise_name(subject_name)
    if len(short) >= 2:
        tokens.append(short)
    for key, aliases in _GROUP_BRAND_ALIASES.items():
        if key in subject_name:
            for a in aliases:
                if a not in tokens:
                    tokens.append(a)
    return tuple(tokens)


def _is_group_name_match(entity_name: str, group_tokens: Sequence[str]) -> bool:
    nm = str(entity_name or "").strip()
    if not nm:
        return False
    return any(tok and len(tok) >= 2 and tok in nm for tok in group_tokens)


# --------------------------------------------------------------------------- #
# Smart cumulative-aware collector for patent_bigdata_fee_info
# --------------------------------------------------------------------------- #

def _fee_row_sig(row: Mapping[str, Any]) -> Tuple[str, ...]:
    return (
        str(row.get("_id") or "").strip(),
        str(row.get("patentApplicationNum") or "").strip(),
        str(row.get("patentPaidDate") or "").strip(),
        str(row.get("patentType") or "").strip(),
    )


def collect_fee_pages(
    call_fn: Callable[[str, Dict[str, Any]], Any],
    arguments: Dict[str, Any],
    *,
    page_size: int = 50,
    max_pages: int = 6,
) -> Dict[str, Any]:
    """Collect ordinary or cumulative windows within the configured page depth."""
    ps = min(max(int(page_size or 50), 1), 50)
    mp = max(1, int(max_pages or 1))
    base_args = {**arguments, "pageSize": ps}
    attempted_pages: List[int] = []
    sampled_pages: List[int] = []
    covered_rows: Dict[Tuple[str, ...], Dict[str, Any]] = {}
    prefix: List[Tuple[str, ...]] = []
    total = latest_total = None
    pending = None
    failed_page = repeated_from_page = cumulative_end_page = None
    stop_reason = "max_pages"
    rows_fetched = pages_succeeded = 0
    page = 1

    while page <= mp:
        attempted_pages.append(page)
        try:
            response = call_fn("patent_bigdata_fee_info", {**base_args, "pageIndex": page})
        except Exception:
            stop_reason, failed_page = "error", page
            break
        pending = billing_unconfirmed(response)
        if pending:
            stop_reason, failed_page = "billing_unconfirmed", page
            break
        if _is_err(response):
            stop_reason, failed_page = "error", page
            break

        rows = _extract_list(response)
        rows_fetched += len(rows)
        metadata = response.get("meta") if isinstance(response, Mapping) else None
        if isinstance(metadata, Mapping) and (metadata.get("totalCapped") is True or metadata.get("truncated")):
            stop_reason = "capped_total" if metadata.get("totalCapped") is True else "truncated_page"
            failed_page = page
            latest_total = None
            break
        latest_total = _pagination_total(response.get("total")) if isinstance(response, Mapping) else None
        if total is None:
            total = latest_total
        elif latest_total is not None and total != latest_total:
            stop_reason = "total_changed"
            break
        if not rows and total != 0:
            stop_reason = "missing_total" if latest_total is None else "empty_page"
            break
        if (not rows and isinstance(response, Mapping) and response.get("query_empty") is not True
                and not any(isinstance(response.get(key), list) for key in ("resultList", "list", "items", "records", "data"))):
            stop_reason, failed_page = "invalid_page", page
            break

        signatures = [_fee_row_sig(row) for row in rows]
        if any(not (norm_key(source_id) or norm_key(application)) for source_id, application, _, _ in signatures):
            stop_reason, failed_page = "missing_row_identity", page
            break
        if len(signatures) != len(set(signatures)):
            stop_reason, failed_page = "duplicate_rows", page
            break
        cumulative = cumulative_end_page is not None or (
            page == 2 and len(rows) > ps and signatures[:len(prefix)] == prefix
        )
        if cumulative:
            if signatures[:len(prefix)] != prefix or len(rows) <= len(prefix):
                stop_reason = "cumulative_window_drift"
                break
            if latest_total is None:
                stop_reason = "missing_total"
                break
            expected = min(latest_total, page * ps)
            if len(rows) != expected:
                stop_reason, failed_page = ("short_page" if len(rows) < expected else "count_mismatch"), page
                break
        elif len(rows) > ps:
            stop_reason = "count_mismatch"
            break
        elif page > 1 and latest_total is None:
            stop_reason = "missing_total"
            break

        new_rows: Dict[Tuple[str, ...], Dict[str, Any]] = {}
        for sig, row in zip(signatures, rows):
            if sig not in covered_rows:
                new_rows.setdefault(sig, row)
        if rows and not new_rows:
            stop_reason = "repeated_page"
            if set(signatures) == set(prefix):
                repeated_from_page = 1
            break
        if not cumulative and len(new_rows) != len(rows):
            stop_reason, failed_page = "duplicate_rows", page
            break
        if total is not None and len(covered_rows) + len(new_rows) > total:
            stop_reason = "count_mismatch"
            break
        covered_rows.update(new_rows)
        if cumulative:
            prefix = signatures
            cumulative_end_page = page
        pages_succeeded += 1
        if rows:
            sampled_pages.append(page)
        if latest_total is None:
            stop_reason = "missing_total"
            break
        if len(covered_rows) == total:
            stop_reason = "total_exhausted"
            break

        if page == 1:
            if len(rows) < ps:
                stop_reason = "short_page"
                break
            prefix = signatures
        expected_window_size = min(latest_total, page * ps) if cumulative_end_page is not None else ps
        if len(rows) < expected_window_size:
            stop_reason = "short_page"
            break
        next_page = min(mp, (latest_total + ps - 1) // ps) if cumulative_end_page is not None else page + 1
        if next_page <= page:
            break
        page = next_page

    total_stable = stop_reason not in {
        "total_changed", "count_mismatch", "cumulative_window_drift", "short_page", "empty_page",
        "missing_total", "duplicate_rows", "missing_row_identity", "repeated_page", "capped_total", "truncated_page",
        "invalid_page",
    }
    remaining = max(total - len(covered_rows), 0) if total is not None and total_stable else None
    info = {
        "sample_size": None,
        "page_size": ps,
        "max_pages": mp,
        "call_budget": mp,
        "estimated_calls": None,
        "collection_mode": "coverage",
        "upstream_total": total,
        "latest_total": latest_total,
        "total_pages": (total + ps - 1) // ps if total is not None else None,
        "pages_fetched": len(attempted_pages),
        "pages_succeeded": pages_succeeded,
        "attempted_pages": attempted_pages,
        "sampled_pages": sampled_pages,
        "rows_fetched": rows_fetched,
        "rows_accepted": len(covered_rows),
        "rows_scanned": len(covered_rows),
        "sample_count": len(covered_rows),
        "remaining_rows": remaining,
        "unfetched_rows": remaining,
        "remaining_pages": (remaining + ps - 1) // ps if remaining is not None else None,
        "source_exhausted": stop_reason == "total_exhausted",
        "stop_reason": stop_reason,
        "failed_page": failed_page,
        "repeated_from_page": repeated_from_page,
        "cumulative_window": cumulative_end_page is not None,
        "cumulative_window_end_page": cumulative_end_page,
    }
    result: Dict[str, Any] = {"total": total, "resultList": list(covered_rows.values()), "_pagination": info}
    if pending:
        info["billing_status"] = result["billing_status"] = "unconfirmed"
        if failed_page == 1:
            result.update(pending)
    elif failed_page == 1 and stop_reason == "error":
        result["_error"] = "专利年费接口调用失败"
    return result


def _fee_queue_total(source: Any, sample_count: int) -> Optional[int]:
    if isinstance(source, Mapping) and source.get("_pagination", {}).get("stop_reason") in (
        "total_changed", "count_mismatch", "capped_total", "invalid_page",
    ):
        return None
    total = _int(source.get("total")) if isinstance(source, Mapping) else None
    if total is None and isinstance(source, Mapping) and (source.get("_pagination") or billing_unconfirmed(source)):
        return None
    return total if total is not None else sample_count


def display_fee_queue_total(total: Optional[int], suffix: str = " 件") -> str:
    return "待确认" if total is None else f"{total:,}{suffix}"


# --------------------------------------------------------------------------- #
# Dual-Track Risk Split for Patent Pledge, Annual Fee Overdue & Rejection
# --------------------------------------------------------------------------- #

def build_patent_risk_dual_track(
    *,
    pledge_records: Sequence[Mapping[str, Any]] = (),
    fee_records: Sequence[Mapping[str, Any]] = (),
    rejection_records: Sequence[Mapping[str, Any]] = (),
    rejection_total: int = 0,
    terminated_stat_count: int = 0,
    months: int = 12,
    ref_date: Optional[dt.date] = None,
) -> Dict[str, Any]:
    """Group near-term operating deadlines and historical patent records."""
    ref = ref_date or dt.date.today()
    cut = ref - dt.timedelta(days=int(round(months * 30.4375)))

    current_items: List[Dict[str, Any]] = []
    historical_items: List[Dict[str, Any]] = []
    dims: Dict[str, Dict[str, Any]] = {}

    # 1. Pledge registration date. General patent status is independent.
    if pledge_records:
        pl_sp = split_patent_pledge_by_recency(pledge_records, months=months, ref_date=ref)
        dims["ip_pledge"] = {
            "total": len(pledge_records),
            "current": pl_sp["current_count"],
            "historical": pl_sp["historical_count"],
            "undated": pl_sp["undated_count"],
            "latest_current": pl_sp["latest_current_date"],
            "latest_historical": pl_sp["latest_historical_date"],
        }
        if pl_sp["current_count"] > 0:
            current_items.append({
                "category": "近期专利质押登记",
                "count": pl_sp["current_count"],
                "latest_date": pl_sp["latest_current_date"],
                "label": f"近12个月专利质押登记 {pl_sp['current_count']} 条（最新登记 {pl_sp['latest_current_date'] or '-'}），融资、许可或并购前核验质押登记当前状态",
                "severity": "medium",
            })
        if pl_sp["historical_count"] > 0:
            historical_items.append({
                "category": "历史专利质押登记",
                "count": pl_sp["historical_count"],
                "latest_date": pl_sp["latest_historical_date"],
                "label": f"12个月前专利质押登记 {pl_sp['historical_count']} 条（历史最新登记 {pl_sp['latest_historical_date'] or '-'}），融资、许可或并购前核验质押登记当前状态",
            })

    # 2. Annual fee overdue & 90-day urgent renewal alerts
    if fee_records:
        overdue_grace = 0
        overdue_lapsed = 0
        urgent_30 = 0
        warn_90 = 0
        overdue_inv = 0
        for r in fee_records:
            rem = _int(r.get("patentPaidRemainDateNum"))
            st = _text(r.get("calPatentLegalStatus"), "")
            pt = _text(r.get("patentType"), "")
            if rem is None:
                continue
            if rem < 0:
                if any(k in st for k in ("终止", "放弃", "无效")):
                    overdue_lapsed += 1
                else:
                    overdue_grace += 1
                if "发明授权" in pt:
                    overdue_inv += 1
            elif rem <= 30:
                urgent_30 += 1
            elif rem <= 90:
                warn_90 += 1
        dims["fee_countdown"] = {
            "total": len(fee_records),
            "overdue_grace": overdue_grace,
            "overdue_lapsed": overdue_lapsed,
            "urgent_30": urgent_30,
            "warn_90": warn_90,
        }
        if overdue_grace > 0:
            current_items.append({
                "category": "年费逾期滞纳宽限期（可挽救）",
                "count": overdue_grace,
                "label": f"当前 {overdue_grace} 件专利已过应缴日但尚未终止（处于6个月滞纳金宽限期，其中发明授权 {overdue_inv} 件），逾期满6个月将永久丧失专利权",
                "severity": "high",
            })
        if urgent_30 > 0:
            current_items.append({
                "category": "30天内极速年费续缴",
                "count": urgent_30,
                "label": f"未来 30 天内到期应缴年费专利 {urgent_30} 件（另 31–90 天内预警 {warn_90} 件），需立即排期核对续费决策",
                "severity": "medium",
            })
        elif warn_90 > 0:
            current_items.append({
                "category": "90天内年费续缴预警",
                "count": warn_90,
                "label": f"未来 90 天内到期应缴年费专利 {warn_90} 件，建议结合核心产品价值做续费/放弃分层评审",
                "severity": "medium",
            })
        if overdue_lapsed > 0:
            historical_items.append({
                "category": "逾期已终止/主动放弃专利",
                "count": overdue_lapsed,
                "label": f"年费预警队列中已明确进入「专利权终止/主动放弃」状态 {overdue_lapsed} 件，已退出在权资产池",
            })

    # 3. Urgent rejection re-examination window (<= 30 days)
    if rejection_records:
        rej_urgent15 = sum(
            1 for r in rejection_records
            if _int(r.get("patentRejectedRemainDateNum")) is not None and 0 <= (_int(r.get("patentRejectedRemainDateNum")) or 0) <= 15
        )
        rej_active = sum(
            1 for r in rejection_records
            if _int(r.get("patentRejectedRemainDateNum")) is not None and (_int(r.get("patentRejectedRemainDateNum")) or 0) >= 0
        )
        dims["rejection_window"] = {
            "total": max(rejection_total, len(rejection_records)),
            "sample": len(rejection_records),
            "active_reexam": rej_active,
            "urgent_15d": rej_urgent15,
        }
        if rej_urgent15 > 0:
            current_items.append({
                "category": "驳回复审截止倒计时（15天内）",
                "count": rej_urgent15,
                "label": f"样本中 {rej_urgent15} 件发明申请距离复审请求法定截止日不足 15 天（样本在期复审窗口共 {rej_active} 件 / 累计驳回 {max(rejection_total, len(rejection_records))} 件）",
                "severity": "high",
            })
        elif rej_active > 0:
            current_items.append({
                "category": "驳回复审窗口期跟进",
                "count": rej_active,
                "label": f"样本中 {rej_active} 件被驳回发明申请尚处于法定复审请求窗口内（累计驳回 {max(rejection_total, len(rejection_records))} 件）",
                "severity": "medium",
            })

    # 4. Historical terminated/failed portfolio baseline
    if terminated_stat_count > 0:
        historical_items.append({
            "category": "历史累计失效与驳回存量",
            "count": terminated_stat_count,
            "label": f"企业全量专利生命周期中历史累计失效/终止/驳回/撤回记录 {terminated_stat_count:,} 件，属于历史研发自然迭代与专利运营淘汰基线",
        })

    has_high = any(it.get("severity") == "high" for it in current_items)
    if has_high:
        verdict = "高紧迫关注（存在需优先处置的年费或复审期限事项）"
    elif pledge_records:
        verdict = "待核查事项（融资、许可或并购前核验质押登记当前状态，同时复核年费与复审期限）"
    elif current_items:
        verdict = "中度运营关注（存在近期年费续缴或复审跟进窗口，建议按价值分层调度）"
    elif historical_items:
        verdict = "已采记录包含历史事项，样本未见需优先处置的年费或复审期限事项"
    else:
        verdict = "已采记录未见需优先处置的事项"

    return {
        "cutoff_date": cut.isoformat(),
        "months": months,
        "verdict": verdict,
        "current_count": len(current_items),
        "historical_count": len(historical_items),
        "current_items": current_items,
        "historical_items": historical_items,
        "dimensions": dims,
    }


# --------------------------------------------------------------------------- #
# Stats parser shared by ip_audit and peer_compare
# --------------------------------------------------------------------------- #

def parse_patent_stats_summary(stats: Any) -> Dict[str, Any]:
    s = stats if isinstance(stats, Mapping) else {}
    type_stat = s.get("patentTypeStat")
    type_raw = type_stat if isinstance(type_stat, Mapping) else {}
    inv_app = _int(type_raw.get("inventionAppPatentCount")) or 0
    inv_lic = _int(type_raw.get("inventionLicPatentCount")) or 0
    util = _int(type_raw.get("utilityModelPatentCount")) or 0
    design = _int(type_raw.get("appearanceDesignPatentCount")) or 0
    total = inv_app + inv_lic + util + design
    if total == 0:
        total = _int(s.get("patentCount")) or 0
    granted_stock = inv_lic + util + design

    inv_share = round((inv_app + inv_lic) / total * 100.0, 1) if total > 0 else 0.0
    granted_inv_share = round(inv_lic / granted_stock * 100.0, 1) if granted_stock > 0 else 0.0

    # Validity buckets
    vb: Dict[str, int] = {"有效": 0, "失效": 0, "审查中": 0, "失败": 0, "其他": 0}
    status_rows: List[Dict[str, Any]] = []
    for item in _extract_list(s.get("patentDivAppLegalStat")):
        lbl = _text(item.get("patentDivAppLegal"), "")
        n = _int(item.get("patentCount"))
        if not lbl or n is None:
            continue
        b = _bucket_validity(lbl)
        vb[b] = vb.get(b, 0) + n
        status_rows.append({"状态": lbl, "数量": n, "有效性分桶": b})
    denom = vb["有效"] + vb["失效"] + vb["审查中"] + vb["失败"]
    validity_rate = round(vb["有效"] / denom * 100.0, 1) if denom > 0 else 0.0
    adverse_rate = round((vb["失效"] + vb["失败"]) / denom * 100.0, 1) if denom > 0 else 0.0

    def _yearly_map(key: str) -> Dict[str, Dict[str, int]]:
        ym: Dict[str, Dict[str, int]] = {}
        for item in _extract_list(s.get(key)):
            yr = _text(item.get("year"), "")
            if not yr or not yr[:4].isdigit():
                continue
            row = {lbl: (_int(item.get(tk)) or 0) for tk, lbl in _TREND_TYPE_KEYS}
            row["total"] = sum(row.values())
            ym[yr[:4]] = row
        return ym

    app_by_year = _yearly_map("patentTypeAppTimeStat")
    pub_by_year = _yearly_map("patentTypePubTimeStat")
    cur_yr = str(dt.date.today().year)
    complete_app_yrs = [(y, d["total"]) for y, d in sorted(app_by_year.items()) if y != cur_yr]
    if not complete_app_yrs:
        complete_app_yrs = [(y, d["total"]) for y, d in sorted(app_by_year.items())]
    peak_y, peak_v = max(complete_app_yrs, key=lambda x: x[1]) if complete_app_yrs else ("-", 0)

    # Recent 3 complete years vs prior 3 complete years momentum
    recent_3y = sum(v for _, v in complete_app_yrs[-3:]) if len(complete_app_yrs) >= 3 else sum(v for _, v in complete_app_yrs)
    prior_3y = sum(v for _, v in complete_app_yrs[-6:-3]) if len(complete_app_yrs) >= 6 else 0
    momentum_pct = round((recent_3y - prior_3y) / prior_3y * 100.0, 1) if prior_3y > 0 else None

    return {
        "total_patents": total,
        "inv_app": inv_app,
        "inv_lic": inv_lic,
        "utility": util,
        "design": design,
        "granted_stock": granted_stock,
        "invention_share_pct": inv_share,
        "granted_inv_share_pct": granted_inv_share,
        "validity_buckets": vb,
        "validity_denom": denom,
        "validity_rate_pct": validity_rate,
        "adverse_rate_pct": adverse_rate,
        "terminated_failed_count": vb["失效"] + vb["失败"],
        "status_rows": sorted(status_rows, key=lambda x: -x["数量"]),
        "app_by_year": app_by_year,
        "pub_by_year": pub_by_year,
        "app_10y_total": sum(d["total"] for d in app_by_year.values()),
        "pub_10y_total": sum(d["total"] for d in pub_by_year.values()),
        "peak_app_year": peak_y,
        "peak_app_count": peak_v,
        "recent_3y_apps": recent_3y,
        "prior_3y_apps": prior_3y,
        "momentum_pct": momentum_pct,
    }


# --------------------------------------------------------------------------- #
# Scenario 1: IP Asset Operation, Annual Fee Countdown & Transfer Audit (`ip_audit`)
# --------------------------------------------------------------------------- #

def _classify_fee_urgency(remain_days: Optional[int], legal_status: str) -> Tuple[str, str, str]:
    """Return (5-tier label, 4-tier label, recommended action)."""
    is_lapsed = any(k in legal_status for k in ("终止", "放弃", "无效"))
    if remain_days is None:
        return ("未披露倒计时", "未披露", "人工核验官方缴费年表")
    if remain_days < 0:
        if is_lapsed:
            return ("已逾期失效/放弃 (<0天)", "已逾期失效 (<0天)", "已终止/放弃，核对是否涉及核心产品保护空缺")
        return ("已逾期滞纳宽限期 (<0天)", "已逾期失效 (<0天)", f"紧急！已超应缴日 {abs(remain_days)} 天，须在6个月宽限期内补缴年费及滞纳金挽救专利权")
    if remain_days <= 30:
        return ("30天内极速续费 (0–30天)", "90天内紧急续费 (0–90天)", "立即审批并完成缴费，避免进入滞纳金宽限期")
    if remain_days <= 90:
        return ("31–90天内紧急续费 (31–90天)", "90天内紧急续费 (0–90天)", "纳入本季度续费/放弃价值评审清单")
    if remain_days <= 180:
        return ("91–180天内中期预警 (91–180天)", "180天内预警 (91–180天)", "纳入半年度资产维护预算排期")
    return (">180天安全在期 (>180天)", "安全在期 (>180天)", "状态安全，按常规年度周期维护")


def _assemble_ip_audit_payload(
    *,
    enterprise: str,
    stats_raw: Any,
    fee_raw: Any,
    transfer_raw: Any,
    rejection_raw: Any,
    pledge_raw: Any,
    probe_result: Optional[Mapping[str, Any]],
    data_hygiene: Dict[str, Any],
    paginated_map: Dict[str, Any],
    dry_run: bool,
    deep_probe_enabled: bool,
) -> Dict[str, Any]:
    port = parse_patent_stats_summary(stats_raw)
    fee_list = _extract_list(fee_raw)
    fee_total = _fee_queue_total(fee_raw, len(fee_list))
    fee_total_display = display_fee_queue_total(fee_total)
    tr_list = _extract_list(transfer_raw)
    tr_total = _int(transfer_raw.get("total") if isinstance(transfer_raw, Mapping) else None) or len(tr_list)
    rej_list = _extract_list(rejection_raw)
    rej_total = _int(rejection_raw.get("rejectionPatentCount") if isinstance(rejection_raw, Mapping) else None) or len(rej_list)
    pl_list = _extract_list(pledge_raw)
    pl_total = _int(pledge_raw.get("pledgePatentCount") if isinstance(pledge_raw, Mapping) else None) or len(pl_list)

    # --- 1. Annual Fee Countdown & Lapse Audit ---
    tier5_order = (
        "已逾期滞纳宽限期 (<0天)",
        "已逾期失效/放弃 (<0天)",
        "30天内极速续费 (0–30天)",
        "31–90天内紧急续费 (31–90天)",
        "91–180天内中期预警 (91–180天)",
        ">180天安全在期 (>180天)",
    )
    tier4_order = (
        "已逾期失效 (<0天)",
        "90天内紧急续费 (0–90天)",
        "180天内预警 (91–180天)",
        "安全在期 (>180天)",
    )
    tier5_counts: Counter[str] = Counter()
    tier4_counts: Counter[str] = Counter()
    tier4_by_type: Dict[str, Counter[str]] = {t: Counter() for t in tier4_order}
    fee_type_counts: Counter[str] = Counter()
    fee_status_counts: Counter[str] = Counter()
    fee_records_clean: List[Dict[str, Any]] = []

    for r in fee_list:
        rem = _int(r.get("patentPaidRemainDateNum"))
        st = _text(r.get("calPatentLegalStatus"), "-")
        pt = _text(r.get("patentType"), "-")
        t5, t4, act = _classify_fee_urgency(rem, st)
        tier5_counts[t5] += 1
        if t4 in tier4_by_type:
            tier4_counts[t4] += 1
            tier4_by_type[t4][pt] += 1
        fee_type_counts[pt] += 1
        fee_status_counts[st] += 1
        rem_disp = f"已逾期 {abs(rem)} 天" if (rem is not None and rem < 0) else (f"剩余 {rem} 天" if rem is not None else "-")
        fee_records_clean.append({
            "专利名称": _text(r.get("patentName")),
            "申请号": _text(r.get("patentApplicationNum")),
            "公开/公告号": _text(r.get("patentPubNum")),
            "专利类型": pt,
            "应缴日期": _text(r.get("patentPaidDate")),
            "剩余天数数值": rem if rem is not None else 99999,
            "剩余天数": rem_disp,
            "紧迫度分层": t5,
            "四级分档": t4,
            "法律状态": st,
            "申请日期": _text(r.get("patentApplicationDate")),
            "处置建议": act,
        })

    fee_records_clean.sort(key=lambda x: (x["剩余天数数值"], 0 if "发明授权" in x["专利类型"] else 1, x["申请号"]))
    overdue_total = tier4_counts["已逾期失效 (<0天)"]
    overdue_grace_cnt = tier5_counts["已逾期滞纳宽限期 (<0天)"]
    overdue_lapsed_cnt = tier5_counts["已逾期失效/放弃 (<0天)"]
    urgent_30_cnt = tier5_counts["30天内极速续费 (0–30天)"]
    urgent_31_90_cnt = tier5_counts["31–90天内紧急续费 (31–90天)"]
    urgent_90_total = tier4_counts["90天内紧急续费 (0–90天)"]
    warn_180_cnt = tier4_counts["180天内预警 (91–180天)"]
    safe_cnt = tier4_counts["安全在期 (>180天)"]
    overdue_inv_cnt = tier4_by_type["已逾期失效 (<0天)"].get("发明授权", 0)
    urgent90_inv_cnt = tier4_by_type["90天内紧急续费 (0–90天)"].get("发明授权", 0)

    fee_tier_rows = [
        {
            "tier": t,
            "count": tier5_counts.get(t, 0),
            "share_pct": f"{tier5_counts.get(t, 0) / max(1, len(fee_records_clean)) * 100:.1f}%" if fee_records_clean else "-",
        }
        for t in tier5_order
    ]
    fee_tier4_rows = [
        {
            "tier": t,
            "count": tier4_counts.get(t, 0),
            "share_pct": f"{tier4_counts.get(t, 0) / max(1, len(fee_records_clean)) * 100:.1f}%" if fee_records_clean else "-",
            "inv_lic": tier4_by_type[t].get("发明授权", 0),
            "utility": tier4_by_type[t].get("实用新型", 0),
            "design": tier4_by_type[t].get("外观设计", 0),
            "inv_app": tier4_by_type[t].get("发明申请", 0),
        }
        for t in tier4_order
    ]

    # --- 2. Patent Transfer Flow & Internal vs External Audit ---
    group_tokens = _extract_group_tokens(enterprise)
    cp_probe_map: Dict[str, Dict[str, Any]] = {}
    for cp in (probe_result or {}).get("classified_counterparties") or []:
        if isinstance(cp, Mapping) and cp.get("name"):
            cp_probe_map[str(cp["name"])] = dict(cp)

    dir_counts: Counter[str] = Counter()
    rel_counts: Counter[str] = Counter()
    tr_from_counts: Counter[str] = Counter()
    tr_to_counts: Counter[str] = Counter()
    tr_year_counts: Counter[str] = Counter()
    tr_type_counts: Counter[str] = Counter()
    tr_records_clean: List[Dict[str, Any]] = []

    for r in tr_list:
        froms = _extract_names(r.get("transferorList"))
        tos = _extract_names(r.get("assigneeList"))
        is_from = any(enterprise == n for n in froms)
        is_to = any(enterprise == n for n in tos)
        if is_from and is_to:
            direction = "共权调整/扩权归集"
        elif is_to:
            direction = "受让转入"
        elif is_from:
            direction = "对外/子公司转出"
        else:
            direction = "关联流转"
        dir_counts[direction] += 1

        others = [n for n in list(dict.fromkeys(froms + tos)) if n != enterprise]
        if not others:
            rel_tag = "内部权属更名/自持调整"
            verify_src = "主体一致"
        else:
            probed_aff = [cp_probe_map[n]["is_affiliate"] for n in others if n in cp_probe_map]
            if probed_aff and all(probed_aff):
                rel_tag = "集团内部流转"
                verify_src = "工商股权/高管核验确认"
            elif all(
                (cp_probe_map[n]["is_affiliate"] if n in cp_probe_map else _is_group_name_match(n, group_tokens))
                for n in others
            ):
                rel_tag = "集团内部流转"
                verify_src = "工商核验/集团字号一致"
            else:
                rel_tag = "外部第三方交易"
                verify_src = "工商核验无直接关联" if any(n in cp_probe_map for n in others) else "非本集团字号主体"
        rel_counts[rel_tag] += 1

        for n in froms:
            if n != enterprise:
                tr_from_counts[n] += 1
        for n in tos:
            if n != enterprise:
                tr_to_counts[n] += 1
        tdate = _text(r.get("patentTransferDate"))
        if len(tdate) >= 4 and tdate[:4].isdigit():
            tr_year_counts[tdate[:4]] += 1
        ptype = _text(r.get("patentType"))
        tr_type_counts[ptype] += 1

        tr_records_clean.append({
            "专利名称": _text(r.get("patentName")),
            "申请号": _text(r.get("patentApplicationNum")),
            "专利类型": ptype,
            "转让日期": tdate,
            "流转方向": direction,
            "交易属性": rel_tag,
            "核验依据": verify_src,
            "转出方": "、".join(froms) or "-",
            "受让方": "、".join(tos) or "-",
            "法律状态": _text(r.get("calPatentLegalStatus")),
        })

    def _tag_cp_nature(nm: str) -> str:
        if nm in cp_probe_map:
            return str(cp_probe_map[nm].get("affiliation") or "-")
        return "集团关联实体（字号一致）" if _is_group_name_match(nm, group_tokens) else "外部第三方主体"

    top_transferors = [
        {"name": nm, "count": cnt, "share_pct": f"{cnt / max(1, len(tr_records_clean)) * 100:.1f}%", "nature": _tag_cp_nature(nm)}
        for nm, cnt in tr_from_counts.most_common(10)
    ]
    top_assignees = [
        {"name": nm, "count": cnt, "share_pct": f"{cnt / max(1, len(tr_records_clean)) * 100:.1f}%", "nature": _tag_cp_nature(nm)}
        for nm, cnt in tr_to_counts.most_common(10)
    ]
    internal_tr_cnt = rel_counts.get("集团内部流转", 0) + rel_counts.get("内部权属更名/自持调整", 0)
    external_tr_cnt = rel_counts.get("外部第三方交易", 0)
    internal_tr_pct = round(internal_tr_cnt / max(1, len(tr_records_clean)) * 100.0, 1) if tr_records_clean else 0.0

    # --- 3. Patent Rejection & Agency Audit ---
    rej_agency_counts: Counter[str] = Counter()
    rej_bucket_counts: Counter[str] = Counter()
    prosecution_months: List[float] = []
    rej_records_clean: List[Dict[str, Any]] = []

    for r in rej_list:
        ag = _text(r.get("patentAgency"), "未委托/自申")
        rej_agency_counts[ag] += 1
        rem = _int(r.get("patentRejectedRemainDateNum"))
        if rem is None:
            rb = "未披露"
            rem_disp = "-"
        elif rem < 0:
            rb = "已超复审期 (<0天)"
            rem_disp = f"已超期 {abs(rem)} 天"
        elif rem <= 7:
            rb = "≤7天极急复审"
            rem_disp = f"剩余 {rem} 天"
        elif rem <= 15:
            rb = "8–15天紧急复审"
            rem_disp = f"剩余 {rem} 天"
        elif rem <= 30:
            rb = "16–30天复审预警"
            rem_disp = f"剩余 {rem} 天"
        else:
            rb = ">30天在期复审"
            rem_disp = f"剩余 {rem} 天"
        rej_bucket_counts[rb] += 1

        ad = parse_date_str(r.get("patentApplicationDate"))
        rd = parse_date_str(r.get("patentRejectedDate"))
        dur_mo: Optional[float] = None
        if ad and rd and rd >= ad:
            dur_mo = round((rd - ad).days / 30.4375, 1)
            prosecution_months.append(dur_mo)

        rej_records_clean.append({
            "专利名称": _text(r.get("patentName")),
            "申请号": _text(r.get("patentApplicationNum")),
            "公开/公告号": _text(r.get("patentPubNum")),
            "专利类型": _text(r.get("patentType")),
            "代理机构": ag,
            "申请日期": _text(r.get("patentApplicationDate")),
            "驳回日期": _text(r.get("patentRejectedDate")),
            "审查周期(月)": f"{dur_mo:.1f}" if dur_mo is not None else "-",
            "复审剩余数值": rem if rem is not None else 99999,
            "复审剩余天数": rem_disp,
            "复审紧迫度": rb,
            "法律状态": _text(r.get("calPatentLegalStatus")),
        })

    rej_records_clean.sort(key=lambda x: (x["复审剩余数值"], x["申请号"]))
    avg_pros_mo = round(sum(prosecution_months) / len(prosecution_months), 1) if prosecution_months else None
    agency_rej_rows = [
        {"agency": ag, "count": cnt, "share_pct": f"{cnt / max(1, len(rej_records_clean)) * 100:.1f}%"}
        for ag, cnt in rej_agency_counts.most_common(10)
    ]

    # --- 4. Patent Pledge Recency Audit (risk_time_split) ---
    pl_split = split_patent_pledge_by_recency(pl_list)
    pl_records_clean: List[Dict[str, Any]] = []
    for bucket_key, bucket_lbl in (("current", "关注组"), ("historical", "历史组"), ("undated", "日期未披露")):
        for r in pl_split.get(bucket_key) or []:
            pledgees = "、".join(_extract_names(r.get("patentPledgee") or r.get("pledgeeName"))) or "-"
            pl_records_clean.append({
                "专利名称": _text(r.get("patentName")),
                "申请号": _text(r.get("patentApplicationNum")),
                "专利类型": _text(r.get("patentType")),
                "质权人": pledgees,
                "质押登记日": _text(r.get("pledgeRegDate")),
                "法律状态": _text(r.get("calPatentLegalStatus")),
                "时效分层": bucket_lbl,
                "代理机构": _text(r.get("patentAgency")),
            })
    uniq_pledge_apps = len({r["申请号"] for r in pl_records_clean if r["申请号"] != "-"})

    # --- 5. Unified Dual-Track Risk Split ---
    risk_dual = build_patent_risk_dual_track(
        pledge_records=pl_list,
        fee_records=fee_list,
        rejection_records=rej_list,
        rejection_total=rej_total,
        terminated_stat_count=port["terminated_failed_count"],
    )

    # --- 6. Metrics, Executive Cards & Formal Caliber ---
    fee_unavailable = fee_total is None and not fee_records_clean
    fee_total_hint = (
        f"已核查 {len(fee_records_clean):,} 件，上游总量待确认"
        if fee_total is None else
        f"本次纳入全量/深度分析 {len(fee_records_clean):,} 件（覆盖 {round(len(fee_records_clean) / max(1, fee_total) * 100, 1)}%）"
    )
    metrics = [
        {"label": "企业专利总量", "value": f"{port['total_patents']:,} 件", "hint": f"发明授权 {port['inv_lic']:,} 件｜实用新型 {port['utility']:,} 件｜有效率约 {port['validity_rate_pct']:.1f}%"},
        {"label": "待缴年费预警队列", "value": fee_total_display, "hint": fee_total_hint},
        {"label": "已逾期/滞纳宽限期", "value": f"{overdue_total} 件", "hint": f"宽限期可补缴挽救 {overdue_grace_cnt} 件（含发明授权 {overdue_inv_cnt} 件）｜已终止/放弃 {overdue_lapsed_cnt} 件"},
        {"label": "90天内紧急续费", "value": f"{urgent_90_total:,} 件", "hint": f"30天内极速续费 {urgent_30_cnt} 件｜31–90天内 {urgent_31_90_cnt:,} 件（含发明授权 {urgent90_inv_cnt} 件）"},
        {"label": "专利转让流转总量", "value": f"{tr_total:,} 件", "hint": f"近样本 {len(tr_records_clean)} 件中集团内部流转约 {internal_tr_pct:.1f}%｜外部交易 {external_tr_cnt} 件"},
        {"label": "驳回复审与质押", "value": f"驳回 {rej_total} / 质押 {pl_total}", "hint": f"关注组 {pl_split['current_count']} 条｜历史组 {pl_split['historical_count']} 条"},
    ]

    top_ag_txt = f"「{agency_rej_rows[0]['agency']}」（{agency_rej_rows[0]['count']} 件，占样本 {agency_rej_rows[0]['share_pct']}）" if agency_rej_rows else "暂未披露"
    top_to_txt = f"「{top_assignees[0]['name']}」（{top_assignees[0]['count']} 件）" if top_assignees else "-"
    top_ext_names = [r["转出方"] if r["流转方向"] == "受让转入" else r["受让方"] for r in tr_records_clean if r["交易属性"] == "外部第三方交易"][:3]
    ext_hint = f"，外部交易涉及 {'、'.join(dict.fromkeys(top_ext_names))}" if top_ext_names else ""

    exec_cards = [
        {
            "tone": "warn" if overdue_grace_cnt > 0 else "ok",
            "tag": "高紧迫 · 年费宽限挽救" if overdue_grace_cnt > 0 else "年费维护状态良好",
            "title": f"已逾期 {overdue_total} 件（含 {overdue_inv_cnt} 件高价值发明授权）",
            "body": (
                f"年费预警队列共计 {fee_total_display}（实采核查 {len(fee_records_clean):,} 件），其中已过应缴日 {overdue_total} 件"
                f"（{overdue_grace_cnt} 件仍处6个月滞纳宽限期可补缴挽救、{overdue_lapsed_cnt} 件已终止/放弃）；"
                f"另有 30 天内极速续费 {urgent_30_cnt} 件、31–90 天内续费 {urgent_31_90_cnt:,} 件。"
                f"建议优先对逾期及 30 天内到期的 {overdue_inv_cnt + sum(1 for r in fee_records_clean if 0 <= r['剩余天数数值'] <= 30 and '发明授权' in r['专利类型'])} 件发明授权专利执行分级续缴审批。"
            ),
        },
        {
            "tone": "navy",
            "tag": "资产运营 · 权属流转",
            "title": f"累计转让 {tr_total:,} 件，内部协同占约 {internal_tr_pct:.1f}%",
            "body": (
                f"在近期 {len(tr_records_clean)} 件转让样本中，共权调整/扩权归集 {dir_counts['共权调整/扩权归集']} 件、"
                f"子公司/对外转出 {dir_counts['对外/子公司转出']} 件、受让转入 {dir_counts['受让转入']} 件；"
                f"集团内部流转 {internal_tr_cnt} 件（约 {internal_tr_pct:.1f}%），主要承接主体为 {top_to_txt}；"
                f"外部第三方交易 {external_tr_cnt} 件{ext_hint}，体现以集团产业基地协同配置为主、辅以定向外部收购的 IP 运营格局。"
            ),
        },
        {
            "tone": "accent" if rej_total > 0 else "ok",
            "tag": "审查质量 · 代理考核",
            "title": f"累计驳回 {rej_total} 件，头部代理占样本 {agency_rej_rows[0]['share_pct'] if agency_rej_rows else '-'}",
            "body": (
                f"共检索到驳回复审记录 {rej_total} 件（本次核查最新 {len(rej_records_clean)} 件，均处发明实审驳回复审窗口），"
                f"其中 15 天内复审截止极急案件 {rej_bucket_counts['≤7天极急复审'] + rej_bucket_counts['8–15天紧急复审']} 件"
                + (f"，申请至驳回平均历时约 {avg_pros_mo} 个月" if avg_pros_mo is not None else "")
                + f"。驳回件最集中代理机构为 {top_ag_txt}，建议纳入年度代理所答辩质量与通过率复盘。"
            ),
        },
        {
            "tone": "warn" if pl_list else "navy",
            "tag": "质押风控 · 时效分层",
            "title": f"质押关注组 {pl_split['current_count']} 条 / 历史组 {pl_split['historical_count']} 条",
            "body": (
                f"累计检出专利质押记录 {pl_total} 条（去重后涉及 {uniq_pledge_apps} 件专利），经时效分层核验："
                f"关注组 {pl_split['current_count']} 条，历史组 {pl_split['historical_count']} 条。"
                "融资、许可或并购前应逐件核验质押登记当前状态。"
            ),
        },
    ]

    if fee_unavailable:
        for metric in metrics[2:4]:
            metric.update(value="待确认", hint="本次尚未收到可核查的年费明细")
        exec_cards[0] = {
            "tone": "warn", "tag": "年费查询状态", "title": "年费预警队列总量待确认",
            "body": "本次尚未收到可核查的年费明细，确认查询状态后再核对续费期限。",
        }
    exec_summary = [f"【{c['tag']}】{c['title']}：{c['body']}" for c in exec_cards]
    fee_audit_summary = (
        "年费预警队列总量待确认，本次尚未收到可核查的年费明细。"
        if fee_unavailable else
        f"年费预警队列 {fee_total_display}（本次核查 {len(fee_records_clean):,} 件），检出已逾期 {overdue_total} 件（含 {overdue_grace_cnt} 件宽限期可挽救）及 90 天内紧急续费 {urgent_90_total:,} 件；"
    )
    abstract = (
        f"本专报围绕「{enterprise}」开展专利资产运营、年费续期预警、权属流转、驳回复审与质押时效专项审计。"
        f"企业累计专利 {port['total_patents']:,} 件（发明授权 {port['inv_lic']:,} 件、有效率约 {port['validity_rate_pct']:.1f}%）；"
        f"{fee_audit_summary}"
        f"专利转让累计 {tr_total:,} 件，近样本集团内部流转占约 {internal_tr_pct:.1f}%；"
        f"驳回复审 {rej_total} 件，专利质押关注组 {pl_split['current_count']} 条、历史组 {pl_split['historical_count']} 条。"
    )

    gen_at = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    core: Dict[str, Any] = {
        "scenario_mode": "ip_audit",
        "sections": [
            {"key": "portfolio_overview", "title": "专利资产基本盘", "kind": "kv"},
            {"key": "fee_audit", "title": "年费续期倒计时与失效审计", "kind": "table"},
            {"key": "transfer_audit", "title": "专利转让流向与内外部结构", "kind": "table"},
            {"key": "rejection_audit", "title": "驳回复审与代理机构考核", "kind": "table"},
            {"key": "pledge_audit", "title": "专利质押时效分层", "kind": "table"},
        ],
        "portfolio_overview": port,
        "ip_audit": {
            "enterprise": enterprise,
            "short_name": short_enterprise_name(enterprise),
            "portfolio": port,
            "fee_audit": {
                "total_upstream": fee_total,
                "sample_count": len(fee_records_clean),
                "overdue_total": overdue_total,
                "overdue_grace_count": overdue_grace_cnt,
                "overdue_lapsed_count": overdue_lapsed_cnt,
                "overdue_invention_count": overdue_inv_cnt,
                "urgent_30_count": urgent_30_cnt,
                "urgent_31_90_count": urgent_31_90_cnt,
                "urgent_90_total": urgent_90_total,
                "urgent_90_invention_count": urgent90_inv_cnt,
                "warn_180_count": warn_180_cnt,
                "safe_count": safe_cnt,
                "tier5_rows": [] if fee_unavailable else fee_tier_rows,
                "tier4_rows": [] if fee_unavailable else fee_tier4_rows,
                "type_breakdown": [{"type": k, "count": v, "share_pct": f"{v / max(1, len(fee_records_clean)) * 100:.1f}%"} for k, v in fee_type_counts.most_common()],
                "status_breakdown": [{"status": k, "count": v} for k, v in fee_status_counts.most_common(10)],
                "records": fee_records_clean,
            },
            "transfer_audit": {
                "total_upstream": tr_total,
                "sample_count": len(tr_records_clean),
                "direction_breakdown": [{"direction": k, "count": v, "share_pct": f"{v / max(1, len(tr_records_clean)) * 100:.1f}%"} for k, v in dir_counts.most_common()],
                "internal_count": internal_tr_cnt,
                "external_count": external_tr_cnt,
                "internal_share_pct": internal_tr_pct,
                "external_share_pct": round(100.0 - internal_tr_pct, 1) if tr_records_clean else 0.0,
                "top_transferors": top_transferors,
                "top_assignees": top_assignees,
                "annual_trend": [{"year": y, "count": c} for y, c in sorted(tr_year_counts.items())],
                "type_mix": [{"type": k, "count": v} for k, v in tr_type_counts.most_common()],
                "counterparty_matrix": list((probe_result or {}).get("classified_counterparties") or []),
                "records": tr_records_clean,
            },
            "rejection_audit": {
                "total_upstream": rej_total,
                "sample_count": len(rej_records_clean),
                "avg_prosecution_months": avg_pros_mo,
                "countdown_buckets": [
                    {"bucket": b, "count": rej_bucket_counts.get(b, 0)}
                    for b in ("≤7天极急复审", "8–15天紧急复审", "16–30天复审预警", ">30天在期复审", "已超复审期 (<0天)")
                    if rej_bucket_counts.get(b, 0) > 0
                ],
                "agency_distribution": agency_rej_rows,
                "records": rej_records_clean,
            },
            "pledge_audit": {
                "total_upstream": pl_total,
                "unique_patents": uniq_pledge_apps,
                "active_count": pl_split["current_count"],
                "historical_count": pl_split["historical_count"],
                "records": pl_records_clean,
            },
        },
        "pledge_records": pl_list,
        "fee_records": fee_list[:300],
        "transfer_records": tr_list[:300],
        "rejection_records": rej_list[:100],
    }

    pop = sum(1 for k in ("portfolio_overview", "fee_audit", "transfer_audit", "rejection_audit", "pledge_audit") if (
        (k == "portfolio_overview" and port["total_patents"] > 0)
        or (k == "fee_audit" and len(fee_records_clean) > 0)
        or (k == "transfer_audit" and len(tr_records_clean) > 0)
        or (k == "rejection_audit" and len(rej_records_clean) > 0)
        or (k == "pledge_audit" and len(pl_records_clean) > 0)
    ))
    quality_report = {
        "total_sections": 5,
        "populated_sections": pop,
        "empty_sections": 5 - pop,
        "coverage_pct": round(pop / 5 * 100),
    }

    products = [
        {"name": "专利统计", "product_id": "66d5b7df537c3f61d646c230"},
        {"name": "专利年费预警", "product_id": "66d5b7df537c3f61d646c21c"},
        {"name": "专利转让记录", "product_id": "66d5b7df537c3f61d646c25b"},
        {"name": "专利驳回复审", "product_id": "66d5b7df537c3f61d646c26f"},
        {"name": "专利质押登记", "product_id": "66d5b7e0537c3f61d646c37d"},
    ]
    if deep_probe_enabled:
        products.append({"name": "工商与四级股权穿透", "product_id": "66b0a51fce5e524754b85009"})

    report: Dict[str, Any] = {
        "schema_version": "v2",
        "report_type": "patent_ip_audit",
        "title": f"{enterprise} · 专利资产运营与年费预警专项审计报告",
        "subject": {
            "mode": "ip_audit",
            "enterprise": enterprise,
            "matchKeyword": enterprise,
            "keywordType": "name",
            "match_raw": enterprise,
            "resolved": True,
        },
        "abstract": abstract,
        "summary": abstract,
        "executive_highlights": exec_cards,
        "executive_summary": exec_summary,
        "metrics": metrics,
        "caliber": {
            "match_target": enterprise,
            "match_type": "企业全称精准匹配（专利资产运营、年费续期、转让流向、驳回复审及质押全维审计）",
            "data_scope": (
                f"分析对象为「{enterprise}」，覆盖全量专利存量统计（{port['total_patents']:,} 件）、"
                f"年费预警队列（实采 {len(fee_records_clean):,} / 上游 {fee_total_display}）、"
                f"近期专利转让明细（实采 {len(tr_records_clean)} / 上游 {tr_total:,} 件）、"
                f"驳回复审记录（实采 {len(rej_records_clean)} / 上游 {rej_total} 件）及专利质押记录（{pl_total} 条）。"
            ),
            "reference_basis": (
                "国家知识产权局公开专利统计、年费应缴与宽限期队列、专利权转移备案、发明专利驳回复审期限公告、质押登记公示及交易对手工商股权穿透记录。"
                if deep_probe_enabled
                else "国家知识产权局公开专利统计、年费应缴与宽限期队列、专利权转移备案、发明专利驳回复审期限公告及质押登记公示。"
            ),
            "products": [p["name"] for p in products],
            "limit": (
                "1. 年费滞纳宽限期口径：年费预警数据源聚焦近 6 个月逾期宽限期（-180 至 -1 天）及未来 90 天内到期专利，超 90 天远期专利不在此紧急预警池中；逾期未满 6 个月且未终止的专利仍可通过补缴年费+滞纳金挽救。"
                " 2. 申请与授权分列纪律：发明申请与发明授权分属不同审查批次，严禁直接相除作为通过率。"
                + (
                    " 3. 转让内外部定性：结合工商四级股权/实控人/高管核验与集团字号特征综合判定，未穿透的尾部主体建议签约或并购前人工复核。"
                    if deep_probe_enabled
                    else " 3. 转让内外部定性：基于公开转让主体名称与集团字号特征初步归类，签约或并购前建议对交易对手方开展人工股权核验。"
                )
                + " 4. 法律意见边界：本审计报告用于企业 IP 资产内控、年费排期与尽调初筛，不替代专利代理师官方系统实时缴费核对与正式法律意见书。"
            ),
        },
        "core_analysis": core,
        "representative_records": fee_records_clean[:20],
        "insights": [
            {"feature": c["title"], "evidence": c["tag"], "interpretation": c["body"]}
            for c in exec_cards
        ],
        "risk_dual_track": risk_dual,
        "data_source": {
            "mcp_server": "patent-mcp-server",
            "scenario_mode": "ip_audit",
            "products": products,
            "generated_at": gen_at,
            "dry_run": dry_run,
            "quality_report": quality_report,
            "data_hygiene": data_hygiene,
            "enabled_modules": {"mode": "ip_audit", "deep_probe_enabled": deep_probe_enabled},
        },
    }
    if paginated_map:
        report = attach_pagination(report, paginated_map)
    return report


@paid_call_scope
def build_ip_audit_payload(
    raw_enterprise: str,
    *,
    keyword_type: str = "name",
    page_size: int = 50,
    max_pages: int = 6,
    fee_max_pages: int = 40,
    transfer_recheck_pages: int = 0,
    transfer_recheck_page_sizes: Sequence[int] = (),
    transfer_counterparty_pages: int = 0,
    deep_probe: bool = True,
    probe_top: int = 10,
    resolve_fn: Optional[Callable[[str], Dict[str, Any]]] = None,
    call_fn: Optional[Callable[[str, Dict[str, Any]], Any]] = None,
) -> Dict[str, Any]:
    """Live collection & modeling for `--mode ip_audit` (100% single-MCP closed loop)."""
    if call_fn is None:
        from compose_report import _safe_call
        call_fn = _safe_call
    if resolve_fn is None:
        from compose_report import resolve_enterprise_name
        resolve_fn = resolve_enterprise_name

    ps = min(max(int(page_size or 50), 1), 50)
    mp = max(1, int(max_pages or 6))
    fmp = max(1, int(fee_max_pages or 40))
    validate_transfer_recheck_page_sizes(transfer_recheck_page_sizes, ps, transfer_recheck_pages)
    validate_transfer_counterparty_pages(transfer_counterparty_pages, keyword_type)

    resolved = resolve_fn(raw_enterprise)
    enterprise = resolved.get("enterprise") or raw_enterprise
    mk_args = {"matchKeyword": enterprise, "keywordType": keyword_type}

    stats_raw = call_fn("patent_bigdata_patent_stats", mk_args)
    fee_raw = collect_fee_pages(call_fn, mk_args, page_size=ps, max_pages=fmp)
    # 年费待核只停止同一主体的年费翻页，其他维度仍有各自的采集依据。
    tr_clean, t_aud = collect_transfer_pages(
        call_fn, mk_args, page_size=ps, max_pages=mp, recheck_pages=transfer_recheck_pages,
        recheck_page_sizes=transfer_recheck_page_sizes, counterparty_pages=transfer_counterparty_pages,
        dataset="专利转让明细",
    )
    rejection_raw = call_fn("patent_bigdata_rejection_info", mk_args)
    pledge_raw = call_fn("patent_bigdata_pledge_info", mk_args)

    fee_clean, f_aud = clean_patent_payload(
        fee_raw, dataset="专利年费预警队列",
        key_fields=("_id", "patentApplicationNum", "patentPaidDate"),
        date_fields=("patentPaidDate", "patentApplicationDate"),
    )
    rej_clean, r_aud = clean_patent_payload(
        rejection_raw, dataset="专利驳回复审",
        key_fields=("_id", "patentApplicationNum", "patentRejectedDate"),
        date_fields=("patentRejectedDate", "patentApplicationDate"),
    )
    pl_clean, p_aud = clean_patent_payload(
        pledge_raw, dataset="专利质押登记",
        key_fields=("_id", "patentApplicationNum", "pledgeRegDate"),
        date_fields=("pledgeRegDate", "patentApplicationDate"),
    )
    data_hygiene = summarize_hygiene([f_aud, t_aud, r_aud, p_aud])

    probe_res: Optional[Dict[str, Any]] = None
    if deep_probe and probe_top > 0:
        from patent_forensics import extract_ip_counterparties
        raw_cps = extract_ip_counterparties(
            enterprise, [], _extract_list(tr_clean), _extract_list(pl_clean)
        )
        if raw_cps:
            probe_res = probe_ip_counterparties(enterprise, raw_cps, max_entities=probe_top)

    report = _assemble_ip_audit_payload(
        enterprise=enterprise,
        stats_raw=stats_raw,
        fee_raw=fee_clean,
        transfer_raw=tr_clean,
        rejection_raw=rej_clean,
        pledge_raw=pl_clean,
        probe_result=probe_res,
        data_hygiene=data_hygiene,
        paginated_map={"专利年费预警队列": fee_raw, "专利转让明细": tr_clean},
        dry_run=False,
        deep_probe_enabled=deep_probe,
    )
    append_transfer_disclosure(report, "专利转让明细", tr_clean)
    return report


def build_ip_audit_dry_run_payload(
    enterprise: str = "示例新能源科技股份有限公司",
    *,
    deep_probe: bool = True,
) -> Dict[str, Any]:
    ent = (enterprise or "示例新能源科技股份有限公司").strip()
    stats_raw = {
        "patentTypeStat": {
            "inventionAppPatentCount": 1240,
            "inventionLicPatentCount": 980,
            "utilityModelPatentCount": 1520,
            "appearanceDesignPatentCount": 310,
        },
        "patentDivAppLegalStat": [
            {"patentDivAppLegal": "授权", "patentCount": 2410},
            {"patentDivAppLegal": "实质审查的生效", "patentCount": 680},
            {"patentDivAppLegal": "专利权终止", "patentCount": 520},
            {"patentDivAppLegal": "发明专利申请公布后的驳回", "patentCount": 190},
        ],
    }
    fee_raw = {
        "total": 6,
        "resultList": [
            {"_id": "f1", "patentName": "一种高镍三元正极材料涂覆方法", "patentApplicationNum": "CN201910112233.1", "patentPubNum": "CN111223344B", "patentType": "发明授权", "patentPaidDate": "2026-07-15", "patentPaidRemainDateNum": -146, "calPatentLegalStatus": "授权", "patentApplicationDate": "2019-07-15"},
            {"_id": "f2", "patentName": "一种电芯防爆阀结构", "patentApplicationNum": "CN201820445566.2", "patentPubNum": "CN208991122U", "patentType": "实用新型", "patentPaidDate": "2026-06-20", "patentPaidRemainDateNum": -171, "calPatentLegalStatus": "专利权终止", "patentApplicationDate": "2018-06-20"},
            {"_id": "f3", "patentName": "固态电解质成膜工艺及电芯", "patentApplicationNum": "CN202110778899.3", "patentPubNum": "CN114556677B", "patentType": "发明授权", "patentPaidDate": "2026-12-22", "patentPaidRemainDateNum": 14, "calPatentLegalStatus": "授权", "patentApplicationDate": "2021-12-22"},
            {"_id": "f4", "patentName": "液冷电池包热管理底板", "patentApplicationNum": "CN202220998877.4", "patentPubNum": "CN217889900U", "patentType": "实用新型", "patentPaidDate": "2027-02-10", "patentPaidRemainDateNum": 64, "calPatentLegalStatus": "授权", "patentApplicationDate": "2022-02-10"},
            {"_id": "f5", "patentName": "充放电均衡控制电路", "patentApplicationNum": "CN202010334455.5", "patentPubNum": "CN113334455B", "patentType": "发明授权", "patentPaidDate": "2027-04-18", "patentPaidRemainDateNum": 131, "calPatentLegalStatus": "授权", "patentApplicationDate": "2020-04-18"},
            {"_id": "f6", "patentName": "车用模组端板外观", "patentApplicationNum": "CN202330112233.6", "patentPubNum": "CN308112233S", "patentType": "外观设计", "patentPaidDate": "2027-08-20", "patentPaidRemainDateNum": 255, "calPatentLegalStatus": "授权", "patentApplicationDate": "2023-08-20"},
        ],
    }
    tr_raw = {
        "total": 4,
        "resultList": [
            {"patentId": "t1", "patentName": "快充锂电负极极片结构", "patentApplicationNum": "CN202310011223.4", "patentType": "发明授权", "patentTransferDate": "2026-08-18", "transferorList": [{"name": ent}], "assigneeList": [{"name": ent}, {"name": f"{short_enterprise_name(ent)}电池制造有限公司"}], "calPatentLegalStatus": "专利申请权、专利权的转移"},
            {"patentId": "t2", "patentName": "高压直流继电器保护电路", "patentApplicationNum": "CN202210556677.8", "patentType": "发明授权", "patentTransferDate": "2026-05-12", "transferorList": [{"name": "示例外部传感科技有限公司"}], "assigneeList": [{"name": ent}], "calPatentLegalStatus": "专利申请权、专利权的转移"},
            {"patentId": "t3", "patentName": "储能集装箱散热风道", "patentApplicationNum": "CN202420123456.1", "patentType": "实用新型", "patentTransferDate": "2025-11-04", "transferorList": [{"name": ent}], "assigneeList": [{"name": f"{short_enterprise_name(ent)}储能系统有限公司"}], "calPatentLegalStatus": "专利申请权、专利权的转移"},
        ],
    }
    rej_raw = {
        "rejectionPatentCount": 28,
        "rejectionPatentList": [
            {"_id": "r1", "patentName": "基于AI预测的电池SOH估计算法", "patentApplicationNum": "CN202310889900.1", "patentPubNum": "CN117889900A", "patentType": "发明申请", "patentAgency": "示例远景知识产权代理有限公司", "patentApplicationDate": "2023-06-10", "patentRejectedDate": "2026-09-14", "patentRejectedRemainDateNum": 5, "calPatentLegalStatus": "实质审查的生效"},
            {"_id": "r2", "patentName": "无钴正极前驱体共沉淀方法", "patentApplicationNum": "CN202211223344.2", "patentPubNum": "CN116223344A", "patentType": "发明申请", "patentAgency": "示例远景知识产权代理有限公司", "patentApplicationDate": "2022-10-08", "patentRejectedDate": "2026-09-25", "patentRejectedRemainDateNum": 16, "calPatentLegalStatus": "实质审查的生效"},
            {"_id": "r3", "patentName": "双面水冷模组密封工艺", "patentApplicationNum": "CN202310445566.3", "patentPubNum": "CN117445566A", "patentType": "发明申请", "patentAgency": "示例华南专利代理事务所", "patentApplicationDate": "2023-04-12", "patentRejectedDate": "2026-10-02", "patentRejectedRemainDateNum": 23, "calPatentLegalStatus": "实质审查的生效"},
        ],
    }
    pl_raw = {
        "pledgePatentCount": 1,
        "pledgePatentList": [
            {"_id": "p1", "patentName": "早期磷酸铁锂正极制备工艺", "patentApplicationNum": "CN201510112233.9", "patentType": "发明授权", "patentPledgee": "示例商业银行科技支行", "pledgeRegDate": "2023-09-18", "calPatentLegalStatus": "专利权质押登记、变更及注销", "patentAgency": "示例华南专利代理事务所"},
        ],
    }
    probe = (
        {
            "probed_count": 2,
            "classified_counterparties": [
                {"name": f"{short_enterprise_name(ent)}电池制造有限公司", "ip_role": "转让受让人", "count": 1, "oper_status": "存续", "affiliation": "内部关联方/集团实体", "evidence_chain": "直接控股子公司（100%持股）", "is_affiliate": True},
                {"name": "示例外部传感科技有限公司", "ip_role": "转让人", "count": 1, "oper_status": "存续", "affiliation": "外部第三方主体", "evidence_chain": "未发现1–4级共同股权、实控人或高管交叉", "is_affiliate": False},
            ],
            "errors": [],
        }
        if deep_probe
        else None
    )
    hyg = summarize_hygiene([{"dataset": "专利资产运营审计", "raw_count": 13, "dedup_removed": 0, "clean_count": 13, "anomaly_count": 0, "anomalies": []}])
    return _assemble_ip_audit_payload(
        enterprise=ent,
        stats_raw=stats_raw,
        fee_raw=fee_raw,
        transfer_raw=tr_raw,
        rejection_raw=rej_raw,
        pledge_raw=pl_raw,
        probe_result=probe,
        data_hygiene=hyg,
        paginated_map={},
        dry_run=True,
        deep_probe_enabled=bool(deep_probe),
    )


# --------------------------------------------------------------------------- #
# Scenario 2: Multi-Peer Patent & Technical Route Comparison (`compare`)
# --------------------------------------------------------------------------- #

def parse_compare_enterprises(raw: str) -> List[str]:
    parts = [p.strip() for p in re.split(r"[,，;；、\n]+", str(raw or "")) if p.strip()]
    uniq = list(dict.fromkeys(parts))
    return uniq[:6]


def _assemble_peer_compare_payload(
    *,
    peer_inputs: Sequence[Mapping[str, Any]],
    data_hygiene: Dict[str, Any],
    paginated_map: Dict[str, Any],
    dry_run: bool,
) -> Dict[str, Any]:
    peers: List[Dict[str, Any]] = []
    all_years: set[str] = set()
    ipc4_global: Counter[str] = Counter()
    sample_patents: List[Dict[str, Any]] = []
    all_pledges: List[Dict[str, Any]] = []
    all_fees: List[Dict[str, Any]] = []
    all_rejs: List[Dict[str, Any]] = []
    total_rej_sum = 0
    total_term_sum = 0

    for item in peer_inputs:
        ent = str(item.get("enterprise") or "-")
        short = short_enterprise_name(ent)
        port = parse_patent_stats_summary(item.get("stats_raw"))
        for y in port["app_by_year"]:
            all_years.add(y)
        for y in port["pub_by_year"]:
            all_years.add(y)

        sr_list = _extract_list(item.get("search_raw"))
        sr_total = _int((item.get("search_raw") or {}).get("total") if isinstance(item.get("search_raw"), Mapping) else None) or len(sr_list)
        tr_list = _extract_list(item.get("transfer_raw"))
        tr_total = _int((item.get("transfer_raw") or {}).get("total") if isinstance(item.get("transfer_raw"), Mapping) else None) or len(tr_list)
        rej_list = _extract_list(item.get("rejection_raw"))
        rej_total = _int((item.get("rejection_raw") or {}).get("rejectionPatentCount") if isinstance(item.get("rejection_raw"), Mapping) else None) or len(rej_list)
        pl_list = _extract_list(item.get("pledge_raw"))
        pl_total = _int((item.get("pledge_raw") or {}).get("pledgePatentCount") if isinstance(item.get("pledge_raw"), Mapping) else None) or len(pl_list)
        fee_list = _extract_list(item.get("fee_raw"))
        fee_total = _fee_queue_total(item.get("fee_raw"), len(fee_list))

        all_pledges.extend(pl_list)
        all_fees.extend(fee_list)
        all_rejs.extend(rej_list)
        total_rej_sum += rej_total
        total_term_sum += port["terminated_failed_count"]

        # IPC technical route profiling from multi-page patent_search
        ipc4_c: Counter[str] = Counter()
        ipc_sub_c: Counter[str] = Counter()
        ipc_bearing_patents = 0
        for rec in sr_list:
            ipcs = rec.get("patentIPC") or []
            if isinstance(ipcs, str):
                ipcs = [ipcs]
            seen4: set[str] = set()
            seen_sub: set[str] = set()
            for code in ipcs:
                m4 = re.match(r"([A-H]\d{2}[A-Z])", str(code).upper())
                if m4 and m4.group(1) not in seen4:
                    seen4.add(m4.group(1))
                    ipc4_c[m4.group(1)] += 1
                    ipc4_global[m4.group(1)] += 1
                ms = re.match(r"([A-H]\d{2}[A-Z]\d{1,3})", str(code).upper())
                if ms and ms.group(1) not in seen_sub:
                    seen_sub.add(ms.group(1))
                    ipc_sub_c[ms.group(1)] += 1
            if seen4:
                ipc_bearing_patents += 1

        # Collect balanced representative patents (prefer invention/utility with IPC first)
        ranked_sr = sorted(
            sr_list,
            key=lambda x: (0 if x.get("patentIPC") else 1, 0 if "发明" in str(x.get("patentType") or "") else 1, str(x.get("patentApplicationDate") or "")),
        )
        for rec in ranked_sr[:35]:
            raw_ipcs = rec.get("patentIPC") or []
            if isinstance(raw_ipcs, str):
                raw_ipcs = [raw_ipcs]
            sample_patents.append({
                "企业": short,
                "企业全称": ent,
                "专利名称": _text(rec.get("patentName")),
                "申请号": _text(rec.get("patentApplicationNum")),
                "专利类型": _text(rec.get("patentType")),
                "IPC分类号": "；".join(_text(c) for c in raw_ipcs[:2]) or "-",
                "申请日期": _text(rec.get("patentApplicationDate")),
                "法律状态": _text(rec.get("calPatentLegalStatus")),
                "代理机构": _text(rec.get("patentAgency")),
            })

        # Transfer internal vs external snapshot
        gtoks = _extract_group_tokens(ent)
        int_tr = 0
        for r in tr_list:
            others = [n for n in list(dict.fromkeys(_extract_names(r.get("transferorList")) + _extract_names(r.get("assigneeList")))) if n != ent]
            if not others or all(_is_group_name_match(n, gtoks) for n in others):
                int_tr += 1
        tr_int_pct = round(int_tr / max(1, len(tr_list)) * 100.0, 1) if tr_list else 0.0

        # Pledge recency via risk_time_split
        pl_sp = split_patent_pledge_by_recency(pl_list)

        # Fee overdue snapshot
        fee_overdue = sum(1 for r in fee_list if _int(r.get("patentPaidRemainDateNum")) is not None and (_int(r.get("patentPaidRemainDateNum")) or 0) < 0)

        # Top rejection agency
        rej_ags = Counter(_text(r.get("patentAgency"), "未委托/自申") for r in rej_list)
        top_rej_ag = f"{rej_ags.most_common(1)[0][0]}({rej_ags.most_common(1)[0][1]}件)" if rej_ags else "-"

        top_ipc4_list = [
            {"code": c, "label": _ipc4_label(c), "count": cnt, "share_pct": round(cnt / max(1, ipc_bearing_patents) * 100.0, 1)}
            for c, cnt in ipc4_c.most_common(5)
        ]
        top_ipc_sub_list = [{"code": c, "count": cnt} for c, cnt in ipc_sub_c.most_common(6)]
        if top_ipc4_list:
            route_summary = " + ".join(f"{x['code']}({x['label']} {x['share_pct']}%)" for x in top_ipc4_list[:3])
        else:
            route_summary = "样本未披露 IPC 分类"

        peers.append({
            "enterprise": ent,
            "short_name": short,
            "total_patents": port["total_patents"],
            "inv_app": port["inv_app"],
            "inv_lic": port["inv_lic"],
            "utility": port["utility"],
            "design": port["design"],
            "granted_stock": port["granted_stock"],
            "invention_share_pct": port["invention_share_pct"],
            "granted_inv_share_pct": port["granted_inv_share_pct"],
            "validity_rate_pct": port["validity_rate_pct"],
            "adverse_rate_pct": port["adverse_rate_pct"],
            "valid_count": port["validity_buckets"]["有效"],
            "invalid_count": port["validity_buckets"]["失效"],
            "pending_count": port["validity_buckets"]["审查中"],
            "failed_count": port["validity_buckets"]["失败"],
            "app_10y_total": port["app_10y_total"],
            "pub_10y_total": port["pub_10y_total"],
            "peak_app_year": port["peak_app_year"],
            "peak_app_count": port["peak_app_count"],
            "recent_3y_apps": port["recent_3y_apps"],
            "prior_3y_apps": port["prior_3y_apps"],
            "momentum_pct": port["momentum_pct"],
            "app_by_year": port["app_by_year"],
            "pub_by_year": port["pub_by_year"],
            "search_total": sr_total,
            "search_sample": len(sr_list),
            "ipc_bearing_patents": ipc_bearing_patents,
            "ipc4_counts": dict(ipc4_c),
            "top_ipc4": top_ipc4_list,
            "top_ipc_sub": top_ipc_sub_list,
            "route_summary": route_summary,
            "transfer_total": tr_total,
            "transfer_sample": len(tr_list),
            "transfer_internal_pct": tr_int_pct,
            "rejection_total": rej_total,
            "top_rejection_agency": top_rej_ag,
            "fee_queue_total": fee_total,
            "fee_sample": len(fee_list),
            "fee_overdue_sample": fee_overdue,
            "pledge_total": pl_total,
            "pledge_active": pl_sp["current_count"],
            "pledge_historical": pl_sp["historical_count"],
        })

    # Sort years & build aligned 10-year matrices
    years_sorted = sorted(all_years)[-10:] if all_years else []
    cur_yr = str(dt.date.today().year)
    apply_matrix = [
        {"年份": y, **{p["short_name"]: p["app_by_year"].get(y, {}).get("total", 0) for p in peers}}
        for y in years_sorted
    ]
    grant_matrix = [
        {"年份": y, **{p["short_name"]: p["pub_by_year"].get(y, {}).get("total", 0) for p in peers}}
        for y in years_sorted
    ]

    # Top 8 IPC4 cross-peer matrix
    top_ipc_codes = [c for c, _ in ipc4_global.most_common(8)]
    ipc_matrix: List[Dict[str, Any]] = []
    for code in top_ipc_codes:
        row: Dict[str, Any] = {"ipc4": code, "domain": _ipc4_label(code), "per_peer": {}}
        for p in peers:
            cnt = int(p["ipc4_counts"].get(code, 0))
            denom = max(1, int(p["ipc_bearing_patents"] or 0))
            row["per_peer"][p["short_name"]] = {
                "count": cnt,
                "share_pct": round(cnt / denom * 100.0, 1) if p["ipc_bearing_patents"] > 0 else 0.0,
            }
        ipc_matrix.append(row)

    # 5-axis relative competitiveness radar (normalized against max peer = 100)
    def _norm(val: float, max_val: float) -> float:
        return round(val / max_val * 100.0, 1) if max_val > 0 else 0.0

    mx_tot = max((p["total_patents"] for p in peers), default=1)
    mx_inv = max((p["inv_lic"] for p in peers), default=1)
    mx_val = max((p["validity_rate_pct"] for p in peers), default=1)
    mx_ish = max((p["invention_share_pct"] for p in peers), default=1)
    mx_tr = max((p["transfer_total"] for p in peers), default=1)
    radar_indicators = [
        {"name": "专利总规模", "max": 100},
        {"name": "发明授权存量", "max": 100},
        {"name": "专利有效率", "max": 100},
        {"name": "发明型占比", "max": 100},
        {"name": "权属流转活跃度", "max": 100},
    ]
    radar_series = [
        {
            "name": p["short_name"],
            "value": [
                _norm(p["total_patents"], mx_tot),
                _norm(p["inv_lic"], mx_inv),
                _norm(p["validity_rate_pct"], mx_val),
                _norm(p["invention_share_pct"], mx_ish),
                _norm(p["transfer_total"], mx_tr),
            ],
        }
        for p in peers
    ]

    # Leaders & key takeaways
    by_total = sorted(peers, key=lambda x: -x["total_patents"])
    by_inv_share = sorted(peers, key=lambda x: -x["invention_share_pct"])
    by_validity = sorted(peers, key=lambda x: -x["validity_rate_pct"])
    by_transfer = sorted(peers, key=lambda x: -x["transfer_total"])
    by_momentum = sorted([p for p in peers if p["momentum_pct"] is not None], key=lambda x: -(x["momentum_pct"] or -999))

    short_label = " vs ".join(p["short_name"] for p in peers)
    full_label = "、".join(p["enterprise"] for p in peers)

    metrics = [
        {"label": "对标企业数量", "value": f"{len(peers)} 家", "hint": short_label},
        {"label": "专利规模首位", "value": f"{by_total[0]['short_name']} ({by_total[0]['total_patents']:,} 件)", "hint": f"发明授权 {by_total[0]['inv_lic']:,} 件｜实用新型 {by_total[0]['utility']:,} 件"},
        {"label": "发明型占比首位", "value": f"{by_inv_share[0]['short_name']} ({by_inv_share[0]['invention_share_pct']:.1f}%)", "hint": f"发明授权占非申存量比约 {by_inv_share[0]['granted_inv_share_pct']:.1f}%"},
        {"label": "专利有效率首位", "value": f"{by_validity[0]['short_name']} ({by_validity[0]['validity_rate_pct']:.1f}%)", "hint": f"有效 {by_validity[0]['valid_count']:,} 件｜失效/失败率 {by_validity[0]['adverse_rate_pct']:.1f}%"},
        {"label": "来源披露转让量首位", "value": f"{by_transfer[0]['short_name']} ({by_transfer[0]['transfer_total']:,} 条)", "hint": f"样本内部流转约 {by_transfer[0]['transfer_internal_pct']:.1f}%｜待缴年费队列 {display_fee_queue_total(by_transfer[0]['fee_queue_total'])}"},
    ]

    mom_txt = (
        f"近3完整年度申请量增速首位为「{by_momentum[0]['short_name']}」（{by_momentum[0]['momentum_pct']:+.1f}%，近3年 {by_momentum[0]['recent_3y_apps']:,} 件）"
        if by_momentum else "各企业 10 年申请周期呈现明显阶段性分化"
    )
    route_lines = "；".join(f"「{p['short_name']}」主攻 {p['route_summary']}" for p in peers)
    pledge_active_sum = sum(p["pledge_active"] for p in peers)
    pledge_hist_sum = sum(p["pledge_historical"] for p in peers)

    exec_cards = [
        {
            "tone": "navy",
            "tag": "规模梯队 · 专利存量",
            "title": f"「{by_total[0]['short_name']}」总量领跑（{by_total[0]['total_patents']:,} 件）",
            "body": (
                "各对标主体专利总规模："
                + "；".join(f"「{p['short_name']}」{p['total_patents']:,} 件（发明授权 {p['inv_lic']:,} / 实用新型 {p['utility']:,} / 外观 {p['design']:,}）" for p in by_total)
                + "。严格遵循申请与授权分列口径，可直观识别全产业链广度布局与细分专精聚焦的规模差异。"
            ),
        },
        {
            "tone": "ok",
            "tag": "质量壁垒 · 发明与有效率",
            "title": f"发明占比「{by_inv_share[0]['short_name']}」{by_inv_share[0]['invention_share_pct']:.1f}%｜有效率「{by_validity[0]['short_name']}」{by_validity[0]['validity_rate_pct']:.1f}%",
            "body": (
                f"发明型（发明申请+授权）占比排序："
                + " > ".join(f"{p['short_name']}({p['invention_share_pct']:.1f}%)" for p in by_inv_share)
                + f"；专利有效率排序："
                + " > ".join(f"{p['short_name']}({p['validity_rate_pct']:.1f}%)" for p in by_validity)
                + "。高发明占比与高有效率共同反映发明专利分布与后续年费维护意愿。"
            ),
        },
        {
            "tone": "accent",
            "tag": "研发路线 · IPC 分化",
            "title": f"识别 {len(ipc_matrix)} 个高频技术大类，研发路线差异显著",
            "body": (
                f"基于多页专利样本 IPC 聚类：{route_lines}。"
                f"近 10 年申请走势中，{mom_txt}，研发立项与竞品防御应按核心 IPC 该领域精准对标。"
            ),
        },
        {
            "tone": "warn" if pledge_active_sum > 0 else "navy",
            "tag": "IP 运营 · 转让与质押",
            "title": f"来源披露转让量首位「{by_transfer[0]['short_name']}」({by_transfer[0]['transfer_total']:,} 条)，质押关注组合计 {pledge_active_sum} 条",
            "body": (
                "运营动态对比："
                + "；".join(f"「{p['short_name']}」披露转让 {p['transfer_total']:,} 条，纳入样本 {p['transfer_sample']:,} 条 / 年费队列 {display_fee_queue_total(p['fee_queue_total'])} / 驳回 {p['rejection_total']} 件" for p in peers)
                + f"。对标企业质押关注组合计 {pledge_active_sum} 条，历史组合计 {pledge_hist_sum} 条。"
                "涉及相关专利的交易应逐件核验质押登记当前状态。"
            ),
        },
    ]

    exec_summary = [f"【{c['tag']}】{c['title']}：{c['body']}" for c in exec_cards]
    abstract = (
        f"本专报对「{full_label}」共 {len(peers)} 家同行企业开展专利规模、近 10 年申请与授权走势、发明/实用/外观结构、"
        f"法律有效率、IPC 技术路线分化及转让/年费/驳回/质押运营横向对标。"
        f"规模首位为「{by_total[0]['short_name']}」（{by_total[0]['total_patents']:,} 件），"
        f"发明型占比首位为「{by_inv_share[0]['short_name']}」（{by_inv_share[0]['invention_share_pct']:.1f}%），"
        f"专利有效率首位为「{by_validity[0]['short_name']}」（{by_validity[0]['validity_rate_pct']:.1f}%）。"
    )

    risk_dual = build_patent_risk_dual_track(
        pledge_records=all_pledges,
        fee_records=all_fees,
        rejection_records=all_rejs,
        rejection_total=total_rej_sum,
        terminated_stat_count=total_term_sum,
    )

    gen_at = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    core: Dict[str, Any] = {
        "scenario_mode": "compare",
        "sections": [
            {"key": "peer_matrix", "title": "多企专利核心指标矩阵", "kind": "table"},
            {"key": "apply_trend_matrix", "title": "十年申请与授权走势对比", "kind": "multi_line"},
            {"key": "ipc_matrix", "title": "IPC 技术路线分化矩阵", "kind": "table"},
            {"key": "ops_compare", "title": "转让、年费、驳回与质押运营对比", "kind": "table"},
            {"key": "sample_patents", "title": "各企代表专利样本库", "kind": "table"},
        ],
        "peer_compare": {
            "short_label": short_label,
            "full_label": full_label,
            "peers": peers,
            "years": years_sorted,
            "partial_year": cur_yr if cur_yr in years_sorted else "",
            "apply_trend_matrix": apply_matrix,
            "grant_trend_matrix": grant_matrix,
            "radar": {"indicators": radar_indicators, "series": radar_series},
            "ipc_matrix": ipc_matrix,
            "sample_patents": sample_patents,
        },
        "peer_matrix": peers,
        "apply_trend_matrix": apply_matrix,
        "ipc_matrix": ipc_matrix,
        "ops_compare": peers,
        "sample_patents": sample_patents,
    }
    quality_report = {"total_sections": 5, "populated_sections": 5 if peers else 0, "empty_sections": 0 if peers else 5, "coverage_pct": 100 if peers else 0}
    products = [
        {"name": "专利统计", "product_id": "66d5b7df537c3f61d646c230"},
        {"name": "专利检索", "product_id": "66b338e274bf098447db7f37"},
        {"name": "专利转让记录", "product_id": "66d5b7df537c3f61d646c25b"},
        {"name": "专利年费预警", "product_id": "66d5b7df537c3f61d646c21c"},
        {"name": "专利驳回复审", "product_id": "66d5b7df537c3f61d646c26f"},
        {"name": "专利质押登记", "product_id": "66d5b7e0537c3f61d646c37d"},
    ]

    report: Dict[str, Any] = {
        "schema_version": "v2",
        "report_type": "patent_peer_compare",
        "title": f"{short_label} · 多企专利布局与技术路线对标报告",
        "subject": {
            "mode": "compare",
            "enterprise": short_label,
            "enterprises": [p["enterprise"] for p in peers],
            "matchKeyword": full_label,
            "keywordType": "compare",
            "match_raw": full_label,
            "resolved": True,
        },
        "abstract": abstract,
        "summary": abstract,
        "executive_highlights": exec_cards,
        "executive_summary": exec_summary,
        "metrics": metrics,
        "caliber": {
            "match_target": full_label,
            "match_type": "多企业全称平行横向对标（同口径全量专利统计 + IPC 明细样本 + 转让/年费/驳回/质押运营）",
            "data_scope": (
                f"平行覆盖「{full_label}」共 {len(peers)} 家主体的全量专利类型统计、近 10 年年度申请与授权走势、"
                f"法律状态、IPC 技术路线（合计 {sum(p['search_sample'] for p in peers)} 件明细样本）"
                f"以及专利转让、待缴年费预警队列、驳回复审与质押登记记录。"
            ),
            "reference_basis": "国家知识产权局公开专利统计、逐件著录项目与 IPC 分类号、专利权转移备案、年费预警队列、驳回复审公告及质押登记信息。",
            "products": [p["name"] for p in products],
            "limit": (
                f"1. 公开滞后与当期口径：发明专利通常存在 18 个月公开滞后，{cur_yr} 年为截至报告生成日的在途年度，趋势同比与增速比较自动以完整年度为准。"
                " 2. 申请与授权独立口径：发明申请与发明授权分属不同批次存量，严禁直接相除作为授权通过率；对比图采用「发明型占比」及「发明授权占非申存量比」。"
                " 3. 雷达相对分说明：五维竞争力雷达图以参与对标企业中各维度最高值为 100 分做相对归一化，用于同行相对强弱定位，不代表全行业绝对得分。"
                " 4. IPC 样本口径：IPC 技术路线基于各企业公开专利明细样本汇总（自动排除无 IPC 编码的外观设计）。"
            ),
        },
        "core_analysis": core,
        "representative_records": sample_patents[:20],
        "insights": [
            {"feature": c["title"], "evidence": c["tag"], "interpretation": c["body"]}
            for c in exec_cards
        ],
        "risk_dual_track": risk_dual,
        "data_source": {
            "mcp_server": "patent-mcp-server",
            "scenario_mode": "compare",
            "products": products,
            "generated_at": gen_at,
            "dry_run": dry_run,
            "quality_report": quality_report,
            "data_hygiene": data_hygiene,
            "enabled_modules": {"mode": "compare", "peer_count": len(peers)},
        },
    }
    if paginated_map:
        report = attach_pagination(report, paginated_map)
        for label, source in paginated_map.items():
            append_transfer_disclosure(report, label, source)
            append_patent_search_disclosure(report, label, source)
    return report


_PEER_PATENT_TYPES = ("发明授权", "实用新型", "外观设计", "发明申请")


def _peer_patent_identity(row: Mapping[str, Any]) -> Tuple[str, str]:
    record_id = next((value for field in ("patentPubNum", "patentApplicationNum", "_id")
                      if (value := norm_key(row.get(field)))), "")
    return str(row.get("patentType") or "").strip(), record_id


def _search_date_coverage(rows: Sequence[Mapping[str, Any]]) -> Dict[str, Any]:
    dates = []
    for row in rows:
        raw = str(row.get("patentApplicationDate") or "").strip()
        if not re.fullmatch(r"\d{4}[-/]\d{2}[-/]\d{2}(?:[ T].*)?", raw):
            continue
        try:
            date = dt.date.fromisoformat(raw[:10].replace("/", "-"))
        except ValueError:
            continue
        if date != dt.date.max:
            dates.append(date)
    return {
        "min": min(dates).isoformat() if dates else None,
        "max": max(dates).isoformat() if dates else None,
        "rows_by_year": dict(sorted(Counter(str(date.year) for date in dates).items())),
        "rows_without_valid_date": len(rows) - len(dates),
    }


def append_patent_search_disclosure(report: Dict[str, Any], label: str, source: Mapping[str, Any]) -> None:
    info = source.get("_pagination", {})
    partitions = info.get("partitions", [])
    if not partitions:
        return
    details = "、".join(
        f"{part['scope']}样本 {part.get('unique_rows', part['rows_accepted'])} 条"
        + (f"（披露 {part['upstream_total']:,} 条）" if part.get("upstream_total") is not None else "")
        for part in partitions[1:]
    )
    if info.get("source_exhausted"):
        limit = f"{label}四类明细核对完毕。{details}。"
    else:
        scope_text = "按专利类型分层取样" if any(part["rows_accepted"] for part in partitions[1:]) else "尝试按专利类型分层取样"
        limit = f"{label}{scope_text}。" + (details + "。" if details else "") + "技术路线和类型分布按样本解读。"
    if info.get("type_total_delta"):
        limit += (f"总览披露 {info['upstream_total']:,} 条，分类型合计披露 {info['disclosed_type_total']:,} 条，"
                  "两种查询口径的披露量存在差异。")
    if info.get("stop_reason") == "partition_page_length_mismatch":
        limit += f"「{info['failed_scope']}」分组有一页返回条数异常，已保留此前核实的样本。"
    dates = info.get("application_dates", {})
    if dates.get("min"):
        missing = dates["rows_without_valid_date"]
        limit += (f"样本申请日为 {dates['min']} 至 {dates['max']}，分布在 {len(dates['rows_by_year'])} 个年份"
                  + (f"，另有 {missing} 条缺少有效申请日。" if missing else "。"))
    report["caliber"]["limit"] += limit


def _partition_page_budgets(capacities: Dict[str, int], budget: int) -> Dict[str, int]:
    budgets: Dict[str, int] = {}
    for scope, capacity in sorted(capacities.items(), key=lambda item: item[1]):
        slots = len(capacities) - len(budgets)
        allotted = min(capacity, (budget + slots - 1) // slots)
        budgets[scope] = allotted
        budget -= allotted
    return budgets


def _patent_position_pages(rows: List[Any], total_pages: int, budget: int) -> List[int]:
    if os.environ.get("HANDAAS_STRATIFIED_PAGES") != "1" or not rows or budget < 3:
        return []
    if total_pages < max(12, 3 * budget):
        return []
    return [1 if start == 1 else (start + end) // 2 for start, end in _page_intervals(total_pages, budget)]


def _collect_peer_search_pages(
    call_fn: Callable[[str, Dict[str, Any]], Any], arguments: Dict[str, Any], max_pages: int,
    *, explicit_strata: bool = False,
) -> Dict[str, Any]:
    if explicit_strata and (max_pages < len(_PEER_PATENT_TYPES) + 1 or arguments.get("patentType")):
        raise ValueError("按类型分层需要至少 5 页，且不可指定单一专利类型")

    def collect(args: Dict[str, Any], budget: int, call: Callable[[str, Dict[str, Any]], Any]) -> Dict[str, Any]:
        return collect_detail_pages(
            call, "patent_bigdata_patent_search", args, get_rows=_extract_list,
            get_total=lambda p: p.get("total") if isinstance(p, Mapping) and not _is_err(p) else None,
            is_error=_is_err, max_pages=budget,
            page_plan=_patent_position_pages if explicit_strata and args.get("patentType")
            else large_page_plan if explicit_strata else None,
        )

    if max_pages < 3 or arguments.get("patentType"):
        return collect(arguments, max_pages, call_fn)

    first_response: Any = None

    def remember(tool: str, args: Dict[str, Any]) -> Any:
        nonlocal first_response
        first_response = call_fn(tool, args)
        return first_response

    result = collect(arguments, 1, remember)
    info = result["_pagination"]
    total, page_size = info["upstream_total"], info["page_size"]
    broad_rows = result["resultList"]
    broad_keys = [_peer_patent_identity(row) for row in broad_rows]
    if info["stop_reason"] != "max_pages":
        info.update(max_pages=max_pages, call_budget=max_pages, base_max_pages=max_pages)
        return result
    if (total is None or total <= (page_size if explicit_strata else page_size * max_pages * 3) or len(broad_rows) != page_size
            or not all(kind in _PEER_PATENT_TYPES and record_id for kind, record_id in broad_keys)):
        def reuse_first(tool: str, args: Dict[str, Any]) -> Any:
            return first_response if args["pageIndex"] == 1 else call_fn(tool, args)

        expanded = collect(arguments, max_pages, reuse_first)
        if "checkpoint_pages" in info:
            from page_checkpoint import account_for_probe
            account_for_probe(expanded["_pagination"], info)
        return expanded

    rows_by_identity: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for key, row in zip(broad_keys, broad_rows):
        rows_by_identity.setdefault(key, row)
    counts = Counter(kind for kind, _ in rows_by_identity)
    scopes = sorted(_PEER_PATENT_TYPES, key=lambda kind: counts[kind])[:max_pages - 1]
    requested = info.get("pages_requested", info["pages_fetched"])
    cached_pages = list(info.get("checkpoint_pages", []))

    def partition(
        scope: str, detail: Dict[str, Any], accepted_rows: int, records: List[Dict[str, Any]],
    ) -> Dict[str, Any]:
        fields = ("upstream_total", "latest_total", "rows_fetched", "stop_reason", "attempted_pages",
                  "sampled_pages", "pages_succeeded", "call_budget", "page_strata", "collection_mode")
        return {"scope": scope, **{key: detail[key] for key in fields if key in detail},
                "rows_accepted": accepted_rows, "unique_rows": len(records),
                "source_exhausted": detail["stop_reason"] == "confirmed_empty"
                or (detail["stop_reason"] == "total_exhausted" and detail["source_exhausted"]
                    and len(records) == detail["upstream_total"]),
                "application_dates": _search_date_coverage(records)}

    partitions = [partition("全部类型", info, len(rows_by_identity), list(rows_by_identity.values()))]
    stop_reason = "stratified_budget"
    valid_stops = {"max_pages", "total_exhausted", "stratified_budget", "confirmed_empty"}
    heads: Dict[str, Any] = {}
    probes: Dict[str, Dict[str, Any]] = {}
    scope_mismatches: set[str] = set()
    short_scopes: set[str] = set()
    disclosed_type_total: Optional[int] = None

    def check_scope(tool: str, args: Dict[str, Any]) -> Any:
        kind = args["patentType"]
        if args["pageIndex"] == 1 and kind in heads:
            return heads[kind]
        response = call_fn(tool, args)
        if not _is_err(response) and not billing_unconfirmed(response):
            rows = _extract_list(response)
            keys = list(map(_peer_patent_identity, rows))
            reported = _pagination_total(response.get("total")) if isinstance(response, Mapping) else None
            if (any(row_kind != kind or not record_id for row_kind, record_id in keys)
                    or len(set(keys)) != len(keys)
                    or (reported is not None and not counts[kind] <= reported <= total)):
                scope_mismatches.add(kind)
                response = {"_error": "专利类型筛选结果与查询范围不一致"}
            elif isinstance(response, Mapping) and reported is not None:
                meta = response.get("meta")
                prior_total = probes[kind]["_pagination"]["upstream_total"] if kind in probes else reported
                expected = min(page_size, max(reported - (args["pageIndex"] - 1) * page_size, 0))
                if (prior_total == reported and not (isinstance(meta, Mapping) and meta.get("totalCapped"))
                        and (len(rows) != expected or (isinstance(meta, Mapping) and meta.get("truncated")))):
                    short_scopes.add(kind)
                    response = {"_error": "专利类型分组页条数与披露总量不符"}
        if args["pageIndex"] == 1:
            heads[kind] = response
        return response

    budgets = dict.fromkeys(scopes, 1)
    if explicit_strata:
        capacities: Dict[str, int] = {}
        disclosed = 0
        for kind in scopes:
            probe = collect({**arguments, "patentType": kind}, 1, check_scope)
            probes[kind] = probe
            detail = probe["_pagination"]
            volume = detail["upstream_total"]
            if detail["stop_reason"] not in valid_stops:
                break
            if (volume is None and counts[kind]) or (volume is not None and not counts[kind] <= volume <= total):
                scope_mismatches.add(kind)
                break
            disclosed += volume or 0
            if disclosed > total:
                scope_mismatches.add(kind)
                break
            capacities[kind] = max(1, detail["total_pages"] or 1)
        scopes = list(probes)
        if len(capacities) == len(_PEER_PATENT_TYPES):
            budgets = _partition_page_budgets(capacities, max_pages - 1)
            disclosed_type_total = disclosed

    for kind in scopes:
        budget = budgets[kind]
        if explicit_strata:
            filtered = probes[kind]
            if budget > 1 and stop_reason == "stratified_budget":
                expanded = collect({**arguments, "patentType": kind}, budget, check_scope)
                probe_detail = filtered["_pagination"]
                if "checkpoint_pages" in probe_detail:
                    from page_checkpoint import account_for_probe
                    account_for_probe(expanded["_pagination"], probe_detail)
                filtered = expanded
        else:
            filtered = collect({**arguments, "patentType": kind}, budget, call_fn)
        detail = filtered["_pagination"]
        requested += detail.get("pages_requested", detail["pages_fetched"])
        cached_pages.extend(detail.get("checkpoint_pages", []))
        filtered_rows = filtered["resultList"]
        keys = [_peer_patent_identity(row) for row in filtered_rows]
        filtered_total = detail["upstream_total"]
        part_reason = detail["stop_reason"]
        new_rows: Dict[Tuple[str, str], Dict[str, Any]] = {}
        accepted_part_rows = []
        if (kind in scope_mismatches or any(row_kind != kind or not record_id for row_kind, record_id in keys)
                or (explicit_strata and len(set(keys)) != len(keys))
                or (filtered_total is not None and filtered_total > total)
                or (explicit_strata and filtered_total is not None
                    and filtered_total < len({key for key in (*rows_by_identity, *keys) if key[0] == kind}))):
            part_reason = "partition_scope_mismatch"
        elif part_reason in valid_stops or kind in short_scopes:
            unique = dict(zip(keys, filtered_rows))
            new_rows = {key: row for key, row in unique.items() if key not in rows_by_identity}
            if explicit_strata and len(rows_by_identity) + len(new_rows) > total:
                part_reason, new_rows = "partition_scope_mismatch", {}
            else:
                accepted_part_rows = list(unique.values())
                if kind in short_scopes:
                    part_reason = "partition_page_length_mismatch"
        rows_by_identity.update(new_rows)
        partitions.append(partition(kind, {**detail, "stop_reason": part_reason}, len(new_rows), accepted_part_rows))
        if part_reason not in valid_stops:
            stop_reason = "partition_total_changed" if part_reason == "total_changed" else part_reason
            if detail["failed_page"] is not None:
                info.update(failed_scope=kind, failed_page=detail["failed_page"])
            if part_reason == "billing_unconfirmed":
                result["billing_status"] = info["billing_status"] = "unconfirmed"
            if not explicit_strata:
                break

    accepted = len(rows_by_identity)
    type_total_delta = total - disclosed_type_total if disclosed_type_total is not None else None
    complete = (
        explicit_strata and stop_reason == "stratified_budget" and type_total_delta == 0 and accepted == total
        and len(partitions) == len(_PEER_PATENT_TYPES) + 1 and all(part["source_exhausted"] for part in partitions[1:])
    )
    remaining = max(total - accepted, 0) if not explicit_strata or (
        complete or (accepted < total and stop_reason == "stratified_budget" and type_total_delta == 0)
    ) else None
    if "checkpoint_pages" in info:
        info.update(checkpoint_pages=cached_pages, pages_requested=requested)
    result["resultList"] = list(rows_by_identity.values())
    info.update(
        collection_mode="stratified_patent_type", partitions=partitions, max_pages=max_pages,
        stratification_applied=any(part["rows_accepted"] for part in partitions[1:]),
        base_max_pages=max_pages, call_budget=max_pages, estimated_calls=max_pages if explicit_strata else len(scopes) + 1,
        pages_fetched=sum(len(part["attempted_pages"]) for part in partitions),
        pages_succeeded=sum(part["pages_succeeded"] for part in partitions),
        attempted_pages=[page for part in partitions for page in part["attempted_pages"]],
        sampled_pages=[page for part in partitions if part["rows_accepted"] for page in part["sampled_pages"]],
        rows_fetched=sum(part["rows_fetched"] for part in partitions), rows_accepted=accepted,
        rows_scanned=accepted, sample_count=accepted, remaining_rows=remaining, unfetched_rows=remaining,
        remaining_pages=(remaining + page_size - 1) // page_size if remaining is not None else None,
        source_exhausted=complete, stop_reason="total_exhausted" if complete else stop_reason,
        application_dates=_search_date_coverage(result["resultList"]),
    )
    if explicit_strata:
        info.update(disclosed_type_total=disclosed_type_total, type_total_delta=type_total_delta)
    return result


def _transfer_event_identity(row: Mapping[str, Any]) -> Tuple[str, ...]:
    application = norm_key(row.get("patentApplicationNum"))
    patent_id = norm_key(row.get("patentId"))
    date = _transfer_event_date(row.get("patentTransferDate"))
    transferors = sorted({key for name in _extract_names(row.get("transferorList")) if (key := norm_key(name))})
    assignees = sorted({key for name in _extract_names(row.get("assigneeList")) if (key := norm_key(name))})
    if not (application or patent_id) or not date or not transferors or not assignees:
        return ()
    patent = f"application:{application}" if application else f"patent:{patent_id}"
    return patent, date, "\x00".join(transferors), "\x00".join(assignees)


def _transfer_event_date(value: Any) -> str:
    if not isinstance(value, str):
        return ""
    match = re.match(r"^\s*(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})(?!\d)", value)
    if not match or match.group(1) == "9999":
        return ""
    try:
        return dt.date(*map(int, match.groups())).isoformat()
    except ValueError:
        return ""


def _transfer_recheck_identity(row: Mapping[str, Any]) -> Tuple[str, ...]:
    # A page may switch between patent IDs and application numbers for the
    # same event. Require the application number when merging multiple pages.
    return _transfer_event_identity(row) if norm_key(row.get("patentApplicationNum")) else ()


def collect_transfer_pages(
    call: Callable[[str, Dict[str, Any]], Any], filters: Dict[str, Any], *,
    page_size: int, max_pages: int, recheck_pages: int = 0, dataset: str,
    recheck_page_sizes: Sequence[int] = (), counterparty_pages: int = 0,
    is_error: Callable[[Any], bool] = _is_err,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    if type(recheck_pages) is not int or not 0 <= recheck_pages <= MAX_TRANSFER_RECHECK_PAGES:
        raise ValueError(f"transfer_recheck_pages 必须是 0 到 {MAX_TRANSFER_RECHECK_PAGES} 的整数")
    validate_transfer_recheck_page_sizes(recheck_page_sizes, page_size, recheck_pages)
    validate_transfer_counterparty_pages(counterparty_pages, filters.get("keywordType"))
    recheck = bool(recheck_pages or counterparty_pages)
    day = _observation_day() if recheck else ""
    arguments = {**filters, "pageIndex": 1, "pageSize": page_size}
    primary_truncated = False

    def read_primary(response: Any) -> List[Dict[str, Any]]:
        nonlocal primary_truncated
        rows = _extract_list(response)
        if recheck and isinstance(response, Mapping):
            meta = response.get("meta")
            raw = response.get("resultList")
            primary_truncated |= (
                (isinstance(meta, Mapping) and bool(meta.get("truncated") or meta.get("totalCapped")))
                or (bool(rows) and (not isinstance(raw, list) or len(rows) != len(raw)))
            )
        return rows

    payload = collect_detail_pages(
        call, TRANSFER_TOOL, arguments, get_rows=read_primary,
        get_total=lambda p: p.get("total") if isinstance(p, Mapping) and not is_error(p) else None,
        is_error=is_error, max_pages=max_pages,
    )
    if recheck and not primary_truncated:
        recheck_transfers(
            payload, call=call, arguments=arguments, budget=recheck_pages, day=day,
            event_identity=_transfer_recheck_identity, read_rows=_extract_list, is_error=is_error,
            page_sizes=recheck_page_sizes, counterparty_budget=counterparty_pages,
        )
    cleaned, audit = clean_patent_payload(
        payload, dataset=dataset,
        key_fields=("patentId", "patentApplicationNum", "patentTransferDate"),
        date_fields=("patentTransferDate",), record_key=_transfer_event_identity,
    )
    metadata = dict(cleaned["_pagination"])
    duplicates = audit["dedup_removed"]
    unverified = sum(not _transfer_event_identity(row) for row in _extract_list(cleaned))
    metadata.update(rows_before_dedup=audit["raw_count"], duplicate_records=duplicates,
                    unverified_event_count=unverified)
    if duplicates:
        metadata.update(rows_accepted=audit["clean_count"], rows_scanned=audit["clean_count"],
                        sample_count=audit["clean_count"])
        if metadata["remaining_rows"] is not None:
            metadata["remaining_rows"] = max(metadata["upstream_total"] - audit["clean_count"], 0)
    if duplicates or unverified:
        metadata["source_exhausted"] = False
        if metadata["stop_reason"] in ("total_exhausted", "max_pages"):
            metadata["stop_reason"] = "duplicate_transfer_records" if duplicates else "unverified_transfer_identity"
    recheck = metadata.get("transfer_recheck", {})
    if "billing_unconfirmed" in (recheck.get("stop_reason"), recheck.get("counterparty", {}).get("stop_reason")):
        metadata.update(stop_reason="billing_unconfirmed", billing_status="unconfirmed")
        cleaned["billing_status"] = "unconfirmed"
    elif recheck.get("stop_reason") == "total_changed":
        metadata["stop_reason"] = "total_changed"
    cleaned["_pagination"] = metadata
    return cleaned, audit


def validate_transfer_counterparty_pages(pages: int, keyword_type: Any) -> None:
    if type(pages) is not int or not 0 <= pages <= MAX_TRANSFER_COUNTERPARTY_PAGES:
        raise ValueError(f"对手方补查页数必须是 0 到 {MAX_TRANSFER_COUNTERPARTY_PAGES} 的整数")
    if pages and keyword_type != "name":
        raise ValueError("对手方补查需要企业全称匹配")


def validate_transfer_recheck_page_sizes(sizes: Sequence[int], base_size: int, budget: int) -> None:
    if sizes and (
        not budget or any(type(size) is not int or not 1 <= size <= 50 or size == base_size for size in sizes)
        or len(set(sizes)) != len(sizes)
    ):
        raise ValueError("同日复核页长须为 1 至 50 内互不相同的整数，须区别于原页长并设置复核页数")


def append_transfer_disclosure(report: dict, label: str, source: dict) -> None:
    pagination = source.get("_pagination", {})
    duplicates = pagination.get("duplicate_records", 0)
    unverified = pagination.get("unverified_event_count", 0)
    recheck = pagination.get("transfer_recheck")
    cross = recheck.get("counterparty", {}) if recheck else {}
    if duplicates:
        added = (recheck["rows_added"] if recheck else 0) + cross.get("rows_added", 0)
        report["caliber"]["limit"] += (
            f"{label}原始明细 {pagination['rows_before_dedup'] - added} 条，"
            f"剔除重复记录 {duplicates} 条，保留 {pagination['rows_scanned'] - added} 条。"
        )
    if unverified:
        report["caliber"]["limit"] += f"{label}有 {unverified} 条记录缺少核对转让事件所需的字段。"
    if recheck:
        report["caliber"]["limit"] += (
            f"{label}针对存在重复记录的日期交叉复核，本次另查 {recheck['pages_requested']} 页，"
            f"新增 {recheck['rows_added']} 条可核对的转让事件。"
        )
        if cross.get("pages"):
            report["caliber"]["limit"] += (
                f"同日同方向的交易对手复核另查 {cross['pages_requested']} 页，"
                f"以 {cross['matched_events']} 个已知事件核对双方，再补入 {cross['rows_added']} 条事件。继续按原查询披露量核对。"
            )
        if recheck["matched_reported_total"]:
            report["caliber"]["limit"] += "同日去重后，事件条数与本次披露量一致。"
        elif recheck.get("remaining_events"):
            dates = sum(item["remaining_events"] > 0 for item in recheck["date_details"].values())
            report["caliber"]["limit"] += (
                f"{dates} 个日期合计仍有 {recheck['remaining_events']} 条待核对，转让明细按已核实记录解读。"
            )
        if recheck["stop_reason"] == "no_additional_events":
            report["caliber"]["limit"] += "多种页长连续复核未发现新事件，已结束此次补查。"


@paid_call_scope
def build_peer_compare_payload(
    enterprises: Sequence[str],
    *,
    keyword_type: str = "name",
    page_size: int = 50,
    max_pages: Optional[int] = None,
    search_type_pages: Optional[int] = None,
    transfer_max_pages: Optional[int] = None,
    transfer_recheck_pages: int = 0,
    transfer_recheck_page_sizes: Sequence[int] = (),
    transfer_counterparty_pages: int = 0,
    resolve_fn: Optional[Callable[[str], Dict[str, Any]]] = None,
    call_fn: Optional[Callable[[str, Dict[str, Any]], Any]] = None,
) -> Dict[str, Any]:
    """Live collection & modeling for `--compare` (100% single-MCP closed loop)."""
    for name, limit in (("max_pages", max_pages), ("transfer_max_pages", transfer_max_pages)):
        if limit is not None and (type(limit) is not int or limit < 1):
            raise ValueError(f"{name} 必须为正整数")
    if search_type_pages is not None and (type(search_type_pages) is not int or search_type_pages < 5):
        raise ValueError("search_type_pages 必须为至少 5 的整数")
    if call_fn is None:
        from compose_report import _safe_call
        call_fn = _safe_call
    if resolve_fn is None:
        from compose_report import resolve_enterprise_name
        resolve_fn = resolve_enterprise_name

    ps = min(max(int(page_size or 50), 1), 50)
    validate_transfer_recheck_page_sizes(transfer_recheck_page_sizes, ps, transfer_recheck_pages)
    validate_transfer_counterparty_pages(transfer_counterparty_pages, keyword_type)
    general_pages = 6 if max_pages is None else max_pages
    search_pages = search_type_pages if search_type_pages is not None else min(general_pages, 4)
    ops_pages = min(general_pages, 2)
    transfer_pages = ops_pages if transfer_max_pages is None else transfer_max_pages
    if max_pages is not None:
        transfer_pages = min(transfer_pages, max_pages)

    peer_inputs: List[Dict[str, Any]] = []
    hygiene_audits: List[Dict[str, Any]] = []
    paginated_map: Dict[str, Any] = {}

    for raw_ent in enterprises:
        resolved = resolve_fn(raw_ent)
        ent = resolved.get("enterprise") or raw_ent
        short = short_enterprise_name(ent)
        mk_args = {"matchKeyword": ent, "keywordType": keyword_type}

        stats_raw = call_fn("patent_bigdata_patent_stats", mk_args)
        search_raw = _collect_peer_search_pages(
            call_fn, {"matchKeyword": ent, "keywordType": "申请人", "pageIndex": 1, "pageSize": ps}, search_pages,
            explicit_strata=search_type_pages is not None,
        )
        tr_clean, t_aud = collect_transfer_pages(
            call_fn, mk_args, page_size=ps, max_pages=transfer_pages, recheck_pages=transfer_recheck_pages,
            recheck_page_sizes=transfer_recheck_page_sizes, counterparty_pages=transfer_counterparty_pages,
            dataset=f"{short}·专利转让",
        )
        fee_raw = collect_fee_pages(call_fn, mk_args, page_size=ps, max_pages=ops_pages)
        rejection_raw = call_fn("patent_bigdata_rejection_info", mk_args)
        pledge_raw = call_fn("patent_bigdata_pledge_info", mk_args)

        sr_clean, s_aud = clean_patent_payload(
            search_raw, dataset=f"{short}·专利检索",
            key_fields=("patentApplicationNum", "patentPubNum", "patentType", "patentName"),
            date_fields=("patentApplicationDate", "patentPubDate"),
        )
        hygiene_audits.extend([s_aud, t_aud])
        paginated_map[f"{short}·专利检索"] = search_raw
        paginated_map[f"{short}·专利转让"] = tr_clean
        paginated_map[f"{short}·专利年费"] = fee_raw

        peer_inputs.append({
            "enterprise": ent,
            "stats_raw": stats_raw,
            "search_raw": sr_clean,
            "transfer_raw": tr_clean,
            "fee_raw": fee_raw,
            "rejection_raw": rejection_raw,
            "pledge_raw": pledge_raw,
        })

    return _assemble_peer_compare_payload(
        peer_inputs=peer_inputs,
        data_hygiene=summarize_hygiene(hygiene_audits),
        paginated_map=paginated_map,
        dry_run=False,
    )


def build_peer_compare_dry_run_payload(enterprises: Sequence[str]) -> Dict[str, Any]:
    names = list(enterprises) if len(enterprises) >= 2 else [
        "示例动力电池科技股份有限公司",
        "示例新能源整车股份有限公司",
        "示例储能电芯股份有限公司",
    ]
    sample_configs = [
        (9400, 5600, 12100, 340, 22000, 3200, 4100, 900, 740, 113, 1800, 1, ["H01M4/36", "H01M10/0525"]),
        (13500, 11200, 18000, 4000, 32000, 6800, 5200, 1900, 2480, 254, 1650, 2, ["H01M10/0525", "B60L53/00"]),
        (2800, 640, 3700, 350, 5100, 1100, 1200, 320, 930, 54, 220, 0, ["H01M50/107", "G01R31/385"]),
    ]
    peer_inputs: List[Dict[str, Any]] = []
    for idx, ent in enumerate(names):
        cfg = sample_configs[idx % len(sample_configs)]
        ia, il, ut, de, v_ok, v_inv, v_pen, v_fai, tr_t, rj_t, fe_t, pl_t, ipcs = cfg
        years = ["2021", "2022", "2023", "2024", "2025", "2026"]
        app_ts = [{"year": y, "inventionAppPatentCount": int(ia * (0.12 + 0.02 * i)), "inventionLicPatentCount": int(il * (0.10 + 0.015 * i)), "utilityModelPatentCount": int(ut * (0.14 + 0.01 * i)), "appearanceDesignPatentCount": int(de * 0.15)} for i, y in enumerate(years)]
        pub_ts = [{"year": y, "inventionAppPatentCount": int(ia * (0.10 + 0.015 * i)), "inventionLicPatentCount": int(il * (0.12 + 0.02 * i)), "utilityModelPatentCount": int(ut * (0.13 + 0.01 * i)), "appearanceDesignPatentCount": int(de * 0.14)} for i, y in enumerate(years)]
        peer_inputs.append({
            "enterprise": ent,
            "stats_raw": {
                "patentTypeStat": {"inventionAppPatentCount": ia, "inventionLicPatentCount": il, "utilityModelPatentCount": ut, "appearanceDesignPatentCount": de},
                "patentTypeAppTimeStat": app_ts,
                "patentTypePubTimeStat": pub_ts,
                "patentDivAppLegalStat": [
                    {"patentDivAppLegal": "授权", "patentCount": v_ok},
                    {"patentDivAppLegal": "专利权终止", "patentCount": v_inv},
                    {"patentDivAppLegal": "实质审查的生效", "patentCount": v_pen},
                    {"patentDivAppLegal": "发明专利申请公布后的驳回", "patentCount": v_fai},
                ],
            },
            "search_raw": {
                "total": ia + il + ut + de,
                "resultList": [
                    {"patentName": f"{short_enterprise_name(ent)}高能量密度电芯模组方案-{j + 1}", "patentApplicationNum": f"CN2024100{idx}{j}001.1", "patentType": "发明授权" if j % 2 == 0 else "发明申请", "patentApplicationDate": f"2024-0{j + 1}-12", "calPatentLegalStatus": "授权" if j % 2 == 0 else "实质审查的生效", "patentAgency": "示例知识产权代理有限公司", "patentIPC": [ipcs[j % len(ipcs)]]}
                    for j in range(4)
                ],
            },
            "transfer_raw": {"total": tr_t, "resultList": [{"patentId": f"t{idx}", "patentName": "模组热管理组件", "patentApplicationNum": f"CN2023100{idx}99.1", "patentType": "发明授权", "patentTransferDate": "2026-06-15", "transferorList": [{"name": ent}], "assigneeList": [{"name": f"{short_enterprise_name(ent)}制造子公司"}], "calPatentLegalStatus": "专利申请权、专利权的转移"}]},
            "fee_raw": {"total": fe_t, "resultList": [{"_id": f"f{idx}", "patentName": "电池极片结构", "patentApplicationNum": f"CN2020100{idx}88.2", "patentType": "发明授权", "patentPaidDate": "2026-10-01", "patentPaidRemainDateNum": -35 if idx == 1 else 25, "calPatentLegalStatus": "授权"}]},
            "rejection_raw": {"rejectionPatentCount": rj_t, "rejectionPatentList": [{"_id": f"r{idx}", "patentName": "快充均衡策略", "patentApplicationNum": f"CN2022100{idx}77.3", "patentType": "发明申请", "patentAgency": "示例远景代理所", "patentRejectedDate": "2026-09-10", "patentRejectedRemainDateNum": 12, "calPatentLegalStatus": "实质审查的生效"}]},
            "pledge_raw": {"pledgePatentCount": pl_t, "pledgePatentList": ([{"_id": f"p{idx}", "patentName": "早期工艺专利", "patentApplicationNum": f"CN2014100{idx}66.4", "patentType": "发明授权", "patentPledgee": "示例银行", "pledgeRegDate": "2023-11-05", "calPatentLegalStatus": "专利权质押登记、变更及注销"}] if pl_t > 0 else [])},
        })
    hyg = summarize_hygiene([{"dataset": "多企专利对标", "raw_count": len(names) * 4, "dedup_removed": 0, "clean_count": len(names) * 4, "anomaly_count": 0, "anomalies": []}])
    return _assemble_peer_compare_payload(peer_inputs=peer_inputs, data_hygiene=hyg, paginated_map={}, dry_run=True)
