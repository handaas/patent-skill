#!/usr/bin/env python3
"""Cross-MCP enterprise affiliation probe for joint patent applicants, assignees, and pledgees."""
from __future__ import annotations

import asyncio
import contextlib
import json
import os
import threading
import time
import pathlib
import re
import sys
from typing import Any, Dict, List, Mapping, Optional, Sequence


# 单 MCP 闭环配置：生产环境严格仅连接当前 Skill 专属 MCP 服务（patent-mcp-server）；
# 仅在研发测试阶段显式设置 HANDAAS_ALLOW_EXPERIMENTAL_CROSS_MCP=1 时才允许跨源实验探查。
OWN_ENV_PREFIX = 'PATENT'
OWN_SERVER_DIR = 'patent-mcp-server'
SINGLE_MCP_ONLY = True
OWN_ALLOWED_TOOLS = frozenset(['patent_bigdata_enterprise_base_info', 'patent_bigdata_enterprise_main_person_info', 'patent_bigdata_fee_info', 'patent_bigdata_four_level_graph', 'patent_bigdata_fuzzy_search', 'patent_bigdata_patent_search', 'patent_bigdata_patent_stats', 'patent_bigdata_pledge_info', 'patent_bigdata_rejection_info', 'patent_bigdata_transfer_info'])
PRUNED_TOOLS = frozenset([])


def _allow_experimental_cross_mcp() -> bool:
    return os.environ.get("HANDAAS_ALLOW_EXPERIMENTAL_CROSS_MCP", "").strip().lower() in ("1", "true", "yes")


def _is_placeholder(value: str) -> bool:
    t = (value or "").strip().lower()
    return not t or "your_" in t or "example" in t or t in {"todo", "xxx"}


def _find_repo_root() -> Optional[pathlib.Path]:
    env_root = os.environ.get("HANDAAS_MCP_SERVER_ROOT", "").strip()
    if env_root:
        p = pathlib.Path(env_root).expanduser()
        if p.exists():
            return p
    here = pathlib.Path(__file__).resolve()
    for parent in here.parents:
        cand = parent / "handaas-mcp-server"
        if cand.is_dir():
            return cand
    return None


def _get_own_connection() -> Optional[Dict[str, str]]:
    url = os.environ.get(f"{OWN_ENV_PREFIX}_MCP_URL", "").strip() or os.environ.get("HANDAAS_MCP_URL", "").strip()
    if url and not _is_placeholder(url):
        tok = os.environ.get(f"{OWN_ENV_PREFIX}_MCP_TOKEN", "").strip()
        return {"mode": "remote", "url": url, "token": tok}
    repo_root = _find_repo_root()
    if repo_root:
        spath = repo_root / OWN_SERVER_DIR / "server" / "mcp_server.py"
        if spath.is_file():
            return {"mode": "local", "server_path": str(spath)}
    return None


def _get_experimental_connection(domain: str) -> Optional[Dict[str, str]]:
    if not _allow_experimental_cross_mcp():
        return None
    raw_map = os.environ.get("HANDAAS_EXPERIMENTAL_CROSS_SERVERS", "").strip()
    if not raw_map:
        return None
    try:
        mapping = json.loads(raw_map)
    except Exception:
        return None
    cfg = mapping.get(domain) if isinstance(mapping, dict) else None
    if isinstance(cfg, dict):
        url = str(cfg.get("url") or "").strip()
        if url and not _is_placeholder(url):
            return {"mode": "remote", "url": url, "token": str(cfg.get("token") or "").strip()}
        sdir = str(cfg.get("server_dir") or "").strip()
        repo_root = _find_repo_root()
        if sdir and repo_root:
            spath = repo_root / sdir / "server" / "mcp_server.py"
            if spath.is_file():
                return {"mode": "local", "server_path": str(spath)}
    return None


def _get_connection(domain: str = "own") -> Optional[Dict[str, str]]:
    if domain in ("", "own", OWN_SERVER_DIR):
        return _get_own_connection()
    return _get_experimental_connection(domain)


def _resolve_wrapper_path() -> Optional[pathlib.Path]:
    here = pathlib.Path(__file__).resolve()
    for base in (here.parents[1], here.parents[2] if len(here.parents) > 2 else here.parents[1]):
        cand = base / "assets" / "mcp_server_wrapper.py"
        if cand.is_file():
            return cand
    return None

def _sys_exec() -> str:
    py = os.environ.get("HANDAAS_MCP_PYTHON", "").strip()
    if py:
        return py
    repo_root = _find_repo_root()
    if repo_root:
        venv_py = repo_root / "mcp_env" / "bin" / "python"
        if venv_py.is_file():
            return str(venv_py)
    return sys.executable or "python3"


def _plain(obj: Any) -> Any:
    if hasattr(obj, "model_dump"):
        return _plain(obj.model_dump())
    if isinstance(obj, dict):
        return {k: _plain(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_plain(v) for v in obj]
    return obj


def _extract_result(res: Any) -> Any:
    raw = _plain(res)
    if isinstance(raw, dict):
        sc = raw.get("structuredContent")
        if sc is not None:
            return sc
        for blk in raw.get("content") or []:
            if isinstance(blk, dict) and isinstance(blk.get("text"), str):
                txt = blk["text"].strip()
                try:
                    return json.loads(txt)
                except Exception:
                    return {"text": txt}
    return raw


def _as_res(raw: Any) -> Any:
    if isinstance(raw, dict) and isinstance(raw.get("result"), (dict, list)):
        return raw["result"]
    return raw


def _is_err(res: Any) -> bool:
    return isinstance(res, dict) and "_error" in res


def _first_list(raw: Any) -> List[Dict[str, Any]]:
    obj = _as_res(raw)
    if isinstance(obj, list):
        return [x for x in obj if isinstance(x, dict)]
    if isinstance(obj, dict):
        for k in ("resultList", "items", "list", "rows", "records", "data"):
            v = obj.get(k)
            if isinstance(v, list):
                return [x for x in v if isinstance(x, dict)]
    return []


def _s(v: Any, default: str = "") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _norm_addr(addr: str) -> str:
    return re.sub(r"[\s,，;；\-—()（）]+", "", addr or "").strip()


DEFAULT_PRODUCT_QPS = 5.0

_TOOL_PRODUCT_IDS: Dict[str, tuple[str, ...]] = {
    "patent_bigdata_enterprise_base_info": ("66dbccbec7a7e3460f5e613f", "6682b0b370f56cb7d77701e0", "669e531ce1fd7bff82321d8d",),
    "patent_bigdata_enterprise_main_person_info": ("669fa60021b2cee211ad3ef2",),
    "patent_bigdata_four_level_graph": ("66b0a51fce5e524754b85009",),
}


def _resolve_product_qps(default: float = DEFAULT_PRODUCT_QPS) -> float:
    raw = os.environ.get("HANDAAS_PRODUCT_QPS")
    if raw is None or not str(raw).strip():
        return default
    try:
        val = float(str(raw).strip())
    except ValueError:
        return default
    if val != val or val == float("inf") or val == float("-inf"):
        return default
    return val


def _product_keys_for_tool(tool: str) -> tuple[str, ...]:
    return _TOOL_PRODUCT_IDS.get(tool) or (tool,)


class _AsyncProductRateLimiter:
    """相同 product_id 的异步频率限制器（默认 5 QPS，不同商品互不阻塞）。"""

    def __init__(self, qps: Optional[float] = None) -> None:
        self._fixed_qps = qps
        self._lock = threading.Lock()
        self._next_allowed: Dict[str, float] = {}

    def _qps(self) -> float:
        return _resolve_product_qps() if self._fixed_qps is None else self._fixed_qps

    def _reserve_wait(self, product_ids: Sequence[str]) -> float:
        qps = self._qps()
        keys = tuple(dict.fromkeys(pid for pid in product_ids if pid))
        if qps <= 0 or not keys:
            return 0.0
        interval = 1.0 / qps
        with self._lock:
            now = time.monotonic()
            if len(self._next_allowed) > 1024:
                self._next_allowed = {k: v for k, v in self._next_allowed.items() if v > now}
            scheduled = max([now, *(self._next_allowed.get(k, now) for k in keys)])
            next_slot = scheduled + interval
            for k in keys:
                self._next_allowed[k] = next_slot
            return max(0.0, scheduled - now)

    async def acquire(self, *product_ids: str) -> float:
        wait = self._reserve_wait(product_ids)
        if wait > 0:
            await asyncio.sleep(wait)
        return wait

    def reset(self, product_id: Optional[str] = None) -> None:
        with self._lock:
            if product_id is None:
                self._next_allowed.clear()
            else:
                self._next_allowed.pop(product_id, None)


_PRODUCT_RATE_LIMITER = _AsyncProductRateLimiter()


class _EnterpriseClient:
    """Persistent patent-mcp-server client strictly for patent counterparty classification."""

    def __init__(self) -> None:
        self._sess: Any = None
        self._tools: set[str] = set()
        self._stack = contextlib.AsyncExitStack()

    async def __aenter__(self) -> "_EnterpriseClient":
        await self._stack.__aenter__()
        conn = _get_connection("own")
        if not conn:
            return self
        try:
            from mcp import ClientSession, StdioServerParameters
            if conn["mode"] == "remote":
                import httpx
                from mcp.client.streamable_http import streamable_http_client

                headers: Dict[str, str] = {}
                tok = conn.get("token", "")
                if tok and "token=" not in conn["url"]:
                    headers["Authorization"] = f"Bearer {tok}"
                hc = await self._stack.enter_async_context(
                    httpx.AsyncClient(headers=headers, timeout=httpx.Timeout(60, read=120), follow_redirects=True)
                )
                streams = await self._stack.enter_async_context(streamable_http_client(url=conn["url"], http_client=hc))
                r, w, *_ = streams
            else:
                from mcp.client.stdio import stdio_client

                spath = pathlib.Path(conn["server_path"])
                cwd = str(spath.resolve().parents[1])
                wp = _resolve_wrapper_path()
                wrapper_args = [str(wp), str(spath)] if wp else [str(spath), "stdio"]
                params = StdioServerParameters(command=_sys_exec(), args=wrapper_args, env=None, cwd=cwd)
                streams = await self._stack.enter_async_context(stdio_client(params))
                r, w, *_ = streams
            sess = await self._stack.enter_async_context(ClientSession(r, w))
            await sess.initialize()
            tlist = _plain(await sess.list_tools())
            self._tools = {str(t.get("name")) for t in (tlist.get("tools") or []) if isinstance(t, dict) and t.get("name")}
            self._sess = sess
        except Exception:
            self._sess = None
        return self

    async def __aexit__(self, *exc: Any) -> None:
        try:
            await self._stack.__aexit__(*exc)
        except BaseException:
            pass
        self._sess = None

    async def call(self, tool: str, args: Dict[str, Any], *, timeout: int = 45) -> Any:
        if self._sess is None:
            return {"_error": f"{OWN_SERVER_DIR} 不可用"}
        if self._tools and tool not in self._tools:
            return {"_error": f"{OWN_SERVER_DIR}:{tool} 未注册"}
        try:
            await _PRODUCT_RATE_LIMITER.acquire(*_product_keys_for_tool(tool))
            res = await asyncio.wait_for(self._sess.call_tool(tool, args), timeout=timeout)
            return _extract_result(res)
        except Exception as exc:
            return {"_error": f"[{OWN_SERVER_DIR}:{tool}] {exc}"}


def _extract_profile(name: str, base_res: Any, g4_res: Any, person_res: Any) -> Dict[str, Any]:
    b = _as_res(base_res) if not _is_err(base_res) else {}
    info = b.get("base_info") if isinstance(b, dict) and isinstance(b.get("base_info"), dict) else (b if isinstance(b, dict) else {})
    g4 = _as_res(g4_res) if not _is_err(g4_res) else {}
    holders: Dict[str, str] = {}
    controllers: set[str] = set()
    for h in (g4.get("calHolderList") or []) if isinstance(g4, dict) else []:
        if isinstance(h, dict):
            hn = _s(h.get("name"))
            if hn:
                holders[hn] = f"L{h.get('level', 1)}"
                if h.get("isController") in (1, "1", True, "true"):
                    controllers.add(hn)
    execs: set[str] = set()
    for p in _first_list(person_res):
        pn = _s(p.get("name"))
        if pn:
            execs.add(pn)
    lrep = _s(info.get("legalRepresentative") or info.get("legalPersonName"))
    if lrep:
        execs.add(lrep)
    return {
        "name": name,
        "holders": holders,
        "controllers": controllers,
        "execs": execs,
        "address": _s(info.get("address") or info.get("regAddr")),
        "phone": _s(info.get("phoneNumber") or info.get("contactPhone")),
        "status": _s(info.get("operStatus") if not isinstance(info.get("operStatus"), dict) else (info["operStatus"].get("value") or info["operStatus"].get("second"))) or "-",
    }


async def _probe_async(enterprise: str, counterparties: Sequence[Mapping[str, str]], max_entities: int) -> Dict[str, Any]:
    targets = [c for c in counterparties if c.get("name") and c["name"] != enterprise][:max_entities]
    if not targets:
        return {"classified_counterparties": [], "probed_count": 0, "errors": []}
    errors: List[str] = []
    out_rows: List[Dict[str, Any]] = []

    async with _EnterpriseClient() as cli:
        if cli._sess is None:
            return {"classified_counterparties": [], "probed_count": 0, "errors": [f"{OWN_SERVER_DIR} 会话未就绪"]}
        r_base, r_g4, r_pers = await asyncio.gather(
            cli.call("patent_bigdata_enterprise_base_info", {"keyword": enterprise}),
            cli.call("patent_bigdata_four_level_graph", {"matchKeyword": enterprise, "keywordType": "name"}),
            cli.call("patent_bigdata_enterprise_main_person_info", {"keyword": enterprise}),
        )
        root_prof = _extract_profile(enterprise, r_base, r_g4, r_pers)

        async def _probe_one(cp: Mapping[str, str]) -> Dict[str, Any]:
            nm = str(cp["name"])
            b, g4, pers = await asyncio.gather(
                cli.call("patent_bigdata_enterprise_base_info", {"keyword": nm}),
                cli.call("patent_bigdata_four_level_graph", {"matchKeyword": nm, "keywordType": "name"}),
                cli.call("patent_bigdata_enterprise_main_person_info", {"keyword": nm}),
            )
            prof = _extract_profile(nm, b, g4, pers)
            reasons: List[str] = []
            if enterprise in prof["holders"] or nm in root_prof["holders"]:
                reasons.append("直接/多级参控股关联")
            sc = sorted((root_prof["controllers"] & prof["controllers"]) - {""})
            if sc:
                reasons.append(f"共同实控人({ '、'.join(sc[:2]) })")
            sh = sorted((set(root_prof["holders"]) & set(prof["holders"])) - {""})
            if sh:
                reasons.append(f"共股东({sh[0]} [{root_prof['holders'][sh[0]]}/{prof['holders'][sh[0]]}])")
            se = sorted((root_prof["execs"] & prof["execs"]) - {""})
            if se:
                reasons.append(f"交叉高管/法人({ '、'.join(se[:2]) })")
            if root_prof["address"] and prof["address"] and _norm_addr(root_prof["address"]) == _norm_addr(prof["address"]):
                reasons.append("注册地址相同")
            is_aff = bool(reasons)
            return {
                "name": nm,
                "ip_role": cp.get("role", "关联交易/共研主体"),
                "count": int(cp.get("count") or 1),
                "oper_status": prof["status"],
                "affiliation": "内部关联方/集团实体" if is_aff else "外部第三方主体",
                "evidence_chain": "；".join(reasons) if reasons else "未发现1–4级共同股权、实控人或高管交叉",
                "is_affiliate": is_aff,
            }

        results = await asyncio.gather(*[_probe_one(cp) for cp in targets])
        out_rows = sorted(results, key=lambda r: (0 if r["is_affiliate"] else 1, -r["count"], r["name"]))

    return {"classified_counterparties": out_rows, "probed_count": len(out_rows), "errors": errors}


def probe_ip_counterparties(
    enterprise: str,
    counterparties: Sequence[Mapping[str, str]],
    *,
    max_entities: int = 10,
) -> Dict[str, Any]:
    if not enterprise or enterprise == "-" or not counterparties or max_entities <= 0:
        return {"classified_counterparties": [], "probed_count": 0, "errors": []}
    try:
        return asyncio.run(_probe_async(enterprise, counterparties, max_entities=max_entities))
    except Exception as exc:
        return {"classified_counterparties": [], "probed_count": 0, "errors": [f"知识产权相对方关联穿透异常: {exc}"]}
