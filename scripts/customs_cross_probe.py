#!/usr/bin/env python3
"""Cross-MCP outbound/trading subsidiary & customs compliance risk probe for customs-skill."""
from __future__ import annotations

import asyncio
import contextlib
import json
import os
import threading
import time
import pathlib
import sys
from typing import Any, Dict, List, Mapping, Optional, Sequence

from mcp_server_wrapper import local_stdio_env


# 单 MCP 闭环配置：生产环境严格仅连接当前 Skill 专属 MCP 服务（customs-mcp-server）；
# 仅在研发测试阶段显式设置 HANDAAS_ALLOW_EXPERIMENTAL_CROSS_MCP=1 时才允许跨源实验探查。
OWN_ENV_PREFIX = 'CUSTOMS'
OWN_SERVER_DIR = 'customs-mcp-server'
SINGLE_MCP_ONLY = True
OWN_ALLOWED_TOOLS = frozenset(['customs_bigdata_business_anomalies', 'customs_bigdata_enterprise_invest_info', 'customs_bigdata_export_order_regions', 'customs_bigdata_export_product_trends', 'customs_bigdata_export_recruitment_profile', 'customs_bigdata_export_trends', 'customs_bigdata_fuzzy_search', 'customs_bigdata_import_trends', 'customs_bigdata_overseas_buyer_search', 'customs_bigdata_overseas_certifications', 'customs_bigdata_penalties'])
PRUNED_TOOLS = frozenset(['enterprise_risk_insight_score'])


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


def _resolve_wrapper_path() -> pathlib.Path:
    return pathlib.Path(__file__).resolve().parent / "mcp_server_wrapper.py"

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


def _as_result(raw: Any) -> Any:
    if isinstance(raw, dict) and isinstance(raw.get("result"), (dict, list)):
        return raw["result"]
    return raw


def _is_err(res: Any) -> bool:
    return isinstance(res, dict) and "_error" in res


def _text(v: Any, limit: int = 0) -> str:
    if v in (None, "", [], {}):
        return ""
    s = " ".join(str(v).split())
    return s[:limit] if limit and len(s) > limit else s


def _int_val(v: Any) -> Optional[int]:
    if v in (None, "", "-", "—", []) or isinstance(v, bool):
        return None
    try:
        return int(float(str(v).replace(",", "").strip()))
    except (ValueError, TypeError):
        return None


def _first_list(raw: Any) -> List[Dict[str, Any]]:
    obj = _as_result(raw)
    if isinstance(obj, list):
        return [x for x in obj if isinstance(x, dict)]
    if isinstance(obj, dict):
        for k in ("punishmentList", "anomalyList", "resultList", "investList", "items", "list", "rows", "records", "data"):
            v = obj.get(k)
            if isinstance(v, list):
                return [x for x in v if isinstance(x, dict)]
    return []


def _total_of(raw: Any, fallback_len: int) -> int:
    obj = _as_result(raw)
    if isinstance(obj, dict):
        for k in ("punishmentCount", "anomalyCount", "total", "totalCount", "count"):
            iv = _int_val(obj.get(k))
            if iv is not None:
                return iv
    return fallback_len


DEFAULT_PRODUCT_QPS = 5.0

_TOOL_PRODUCT_IDS: Dict[str, tuple[str, ...]] = {
    "customs_bigdata_enterprise_invest_info": ("669e5ee54efb02e6f96c7c9c",),
    "customs_bigdata_business_anomalies": ("66a248f381d41651f2689d95",),
    "customs_bigdata_penalties": ("66a24a59515324c521d6610d",),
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


class _SiblingClient:
    """Persistent multi-server client scoped strictly to enterprise and enterprise-risk."""

    def __init__(self, domains: Sequence[str]) -> None:
        self._domains = list(domains)
        self._sessions: Dict[str, Any] = {}
        self._domain_locks: Dict[str, asyncio.Lock] = {}
        self._tools: Dict[str, set[str]] = {}
        self._stack = contextlib.AsyncExitStack()

    async def __aenter__(self) -> "_SiblingClient":
        await self._stack.__aenter__()
        return self

    async def __aexit__(self, *exc: Any) -> None:
        try:
            await self._stack.__aexit__(*exc)
        except BaseException:
            pass
        self._sessions.clear()

    async def ensure(self, domain: str) -> Optional[Any]:
        if domain in self._sessions:
            return self._sessions[domain]
        lock = self._domain_locks.setdefault(domain, asyncio.Lock())
        async with lock:
            return await self._ensure_locked(domain)

    async def _ensure_locked(self, domain: str) -> Optional[Any]:
        if domain in self._sessions:
            return self._sessions[domain]
        conn = _get_connection(domain)
        if not conn:
            return None
        try:
            from mcp import ClientSession, StdioServerParameters
            if conn["mode"] == "remote":
                import httpx
                from mcp.client.streamable_http import streamable_http_client

                headers: Dict[str, str] = {}
                tok = conn.get("token", "")
                if tok and "token=" not in conn["url"]:
                    headers["Authorization"] = f"Bearer {tok}"
                from mcp_client import _make_sse_safe_http_client

                hc = await self._stack.enter_async_context(
                    _make_sse_safe_http_client(httpx, headers=headers, timeout=httpx.Timeout(60, read=120), follow_redirects=True)
                )
                streams = await self._stack.enter_async_context(streamable_http_client(url=conn["url"], http_client=hc))
                r, w, *_ = streams
            else:
                from mcp.client.stdio import stdio_client

                spath = pathlib.Path(conn["server_path"])
                cwd = str(spath.resolve().parents[1])
                wp = _resolve_wrapper_path()
                wrapper_args = [str(wp), str(spath)]
                params = StdioServerParameters(command=_sys_exec(), args=wrapper_args, env=local_stdio_env(), cwd=cwd)
                streams = await self._stack.enter_async_context(stdio_client(params))
                r, w, *_ = streams
            session = await self._stack.enter_async_context(ClientSession(r, w))
            await session.initialize()
            tlist = _plain(await session.list_tools())
            self._tools[domain] = {str(t.get("name")) for t in (tlist.get("tools") or []) if isinstance(t, dict) and t.get("name")}
            self._sessions[domain] = session
            return session
        except Exception:
            return None

    async def call(self, domain: str, tool: str, args: Dict[str, Any], *, timeout: int = 45) -> Any:
        if tool in PRUNED_TOOLS:
            return {"_pruned": True, "_error": f"已剔除低价值冗余工具: {tool}"}
        if tool in OWN_ALLOWED_TOOLS:
            target_domain = "own"
        elif _allow_experimental_cross_mcp():
            target_domain = domain
        else:
            return {"_error": f"单MCP闭环模式已禁止运行时跨源调用: {tool}"}
        sess = await self.ensure(target_domain)
        if sess is None:
            return {"_error": f"{OWN_SERVER_DIR} MCP 不可用"}
        if self._tools.get(target_domain) and tool not in self._tools[target_domain]:
            return {"_error": f"{OWN_SERVER_DIR}:{tool} 未注册"}
        try:
            await _PRODUCT_RATE_LIMITER.acquire(*_product_keys_for_tool(tool))
            res = await asyncio.wait_for(sess.call_tool(tool, args), timeout=timeout)
            return _extract_result(res)
        except Exception as exc:
            return {"_error": f"[{OWN_SERVER_DIR}:{tool}] {exc}"}


def _is_trade_sub(name: str) -> bool:
    return any(k in name for k in ("贸易", "进出口", "国际", "外贸", "跨境", "香港", "海外", "供应链", "物流", "商贸"))


async def _probe_async(enterprise: str, max_entities: int) -> Dict[str, Any]:
    errors: List[str] = []
    if not enterprise or enterprise == "-":
        return {"entity_probes": [], "trading_subsidiaries": [], "probed_count": 0, "errors": []}

    async with _SiblingClient(["own"]) as cli:
        inv_res = await cli.call("enterprise", "customs_bigdata_enterprise_invest_info", {"keyword": enterprise})
        if _is_err(inv_res):
            errors.append(f"对外投资获取失败: {inv_res.get('_error')}")

        invest_list = _first_list(inv_res) if not _is_err(inv_res) else []
        trading_subs: List[Dict[str, str]] = []
        sub_targets: List[Dict[str, str]] = []
        seen: set[str] = {enterprise}

        # Prioritize trading/export subsidiaries, then general active subsidiaries
        ordered_inv = sorted(
            invest_list,
            key=lambda x: (0 if _is_trade_sub(_text(x.get("name") or x.get("entName") or x.get("investEnterprise"))) else 1),
        )
        for item in ordered_inv:
            nm = _text(item.get("name") or item.get("entName") or item.get("investEnterprise"))
            if not nm or nm == "-" or nm in seen:
                continue
            st_raw = item.get("operStatus") or item.get("status")
            st = _text(st_raw.get("value") if isinstance(st_raw, Mapping) else st_raw) or "-"
            ratio = _text(item.get("ratio") or item.get("fundedRatio") or item.get("investmentRatio")) or "-"
            is_tr = _is_trade_sub(nm)
            if is_tr:
                trading_subs.append({"name": nm, "ratio": ratio, "status": st, "tag": "贸易/进出口/跨境类子公司"})
            if len(sub_targets) < max(0, max_entities - 1) and not any(bad in st for bad in ("注销", "吊销")):
                seen.add(nm)
                sub_targets.append({"name": nm, "role": "贸易关联子公司" if is_tr else "对外投资子公司", "ratio": ratio})

        probe_queue = [{"name": enterprise, "role": "外贸主主体", "ratio": "100%"}] + sub_targets

        import risk_time_split as _rts

        async def _one(t: Dict[str, str]) -> Dict[str, Any]:
            nm = t["name"]
            pen_res, abn_res = await asyncio.gather(
                cli.call("enterprise-risk", "customs_bigdata_penalties", {"matchKeyword": nm, "keywordType": "name"}),
                cli.call("enterprise-risk", "customs_bigdata_business_anomalies", {"matchKeyword": nm, "keywordType": "name"}),
            )
            if _is_err(pen_res) and _is_err(abn_res):
                errors.append(f"{nm}: 风险核查接口不可用")

            pen_rows = _first_list(pen_res) if not _is_err(pen_res) else []
            abn_rows = _first_list(abn_res) if not _is_err(abn_res) else []
            pen_cnt = _total_of(pen_res, len(pen_rows)) if not _is_err(pen_res) else 0
            abn_cnt = _total_of(abn_res, len(abn_rows)) if not _is_err(abn_res) else 0

            pen_split = _rts.split_records_by_recency(
                pen_rows, ("punishDecisionDate", "decisionDate", "punishDate", "publishDate")
            )
            abn_split = _rts.split_records_by_recency(
                abn_rows, ("createDate", "putDate"), remove_keys=("removeDate",), status_keys=("removeReason",)
            )
            cur_pen = int(pen_split["current_count"])
            hist_pen = int(pen_split["historical_count"])
            cur_abn = int(abn_split["current_count"])
            hist_abn = int(abn_split["historical_count"])
            cur_tot = cur_pen + cur_abn
            hist_tot = hist_pen + hist_abn

            tagged_pens = [{**r, "_entity_name": nm, "_entity_role": t["role"]} for r in pen_rows]
            tagged_abns = [{**r, "_entity_name": nm, "_entity_role": t["role"]} for r in abn_rows]

            customs_pen_hits = sum(
                1 for r in pen_rows
                if any(k in json.dumps(r, ensure_ascii=False) for k in ("海关", "外汇", "税务", "商检", "口岸", "报关", "走私"))
            )

            flags: List[str] = []
            if cur_pen > 0:
                flags.append(f"近12月行政处罚({cur_pen})")
            if cur_abn > 0:
                flags.append(f"当前在列/近12月经营异常({cur_abn})")
            if customs_pen_hits > 0:
                flags.append(f"含海关/税汇相关处罚({customs_pen_hits})")
            if hist_pen > 0:
                flags.append(f"历史行政处罚({hist_pen})")
            if hist_abn > 0:
                flags.append(f"历史已移出经营异常({hist_abn})")

            if cur_tot > 0:
                tier = "当前/近12月高关注"
            elif hist_tot > 0:
                tier = "当前清洁·仅存历史记录"
            else:
                tier = "当前及历史清洁"

            has_alert = bool(cur_tot > 0)
            has_any_record = bool(pen_cnt > 0 or abn_cnt > 0)
            return {
                "name": nm,
                "role": t["role"],
                "ratio": t["ratio"],
                "risk_score": "-",
                "risk_level": tier,
                "compliance_tier": tier,
                "penalty_count": pen_cnt,
                "anomaly_count": abn_cnt,
                "current_penalty_count": cur_pen,
                "historical_penalty_count": hist_pen,
                "current_anomaly_count": cur_abn,
                "historical_anomaly_count": hist_abn,
                "current_alert_count": cur_tot,
                "historical_record_count": hist_tot,
                "compliance_flags": "、".join(flags) or "当前及历史均未检出行政处罚或经营异常",
                "has_alert": has_alert,
                "has_any_record": has_any_record,
                "_penalties_raw": tagged_pens,
                "_anomalies_raw": tagged_abns,
            }

        results = await asyncio.gather(*(_one(t) for t in probe_queue[:max_entities]))

    all_penalties: List[Dict[str, Any]] = []
    all_anomalies: List[Dict[str, Any]] = []
    clean_results: List[Dict[str, Any]] = []
    for item in results:
        all_penalties.extend(item.pop("_penalties_raw", []))
        all_anomalies.extend(item.pop("_anomalies_raw", []))
        clean_results.append(item)

    import risk_time_split as _rts
    dual_track = _rts.analyze_risk_bundle_dual(
        penalties=all_penalties,
        anomalies=all_anomalies,
    )

    return {
        "entity_probes": clean_results,
        "trading_subsidiaries": trading_subs[:10],
        "probed_count": len(clean_results),
        "alert_count": sum(1 for x in clean_results if x["has_alert"]),
        "historical_only_count": sum(1 for x in clean_results if (not x["has_alert"]) and x.get("has_any_record")),
        "penalties_raw": all_penalties,
        "anomalies_raw": all_anomalies,
        "risk_dual_track": dual_track,
        "errors": errors[:10],
    }


def probe_customs_compliance(enterprise: str, *, max_entities: int = 10) -> Dict[str, Any]:
    """Synchronously probe target enterprise & trading subsidiaries across enterprise + enterprise-risk MCPs."""
    if not enterprise or enterprise == "-" or max_entities <= 0:
        return {"entity_probes": [], "trading_subsidiaries": [], "probed_count": 0, "alert_count": 0, "errors": []}
    try:
        return asyncio.run(_probe_async(enterprise, max_entities=max_entities))
    except Exception as exc:
        return {
            "entity_probes": [],
            "trading_subsidiaries": [],
            "probed_count": 0,
            "alert_count": 0,
            "errors": [f"外贸主体合规与关联子公司穿透异常: {exc}"],
        }
