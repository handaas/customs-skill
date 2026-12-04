#!/usr/bin/env python3
"""Cross-MCP outbound/trading subsidiary & customs compliance risk probe for customs-skill."""
from __future__ import annotations

import asyncio
import contextlib
import json
import os
import pathlib
import sys
from typing import Any, Dict, List, Mapping, Optional, Sequence


_SERVER_MAP = {
    "enterprise": ("ENTERPRISE", "enterprise-mcp-server"),
    "enterprise-risk": ("ENTERPRISE_RISK", "enterprise-risk-mcp-server"),
}


def _find_repo_root() -> Optional[pathlib.Path]:
    env_root = os.environ.get("HANDAAS_MCP_SERVER_ROOT")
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


def _get_connection(domain: str) -> Optional[Dict[str, str]]:
    prefix, server_dir = _SERVER_MAP[domain]
    url = os.environ.get(f"{prefix}_MCP_URL", "").strip()
    tok = os.environ.get(f"{prefix}_MCP_TOKEN", "").strip()
    if url:
        return {"mode": "remote", "url": url, "token": tok}
    repo_root = _find_repo_root()
    if repo_root:
        spath = repo_root / server_dir / "server" / "mcp_server.py"
        if spath.is_file():
            return {"mode": "local", "server_path": str(spath)}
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
        for k in ("resultList", "investList", "items", "list", "rows", "records", "data"):
            v = obj.get(k)
            if isinstance(v, list):
                return [x for x in v if isinstance(x, dict)]
    return []


def _total_of(raw: Any, fallback_len: int) -> int:
    obj = _as_result(raw)
    if isinstance(obj, dict):
        for k in ("total", "totalCount", "count"):
            iv = _int_val(obj.get(k))
            if iv is not None:
                return iv
    return fallback_len


class _SiblingClient:
    """Persistent multi-server client scoped strictly to enterprise and enterprise-risk."""

    def __init__(self, domains: Sequence[str]) -> None:
        self._domains = list(domains)
        self._sessions: Dict[str, Any] = {}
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
                hc = await self._stack.enter_async_context(
                    httpx.AsyncClient(headers=headers, timeout=httpx.Timeout(60, read=120), follow_redirects=True)
                )
                streams = await self._stack.enter_async_context(streamable_http_client(url=conn["url"], http_client=hc))
                r, w, *_ = streams
            else:
                from mcp.client.stdio import stdio_client

                spath = pathlib.Path(conn["server_path"])
                cwd = str(spath.resolve().parents[1])
                wrapper = str(pathlib.Path(__file__).resolve().parents[2] / "assets" / "mcp_server_wrapper.py")
                params = StdioServerParameters(command=_sys_exec(), args=[wrapper, str(spath)], env=None, cwd=cwd)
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
        sess = await self.ensure(domain)
        if sess is None:
            return {"_error": f"{domain} MCP 不可用"}
        if self._tools.get(domain) and tool not in self._tools[domain]:
            return {"_error": f"{domain}:{tool} 未注册"}
        try:
            res = await asyncio.wait_for(sess.call_tool(tool, args), timeout=timeout)
            return _extract_result(res)
        except Exception as exc:
            return {"_error": f"[{domain}:{tool}] {exc}"}


def _is_trade_sub(name: str) -> bool:
    return any(k in name for k in ("贸易", "进出口", "国际", "外贸", "跨境", "香港", "海外", "供应链", "物流", "商贸"))


async def _probe_async(enterprise: str, max_entities: int) -> Dict[str, Any]:
    errors: List[str] = []
    if not enterprise or enterprise == "-":
        return {"entity_probes": [], "trading_subsidiaries": [], "probed_count": 0, "errors": []}

    async with _SiblingClient(["enterprise", "enterprise-risk"]) as cli:
        inv_res = await cli.call("enterprise", "enterprise_get_enterprise_invest_info", {"keyword": enterprise})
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

        async def _one(t: Dict[str, str]) -> Dict[str, Any]:
            nm = t["name"]
            sc_res, pen_res, abn_res = await asyncio.gather(
                cli.call("enterprise-risk", "enterprise_risk_insight_score", {"matchKeyword": nm, "keywordType": "name"}),
                cli.call("enterprise-risk", "risk_insight_penalties", {"matchKeyword": nm, "keywordType": "name"}),
                cli.call("enterprise-risk", "risk_insight_business_anomalies", {"matchKeyword": nm, "keywordType": "name"}),
            )
            if _is_err(sc_res) and _is_err(pen_res) and _is_err(abn_res):
                errors.append(f"{nm}: 风险MCP穿透失败")

            sc = _as_result(sc_res) if not _is_err(sc_res) else {}
            pen_rows = _first_list(pen_res) if not _is_err(pen_res) else []
            abn_rows = _first_list(abn_res) if not _is_err(abn_res) else []
            pen_cnt = _total_of(pen_res, len(pen_rows)) if not _is_err(pen_res) else 0
            abn_cnt = _total_of(abn_res, len(abn_rows)) if not _is_err(abn_res) else 0

            customs_pen_hits = sum(
                1 for r in pen_rows
                if any(k in json.dumps(r, ensure_ascii=False) for k in ("海关", "外汇", "税务", "商检", "口岸", "报关", "走私"))
            )
            score_v = sc.get("score") if isinstance(sc, dict) else None
            risk_level = _text(sc.get("riskLevel") or sc.get("grade")) or "-" if isinstance(sc, dict) else "-"

            flags: List[str] = []
            if customs_pen_hits > 0:
                flags.append(f"海关/外汇/税务类处罚({customs_pen_hits})")
            elif pen_cnt > 0:
                flags.append(f"行政处罚({pen_cnt})")
            if abn_cnt > 0:
                flags.append(f"经营异常({abn_cnt})")

            has_alert = bool(pen_cnt > 0 or abn_cnt > 0)
            return {
                "name": nm,
                "role": t["role"],
                "ratio": t["ratio"],
                "risk_score": str(score_v) if score_v is not None else "-",
                "risk_level": risk_level,
                "penalty_count": pen_cnt,
                "anomaly_count": abn_cnt,
                "compliance_flags": "、".join(flags) or "暂未检出行政处罚或经营异常",
                "has_alert": has_alert,
            }

        results = await asyncio.gather(*(_one(t) for t in probe_queue[:max_entities]))

    return {
        "entity_probes": results,
        "trading_subsidiaries": trading_subs[:10],
        "probed_count": len(results),
        "alert_count": sum(1 for x in results if x["has_alert"]),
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
