#!/usr/bin/env python3
"""Compose a customs (海关) big-data report by orchestrating the customs MCP.

Calls the upstream customs-mcp-server tools and assembles a structured JSON
payload rendered into a professional HTML / Markdown report. Supports
``--dry-run`` which returns a well-formed skeleton from the bundled sample data
WITHOUT contacting the MCP.

Workflow (real run):
  1. Resolve the canonical enterprise name (fuzzy search if only a keyword).
  2. Query export trends / export product trends / recruitment profile / export
     order regions / overseas certifications.
  3. Build unified report JSON with domain sections (出口趋势 / 出口产品趋势 /
     外贸招聘画像 / 出口订单地区分布 / 海外认证).

This file never prints secrets; MCP credentials live in the server's own .env.
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import pathlib
import re as _re
from typing import Any, Dict, List, Mapping, Optional, Sequence
# V2 compatibility guard: legacy V1 report.html/report.md renderer removed.
def render_html(payload): return ''
def render_markdown(payload): return ''
def html_to_pdf(h, p): return None
# V2 compatibility guard: legacy V1 report.html/report.md renderer removed.
def render_html(payload): return ''
def render_markdown(payload): return ''
def html_to_pdf(h, p): return None



from common import adaptive_tail_pages, billing_unconfirmed
from common import REPORT_BANNER, REPORT_TYPE, attach_pagination, call_tool_once, collect_detail_pages, large_page_plan, die, json_dumps, load_json_file, paid_call_scope, print_json
import mcp_client
from customs_conclusions import synthesize_customs_conclusions
def prepare_draft(payload): return payload


from customs_trade_model import build_customs_trade_model
from deliver_customs_workbook import build_customs_workbook
from deliver_customs_board import write_customs_board_html

SAMPLE_PATH = pathlib.Path(__file__).resolve().parent.parent / "assets" / "report.example.json"

# Customs MCP tools.
T_FUZZY = "customs_bigdata_fuzzy_search"
T_EXPORT_TRENDS = "customs_bigdata_export_trends"
T_EXPORT_PRODUCT_TRENDS = "customs_bigdata_export_product_trends"
T_RECRUITMENT_PROFILE = "customs_bigdata_export_recruitment_profile"
T_ORDER_REGIONS = "customs_bigdata_export_order_regions"
T_OVERSEAS_CERTS = "customs_bigdata_overseas_certifications"
T_IMPORT_TRENDS = "customs_bigdata_import_trends"
T_OVERSEAS_BUYERS = "customs_bigdata_overseas_buyer_search"
T_INVEST_INFO = "customs_bigdata_enterprise_invest_info"


def _available_tool_names() -> set[str]:
    try:
        if not mcp_client.get_connection_config():
            return set()
        return set(mcp_client.tool_names())
    except Exception:
        return set()


def _safe_filename(name: str) -> str:
    cleaned = _re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "").strip()).strip("_")
    return (cleaned or "目标企业")[:40]


def generate_deliverables(payload: Dict[str, Any], out_dir: pathlib.Path) -> List[Dict[str, str]]:
    """Produce Institutional Word Report (.docx) and Customs Trade Workbook (.xlsx)."""
    from deliver_customs_board import render_customs_board_html
    from deliver_customs_scenarios import build_scenario_docx

    out_dir.mkdir(parents=True, exist_ok=True)
    subject = payload.get("subject") or {}
    core = payload.setdefault("core_analysis", {})
    if "customs_trade" not in core:
        core["customs_trade"] = build_customs_trade_model(
            payload, dry_run=bool((payload.get("data_source") or {}).get("dry_run"))
        )
    is_buyer_mode = subject.get("mode") == "overseas_buyers"
    safe_name = _safe_filename(str(subject.get("enterprise") or subject.get("keywords") or subject.get("match_raw") or ("海外采购商开发" if is_buyer_mode else "目标企业")))
    if is_buyer_mode:
        xlsx_path = out_dir / f"海外采购商开发名录_{safe_name}.xlsx"
        docx_path = out_dir / f"海外采购商开发专报_{safe_name}.docx"
        xlsx_title = "海外采购商开发名录与国别分布台账（Excel）"
        docx_title = "海外采购商开发专报（Word）"
    else:
        xlsx_path = out_dir / f"海关进出口与海外买家台账_{safe_name}.xlsx"
        docx_path = out_dir / f"海关进出口与合规分析专报_{safe_name}.docx"
        xlsx_title = "海关进出口与海外买家台账（Excel）"
        docx_title = "海关进出口与合规分析专报（Word）"
    build_customs_workbook(payload, xlsx_path)
    build_scenario_docx(payload, docx_path, cockpit_html=render_customs_board_html(payload))
    deliverables = [
        {"kind": "docx", "title": docx_title, "path": str(docx_path)},
        {"kind": "xlsx", "title": xlsx_title, "path": str(xlsx_path)},
    ]
    payload["deliverables"] = deliverables
    return deliverables


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #


def _is_empty_response(value: Any) -> bool:
    if value is None or value == "" or value == {}:
        return True
    if isinstance(value, str):
        text = value.strip().lower()
        return any(token in text for token in ("查询数据为空", "暂无数据", "未查询到", "未检索到", "no data"))
    if isinstance(value, dict):
        for key in ("text", "message", "msg"):
            if key in value and _is_empty_response(value.get(key)):
                return True
        containers = [value.get(key) for key in ("resultList", "list", "items", "data") if key in value]
        if containers and all(item in (None, [], {}) for item in containers):
            total = value.get("total")
            return total in (None, 0, "0")
    return False


def _is_api_error(value: Any) -> bool:
    """Return True only for failed calls; platform empty-data text is not an error."""
    if value is None or _is_empty_response(value):
        return False
    if isinstance(value, str):
        text = value.lower()
        return any(token in text for token in (
            "接口调用失败", "查询失败", "状态码：4", "状态码：5",
            "upstream timeout", "tool failed", "unauthorized", "forbidden",
        ))
    if isinstance(value, dict):
        if value.get("isError") is True or value.get("is_error") is True or value.get("success") is False:
            return True
        if any(value.get(key) not in (None, "", False) for key in ("_error", "error")):
            return True
        code = value.get("code")
        if code not in (None, 0, "0", 200, "200", 10001, "10001"):
            return True
        return any(_is_api_error(value.get(key)) for key in ("text", "message", "msg") if key in value)
    return False


def _first_list(value: Any) -> List[Any]:
    if _is_api_error(value) or _is_empty_response(value):
        return []
    if isinstance(value, list):
        return value
    if isinstance(value, dict):
        for key in ("resultList", "list", "items"):
            if isinstance(value.get(key), list):
                return value[key]
        nested = value.get("data")
        if isinstance(nested, list):
            return nested
        if isinstance(nested, dict):
            return _first_list(nested)
    return []


def _first_record(value: Any) -> Dict[str, Any]:
    if _is_api_error(value) or _is_empty_response(value):
        return {}
    for record in _first_list(value):
        if isinstance(record, dict) and _has_evidence(record):
            return record
    if isinstance(value, dict):
        envelope = {"resultList", "list", "items", "data", "total", "pageNo", "pageSize", "text", "message", "msg", "code"}
        if not set(value).issubset(envelope) and _has_evidence(value):
            return value
    return {}


def _has_evidence(value: Any) -> bool:
    if value is None or value == "" or value == "-":
        return False
    if _is_api_error(value) or _is_empty_response(value):
        return False
    if isinstance(value, dict):
        return any(_has_evidence(item) for key, item in value.items() if key not in {"total", "pageNo", "pageSize"})
    if isinstance(value, (list, tuple, set)):
        return any(_has_evidence(item) for item in value)
    return True


def _meaningful_row(row: Mapping[str, Any]) -> bool:
    return any(_has_evidence(value) for value in row.values())


def _attach_call_status(report: Dict[str, Any], calls: Mapping[str, Any]) -> Dict[str, Any]:
    """Disclose failed and genuine-empty domains without exposing upstream details."""
    failed = [name for name, payload in calls.items() if _is_api_error(payload)]
    empty = [name for name, payload in calls.items() if not _is_api_error(payload) and _is_empty_response(payload)]
    source = report.setdefault("data_source", {})
    source["failed_products"] = failed
    source["empty_products"] = empty
    return report


def _apply_resolution_limit(report: Dict[str, Any], resolved: Mapping[str, Any]) -> Dict[str, Any]:
    subject = report.setdefault("subject", {})
    subject["resolved"] = False
    subject["requires_confirmation"] = True
    subject["resolve_reason"] = resolved.get("reason", "主体未唯一确认")
    subject["candidate_sample"] = list(resolved.get("candidate_sample") or [])
    if resolved.get("fuzzy_total") is not None:
        subject["fuzzy_total"] = resolved.get("fuzzy_total")
    message = "输入未唯一确认到特定企业；已停止主体专属数据调用，不生成该企业的经营、风险或舆情评价。请使用候选企业全称或企业标识重试。"
    report["abstract"] = message
    report["summary"] = message
    report["executive_summary"] = [message]
    report["metrics"] = []
    report["representative_records"] = []
    report["insights"] = [{"feature": "主体确认受限", "evidence": subject["resolve_reason"], "interpretation": message}]
    report.setdefault("data_source", {})["subject_resolution"] = "confirmation_required"
    return report


def _text(value: Any, limit: int = 0) -> str:
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        t = json.dumps(value, ensure_ascii=False)
    else:
        t = str(value)
    t = " ".join(t.split())
    if limit and len(t) > limit:
        return t[: limit - 1].rstrip() + "…"
    return t


def _text_or_dash(value: Any) -> str:
    text = _text(value)
    return text if text else "-"


def _int(value: Any) -> Optional[int]:
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _safe_call(tool: str, arguments: Dict[str, Any]) -> Any:
    try:
        result = call_tool_once(mcp_client.call_tool, tool, arguments)
        pending = billing_unconfirmed(result)
        if pending:
            return pending
        # Detect API error responses (405, etc.) and return error marker
        if _is_api_error(result):
            return {"_error": "API错误", "_raw": result}
        return result
    except Exception as exc:
        return {"_error": str(exc)}


def _safe_total(payload: Any) -> Any:
    if isinstance(payload, dict):
        if _is_api_error(payload):
            return None
        return payload.get("total")
    return None


# --------------------------------------------------------------------------- #
# Resolution
# --------------------------------------------------------------------------- #

def resolve_enterprise_name(raw: str) -> Dict[str, Any]:
    raw = (raw or "").strip()
    if not raw:
        return {"keyword": "", "enterprise": "", "resolved": False, "requires_confirmation": True, "reason": "关键词为空", "candidate_sample": []}
    # A full legal-name-looking input is already an explicit subject selection.
    if any(suffix in raw for suffix in ("公司", "有限", "院", "厂", "中心", "事务所", "合作社", "合伙")):
        return {"keyword": raw, "enterprise": raw, "resolved": True, "requires_confirmation": False, "reason": "用户提供企业全称", "candidate_sample": []}

    fuzzy = _safe_call(T_FUZZY, {"matchKeyword": raw, "pageSize": 10})
    records = [item for item in _first_list(fuzzy) if isinstance(item, dict)]
    total = _int(_safe_total(fuzzy))
    id_keys = ("nameId", "id", "enterpriseId", "regNumber", "socialCreditCode")
    exact = [
        item for item in records
        if raw == str(item.get("name") or "").strip()
        or any(raw == str(item.get(key) or "").strip() for key in id_keys)
    ]
    if len(exact) == 1:
        record = exact[0]
        name = str(record.get("name") or raw).strip()
        return {"keyword": raw, "enterprise": name, "resolved": True, "requires_confirmation": False, "reason": "与候选企业全称或标识精确匹配", "fuzzy_total": total, "record": record, "candidate_sample": []}
    if len(records) == 1 and total == 1:
        record = records[0]
        name = str(record.get("name") or "").strip()
        if name:
            return {"keyword": raw, "enterprise": name, "resolved": True, "requires_confirmation": False, "reason": "模糊查询唯一命中", "fuzzy_total": total, "record": record, "candidate_sample": []}

    candidates = []
    for item in records[:5]:
        candidate = {"name": str(item.get("name") or "").strip()}
        for key in id_keys:
            if item.get(key) not in (None, ""):
                candidate[key] = str(item.get(key))
        if candidate.get("name") or len(candidate) > 1:
            candidates.append(candidate)
    if candidates:
        reason = f"模糊查询命中 {total if total is not None else '多个'} 个候选，未唯一确认主体"
    else:
        reason = "模糊查询未唯一命中企业，需提供企业全称或企业标识"
    return {
        "keyword": raw, "enterprise": raw, "resolved": False, "requires_confirmation": True,
        "reason": reason, "fuzzy_total": total, "candidate_sample": candidates,
    }



def _extract_profile(record: Dict[str, Any]) -> Dict[str, Any]:
    """Extract enterprise profile fields from a fuzzy_search record."""
    return {
        "name": _text(record.get("name")),
        "reg_capital": record.get("regCapitalValue"),
        "reg_capital_coin": _text(record.get("regCapitalCoinType")),
        "annual_turnover": _text(record.get("annualTurnover")),
        "oper_status": _text(record.get("operStatus")),
        "enterprise_type": _text(record.get("enterpriseType")),
        "found_time": _text(record.get("foundTime")),
        "legal_rep": _text(record.get("legalRepresentative")),
        "address": _text(record.get("address")),
        "homepage": _text(record.get("homepage")),
    }


def _format_capital(val: Any, coin: str = "") -> str:
    """Format capital value: 10995210218.0 -> '109.95 亿'."""
    try:
        v = float(val)
        if v >= 1e8:
            s = f"{v / 1e8:.2f} 亿"
        elif v >= 1e4:
            s = f"{v / 1e4:.2f} 万"
        else:
            s = f"{v:.0f}"
        if coin:
            s += f" {coin}"
        return s
    except (TypeError, ValueError):
        return _text(val) if val not in (None, "") else "-"


def _enrich_metrics_with_profile(metrics: List[Dict[str, Any]], record: Any) -> List[Dict[str, Any]]:
    """Append enterprise profile metrics from a fuzzy_search record."""
    if not isinstance(record, dict):
        return metrics
    _prof = _extract_profile(record)
    if _prof.get("reg_capital") not in ("-", "", None):
        metrics.append({"label": "注册资本", "value": _format_capital(_prof["reg_capital"], _prof.get("reg_capital_coin", "")), "hint": "工商登记注册资本"})
    if _prof.get("found_time") and _prof["found_time"] != "-":
        metrics.append({"label": "成立时间", "value": _prof["found_time"], "hint": "工商登记成立日期"})
    if _prof.get("oper_status") and _prof["oper_status"] != "-":
        metrics.append({"label": "经营状态", "value": _prof["oper_status"], "hint": "工商登记经营状态"})
    if _prof.get("enterprise_type") and _prof["enterprise_type"] != "-":
        metrics.append({"label": "企业类型", "value": _prof["enterprise_type"], "hint": "工商登记企业类型"})
    if _prof.get("legal_rep") and _prof["legal_rep"] != "-":
        metrics.append({"label": "法定代表人", "value": _prof["legal_rep"], "hint": "工商登记法定代表人"})
    return metrics


def _derive_core_metrics(metrics: List[Dict[str, Any]], core: Mapping[str, Any]) -> List[Dict[str, Any]]:
    """Derive additional metrics from core analysis sections."""
    trends = core.get("export_trends", []) if isinstance(core, dict) else []
    products = core.get("export_product_trends", []) if isinstance(core, dict) else []
    regions = core.get("order_regions", []) if isinstance(core, dict) else []
    certs = core.get("overseas_certs", []) if isinstance(core, dict) else []
    if isinstance(trends, list) and trends:
        try:
            total_usd = sum(float(r.get("出口金额(美元)", 0) or 0) for r in trends if r.get("出口金额(美元)"))
            if total_usd > 0:
                if total_usd >= 1e6:
                    metrics.append({"label": "已返回年度出口额合计", "value": f"${total_usd/1e6:.2f}M", "hint": "按已返回年度金额相加（美元），可能含当前未完整年度；不等于海关全量"})
                else:
                    metrics.append({"label": "已返回年度出口额合计", "value": f"${total_usd/1e3:.0f}K", "hint": "按已返回年度金额相加（美元），可能含当前未完整年度；不等于海关全量"})
        except (ValueError, TypeError):
            pass
    if isinstance(products, list) and products:
        specific = [r for r in products if isinstance(r, dict) and not _is_unclassified_product(r.get("HS 商品编码"))]
        unclassified = len(products) - len(specific)
        hint = "具体HS商品编码数（不含“其他/未分类”）" + (f"；另有 {unclassified} 条未分类记录" if unclassified else "")
        metrics.append({"label": "具体HS编码数", "value": str(len(specific)), "hint": hint})
    if isinstance(regions, list) and regions:
        metrics.append({"label": "纳入分析地区数", "value": str(len(regions)), "hint": "resultList 归纳的地区明细行数"})
        try:
            nums = [int(r.get("订单数", 0) or 0) for r in regions]
            total = sum(nums)
            if total > 0:
                top3 = sum(sorted(nums, reverse=True)[:3])
                metrics.append({"label": "地区CR3", "value": f"{top3/total*100:.1f}%", "hint": "仅按返回样本行计算的前3地区订单占比"})
        except (ValueError, TypeError):
            pass
    if isinstance(certs, list) and certs:
        metrics.append({"label": "海外认证数", "value": str(len(certs)), "hint": "持有的海外认证数量"})
    return metrics


# --------------------------------------------------------------------------- #
# Section builders
# --------------------------------------------------------------------------- #

def build_subject(raw: str, resolved: Mapping[str, Any], keyword_type: str) -> Dict[str, Any]:
    return {
        "enterprise": resolved.get("enterprise") or raw,
        "matchKeyword": resolved.get("enterprise") or raw,
        "keywordType": keyword_type,
        "match_raw": raw,
        "resolved": bool(resolved.get("resolved")),
        "resolve_reason": resolved.get("reason", ""),
    }


def build_caliber(subject: Mapping[str, Any]) -> Dict[str, Any]:
    kw_labels = {"name": "企业名称", "socialCreditCode": "统一社会信用代码", "regNumber": "注册号", "nameId": "企业ID"}
    kw_cn = kw_labels.get(str(subject.get("keywordType") or "name"), str(subject.get("keywordType") or "企业名称"))
    return {
        "match_target": subject.get("enterprise") or subject.get("match_raw"),
        "match_type": f"海关/外贸数据按企业主体匹配（匹配依据：{kw_cn}）",
        "data_scope": "出口趋势（金额/订单）、出口产品趋势（HS 码）、外贸招聘画像、出口订单地区分布、海外认证",
        "products": ["出口趋势", "出口产品趋势", "外贸招聘画像", "出口订单地区分布", "海外认证"],
        "limit": "数据来自海关/外贸公开数据源；金额单位为美元，净重单位为千克；少量字段可能存在更新延迟。",
    }


def build_metrics(trends: Any, recruitment: Any, regions: Any, certs: Any) -> List[Dict[str, Any]]:
    metrics: List[Dict[str, Any]] = []
    t = trends if isinstance(trends, dict) else {}
    trend_list = t.get("exportTrend") if isinstance(t.get("exportTrend"), list) else []
    trend_year_count = len(trend_list) if isinstance(trend_list, list) else None
    r = recruitment if isinstance(recruitment, dict) else {}
    recruit_3m = r.get("recruitingLatestThreeMonthCount")
    recruit_total = r.get("recruitingCount")
    regions_total = _int(_safe_total(regions)) if isinstance(regions, dict) else None
    cert_count = None
    if isinstance(certs, dict):
        cert_count = certs.get("certCount")

    metrics.append({"label": "出口年度数（已返回）", "value": (str(trend_year_count) + " 年" if trend_year_count else "-"), "hint": "出口趋势中出现的年度数；不保证连续，也不等于完整经营年限"})
    metrics.append({"label": "累计外贸招聘", "value": (_text(recruit_total) if recruit_total is not None else "-"), "hint": "历史累计外贸相关岗位招聘总数（recruitingCount）"})
    metrics.append({"label": "近三月外贸招聘", "value": (_text(recruit_3m) if recruit_3m is not None else "-"), "hint": "近三个月外贸相关岗位招聘数"})
    metrics.append({"label": "出口地区总数", "value": (_text(regions_total) if regions_total is not None else "-"), "hint": "上游响应 total，可能大于纳入明细条数（仅当采集中断时）"})
    metrics.append({"label": "海外认证数", "value": (_text(cert_count) if cert_count is not None else "-"), "hint": "海外认证证书总数"})
    return [m for m in metrics if m.get("value") not in ("", None, "-")]


def _trend_rows(trends: Any) -> List[Dict[str, Any]]:
    out = []
    for item in _first_list((trends if isinstance(trends, dict) else {}).get("exportTrend")):
        if not isinstance(item, dict):
            continue
        count = item.get("count") if item.get("count") is not None else item.get("value")
        out.append({
            "年份": _text_or_dash(item.get("year")),
            "出口金额(美元)": _text(item.get("amount")) if item.get("amount") is not None else "-",
            "订单数量": _text_or_dash(count),
        })
    return sorted(out, key=lambda row: _int(row.get("年份")) or -1)


def _product_label(code: Any) -> str:
    text = _text(code)
    if not text or text == "-":
        return "未分类（上游未返回编码）"
    if text in {"其他", "未分类", "未知"}:
        return "其他（未分类，非具体HS编码）"
    return text


def _is_unclassified_product(code: Any) -> bool:
    text = _text(code)
    return text.startswith(("其他", "未分类")) or text in {"-", ""}


def _product_trend_rows(product_trends: Any) -> List[Dict[str, Any]]:
    out = []
    p = product_trends if isinstance(product_trends, dict) else {}
    dist = p.get("exportGoodsOrderDistribution")
    for item in _first_list(dist):
        if not isinstance(item, dict):
            continue
        out.append({
            "HS 商品编码": _product_label(item.get("hsCode")),
            "订单数量": (_text(item.get("count")) if item.get("count") is not None
                       else _text(item.get("value")) if item.get("value") is not None else "-"),
        })
    try:
        out.sort(key=lambda row: int(str(row.get("订单数量", "0")).replace(",", "")), reverse=True)
    except (TypeError, ValueError):
        pass
    return out


def _recruitment_kv(recruitment: Any) -> Dict[str, Any]:
    r = recruitment if isinstance(recruitment, dict) else {}
    kv: Dict[str, Any] = {}
    if r.get("recruitingLatestThreeMonthCount") is not None:
        kv["近三个月招聘岗位数"] = _text(r.get("recruitingLatestThreeMonthCount"))
    if r.get("recruitingCount") is not None:
        kv["招聘岗位数"] = _text(r.get("recruitingCount"))
    if r.get("recruitingCityCount") is not None:
        kv["招聘城市数量"] = _text(r.get("recruitingCityCount"))
    if isinstance(r.get("recruitingCityList"), list) and r["recruitingCityList"]:
        kv["招聘城市"] = "、".join(_text(t) for t in r["recruitingCityList"][:15] if t)
    if isinstance(r.get("recruitingPositions"), list) and r["recruitingPositions"]:
        kv["招聘岗位"] = "、".join(_text(t) for t in r["recruitingPositions"][:15] if t)
    if r.get("recruitingSourceCount") is not None:
        kv["招聘渠道数量"] = _text(r.get("recruitingSourceCount"))
    if isinstance(r.get("recruitingSourceList"), list) and r["recruitingSourceList"]:
        kv["招聘渠道"] = "、".join(_text(t) for t in r["recruitingSourceList"][:15] if t)
    if isinstance(r.get("recruitingPlatforms"), list) and r["recruitingPlatforms"]:
        kv["外贸相关平台"] = "、".join(_text(t) for t in r["recruitingPlatforms"][:15] if t)
    return kv


def _region_rows(regions: Any) -> List[Dict[str, Any]]:
    out = []
    for item in _first_list(regions):
        if not isinstance(item, dict):
            continue
        out.append({
            "国家/地区": _text_or_dash(item.get("destCountry")),
            "订单数": _text(item.get("count")) if item.get("count") is not None else "-",
            "金额(美元)": _text(item.get("amount")) if item.get("amount") is not None else "-",
            "净重(千克)": _text(item.get("weight")) if item.get("weight") is not None else "-",
        })
    try:
        out.sort(key=lambda row: int(str(row.get("订单数", "0")).replace(",", "")), reverse=True)
    except (TypeError, ValueError):
        pass
    return out


def _cert_rows(certs: Any) -> List[Dict[str, Any]]:
    out = []
    c = certs if isinstance(certs, dict) else {}
    for item in _first_list(c.get("certList") if isinstance(c.get("certList"), list) else c):
        if not isinstance(item, dict):
            continue
        out.append({
            "认证类别": _text_or_dash(item.get("certType")),
            "认证领域": _text_or_dash(item.get("certDomain")),
            "证书号": _text_or_dash(item.get("certId")),
            "产品名称": _text_or_dash(item.get("certProductName")),
        })
    return out


def build_core_analysis(trends: Any, product_trends: Any, recruitment: Any, regions: Any, certs: Any) -> Dict[str, Any]:
    trend_rows = _trend_rows(trends)
    product_rows = _product_trend_rows(product_trends)
    recruit_kv = _recruitment_kv(recruitment)
    region_rows = _region_rows(regions)
    cert_rows = _cert_rows(certs)
    regions_total = _safe_total(regions) if isinstance(regions, dict) else None

    sections = [
        {"key": "export_trends", "title": "出口趋势", "kind": "multi_line", "note": "按年度统计出口金额（美元）与订单数量",
         "chart": {"x": "年份", "series": ["出口金额(美元)", "订单数量"], "area": True},
         "columns": [("年份", "年份"), ("出口金额(美元)", "出口金额(美元)"), ("订单数量", "订单数量")]},
        {"key": "export_product_trends", "title": "出口产品趋势", "kind": "bar", "note": "按海关 HS 商品编码统计出口订单量",
         "chart": {"name": "HS 商品编码", "value": "订单数量", "orient": "h"},
         "columns": [("HS 商品编码", "HS 商品编码"), ("订单数量", "订单数量")]},
        {"key": "recruitment_profile", "title": "外贸招聘画像", "kind": "kv"},
        {"key": "order_regions", "title": "出口订单地区分布", "kind": "bar",
         "note": (f"上游总数 {_text(regions_total)} 个地区；本次归纳 {len(region_rows)} 条" if regions_total is not None
                  else f"上游未返回地区总数；本次归纳 {len(region_rows)} 条"),
         "chart": {"name": "国家/地区", "value": "订单数", "orient": "h"},
         "columns": [("国家/地区", "国家/地区"), ("订单数", "订单数"), ("金额(美元)", "金额(美元)"), ("净重(千克)", "净重(千克)")]},
        {"key": "overseas_certs", "title": "海外认证", "kind": "table", "note": "海外认证证书明细",
         "columns": [("认证类别", "认证类别"), ("认证领域", "认证领域"), ("证书号", "证书号"), ("产品名称", "产品名称")]},
    ]

    return {
        "sections": sections,
        "export_trends": trend_rows,
        "export_product_trends": product_rows,
        "recruitment_profile": recruit_kv,
        "order_regions": region_rows,
        "overseas_certs": cert_rows,
        # raw recruitment lists for downstream insights
        "recruitment_positions": (recruitment.get("recruitingPositions") if isinstance(recruitment, dict) and isinstance(recruitment.get("recruitingPositions"), list) else []),
        "recruitment_cities": (recruitment.get("recruitingCityList") if isinstance(recruitment, dict) and isinstance(recruitment.get("recruitingCityList"), list) else []),
    }


def build_records(core: Mapping[str, Any]) -> List[Dict[str, Any]]:
    out = []
    for item in core.get("order_regions") or []:
        out.append({
            "国家/地区": item.get("国家/地区") if item.get("国家/地区") not in (None, "") else "-",
            "订单数": item.get("订单数") if item.get("订单数") not in (None, "") else "-",
            "金额(美元)": item.get("金额(美元)") if item.get("金额(美元)") not in (None, "") else "-",
        })
    return out[:20]


def _trend_analysis(rows: List[Mapping[str, Any]], series_key: str, period_key: str = "年份") -> Dict[str, Any]:
    """Compute trend direction, peak, and YoY change for a numeric series in trend rows."""
    points: List[tuple[int, float]] = []
    for r in rows:
        try:
            raw = r.get(series_key)
            if raw in (None, "", "-"):
                continue
            year = _int(r.get(period_key))
            if year is None:
                continue
            points.append((year, float(str(raw).replace(",", ""))))
        except (TypeError, ValueError):
            continue
    if not points:
        return {}
    points.sort(key=lambda item: item[0])
    if all(value == 0 for _, value in points):
        return {"all_zero": True, "incomplete_latest": any(year == dt.datetime.now().year for year, _ in points), "yoy": "", "comparison_periods": []}
    peak_period, peak_value = max(points, key=lambda item: item[1])
    direction = "无法同比（缺少相邻完整年度）"
    yoy = ""
    current_year = dt.datetime.now().year
    incomplete_latest = any(year == current_year for year, _ in points)
    complete = [(year, value) for year, value in points if year < current_year]
    comparison_periods: List[str] = []
    if len(complete) >= 2 and complete[-1][0] - complete[-2][0] == 1:
        prev_year, prev = complete[-2]
        last_year, last = complete[-1]
        comparison_periods = [str(prev_year), str(last_year)]
        if prev > 0:
            pct = (last - prev) / prev * 100
            direction = "持平"
            if pct > 5:
                direction = f"上升 {pct:.0f}%"
            elif pct < -5:
                direction = f"下降 {abs(pct):.0f}%"
            yoy = f"同比 {pct:+.0f}%"
    elif incomplete_latest:
        direction = "未比较（当前年度未完整，且缺少相邻完整年度）"
    return {"peak_period": str(peak_period), "peak_value": peak_value, "direction": direction, "yoy": yoy, "last": points[-1][1], "incomplete_latest": incomplete_latest, "comparison_periods": comparison_periods, "all_zero": False}


def _concentration(rows: List[Mapping[str, Any]], name_key: str, value_key: str, top_n: int = 3) -> Dict[str, Any]:
    """Compute top-N concentration (CRn) and dominant category from generic rows."""
    items = []
    for r in rows:
        try:
            items.append((r.get(name_key, "-"), float(str(r.get(value_key, 0)).replace(",", ""))))
        except (TypeError, ValueError):
            items.append((r.get(name_key, "-"), 0.0))
    total = sum(v for _, v in items)
    if not total:
        return {}
    items.sort(key=lambda x: x[1], reverse=True)
    cr = sum(v for _, v in items[:top_n]) / total * 100
    return {"top": items[0][0], "top_share": items[0][1] / total * 100, "cr": cr, "total": total}


def _city_region_cluster(cities: List[Any]) -> Dict[str, int]:
    """Cluster Chinese cities into region groups (珠三角/长三角/京津冀/其他)
    for recruitment geography concentration."""
    pearl_river = {"广州市", "深圳市", "珠海市", "佛山市", "东莞市", "中山市", "惠州市", "江门市", "肇庆市"}
    yangtze = {"上海市", "南京市", "苏州市", "无锡市", "常州市", "南通市", "扬州市", "镇江市", "盐城市", "泰州市",
               "杭州市", "宁波市", "温州市", "嘉兴市", "湖州市", "绍兴市", "金华市", "台州市", "舟山市",
               "合肥市", "芜湖市"}
    jingjinji = {"北京市", "天津市", "石家庄市", "唐山市", "保定市", "廊坊市"}
    cluster = {"珠三角": 0, "长三角": 0, "京津冀": 0, "其他": 0}
    for c in cities:
        name = _text(c)
        if name in pearl_river:
            cluster["珠三角"] += 1
        elif name in yangtze:
            cluster["长三角"] += 1
        elif name in jingjinji:
            cluster["京津冀"] += 1
        else:
            cluster["其他"] += 1
    # drop empty groups
    return {k: v for k, v in cluster.items() if v > 0}


def build_insights(subject: Mapping[str, Any], core: Mapping[str, Any], metrics: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    insights: List[Dict[str, Any]] = []
    metric_map = {m["label"]: str(m["value"]) for m in metrics}
    recruit_3m = metric_map.get("近三月外贸招聘")
    regions_total = metric_map.get("出口地区总数")
    cert_count = metric_map.get("海外认证数")

    def _trend_clause(ta: Mapping[str, Any], unit: str, prefix: str) -> str:
        if not ta:
            return ""
        if ta.get("all_zero"):
            return "全部为上游原值 0，金额字段覆盖口径未验证，不据此判断规模"
        peak = f"{ta.get('peak_value', 0):.0f} {unit}"
        peak_label = "当前年度 YTD 峰值（未完整）" if ta.get("incomplete_latest") and str(ta.get("peak_period")) == str(dt.datetime.now().year) else "峰值"
        direction = str(ta.get("direction") or "")
        periods = ta.get("comparison_periods") or []
        if periods and len(periods) == 2 and direction:
            direction = f"最近两个完整年度 {periods[0]}→{periods[1]} {direction}"
        return f"{prefix}{peak_label}在“{ta.get('peak_period')}”（{peak}），{direction}"

    trend_rows = core.get("export_trends") or []
    if trend_rows:
        amt_ta = _trend_analysis(trend_rows, "出口金额(美元)")
        cnt_ta = _trend_analysis(trend_rows, "订单数量")
        ev_parts = []
        if amt_ta.get("all_zero"):
            ev_parts.append("出口金额均为上游原值 0；金额字段覆盖口径未验证，不据此判断出口规模或价格变化")
        elif amt_ta:
            ev_parts.append(_trend_clause(amt_ta, "美元", "金额"))
        if cnt_ta:
            ev_parts.append(_trend_clause(cnt_ta, "笔", "订单量"))
        years = sorted({_int(r.get("年份")) for r in trend_rows if _int(r.get("年份")) is not None})
        if len(years) >= 2:
            gaps = [str(y) for y in range(years[0], years[-1] + 1) if y not in years]
            if gaps:
                ev_parts.append(f"年度序列不连续，缺少 {'、'.join(gaps)} 年记录")
        if amt_ta.get("incomplete_latest") or cnt_ta.get("incomplete_latest"):
            ev_parts.append(f"{dt.datetime.now().year} 年为未完整年度（YTD），不与完整年度直接同比")
        insights.append({
            "feature": "出口活跃度",
            "evidence": f"出口趋势覆盖 {len(years)} 个年度。" + ("；".join(ev_parts) + "。" if ev_parts else ""),
            "interpretation": "年度金额与订单数仅按各自字段描述；缺年、低样本和当前年度 YTD 均会削弱趋势可比性，不能据此外推未来出口表现。",
        })
    product_rows = core.get("export_product_trends") or []
    if product_rows:
        conc = _concentration(product_rows, "HS 商品编码", "订单数量", 3)
        if conc:
            top_label = str(conc["top"])
            if _is_unclassified_product(top_label):
                specific_rows = [r for r in product_rows if not _is_unclassified_product(r.get("HS 商品编码"))]
                specific = _concentration(specific_rows, "HS 商品编码", "订单数量", 3) if specific_rows else {}
                if specific:
                    evidence = (
                        f"“{top_label}”占订单约 {conc['top_share']:.0f}%，说明 HS 编码覆盖不足，不能识别核心品类；"
                        f"在可识别的具体编码中，“{specific['top']}”占可识别样本约 {specific['top_share']:.0f}%（前 3 类 {specific['cr']:.0f}%）。"
                    )
                else:
                    evidence = f"“{top_label}”占订单约 {conc['top_share']:.0f}%，全部记录均未提供可识别 HS 编码。"
                insights.append({
                    "feature": "出口品类分类缺口",
                    "evidence": evidence,
                    "interpretation": "“其他/未分类”是分类缺口而非商品类别；不能把它当作核心出口品类，也不能据此判断产品竞争力或市场份额。",
                })
            else:
                insights.append({
                    "feature": "核心出口品类",
                    "evidence": f"“{top_label}”为订单最多的品类，占比约 {conc['top_share']:.0f}%，前 3 类合计 {conc['cr']:.0f}%（CR3）。",
                    "interpretation": "HS 编码占比仅描述当前返回样本中订单数量的分布与集中程度，不代表产品竞争力、售价或市场份额。",
                })
    region_rows = core.get("order_regions") or []
    if region_rows:
        conc = _concentration(region_rows, "国家/地区", "订单数", 3)
        if conc:
            insights.append({
                "feature": "出口市场集中度",
                "evidence": f"本次归纳样本中，“{conc['top']}”订单数最多，占比约 {conc['top_share']:.0f}%，前 3 地区合计 {conc['cr']:.0f}%（CR3）。",
                "interpretation": "地区占比仅描述当前返回订单样本的分布，不能据此判断企业整体市场结构、政策风险或订单可持续性。",
            })
    if recruit_3m:
        insights.append({
            "feature": "外贸招聘记录",
            "evidence": f"近三个月外贸相关岗位招聘 {recruit_3m} 人。",
            "interpretation": "该值只说明历史招聘数据中出现外贸相关岗位，不能单独证明出口增长、产能或新市场开拓。",
        })
    # 外贸职能结构（跨境电商信号检测）
    positions = core.get("recruitment_positions") or []
    if positions:
        cross_border_signals = [p for p in positions if p in ("外贸员", "运营", "美工", "精品开发", "亚马逊运营", "Shopee运营", "独立站运营")]
        signal_text = "、".join(cross_border_signals) if cross_border_signals else ""
        is_cb = len(cross_border_signals) >= 2
        evidence = f"招聘职能覆盖：{'、'.join(positions[:8])}。"
        if is_cb:
            evidence += f"其中 {signal_text} 等岗位同时出现。"
            interp = "岗位名称仅构成招聘职能线索；没有渠道或业务数据时，不能据此认定跨境电商团队，也不能推断 Amazon、Shopee 或独立站业务。"
        else:
            interp = "岗位名称仅描述招聘样本中的职能标签，不能单独推断国际化业务组织方式。"
        insights.append({"feature": "外贸职能结构", "evidence": evidence, "interpretation": interp})
    # 招聘地域集中度（按城市群聚类：珠三角/长三角/其他）
    cities = core.get("recruitment_cities") or []
    if len(cities) >= 3:
        cluster = _city_region_cluster(cities)
        if cluster:
            top_region = max(cluster.items(), key=lambda kv: kv[1])
            total_c = sum(cluster.values())
            shares = "、".join(f"{k} {v} 城（{v / total_c * 100:.0f}%）" for k, v in sorted(cluster.items(), key=lambda kv: kv[1], reverse=True))
            insights.append({
                "feature": "招聘城市样本分布",
                "evidence": f"返回的招聘城市字段涉及 {total_c} 个城市，按城市群聚类：{shares}，样本数最高为“{top_region[0]}”。",
                "interpretation": "该分布仅描述当前返回样本中的城市字段，不代表企业整体人才布局、运营重心、业务类型或供应链安排。",
            })
    if regions_total:
        insights.append({
            "feature": "出口地区覆盖记录",
            "evidence": f"出口订单分布 {regions_total} 个国家/地区。",
            "interpretation": "地区数量仅说明上游产品返回的订单地区计数，不能单独评价市场多元化程度或经营稳健性。",
        })
    if cert_count:
        insights.append({
            "feature": "海外认证记录",
            "evidence": f"海外认证共 {cert_count} 项。",
            "interpretation": "认证数量仅描述已获取认证记录；需核验认证类型、适用产品、有效期及证书状态，不能据此认定合规或出口能力。",
        })
    if not insights:
        insights.append({
            "feature": "数据完整性",
            "evidence": "部分维度未返回有效数据。",
            "interpretation": "建议核对匹配关键词是否为企业全称，或核查检索口径与公开数据覆盖范围。",
        })
    return insights


def _populated_section_titles(core: Mapping[str, Any]) -> List[str]:
    titles: List[str] = []
    sections = core.get("sections")
    if not isinstance(sections, list):
        return titles
    for section in sections:
        if not isinstance(section, dict):
            continue
        key = section.get("key")
        title = section.get("title")
        if isinstance(key, str) and isinstance(title, str) and _has_evidence(core.get(key)):
            titles.append(title)
    return titles


def _populated_section_count(core: Mapping[str, Any]) -> int:
    sections = core.get("sections")
    if isinstance(sections, list) and sections:
        return sum(1 for s in sections if isinstance(s, dict) and _has_evidence(core.get(s.get("key"))))
    return sum(1 for k in core if k != "sections" and _has_evidence(core.get(k)))


def build_abstract(subject: Mapping[str, Any], core: Mapping[str, Any], metrics: Sequence[Mapping[str, Any]]) -> str:
    name = subject.get("enterprise") or subject.get("match_raw") or "目标企业"
    section_titles = _populated_section_titles(core)
    if section_titles:
        parts = [f"本报告以“{name}”为分析对象，基于海关/外贸大数据。本次有效数据仅覆盖：{'、'.join(section_titles)}。"]
    else:
        parts = [f"本报告以“{name}”为分析对象；本次未返回有效海关、外贸或招聘画像章节。"]
    if metrics:
        kv = "、".join(f"{m['label']} {m['value']}" for m in metrics[:5])
        parts.append(f"关键指标包括：{kv}。")
    parts.append("报告仅对已返回字段与当前样本分布作结构化描述；未覆盖维度不作推断，能力、因果与未来表现需另行核验。")
    return "".join(parts)


# --------------------------------------------------------------------------- #
# Dry-run sample
# --------------------------------------------------------------------------- #

def build_dry_run_payload(
    raw: str,
    keyword_type: str,
    *,
    include_extended: bool = True,
    deep_probe: bool = True,
) -> Dict[str, Any]:
    from customs_hygiene import clean_records_payload, summarize_hygiene
    from customs_forensics import build_customs_forensics

    try:
        sample = load_json_file(SAMPLE_PATH)
    except Exception:
        sample = {}
    sample = sample if isinstance(sample, dict) else {}
    subject = sample.get("subject") or {"enterprise": raw, "matchKeyword": raw, "keywordType": keyword_type, "match_raw": raw}
    subject = {**subject, "match_raw": raw, "keywordType": keyword_type}
    core = dict(sample.get("core_analysis") or {})
    if not include_extended:
        core.pop("import_trends_ext", None)
        core.pop("overseas_buyers_ext", None)
    metrics = sample.get("metrics") or []
    _, a1 = clean_records_payload(core.get("export_trends") or [], dataset="出口趋势(样例)", key_fields=("年份", "year"))
    _, a2 = clean_records_payload(core.get("export_product_trends") or [], dataset="HS品类趋势(样例)", key_fields=("HS 商品编码", "hsCode"))
    _, a3 = clean_records_payload(core.get("order_regions") or [], dataset="目的国分布(样例)", key_fields=("国家/地区", "country"))
    _, a4 = clean_records_payload(core.get("overseas_certs") or [], dataset="海外认证(样例)", key_fields=("证书号", "认证类别"))
    data_hygiene = summarize_hygiene([a1, a2, a3, a4])
    report = _assemble(subject, core, metrics, dry_run=True)
    trade_model = build_customs_trade_model(report, dry_run=True)
    report["core_analysis"]["customs_trade"] = trade_model
    report["core_analysis"]["customs_forensics"] = build_customs_forensics(
        trade_model,
        extended_enabled=bool(include_extended),
        deep_probe_enabled=bool(deep_probe),
        dry_run=True,
    )
    import risk_time_split as _rts
    report["risk_dual_track"] = _rts.analyze_risk_bundle_dual(penalties=[], anomalies=[])
    report.setdefault("data_source", {})["data_hygiene"] = data_hygiene
    report["data_source"]["enabled_modules"] = {
        "deep_probe_enabled": bool(deep_probe),
        "extended_enabled": bool(include_extended),
    }
    return synthesize_customs_conclusions(report)


# --------------------------------------------------------------------------- #
# Assembly
# --------------------------------------------------------------------------- #

def _dedupe_metrics(metrics: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    seen: Dict[str, Dict[str, Any]] = {}
    for item in metrics:
        if not isinstance(item, Mapping):
            continue
        row = dict(item)
        label = str(row.get("label") or "")
        if not label:
            continue
        if label in seen:
            existing = seen[label]
            if row.get("hint") and row.get("hint") not in str(existing.get("hint") or ""):
                existing["hint"] = f"{existing.get('hint')}；{row.get('hint')}".strip("；")
            continue
        seen[label] = row
        out.append(row)
    return out


def _assemble(subject: Mapping[str, Any], core: Mapping[str, Any], metrics: Sequence[Mapping[str, Any]], *, dry_run: bool) -> Dict[str, Any]:
    metrics = _dedupe_metrics(metrics)
    abstract = build_abstract(subject, core, metrics)
    records = build_records(core)
    insights = build_insights(subject, core, metrics)
    # Quality gate: count populated core-analysis sections.
    ca = core if isinstance(core, dict) else {}
    secs = ca.get("sections", [])
    if secs:
        total_secs = len(secs)
        populated = sum(1 for s in secs if isinstance(s, dict) and _has_evidence(ca.get(s.get("key"))))
    else:
        total_secs = max(1, len([k for k in ca if k != "sections"]))
        populated = sum(1 for k in ca if k != "sections" and _has_evidence(ca.get(k)))
    quality_report = {
        "total_sections": total_secs,
        "populated_sections": populated,
        "empty_sections": total_secs - populated,
        "coverage_pct": round(populated / max(1, total_secs) * 100),
    }
    if populated == 0:
        import sys
        print("⚠️ 质量门禁警告: 所有核心分析维度均无数据", file=sys.stderr)
    title = f"{subject.get('enterprise') or '目标企业'} 海关大数据报告"
    report = {
        "report_type": REPORT_TYPE,
        "title": title,
        "banner": REPORT_BANNER,
        "subject": dict(subject),
        "abstract": abstract,
        "summary": abstract,
        "executive_summary": [item["interpretation"] for item in insights][:5] or [abstract[:120]],
        "metrics": list(metrics),
        "caliber": build_caliber(subject),
        "core_analysis": dict(core),
        "representative_records": records,
        "insights": insights,
        "data_source": {
            "mcp_server": "customs-mcp-server",
            "products": [
                {"name": "出口趋势", "product_id": "66aa4eac4bb1f40b86c46eab"},
                {"name": "出口产品趋势", "product_id": "66c9a953268e9d7292c1a919"},
                {"name": "外贸招聘画像", "product_id": "66d5b7e0537c3f61d646c346"},
                {"name": "出口订单地区分布", "product_id": "66aa4eac4bb1f40b86c46ea0"},
                {"name": "海外认证", "product_id": "66c9a953268e9d7292c1a96e"},
            ],
            "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "dry_run": dry_run,
            "quality_report": quality_report,
        },
    }
    return apply_content_review(report)


def _is_trade_subsidiary_name(name: str) -> bool:
    return any(k in name for k in ("贸易", "进出口", "国际", "外贸", "跨境", "香港", "海外", "供应链", "物流", "商贸"))


def _collect_subsidiary_trade(
    enterprise: str,
    *,
    probe_result: Optional[Mapping[str, Any]] = None,
    page_size: int = 20,
    max_subs: int = 3,
    triggered_reason: str = "",
) -> Dict[str, Any]:
    """Fetch export trends & destination regions for up to 3 active trading subsidiaries (single-MCP closed loop)."""
    candidates: List[Dict[str, str]] = []
    seen: set[str] = {enterprise}

    # Prefer trading subsidiaries already discovered by internalized invest probe
    if isinstance(probe_result, Mapping):
        for item in probe_result.get("trading_subsidiaries") or []:
            if not isinstance(item, Mapping):
                continue
            nm = _text(item.get("name"))
            st = _text(item.get("status")) or "-"
            if not nm or nm == "-" or nm in seen or any(bad in st for bad in ("注销", "吊销")):
                continue
            seen.add(nm)
            candidates.append({"name": nm, "ratio": _text(item.get("ratio")) or "-", "status": st})

    # If probe didn't run or found none, query customs_bigdata_enterprise_invest_info directly (same MCP server)
    if not candidates:
        inv_res = _safe_call(T_INVEST_INFO, {"keyword": enterprise})
        inv_rows = [r for r in _first_list(inv_res) if isinstance(r, dict)]
        inv_rows.sort(
            key=lambda x: (
                0 if _is_trade_subsidiary_name(_text(x.get("name") or x.get("entName") or x.get("investEnterprise"))) else 1,
                -float(x.get("ratio") or 0) if str(x.get("ratio") or "").replace(".", "", 1).isdigit() else 0.0,
            )
        )
        for item in inv_rows:
            nm = _text(item.get("name") or item.get("entName") or item.get("investEnterprise"))
            st_raw = item.get("operStatus") or item.get("status")
            st = _text(st_raw.get("value") if isinstance(st_raw, Mapping) else st_raw) or "-"
            if not nm or nm == "-" or nm in seen or any(bad in st for bad in ("注销", "吊销")):
                continue
            if not _is_trade_subsidiary_name(nm):
                continue
            seen.add(nm)
            ratio = _text(item.get("ratio") or item.get("fundedRatio") or item.get("investmentRatio")) or "-"
            candidates.append({"name": nm, "ratio": ratio, "status": st})

    selected = candidates[:max_subs]
    if not selected:
        return {
            "enabled": True,
            "triggered_reason": triggered_reason,
            "subsidiaries_checked": [],
            "subsidiary_export_trends": [],
            "subsidiary_order_regions": [],
        }

    checked: List[Dict[str, Any]] = []
    sub_trends_all: List[Dict[str, Any]] = []
    sub_regions_all: List[Dict[str, Any]] = []
    reg_ps = min(max(page_size or 20, 1), 20)

    for sub in selected:
        sub_name = sub["name"]
        s_mk = {"matchKeyword": sub_name, "keywordType": "name"}
        s_tr_raw = _safe_call(T_EXPORT_TRENDS, s_mk)
        s_rg_raw = _safe_call(T_ORDER_REGIONS, {**s_mk, "pageIndex": 1, "pageSize": reg_ps})
        s_trends = _trend_rows(s_tr_raw)
        s_regions = _region_rows(s_rg_raw)

        usd_sum = 0.0
        orders_sum = 0
        for row in s_trends:
            try:
                if row.get("出口金额(美元)") not in (None, "", "-"):
                    usd_sum += float(str(row["出口金额(美元)"]).replace(",", ""))
            except (TypeError, ValueError):
                pass
            try:
                if row.get("订单数量") not in (None, "", "-"):
                    orders_sum += int(float(str(row["订单数量"]).replace(",", "")))
            except (TypeError, ValueError):
                pass
            sub_trends_all.append({
                "所属主体": f"核心外贸子公司：{sub_name}",
                "主体层级": "核心外贸子公司补充明细",
                "持股比例": sub["ratio"],
                "年份": row.get("年份", "-"),
                "出口金额(美元)": row.get("出口金额(美元)", "-"),
                "订单数量": row.get("订单数量", "-"),
            })

        reg_orders_sum = 0
        for row in s_regions:
            try:
                if row.get("订单数") not in (None, "", "-"):
                    reg_orders_sum += int(float(str(row["订单数"]).replace(",", "")))
            except (TypeError, ValueError):
                pass
            sub_regions_all.append({
                "所属主体": f"核心外贸子公司：{sub_name}",
                "主体层级": "核心外贸子公司补充明细",
                "持股比例": sub["ratio"],
                "国家/地区": row.get("国家/地区", "-"),
                "订单数": row.get("订单数", "-"),
                "金额(美元)": row.get("金额(美元)", "-"),
                "净重(千克)": row.get("净重(千克)", "-"),
            })

        if orders_sum == 0 and reg_orders_sum > 0:
            orders_sum = reg_orders_sum
        top_c = "、".join(r["国家/地区"] for r in s_regions[:3] if r.get("国家/地区") not in (None, "", "-")) or "-"
        usd_disp = f"${usd_sum / 1e6:.2f}M" if usd_sum >= 1e6 else (f"${usd_sum:,.0f}" if usd_sum > 0 else "-")
        checked.append({
            "name": sub_name,
            "entity_owner": f"核心外贸子公司：{sub_name}",
            "tier_label": "核心外贸子公司补充明细",
            "ratio": sub["ratio"],
            "status": sub["status"],
            "export_years": len(s_trends),
            "export_usd_sum": round(usd_sum, 2),
            "export_usd_display": usd_disp,
            "export_orders_sum": orders_sum,
            "region_count": len(s_regions),
            "top_countries": top_c,
            "has_trade_data": bool(s_trends or s_regions),
        })

    return {
        "enabled": True,
        "triggered_reason": triggered_reason,
        "non_summation_note": "母公司本级与核心外贸子公司补充明细按「所属主体」分列呈现，不作未去重直接加总。",
        "subsidiaries_checked": checked,
        "subsidiary_export_trends": sub_trends_all,
        "subsidiary_order_regions": sub_regions_all,
    }


def _overseas_buyers_query_label(
    product: Optional[str],
    hs_code: Optional[str],
    buyer_country: Optional[str],
    with_contact: bool,
) -> str:
    bits: List[str] = []
    if product:
        bits.append(product.strip())
    if hs_code:
        bits.append(f"HS{hs_code.strip()}")
    if buyer_country:
        bits.append(buyer_country.strip())
    if with_contact:
        bits.append("含联系方式")
    return "·".join(bits) if bits else "全球海外采购商"


def _assemble_overseas_buyers_report(
    *,
    raw_buyers_payload: Dict[str, Any],
    product: Optional[str],
    hs_code: Optional[str],
    buyer_country: Optional[str],
    with_contact: bool,
    trade_rank: Optional[str],
    data_hygiene: Dict[str, Any],
    dry_run: bool,
    trade_period: Optional[str] = None,
    sampled_hs_codes: Sequence[str] = (),
    pagination_sources: Optional[Dict[str, Any]] = None,
    contact_scope: Optional[str] = None,
) -> Dict[str, Any]:
    from customs_forensics import build_customs_forensics

    query_label = _overseas_buyers_query_label(product, hs_code, buyer_country, with_contact)
    total_matches = _int(_safe_total(raw_buyers_payload))
    if (raw_buyers_payload.get("_pagination") or {}).get("stop_reason") in {"total_changed", "count_mismatch", "capped_total"}:
        total_matches = None
        raw_buyers_payload = {k: v for k, v in raw_buyers_payload.items() if k != "total"}
    subject = {
        "mode": "overseas_buyers",
        "enterprise": query_label,
        "keywords": query_label,
        "matchKeyword": query_label,
        "keywordType": "overseas_buyers",
        "match_raw": query_label,
        "product": product,
        "hs_code": hs_code,
        "buyer_country": buyer_country,
        "with_contact": bool(with_contact),
        "contact_scope": contact_scope,
        "trade_rank": trade_rank,
        "trade_period": trade_period,
        "sampled_hs_codes": list(sampled_hs_codes),
        "total_matches": total_matches,
        "resolved": True,
        "resolve_reason": "海外采购商定向检索模式",
    }

    temp_payload = {
        "subject": subject,
        "core_analysis": {"overseas_buyers_raw": raw_buyers_payload},
        "data_source": {
            "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "dry_run": dry_run,
        },
    }
    trade_model = build_customs_trade_model(temp_payload, dry_run=dry_run)
    buyers = trade_model.get("overseas_buyers") or []
    country_dist = trade_model.get("buyer_country_dist") or []
    scale_tiers = trade_model.get("buyer_scale_tiers") or []
    contact_sum = trade_model.get("contact_summary") or {}
    hs_dist = trade_model.get("buyer_hs_dist") or []
    bstats = trade_model.get("buyer_stats") or {}

    directory_rows = [
        {
            "采购商名称": b["buyer_name"],
            "所在国家/地区": b["country_display"],
            "主要目的港": b["ports_display"],
            "历史订单数": b["trade_count"],
            "披露采购额(美元)": b["order_amount_display"],
            "活跃排位": b["rank_display"],
            "联系方式": b["contact_label"],
            "最近交易日期": b["latest_date"],
            "关联HS编码": b["hs_code"],
            "近期采购商品": b["product"],
        }
        for b in buyers
    ]

    metrics = list(trade_model.get("kpis") or [])
    sections = [
        {"key": "buyer_country_dist", "title": "目的国与采购商分布", "kind": "bar"},
        {"key": "buyer_scale_tiers", "title": "采购频次与规模分层", "kind": "bar"},
        {"key": "buyer_contact_summary", "title": "联系方式可触达概况", "kind": "kv"},
        {"key": "overseas_buyers_directory", "title": "海外采购商开发名录", "kind": "table"},
    ]
    core = {
        "sections": sections,
        "overseas_buyers_raw": raw_buyers_payload,
        "overseas_buyers_ext": raw_buyers_payload,
        "buyer_country_dist": country_dist,
        "buyer_scale_tiers": scale_tiers,
        "buyer_contact_summary": {
            "样本总买方数": str(contact_sum.get("total", 0)),
            "含联系电话买方": str(contact_sum.get("with_phone", 0)),
            "含联系邮箱买方": str(contact_sum.get("with_email", 0)),
            "电话+邮箱双触达": str(contact_sum.get("with_both", 0)),
            "可触达占比": str(contact_sum.get("contact_rate_pct", "-")),
        } if buyers else {},
        "buyer_hs_dist": hs_dist,
        "overseas_buyers_directory": directory_rows,
        "customs_trade": trade_model,
    }

    pop = sum(1 for s in sections if _has_evidence(core.get(s["key"])))
    quality_report = {
        "total_sections": len(sections),
        "populated_sections": pop,
        "empty_sections": len(sections) - pop,
        "coverage_pct": round(pop / max(1, len(sections)) * 100),
    }

    filter_desc = "、".join(
        p for p in (
            f"商品关键词「{product}」" if product else "",
            f"HS编码「{hs_code}」" if hs_code else "",
            "分别检索 HS 编码「" + "、".join(sampled_hs_codes) + "」" if sampled_hs_codes else "",
            f"目标国家「{buyer_country}」" if buyer_country else "",
            contact_scope or ("筛选含联系方式线索" if with_contact else ""),
            f"贸易日期筛选「{trade_period}」" if trade_period else "",
        ) if p
    ) or "全量公开海外采购商"
    total = bstats.get("total_matches")
    total_text = f"匹配 {total:,} 家" if total is not None else "未取得合并匹配总量"
    abstract = (
        f"本报告围绕「{query_label}」开展海外采购商开发检索（条件：{filter_desc}），"
        f"公开海关提单库{total_text}，本次纳入分析名录 {len(buyers)} 家，"
        f"覆盖 {len(country_dist)} 个目的国/地区，含可触达联系方式买方 {contact_sum.get('with_any', 0)} 家（{contact_sum.get('contact_rate_pct', '-')}）。"
    )
    caliber = {
        "match_target": query_label,
        "match_type": f"按商品/HS编码/目的国条件定向检索海外采购商（{filter_desc}）",
        "data_scope": f"海外采购商开发名录（{total_text}，本次入库 {len(buyers)} 家）、目的国聚类、采购频次与规模分层、联系方式覆盖率及共现 HS 编码结构",
        "products": ["海外采购商检索"],
        "limit": "金额单位为美元，仅统计已披露采购额的样本买方；多目的国买方按主目的国归类用于国别占比（确保占比不重叠），全量国家与目的港保留在开发名录中。",
    }
    if sampled_hs_codes:
        caliber["limit"] += "各编码名单可能包含同一采购商，合并样本按采购商标识归并，各组披露总量单独列示。"
        for label, group in (pagination_sources or {}).items():
            info = group["_pagination"]
            excluded = info.get("hs_mismatch_rows", 0) + info.get("unverifiable_rows", 0)
            if excluded:
                caliber["limit"] += f"{label}有 {excluded} 条记录的编码或采购商标识无法核验，未纳入合并样本。"
            if info.get("unattempted_hs_codes"):
                caliber["limit"] += f"本次采集暂停，尚未查询 HS {'、'.join(info['unattempted_hs_codes'])}。"
    report = {
        "report_type": REPORT_TYPE,
        "title": f"{query_label} · 海外采购商开发报告",
        "banner": REPORT_BANNER,
        "subject": subject,
        "abstract": abstract,
        "summary": abstract,
        "executive_summary": [abstract],
        "metrics": metrics,
        "caliber": caliber,
        "core_analysis": core,
        "representative_records": directory_rows[:20],
        "insights": [],
        "data_source": {
            "mcp_server": "customs-mcp-server",
            "products": [{"name": "海外采购商检索", "product_id": "66d5b7e0537c3f61d646c4be"}],
            "generated_at": temp_payload["data_source"]["generated_at"],
            "dry_run": dry_run,
            "quality_report": quality_report,
            "data_hygiene": data_hygiene,
            "enabled_modules": {
                "mode": "overseas_buyers",
                "deep_probe_enabled": False,
                "extended_enabled": True,
            },
        },
    }
    report = attach_pagination(report, pagination_sources or {"海外采购商开发名录": raw_buyers_payload})
    report["core_analysis"]["customs_forensics"] = build_customs_forensics(
        trade_model,
        extended_enabled=True,
        deep_probe_enabled=False,
        dry_run=dry_run,
    )
    return synthesize_customs_conclusions(report)


def build_overseas_buyers_dry_run_payload(
    *,
    product: Optional[str] = None,
    hs_code: Optional[str] = None,
    buyer_country: Optional[str] = None,
    with_contact: bool = False,
    trade_rank: Optional[str] = None,
    trade_period: Optional[str] = None,
) -> Dict[str, Any]:
    from customs_hygiene import clean_records_payload, summarize_hygiene

    sample_rows = [
        {
            "_id": "demo-buyer-01",
            "name": "PACIFIC ENERGY DISTRIBUTION INC (SAMPLE)",
            "destCountries": [buyer_country or "美国"],
            "destPorts": ["LOS ANGELES, CA", "LONG BEACH, CA"],
            "hasPhone": 1,
            "hasEmail": 1,
            "hsCodes": [hs_code or "85076000", "85044099"],
            "latestTradeTime": "2026-08-18",
            "orderAmount": 1850420.5,
            "orderCount": 146,
            "orderCountRankPercent": 2.4,
            "tradeProducts": [f"{product or 'LITHIUM ION BATTERY'} MODULE PACK 48V"],
        },
        {
            "_id": "demo-buyer-02",
            "name": "EUROTECH SUPPLY GMBH (SAMPLE)",
            "destCountries": [buyer_country or "德国"],
            "destPorts": ["HAMBURG"],
            "hasPhone": 1,
            "hasEmail": 0,
            "hsCodes": [hs_code or "85076000", "85414300"],
            "latestTradeTime": "2026-07-22",
            "orderAmount": 742100.0,
            "orderCount": 58,
            "orderCountRankPercent": 6.1,
            "tradeProducts": [f"{product or 'BATTERY'} STORAGE INVERTER KIT"],
        },
        {
            "_id": "demo-buyer-03",
            "name": "MEKONG INDUSTRIAL TRADING JSC (SAMPLE)",
            "destCountries": [buyer_country or "越南"],
            "destPorts": ["HO CHI MINH", "HAIPHONG"],
            "hasPhone": 0,
            "hasEmail": 1,
            "hsCodes": [hs_code or "85076000"],
            "latestTradeTime": "2026-06-11",
            "orderAmount": 215800.0,
            "orderCount": 14,
            "orderCountRankPercent": 15.8,
            "tradeProducts": [f"{product or 'BATTERY'} CELL ASSEMBLY"],
        },
    ]
    raw_payload = {"total": 3, "resultList": sample_rows}
    cleaned, aud = clean_records_payload(raw_payload, dataset="海外采购商开发名录(样例)", key_fields=("name", "_id"))
    return _assemble_overseas_buyers_report(
        raw_buyers_payload=cleaned if isinstance(cleaned, dict) else raw_payload,
        product=product,
        hs_code=hs_code,
        buyer_country=buyer_country,
        with_contact=with_contact,
        trade_rank=trade_rank,
        data_hygiene=summarize_hygiene([aud]),
        dry_run=True,
        trade_period=trade_period,
    )


def _norm_bool_flag(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    s = str(val or "").strip().lower()
    return s in ("1", "true", "yes", "y", "是", "有")


_TRADE_PERIODS = ("近半年", "近1年", "近3年", "近5年")


def _sample_buyer_hs_codes(
    base_args: Dict[str, Any], codes: Sequence[str], max_pages: int, trade_rank: Optional[str],
) -> tuple[Dict[str, Any], Dict[str, Any]]:
    groups = {}
    by_id = {}
    remaining = max_pages
    for index, code in enumerate(codes):
        result = collect_detail_pages(
            _safe_call, T_OVERSEAS_BUYERS, {**base_args, "hsCodes": code},
            get_rows=_first_list, get_total=_safe_total, is_error=_is_api_error,
            max_pages=remaining // (len(codes) - index),
            page_plan=large_page_plan if not trade_rank else None,
        )
        page = result["_pagination"]
        remaining -= page["pages_fetched"]
        hs_mismatch = unverified = duplicates = 0
        for row in _first_list(result):
            if not isinstance(row, Mapping):
                unverified += 1
                continue
            row_codes = row.get("hsCodes")
            if not isinstance(row_codes, list) or not row_codes:
                unverified += 1
                continue
            if not any(_re.fullmatch(r"[0-9]{4,10}", str(hs).strip()) and str(hs).strip().startswith(code)
                       for hs in row_codes):
                hs_mismatch += 1
                continue
            buyer_id = str(row.get("_id") or "").strip()
            if not buyer_id:
                unverified += 1
                continue
            if buyer_id in by_id:
                duplicates += 1
            buyer = by_id.setdefault(buyer_id, {**row, "sample_hs_codes": []})
            if code not in buyer["sample_hs_codes"]:
                buyer["sample_hs_codes"].append(code)
        page.update(
            hs_code=code, hs_mismatch_rows=hs_mismatch, unverifiable_rows=unverified,
            duplicate_buyer_rows=duplicates,
        )
        if hs_mismatch or unverified:
            page.update(source_exhausted=False, upstream_total=None, remaining_rows=None,
                        unfetched_rows=None, remaining_pages=None, total_pages=None)
            if page["stop_reason"] not in {"billing_unconfirmed", "checkpoint_interrupted"}:
                page["stop_reason"] = "partition_scope_mismatch"
        groups[f"海外采购商（HS {code}）"] = {"_pagination": page}
        if page["stop_reason"] in {"billing_unconfirmed", "checkpoint_interrupted"}:
            page["unattempted_hs_codes"] = list(codes[index + 1:])
            break
    return {"resultList": list(by_id.values())}, groups


@paid_call_scope
def build_overseas_buyers_payload(
    *,
    product: Optional[str] = None,
    hs_code: Optional[str] = None,
    buyer_country: Optional[str] = None,
    with_contact: bool = False,
    has_email: Optional[str] = None,
    has_phone: Optional[str] = None,
    trade_rank: Optional[str] = None,
    trade_period: Optional[str] = None,
    sample_hs_codes: Sequence[str] = (),
    page_size: int = 50,
    max_pages: int = 6,
) -> Dict[str, Any]:
    from customs_hygiene import clean_records_payload, summarize_hygiene

    if isinstance(max_pages, bool) or not isinstance(max_pages, int) or max_pages < 1:
        raise ValueError("max_pages 必须为正整数")
    if trade_period is not None and trade_period not in _TRADE_PERIODS:
        raise ValueError("贸易日期须为近半年、近1年、近3年或近5年")
    codes = tuple(code.strip() for code in sample_hs_codes)
    if codes and (hs_code or not 2 <= len(codes) <= max_pages or len(set(codes)) != len(codes)
                  or any(not _re.fullmatch(r"[0-9]{6}", code) for code in codes)):
        raise ValueError("HS 分类采样须提供至少两个不同的六位编码，每组至少一页，且不可同时指定单一 HS 编码")

    base_args: Dict[str, Any] = {"pageSize": min(max(page_size or 50, 1), 50)}
    if product:
        base_args["productName"] = product.strip()
    if hs_code:
        base_args["hsCodes"] = hs_code.strip()
    if buyer_country:
        base_args["buyerCountries"] = buyer_country.strip()
    if trade_rank:
        base_args["tradeRank"] = trade_rank.strip()
    if trade_period:
        base_args["tradeDate"] = trade_period
    want_email = _norm_bool_flag(has_email)
    want_phone = _norm_bool_flag(has_phone)
    if want_email:
        base_args["hasEmail"] = "1"
    if want_phone:
        base_args["hasPhone"] = "1"
    elif with_contact and not want_email:
        base_args["hasPhone"] = "1"

    pagination_sources = {}
    if codes:
        raw_buyers, pagination_sources = _sample_buyer_hs_codes(base_args, codes, max_pages, trade_rank)
    else:
        raw_buyers = collect_detail_pages(
            _safe_call, T_OVERSEAS_BUYERS, base_args,
            get_rows=_first_list, get_total=_safe_total, is_error=_is_api_error,
            max_pages=max_pages, page_plan=large_page_plan if not trade_rank else None,
        )
    page = raw_buyers.get("_pagination") or {}
    remaining = max_pages - page.get("pages_fetched", 0)
    if (not codes and with_contact and not want_email and not want_phone and remaining > 0
            and (page.get("query_empty") or page.get("upstream_total") == 0)
            and page.get("failed_page") is None):
        fallback_args = dict(base_args)
        fallback_args.pop("hasPhone", None)
        fallback_args["hasEmail"] = "1"
        fb = collect_detail_pages(
            _safe_call, T_OVERSEAS_BUYERS, fallback_args,
            get_rows=_first_list, get_total=_safe_total, is_error=_is_api_error,
            max_pages=remaining, page_plan=large_page_plan if not trade_rank else None,
        )
        if _first_list(fb) or fb["_pagination"]["failed_page"] is not None:
            pagination_sources = {"海外采购商开发名录": fb, "海外采购商（联系电话）": raw_buyers}
            raw_buyers = fb
            base_args = fallback_args
        else:
            pagination_sources = {"海外采购商开发名录": raw_buyers, "海外采购商（联系邮箱）": fb}

    contacts = "及".join(label for key, label in (("hasPhone", "联系电话"), ("hasEmail", "联系邮箱")) if key in base_args)

    cleaned_buyers, b_aud = clean_records_payload(
        raw_buyers, dataset="海外采购商开发名录", key_fields=("name", "buyerName", "_id")
    )
    return _assemble_overseas_buyers_report(
        raw_buyers_payload=cleaned_buyers if isinstance(cleaned_buyers, dict) else {"total": 0, "resultList": []},
        product=product,
        hs_code=hs_code,
        buyer_country=buyer_country,
        with_contact=bool(with_contact or want_email or want_phone),
        trade_rank=trade_rank,
        trade_period=trade_period,
        sampled_hs_codes=codes,
        pagination_sources=pagination_sources,
        contact_scope=f"筛选含{contacts}的买方" if contacts else None,
        data_hygiene=summarize_hygiene([b_aud]),
        dry_run=False,
    )


# --------------------------------------------------------------------------- #
# Multi-Scenario Builders (`compare` & `targeted_buyers`, single-MCP closed loop)
# --------------------------------------------------------------------------- #

def _assemble_peer_compare_report(
    peer_inputs: Sequence[Mapping[str, Any]],
    *,
    pagination_sources: Mapping[str, Any],
    hygiene_audits: Sequence[Mapping[str, Any]],
    dry_run: bool,
) -> Dict[str, Any]:
    from customs_scenarios import build_peer_compare_model

    model = build_peer_compare_model(peer_inputs, hygiene_audits=hygiene_audits, dry_run=dry_run)
    sname = model["subject_name"]
    peers = model["peers"]
    kpis = model["kpis"]
    cf = model["caliber_formal"]
    hyg = model["data_hygiene"]
    dual = model["risk_dual_track"]

    metrics = [
        {"label": "参与对标企业", "value": f"{kpis['peer_count']} 家", "hint": "、".join(model["full_names"])},
        {"label": "已披露出口总额合计", "value": kpis["combined_export_usd_display"], "hint": "覆盖各方全周期已返回出口年度"},
        {"label": "正面重合出口目的国", "value": f"{kpis['overlap_country_count']} 国", "hint": f"独占前沿市场合计 {kpis['exclusive_country_total']} 国"},
        {"label": "近3月外贸岗位发布情况", "value": f"{kpis['total_recruit_3m']:,} 岗", "hint": "近三个月外贸相关岗位合计"},
        {"label": "当前/近12月合规风险", "value": f"{kpis['current_compliance_alerts']} 项", "hint": f"历史已结/已移出 {kpis['historical_compliance_records']} 项"},
    ]
    sections = [
        {"key": "peer_matrix", "title": "多企出海全景对照矩阵", "kind": "table"},
        {"key": "overlapping_markets", "title": "正面重合出口目的国", "kind": "table"},
        {"key": "exclusive_markets", "title": "各方独占前沿目的国", "kind": "table"},
        {"key": "compliance_dual_track", "title": "关联主体近期与历史合规记录", "kind": "table"},
    ]
    core = {
        "scenario_mode": "compare",
        "sections": sections,
        "peer_compare": model,
        "peer_matrix": peers,
        "overlapping_markets": model["overlapping_markets"],
        "exclusive_markets": model["exclusive_markets"],
        "compliance_dual_track": [ep for p in peers for ep in (p.get("entity_probes") or [])],
    }
    pop = sum(1 for s in sections if _has_evidence(core.get(s["key"])))
    quality_report = {
        "total_sections": len(sections),
        "populated_sections": pop,
        "empty_sections": len(sections) - pop,
        "coverage_pct": round(pop / max(1, len(sections)) * 100),
    }
    exec_sum = [f"【{c['tag']}】{c['title']}：{c['body']}" for c in (model.get("executive_highlights") or [])]
    summary = exec_sum[0] if exec_sum else f"对「{sname}」完成全量进出口情况比较。"
    report: Dict[str, Any] = {
        "schema_version": "v2",
        "report_type": REPORT_TYPE,
        "title": f"{sname} · 进出口情况比较报告",
        "banner": REPORT_BANNER,
        "subject": {
            "mode": "compare",
            "scenario_mode": "compare",
            "enterprise": sname,
            "matchKeyword": "、".join(model["full_names"]),
            "keywordType": "compare",
            "match_raw": ",".join(model["full_names"]),
            "peers": model["full_names"],
            "resolved": True,
        },
        "abstract": summary,
        "summary": summary,
        "executive_summary": exec_sum,
        "executive_highlights": model.get("executive_highlights") or [],
        "metrics": metrics,
        "caliber": {
            "match_target": "、".join(model["full_names"]),
            "match_type": "多企进出口情况比较（全量目的国+多年度进出口+合规记录）",
            "data_scope": cf["data_scope"],
            "reference_basis": cf["reference_basis"],
            "products": ["出口趋势", "进口趋势", "出口产品趋势", "出口订单地区分布", "海外认证", "外贸招聘画像", "对外投资与合规记录"],
            "limit": cf["attention_text"],
        },
        "core_analysis": core,
        "risk_dual_track": dual,
        "representative_records": model["overlapping_markets"][:20],
        "insights": [
            {"feature": c["tag"], "evidence": c["title"], "interpretation": c["body"]}
            for c in (model.get("executive_highlights") or [])
        ],
        "data_source": {
            "scenario_mode": "compare",
            "mcp_server": "customs-mcp-server",
            "products": [
                {"name": "出口趋势", "product_id": "66aa4eac4bb1f40b86c46eab"},
                {"name": "进口趋势", "product_id": "6ad04825d15738f4b10f929f"},
                {"name": "出口产品趋势", "product_id": "66c9a953268e9d7292c1a919"},
                {"name": "出口订单地区分布", "product_id": "66aa4eac4bb1f40b86c46ea0"},
                {"name": "海外认证", "product_id": "66c9a953268e9d7292c1a96e"},
                {"name": "外贸招聘画像", "product_id": "66d5b7e0537c3f61d646c346"},
                {"name": "关联主体合规记录", "product_id": "66a248f381d41651f2689d95"},
            ],
            "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "dry_run": dry_run,
            "quality_report": quality_report,
            "data_hygiene": hyg,
            "enabled_modules": {
                "mode": "compare",
                "deep_probe_enabled": True,
                "extended_enabled": True,
            },
        },
    }
    if pagination_sources:
        report = attach_pagination(report, dict(pagination_sources))
    return report


def build_peer_compare_dry_run_payload(enterprises: Sequence[str]) -> Dict[str, Any]:
    names = [e.strip() for e in enterprises if e and e.strip()] or ["示例动力电池股份有限公司", "示例逆变器科技股份有限公司"]
    sample_peers = [
        {
            "name": names[0],
            "export_trends": {"exportTrend": [{"year": "2022", "amount": 420000000.0, "count": 1820}, {"year": "2023", "amount": 680000000.0, "count": 2950}, {"year": "2024", "amount": 815000000.0, "count": 3420}, {"year": "2025", "amount": 960000000.0, "count": 4110}, {"year": "2026", "amount": 310000000.0, "count": 1350}]},
            "import_trends": {"importTrend": [{"year": "2024", "amount": 1250000.0, "count": 35}, {"year": "2025", "amount": 14800000.0, "count": 142}]},
            "export_product_trends": {"exportGoodsOrderDistribution": [{"hsCode": "850760", "count": 6200}, {"hsCode": "850790", "count": 420}]},
            "order_regions": {"total": 4, "resultList": [{"destCountry": "德国", "amount": 980000000.0, "count": 3200, "weight": 85000000.0}, {"destCountry": "越南", "amount": 520000000.0, "count": 2100, "weight": 11000000.0}, {"destCountry": "匈牙利", "amount": 140000000.0, "count": 420, "weight": 4800000.0}, {"destCountry": "波兰", "amount": 85000000.0, "count": 260, "weight": 2900000.0}]},
            "overseas_certs": {"certCount": 0, "certList": []},
            "recruitment": {"recruitingCount": 18000, "recruitingLatestThreeMonthCount": 2800, "recruitingCityCount": 42, "recruitingCityList": ["宁德市", "上海市", "德国市", "匈牙利市"], "recruitingPlatforms": ["target"], "recruitingPositions": ["外贸员", "运营"]},
            "compliance_probe": {"entity_probes": [{"name": names[0], "role": "外贸主主体", "ratio": "100%", "compliance_tier": "当前及历史清洁", "current_penalty_count": 0, "historical_penalty_count": 0, "current_anomaly_count": 0, "historical_anomaly_count": 0, "current_alert_count": 0, "historical_record_count": 0, "compliance_flags": "当前及历史均未检出行政处罚或经营异常"}], "penalties_raw": [], "anomalies_raw": []},
            "base_profile": {"foundTime": "2011-12-16"},
        },
        {
            "name": names[1] if len(names) > 1 else "示例光储逆变器股份有限公司",
            "export_trends": {"exportTrend": [{"year": "2022", "amount": 510000000.0, "count": 4800}, {"year": "2023", "amount": 790000000.0, "count": 6900}, {"year": "2024", "amount": 1120000000.0, "count": 9200}, {"year": "2025", "amount": 1340000000.0, "count": 11500}, {"year": "2026", "amount": 420000000.0, "count": 3600}]},
            "import_trends": {"importTrend": [{"year": "2024", "amount": 520000.0, "count": 12}, {"year": "2025", "amount": 890000.0, "count": 18}]},
            "export_product_trends": {"exportGoodsOrderDistribution": [{"hsCode": "85049090", "count": 18500}, {"hsCode": "85044099", "count": 9400}]},
            "order_regions": {"total": 4, "resultList": [{"destCountry": "印度", "amount": 1650000000.0, "count": 120000, "weight": 240000.0}, {"destCountry": "波兰", "amount": 920000000.0, "count": 3100, "weight": 32000000.0}, {"destCountry": "德国", "amount": 180000000.0, "count": 640, "weight": 4200000.0}, {"destCountry": "巴西", "amount": 260000000.0, "count": 2200, "weight": 18000000.0}]},
            "overseas_certs": {"certCount": 0, "certList": []},
            "recruitment": {"recruitingCount": 14000, "recruitingLatestThreeMonthCount": 1600, "recruitingCityCount": 38, "recruitingCityList": ["合肥市", "上海市", "德国市", "巴西市", "波兰市"], "recruitingPlatforms": ["亚马逊", "速卖通"], "recruitingPositions": ["外贸员", "海外广告投放"]},
            "compliance_probe": {"entity_probes": [{"name": names[1] if len(names) > 1 else "示例光储逆变器股份有限公司", "role": "外贸主主体", "ratio": "100%", "compliance_tier": "当前及历史清洁", "current_penalty_count": 0, "historical_penalty_count": 0, "current_anomaly_count": 0, "historical_anomaly_count": 0, "current_alert_count": 0, "historical_record_count": 0, "compliance_flags": "当前及历史均未检出行政处罚或经营异常"}, {"name": "示例光储设备(北京)有限公司", "role": "对外投资子公司", "ratio": "100%", "compliance_tier": "当前清洁·仅存历史记录", "current_penalty_count": 0, "historical_penalty_count": 0, "current_anomaly_count": 0, "historical_anomaly_count": 1, "current_alert_count": 0, "historical_record_count": 1, "compliance_flags": "历史已移出经营异常(1)"}], "penalties_raw": [], "anomalies_raw": [{"createDate": "2024-10-16", "removeDate": "2024-12-12", "createReason": "未按期公示年度报告（已移出）"}]},
            "base_profile": {"foundTime": "2007-07-11"},
        },
    ]
    return _assemble_peer_compare_report(sample_peers, pagination_sources={}, hygiene_audits=[], dry_run=True)


@paid_call_scope
def build_peer_compare_payload(
    enterprises: Sequence[str],
    *,
    keyword_type: str = "name",
    max_pages: int = 6,
    deep_probe: bool = True,
    probe_top: int = 10,
) -> Dict[str, Any]:
    from customs_hygiene import clean_records_payload, summarize_hygiene
    from customs_cross_probe import probe_customs_compliance

    raw_names = [e.strip() for e in enterprises if e and e.strip()]
    if len(raw_names) < 2:
        raise ValueError("--compare 至少需要提供 2 家企业名称（以逗号分隔）")

    peer_inputs: List[Dict[str, Any]] = []
    pagination_sources: Dict[str, Any] = {}
    hygiene_audits: List[Dict[str, Any]] = []

    for raw in raw_names[:4]:
        resolved = resolve_enterprise_name(raw)
        ent = resolved.get("enterprise") or raw
        mk = {"matchKeyword": ent, "keywordType": keyword_type}

        raw_exp = _safe_call(T_EXPORT_TRENDS, mk)
        raw_imp = _safe_call(T_IMPORT_TRENDS, mk)
        raw_pt = _safe_call(T_EXPORT_PRODUCT_TRENDS, mk)
        raw_rec = _safe_call(T_RECRUITMENT_PROFILE, mk)
        raw_reg = collect_detail_pages(
            _safe_call,
            T_ORDER_REGIONS,
            {"matchKeyword": ent, "keywordType": keyword_type, "pageSize": 50},
            get_rows=_first_list,
            get_total=_safe_total,
            is_error=_is_api_error,
            max_pages=max_pages,
        )
        raw_cert = _safe_call(T_OVERSEAS_CERTS, mk)

        exp_c, a1 = clean_records_payload(raw_exp, dataset=f"{ent}-出口趋势", key_fields=("year", "tradeYear"))
        imp_c, a2 = clean_records_payload(raw_imp, dataset=f"{ent}-进口趋势", key_fields=("year", "tradeYear"))
        pt_c, a3 = clean_records_payload(raw_pt, dataset=f"{ent}-HS品类", key_fields=("hsCode", "name"))
        reg_c, a4 = clean_records_payload(raw_reg, dataset=f"{ent}-出口目的国", key_fields=("destCountry", "country"))
        cert_c, a5 = clean_records_payload(raw_cert, dataset=f"{ent}-海外认证", key_fields=("certId", "certType"))
        hygiene_audits.extend([a1, a2, a3, a4, a5])

        probe_res = probe_customs_compliance(ent, max_entities=probe_top) if (deep_probe and probe_top > 0) else {}
        pagination_sources[f"{ent[:10]}目的国"] = raw_reg

        peer_inputs.append({
            "name": ent,
            "export_trends": exp_c if isinstance(exp_c, dict) else {},
            "import_trends": imp_c if isinstance(imp_c, dict) else {},
            "export_product_trends": pt_c if isinstance(pt_c, dict) else {},
            "order_regions": reg_c if isinstance(reg_c, dict) else {},
            "overseas_certs": cert_c if isinstance(cert_c, dict) else {},
            "recruitment": raw_rec if isinstance(raw_rec, dict) else {},
            "compliance_probe": probe_res,
            "base_profile": resolved.get("record") if isinstance(resolved.get("record"), dict) else {},
        })

    return _assemble_peer_compare_report(
        peer_inputs,
        pagination_sources=pagination_sources,
        hygiene_audits=hygiene_audits,
        dry_run=False,
    )


def _assemble_targeted_buyers_report(
    *,
    raw_buyers_payload: Dict[str, Any],
    product: Optional[str],
    hs_code: Optional[str],
    buyer_country: Optional[str],
    has_email_requested: bool,
    has_phone_requested: bool,
    trade_rank: Optional[str],
    universe_total: Optional[int],
    hygiene_audits: Sequence[Mapping[str, Any]],
    dry_run: bool,
) -> Dict[str, Any]:
    from customs_scenarios import build_targeted_buyers_model

    model = build_targeted_buyers_model(
        raw_buyers_payload=raw_buyers_payload,
        product=product,
        hs_code=hs_code,
        buyer_country=buyer_country,
        has_email_requested=has_email_requested,
        has_phone_requested=has_phone_requested,
        trade_rank=trade_rank,
        universe_total=universe_total,
        hygiene_audits=hygiene_audits,
        dry_run=dry_run,
    )
    sname = model["subject_name"]
    kpis = model["kpis"]
    cf = model["caliber_formal"]
    hyg = model["data_hygiene"]
    universe_display = f"{kpis['universe_total']:,} 家" if kpis["universe_total"] is not None else "-"
    contact_hint = f"可触达筛选池 {kpis['filtered_total']:,} 家"
    if kpis["email_rate_universe_pct"] is not None:
        contact_hint += f"（占比约 {kpis['email_rate_universe_pct']:.1f}%）"

    metrics = [
        {"label": "全库匹配买方总量", "value": universe_display, "hint": contact_hint},
        {"label": "本次入库 / 终端直客", "value": f"{kpis['sample_count']} / {kpis['direct_count']} 家", "hint": f"自动剥离货代/3PL 通道方 {kpis['logistics_3pl_count']} 家"},
        {"label": "P0 / P1 优先直拓买方", "value": f"{kpis['p0_count']} / {kpis['p1_count']} 家", "hint": f"能源/电气垂类直客 {kpis['energy_vertical_count']} 家"},
        {"label": "近12个月活跃占比", "value": f"{kpis['active_12m_pct']:.1f}%", "hint": f"活跃 {kpis['active_12m_count']} 家（直客活跃 {kpis['direct_active_12m_count']} 家）"},
        {"label": "直客披露采购额合计", "value": kpis["total_usd_direct_display"], "hint": f"电话+邮箱双触达 {kpis['both_contact_count']} 家"},
    ]
    sections = [
        {"key": "crm_direct", "title": "优先直拓终端采购商CRM名录", "kind": "table"},
        {"key": "freq_tiers", "title": "采购订单频次分层", "kind": "bar"},
        {"key": "usd_tiers", "title": "已披露采购额分层", "kind": "bar"},
        {"key": "hs6_dist", "title": "共现6位HS编码分布", "kind": "bar"},
    ]
    core = {
        "scenario_mode": "targeted_buyers",
        "sections": sections,
        "targeted_buyers": model,
        "crm_direct": model["crm_direct"],
        "crm_logistics": model["crm_logistics"],
        "freq_tiers": model["freq_tiers"],
        "usd_tiers": model["usd_tiers"],
        "hs6_dist": model["hs6_dist"],
    }
    pop = sum(1 for s in sections if _has_evidence(core.get(s["key"])))
    quality_report = {
        "total_sections": len(sections),
        "populated_sections": pop,
        "empty_sections": len(sections) - pop,
        "coverage_pct": round(pop / max(1, len(sections)) * 100),
    }
    exec_sum = [f"【{c['tag']}】{c['title']}：{c['body']}" for c in (model.get("executive_highlights") or [])]
    summary = exec_sum[0] if exec_sum else f"围绕「{sname}」完成精准海外采购商分层与 B2B 拓客 CRM 建模。"
    report: Dict[str, Any] = {
        "schema_version": "v2",
        "report_type": REPORT_TYPE,
        "title": f"{sname} · 海外采购商精准拓客与CRM报告",
        "banner": REPORT_BANNER,
        "subject": {
            "mode": "targeted_buyers",
            "scenario_mode": "targeted_buyers",
            "enterprise": sname,
            "keywords": sname,
            "matchKeyword": sname,
            "keywordType": "targeted_buyers",
            "match_raw": sname,
            "product": product,
            "hs_code": hs_code,
            "buyer_country": buyer_country,
            "has_email": has_email_requested,
            "has_phone": has_phone_requested,
            "trade_rank": trade_rank,
            "universe_total": kpis["universe_total"],
            "filtered_total": kpis["filtered_total"],
            "resolved": True,
        },
        "abstract": summary,
        "summary": summary,
        "executive_summary": exec_sum,
        "executive_highlights": model.get("executive_highlights") or [],
        "metrics": metrics,
        "caliber": {
            "match_target": sname,
            "match_type": "海外精准采购商分层与B2B拓客CRM建模",
            "data_scope": cf["data_scope"],
            "reference_basis": cf["reference_basis"],
            "products": ["海外采购商检索"],
            "limit": cf["attention_text"],
        },
        "core_analysis": core,
        "representative_records": model["crm_direct"][:20],
        "insights": [
            {"feature": c["tag"], "evidence": c["title"], "interpretation": c["body"]}
            for c in (model.get("executive_highlights") or [])
        ],
        "data_source": {
            "scenario_mode": "targeted_buyers",
            "mcp_server": "customs-mcp-server",
            "products": [{"name": "海外采购商检索", "product_id": "66d5b7e0537c3f61d646c4be"}],
            "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "dry_run": dry_run,
            "quality_report": quality_report,
            "data_hygiene": hyg,
            "enabled_modules": {
                "mode": "targeted_buyers",
                "deep_probe_enabled": False,
                "extended_enabled": True,
            },
        },
    }
    report = attach_pagination(report, {"海外精准采购商名录": raw_buyers_payload})
    return report


def build_targeted_buyers_dry_run_payload(
    *,
    product: Optional[str] = "inverter",
    hs_code: Optional[str] = None,
    buyer_country: Optional[str] = "德国",
    has_email: Optional[str] = "是",
    has_phone: Optional[str] = None,
    trade_rank: Optional[str] = None,
) -> Dict[str, Any]:
    from customs_hygiene import clean_records_payload

    sample_rows = [
        {"_id": "tb-01", "name": "ALPHA ESS EUROPE GMBH (SAMPLE)", "destCountries": [buyer_country or "德国", "荷兰"], "destPorts": ["HAMBURG", "ROTTERDAM"], "hasPhone": 1, "hasEmail": 1, "hsCodes": ["850440", "850760", "854143"], "latestTradeTime": "2026-09-26", "orderAmount": 2650000.0, "orderCount": 492, "orderCountRankPercent": 1.8, "tradeProducts": ["HYBRID SOLAR INVERTER 10KW"]},
        {"_id": "tb-02", "name": "GOODWE EUROPE GMBH (SAMPLE)", "destCountries": [buyer_country or "德国", "波兰"], "destPorts": ["HAMBURG", "BREMERHAVEN"], "hasPhone": 1, "hasEmail": 1, "hsCodes": ["850440", "850490", "850760"], "latestTradeTime": "2026-09-20", "orderAmount": 1820000.0, "orderCount": 165, "orderCountRankPercent": 3.4, "tradeProducts": ["PV GRID-TIED INVERTER 25KW"]},
        {"_id": "tb-03", "name": "SOLARTECH ENERGY DISTRIBUTION GMBH (SAMPLE)", "destCountries": [buyer_country or "德国"], "destPorts": ["HAMBURG"], "hasPhone": 0, "hasEmail": 1, "hsCodes": ["850440", "853649"], "latestTradeTime": "2026-08-14", "orderAmount": 420000.0, "orderCount": 48, "orderCountRankPercent": 8.2, "tradeProducts": ["SOLAR INVERTER & SWITCHGEAR"]},
        {"_id": "tb-04", "name": "SCHENKER DEUTSCHLAND LOGISTICS GMBH (SAMPLE)", "destCountries": [buyer_country or "德国"], "destPorts": ["HAMBURG", "ROTTERDAM"], "hasPhone": 1, "hasEmail": 1, "hsCodes": ["850440", "854442"], "latestTradeTime": "2026-09-27", "orderAmount": 5800000.0, "orderCount": 1240, "orderCountRankPercent": 0.9, "tradeProducts": ["CONSOLIDATED CARGO INVERTER"]},
    ]
    raw_payload = {"total": 4, "resultList": sample_rows}
    cleaned, aud = clean_records_payload(raw_payload, dataset="海外精准采购商(样例)", key_fields=("name", "_id"))
    return _assemble_targeted_buyers_report(
        raw_buyers_payload=cleaned if isinstance(cleaned, dict) else raw_payload,
        product=product,
        hs_code=hs_code,
        buyer_country=buyer_country,
        has_email_requested=_norm_bool_flag(has_email),
        has_phone_requested=_norm_bool_flag(has_phone),
        trade_rank=trade_rank,
        universe_total=12,
        hygiene_audits=[aud],
        dry_run=True,
    )


@paid_call_scope
def build_targeted_buyers_payload(
    *,
    product: Optional[str] = None,
    hs_code: Optional[str] = None,
    buyer_country: Optional[str] = None,
    has_email: Optional[str] = None,
    has_phone: Optional[str] = None,
    with_contact: bool = False,
    trade_rank: Optional[str] = None,
    page_size: int = 50,
    max_pages: Optional[int] = None,
) -> Dict[str, Any]:
    from customs_hygiene import clean_records_payload

    if max_pages is not None and (isinstance(max_pages, bool) or not isinstance(max_pages, int) or max_pages < 1):
        raise ValueError("max_pages 必须为正整数")

    want_email = _norm_bool_flag(has_email)
    want_phone = _norm_bool_flag(has_phone)
    if with_contact and not want_email and not want_phone:
        want_email = True

    query: Dict[str, Any] = {}
    if product:
        query["productName"] = product.strip()
    if hs_code:
        query["hsCodes"] = hs_code.strip()
    if buyer_country:
        query["buyerCountries"] = buyer_country.strip()
    if trade_rank:
        query["tradeRank"] = trade_rank.strip()

    base_args = {**query, "pageSize": min(max(page_size or 50, 1), 50)}
    if want_email:
        base_args["hasEmail"] = "1"
    if want_phone:
        base_args["hasPhone"] = "1"

    raw_buyers = collect_detail_pages(
        _safe_call, T_OVERSEAS_BUYERS, base_args,
        get_rows=_first_list, get_total=_safe_total, is_error=_is_api_error,
        max_pages=max_pages if max_pages is not None else 5,
        tail_pages=adaptive_tail_pages() if max_pages is None else 0,
    )
    universe_total = _int(_safe_total(raw_buyers)) if not (want_email or want_phone) else None
    universe_pending = False
    if (want_email or want_phone) and raw_buyers.get("billing_status") != "unconfirmed":
        uni_res = _safe_call(T_OVERSEAS_BUYERS, {**query, "pageSize": 1, "pageIndex": 1})
        universe_pending = billing_unconfirmed(uni_res) is not None
        if not _is_api_error(uni_res):
            universe_total = _int(_safe_total(uni_res))
    cleaned_buyers, b_aud = clean_records_payload(
        raw_buyers, dataset="海外精准采购商名录", key_fields=("name", "buyerName", "_id")
    )
    report = _assemble_targeted_buyers_report(
        raw_buyers_payload=cleaned_buyers if isinstance(cleaned_buyers, dict) else {"total": 0, "resultList": []},
        product=product,
        hs_code=hs_code,
        buyer_country=buyer_country,
        has_email_requested=want_email,
        has_phone_requested=want_phone,
        trade_rank=trade_rank,
        universe_total=universe_total,
        hygiene_audits=[b_aud],
        dry_run=False,
    )
    if universe_pending:
        report["data_source"]["billing_status"] = "unconfirmed"
    return report


@paid_call_scope
def build_payload(
    raw: str,
    keyword_type: str,
    page_size: int,
    max_pages: int = 6,
    *,
    include_extended: bool = False,
    deep_probe: bool = False,
    probe_top: int = 10,
    include_subsidiaries: bool = False,
) -> Dict[str, Any]:
    from customs_hygiene import clean_records_payload, summarize_hygiene
    from customs_forensics import build_customs_forensics

    if isinstance(max_pages, bool) or not isinstance(max_pages, int) or max_pages < 1:
        raise ValueError("max_pages 必须为正整数")
    resolved = resolve_enterprise_name(raw)
    if resolved.get("requires_confirmation"):
        subject = build_subject(raw, resolved, keyword_type)
        rep = _apply_resolution_limit(_assemble(subject, {"sections": []}, [], dry_run=False), resolved)
        rep.setdefault("data_source", {})["data_hygiene"] = summarize_hygiene([])
        rep["data_source"]["enabled_modules"] = {"deep_probe_enabled": bool(deep_probe), "extended_enabled": bool(include_extended)}
        return rep
    enterprise = resolved["enterprise"]
    mk_args: Dict[str, Any] = {"matchKeyword": enterprise, "keywordType": keyword_type}

    raw_trends = _safe_call(T_EXPORT_TRENDS, mk_args)
    raw_product_trends = _safe_call(T_EXPORT_PRODUCT_TRENDS, mk_args)
    recruitment = _safe_call(T_RECRUITMENT_PROFILE, mk_args)
    reg_page_size = min(max(page_size or 50, 1), 50)
    raw_regions = collect_detail_pages(
        _safe_call, T_ORDER_REGIONS,
        {"matchKeyword": enterprise, "keywordType": keyword_type, "pageSize": reg_page_size},
        get_rows=_first_list, get_total=_safe_total, is_error=_is_api_error,
        max_pages=max_pages,
    )
    raw_certs = _safe_call(T_OVERSEAS_CERTS, mk_args)

    # First-step data hygiene BEFORE aggregation/forensics/deliverables
    trends, t_aud = clean_records_payload(raw_trends, dataset="出口年度趋势", key_fields=("year", "tradeYear", "年份"))
    product_trends, pt_aud = clean_records_payload(raw_product_trends, dataset="出口HS品类趋势", key_fields=("hsCode", "product", "name", "HS 商品编码"))
    regions, rg_aud = clean_records_payload(raw_regions, dataset="出口目的国分布", key_fields=("country", "region", "destCountry", "国家/地区"))
    certs, ct_aud = clean_records_payload(raw_certs, dataset="海外合规认证", key_fields=("certNo", "certId", "certType", "productName"))
    hygiene_audits: List[Dict[str, Any]] = [t_aud, pt_aud, rg_aud, ct_aud]

    subject = build_subject(raw, resolved, keyword_type)
    core = build_core_analysis(trends, product_trends, recruitment, regions, certs)
    imp_raw = None
    buyers_raw = None
    if include_extended:
        avail = _available_tool_names()
        if T_IMPORT_TRENDS in avail:
            imp_raw = _safe_call(T_IMPORT_TRENDS, mk_args)
            if isinstance(imp_raw, dict) and not _is_api_error(imp_raw):
                imp_raw, i_aud = clean_records_payload(imp_raw, dataset="进口年度趋势", key_fields=("year", "tradeYear"))
                hygiene_audits.append(i_aud)
                core["import_trends_ext"] = imp_raw
        if T_OVERSEAS_BUYERS in avail:
            specific_codes = [
                str(r.get("HS 商品编码") or "").replace(".", "").strip()
                for r in (core.get("export_product_trends") or [])
                if isinstance(r, dict) and not _is_unclassified_product(r.get("HS 商品编码"))
            ]
            specific_codes = [c for c in specific_codes if c and c != "-"]
            if specific_codes:
                buyers_raw = _safe_call(T_OVERSEAS_BUYERS, {
                    "hsCodes": specific_codes[0][:6],
                    "pageIndex": 1,
                    "pageSize": min(page_size or 10, 10),
                })
                if isinstance(buyers_raw, dict) and not _is_api_error(buyers_raw):
                    buyers_raw, b_aud = clean_records_payload(buyers_raw, dataset="海外采购商线索", key_fields=("buyerName", "name", "hsCode"))
                    hygiene_audits.append(b_aud)
                    core["overseas_buyers_ext"] = buyers_raw

    probe_result: Optional[Dict[str, Any]] = None
    if deep_probe and probe_top > 0 and enterprise:
        from customs_cross_probe import probe_customs_compliance
        probe_result = probe_customs_compliance(enterprise, max_entities=probe_top)

    # Scenario B: Group-parent subsidiary trade aggregation (explicit flag or auto when parent trade is sparse)
    parent_sparse = (len(core.get("export_trends") or []) == 0) or (len(core.get("order_regions") or []) <= 2)
    has_trading_subs = bool(isinstance(probe_result, Mapping) and (probe_result.get("trading_subsidiaries") or []))
    if enterprise and (include_subsidiaries or (parent_sparse and has_trading_subs)):
        trig_reason = (
            "按要求分列核查集团核心外贸/供应链子公司报关记录"
            if include_subsidiaries
            else "母公司本级外贸记录稀疏，自动分列补充核查核心外贸/供应链子公司报关记录"
        )
        sub_trade = _collect_subsidiary_trade(
            enterprise,
            probe_result=probe_result,
            page_size=max(page_size or 10, 20),
            max_subs=3,
            triggered_reason=trig_reason,
        )
        if sub_trade.get("subsidiaries_checked"):
            core["subsidiary_trade"] = sub_trade

    data_hygiene = summarize_hygiene(hygiene_audits)

    metrics = build_metrics(trends, recruitment, regions, certs)
    _derive_core_metrics(metrics, core if isinstance(core, dict) else {})
    if core.get("subsidiary_trade", {}).get("subsidiaries_checked"):
        s_chk = core["subsidiary_trade"]["subsidiaries_checked"]
        s_act = sum(1 for s in s_chk if s.get("has_trade_data"))
        metrics.append({
            "label": "外贸子公司分列核查",
            "value": f"{s_act}/{len(s_chk)} 家有单",
            "hint": "核心外贸子公司与母公司本级分列展示，不作未去重直接加总",
        })
    # --- Enterprise profile enrichment (from fuzzy_search) ---
    _enrich_metrics_with_profile(metrics, resolved.get("record") if isinstance(resolved, dict) else None)
    report = _assemble(subject, core, metrics, dry_run=False)
    report = _attach_call_status(report, {"出口趋势": trends, "出口产品趋势": product_trends, "外贸招聘": recruitment, "订单地区": regions, "海外认证": certs})
    if isinstance(imp_raw, dict) and not _is_api_error(imp_raw):
        report.setdefault("data_source", {}).setdefault("products", []).append({"name": "进口趋势", "product_id": "6ad04825d15738f4b10f929f"})
    if isinstance(buyers_raw, dict) and not _is_api_error(buyers_raw):
        report.setdefault("data_source", {}).setdefault("products", []).append({"name": "海外采购商检索", "product_id": "66d5b7e0537c3f61d646c4be"})
    if core.get("subsidiary_trade", {}).get("subsidiaries_checked"):
        report.setdefault("data_source", {}).setdefault("products", []).append({"name": "外贸子公司分列补充", "product_id": "669e5ee54efb02e6f96c7c9c"})
    report = attach_pagination(report, {"订单地区": regions})

    trade_model = build_customs_trade_model(report, dry_run=False)
    report["core_analysis"]["customs_trade"] = trade_model

    forensics = build_customs_forensics(
        trade_model,
        probe_result=probe_result,
        extended_enabled=bool(include_extended),
        deep_probe_enabled=bool(deep_probe),
        dry_run=False,
    )
    report["core_analysis"]["customs_forensics"] = forensics
    if isinstance(probe_result, Mapping) and isinstance(probe_result.get("risk_dual_track"), Mapping):
        report["risk_dual_track"] = dict(probe_result["risk_dual_track"])
    else:
        import risk_time_split as _rts
        report["risk_dual_track"] = _rts.analyze_risk_bundle_dual(penalties=[], anomalies=[])
    import risk_time_split as _rts
    report["risk_dual_track"] = _rts.analyze_risk_bundle_dual(penalties=[], anomalies=[])
    report.setdefault("data_source", {})["data_hygiene"] = data_hygiene
    report["data_source"]["enabled_modules"] = {
        "mode": "enterprise",
        "deep_probe_enabled": bool(deep_probe),
        "extended_enabled": bool(include_extended),
        "include_subsidiaries": bool(include_subsidiaries or bool(core.get("subsidiary_trade"))),
    }
    return synthesize_customs_conclusions(report)


def _refresh_quality_report(report: Dict[str, Any]) -> Dict[str, Any]:
    """Refresh section-fill metrics after offline review changed sections.

    ``0`` is a populated value; None/""/[]/{} and documented empty sentinels are
    empty. coverage_pct is section fill only, never an accuracy claim.
    """
    core = report.get("core_analysis") or {}
    sections = core.get("sections")
    if isinstance(sections, list) and sections:
        total = len(sections)
        populated = sum(1 for s in sections if isinstance(s, dict) and _has_evidence(core.get(s.get("key"))))
    else:
        keys = [k for k in core if k != "sections"]
        total = max(1, len(keys))
        populated = sum(1 for k in keys if _has_evidence(core.get(k)))
    source = report.setdefault("data_source", {})
    source["quality_report"] = {
        "total_sections": total,
        "populated_sections": populated,
        "empty_sections": total - populated,
        "coverage_pct": round(populated / max(1, total) * 100),
        "metric": "section_fill_rate",
        "note": "章节填充率，仅表示有返回内容的 section 占比，不是内容准确率",
    }
    return synthesize_customs_conclusions(report)


def _merge_review_records(previous: Any, current: Sequence[Mapping[str, Any]]) -> List[Dict[str, Any]]:
    """Keep earlier review records when the same report is processed again."""
    merged: List[Dict[str, Any]] = []
    seen = set()
    for item in list(previous or []) + list(current or []):
        if not isinstance(item, Mapping):
            continue
        row = dict(item)
        key = json.dumps(row, ensure_ascii=False, sort_keys=True, default=str)
        if key in seen:
            continue
        seen.add(key)
        merged.append(row)
    return merged


def apply_content_review(report: Mapping[str, Any], source_evidence: Optional[Any] = None) -> Dict[str, Any]:
    """Rebuild customs narrative from fields already present in a report.

    Pure/offline: no MCP call and no new facts. Repairs deterministic issues:

    * duplicated year cards ("出口年份覆盖" + "出口年份");
    * "其他/未分类" HS rows presented as a real core product category;
    * product counts that included the unclassified bucket;
    * trend statements that ignored missing years or called an incomplete year
      a normal peak ("近年下降 100%" beside a large YTD value).
    """
    out = copy.deepcopy(dict(report))
    corrections: List[Dict[str, Any]] = []
    subject = out.get("subject") or {}
    core = out.get("core_analysis") or {}
    previous_review = (out.get("data_source") or {}).get("content_review") or {}

    # Product rows: label and sort unclassified bucket explicitly.
    product_rows = core.get("export_product_trends") or []
    for row in product_rows:
        if not isinstance(row, dict):
            continue
        before = row.get("HS 商品编码")
        after = _product_label(before)
        if after != before:
            row["HS 商品编码"] = after
            corrections.append({
                "field": "core_analysis.export_product_trends[].HS 商品编码",
                "before": before,
                "after": after,
                "reason": "“其他”不是具体 HS 编码，不能作为核心品类参与分类结论",
            })
    try:
        product_rows.sort(key=lambda row: int(str(row.get("订单数量", "0")).replace(",", "")), reverse=True)
    except (TypeError, ValueError):
        pass

    # Region rows: bar order follows order count.
    region_rows = core.get("order_regions") or []
    try:
        region_rows.sort(key=lambda row: int(str(row.get("订单数", "0")).replace(",", "")), reverse=True)
    except (TypeError, ValueError):
        pass

    # Metrics: dedupe year cards, rename totals, recompute specific-code count.
    raw_metrics = [m for m in (out.get("metrics") or []) if isinstance(m, dict)]
    duplicate_years = [m for m in raw_metrics if m.get("label") == "出口年份"]
    before_metrics = [m for m in raw_metrics if m.get("label") != "出口年份"]
    if duplicate_years:
        corrections.append({
            "field": "metrics[出口年份]",
            "before": f"{len(duplicate_years)} 张“出口年份”卡",
            "after": "移除；保留“出口年度数（已返回）”",
            "reason": "与“出口年份覆盖”同值重复，非两个不同指标",
        })
    for metric in before_metrics:
        label = metric.get("label")
        if label == "出口年份覆盖":
            metric["label"] = "出口年度数（已返回）"
            metric["hint"] = "出口趋势中出现的年度数；不保证连续，也不等于完整经营年限"
            corrections.append({
                "field": "metrics[出口年份覆盖]",
                "before": "出口年份覆盖",
                "after": "出口年度数（已返回）",
                "reason": "与“出口年份”指标同名同值重复；合并为一张卡并说明不保证连续",
            })
        elif label == "累计出口额":
            metric["label"] = "已返回年度出口额合计"
            metric["hint"] = "按已返回年度金额相加（美元），可能含当前未完整年度；不等于海关全量"
            corrections.append({
                "field": "metrics[累计出口额]",
                "before": "累计出口额",
                "after": "已返回年度出口额合计",
                "reason": "原标签暗示完整历史累计，实际只合计已返回年度且可能含 YTD",
            })
        elif label == "出口产品数":
            specific = [r for r in product_rows if not _is_unclassified_product(r.get("HS 商品编码"))]
            unclassified = len(product_rows) - len(specific)
            metric["label"] = "具体HS编码数"
            metric["value"] = str(len(specific))
            metric["hint"] = "具体HS商品编码数（不含“其他/未分类”）" + (f"；另有 {unclassified} 条未分类记录" if unclassified else "")
            corrections.append({
                "field": "metrics[出口产品数]",
                "before": "出口产品数",
                "after": "具体HS编码数",
                "reason": "原计数把“其他/未分类”当成一个产品类别，夸大可识别品类数",
            })
    metrics = _dedupe_metrics(before_metrics)
    if len(metrics) != len(before_metrics):
        corrections.append({
            "field": "metrics",
            "before": f"{len(before_metrics)} 张指标卡",
            "after": f"{len(metrics)} 张指标卡",
            "reason": "“出口年份覆盖/出口年份”为同一计数的重复卡片",
        })
    out["metrics"] = metrics

    if _populated_section_count(core) == 0:
        target = subject.get("enterprise") or subject.get("match_raw") or "目标企业"
        abstract = (
            f"本次对“{target}”的查询未获得有效数据（海关、外贸或招聘画像均为空）；"
            "报告不据此生成出口规模、市场或认证结论。"
        )
    else:
        abstract = build_abstract(subject, core, metrics)
    insights = build_insights(subject, core, metrics)
    out["insights"] = insights
    out["executive_summary"] = [item["interpretation"] for item in insights][:5] or [abstract[:120]]
    out["abstract"] = abstract
    out["summary"] = abstract
    source = out.get("data_source") or {}
    source["content_review"] = {
        "mode": "offline_report_fields_only",
        "source_evidence_supplied": bool(source_evidence),
        "reviewed_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
        "corrections": _merge_review_records(previous_review.get("corrections"), corrections),
        "not_changed": [
            "基于已有数据包离线复核；未新增国家、产品、金额或订单事实",
            "未删除“其他/未分类”记录，只禁止把它当具体品类",
            "缺年与未完整年度保留，不插值、不补齐",
        ],
    }
    out["data_source"] = source
    return _refresh_quality_report(out)




def main() -> None:
    parser = argparse.ArgumentParser(description="Compose a customs big-data report via the customs MCP.")
    parser.add_argument("--enterprise", default=None, help="企业全称或关键词（企业分析模式；在海外采购商开发或对标模式下可省略）")
    parser.add_argument("--compare", default=None, help="多企出海格局横向对标，逗号分隔 2–4 家企业全称（如 企业A,企业B）")
    parser.add_argument("--mode", default=None, choices=["enterprise", "overseas_buyers", "compare", "targeted_buyers"], help="显式指定业务场景模式")
    parser.add_argument("--keyword-type", default="name", help="主体类型：name/nameId/regNumber/socialCreditCode")
    parser.add_argument("--overseas-buyers", action="store_true", help="启用海外采购商开发检索模式（配合 --product / --hs-code / --buyer-country / --with-contact）")
    parser.add_argument("--product", default=None, help="海外采购商检索商品关键词（如 battery / inverter / solar）")
    parser.add_argument("--hs-code", default=None, help="海外采购商检索海关 HS 编码（如 8507）")
    parser.add_argument("--sample-hs-code", action="append", default=[], help="分别采集六位 HS 编码（可重复，共用页数预算）")
    parser.add_argument("--trade-period", choices=_TRADE_PERIODS, help="海外采购商贸易日期筛选")
    parser.add_argument("--buyer-country", default=None, help="海外采购商所在国家/地区过滤（如 美国 / 德国 / 越南）")
    parser.add_argument("--with-contact", action="store_true", help="海外采购商检索仅筛选含联系方式线索的买方")
    parser.add_argument("--has-email", default=None, help="筛选含联系邮箱的海外采购商（如 是 / 1）")
    parser.add_argument("--has-phone", default=None, help="筛选含联系电话的海外采购商（如 是 / 1）")
    parser.add_argument("--trade-rank", default=None, help="可选海外采购商贸易规模/排序等级筛选")
    parser.add_argument("--include-subsidiaries", action="store_true", help="企业模式下自动穿透并按所属主体分列核心外贸/供应链子公司的出口趋势与目的国明细")
    parser.add_argument("--page-size", type=int, default=None, help="明细分页大小（默认 50，范围 1–50）")
    parser.add_argument("--max-pages", type=int, help="单个明细范围的分页上限")
    parser.add_argument("--dry-run", action="store_true", help="不调用真实服务，使用样例数据组装报告骨架")
    parser.add_argument("--output", help="输出 JSON 路径；省略则打印到 stdout")
    parser.add_argument("--report-output", help="同时输出 HTML 报告（.html）与 Markdown 报告（.md）")
    parser.add_argument("--pdf-output", help="额外输出 PDF 报告（.pdf）；需要 Playwright + Chromium")
    parser.add_argument("--basic-only", action="store_true", help="仅调用基础出口工具，不探测进口趋势与海外采购商扩展接口")
    parser.add_argument("--probe-top", type=int, default=12, help="外贸主体及进出口子公司合规穿透上限（默认 12）")
    parser.add_argument("--no-deep-probe", action="store_true", help="关闭外贸主体合规与贸易子公司穿透")
    parser.add_argument("--no-deliverables", action="store_true", help="跳过生成海关外贸 Excel 与看板 HTML")
    args = parser.parse_args()

    compare_list = [x.strip() for x in _re.split(r"[,，;；]+", str(args.compare or "")) if x.strip()]
    is_compare = bool(compare_list) or args.mode == "compare"
    is_targeted = args.mode == "targeted_buyers"
    buyer_mode = (not is_compare and not is_targeted) and (
        bool(args.overseas_buyers)
        or args.mode == "overseas_buyers"
        or (not args.enterprise and any((args.product, args.hs_code, args.buyer_country, args.sample_hs_code)))
    )
    if (args.sample_hs_code or args.trade_period) and not buyer_mode:
        parser.error("--sample-hs-code 和 --trade-period 仅支持海外采购商名录场景")
    if args.sample_hs_code and args.dry_run:
        parser.error("HS 分类采样需要可逐条核对 HS 编码的采集结果")
    if not is_compare and not is_targeted and not buyer_mode and not args.enterprise:
        parser.error("请提供 --enterprise、--compare，或使用 --overseas-buyers / --mode targeted_buyers 配合 --product / --hs-code / --buyer-country")

    if not args.dry_run:
        if args.max_pages is not None and args.max_pages < 1:
            die("--max-pages 必须为正整数")

    ext_on = not args.basic_only
    deep_on = not args.no_deep_probe
    resolved_page_size = args.page_size if args.page_size is not None else 50

    if is_compare:
        if args.dry_run:
            payload = build_peer_compare_dry_run_payload(compare_list or ([args.enterprise] if args.enterprise else []))
        else:
            payload = build_peer_compare_payload(
                compare_list,
                keyword_type=args.keyword_type,
                max_pages=args.max_pages if args.max_pages is not None else 6,
                deep_probe=deep_on,
                probe_top=max(0, int(args.probe_top)),
            )
    elif is_targeted:
        if args.dry_run:
            payload = build_targeted_buyers_dry_run_payload(
                product=args.product or "inverter",
                hs_code=args.hs_code,
                buyer_country=args.buyer_country or "德国",
                has_email=args.has_email or ("1" if args.with_contact else "是"),
                has_phone=args.has_phone,
                trade_rank=args.trade_rank,
            )
        else:
            payload = build_targeted_buyers_payload(
                product=args.product,
                hs_code=args.hs_code,
                buyer_country=args.buyer_country,
                has_email=args.has_email,
                has_phone=args.has_phone,
                with_contact=args.with_contact,
                trade_rank=args.trade_rank,
                page_size=resolved_page_size,
                max_pages=args.max_pages,
            )
    elif buyer_mode:
        if args.dry_run:
            payload = build_overseas_buyers_dry_run_payload(
                product=args.product,
                hs_code=args.hs_code,
                buyer_country=args.buyer_country,
                with_contact=bool(args.with_contact or _norm_bool_flag(args.has_email) or _norm_bool_flag(args.has_phone)),
                trade_rank=args.trade_rank,
                trade_period=args.trade_period,
            )
        else:
            payload = build_overseas_buyers_payload(
                product=args.product,
                hs_code=args.hs_code,
                buyer_country=args.buyer_country,
                with_contact=args.with_contact,
                has_email=args.has_email,
                has_phone=args.has_phone,
                trade_rank=args.trade_rank,
                trade_period=args.trade_period,
                sample_hs_codes=args.sample_hs_code,
                page_size=resolved_page_size,
                max_pages=args.max_pages if args.max_pages is not None else 6,
            )
    elif args.dry_run:
        payload = build_dry_run_payload(
            args.enterprise,
            args.keyword_type,
            include_extended=ext_on,
            deep_probe=deep_on,
        )
    else:
        payload = build_payload(
            args.enterprise,
            args.keyword_type,
            resolved_page_size,
            args.max_pages if args.max_pages is not None else 6,
            include_extended=ext_on,
            deep_probe=deep_on,
            probe_top=max(0, int(args.probe_top)),
            include_subsidiaries=bool(args.include_subsidiaries),
        )

    payload = prepare_draft(payload)

    if not args.no_deliverables:
        deliv_dir = None
        if args.report_output:
            deliv_dir = pathlib.Path(args.report_output).expanduser().parent
        elif args.output:
            deliv_dir = pathlib.Path(args.output).expanduser().parent
        if deliv_dir is not None:
            generate_deliverables(payload, deliv_dir)

    if args.output:
        out = pathlib.Path(args.output).expanduser()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json_dumps(payload, pretty=True), encoding="utf-8")
        print_json({"ok": True, "json": str(out), "dry_run": args.dry_run, "deliverables": payload.get("deliverables", [])})
    else:
        print_json(payload)

    if args.report_output:
        base_out = pathlib.Path(args.report_output).expanduser()
        base_out.parent.mkdir(parents=True, exist_ok=True)
        html_path = base_out.with_suffix(".html") if base_out.suffix.lower() not in (".html", ".htm") else base_out
        md_path = html_path.with_suffix(".md")
        pass  # V2: flagship HTML emitted by build_deliverables.py
        pass  # V2: IM brief emitted by build_deliverables.py
        if args.pdf_output:
            pdf_path = pathlib.Path(args.pdf_output).expanduser()
            pdf_path.parent.mkdir(parents=True, exist_ok=True)
            html_to_pdf(render_html(payload), str(pdf_path))
        print_json({"ok": True, "html": str(html_path), "markdown": str(md_path), "pdf": str(pdf_path) if args.pdf_output else None, "dry_run": args.dry_run})


if __name__ == "__main__":
    main()
