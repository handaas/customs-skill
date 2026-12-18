#!/usr/bin/env python3
"""Multi-scenario analytical models for customs-skill (single-MCP closed loop).

Supports two empirically verified high-value customs intelligence scenarios
beyond single-enterprise monitoring & basic buyer lookup:
  1. `compare`          — Multi-peer overseas footprint benchmark (10-15yr export/import trends,
                          ALL destination countries, overlapping vs exclusive markets, HHI/CR3,
                          HS mix, overseas certs, export hiring pulse & Current vs Historical compliance)
  2. `targeted_buyers`  — Precision overseas buyer prospecting & B2B outreach CRM (multi-page
                          reachable buyers, 3PL/forwarder separation, order frequency & disclosed USD
                          stratification, recent-12m activity, email/phone reachability, co-occurring
                          6-digit HS codes, and prioritized P0/P1/P2 B2B outreach CRM scoring)
"""
from __future__ import annotations

import datetime as dt
import re
from collections import Counter
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

import risk_time_split as _rts
from customs_trade_model import _compute_hhi, _is_unclassified_hs, _is_undisclosed_country, _parse_import_trends, _parse_overseas_buyers
from v2_visual_kit import sanitize_scope_copy

# --------------------------------------------------------------------------- #
# Scenario metadata & filename registry
# --------------------------------------------------------------------------- #

SCENARIO_META: Dict[str, Dict[str, str]] = {
    "enterprise": {
        "label": "单企外贸进出口与海外合规分析",
        "html_prefix": "海关外贸走势与合规看板",
        "xlsx_prefix": "海关进出口与海外买家台账",
        "docx_prefix": "海关进出口与合规分析专报",
        "brief_prefix": "进出口监控速报",
        "cover_tag": "企业外贸进出口与合规 · 专项决策报告",
    },
    "overseas_buyers": {
        "label": "全球海外采购商开发检索",
        "html_prefix": "海外采购商开发看板",
        "xlsx_prefix": "海外采购商开发名录",
        "docx_prefix": "海外采购商开发专报",
        "brief_prefix": "进出口监控速报",
        "cover_tag": "全球海外采购商开发 · 专项决策报告",
    },
    "compare": {
        "label": "多企进出口情况比较",
        "html_prefix": "出海格局横向对标看板",
        "xlsx_prefix": "出海格局横向对标台账",
        "docx_prefix": "出海格局横向对标专报",
        "brief_prefix": "出海格局对标速报",
        "cover_tag": "多企出海格局与全球市场对标 · 专项决策报告",
    },
    "targeted_buyers": {
        "label": "海外精准采购商分层与B2B拓客",
        "html_prefix": "海外采购商精准拓客看板",
        "xlsx_prefix": "海外采购商精准拓客CRM台账",
        "docx_prefix": "海外采购商精准拓客专报",
        "brief_prefix": "海外采购商精准拓客速报",
        "cover_tag": "海外精准采购商分层与B2B拓客CRM · 专项决策报告",
    },
}


def resolve_scenario_mode(payload: Mapping[str, Any]) -> str:
    ds = payload.get("data_source") or {}
    core = payload.get("core_analysis") or {}
    subj = payload.get("subject") or {}
    raw = str(ds.get("scenario_mode") or core.get("scenario_mode") or subj.get("scenario_mode") or "").strip().lower()
    if raw in SCENARIO_META:
        return raw
    if core.get("peer_compare"):
        return "compare"
    if core.get("targeted_buyers"):
        return "targeted_buyers"
    if subj.get("mode") == "overseas_buyers":
        return "overseas_buyers"
    return "enterprise"


def get_scenario_meta(mode: str) -> Dict[str, str]:
    return dict(SCENARIO_META.get(mode, SCENARIO_META["enterprise"]))


# --------------------------------------------------------------------------- #
# Shared helpers & domain dictionaries
# --------------------------------------------------------------------------- #

_SHORT_NAME_STRIP = (
    "新能源科技股份有限公司",
    "能源科技股份有限公司",
    "科技股份有限公司",
    "技术股份有限公司",
    "股份有限公司",
    "集团有限公司",
    "有限责任公司",
    "有限公司",
)

# Common HS 6-digit / 4-digit category labels for electrical, energy & industrial trade
_HS_DESC_MAP: Dict[str, str] = {
    "850760": "锂离子蓄电池",
    "850780": "其他蓄电池",
    "850790": "蓄电池零件",
    "850440": "静止式变流器/逆变器",
    "850450": "其他电感器",
    "850490": "变压器/逆变器零件",
    "850431": "小型变压器",
    "850421": "液体介质变压器",
    "850422": "中型变压器",
    "850423": "大型变压器",
    "854143": "光伏电池组件",
    "854142": "未装组件的光伏电池",
    "854140": "光敏半导体器件/光伏",
    "854121": "晶体管/半导体器件",
    "853400": "印刷电路板(PCB)",
    "853340": "可变电阻器",
    "853590": "高压电路开关/保护装置",
    "853610": "电路熔断器",
    "853620": "自动断路器",
    "853649": "继电器/开关保护器",
    "853650": "其他电路开关",
    "853669": "插头/插座连接器",
    "853690": "电路连接及保护装置",
    "853710": "低压配电控制柜/盘",
    "853720": "高压开关控制装置",
    "853229": "固定电容器",
    "853222": "铝电解电容器",
    "854442": "带接头电力电缆/线束",
    "854449": "其他电力导体电缆",
    "854460": "高压电缆",
    "851679": "电热器具/其他家用电器",
    "851762": "通信网关/数采模块",
    "851779": "通信设备专用零件",
    "850152": "交流多相电动机",
    "850110": "微型电动机",
    "850300": "电机/发电机专用零件",
    "841459": "工业风机/散热风扇",
    "841950": "热交换/液冷散热装置",
    "841590": "温控/空调机组零件",
    "843149": "工程与搬运机械零件",
    "847130": "便携式数据处理设备",
    "903033": "电力参数测量仪",
    "903289": "自动调节/控制仪器",
    "731815": "钢铁螺钉及螺栓紧固件",
    "732690": "其他钢铁结构件",
    "761699": "其他铝制机壳/结构件",
    "681099": "建筑/混凝土预制构件",
    "420212": "塑纤箱包/设备便携外壳",
    "580632": "化纤窄幅机织物/束带",
    "392690": "工业塑料结构件",
    "401693": "橡胶密封垫圈",
    "8507": "蓄电池及电池组",
    "8504": "变压器/静止式变流器",
    "8541": "半导体及光伏器件",
    "8536": "低压电路开关与保护",
    "8537": "配电及电气控制盘柜",
}

# Multi-language Freight Forwarder / 3PL / Logistics / NVOCC detector
_LOGISTICS_3PL_RE = re.compile(
    r"(?:\b(?:logistics?|logistik\w*|logistica|logistique|spedition\w*|sped(?:ycja|izioni)?"
    r"|freight\w*|forwarding|forwarder|shipping|shippings|cargo\w*|transport(?:s|e|ation|es)?|express|courier"
    r"|maritime|morska\s+agencja|agencja\s+morska|nvocc|consolidator|consol|euroconsol"
    r"|customs\s+broker|warehouse|warehousing|fulfillment|container(?:s|line)?|air\s*cargo|sea\s*freight"
    r"|schenker|kuehne|nagel|dhl|yusen|dsv|expeditors|ceva|hellmann|maersk|geodis|bollore|dachser"
    r"|rhenus|hapag|cma\s*cgm|panalpina|nippon\s*express|kintetsu|kerry\s*logistics|sinotrans|cosco"
    r"|damco|agility|rohlig|roehlig|nordicon|szallitmanyozasi|moldcontainer|combi\s*line|glovis|neele-?vat"
    r"|maurice\s+ward|gebruder\s+weiss|gebr\.\s*weiss|ecu\s+worldwide|cargo-?partner|scan\s+global"
    r"|hartrodt|fiege|mainfreight|allport|savino\s+del\s+bene|c\.?\s*h\.?\s*robinson|bertling|waberer"
    r"|top\s*global\s*logistics|worldwide\s*logistics|worldwide\s*cargo)\b"
    r"|货代|物流|船务|集装箱|国际货运|供应链管理)",
    re.I,
)

# Vertical Energy / Inverter / Solar / Battery / Power Electronics buyer detector
_ENERGY_VERTICAL_RE = re.compile(
    r"\b(?:solar|pv|photovoltaic|inverter|energy|power|battery|batteries|ess|bess|storage|electric"
    r"|electr|grid|volt|watt|renew|green|clean|sun|helios|goodwe|sungrow|alpha\s*ess|sma|fronius"
    r"|solaredge|enphase|huawei|growatt|deye|solis|victron|byd|catl|chint|schneider|siemens|abb"
    r"|eaton|delta|weidmuller|phoenix\s*contact|wago|kaco|kostal|senec|sonnen|baywa|krannich"
    r"|memodo|segensolar|ibc\s*solar|sonepar|rexel|wurth|conrad|rs\s*components|farnell|mouser)\b",
    re.I,
)

# Overseas country/hub tokens found inside export recruitment city lists
_OVERSEAS_HUB_TOKENS = (
    "德国", "英国", "法国", "西班牙", "意大利", "匈牙利", "波兰", "荷兰", "比利时", "瑞典", "欧洲",
    "美国", "加拿大", "墨西哥", "巴西", "智利", "阿根廷",
    "日本", "韩国", "印度", "泰国", "越南", "印度尼西亚", "菲律宾", "马来西亚", "新加坡", "亚洲",
    "阿联酋", "沙特", "以色列", "土耳其", "澳大利亚", "新西兰", "南非", "埃及", "香港",
)


def short_company_name(name: str) -> str:
    s = str(name or "").strip()
    if len(s) <= 8:
        return s
    for suf in _SHORT_NAME_STRIP:
        if s.endswith(suf) and len(s) - len(suf) >= 2:
            return s[: -len(suf)]
    return s[:10]


def hs_label(code: Any) -> str:
    c = re.sub(r"\D", "", str(code or ""))
    if not c:
        return str(code or "-")
    if c[:6] in _HS_DESC_MAP:
        return f"{code}（{_HS_DESC_MAP[c[:6]]}）"
    if c[:4] in _HS_DESC_MAP:
        return f"{code}（{_HS_DESC_MAP[c[:4]]}）"
    return str(code)


def _hs_short_desc(code: str) -> str:
    c = re.sub(r"\D", "", str(code or ""))
    return _HS_DESC_MAP.get(c[:6]) or _HS_DESC_MAP.get(c[:4]) or "机电/工业配套品"


def _text(val: Any, default: str = "-") -> str:
    if val in (None, "", [], {}):
        return default
    s = " ".join(str(val).split())
    return s or default


def _float_num(val: Any) -> float:
    if val in (None, "", "-") or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    m = re.search(r"-?\d+(?:\.\d+)?", str(val).replace(",", ""))
    return float(m.group(0)) if m else 0.0


def _int_num(val: Any) -> int:
    return int(round(_float_num(val)))


def _fmt_usd(val: float) -> str:
    if val <= 0:
        return "-"
    if val >= 1e9:
        return f"${val / 1e9:,.2f}B"
    if val >= 1e6:
        return f"${val / 1e6:,.2f}M"
    if val >= 1e3:
        return f"${val / 1e3:,.1f}K"
    return f"${val:,.0f}"


def _hhi_grade(hhi: float) -> str:
    if hhi >= 2500:
        return "高度集中"
    if hhi >= 1500:
        return "中度集中"
    if hhi > 0:
        return "多元分散"
    return "-"


def is_logistics_3pl(name: str) -> bool:
    return bool(_LOGISTICS_3PL_RE.search(str(name or "")))


def is_energy_vertical(name: str, products: Sequence[str], hs_codes: Sequence[str]) -> bool:
    blob = " ".join([str(name or ""), *products])
    if _ENERGY_VERTICAL_RE.search(blob):
        return True
    for h in hs_codes:
        digits = re.sub(r"\D", "", str(h or ""))
        if digits.startswith(("850440", "850490", "850760", "854143", "854142", "854140")):
            return True
    return False


# --------------------------------------------------------------------------- #
# Scenario 1: Multi-Peer Overseas Footprint Benchmark (`compare`)
# --------------------------------------------------------------------------- #

def build_peer_compare_model(
    peer_inputs: Sequence[Mapping[str, Any]],
    *,
    hygiene_audits: Optional[Sequence[Mapping[str, Any]]] = None,
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Build structured multi-peer overseas export/import footprint, market overlap & compliance benchmark."""
    cur_year = dt.datetime.now().year
    peers: List[Dict[str, Any]] = []
    all_years: set[int] = set()
    # country -> peer_full_name -> {amount, count, weight}
    country_matrix: Dict[str, Dict[str, Dict[str, float]]] = {}
    combined_country_usd: Dict[str, float] = {}
    combined_country_orders: Dict[str, int] = {}
    all_penalties_group: List[Dict[str, Any]] = []
    all_anomalies_group: List[Dict[str, Any]] = []
    undisclosed_total_orders = 0
    undisclosed_peers = 0

    for pi in peer_inputs:
        name = _text(pi.get("name"))
        sname = short_company_name(name)
        exp_raw = pi.get("export_trends") if isinstance(pi.get("export_trends"), Mapping) else {}
        imp_raw = pi.get("import_trends") if isinstance(pi.get("import_trends"), Mapping) else {}
        prod_raw = pi.get("export_product_trends") if isinstance(pi.get("export_product_trends"), Mapping) else {}
        reg_raw = pi.get("order_regions") if isinstance(pi.get("order_regions"), Mapping) else {}
        cert_raw = pi.get("overseas_certs") if isinstance(pi.get("overseas_certs"), Mapping) else {}
        rec_raw = pi.get("recruitment") if isinstance(pi.get("recruitment"), Mapping) else {}
        probe = pi.get("compliance_probe") if isinstance(pi.get("compliance_probe"), Mapping) else {}
        base = pi.get("base_profile") if isinstance(pi.get("base_profile"), Mapping) else {}

        # 1. Export trends (full multi-year, 10-15yr)
        exp_by_yr: Dict[int, Dict[str, float]] = {}
        for row in (exp_raw.get("exportTrend") or []):
            if not isinstance(row, Mapping):
                continue
            yr_s = str(row.get("year") or "").strip()
            if not yr_s.isdigit():
                continue
            yr = int(yr_s)
            all_years.add(yr)
            exp_by_yr[yr] = {
                "amount": _float_num(row.get("amount")),
                "count": float(_int_num(row.get("count") if row.get("count") is not None else row.get("value"))),
            }
        sorted_exp_yrs = sorted(exp_by_yr.keys())
        full_exp_yrs = [y for y in sorted_exp_yrs if y < cur_year]
        exp_total_usd = sum(v["amount"] for v in exp_by_yr.values())
        exp_total_orders = int(sum(v["count"] for v in exp_by_yr.values()))
        peak_yr = max(full_exp_yrs, key=lambda y: exp_by_yr[y]["amount"]) if full_exp_yrs else (sorted_exp_yrs[-1] if sorted_exp_yrs else None)
        peak_usd = exp_by_yr[peak_yr]["amount"] if peak_yr is not None else 0.0

        # Latest two consecutive complete years YoY
        yoy_pct: Optional[float] = None
        yoy_label = "-"
        yoy_years = ""
        if len(full_exp_yrs) >= 2 and full_exp_yrs[-1] - full_exp_yrs[-2] == 1:
            y_prev, y_last = full_exp_yrs[-2], full_exp_yrs[-1]
            v_prev, v_last = exp_by_yr[y_prev]["amount"], exp_by_yr[y_last]["amount"]
            if v_prev > 0:
                yoy_pct = round((v_last - v_prev) / v_prev * 100.0, 1)
                yoy_label = f"{yoy_pct:+.1f}%（{y_last} vs {y_prev}）"
                yoy_years = f"{y_prev}→{y_last}"
        latest_full_yr = full_exp_yrs[-1] if full_exp_yrs else None
        latest_full_usd = exp_by_yr[latest_full_yr]["amount"] if latest_full_yr is not None else 0.0
        ytd_usd = exp_by_yr[cur_year]["amount"] if cur_year in exp_by_yr else 0.0

        # 2. Import trends (two-way trade balance)
        imp_rows = _parse_import_trends(imp_raw)
        imp_total_usd = sum(float(r.get("import_amount_usd") or 0.0) for r in imp_rows)
        imp_total_orders = sum(int(r.get("import_orders") or 0) for r in imp_rows)
        imp_by_yr = {int(r["year"]): float(r.get("import_amount_usd") or 0.0) for r in imp_rows if str(r.get("year") or "").isdigit()}

        # 3. Full Destination Countries (pageSize=50 multi-page)
        reg_list = [r for r in (reg_raw.get("resultList") or []) if isinstance(r, Mapping)]
        reg_upstream_total = _int_num(reg_raw.get("total")) or len(reg_list)
        valid_countries: List[Dict[str, Any]] = []
        undisclosed_orders_peer = 0
        for r in reg_list:
            ct = _text(r.get("destCountry") or r.get("country") or r.get("国家/地区"), "")
            amt = _float_num(r.get("amount") or r.get("金额(美元)"))
            cnt = _int_num(r.get("count") if r.get("count") is not None else r.get("订单数"))
            wt = _float_num(r.get("weight") or r.get("净重(千克)"))
            if _is_undisclosed_country(ct):
                undisclosed_orders_peer += cnt
                continue
            valid_countries.append({"country": ct, "amount": amt, "count": cnt, "weight": wt})
            cm = country_matrix.setdefault(ct, {})
            prev_c = cm.setdefault(name, {"amount": 0.0, "count": 0.0, "weight": 0.0})
            prev_c["amount"] += amt
            prev_c["count"] += cnt
            prev_c["weight"] += wt
            combined_country_usd[ct] = combined_country_usd.get(ct, 0.0) + amt
            combined_country_orders[ct] = combined_country_orders.get(ct, 0) + cnt

        if undisclosed_orders_peer > 0:
            undisclosed_total_orders += undisclosed_orders_peer
            undisclosed_peers += 1

        valid_countries.sort(key=lambda x: (-x["amount"], -x["count"], x["country"]))
        tot_reg_usd = sum(x["amount"] for x in valid_countries)
        tot_reg_orders = sum(x["count"] for x in valid_countries)
        use_usd_share = tot_reg_usd > 0
        metric_k = "amount" if use_usd_share else "count"
        denom = tot_reg_usd if use_usd_share else float(tot_reg_orders)
        top1_country = valid_countries[0]["country"] if valid_countries else "-"
        top1_share = round(valid_countries[0][metric_k] / denom * 100.0, 1) if (valid_countries and denom > 0) else 0.0
        cr3_pct = round(sum(x[metric_k] for x in valid_countries[:3]) / denom * 100.0, 1) if denom > 0 else 0.0
        cr5_pct = round(sum(x[metric_k] for x in valid_countries[:5]) / denom * 100.0, 1) if denom > 0 else 0.0
        hhi_usd = _compute_hhi([x["amount"] for x in valid_countries]) if tot_reg_usd > 0 else _compute_hhi([float(x["count"]) for x in valid_countries])
        hhi_orders = _compute_hhi([float(x["count"]) for x in valid_countries])
        country_map = {x["country"]: x for x in valid_countries}

        # 4. Export Product Mix (HS codes, excluding unclassified bucket)
        hs_rows: List[Dict[str, Any]] = []
        hs_uncls_cnt = 0
        for item in (prod_raw.get("exportGoodsOrderDistribution") or []):
            if not isinstance(item, Mapping):
                continue
            code = _text(item.get("hsCode"), "")
            cnt = _int_num(item.get("count") if item.get("count") is not None else item.get("value"))
            if _is_unclassified_hs(code):
                hs_uncls_cnt += cnt
                continue
            hs_rows.append({"hs_code": code, "label": hs_label(code), "orders": cnt})
        hs_rows.sort(key=lambda x: (-x["orders"], x["hs_code"]))
        hs_spec_tot = sum(x["orders"] for x in hs_rows)
        hs_cr3_pct = round(sum(x["orders"] for x in hs_rows[:3]) / hs_spec_tot * 100.0, 1) if hs_spec_tot > 0 else 0.0
        top_hs_disp = "、".join(
            f"{x['hs_code']}({_hs_short_desc(x['hs_code'])},{x['orders']:,}单)" for x in hs_rows[:3]
        ) or "-"

        # 5. Overseas Certifications
        cert_list = [c for c in (cert_raw.get("certList") or []) if isinstance(c, Mapping)]
        cert_count = _int_num(cert_raw.get("certCount")) or len(cert_list)
        cert_types = sorted({_text(c.get("certType"), "") for c in cert_list if _text(c.get("certType"), "")})

        # 6. Export Recruitment Pulse
        rec_total = _int_num(rec_raw.get("recruitingCount"))
        rec_3m = _int_num(rec_raw.get("recruitingLatestThreeMonthCount"))
        rec_cities = [str(c).strip() for c in (rec_raw.get("recruitingCityList") or []) if str(c).strip()]
        overseas_hubs = [c for c in rec_cities if any(tok in c for tok in _OVERSEAS_HUB_TOKENS)]
        rec_platforms = [str(p).strip() for p in (rec_raw.get("recruitingPlatforms") or []) if str(p).strip() and str(p).strip() != "其他"]
        rec_positions = [str(p).strip() for p in (rec_raw.get("recruitingPositions") or []) if str(p).strip() and str(p).strip() != "其他"]
        rec_3m_share = round(rec_3m / rec_total * 100.0, 1) if rec_total > 0 else 0.0

        # 7. Compliance Dual-Track (Current vs Historical)
        e_probes = list(probe.get("entity_probes") or [])
        pen_raw = list(probe.get("penalties_raw") or [])
        abn_raw = list(probe.get("anomalies_raw") or [])
        for r in pen_raw:
            all_penalties_group.append({**r, "_peer_name": sname})
        for r in abn_raw:
            all_anomalies_group.append({**r, "_peer_name": sname})
        peer_dual = probe.get("risk_dual_track") if isinstance(probe.get("risk_dual_track"), Mapping) else _rts.analyze_risk_bundle_dual(penalties=pen_raw, anomalies=abn_raw)
        cur_alerts = sum(int(x.get("current_alert_count") or 0) for x in e_probes)
        hist_recs = sum(int(x.get("historical_record_count") or 0) for x in e_probes)

        peers.append({
            "name": name,
            "short_name": sname,
            "found_time": _text(base.get("foundTime"))[:10] if base.get("foundTime") else "-",
            "export_years": len(sorted_exp_yrs),
            "year_span": f"{sorted_exp_yrs[0]}–{sorted_exp_yrs[-1]}" if sorted_exp_yrs else "-",
            "export_by_year": {str(k): v for k, v in exp_by_yr.items()},
            "export_total_usd": round(exp_total_usd, 2),
            "export_total_usd_display": _fmt_usd(exp_total_usd),
            "export_total_orders": exp_total_orders,
            "latest_full_year": str(latest_full_yr) if latest_full_yr else "-",
            "latest_full_usd": round(latest_full_usd, 2),
            "latest_full_usd_display": _fmt_usd(latest_full_usd),
            "ytd_usd": round(ytd_usd, 2),
            "ytd_usd_display": _fmt_usd(ytd_usd),
            "peak_year": str(peak_yr) if peak_yr else "-",
            "peak_usd": round(peak_usd, 2),
            "peak_usd_display": _fmt_usd(peak_usd),
            "yoy_pct": yoy_pct,
            "yoy_label": yoy_label,
            "import_years": len(imp_rows),
            "import_total_usd": round(imp_total_usd, 2),
            "import_total_usd_display": _fmt_usd(imp_total_usd),
            "import_total_orders": imp_total_orders,
            "import_by_year": {str(k): round(v, 2) for k, v in imp_by_yr.items()},
            "net_trade_usd_display": _fmt_usd(abs(exp_total_usd - imp_total_usd)) + ("（净出口）" if exp_total_usd >= imp_total_usd else "（净进口）"),
            "region_upstream_total": reg_upstream_total,
            "region_fetched_total": len(reg_list),
            "valid_country_count": len(valid_countries),
            "undisclosed_region_orders": undisclosed_orders_peer,
            "region_total_usd": round(tot_reg_usd, 2),
            "region_total_usd_display": _fmt_usd(tot_reg_usd),
            "region_total_orders": tot_reg_orders,
            "top1_country": top1_country,
            "top1_share_pct": top1_share,
            "cr3_pct": cr3_pct,
            "cr5_pct": cr5_pct,
            "hhi_usd": hhi_usd,
            "hhi_orders": hhi_orders,
            "hhi_grade": _hhi_grade(hhi_usd),
            "top_countries_display": "、".join(f"{x['country']}({_fmt_usd(x['amount'])})" for x in valid_countries[:4]) or "-",
            "country_map": country_map,
            "hs_specific_count": len(hs_rows),
            "hs_unclassified_orders": hs_uncls_cnt,
            "hs_cr3_pct": hs_cr3_pct,
            "top_hs": hs_rows[:8],
            "top_hs_display": top_hs_disp,
            "cert_count": cert_count,
            "cert_types_display": "、".join(cert_types[:5]) if cert_types else "当前公开库暂未返回",
            "recruit_total": rec_total,
            "recruit_3m": rec_3m,
            "recruit_3m_share_pct": rec_3m_share,
            "recruit_city_count": _int_num(rec_raw.get("recruitingCityCount")) or len(rec_cities),
            "overseas_hub_count": len(overseas_hubs),
            "overseas_hubs_display": "、".join(overseas_hubs[:8]) or "-",
            "recruit_platforms_display": "、".join(rec_platforms[:6]) or "-",
            "recruit_positions_display": "、".join(rec_positions[:6]) or "-",
            "probed_entities": len(e_probes),
            "current_compliance_alerts": cur_alerts,
            "historical_compliance_records": hist_recs,
            "compliance_verdict": _text(peer_dual.get("verdict"), "当前及历史清洁"),
            "entity_probes": e_probes,
        })

    # Shared Year Axis (up to last 11 years if wide span, or all years from first overlapping/active era)
    sorted_all_yrs = sorted(all_years)
    chart_yrs = sorted_all_yrs[-11:] if len(sorted_all_yrs) > 11 else sorted_all_yrs
    chart_yr_labels = [f"{y}(YTD)" if y == cur_year else str(y) for y in chart_yrs]
    export_usd_series = [
        {
            "name": f"{p['short_name']}(百万美元)",
            "data": [round((p["export_by_year"].get(str(y)) or {}).get("amount", 0.0) / 1e6, 2) for y in chart_yrs],
        }
        for p in peers
    ]

    # Overlapping vs Exclusive Export Markets
    overlapping_markets: List[Dict[str, Any]] = []
    for ct, per_peer in country_matrix.items():
        if len(per_peer) >= 2:
            comb_usd = sum(v["amount"] for v in per_peer.values())
            comb_ord = int(sum(v["count"] for v in per_peer.values()))
            ranked_p = sorted(
                [(p["short_name"], per_peer.get(p["name"], {"amount": 0.0, "count": 0.0})) for p in peers],
                key=lambda kv: (-kv[1]["amount"], -kv[1]["count"]),
            )
            leader = ranked_p[0][0]
            breakdown_parts = []
            for p in peers:
                st = per_peer.get(p["name"], {"amount": 0.0, "count": 0.0})
                p_tot = p["region_total_usd"] or 1.0
                sh = st["amount"] / p_tot * 100.0 if st["amount"] > 0 else 0.0
                breakdown_parts.append(f"{p['short_name']}: {_fmt_usd(st['amount'])} ({int(st['count']):,}单 / 约{sh:.1f}%)")
            overlapping_markets.append({
                "country": ct,
                "combined_usd": round(comb_usd, 2),
                "combined_usd_display": _fmt_usd(comb_usd),
                "combined_orders": comb_ord,
                "leader": leader,
                "breakdown_display": " ｜ ".join(breakdown_parts),
                "per_peer": {
                    p["short_name"]: {
                        "amount": round((per_peer.get(p["name"]) or {}).get("amount", 0.0), 2),
                        "amount_display": _fmt_usd((per_peer.get(p["name"]) or {}).get("amount", 0.0)),
                        "orders": int((per_peer.get(p["name"]) or {}).get("count", 0)),
                    }
                    for p in peers
                },
            })
    overlapping_markets.sort(key=lambda x: (-x["combined_usd"], -x["combined_orders"], x["country"]))

    exclusive_markets: List[Dict[str, Any]] = []
    exclusive_counts: Dict[str, int] = {}
    for p in peers:
        excl = []
        for ct, st in p["country_map"].items():
            if len(country_matrix.get(ct, {})) == 1:
                excl.append((ct, st))
        excl.sort(key=lambda kv: (-kv[1]["amount"], -kv[1]["count"], kv[0]))
        exclusive_counts[p["short_name"]] = len(excl)
        for ct, st in excl:
            sh = st["amount"] / p["region_total_usd"] * 100.0 if p["region_total_usd"] > 0 else 0.0
            exclusive_markets.append({
                "owner": p["short_name"],
                "owner_full": p["name"],
                "country": ct,
                "amount": round(st["amount"], 2),
                "amount_display": _fmt_usd(st["amount"]),
                "orders": int(st["count"]),
                "weight_ton": round(st["weight"] / 1000.0, 1) if st["weight"] > 0 else 0.0,
                "share_display": f"约 {sh:.2f}%" if sh > 0 else "-",
            })

    # Top 12 Combined Destination Markets grouped bar (in $M)
    top12_countries = [
        ct for ct, _ in sorted(combined_country_usd.items(), key=lambda kv: (-kv[1], -combined_country_orders.get(kv[0], 0)))[:12]
    ]
    top12_rev = list(reversed(top12_countries))
    market_bar_series = [
        {
            "name": p["short_name"],
            "data": [round((p["country_map"].get(ct) or {}).get("amount", 0.0) / 1e6, 1) for ct in top12_rev],
        }
        for p in peers
    ]

    # Concentration & Globalization Metrics Grouped Bar
    conc_names = ["Top1目的国占比(%)", "目的国CR3(%)", "目的国CR5(%)", "近3月招聘占比(%)"]
    conc_series = [
        {
            "name": p["short_name"],
            "data": [p["top1_share_pct"], p["cr3_pct"], p["cr5_pct"], p["recruit_3m_share_pct"]],
        }
        for p in peers
    ]

    # 5-Axis Overseas Competitiveness Radar (relative normalized 0..100)
    max_exp = max((p["export_total_usd"] for p in peers), default=1.0) or 1.0
    max_ctry = max((p["valid_country_count"] for p in peers), default=1) or 1
    max_div = max((max(0.0, 10000.0 - p["hhi_usd"]) for p in peers), default=1.0) or 1.0
    max_lat = max((p["latest_full_usd"] for p in peers), default=1.0) or 1.0
    max_rec = max((p["recruit_3m"] for p in peers), default=1) or 1
    radar_indicators = [
        {"name": "全周期出口规模", "max": 100},
        {"name": "目的国覆盖广度", "max": 100},
        {"name": "市场分散度(1-HHI)", "max": 100},
        {"name": "近完整年出口动能", "max": 100},
        {"name": "外贸岗位发布情况(近3月)", "max": 100},
    ]
    radar_series = [
        {
            "name": p["short_name"],
            "value": [
                round(p["export_total_usd"] / max_exp * 100.0, 1),
                round(p["valid_country_count"] / max_ctry * 100.0, 1),
                round(max(0.0, 10000.0 - p["hhi_usd"]) / max_div * 100.0, 1),
                round(p["latest_full_usd"] / max_lat * 100.0, 1),
                round(p["recruit_3m"] / max_rec * 100.0, 1),
            ],
        }
        for p in peers
    ]

    # Group-level dual-track risk summary
    group_risk_dual = _rts.analyze_risk_bundle_dual(
        penalties=all_penalties_group,
        anomalies=all_anomalies_group,
    )

    # 4 Executive Highlight Cards
    exec_cards: List[Dict[str, str]] = []
    if peers:
        exp_leader = max(peers, key=lambda p: p["export_total_usd"])
        ctry_leader = max(peers, key=lambda p: p["valid_country_count"])
        rec_leader = max(peers, key=lambda p: p["recruit_3m"])
        scale_txt = "；".join(
            f"「{p['short_name']}」覆盖 {p['export_years']} 个出口年度（{p['year_span']}），已披露出口合计 {p['export_total_usd_display']}（{p['export_total_orders']:,} 单），最近完整年（{p['latest_full_year']}）出口 {p['latest_full_usd_display']}（同比 {p['yoy_label']}）"
            for p in peers
        )
        imp_txt = "；".join(f"{p['short_name']} 进口合计 {p['import_total_usd_display']}" for p in peers)
        exec_cards.append({
            "tone": "navy",
            "tag": "全周期出海体量与增速",
            "title": f"「{exp_leader['short_name']}」出口规模占优，周期节奏分化明显",
            "body": f"{scale_txt}。同时各方均保留多年度进口记录（{imp_txt}），呈现以出口主导、关键物料双向协同的全球供应链特征。",
        })

        geo_txt = "；".join(
            f"「{p['short_name']}」覆盖有效目的国 {p['valid_country_count']} 国（Top1 为「{p['top1_country']}」占约 {p['top1_share_pct']:.1f}%，CR3 约 {p['cr3_pct']:.1f}%，HHI {p['hhi_usd']:.0f}/{p['hhi_grade']}）"
            for p in peers
        )
        ov_top = "、".join(f"「{x['country']}」({x['combined_usd_display']})" for x in overlapping_markets[:4])
        excl_txt = "、".join(f"{p['short_name']} {exclusive_counts.get(p['short_name'], 0)} 国" for p in peers)
        exec_cards.append({
            "tone": "ok",
            "tag": "全量版图与重合/独占市场",
            "title": f"重合市场 {len(overlapping_markets)} 国，「{ctry_leader['short_name']}」覆盖广度领先",
            "body": f"{geo_txt}。双方正面重合出口国共 {len(overlapping_markets)} 国（头部重合：{ov_top}）；独占市场分别达 {excl_txt}，适合按「重合阵地正面抢单 + 独占前沿错位开拓」制定出海策略。",
        })

        hs_txt = "；".join(
            f"「{p['short_name']}」核心具体 HS 品类为 {p['top_hs_display']}（CR3 约 {p['hs_cr3_pct']:.1f}%），近3月外贸招聘 {p['recruit_3m']:,} 岗（占累计 {p['recruit_3m_share_pct']:.1f}%，涉海外/境外据点 {p['overseas_hub_count']} 处）"
            for p in peers
        )
        exec_cards.append({
            "tone": "accent",
            "tag": "HS品类结构与出海人才脉冲",
            "title": f"「{rec_leader['short_name']}」近3月外贸岗位发布情况领跑",
            "body": f"{hs_txt}。建议围绕双方核心 HS 品类配套件与境外本地化招聘据点研判区域产能与渠道扩张重心。",
        })

        tot_cur = sum(p["current_compliance_alerts"] for p in peers)
        tot_hist = sum(p["historical_compliance_records"] for p in peers)
        comp_txt = "；".join(
            f"「{p['short_name']}」核查 {p['probed_entities']} 家关联主体（当前/近12月风险 {p['current_compliance_alerts']} 项，历史已结记录 {p['historical_compliance_records']} 项）"
            for p in peers
        )
        hist_note = (
            f"其中检出 {tot_hist} 项 12 个月前已结/已移出历史记录，均不构成当前贸易履约障碍。"
            if tot_hist > 0 else "当前及历史公开维度均保持清洁合规状态。"
        )
        exec_cards.append({
            "tone": "warn" if tot_cur > 0 else "ok",
            "tag": "近期与历史合规记录核查",
            "title": "当前存续及近12月风险清洁" if tot_cur == 0 else f"检出 {tot_cur} 项当前/近12月实质风险",
            "body": f"{comp_txt}。综合时效分层结论：{group_risk_dual.get('verdict', '当前清洁')}（时间切分点 {group_risk_dual.get('cutoff_date', '-')}）。{hist_note}",
        })

    # Hygiene summary
    raw_tot = sum(int(a.get("raw_count") or 0) for a in (hygiene_audits or []))
    clean_tot = sum(int(a.get("clean_count") or 0) for a in (hygiene_audits or []))
    dedup_tot = sum(int(a.get("dedup_removed") or 0) for a in (hygiene_audits or []))
    reg_cov_desc = "、".join(f"{p['short_name']} {p['region_fetched_total']}/{p['region_upstream_total']} 条" for p in peers)
    findings_actions = [
        {
            "问题类型": "全量目的国多页拉全与未披露目的国桶隔离",
            "发现情况": f"已全量拉取各方全部出口目的国明细（{reg_cov_desc}），其中在 {undisclosed_peers} 家企业中识别出提单未标注目的国聚合记录共 {undisclosed_total_orders} 笔订单。",
            "处理方式": "未披露目的国记录已自动单独隔离，不计入有效目的国数量、重合/独占国家集合及 CR3/HHI 市场集中度计算。",
        },
        {
            "问题类型": "完整年度与 YTD 口径隔离及 HS 未分类记录剥离",
            "发现情况": f"共核查原始海关/外贸明细 {raw_tot} 条（清洗有效 {clean_tot} 条，去重 {dedup_tot} 条），同步识别 {cur_year} 年未完整年度（YTD）及未分类 HS 桶。",
            "处理方式": "同比增速与峰值严格基于相邻完整年度计算；HS 品类集中度严格剔除未分类记录，确保跨企横向对比口径一致。",
        },
        {
            "问题类型": "行政处罚与经营异常时效双轨切分",
            "发现情况": f"穿透核查各方母公司及对外投资子公司共 {sum(p['probed_entities'] for p in peers)} 家，发现当前/近12月风险 {sum(p['current_compliance_alerts'] for p in peers)} 项、历史已结/已移出 {sum(p['historical_compliance_records'] for p in peers)} 项。",
            "处理方式": f"以 {group_risk_dual.get('cutoff_date', '-')} 为12个月窗口切分点，结合移出日期严格区分当前存续风险与历史背景记录。",
        },
    ]
    hygiene = {
        "raw_records": raw_tot,
        "clean_records": clean_tot,
        "dedup_removed": dedup_tot,
        "anomaly_count": undisclosed_peers,
        "findings_and_actions": findings_actions,
        "summary_text": f"已完成 {len(peers)} 家企业全量目的国（{reg_cov_desc}）、多年度进出口与关联主体合规记录核查，隔离未披露目的国 {undisclosed_total_orders} 笔订单并统一完整年度口径。",
    }

    names_joined = " vs ".join(p["short_name"] for p in peers)
    full_joined = "、".join(p["name"] for p in peers)
    attn_points = [
        "公开性边界：基于公开海关提单聚合、海外认证、外贸招聘及工商合规公示数据形成；未披露的境外工厂本地直供、保税转口及非公开渠道订单不在覆盖范围内。",
        "完整年度与 YTD 口径：年度同比与峰值研判严格采用完整年度，当年未完整年度（YTD）单独标注不与完整年度直接同比。",
        "集中度与雷达推算：目的国 CR3/CR5/HHI（赫芬达尔指数，0–10000）基于剔除未披露目的国后的有效全量目的国推算；五维雷达为对标组内相对得分。",
        "近期与历史合规记录：穿透各主体及核心子公司行政处罚与经营异常，按「当前在列/近12个月」与「12个月前/已移出」双轨展示，不以历史已结记录否定当前信用。",
    ]
    caliber_formal = {
        "data_scope": (
            f"对标主体为「{full_joined}」共 {len(peers)} 家企业；全量拉取多年度出口趋势（最长 {max((p['export_years'] for p in peers), default=0)} 年）、进口趋势、"
            f"全量出口目的国（{reg_cov_desc}）、具体 HS 品类结构、海外认证、外贸招聘画像及关联主体合规记录核查。"
        ),
        "reference_basis": "公开海关进出口贸易统计、HS 编码商品订单分布、全量出口目的国提单聚合、海外产品认证、外贸岗位招聘及工商行政处罚/经营异常公示数据。",
        "attention_points": attn_points,
        "attention_text": " ".join(f"{i}. {pt}" for i, pt in enumerate(attn_points, start=1)),
    }

    # Drop heavy internal map from serialized peer rows
    for p in peers:
        p.pop("country_map", None)

    charts = {
        "export_usd_line": {"type": "line", "x": chart_yr_labels, "series": export_usd_series, "area": False, "unit": "M", "show_labels": False},
        "market_hbar": {"type": "bar", "orient": "h", "names": top12_rev, "series": market_bar_series, "unit": "M", "show_labels": True},
        "conc_bar": {"type": "bar", "orient": "v", "names": conc_names, "series": conc_series, "unit": "%", "show_labels": True},
        "radar": {"type": "radar", "indicators": radar_indicators, "series": radar_series},
    }

    return {
        "subject_name": names_joined,
        "full_names": [p["name"] for p in peers],
        "peers": peers,
        "shared_years": chart_yr_labels,
        "overlapping_markets": overlapping_markets,
        "exclusive_markets": exclusive_markets,
        "exclusive_counts": exclusive_counts,
        "top12_countries": top12_countries,
        "kpis": {
            "peer_count": len(peers),
            "combined_export_usd_display": _fmt_usd(sum(p["export_total_usd"] for p in peers)),
            "total_valid_countries_sum": sum(p["valid_country_count"] for p in peers),
            "overlap_country_count": len(overlapping_markets),
            "exclusive_country_total": len(exclusive_markets),
            "total_recruit_3m": sum(p["recruit_3m"] for p in peers),
            "current_compliance_alerts": sum(p["current_compliance_alerts"] for p in peers),
            "historical_compliance_records": sum(p["historical_compliance_records"] for p in peers),
        },
        "risk_dual_track": group_risk_dual,
        "executive_highlights": exec_cards,
        "charts": charts,
        "data_hygiene": hygiene,
        "caliber_formal": caliber_formal,
        "dry_run": dry_run,
    }


# --------------------------------------------------------------------------- #
# Scenario 2: Precision Targeted Overseas Buyer Prospecting (`targeted_buyers`)
# --------------------------------------------------------------------------- #

def _usd_tier(val: float) -> str:
    if val >= 1e7:
        return "千万美元级(≥$10M)"
    if val >= 1e6:
        return "百万美元级($1M–$10M)"
    if val >= 1e5:
        return "十万美元级($100K–$1M)"
    if val > 0:
        return "十万美元以下(<$100K)"
    return "采购额未披露"


def _freq_tier_detail(cnt: int) -> str:
    if cnt >= 500:
        return "超高频买方(≥500单)"
    if cnt >= 100:
        return "高频核心(100–499单)"
    if cnt >= 20:
        return "稳定复购(20–99单)"
    if cnt >= 1:
        return "成长试单(1–19单)"
    return "订单数未披露"


def build_targeted_buyers_model(
    *,
    raw_buyers_payload: Mapping[str, Any],
    product: Optional[str] = None,
    hs_code: Optional[str] = None,
    buyer_country: Optional[str] = None,
    has_email_requested: bool = False,
    has_phone_requested: bool = False,
    trade_rank: Optional[str] = None,
    universe_total: Optional[int] = None,
    hygiene_audits: Optional[Sequence[Mapping[str, Any]]] = None,
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Build precision B2B overseas buyer prospecting, 3PL filtering, HS cross-sell & CRM scoring model."""
    ref_date = dt.date.today()
    cut_12m = _rts.cutoff_date(months=12, ref_date=ref_date)

    parsed = _parse_overseas_buyers(raw_buyers_payload)
    filtered_total = _int_num(raw_buyers_payload.get("total")) or len(parsed)
    uni_total = universe_total if universe_total is not None and universe_total >= filtered_total else None

    crm_direct: List[Dict[str, Any]] = []
    crm_logistics: List[Dict[str, Any]] = []
    all_enriched: List[Dict[str, Any]] = []

    hs6_all: Counter[str] = Counter()
    hs6_direct: Counter[str] = Counter()
    port_counter: Counter[str] = Counter()
    country_counter: Counter[str] = Counter()

    active_12m_cnt = 0
    dormant_cnt = 0
    undated_cnt = 0
    both_contact_cnt = 0
    email_only_cnt = 0
    phone_only_cnt = 0
    no_contact_cnt = 0
    energy_vertical_cnt = 0

    for b in parsed:
        bname = b["buyer_name"]
        is_3pl = is_logistics_3pl(bname)
        is_vert = (not is_3pl) and is_energy_vertical(bname, b.get("products_list") or [], b.get("hs_codes") or [])
        if is_vert:
            energy_vertical_cnt += 1

        # Recent-12m activity split
        ld = _rts.parse_date_str(b.get("latest_date"))
        if ld is None:
            recency_status = "日期未披露"
            is_active_12m = False
            undated_cnt += 1
        elif ld >= cut_12m:
            recency_status = "近12月活跃"
            is_active_12m = True
            active_12m_cnt += 1
        else:
            recency_status = "12月前静默"
            is_active_12m = False
            dormant_cnt += 1

        # Contact breakdown
        hp, he = bool(b.get("has_phone")), bool(b.get("has_email"))
        if hp and he:
            both_contact_cnt += 1
        elif he:
            email_only_cnt += 1
        elif hp:
            phone_only_cnt += 1
        else:
            no_contact_cnt += 1

        # Co-occurring 6-digit HS codes
        hs6_list: List[str] = []
        for raw_h in (b.get("hs_codes") or []):
            d6 = re.sub(r"\D", "", str(raw_h))[:6]
            if len(d6) == 6 and d6 not in hs6_list:
                hs6_list.append(d6)
                hs6_all[d6] += 1
                if not is_3pl:
                    hs6_direct[d6] += 1

        for pt in (b.get("ports") or [])[:5]:
            p_clean = str(pt).strip().upper()
            if p_clean and p_clean != "-":
                port_counter[p_clean] += 1
        for ct in (b.get("countries") or [])[:5]:
            if ct and ct != "-":
                country_counter[ct] += 1

        oc = int(b.get("order_count") or 0)
        usd = float(b.get("order_amount_usd") or 0.0)
        ftier = _freq_tier_detail(oc)
        utier = _usd_tier(usd)

        # Deterministic B2B Outreach Priority Score (0..100)
        if is_3pl:
            entity_type = "货代/物流通道方"
            crm_tier = "货代通道参考"
            score = 0
            pitch = "提单收货人为国际货代/物流通道方，建议作为欧洲清关与尾程物流合作线索，非终端产品采购决策人。"
        else:
            entity_type = "能源/电气垂类直客" if is_vert else "综合工业/贸易直客"
            score = 0
            if is_active_12m:
                score += 25
            if hp and he:
                score += 20
            elif he:
                score += 12
            elif hp:
                score += 10
            if oc >= 500:
                score += 20
            elif oc >= 100:
                score += 16
            elif oc >= 20:
                score += 12
            elif oc >= 5:
                score += 6
            else:
                score += 2
            if usd >= 1e6:
                score += 20
            elif usd >= 1e5:
                score += 14
            elif usd > 0:
                score += 8
            if is_vert:
                score += 15

            if score >= 75:
                crm_tier = "P0 优先直拓"
            elif score >= 55:
                crm_tier = "P1 重点跟进"
            else:
                crm_tier = "P2 培育跟进"

            core_hs_txt = "、".join(f"{h}({_hs_short_desc(h)})" for h in hs6_list[:2]) or "目标品类"
            port_txt = (b.get("ports") or ["欧洲主港"])[0]
            if crm_tier == "P0 优先直拓":
                pitch = f"近12个月有多次交易，并留有电话和邮箱。可按常见商品编码（{core_hs_txt}）及 {port_txt} 港口的记录，核实采购规格、交货期及认证要求。"
            elif crm_tier == "P1 重点跟进":
                pitch = f"有采购记录和联系方式。可先按商品编码 {core_hs_txt} 核实所需型号和认证要求，再提供产品资料。"
            else:
                pitch = f"建议先核对近期交易日期，确认经由 {port_txt} 的后续发货安排。"

        row = {
            **b,
            "entity_type": entity_type,
            "is_logistics_3pl": is_3pl,
            "is_energy_vertical": is_vert,
            "is_active_12m": is_active_12m,
            "recency_status": recency_status,
            "freq_tier": ftier,
            "usd_tier": utier,
            "hs6_codes": hs6_list[:6],
            "hs6_display": "、".join(hs6_list[:4]) or b.get("hs_code") or "-",
            "crm_score": score,
            "crm_tier": crm_tier,
            "outreach_pitch": pitch,
            "order_amount_compact": _fmt_usd(usd),
        }
        all_enriched.append(row)
        if is_3pl:
            crm_logistics.append(row)
        else:
            crm_direct.append(row)

    crm_direct.sort(key=lambda r: (-r["crm_score"], -r["order_amount_usd"], -r["order_count"], r["buyer_name"]))
    crm_logistics.sort(key=lambda r: (-r["order_count"], -r["order_amount_usd"], r["buyer_name"]))

    n_all = len(all_enriched)
    n_direct = len(crm_direct)
    n_3pl = len(crm_logistics)
    p0_cnt = sum(1 for r in crm_direct if r["crm_tier"] == "P0 优先直拓")
    p1_cnt = sum(1 for r in crm_direct if r["crm_tier"] == "P1 重点跟进")
    p2_cnt = sum(1 for r in crm_direct if r["crm_tier"] == "P2 培育跟进")

    # Frequency stratification (all vs direct)
    freq_order = ["超高频买方(≥500单)", "高频核心(100–499单)", "稳定复购(20–99单)", "成长试单(1–19单)", "订单数未披露"]
    fc_all = Counter(r["freq_tier"] for r in all_enriched)
    fc_dir = Counter(r["freq_tier"] for r in crm_direct)
    freq_tiers = [
        {
            "tier": t,
            "all_count": fc_all[t],
            "direct_count": fc_dir[t],
            "share_pct": f"{fc_all[t] / n_all * 100.0:.1f}%" if n_all else "-",
        }
        for t in freq_order
        if fc_all[t] > 0
    ]

    # Disclosed USD stratification (all vs direct)
    usd_order = ["千万美元级(≥$10M)", "百万美元级($1M–$10M)", "十万美元级($100K–$1M)", "十万美元以下(<$100K)", "采购额未披露"]
    uc_all = Counter(r["usd_tier"] for r in all_enriched)
    uc_dir = Counter(r["usd_tier"] for r in crm_direct)
    usd_tiers = [
        {
            "tier": t,
            "all_count": uc_all[t],
            "direct_count": uc_dir[t],
            "share_pct": f"{uc_all[t] / n_all * 100.0:.1f}%" if n_all else "-",
        }
        for t in usd_order
        if uc_all[t] > 0
    ]

    # Top co-occurring 6-digit HS codes
    hs6_dist = [
        {
            "hs6": code,
            "desc": _hs_short_desc(code),
            "label": f"{code} {_hs_short_desc(code)}",
            "all_buyers": cnt,
            "direct_buyers": hs6_direct.get(code, 0),
            "share_pct": f"{cnt / n_all * 100.0:.1f}%" if n_all else "-",
        }
        for code, cnt in hs6_all.most_common(12)
    ]

    # Top destination ports
    top_ports = [
        {"port": p, "buyer_count": c, "share_pct": f"{c / n_all * 100.0:.1f}%" if n_all else "-"}
        for p, c in port_counter.most_common(12)
    ]

    # Disclosed USD sums
    tot_usd_all = sum(r["order_amount_usd"] for r in all_enriched)
    tot_usd_direct = sum(r["order_amount_usd"] for r in crm_direct)
    disclosed_usd_n = sum(1 for r in all_enriched if r["order_amount_usd"] > 0)
    disclosed_usd_direct_n = sum(1 for r in crm_direct if r["order_amount_usd"] > 0)
    direct_active_12m = sum(1 for r in crm_direct if r["is_active_12m"])
    direct_both_contact = sum(1 for r in crm_direct if r["has_phone"] and r["has_email"])
    email_rate_uni = round(filtered_total / uni_total * 100.0, 1) if uni_total else None
    universe_scope = f"全库匹配买方总计 {uni_total:,} 家" if uni_total is not None else "全库匹配买方总量暂缺"
    filtered_scope = f"留有联系方式的买方 {filtered_total:,} 家"
    if email_rate_uni is not None:
        filtered_scope += f"（占比约 {email_rate_uni:.1f}%）"

    # Subject label
    bits = [x for x in (buyer_country, product, f"HS{hs_code}" if hs_code else "", "含邮箱" if has_email_requested else "", "含电话" if has_phone_requested else "") if x]
    query_label = "·".join(bits) if bits else "海外精准采购商"

    # 4 Executive Highlight Cards
    exec_cards: List[Dict[str, str]] = []
    if n_all > 0:
        exec_cards.append({
            "tone": "navy",
            "tag": "买方数量及联系方式",
            "title": f"列有联系方式的买方 {filtered_total:,} 家（入库 {n_all} 家）",
            "body": (
                f"「{query_label}」条件下，{universe_scope}，{filtered_scope}。"
                f"本次多页深采入库 {n_all} 家（覆盖有联系方式的买方约 {n_all / max(1, filtered_total) * 100.0:.1f}%），其中留有电话和邮箱共 {both_contact_cnt} 家（约 {both_contact_cnt / n_all * 100.0:.1f}%）。"
            ),
        })
        top_p0 = "、".join(f"「{r['buyer_name']}」" for r in crm_direct[:3])
        exec_cards.append({
            "tone": "ok",
            "tag": "终端直客筛选与货代隔离",
            "title": f"精准分离 {n_direct} 家终端直客与 {n_3pl} 家货代通道方",
            "body": (
                f"在入库 {n_all} 家提单收货人中，通过多语种物流词典自动识别出 {n_3pl} 家国际货代/3PL 通道方（约 {n_3pl / n_all * 100.0:.1f}%），"
                f"筛选出 {n_direct} 家真实终端工业/分销直客（含 P0 优先直拓 {p0_cnt} 家、P1 重点跟进 {p1_cnt} 家、能源/电气垂类直客 {energy_vertical_cnt} 家）。"
                f"代表优先标的包括 {top_p0 or '见CRM名录'}，建议先核对前两组客户的采购部门和近期需求。"
            ),
        })
        exec_cards.append({
            "tone": "accent",
            "tag": "近12月活跃度与采购体量",
            "title": f"近12月活跃买方占比约 {active_12m_cnt / n_all * 100.0:.1f}%，直客披露采购额 {_fmt_usd(tot_usd_direct)}",
            "body": (
                f"样本中近 12 个月（{cut_12m.isoformat()} 以来）仍有最新提单记录的活跃买方达 {active_12m_cnt}/{n_all} 家（终端直客中活跃 {direct_active_12m}/{n_direct} 家）；"
                f"共有 {disclosed_usd_n} 家披露历史采购额（合计 {_fmt_usd(tot_usd_all)}，其中终端直客 {disclosed_usd_direct_n} 家合计 {_fmt_usd(tot_usd_direct)}），"
                f"超高频/高频买方(≥100单)合计 {fc_all['超高频买方(≥500单)'] + fc_all['高频核心(100–499单)']} 家，建议结合最近一笔交易的日期核对后续需求。"
            ),
        })
        top_hs_txt = "、".join(f"{h['hs6']}({h['desc']},{h['direct_buyers']}家直客)" for h in hs6_dist[:4])
        top_port_txt = "、".join(f"{p['port']}({p['buyer_count']}家)" for p in top_ports[:4])
        exec_cards.append({
            "tone": "warn",
            "tag": "共现HS编码与核心目的港",
            "title": "与目标商品一同出现的机电和光储配套商品编码",
            "body": (
                f"目标采购商历史提单高频共现 6 位 HS 编码包括 {top_hs_txt or '-'}，主要欧洲/关联目的港集中在 {top_port_txt or '-'}。"
                f"建议在报价方案中采用「主推产品 + 共现高频配套件」组合报价，并提前核对欧标认证与汉堡/鹿特丹等核心港清关交期。"
            ),
        })

    # Hygiene summary
    raw_tot = sum(int(a.get("raw_count") or 0) for a in (hygiene_audits or [])) or n_all
    clean_tot = sum(int(a.get("clean_count") or 0) for a in (hygiene_audits or [])) or n_all
    dedup_tot = sum(int(a.get("dedup_removed") or 0) for a in (hygiene_audits or []))
    findings_actions = [
        {
            "问题类型": "提单货代/3PL收货人识别与终端直客筛选",
            "发现情况": f"在 {n_all} 家海外采购商样本中，检出 {n_3pl} 家（约 {n_3pl / max(1, n_all) * 100.0:.1f}%）提单收货人实为国际货代、船代或 3PL 物流通道方。",
            "处理方式": "采用多语种货代词典自动标识并分列至「货代与物流通道方」专区，避免外贸销售团队将冷启动开发精力误投向非终端采购决策方。",
        },
        {
            "问题类型": "联系方式过滤校准与全库基数对照",
            "发现情况": f"{universe_scope}，{filtered_scope}，本次多页采集有效去重后入库 {clean_tot} 家（去重 {dedup_tot} 家）。",
            "处理方式": "所有入库买方均完成联系渠道核验、近12个月活跃切分及金额/频次分层，确保 CRM 名录开箱即用。",
        },
    ]
    hygiene = {
        "raw_records": raw_tot,
        "clean_records": clean_tot,
        "dedup_removed": dedup_tot,
        "anomaly_count": n_3pl,
        "findings_and_actions": findings_actions,
        "summary_text": f"{universe_scope}，{filtered_scope}，多页采集有效入库 {clean_tot} 家，分离 {n_3pl} 家货代通道方并筛选 {n_direct} 家终端直客进入 P0–P2 CRM 分层。",
    }

    filter_desc = "、".join(
        x for x in (
            f"商品关键词「{product}」" if product else "",
            f"目标国家「{buyer_country}」" if buyer_country else "",
            f"HS编码「{hs_code}」" if hs_code else "",
            "筛选含联系邮箱" if has_email_requested else "",
            "筛选含联系电话" if has_phone_requested else "",
            f"贸易规模「{trade_rank}」" if trade_rank else "",
        ) if x
    ) or "全球海外采购商精准检索"

    attn_points = [
        "公开性边界：基于全球公开提单与海关贸易记录聚合形成，未披露金额的航线/国家提单标记为“-”，不作人工估算补齐。",
        "货代与直客分离：全球提单收货人常含国际货代或 3PL 物流商；系统已通过多语种规则自动分离货代通道方，但部分综合贸易集团建议开发前二次核验官网主营业务。",
        "CRM 优先级口径：P0/P1/P2 拓客评分（满分 100）综合近12个月活跃度、留有电话和邮箱、历史订单频次、已披露采购额及能源/机电垂类相关性推算，供销售排期参考。",
        "多国分布说明：部分欧洲大型分销商跨多国清关（同时涉及德国及周边欧洲港口），名录中完整保留其全部涉足目的国与主要目的港。",
    ]
    caliber_formal = {
        "data_scope": (
            f"检索条件为「{filter_desc}」。{universe_scope}，{filtered_scope}，"
            f"本次多页采集入库 {n_all} 家（含终端直客 {n_direct} 家、货代通道方 {n_3pl} 家），活跃切分窗口为近12个月（{cut_12m.isoformat()} 至今）。"
        ),
        "reference_basis": "全球公开海关提单买方检索记录、历史订单频次、已披露采购金额、最新交易日期、联系渠道标识及共现 6 位 HS 编码。",
        "attention_points": attn_points,
        "attention_text": " ".join(f"{i}. {pt}" for i, pt in enumerate(attn_points, start=1)),
    }

    # 4 Charts
    tier_pie_data = [
        {"name": "P0 优先直拓", "value": p0_cnt},
        {"name": "P1 重点跟进", "value": p1_cnt},
        {"name": "P2 培育跟进", "value": p2_cnt},
        {"name": "货代/物流通道方", "value": n_3pl},
    ]
    tier_pie_data = [x for x in tier_pie_data if x["value"] > 0]

    hs_top10 = list(reversed(hs6_dist[:10]))
    charts = {
        "tier_pie": {"type": "pie", "donut": True, "data": tier_pie_data},
        "freq_bar": {
            "type": "bar",
            "orient": "v",
            "names": [x["tier"].split("(")[0] for x in freq_tiers],
            "series": [
                {"name": "全部入库买方", "data": [x["all_count"] for x in freq_tiers]},
                {"name": "终端直客(已剔除货代)", "data": [x["direct_count"] for x in freq_tiers]},
            ],
            "show_labels": True,
        },
        "usd_bar": {
            "type": "bar",
            "orient": "v",
            "names": [x["tier"].split("(")[0] for x in usd_tiers],
            "series": [
                {"name": "全部入库买方", "data": [x["all_count"] for x in usd_tiers]},
                {"name": "终端直客", "data": [x["direct_count"] for x in usd_tiers]},
            ],
            "show_labels": True,
        },
        "hs_hbar": {
            "type": "bar",
            "orient": "h",
            "names": [h["label"][:20] for h in hs_top10],
            "series": [
                {"name": "终端直客覆盖", "data": [h["direct_buyers"] for h in hs_top10]},
                {"name": "全部样本覆盖", "data": [h["all_buyers"] for h in hs_top10]},
            ],
            "show_labels": True,
        },
    }

    return {
        "subject_name": query_label,
        "filters": {
            "product": product or "-",
            "buyer_country": buyer_country or "-",
            "hs_code": hs_code or "-",
            "has_email": bool(has_email_requested),
            "has_phone": bool(has_phone_requested),
            "trade_rank": trade_rank or "-",
            "cutoff_12m": cut_12m.isoformat(),
        },
        "kpis": {
            "universe_total": uni_total,
            "filtered_total": filtered_total,
            "email_rate_universe_pct": email_rate_uni,
            "sample_count": n_all,
            "direct_count": n_direct,
            "logistics_3pl_count": n_3pl,
            "p0_count": p0_cnt,
            "p1_count": p1_cnt,
            "p2_count": p2_cnt,
            "energy_vertical_count": energy_vertical_cnt,
            "active_12m_count": active_12m_cnt,
            "direct_active_12m_count": direct_active_12m,
            "active_12m_pct": round(active_12m_cnt / max(1, n_all) * 100.0, 1),
            "both_contact_count": both_contact_cnt,
            "direct_both_contact_count": direct_both_contact,
            "email_only_count": email_only_cnt,
            "phone_only_count": phone_only_cnt,
            "no_contact_count": no_contact_cnt,
            "disclosed_usd_count": disclosed_usd_n,
            "total_usd_all_display": _fmt_usd(tot_usd_all),
            "total_usd_direct_display": _fmt_usd(tot_usd_direct),
        },
        "freq_tiers": freq_tiers,
        "usd_tiers": usd_tiers,
        "hs6_dist": hs6_dist,
        "top_ports": top_ports,
        "crm_direct": crm_direct,
        "crm_logistics": crm_logistics,
        "all_buyers": all_enriched,
        "executive_highlights": exec_cards,
        "charts": charts,
        "data_hygiene": hygiene,
        "caliber_formal": caliber_formal,
        "dry_run": dry_run,
    }
