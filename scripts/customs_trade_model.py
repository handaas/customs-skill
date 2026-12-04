#!/usr/bin/env python3
"""Domain data model for customs-skill deliverables (5-Sheet Trade Workbook & Export/Import Board HTML)."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping


def _num(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    text = str(val).replace(",", "").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", text)
    if not m:
        return None
    try:
        return float(m.group(0))
    except ValueError:
        return None


def _text(val: Any, default: str = "-") -> str:
    if val is None:
        return default
    t = " ".join(str(val).split())
    return t if t else default


def _is_unclassified_hs(code: Any) -> bool:
    txt = str(code or "").strip()
    return txt in ("", "-", "其他", "其它") or "未分类" in txt


def _parse_import_trends(raw: Any) -> List[Dict[str, Any]]:
    if not isinstance(raw, Mapping):
        return []
    items = []
    for k in ("resultList", "trendList", "list", "items", "data"):
        if isinstance(raw.get(k), list):
            items = raw[k]
            break
    out: List[Dict[str, Any]] = []
    for item in items:
        if not isinstance(item, Mapping):
            continue
        yr = _text(item.get("year") or item.get("tradeYear") or item.get("年份"))
        amt = _num(item.get("amount") or item.get("importAmount") or item.get("金额(美元)"))
        cnt = _num(item.get("count") or item.get("orderCount") or item.get("订单数量"))
        out.append({
            "year": yr,
            "import_amount_usd": amt if amt is not None else 0.0,
            "import_amount_display": _text(item.get("amount") or item.get("importAmount") or item.get("金额(美元)")),
            "import_orders": int(cnt) if cnt is not None else 0,
            "import_orders_display": _text(item.get("count") or item.get("orderCount") or item.get("订单数量")),
        })
    return sorted(out, key=lambda r: r["year"])


def _parse_overseas_buyers(raw: Any) -> List[Dict[str, Any]]:
    if not isinstance(raw, Mapping):
        return []
    items = []
    for k in ("resultList", "buyerList", "list", "items", "data"):
        if isinstance(raw.get(k), list):
            items = raw[k]
            break
    out: List[Dict[str, Any]] = []
    for item in items:
        if not isinstance(item, Mapping):
            continue
        out.append({
            "buyer_name": _text(item.get("buyerName") or item.get("enterpriseName") or item.get("name")),
            "country": _text(item.get("buyerCountry") or item.get("country") or item.get("destCountry")),
            "product": _text(item.get("productName") or item.get("goodsDesc")),
            "hs_code": _text(item.get("hsCode") or item.get("hsCodes")),
            "trade_count": _text(item.get("tradeCount") or item.get("orderCount") or item.get("count")),
            "latest_date": _text(item.get("latestTradeDate") or item.get("tradeDate")),
        })
    return out


def build_customs_trade_model(payload: Mapping[str, Any], *, dry_run: bool = False) -> Dict[str, Any]:
    """Build normalized Export/Import Trends, HS Structure, Destination Regions, Certs & Buyers model."""
    subject = dict(payload.get("subject") or {})
    core = dict(payload.get("core_analysis") or {})
    ds = dict(payload.get("data_source") or {})

    subject_name = _text(subject.get("enterprise") or subject.get("match_raw"), "目标企业")
    exp_raw = [dict(r) for r in (core.get("export_trends") or []) if isinstance(r, Mapping)]
    hs_raw = [dict(r) for r in (core.get("export_product_trends") or []) if isinstance(r, Mapping)]
    reg_raw = [dict(r) for r in (core.get("order_regions") or []) if isinstance(r, Mapping)]
    certs_raw = [dict(r) for r in (core.get("overseas_certs") or []) if isinstance(r, Mapping)]
    recruit_kv = dict(core.get("recruitment_profile") or {}) if isinstance(core.get("recruitment_profile"), Mapping) else {}
    imp_trends = _parse_import_trends(core.get("import_trends_ext"))
    buyers = _parse_overseas_buyers(core.get("overseas_buyers_ext"))
    metrics = [dict(r) for r in (payload.get("metrics") or []) if isinstance(r, Mapping)]
    insights = [dict(r) for r in (payload.get("insights") or []) if isinstance(r, Mapping)]

    current_year = str(dt.datetime.now().year)
    export_trends = []
    years_seen: List[int] = []
    for r in exp_raw:
        yr = _text(r.get("年份"))
        if yr.isdigit():
            years_seen.append(int(yr))
        amt = _num(r.get("出口金额(美元)"))
        cnt = _num(r.get("订单数量"))
        export_trends.append({
            "year": yr,
            "is_ytd": yr == current_year,
            "amount_usd": amt if amt is not None else 0.0,
            "amount_display": _text(r.get("出口金额(美元)")),
            "orders": int(cnt) if cnt is not None else 0,
            "orders_display": _text(r.get("订单数量")),
        })
    export_trends.sort(key=lambda x: x["year"])

    hs_specific: List[Dict[str, Any]] = []
    hs_unclassified: List[Dict[str, Any]] = []
    for r in hs_raw:
        code = _text(r.get("HS 商品编码"))
        orders = _num(r.get("订单数量"))
        row = {
            "hs_code": code,
            "orders": int(orders) if orders is not None else 0,
            "orders_display": _text(r.get("订单数量")),
            "is_unclassified": _is_unclassified_hs(code),
        }
        if row["is_unclassified"]:
            hs_unclassified.append(row)
        else:
            hs_specific.append(row)

    regions: List[Dict[str, Any]] = []
    for r in reg_raw:
        orders = _num(r.get("订单数"))
        amt = _num(r.get("金额(美元)"))
        wt = _num(r.get("净重(千克)"))
        regions.append({
            "country": _text(r.get("国家/地区")),
            "orders": int(orders) if orders is not None else 0,
            "orders_display": _text(r.get("订单数")),
            "amount_usd": amt if amt is not None else 0.0,
            "amount_display": _text(r.get("金额(美元)")),
            "weight_display": _text(r.get("净重(千克)")),
            "weight_kg": wt if wt is not None else 0.0,
        })

    certs: List[Dict[str, Any]] = []
    for c in certs_raw:
        certs.append({
            "cert_type": _text(c.get("认证类别")),
            "domain": _text(c.get("认证领域")),
            "cert_id": _text(c.get("证书号")),
            "product": _text(c.get("产品名称")),
        })

    # Combine export + import by year
    imp_by_yr = {r["year"]: r for r in imp_trends}
    all_yrs = sorted({r["year"] for r in export_trends} | set(imp_by_yr))
    exp_by_yr = {r["year"]: r for r in export_trends}
    yearly_trade = []
    for yr in all_yrs:
        er = exp_by_yr.get(yr, {})
        ir = imp_by_yr.get(yr, {})
        yearly_trade.append({
            "year": yr,
            "note": "当前未完整年度(YTD)" if yr == current_year else "已返回年度",
            "export_usd": er.get("amount_display", "-"),
            "export_orders": er.get("orders_display", "-"),
            "import_usd": ir.get("import_amount_display", "-"),
            "import_orders": ir.get("import_orders_display", "-"),
        })

    disclosures: List[str] = [
        "出口/进口金额按已返回年度汇总展示，可能含当年未完整年度(YTD)，不保证序列连续且不等于海关全量统计。",
    ]
    if years_seen and len(years_seen) >= 2:
        gaps = [str(y) for y in range(min(years_seen), max(years_seen) + 1) if y not in years_seen]
        if gaps:
            disclosures.append(f"出口年度序列存在缺年：{'、'.join(gaps)}（未插值补齐）。")
    if hs_unclassified:
        disclosures.append(f"存在 {len(hs_unclassified)} 条“其他/未分类”HS 记录，已与具体 HS 编码分表列示，禁止作为核心具体品类。")
    if dry_run or ds.get("dry_run"):
        disclosures.append("当前为 dry-run 样例输出，海外采购商精确名单与进口扩展接口需通过实测调用获取。")

    total_exp_usd = sum(r["amount_usd"] for r in export_trends)
    kpis = [
        {"label": "已返回出口年度", "value": f"{len(export_trends)} 年", "hint": "不保证年份连续，含当年 YTD 口径提示"},
        {"label": "已返回出口额合计", "value": f"${total_exp_usd/1e6:.2f}M" if total_exp_usd >= 1e6 else (f"${total_exp_usd:,.0f}" if total_exp_usd > 0 else "-"), "hint": "已返回年度美元合计，不等同海关全量"},
        {"label": "具体 HS 编码数", "value": str(len(hs_specific)), "hint": f"另有未分类桶 {len(hs_unclassified)} 条" if hs_unclassified else "不含其他/未分类桶"},
        {"label": "纳入地区 / 海外买家", "value": f"{len(regions)} 国 / {len(buyers)} 买方", "hint": "当前响应国家样本与扩展采购商线索"},
        {"label": "海外合规认证数", "value": str(len(certs)), "hint": "CE / FCC / RoHS / UL / PSE 等资质记录"},
    ]

    return {
        "subject_name": subject_name,
        "generated_at": _text(ds.get("generated_at")),
        "dry_run": bool(dry_run or ds.get("dry_run")),
        "kpis": kpis,
        "export_trends": export_trends,
        "import_trends": imp_trends,
        "yearly_trade": yearly_trade,
        "hs_specific": hs_specific,
        "hs_unclassified": hs_unclassified,
        "hs_all": hs_specific + hs_unclassified,
        "regions": regions,
        "certs": certs,
        "overseas_buyers": buyers,
        "recruitment_kv": [{"label": k, "value": _text(v)} for k, v in recruit_kv.items()],
        "metrics": metrics,
        "insights": insights,
        "disclosures": disclosures,
    }
