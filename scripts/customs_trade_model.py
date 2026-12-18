#!/usr/bin/env python3
"""Domain data model for customs-skill deliverables (Trade Workbook & Board HTML)."""
from __future__ import annotations

import datetime as dt
import re
from collections import Counter
from decimal import Decimal, InvalidOperation
from typing import Any, Dict, List, Mapping


def format_source_ratio(value: Any) -> str:
    """Trade subsidiaries use fractions up to one and percentage points above one."""
    text = _text(value)
    if "%" in text or text == "-":
        return text
    try:
        ratio = Decimal(text)
    except InvalidOperation:
        return text
    if not ratio.is_finite():
        return "-"
    if abs(ratio) <= 1:
        ratio *= 100
    return f"{format(ratio.normalize(), 'f')}%"


def _num(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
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


def _is_undisclosed_country(name: Any) -> bool:
    s = str(name or "").strip()
    return s in ("", "-", "未知", "未披露") or s.startswith("未披露目的国")


def _compute_hhi(values: List[float]) -> float:
    """Compute Herfindahl-Hirschman Index on a 0..10000 scale from positive shares."""
    pos = [v for v in values if v > 0]
    tot = sum(pos)
    if tot <= 0:
        return 0.0
    return round(sum((v / tot * 100.0) ** 2 for v in pos), 1)


def _flag_bool(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val > 0
    s = str(val or "").strip().lower()
    return s in ("1", "true", "yes", "有", "是")


def _parse_import_trends(raw: Any) -> List[Dict[str, Any]]:
    if not isinstance(raw, Mapping):
        return []
    items = []
    for k in ("importTrend", "resultList", "trendList", "list", "items", "data"):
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


def _str_list(val: Any) -> List[str]:
    if isinstance(val, list):
        out: List[str] = []
        for x in val:
            s = _text(x, "")
            if s and s != "-" and s not in out:
                out.append(s)
        return out
    s = _text(val, "")
    if not s or s == "-":
        return []
    return [p.strip() for p in re.split(r"[,，、;；]+", s) if p.strip()]


def _parse_overseas_buyers(raw: Any) -> List[Dict[str, Any]]:
    if isinstance(raw, list):
        items = raw
    elif isinstance(raw, Mapping):
        items = []
        for k in ("resultList", "buyerList", "list", "items", "data"):
            if isinstance(raw.get(k), list):
                items = raw[k]
                break
    else:
        return []
    out: List[Dict[str, Any]] = []
    for item in items:
        if not isinstance(item, Mapping):
            continue
        countries = _str_list(item.get("destCountries")) or _str_list(
            item.get("buyerCountry") or item.get("country") or item.get("destCountry") or item.get("所在国家/地区")
        )
        primary_country = countries[0] if countries else "国别未披露"
        country_display = "、".join(countries[:3]) if countries else "-"

        ports = _str_list(item.get("destPorts") or item.get("主要目的港"))
        ports_display = "、".join(ports[:3]) if ports else "-"

        products_list = _str_list(item.get("tradeProducts")) or _str_list(
            item.get("productName") or item.get("goodsDesc") or item.get("采购产品")
        )
        product_display = "；".join(p[:65] for p in products_list[:2]) if products_list else "-"

        hs_list = _str_list(item.get("hsCodes")) or _str_list(item.get("hsCode") or item.get("HS 编码"))
        hs_display = "、".join(hs_list[:5]) if hs_list else "-"

        cnt_num = _num(item.get("orderCount") if item.get("orderCount") is not None else (item.get("tradeCount") or item.get("count") or item.get("交易次数") or item.get("历史订单数")))
        amt_num = _num(item.get("orderAmount") if item.get("orderAmount") is not None else item.get("披露采购额(美元)"))
        rank_pct = _num(item.get("orderCountRankPercent") if item.get("orderCountRankPercent") is not None else item.get("活跃排位(%)"))

        has_phone = _flag_bool(item.get("hasPhone") if item.get("hasPhone") is not None else item.get("有电话"))
        has_email = _flag_bool(item.get("hasEmail") if item.get("hasEmail") is not None else item.get("有邮箱"))
        if has_phone and has_email:
            contact_label = "电话+邮箱"
        elif has_phone:
            contact_label = "有电话"
        elif has_email:
            contact_label = "有邮箱"
        else:
            contact_label = "待补采"

        amt_display = f"${amt_num:,.2f}" if (amt_num is not None and amt_num > 0) else "-"
        rank_display = f"前 {rank_pct:.1f}%" if rank_pct is not None else "-"
        latest_raw = item.get("latestTradeTime") or item.get("latestTradeDate") or item.get("tradeDate") or item.get("最近交易日期")
        buyer_name = _text(item.get("buyerName") or item.get("enterpriseName") or item.get("name") or item.get("采购商名称"))
        if buyer_name == "-":
            continue
        out.append({
            "buyer_name": buyer_name,
            "country": primary_country,
            "countries": countries,
            "country_display": country_display,
            "ports": ports,
            "ports_display": ports_display,
            "product": product_display,
            "products_list": products_list[:5],
            "hs_code": hs_display,
            "hs_codes": hs_list[:10],
            "order_count": int(cnt_num) if cnt_num is not None else 0,
            "trade_count": str(int(cnt_num)) if cnt_num is not None else "-",
            "order_amount_usd": float(amt_num) if (amt_num is not None and amt_num > 0) else 0.0,
            "order_amount_display": amt_display,
            "rank_pct": rank_pct,
            "rank_display": rank_display,
            "latest_date": _text(latest_raw),
            "has_phone": has_phone,
            "has_email": has_email,
            "contact_label": contact_label,
        })
    return out


def _buyer_freq_tier(order_count: int) -> str:
    if order_count >= 100:
        return "高频大买家(≥100单)"
    if order_count >= 20:
        return "稳定采购商(20–99单)"
    if order_count >= 5:
        return "成长采购商(5–19单)"
    if order_count >= 1:
        return "小额试单(1–4单)"
    return "订单数未披露"


def _build_overseas_buyers_model(payload: Mapping[str, Any], *, dry_run: bool) -> Dict[str, Any]:
    subject = dict(payload.get("subject") or {})
    core = dict(payload.get("core_analysis") or {})
    ds = dict(payload.get("data_source") or {})

    subject_name = _text(subject.get("enterprise") or subject.get("keywords") or subject.get("match_raw"), "海外采购商开发检索")
    raw_buyers = core.get("overseas_buyers_raw") or core.get("overseas_buyers_ext") or core.get("overseas_buyers_directory") or []
    buyers = _parse_overseas_buyers(raw_buyers)
    buyers.sort(key=lambda b: (-b["order_count"], -b["order_amount_usd"], b["buyer_name"]))

    total_matches = _num(subject.get("total_matches"))
    if total_matches is None and isinstance(raw_buyers, Mapping):
        total_matches = _num(raw_buyers.get("total"))
    total_matches_int = int(total_matches) if total_matches is not None else None
    total_display = f"{total_matches_int:,} 家" if total_matches_int is not None else "待核实"
    scope_total_text = f"检索命中 {total_display}" if total_matches_int is not None else "当前缺少可合并的买方总量"

    # Country distribution (non-overlapping by primary country)
    by_country: Dict[str, List[Dict[str, Any]]] = {}
    for b in buyers:
        by_country.setdefault(b["country"], []).append(b)
    buyer_country_dist: List[Dict[str, Any]] = []
    n_buyers = len(buyers)
    for country, rows in sorted(by_country.items(), key=lambda kv: (-len(kv[1]), -sum(r["order_count"] for r in kv[1]))):
        cnt = len(rows)
        orders_sum = sum(r["order_count"] for r in rows)
        usd_sum = sum(r["order_amount_usd"] for r in rows)
        freq20 = sum(1 for r in rows if r["order_count"] >= 20)
        contact_n = sum(1 for r in rows if r["has_phone"] or r["has_email"])
        buyer_country_dist.append({
            "country": country,
            "buyer_count": cnt,
            "share_pct": f"{cnt / n_buyers * 100:.1f}%" if n_buyers else "-",
            "orders_sum": orders_sum,
            "amount_usd": round(usd_sum, 2),
            "amount_display": f"${usd_sum / 1e6:.2f}M" if usd_sum >= 1e6 else (f"${usd_sum:,.0f}" if usd_sum > 0 else "-"),
            "freq20_count": freq20,
            "contact_count": contact_n,
        })

    # Purchase frequency tiers
    tier_order = [
        "高频大买家(≥100单)",
        "稳定采购商(20–99单)",
        "成长采购商(5–19单)",
        "小额试单(1–4单)",
        "订单数未披露",
    ]
    tier_counter = Counter(_buyer_freq_tier(b["order_count"]) for b in buyers)
    buyer_scale_tiers = [
        {
            "tier": t,
            "count": tier_counter[t],
            "share_pct": f"{tier_counter[t] / n_buyers * 100:.1f}%" if n_buyers else "-",
        }
        for t in tier_order
        if tier_counter[t] > 0
    ]

    # Contact availability breakdown
    phone_only = sum(1 for b in buyers if b["has_phone"] and not b["has_email"])
    email_only = sum(1 for b in buyers if b["has_email"] and not b["has_phone"])
    both_contact = sum(1 for b in buyers if b["has_phone"] and b["has_email"])
    no_contact = sum(1 for b in buyers if not b["has_phone"] and not b["has_email"])
    any_contact = phone_only + email_only + both_contact
    contact_rate = (any_contact / n_buyers * 100.0) if n_buyers else 0.0
    contact_summary = {
        "total": n_buyers,
        "with_phone": phone_only + both_contact,
        "with_email": email_only + both_contact,
        "with_both": both_contact,
        "phone_only": phone_only,
        "email_only": email_only,
        "with_any": any_contact,
        "without_contact": no_contact,
        "contact_rate_pct": f"{contact_rate:.1f}%",
        "breakdown": [
            {"label": "电话+邮箱双触达", "count": both_contact},
            {"label": "仅含联系电话", "count": phone_only},
            {"label": "仅含联系邮箱", "count": email_only},
            {"label": "暂无联系方式标识", "count": no_contact},
        ],
    }

    # Purchase volume & frequency stats
    order_nums = sorted(b["order_count"] for b in buyers if b["order_count"] > 0)
    usd_nums = sorted(b["order_amount_usd"] for b in buyers if b["order_amount_usd"] > 0)
    total_orders = sum(order_nums)
    total_usd = sum(usd_nums)
    med_orders = order_nums[len(order_nums) // 2] if order_nums else 0
    med_usd = usd_nums[len(usd_nums) // 2] if usd_nums else 0.0
    freq20_total = sum(1 for b in buyers if b["order_count"] >= 20)
    repeat_total = sum(1 for b in buyers if b["order_count"] >= 2)

    # Top HS codes across discovered buyers (group by 4-digit or 6-digit prefix)
    hs_counter: Counter[str] = Counter()
    for b in buyers:
        seen_hs: set[str] = set()
        for code in b["hs_codes"]:
            prefix = re.sub(r"\D", "", code)[:6]
            if len(prefix) >= 4 and prefix not in seen_hs:
                seen_hs.add(prefix)
                hs_counter[prefix] += 1
    buyer_hs_dist = [
        {"hs_code": code, "buyer_count": cnt, "share_pct": f"{cnt / n_buyers * 100:.1f}%" if n_buyers else "-"}
        for code, cnt in hs_counter.most_common(12)
    ]

    disclosures: List[str] = [
        f"本次海外采购商开发{scope_total_text}，当前纳入分析与开发名录共 {n_buyers} 家样本；金额单位为美元，仅汇总已披露采购额的样本买方。",
        "多目的国采购商按主目的国归类用于国别占比统计（确保占比不重叠），全量涉足国家与目的港完整保留在开发名录明细中。",
    ]
    if subject.get("product") and any("\u4e00" <= ch <= "\u9fff" for ch in str(subject.get("product"))):
        disclosures.append("提示：海关提单商品描述以英文为主，中文商品关键词覆盖量通常低于英文关键词或 HS 编码检索，建议搭配英文品名或 4–6 位 HS 编码进一步扩样。")
    if dry_run or ds.get("dry_run"):
        disclosures.append("当前为演练样例数据，正式客户开发名录请执行实时采集获取。")

    usd_kpi = f"${total_usd / 1e6:.2f}M" if total_usd >= 1e6 else (f"${total_usd:,.0f}" if total_usd > 0 else "-")
    kpis = [
        {"label": "海外采购商总量", "value": total_display, "hint": "当前检索条件下公开提单库匹配买方总数"},
        {"label": "纳入分析名录", "value": f"{n_buyers} 家", "hint": f"覆盖 {len(buyer_country_dist)} 个目的国/地区"},
        {"label": "高频稳定买方(≥20单)", "value": f"{freq20_total} 家", "hint": f"占比约 {freq20_total / n_buyers * 100:.1f}%；中位订单 {med_orders} 笔" if n_buyers else "按历史订单频次分层"},
        {"label": "可触达联系方式", "value": f"{any_contact} 家（{contact_rate:.1f}%）", "hint": f"含电话 {contact_summary['with_phone']} 家 / 含邮箱 {contact_summary['with_email']} 家"},
        {"label": "样本披露采购额", "value": usd_kpi, "hint": f"{len(usd_nums)} 家买方披露金额，中位额 ${med_usd:,.0f}" if usd_nums else "当前样本未披露采购金额"},
    ]

    return {
        "mode": "overseas_buyers",
        "subject_name": subject_name,
        "query_filters": {
            "product": _text(subject.get("product")),
            "hs_code": _text(subject.get("hs_code")),
            "buyer_country": _text(subject.get("buyer_country")),
            "with_contact": bool(subject.get("with_contact")),
            "trade_period": _text(subject.get("trade_period")),
            "sampled_hs_codes": list(subject.get("sampled_hs_codes") or []),
        },
        "generated_at": _text(ds.get("generated_at")),
        "dry_run": bool(dry_run or ds.get("dry_run")),
        "total_matches": total_matches_int,
        "kpis": kpis,
        "overseas_buyers": buyers,
        "buyer_country_dist": buyer_country_dist,
        "buyer_scale_tiers": buyer_scale_tiers,
        "contact_summary": contact_summary,
        "buyer_hs_dist": buyer_hs_dist,
        "buyer_stats": {
            "total_matches": total_matches_int,
            "sample_count": n_buyers,
            "country_count": len(buyer_country_dist),
            "total_orders": total_orders,
            "median_orders": med_orders,
            "total_usd": round(total_usd, 2),
            "median_usd": round(med_usd, 2),
            "disclosed_usd_count": len(usd_nums),
            "freq20_count": freq20_total,
            "repeat_count": repeat_total,
        },
        "export_trends": [],
        "import_trends": [],
        "yearly_trade": [],
        "hs_specific": [],
        "hs_unclassified": [],
        "hs_all": [],
        "regions": [],
        "certs": [],
        "recruitment_kv": [],
        "subsidiary_trade": {},
        "metrics": [dict(r) for r in (payload.get("metrics") or []) if isinstance(r, Mapping)],
        "insights": [dict(r) for r in (payload.get("insights") or []) if isinstance(r, Mapping)],
        "disclosures": disclosures,
    }


def build_customs_trade_model(payload: Mapping[str, Any], *, dry_run: bool = False) -> Dict[str, Any]:
    """Build normalized Export/Import Trends, HS Structure, Destination Regions, Certs, Buyers & Subsidiary model."""
    subject = dict(payload.get("subject") or {})
    if subject.get("mode") == "overseas_buyers":
        return _build_overseas_buyers_model(payload, dry_run=dry_run)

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
    sub_trade = dict(core.get("subsidiary_trade") or {}) if isinstance(core.get("subsidiary_trade"), Mapping) else {}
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
            "entity_owner": "母公司本级",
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
            "entity_owner": "母公司本级",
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

    # Combine export + import by year (parent level only)
    imp_by_yr = {r["year"]: r for r in imp_trends}
    all_yrs = sorted({r["year"] for r in export_trends} | set(imp_by_yr))
    exp_by_yr = {r["year"]: r for r in export_trends}
    yearly_trade = []
    for yr in all_yrs:
        er = exp_by_yr.get(yr, {})
        ir = imp_by_yr.get(yr, {})
        yearly_trade.append({
            "entity_owner": "母公司本级",
            "year": yr,
            "note": "当前未完整年度(YTD)" if yr == current_year else "已返回年度",
            "export_usd": er.get("amount_display", "-"),
            "export_orders": er.get("orders_display", "-"),
            "import_usd": ir.get("import_amount_display", "-"),
            "import_orders": ir.get("import_orders_display", "-"),
        })

    disclosures: List[str] = [
        "出口/进口金额按已获取年度汇总展示，可能含当年未完整年度(YTD)，不保证序列连续且不等于海关全量统计。",
    ]
    if sub_trade.get("subsidiaries_checked"):
        disclosures.append(
            "母公司本级与核心外贸/供应链子公司报关记录按「所属主体」分列展示，不作未去重直接加总，避免集团内部转口或代报关重复计入。"
        )
    if years_seen and len(years_seen) >= 2:
        gaps = [str(y) for y in range(min(years_seen), max(years_seen) + 1) if y not in years_seen]
        if gaps:
            disclosures.append(f"出口年度序列存在缺年：{'、'.join(gaps)}（未插值补齐）。")
    if hs_unclassified:
        disclosures.append(f"存在 {len(hs_unclassified)} 条“其他/未分类”HS 记录，已与具体 HS 编码分表列示，不作为核心具体品类。")
    if dry_run or ds.get("dry_run"):
        disclosures.append("当前为演练样例输出，实时外贸记录请通过正式采集获取。")

    total_exp_usd = sum(r["amount_usd"] for r in export_trends)
    kpis = [
        {"label": "已获取出口年度", "value": f"{len(export_trends)} 年", "hint": "母公司本级不保证年份连续，含当年 YTD 口径提示"},
        {"label": "已获取出口额合计", "value": f"${total_exp_usd/1e6:.2f}M" if total_exp_usd >= 1e6 else (f"${total_exp_usd:,.0f}" if total_exp_usd > 0 else "-"), "hint": "母公司本级美元合计，不等同海关全量"},
        {"label": "具体 HS 编码数", "value": str(len(hs_specific)), "hint": f"另有未分类桶 {len(hs_unclassified)} 条" if hs_unclassified else "不含其他/未分类桶"},
        {"label": "纳入地区 / 海外买家", "value": f"{len(regions)} 国 / {len(buyers)} 买方", "hint": "当前响应国家样本与扩展采购商线索"},
        {"label": "海外合规认证数", "value": str(len(certs)), "hint": "CE / FCC / RoHS / UL / PSE 等资质记录"},
    ]
    if sub_trade.get("subsidiaries_checked"):
        active_subs = [s for s in sub_trade["subsidiaries_checked"] if s.get("has_trade_data")]
        kpis.append({
            "label": "核心外贸子公司分列",
            "value": f"{len(active_subs)}/{len(sub_trade['subsidiaries_checked'])} 家有单",
            "hint": "与母公司本级分列展示，不作未去重直接加总",
        })

    return {
        "mode": "enterprise",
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
        "subsidiary_trade": sub_trade,
        "metrics": metrics,
        "insights": insights,
        "disclosures": disclosures,
    }
