#!/usr/bin/env python3
"""Trade balance, market/HS CR3 dependency, buyer prospecting, subsidiary trade & compliance forensics for customs-skill."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Optional


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _int(v: Any) -> int:
    m = re.search(r"\d+", str(v or "").replace(",", ""))
    return int(m.group(0)) if m else 0


def _build_overseas_buyers_forensics(trade_model: Mapping[str, Any], *, dry_run: bool) -> Dict[str, Any]:
    buyers = list(trade_model.get("overseas_buyers") or [])
    country_dist = list(trade_model.get("buyer_country_dist") or [])
    scale_tiers = list(trade_model.get("buyer_scale_tiers") or [])
    contact_sum = dict(trade_model.get("contact_summary") or {})
    hs_dist = list(trade_model.get("buyer_hs_dist") or [])
    stats = dict(trade_model.get("buyer_stats") or {})
    n_buyers = len(buyers)

    dependency_analysis: List[Dict[str, str]] = []
    market_cr3_text = "-"
    if country_dist and n_buyers > 0:
        top1 = country_dist[0]
        top1_pct = top1["buyer_count"] / n_buyers * 100.0
        cr3_pct = sum(c["buyer_count"] for c in country_dist[:3]) / n_buyers * 100.0
        market_cr3_text = f"约 {cr3_pct:.1f}%（推算）"
        top_names = "、".join(c["country"] for c in country_dist[:3])
        risk_lvl = "高度集中" if top1_pct >= 50 else ("区域较集中" if cr3_pct >= 70 else "多国分散")
        dependency_analysis.append({
            "dimension": "目标采购商国别分布集中度",
            "metric_value": f"Top1({top1['country']}) 约 {top1_pct:.1f}% ｜ CR3({top_names}) 约 {cr3_pct:.1f}%（推算）",
            "risk_level": risk_lvl,
            "note": f"基于本次入库 {n_buyers} 家海外采购商主目的国统计，覆盖 {len(country_dist)} 个国家/地区",
        })

    if scale_tiers and n_buyers > 0:
        freq20 = int(stats.get("freq20_count") or 0)
        freq20_pct = freq20 / n_buyers * 100.0
        med_orders = int(stats.get("median_orders") or 0)
        tot_usd = float(stats.get("total_usd") or 0.0)
        usd_txt = f"，样本披露采购额合计 ${tot_usd / 1e6:.2f}M" if tot_usd >= 1e6 else (f"，样本披露采购额合计 ${tot_usd:,.0f}" if tot_usd > 0 else "")
        dependency_analysis.append({
            "dimension": "海外买方采购频次与规模分层",
            "metric_value": f"高频稳定买方(≥20单) {freq20} 家（占比约 {freq20_pct:.1f}%）｜中位订单 {med_orders} 笔{usd_txt}",
            "risk_level": "稳定复购占比高" if freq20_pct >= 40 else "成长与试单为主",
            "note": f"本次样本 {n_buyers:,} 家；优先对接高频稳定与近期仍有提单活跃的买方",
        })

    any_c = int(contact_sum.get("with_any") or 0)
    with_p = int(contact_sum.get("with_phone") or 0)
    with_e = int(contact_sum.get("with_email") or 0)
    c_rate = (any_c / n_buyers * 100.0) if n_buyers else 0.0
    if n_buyers > 0:
        dependency_analysis.append({
            "dimension": "有联系方式联系方式覆盖率",
            "metric_value": f"有联系方式 {any_c}/{n_buyers} 家（约 {c_rate:.1f}%）｜含电话 {with_p} 家、含邮箱 {with_e} 家",
            "risk_level": "联系方式较完整" if c_rate >= 50 else ("部分留有联系方式" if c_rate > 0 else "需补充寻源"),
            "note": "同时留有电话和邮箱的高频采购商可优先进入首轮外贸开发清单",
        })

    hs_cr3_text = "-"
    if hs_dist and n_buyers > 0:
        top_hs = "、".join(f"{h['hs_code']}({h['buyer_count']}家)" for h in hs_dist[:3])
        hs_cr3_text = f"Top1({hs_dist[0]['hs_code']}) 覆盖 {hs_dist[0]['share_pct']}"
        dependency_analysis.append({
            "dimension": "关联 HS 编码聚类特征",
            "metric_value": f"高频共现 HS 前缀：{top_hs}",
            "risk_level": "多品类配套采购",
            "note": "反映目标采购商除核心查询品类外的配套采购清单，有助于交叉报价与组合开发",
        })

    buyer_clustering = [
        {
            "country": c["country"],
            "buyer_count": c["buyer_count"],
            "repeat_buyers": c["freq20_count"],
            "note": f"占比 {c['share_pct']}；含联系方式 {c['contact_count']} 家；样本订单合计 {c['orders_sum']} 笔",
        }
        for c in country_dist[:10]
    ]

    return {
        "mode": "overseas_buyers",
        "dry_run": bool(dry_run),
        "extended_enabled": True,
        "deep_probe_enabled": False,
        "summary_kpis": {
            "market_cr3_text": market_cr3_text,
            "hs_cr3_text": hs_cr3_text,
            "inflection_count": 0,
            "repeat_buyer_count": int(stats.get("repeat_count") or 0),
            "freq20_buyer_count": int(stats.get("freq20_count") or 0),
            "contact_reachable_count": any_c,
            "contact_rate_pct": f"{c_rate:.1f}%",
            "probed_entities": 0,
            "compliance_alerts": 0,
        },
        "dependency_analysis": dependency_analysis,
        "buyer_clustering": buyer_clustering,
        "inflection_points": [],
        "entity_probes": [],
        "trading_subsidiaries": [],
        "subsidiary_trade_summary": [],
        "probe_errors": [],
        "methodology": "基于公开海外采购商提单检索结果，按主目的国聚类分布、历史采购频次分层、联系方式披露率与共现 HS 编码结构形成量化开发优先级。",
    }


def _build_dry_run_forensics(
    subject_name: str,
    *,
    extended_enabled: bool,
    deep_probe_enabled: bool,
) -> Dict[str, Any]:
    e_probes = (
        [
            {
                "name": subject_name,
                "role": "外贸主主体",
                "ratio": "100%",
                "risk_score": "88",
                "risk_level": "正常参考",
                "penalty_count": 0,
                "anomaly_count": 0,
                "compliance_flags": "【样例演练】暂未检出海关/外汇行政处罚或经营异常",
                "has_alert": False,
            },
            {
                "name": "示例国际供应链进出口有限公司（样例）",
                "role": "贸易关联子公司",
                "ratio": "100%",
                "risk_score": "74",
                "risk_level": "中关注",
                "penalty_count": 1,
                "anomaly_count": 0,
                "compliance_flags": "【样例演练】行政处罚(1，建议核查报关/税汇合规事由)",
                "has_alert": True,
            },
        ]
        if deep_probe_enabled
        else []
    )
    buyer_clusters = (
        [
            {"country": "美国", "buyer_count": 2, "repeat_buyers": 1, "note": "【样例演练】存在多次复购海外买方线索"},
            {"country": "德国", "buyer_count": 1, "repeat_buyers": 1, "note": "【样例演练】欧洲核心渠道买方线索"},
        ]
        if extended_enabled
        else []
    )
    dep_rows = [
        {
            "dimension": "单一目的国 / 市场 CR3 依赖度",
            "metric_value": "【样例演练】Top1 约 42.0% / CR3 约 78.5%（推算）",
            "risk_level": "中度集中",
            "note": "基于当前目的国样本订单数推算，需关注关税与区域贸易政策波动",
        },
        {
            "dimension": "具体 HS 品类 CR3 集中度（剔除未分类记录）",
            "metric_value": "【样例演练】核心具体 HS 编码 CR3 约 81.0%（推算）",
            "risk_level": "品类高度集中",
            "note": "未分类“其他”桶已单独剥离，不混入主力品类判断",
        },
    ]
    if extended_enabled:
        dep_rows.append({
            "dimension": "进出口贸易结构差额",
            "metric_value": "【样例演练】以出口导向为主（具体差额依实采完整年度核对）",
            "risk_level": "出口主导",
            "note": "出口与进口分列统计，不含未完整 YTD 年度同比",
        })
    return {
        "mode": "enterprise",
        "dry_run": True,
        "extended_enabled": bool(extended_enabled),
        "deep_probe_enabled": bool(deep_probe_enabled),
        "summary_kpis": {
            "market_cr3_text": "约 78.5%（推算）",
            "hs_cr3_text": "约 81.0%（推算）",
            "inflection_count": 2,
            "repeat_buyer_count": 2 if extended_enabled else 0,
            "probed_entities": len(e_probes),
            "compliance_alerts": sum(1 for x in e_probes if x["has_alert"]),
        },
        "dependency_analysis": dep_rows,
        "buyer_clustering": buyer_clusters,
        "inflection_points": [
            {"period": "2023 -> 2024", "change_text": "【样例演练】相邻完整年度出口额同比显著增长", "note": "已自动剔除当前未完整年度(YTD)与缺年插值"},
            {"period": "历史峰值年度", "change_text": "【样例演练】近三年完整年度峰值参考", "note": "仅基于已获取年度，不等同海关全口岸总额"},
        ],
        "entity_probes": e_probes,
        "trading_subsidiaries": [{"name": "示例国际供应链进出口有限公司（样例）", "ratio": "100%", "status": "存续", "tag": "贸易/进出口/跨境类子公司"}] if deep_probe_enabled else [],
        "subsidiary_trade_summary": [],
        "probe_errors": [],
        "methodology": "【样例演练】执行出口/进口结构差额、单一市场与具体 HS 品类 CR3 依赖度、海外买方复购聚类与相邻完整年度拐点识别，并核查外贸主体及进出口子公司的行政处罚与经营异常。",
    }


def build_customs_forensics(
    trade_model: Mapping[str, Any],
    *,
    probe_result: Optional[Mapping[str, Any]] = None,
    extended_enabled: bool = True,
    deep_probe_enabled: bool = False,
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Compute trade balance, market/HS CR3 dependency, buyer prospecting, subsidiary trade & compliance forensics."""
    if trade_model.get("mode") == "overseas_buyers":
        return _build_overseas_buyers_forensics(trade_model, dry_run=dry_run)

    subject_name = _s(trade_model.get("subject_name"), "目标企业")
    if dry_run:
        return _build_dry_run_forensics(
            subject_name,
            extended_enabled=extended_enabled,
            deep_probe_enabled=deep_probe_enabled,
        )

    export_trends = list(trade_model.get("export_trends") or [])
    import_trends = list(trade_model.get("import_trends") or []) if extended_enabled else []
    regions = list(trade_model.get("regions") or [])
    hs_spec = list(trade_model.get("hs_specific") or [])
    hs_uncls = list(trade_model.get("hs_unclassified") or [])
    buyers = list(trade_model.get("overseas_buyers") or []) if extended_enabled else []
    sub_trade = trade_model.get("subsidiary_trade") if isinstance(trade_model.get("subsidiary_trade"), Mapping) else {}
    sub_checked = list(sub_trade.get("subsidiaries_checked") or [])

    dependency_analysis: List[Dict[str, str]] = []

    # 1. Single-market, CR3 & HHI dependency (strictly excluding undisclosed-country buckets)
    market_cr3_text = "-"
    market_hhi = 0.0
    valid_regions = [
        r for r in regions
        if _s(r.get("country"), "-") not in ("-", "未知", "未披露")
        and not _s(r.get("country"), "").startswith("未披露目的国")
    ]
    undisclosed_regions = [r for r in regions if r not in valid_regions]
    if valid_regions:
        use_amt = sum(float(r.get("amount_usd") or 0) for r in valid_regions) > 0
        key_name = "amount_usd" if use_amt else "orders"
        ranked_r = sorted(valid_regions, key=lambda r: -float(r.get(key_name) or 0))
        tot_r = sum(float(r.get(key_name) or 0) for r in ranked_r)
        if tot_r > 0:
            top1_pct = float(ranked_r[0].get(key_name) or 0) / tot_r * 100
            cr3_pct = sum(float(r.get(key_name) or 0) for r in ranked_r[:3]) / tot_r * 100
            market_hhi = round(sum((float(r.get(key_name) or 0) / tot_r * 100.0) ** 2 for r in ranked_r), 1)
            market_cr3_text = f"约 {cr3_pct:.1f}%（HHI {market_hhi:.0f}，推算）"
            risk_lvl = "单一市场高依赖" if (top1_pct >= 50 or market_hhi >= 2500) else ("区域较集中" if (cr3_pct >= 75 or market_hhi >= 1500) else "全球多元分散")
            top_names = "、".join(_s(r.get("country")) for r in ranked_r[:3])
            und_note = f"；另有 {len(undisclosed_regions)} 条未披露目的国聚合桶已隔离" if undisclosed_regions else ""
            dependency_analysis.append({
                "dimension": "目的国单一市场、CR3 与 HHI 集中度",
                "metric_value": f"Top1({ranked_r[0]['country']}) 约 {top1_pct:.1f}% ｜ CR3({top_names}) 约 {cr3_pct:.1f}% ｜ HHI {market_hhi:.0f}（推算）",
                "risk_level": risk_lvl,
                "note": f"按母公司本级有效 {len(valid_regions)} 个目的国{'出口额' if use_amt else '订单数'}推算{und_note}",
            })

    # 2. Specific HS-category CR3 dependency (strictly excluding unclassified bucket)
    hs_cr3_text = "-"
    tot_spec = sum(int(h.get("orders") or 0) for h in hs_spec)
    tot_uncls = sum(int(h.get("orders") or 0) for h in hs_uncls)
    if hs_spec and tot_spec > 0:
        ranked_h = sorted(hs_spec, key=lambda h: -int(h.get("orders") or 0))
        top1_h = int(ranked_h[0].get("orders") or 0) / tot_spec * 100
        cr3_h = sum(int(h.get("orders") or 0) for h in ranked_h[:3]) / tot_spec * 100
        hs_cr3_text = f"约 {cr3_h:.1f}%（推算）"
        uncls_note = f"；另有未分类记录 {tot_uncls} 单未计入" if tot_uncls > 0 else ""
        dependency_analysis.append({
            "dimension": "具体 HS 品类 CR3 集中度",
            "metric_value": f"Top1({ranked_h[0]['hs_code']}) 约 {top1_h:.1f}% ｜ CR3 约 {cr3_h:.1f}%（推算）",
            "risk_level": "单一品类高依赖" if top1_h >= 60 else ("核心品类聚焦" if cr3_h >= 80 else "品类多元"),
            "note": f"按已分类记录计算{uncls_note}",
        })
    elif tot_uncls > 0:
        dependency_analysis.append({
            "dimension": "HS 品类分类缺口提示",
            "metric_value": f"仅获取未分类记录 {tot_uncls} 单，具体 HS 编码 0 条",
            "risk_level": "分类缺口",
            "note": "无法基于未分类记录评估产品结构集中度",
        })

    # 3. Export vs Import trade balance (only when extended_enabled and import_trends present)
    if extended_enabled and (export_trends or import_trends):
        exp_sum = sum(float(r.get("amount_usd") or 0) for r in export_trends)
        imp_sum = sum(float(r.get("import_amount_usd") or 0) for r in import_trends)
        if exp_sum > 0 or imp_sum > 0:
            net = exp_sum - imp_sum
            mode_tag = "净出口主导" if net > 0 else ("净进口主导" if net < 0 else "进出口持平")
            dependency_analysis.append({
                "dimension": "已获取年度进出口结构差额",
                "metric_value": f"出口合计 ${exp_sum:,.0f} vs 进口合计 ${imp_sum:,.0f}（净额 ${net:,.0f}）",
                "risk_level": mode_tag,
                "note": "仅汇总母公司本级已获取年度（可能含 YTD），不等同海关全口岸报关总额",
            })

    # 4. Overseas buyer retention / repeat clustering (only when extended_enabled)
    buyer_clustering: List[Dict[str, Any]] = []
    repeat_buyer_count = 0
    if extended_enabled and buyers:
        by_country: Dict[str, List[Mapping[str, Any]]] = {}
        for b in buyers:
            c = _s(b.get("country"), "国别未披露")
            by_country.setdefault(c, []).append(b)
            if int(b.get("order_count") or _int(b.get("trade_count"))) >= 2:
                repeat_buyer_count += 1
        for c, rows in sorted(by_country.items(), key=lambda kv: -len(kv[1]))[:10]:
            rep_n = sum(1 for r in rows if int(r.get("order_count") or _int(r.get("trade_count"))) >= 2)
            buyer_clustering.append({
                "country": c,
                "buyer_count": len(rows),
                "repeat_buyers": rep_n,
                "note": f"多次复购买方 {rep_n} 家" if rep_n else "当前样本暂未体现多次复购计数",
            })

    # 5. Yearly inflection points (strictly consecutive FULL years, excluding current YTD year)
    cur_year = dt.datetime.now().year
    full_years = [
        r for r in export_trends
        if str(r.get("year") or "").isdigit() and int(r["year"]) < cur_year
    ]
    full_years.sort(key=lambda r: int(r["year"]))
    inflection_points: List[Dict[str, str]] = []
    if full_years:
        peak = max(full_years, key=lambda r: float(r.get("amount_usd") or 0))
        peak_amt = float(peak.get("amount_usd") or 0)
        if peak_amt > 0:
            amt_fmt = f"${peak_amt / 1_000_000:,.2f}M" if peak_amt >= 1_000_000 else f"${peak_amt:,.2f}"
            inflection_points.append({
                "period": f"完整年度峰值（{peak['year']}年）",
                "change_text": f"出口额 {amt_fmt}，订单 {peak.get('orders_display', '-')}",
                "note": "已自动排除当前未完整年度(YTD)",
            })
        for prev_r, cur_r in zip(full_years, full_years[1:]):
            y1, y2 = int(prev_r["year"]), int(cur_r["year"])
            if y2 != y1 + 1:
                continue
            a1, a2 = float(prev_r.get("amount_usd") or 0), float(cur_r.get("amount_usd") or 0)
            if a1 > 0:
                yoy = (a2 - a1) / a1 * 100
                if abs(yoy) >= 20.0:
                    tag = "显著跃升拐点" if yoy > 0 else "显著回落拐点"
                    inflection_points.append({
                        "period": f"{y1} -> {y2}",
                        "change_text": f"出口金额同比约 {yoy:+.1f}%（推算，{tag}）",
                        "note": "相邻完整年度实采对比",
                    })

    # 6. Compliance & trading subsidiary probes (Current vs Historical dual-track)
    e_probes = list((probe_result or {}).get("entity_probes") or []) if deep_probe_enabled else []
    trading_subs = list((probe_result or {}).get("trading_subsidiaries") or []) if deep_probe_enabled else []
    probe_errors = list((probe_result or {}).get("errors") or []) if deep_probe_enabled else []
    risk_dual_track = dict((probe_result or {}).get("risk_dual_track") or {}) if deep_probe_enabled else {}
    cur_alerts = sum(int(x.get("current_alert_count") or 0) for x in e_probes)
    hist_records = sum(int(x.get("historical_record_count") or 0) for x in e_probes)
    if deep_probe_enabled and e_probes:
        verdict = _s(risk_dual_track.get("verdict"), "当前及历史公开维度均未见异常或处罚")
        dependency_analysis.append({
            "dimension": "外贸主体及关联子公司合规时效分层",
            "metric_value": f"核查 {len(e_probes)} 家主体 ｜ 当前在列/近12月风险 {cur_alerts} 项 ｜ 历史已结/已移出 {hist_records} 项",
            "risk_level": "当前高关注" if cur_alerts > 0 else ("仅存历史记录" if hist_records > 0 else "当前及历史清洁"),
            "note": verdict,
        })

    active_subs = [s for s in sub_checked if s.get("has_trade_data")]
    if sub_checked:
        parent_orders = sum(int(r.get("orders") or 0) for r in export_trends)
        if active_subs:
            names_txt = "、".join(
                f"{s['name']}({s.get('export_orders_sum', 0)}单/{s.get('region_count', 0)}国)"
                for s in active_subs[:3]
            )
            dependency_analysis.append({
                "dimension": "集团母公司与核心外贸子公司分列核查",
                "metric_value": f"核查 {len(sub_checked)} 家外贸子公司，{len(active_subs)} 家存在独立报关记录（{names_txt}）",
                "risk_level": "子公司承担主力报关" if parent_orders == 0 else "母子公司并行报关",
                "note": "母公司本级与核心外贸子公司补充明细已严格分列，不作未去重直接加总",
            })

    return {
        "mode": "enterprise",
        "dry_run": False,
        "extended_enabled": bool(extended_enabled),
        "deep_probe_enabled": bool(deep_probe_enabled),
        "summary_kpis": {
            "market_cr3_text": market_cr3_text,
            "market_hhi": market_hhi,
            "valid_region_count": len(valid_regions),
            "hs_cr3_text": hs_cr3_text,
            "inflection_count": len(inflection_points),
            "repeat_buyer_count": repeat_buyer_count,
            "probed_entities": len(e_probes),
            "compliance_alerts": sum(1 for x in e_probes if x.get("has_alert")),
            "current_compliance_alerts": cur_alerts,
            "historical_compliance_records": hist_records,
            "risk_dual_verdict": _s(risk_dual_track.get("verdict"), "当前及历史清洁"),
            "active_trading_subsidiaries": len(active_subs),
        },
        "risk_dual_track": risk_dual_track,
        "dependency_analysis": dependency_analysis,
        "buyer_clustering": buyer_clustering,
        "inflection_points": inflection_points,
        "entity_probes": e_probes,
        "trading_subsidiaries": trading_subs,
        "subsidiary_trade_summary": sub_checked,
        "probe_errors": probe_errors,
        "methodology": "基于清洗后海关数据计算目的国/具体 HS 品类 CR3 依赖度（剔除未分类记录）、进出口结构差额、海外买方复购聚类、相邻完整年度拐点（排除 YTD 与缺年），并按需穿透外贸主体及核心贸易子公司的分列报关记录与合规状态。",
    }
