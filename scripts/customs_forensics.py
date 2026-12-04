#!/usr/bin/env python3
"""L3 trade balance, market/HS CR3 dependency, buyer retention & yearly inflection forensics + L4 compliance probe for customs-skill."""
from __future__ import annotations

import datetime as dt
import re
from collections import Counter
from typing import Any, Dict, List, Mapping, Optional


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _int(v: Any) -> int:
    m = re.search(r"\d+", str(v or "").replace(",", ""))
    return int(m.group(0)) if m else 0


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
            "note": "基于当前返回目的国样本订单数推算，需关注关税与区域贸易政策波动",
        },
        {
            "dimension": "具体 HS 品类 CR3 集中度（剔除未分类桶）",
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
            {"period": "历史峰值年度", "change_text": "【样例演练】近三年完整年度峰值参考", "note": "仅基于上游已返回年度，不等同海关全口岸总额"},
        ],
        "entity_probes": e_probes,
        "trading_subsidiaries": [{"name": "示例国际供应链进出口有限公司（样例）", "ratio": "100%", "status": "存续", "tag": "贸易/进出口/跨境类子公司"}] if deep_probe_enabled else [],
        "probe_errors": [],
        "methodology": "【样例演练】L3 执行出口/进口结构差额、单一市场与具体 HS 品类 CR3 依赖度、海外买方复购聚类与相邻完整年度拐点识别；L4 跨工商/风险 MCP 穿透外贸主体及进出口子公司的行政处罚与经营异常。",
    }


def build_customs_forensics(
    trade_model: Mapping[str, Any],
    *,
    probe_result: Optional[Mapping[str, Any]] = None,
    extended_enabled: bool = True,
    deep_probe_enabled: bool = False,
    dry_run: bool = False,
) -> Dict[str, Any]:
    """Compute L3 trade balance, market/HS CR3 dependency, buyer retention & yearly inflection points + L4 compliance probe."""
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

    dependency_analysis: List[Dict[str, str]] = []

    # 1. Single-market & CR3 dependency (from regions orders / amount)
    market_cr3_text = "-"
    if regions:
        use_amt = sum(float(r.get("amount_usd") or 0) for r in regions) > 0
        key_name = "amount_usd" if use_amt else "orders"
        ranked_r = sorted(regions, key=lambda r: -float(r.get(key_name) or 0))
        tot_r = sum(float(r.get(key_name) or 0) for r in ranked_r)
        if tot_r > 0:
            top1_pct = float(ranked_r[0].get(key_name) or 0) / tot_r * 100
            cr3_pct = sum(float(r.get(key_name) or 0) for r in ranked_r[:3]) / tot_r * 100
            market_cr3_text = f"约 {cr3_pct:.1f}%（推算）"
            risk_lvl = "单一市场高依赖" if top1_pct >= 50 else ("区域较集中" if cr3_pct >= 75 else "市场相对分散")
            top_names = "、".join(_s(r.get("country")) for r in ranked_r[:3])
            dependency_analysis.append({
                "dimension": "目的国单一市场与 CR3 依赖度",
                "metric_value": f"Top1({ranked_r[0]['country']}) 约 {top1_pct:.1f}% ｜ CR3({top_names}) 约 {cr3_pct:.1f}%（推算）",
                "risk_level": risk_lvl,
                "note": f"按已返回 {len(regions)} 个目的国样本{'金额' if use_amt else '订单数'}推算",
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
        uncls_note = f"；另有未分类桶 {tot_uncls} 单已剥离" if tot_uncls > 0 else ""
        dependency_analysis.append({
            "dimension": "具体 HS 品类 CR3 集中度",
            "metric_value": f"Top1({ranked_h[0]['hs_code']}) 约 {top1_h:.1f}% ｜ CR3 约 {cr3_h:.1f}%（推算）",
            "risk_level": "单一品类高依赖" if top1_h >= 60 else ("核心品类聚焦" if cr3_h >= 80 else "品类多元"),
            "note": f"严格剔除“其他/未分类”桶后计算{uncls_note}",
        })
    elif tot_uncls > 0:
        dependency_analysis.append({
            "dimension": "HS 品类分类缺口提示",
            "metric_value": f"仅返回未分类桶 {tot_uncls} 单，具体 HS 编码 0 条",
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
                "dimension": "已返回年度进出口结构差额",
                "metric_value": f"出口合计 ${exp_sum:,.0f} vs 进口合计 ${imp_sum:,.0f}（净额 ${net:,.0f}）",
                "risk_level": mode_tag,
                "note": "仅汇总上游已返回年度（可能含 YTD），不等同海关全口岸报关总额",
            })

    # 4. Overseas buyer retention / repeat clustering (only when extended_enabled)
    buyer_clustering: List[Dict[str, Any]] = []
    repeat_buyer_count = 0
    if extended_enabled and buyers:
        by_country: Dict[str, List[Mapping[str, Any]]] = {}
        for b in buyers:
            c = _s(b.get("country"), "国别未披露")
            by_country.setdefault(c, []).append(b)
            if _int(b.get("trade_count")) >= 2:
                repeat_buyer_count += 1
        for c, rows in sorted(by_country.items(), key=lambda kv: -len(kv[1]))[:10]:
            rep_n = sum(1 for r in rows if _int(r.get("trade_count")) >= 2)
            buyer_clustering.append({
                "country": c,
                "buyer_count": len(rows),
                "repeat_buyers": rep_n,
                "note": f"多次复购买方 {rep_n} 家" if rep_n else "当前样本暂未体现多次复购计数",
            })

    # 5. Yearly inflection points (strictly consecutive FULL years, excluding current YTD year!)
    cur_year = dt.datetime.now().year
    full_years = [
        r for r in export_trends
        if str(r.get("year") or "").isdigit() and int(r["year"]) < cur_year
    ]
    full_years.sort(key=lambda r: int(r["year"]))
    inflection_points: List[Dict[str, str]] = []
    if full_years:
        peak = max(full_years, key=lambda r: float(r.get("amount_usd") or 0))
        if float(peak.get("amount_usd") or 0) > 0:
            inflection_points.append({
                "period": f"完整年度峰值（{peak['year']}年）",
                "change_text": f"出口额 {peak.get('amount_display', '-')}，订单 {peak.get('orders_display', '-')}",
                "note": "已自动排除当前未完整年度(YTD)",
            })
        for prev_r, cur_r in zip(full_years, full_years[1:]):
            y1, y2 = int(prev_r["year"]), int(cur_r["year"])
            if y2 != y1 + 1:
                continue  # Never interpolate or YoY across gap years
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

    # 6. L4 Compliance & trading subsidiary probes (strictly empty when deep_probe_enabled=False)
    e_probes = list((probe_result or {}).get("entity_probes") or []) if deep_probe_enabled else []
    trading_subs = list((probe_result or {}).get("trading_subsidiaries") or []) if deep_probe_enabled else []
    probe_errors = list((probe_result or {}).get("errors") or []) if deep_probe_enabled else []

    return {
        "dry_run": False,
        "extended_enabled": bool(extended_enabled),
        "deep_probe_enabled": bool(deep_probe_enabled),
        "summary_kpis": {
            "market_cr3_text": market_cr3_text,
            "hs_cr3_text": hs_cr3_text,
            "inflection_count": len(inflection_points),
            "repeat_buyer_count": repeat_buyer_count,
            "probed_entities": len(e_probes),
            "compliance_alerts": sum(1 for x in e_probes if x.get("has_alert")),
        },
        "dependency_analysis": dependency_analysis,
        "buyer_clustering": buyer_clustering,
        "inflection_points": inflection_points,
        "entity_probes": e_probes,
        "trading_subsidiaries": trading_subs,
        "probe_errors": probe_errors,
        "methodology": "L3 基于清洗后海关数据计算目的国/具体 HS 品类 CR3 依赖度（剔除未分类桶）、进出口结构差额、海外买方复购聚类与相邻完整年度拐点（排除 YTD 与缺年）；L4 开启时跨工商与风险 MCP 穿透外贸主体及贸易子公司的行政处罚与经营异常。",
    }
