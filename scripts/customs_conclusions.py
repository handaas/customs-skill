#!/usr/bin/env python3
"""Executive Conclusion Synthesis Engine for customs-skill (Severity x Confidence ranked, sample-gated)."""
from __future__ import annotations

import re
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

_SEV_WEIGHT = {
    "P0红线": 100.0,
    "P0阻断": 100.0,
    "高关注": 86.0,
    "合规核查(控股/管理)": 82.0,
    "合规核查(集团关联)": 74.0,
    "合规核查": 74.0,
    "中关注": 66.0,
    "核心发现": 58.0,
    "样本观察": 48.0,
    "提示参考": 42.0,
}

_PROTECTED_PHRASES = (
    "未提供当事人角色",
    "未按事件去重",
    "跨产品数量不可相加",
    "不代表独立案件数",
    "负面舆情提示",
    "主体未确认",
    "未返回下游行业",
    "不作违法定性",
    "采购侧统计为空，不能据此宣称该企业存在采购需求",
)

_PROTECTED_FEATURES = (
    "司法记录核验",
    "关联投资与司法暴露",
    "扩张活动与司法暴露",
    "扩张活动交叉线索",
    "采购与中标角色区分",
    "负面舆情提示",
)

_GAP_PREFIXES = ("主体解析受阻", "数据缺口", "数据状态", "输入未唯一")

_HEDGE_ONLY_RE = re.compile(
    r"(仅描述|仅表示|仅为|仅说明|仅按|不能据此|不代表|不等同|不直接|不作|不推断|不足以)"
)
_ACTION_RE = re.compile(r"(建议|优先|应当|核查|核验|跟进|重点|立即|纳入|锁定|预警|排查|切入|拓展)")


def _s(v: Any, default: str = "-") -> str:
    if v in (None, "", [], {}):
        return default
    return " ".join(str(v).split()) or default


def _num(v: Any) -> Optional[float]:
    if v in (None, "", "-", "—") or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    m = re.search(r"-?\d+(?:\.\d+)?", str(v).replace(",", ""))
    return float(m.group(0)) if m else None


def _is_blocked_or_empty(report: Mapping[str, Any]) -> bool:
    subj = report.get("subject") or {}
    ds = report.get("data_source") or {}
    qr = ds.get("quality_report") or {}
    if subj.get("blocked_reason") or subj.get("requires_confirmation") or ds.get("blocked_reason"):
        return True
    if subj.get("resolved") is False:
        return True
    if "populated_sections" in qr and int(qr.get("populated_sections") or 0) == 0:
        return True
    return False


def _pagination_gate(report: Mapping[str, Any]) -> Dict[str, Any]:
    """Compute sample-size gate and truncation status from pagination + data_hygiene."""
    ds = report.get("data_source") or {}
    pag = ds.get("pagination") or {}
    hyg = ds.get("data_hygiene") or {}
    truncated: List[Tuple[str, int, int]] = []
    max_total = 0
    total_fetched = 0
    items = pag.items() if isinstance(pag, Mapping) else []
    for lbl, info in items:
        if not isinstance(info, Mapping):
            continue
        f = int(info.get("fetched") or info.get("count") or 0)
        t = int(info.get("total") or 0)
        total_fetched += f
        max_total = max(max_total, t)
        if t > f and f > 0:
            truncated.append((str(lbl), f, t))
    clean_n = int(hyg.get("clean_records") or hyg.get("clean_rows") or hyg.get("raw_records") or hyg.get("raw_total") or total_fetched or 0)
    small_truncated = any(f < 30 and t > f for _, f, t in truncated)
    return {
        "clean_n": clean_n,
        "max_total": max_total,
        "truncated": truncated,
        "small_truncated": small_truncated,
    }


def _detail_conf(sample_n: int, gate: Mapping[str, Any], *, is_stats: bool = False, is_deep: bool = False) -> Tuple[str, float]:
    if is_deep:
        return "高置信(多维核验)", 1.0
    if is_stats:
        return "高置信(全量统计)", 0.95
    trunc = gate.get("truncated") or []
    if sample_n >= 30:
        return f"中置信(样本{sample_n}条)", 0.85
    if trunc and sample_n > 0:
        _, f, t = trunc[0]
        return f"样本观察({f}/{t}条，可扩样复核)", 0.68
    if sample_n > 0:
        return f"样本观察(样本{sample_n}条)", 0.72
    return "线索观察(待补采)", 0.60


def _mk(
    severity: str,
    confidence: str,
    conf_score: float,
    layer: str,
    headline: str,
    evidence: str,
    action: str,
) -> Dict[str, Any]:
    sev = severity.strip() or "核心发现"
    w = _SEV_WEIGHT.get(sev, 52.0) * max(0.5, min(1.0, conf_score))
    act = action.strip().rstrip("。")
    if not act.startswith("建议"):
        act = "建议" + act
    hl = headline.strip().rstrip("。")
    ev = evidence.strip().rstrip("。")
    return {
        "severity": sev,
        "confidence": confidence,
        "score": round(w, 1),
        "layer": layer,
        "headline": hl,
        "evidence": ev,
        "action": act + "。",
        "summary_line": f"【{sev}｜{confidence}】{hl}；{act}。",
    }


def _apply_conclusions(
    report: Dict[str, Any],
    forensics_key: str,
    findings: List[Dict[str, Any]],
    *,
    consolidated_limit_note: str = "",
) -> Dict[str, Any]:
    if not findings:
        return report

    seen: set[str] = set()
    uniq: List[Dict[str, Any]] = []
    for item in sorted(findings, key=lambda x: (-float(x.get("score") or 0), x.get("headline", ""))):
        key = re.sub(r"\s+", "", item.get("headline", ""))[:26]
        if not key or key in seen:
            continue
        seen.add(key)
        uniq.append(item)

    top = uniq[:6]
    for idx, item in enumerate(top, 1):
        item["rank"] = idx

    core = report.setdefault("core_analysis", {})
    fobj = core.get(forensics_key)
    if isinstance(fobj, dict):
        fobj["synthesized_conclusions"] = top
    else:
        report["synthesized_conclusions"] = top

    existing_exec = list(report.get("executive_summary") or [])
    gap_lines = [str(x) for x in existing_exec if any(str(x).startswith(p) for p in _GAP_PREFIXES)]
    new_exec = gap_lines + [c["summary_line"] for c in top[:5]]
    report["executive_summary"] = list(dict.fromkeys(new_exec))

    old_insights = [x for x in (report.get("insights") or []) if isinstance(x, Mapping)]
    protected: List[Dict[str, Any]] = []
    other_informative: List[Dict[str, Any]] = []
    for ins in old_insights:
        feat = str(ins.get("feature") or "")
        blob = f"{feat} {ins.get('evidence', '')} {ins.get('interpretation', '')}"
        if feat in _PROTECTED_FEATURES or any(p in blob for p in _PROTECTED_PHRASES):
            protected.append(dict(ins))
        elif _ACTION_RE.search(str(ins.get("interpretation") or "")) and not _HEDGE_ONLY_RE.search(str(ins.get("interpretation") or "")):
            other_informative.append(dict(ins))

    synth_insights: List[Dict[str, Any]] = [
        {
            "feature": f"[{c['severity']}] {c['layer']}",
            "evidence": f"{c['evidence']}（{c['confidence']}）。",
            "interpretation": f"{c['headline']}；{c['action']}",
        }
        for c in top[:5]
    ]
    report["insights"] = synth_insights + protected + other_informative[:2]

    caliber = report.get("caliber")
    if isinstance(caliber, dict):
        gate = _pagination_gate(report)
        extra_bits: List[str] = []
        if consolidated_limit_note and consolidated_limit_note not in str(caliber.get("limit") or ""):
            extra_bits.append(consolidated_limit_note)
        if gate["small_truncated"]:
            lbl, f, t = gate["truncated"][0]
            gate_txt = f"采样边界提示：{lbl}当前采集 {f}/{t} 条，明细规律按样本观察解读，可按需扩大分页采样范围复核。"
            if "采样边界提示" not in str(caliber.get("limit") or ""):
                extra_bits.append(gate_txt)
        if extra_bits:
            caliber["limit"] = (str(caliber.get("limit") or "").rstrip("；。") + "；" + "；".join(extra_bits)).lstrip("；")

    return report


def _extract_overseas_buyers_findings(report: Mapping[str, Any]) -> List[Dict[str, Any]]:
    core = report.get("core_analysis") or {}
    model = core.get("customs_trade") or {}
    buyers = list(model.get("overseas_buyers") or [])
    country_dist = list(model.get("buyer_country_dist") or [])
    contact_sum = dict(model.get("contact_summary") or {})
    stats = dict(model.get("buyer_stats") or {})
    gate = _pagination_gate(report)
    n_buyers = len(buyers)
    if n_buyers == 0:
        return []

    out: List[Dict[str, Any]] = []
    conf, cs = _detail_conf(n_buyers, gate)
    total_matches = int(stats.get("total_matches") or n_buyers)

    if country_dist:
        top1 = country_dist[0]
        cr3_cnt = sum(c["buyer_count"] for c in country_dist[:3])
        cr3_pct = cr3_cnt / n_buyers * 100.0
        top_names = "、".join(f"{c['country']}({c['buyer_count']}家/{c['share_pct']})" for c in country_dist[:3])
        out.append(_mk(
            "核心发现", conf, cs, "海外采购商国别分布",
            f"全库匹配 {total_matches:,} 家买方，入库 {n_buyers} 家覆盖 {len(country_dist)} 国，前三市场合计占约 {cr3_pct:.1f}%（{top_names}）",
            f"第一大目的国为「{top1['country']}」（{top1['buyer_count']} 家，含高频买方 {top1['freq20_count']} 家、样本订单 {top1['orders_sum']} 笔）",
            "优先围绕前三主力目的国配置外贸开发资源，并针对主要目的港核对海运与清关合规要求",
        ))

    freq20 = int(stats.get("freq20_count") or 0)
    med_orders = int(stats.get("median_orders") or 0)
    tot_usd = float(stats.get("total_usd") or 0.0)
    usd_txt = f"，已披露采购额合计 ${tot_usd / 1e6:.2f}M" if tot_usd >= 1e6 else (f"，已披露采购额合计 ${tot_usd:,.0f}" if tot_usd > 0 else "")
    top_buyer = buyers[0]
    out.append(_mk(
        "核心发现", conf, cs, "采购频次与大买家分层",
        f"样本中高频稳定买方(≥20单)达 {freq20} 家（占比约 {freq20 / n_buyers * 100:.1f}%），中位订单 {med_orders} 笔{usd_txt}",
        f"头部买方「{top_buyer['buyer_name']}」（{top_buyer['country']}）历史订单 {top_buyer['order_count']} 笔，最近交易 {top_buyer['latest_date']}",
        "按历史订单频次与最近交易时间排序，优先重点跟进近 12 个月仍有活跃提单的稳定复购买方",
    ))

    any_c = int(contact_sum.get("with_any") or 0)
    with_p = int(contact_sum.get("with_phone") or 0)
    with_e = int(contact_sum.get("with_email") or 0)
    c_rate = any_c / n_buyers * 100.0
    out.append(_mk(
        "高关注" if c_rate >= 60 else "中关注", conf, cs, "联系方式披露评估",
        f"名录中留有联系方式的买方 {any_c}/{n_buyers} 家（约 {c_rate:.1f}%），其中含电话 {with_p} 家、含邮箱 {with_e} 家",
        f"留有电话和邮箱买方 {int(contact_sum.get('with_both') or 0)} 家，暂无联系方式标识 {int(contact_sum.get('without_contact') or 0)} 家",
        "有多次采购记录的企业可先核实采购联系人。联系方式缺失时，可查阅企业官网。",
    ))
    return out


def _extract_findings(report: Mapping[str, Any]) -> List[Dict[str, Any]]:
    subj = report.get("subject") or {}
    if subj.get("mode") == "overseas_buyers":
        return _extract_overseas_buyers_findings(report)

    core = report.get("core_analysis") or {}
    f = core.get("customs_forensics") or {}
    fk = f.get("summary_kpis") or {}
    gate = _pagination_gate(report)
    out: List[Dict[str, Any]] = []

    deps = list(f.get("dependency_analysis") or [])
    for d in deps[:3]:
        conf, cs = _detail_conf(0, gate, is_stats=True)
        out.append(_mk(
            "中关注" if any(k in str(d.get("risk_level") or "") for k in ("高", "较集中", "子公司承担主力")) else "核心发现",
            conf, cs, str(d.get("dimension") or "外贸结构依赖"),
            f"{d.get('dimension', '依赖度')}：{d.get('metric_value') or '-'}（{d.get('risk_level', '-')}）",
            str(d.get("note") or "-"),
            "评估单一目的国关税壁垒与核心 HS 品类周期波动对出口订单的敏感性，分散区域与品类风险",
        ))

    infl = list(f.get("inflection_points") or [])
    if infl:
        conf, cs = _detail_conf(len(infl), gate, is_stats=True)
        p0 = infl[0]
        out.append(_mk(
            "核心发现", conf, cs, "出口年度拐点趋势",
            f"{p0.get('period', '最新期')}：{p0.get('change_text', '-')}（另识别多次复购买方 {fk.get('repeat_buyer_count', 0)} 家）",
            str(p0.get("note") or "已自动区分完整年度与当前未完整年度(YTD)"),
            "结合海外认证清单与外贸团队招聘节奏研判海外市场扩张持续性",
        ))

    sub_checked = list(f.get("subsidiary_trade_summary") or [])
    active_subs = [s for s in sub_checked if s.get("has_trade_data")]
    if active_subs:
        conf, cs = _detail_conf(len(active_subs), gate, is_deep=True)
        top_s = active_subs[0]
        out.append(_mk(
            "高关注" if not (core.get("export_trends") or []) else "核心发现",
            conf, cs, "集团外贸子公司分列核查",
            f"核查 {len(sub_checked)} 家核心外贸/供应链子公司，其中 {len(active_subs)} 家存在独立报关记录（代表：{top_s.get('name')}，已获取 {top_s.get('export_orders_sum', 0)} 单 / {top_s.get('region_count', 0)} 国）",
            "母公司本级与核心外贸子公司补充明细已严格按「所属主体」分列展示，不作未去重直接加总",
            "评估集团真实出海体量时对照母公司与外贸子公司分列台账，并核实是否存在内部转口或代理报关安排",
        ))

    tsubs = list(f.get("trading_subsidiaries") or [])
    eps = list(f.get("entity_probes") or [])
    if eps or tsubs:
        conf, cs = _detail_conf(len(eps), gate, is_deep=True)
        sub_txt = f"（代表：{tsubs[0].get('name')}）" if tsubs else ""
        cur_a = int(fk.get("current_compliance_alerts") or 0)
        hist_r = int(fk.get("historical_compliance_records") or 0)
        verdict = str(fk.get("risk_dual_verdict") or "当前及历史均未见公开处罚或经营异常")
        out.append(_mk(
            "高关注" if cur_a > 0 else "核心发现", conf, cs, "外贸关联主体合规时效核查",
            f"核查 {len(eps)} 家关联主体，识别 {len(tsubs)} 家外贸/供应链关联子公司{sub_txt}；当前在列/近12月风险 {cur_a} 项，历史已结/已移出 {hist_r} 项",
            f"时效分层研判：{verdict}（严格区分当前存续风险与12个月前/已移出历史记录）",
            "优先核验当前存续/近12月异常主体并对照外贸子公司分列台账确认真实报关主体信用底座",
        ))
    return out


def synthesize_customs_conclusions(report: Dict[str, Any]) -> Dict[str, Any]:
    """Synthesize top ranked, numbered, confidence-tagged, actionable conclusions."""
    if not isinstance(report, dict) or _is_blocked_or_empty(report):
        return report
    findings = _extract_findings(report)
    if not findings:
        return report
    return _apply_conclusions(
        report,
        "customs_forensics",
        findings,
        consolidated_limit_note="各项指标的统计范围、资料来源和未披露事项见本附录。",
    )
