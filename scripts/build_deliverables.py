#!/usr/bin/env python3
"""V3 Step 2 — Compile data.json (+ optional ai_insights.json) into final deliverables.

Final V3 deliverables for ALL 4 `customs-skill` scenarios (`enterprise`,
`overseas_buyers`, `compare`, `targeted_buyers`):
  1. Institutional Editable Word Report (`.docx`) with deep-navy `#0F2744` cover,
     colored one-sentence 「数据洞察」, embedded 2x Retina ECharts PNG charts
     (rasterized strictly in memory), structured tables, and clean 「口径与边界」+
     「指标口径与专业术语注释」appendices.
  2. Multi-sheet Domain Excel Workbook / CRM Ledger (`.xlsx`).
  3. Clean structured `data.json`.

Retired formats (`.html`, `.md`, `.pdf`, `.pptx`) are never emitted and any
stale copies in `output_dir` are purged before compilation.
Automatically executes `verify_gate.py` at completion.
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import json
import pathlib
import re
import sys
from typing import Any, Dict, List, Mapping, Optional

from common import json_dumps, print_json
from customs_scenarios import get_scenario_meta, resolve_scenario_mode
from customs_trade_model import build_customs_trade_model
from deliver_customs_board import render_customs_board_html
from deliver_customs_scenarios import (
    build_compare_workbook,
    build_scenario_docx,
    build_targeted_buyers_workbook,
    render_compare_cockpit_html,
    render_targeted_buyers_cockpit_html,
)
from deliver_customs_workbook import build_customs_workbook
from v2_visual_kit import sanitize_scope_copy
from verify_gate import verify_directory

RETIRED_EXT_GLOBS = ("*.html", "*.md", "*.pdf", "*.pptx")


def _safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "").strip()).strip("_")
    return (cleaned or "企业分析")[:40]


def _merge_ai_insights(payload: Dict[str, Any], insights: Mapping[str, Any]) -> Dict[str, Any]:
    out = copy.deepcopy(payload)
    if isinstance(insights, Mapping) and isinstance(insights.get("data_insights"), list) and insights.get("data_insights"):
        out["data_insights"] = list(insights["data_insights"])
        out["data_insights_source"] = "ai_override"
    ds = out.setdefault("data_source", {})
    exec_hl = insights.get("executive_highlights")
    if isinstance(exec_hl, list) and exec_hl:
        out["executive_highlights"] = [dict(c) for c in exec_hl if isinstance(c, Mapping) and c.get("body")][:4]
    if isinstance(insights.get("executive_summary"), list) and insights["executive_summary"]:
        out["executive_summary"] = [str(x) for x in insights["executive_summary"] if str(x).strip()]
    if isinstance(insights.get("insights"), list) and insights["insights"]:
        out["insights"] = [dict(x) for x in insights["insights"] if isinstance(x, Mapping)]
    if insights.get("summary"):
        out["summary"] = str(insights["summary"])
    ds["ai_insights_applied"] = True
    ds["ai_insights_at"] = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    return out


_REPORT_COPY = (
    ('同时具备联系电话与联系邮箱标识的采购商可采取「开发信先行 + 电话/WhatsApp 跟进」多通道协同，通常较单通道触达转化率更高。', '采购商同时留有电话和邮箱时，可先确认采购部门及其偏好的联系渠道。'),
    ('优先导出含电话/邮箱标识的高频采购商开展首轮精准破冰，其余头部买方结合官网与社媒补充寻源', '有多次采购记录的企业可先核实采购联系人。联系方式缺失时，可查阅企业官网。'),
    ('所有口径局限与样本边界已统一收口至本附录，结论严格基于已获取客观数据与标注置信度。', '各项指标的统计范围、资料来源和未披露事项见本附录。'),
    ('可触达筛选池为经联系邮箱/电话条件过滤后可直接开展 B2B 外贸触达的有效客户池。', '联系方式筛选结果仅表示记录中列有电话或邮箱，尚未验证能否联系到采购人员。'),
    ('剥离未分类聚合桶还原真实出口品类，结合外贸招聘脉冲评估出海团队扩张节奏', '出口品类按已分类记录统计，外贸岗位招聘情况另列'),
    ('支持「开发信 + 电话/社媒」多通道组合触达，提高首轮破冰转化效率。', '联系方式是否有效、是否属于采购部门，需另行确认。'),
    ('发送差异化产品目录与欧标认证（CE/VDE）资料破冰。', '核实所需型号和认证要求，再提供产品资料。'),
    ('近12月高频活跃且具备双触达线索，结合其高频 HS（', '近12个月有多次交易，并留有电话和邮箱。可按常见商品编码（'),
    ('航线优势，优先启动邮件+电话首轮报价与技术认证对标。', '港口的记录，核实采购规格、交货期及认证要求。'),
    ('高频共现机电/光储配套编码，助力组合报价切入', '与目标商品一同出现的机电和光储配套商品编码'),
    ('首轮精准破冰直接聚焦 P0/P1 终端直客', '先核对前两组客户的采购部门和近期需求'),
    ('具备稳定采购基础与可触达渠道，建议围绕', '有采购记录和联系方式。可先按商品编码'),
    ('旺季备货周期定向推送样机与交期方案。', '的后续发货安排。'),
    ('全球出口目的国版图与市场集中度研判', '出口目的地与市场集中度'),
    ('严格剔除“其他/未分类”桶后计算', '按已分类记录计算'),
    ('合规时效双轨（当前 vs 历史）', '当前及历史合规记录'),
    ('避免无效触达已停采的历史休眠账户', '确认是否仍有采购需求'),
    ('全库基数 vs 可触达筛选池', '买方总数和联系方式筛选范围'),
    ('电话/邮箱可触达通道构成', '电话和邮箱披露情况'),
    ('采购商拓客漏斗与分层总览', '采购商筛选及分组'),
    ('全库与有联系方式漏斗口径', '买方总数和筛选范围'),
    ('核验贸易实体信用底座', '核对贸易主体的信用记录'),
    ('纳入邮件培育池，结合', '建议先核对近期交易日期，确认经由'),
    ('全库漏斗与可触达转化', '买方数量及联系方式'),
    ('双触达(电话+邮箱)', '留有电话和邮箱'),
    ('电话 + 邮箱双触达', '同时留有电话和邮箱'),
    ('含可触达联系方式买方', '留有联系方式的买方'),
    ('具备稳定复购开发价值', '建议结合最近一笔交易的日期核对后续需求'),
    ('边界披露与研判要点', '统计范围及注意事项'),
    ('可触达联系通道构成', '联系方式类型'),
    ('含电话与邮箱双触达', '同时留有电话和邮箱'),
    ('合规时效双轨总评', '合规核查结果'),
    ('出海格局横向对标', '进出口情况比较'),
    ('有持续提单放量的', '提单数量持续增加的'),
    ('电话和邮箱双触达', '留有电话和邮箱'),
    ('电话+邮箱双触达', '留有电话和邮箱'),
    ('风险研判与口径', '风险事项及统计范围'),
    ('在役活跃采购商', '近期有交易的采购商'),
    ('精准筛选可触达', '留有联系方式'),
    ('筛选可触达买方', '列有联系方式的买方'),
    ('联系方式可触达', '联系方式披露'),
    ('排名靠前的买方', '采购记录较多的买方'),
    ('合规时效双轨', '近期与历史合规记录'),
    ('外贸招聘脉冲', '外贸岗位发布情况'),
    ('实务推进上应', '建议'),
    ('可触达筛选池', '留有联系方式的买方'),
    ('触达条件良好', '联系方式较完整'),
    ('触达渠道拆解', '联系方式分布'),
    ('破冰切入建议', '联系建议'),
    ('邮箱可触达', '留有邮箱'),
    ('部分可触达', '部分留有联系方式'),
    ('触达与港口', '联系方式与港口'),
    ('未分类桶', '未分类记录'),
    ('单已剥离', '单未计入'),
    ('合规双轨', '合规记录'),
    ('出海团队', '外贸团队'),
    ('优势印证', '比较结果'),
    ('研判维度', '分析项目'),
    ('历史陈案', '历史案件'),
    ('可触达率', '联系方式披露比例'),
    ('可触达池', '有联系方式的买方'),
    ('触达通道', '联系方式'),
    ('触达覆盖', '联系方式覆盖'),
    ('直客提纯', '直接采购商筛选'),
    ('精准破冰', '联系采购方'),
    ('强力背书', '参考资料'),
    ('可触达', '有联系方式'),
    ('双触达', '同时留有电话和邮箱'),
    ('提纯出', '筛选出'),
    ('提纯', '筛选'),
    ('高达', '共'),
    ('严控', '注意核查'),
)
_REPORT_FIELDS = frozenset({
    "summary", "abstract", "executive_summary", "headline", "body", "feature", "evidence",
    "interpretation", "topic", "sentence", "conclusion", "tag", "scope_note", "data_scope",
    "attention_points", "attention_text", "reference_basis", "limit", "hint", "label", "match_type",
    "action", "summary_text", "summary_line", "action_takeaway", "methodology_note", "fto_disclaimer",
    "executive_judgment", "source_tag", "pool_tag", "处理方式", "发现情况", "问题类型",
    'outreach_pitch', 'note', 'dimension', 'metric_value', 'risk_level', 'methodology',
})


def _refresh_report_copy(bundle: Dict[str, Any]) -> None:
    """Update earlier report prose only. Keep record titles, source text, codes and totals intact."""
    def rewrite(value, field):
        if isinstance(value, str) and field in _REPORT_FIELDS:
            for old, new in _REPORT_COPY:
                value = value.replace(old, new)
            return value
        if isinstance(value, list):
            for index, item in enumerate(value):
                value[index] = rewrite(item, field)
            return value
        if isinstance(value, dict):
            for key, item in value.items():
                value[key] = rewrite(item, key)
            return value
        return value

    # Titles in original records (news, patents, projects) and all identifier fields stay as supplied.
    for key in ("title", "subtitle", "summary", "abstract", "executive_summary", "executive_highlights",
                "insights", "data_insights", "decision_evidence", "metrics", "caliber", "caliber_formal",
                "synthesized_conclusions", "representative_records", "core_analysis"):
        if key in bundle:
            bundle[key] = rewrite(bundle[key], "headline" if key in ("title", "subtitle") else key)
    for item in bundle.get("executive_highlights") or []:
        if isinstance(item, dict) and "title" in item:
            item["title"] = rewrite(item["title"], "headline")
    for key in ("quality_report", "data_hygiene"):
        source = bundle.get("data_source") or {}
        if key in source:
            source[key] = rewrite(source[key], key)


def _scrub_user_copy(obj: Any, *, key: str = "") -> Any:
    if key in (
        "mcp_server", "mcp_servers", "server", "server_name", "server_dir",
        "tool", "tools", "analysis_mode", "scenario_mode", "keywordType", "schema_version",
        "report_type", "domain", "kind", "path", "url",
    ):
        return obj
    if key == "products" and isinstance(obj, list):
        return [_scrub_user_copy(x) for x in obj]
    if isinstance(obj, str):
        return sanitize_scope_copy(obj)
    if isinstance(obj, list):
        return [_scrub_user_copy(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _scrub_user_copy(v, key=str(k)) for k, v in obj.items()}
    return obj


def _clean_v2_bundle(payload: Mapping[str, Any]) -> Dict[str, Any]:
    out = _scrub_user_copy(copy.deepcopy(dict(payload)))
    out["schema_version"] = "v3"
    ds = out.setdefault("data_source", {})
    ds.pop("semantic_review", None)
    for k in ("abstract", "summary"):
        if out.get(k):
            out[k] = sanitize_scope_copy(out[k])
    if isinstance(out.get("executive_summary"), list):
        out["executive_summary"] = [sanitize_scope_copy(x) for x in out["executive_summary"]]
    if isinstance(out.get("caliber"), dict) and out["caliber"].get("limit"):
        out["caliber"]["limit"] = sanitize_scope_copy(out["caliber"]["limit"])
    return out


def _purge_retired_files(out_dir: pathlib.Path) -> None:
    for legacy_name in ("report.html", "report.md"):
        leg = out_dir / legacy_name
        if leg.is_file():
            leg.unlink()
    for pat in RETIRED_EXT_GLOBS:
        for stale in out_dir.glob(pat):
            if stale.is_file():
                stale.unlink()


def compile_deliverables(
    payload: Mapping[str, Any],
    output_dir: pathlib.Path,
    *,
    ai_insights: Optional[Mapping[str, Any]] = None,
    emit_pdf: bool = False,
) -> Dict[str, Any]:
    _ = emit_pdf  # Deprecated compatibility no-op under V3 Word + Excel + data.json spec
    _ndg_dir = str(pathlib.Path(__file__).resolve().parent)
    if _ndg_dir not in sys.path:
        sys.path.insert(0, _ndg_dir)
    from no_data_guard import abort_if_no_data as _abort_if_no_data

    _abort_if_no_data(payload, domain_slug="customs-skill", domain_label="海关进出口与海外买家")
    out_dir = pathlib.Path(output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    # Purge stale retired & old compiled artifacts
    _purge_retired_files(out_dir)
    for old_f in list(out_dir.glob("*.docx")) + list(out_dir.glob("*.xlsx")):
        if old_f.is_file() and not old_f.name.startswith("~$"):
            old_f.unlink()

    bundle = _clean_v2_bundle(payload)
    if isinstance(ai_insights, Mapping) and ai_insights:
        bundle = _merge_ai_insights(bundle, ai_insights)

    from report_evidence import enrich_report
    enrich_report(bundle, "customs")
    _refresh_report_copy(bundle)

    scen_mode = resolve_scenario_mode(bundle)
    meta = get_scenario_meta(scen_mode)
    core = bundle.setdefault("core_analysis", {})
    ds = bundle.setdefault("data_source", {})
    ds["scenario_mode"] = scen_mode
    subj = bundle.get("subject") or {}

    if scen_mode in ("enterprise", "overseas_buyers") and "customs_trade" not in core:
        core["customs_trade"] = build_customs_trade_model(bundle, dry_run=bool(ds.get("dry_run")))

    safe_name = _safe_filename(
        str(subj.get("enterprise") or subj.get("keywords") or subj.get("matchKeyword") or subj.get("match_raw") or meta["label"])
    )
    docx_path = out_dir / f"{meta['docx_prefix']}_{safe_name}.docx"
    xlsx_path = out_dir / f"{meta['xlsx_prefix']}_{safe_name}.xlsx"
    data_path = out_dir / "data.json"

    # 1. Build Excel workbook (.xlsx) & render ECharts SVGs strictly in memory (ZERO .html written to disk)
    if scen_mode == "compare":
        build_compare_workbook(bundle, xlsx_path)
        in_memory_html = render_compare_cockpit_html(bundle)
    elif scen_mode == "targeted_buyers":
        build_targeted_buyers_workbook(bundle, xlsx_path)
        in_memory_html = render_targeted_buyers_cockpit_html(bundle)
    else:
        build_customs_workbook(bundle, xlsx_path)
        in_memory_html = render_customs_board_html(bundle)

    # 2. Build institutional Word (.docx) with 2x Retina PNG charts rasterized in-memory
    build_scenario_docx(bundle, docx_path, cockpit_html=in_memory_html)

    # 3. Write structured data.json & fresh data_insights
    deliverables: List[Dict[str, str]] = [
        {"kind": "docx", "title": f"{meta['docx_prefix']}（Word）", "path": str(docx_path)},
        {"kind": "xlsx", "title": f"{meta['xlsx_prefix']}（Excel）", "path": str(xlsx_path)},
        {"kind": "data_json", "title": "结构化分析数据包", "path": str(data_path)},
    ]
    bundle["deliverables"] = deliverables
    from data_insights_engine import build_data_insights as _build_di

    bundle["data_insights"] = _build_di(bundle)
    data_path.write_text(json_dumps(bundle, pretty=True), encoding="utf-8")

    # 4. Apply institutional Word layout flow (injects colored one-sentence 「数据洞察」 before Chapter 1)
    from report_layout_flow import apply_institutional_docx_flow as _apply_docx_flow

    _apply_docx_flow(docx_path, bundle)

    # Final safeguard: ensure zero retired files remain on disk
    _purge_retired_files(out_dir)

    from workbook_metric_sheet import add_workbook_metrics
    add_workbook_metrics(deliverables, bundle, sanitize_scope_copy=sanitize_scope_copy)

    from workbook_style import style_deliverables
    style_deliverables(deliverables, bundle)

    gate = verify_directory(out_dir)
    return {
        "ok": gate["ok"],
        "output_dir": str(out_dir),
        "scenario_mode": scen_mode,
        "ai_insights_applied": bool((bundle.get("data_source") or {}).get("ai_insights_applied")),
        "deliverables": deliverables,
        "verify_gate": gate,
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="V3 Step 2: Compile data.json (+ optional ai_insights.json) into final Word (.docx) + Excel (.xlsx) + data.json deliverables."
    )
    parser.add_argument("--input", required=True, help="Input data.json path")
    parser.add_argument("--insights", help="Optional ai_insights.json from host AI agent")
    parser.add_argument("--output-dir", required=True, help="Output directory")
    parser.add_argument("--pdf", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()

    payload = json.loads(pathlib.Path(args.input).expanduser().resolve().read_text(encoding="utf-8"))
    ai_ins = json.loads(pathlib.Path(args.insights).expanduser().resolve().read_text(encoding="utf-8")) if args.insights else None
    res = compile_deliverables(payload, pathlib.Path(args.output_dir), ai_insights=ai_ins, emit_pdf=args.pdf)
    print_json(res)
    if not res["ok"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
