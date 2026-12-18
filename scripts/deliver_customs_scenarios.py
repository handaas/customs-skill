#!/usr/bin/env python3
"""Bespoke V2 multi-format deliverables for `compare` and `targeted_buyers` customs scenarios.

Self-contained generator producing four synchronized institutional deliverables:
  1. Flagship Dual-Mode HTML (Interactive Board + native @media print A4/PDF + offline ECharts SVGs)
  2. Multi-sheet Excel Workbook (.xlsx)
  3. Editable Word Report (.docx) with full-bleed Navy/Gold cover & 2x Retina PNG figures
  4. Executive IM Markdown Brief (.md)
"""
from __future__ import annotations

from collections import Counter
import html as _html
import io
import json
import math
import pathlib
import re
import unicodedata
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import risk_time_split as _rts
from customs_scenarios import (
    _ENERGY_VERTICAL_RE,
    _LOGISTICS_3PL_RE,
    get_scenario_meta,
    hs_label,
    resolve_scenario_mode,
)
from customs_trade_model import build_customs_trade_model
from static_charts import embed_static_charts
from v2_visual_kit import (
    DOMAIN_GLOSSARY,
    V2_ENHANCE_CSS,
    _extract_caliber,
    highlight_conclusion_html,
    highlight_conclusion_markdown,
    sanitize_scope_copy,
)

# --------------------------------------------------------------------------- #
# Scenario glossaries
# --------------------------------------------------------------------------- #

_SCENARIO_GLOSSARY: Dict[str, List[Tuple[str, str]]] = {
    "compare": [
        ("出口目的国集中度（CR3 / CR5 / HHI）", "CR3/CR5 为前 3/5 大出口目的国合计出口额占比（推算）；HHI（赫芬达尔指数，0–10000）为各有效目的国占比平方和，低于 1500 代表全球多元分散，高于 2500 代表单一或少数市场高度集中。"),
        ("重合市场 vs 独占市场", "重合市场指对标各方均有公开出口记录的国家/地区，适合开展正面市场份额与大客户攻防；独占市场指仅单方形成出口突破的地区，适合评估差异化全球化纵深。"),
        ("完整年度与 YTD 口径", "年度同比增速与历史峰值严格采用相邻完整自然年度计算；当前未完整年度（YTD）单独标注展示，不与完整年度直接做同比计算。"),
        ("进出口双向协同", "同时核查多年度出口趋势与进口趋势，区分纯出口制造型主体与具备核心原材料/设备全球双向采购能力的跨国供应链主体。"),
        ("外贸岗位发布情况（近3月占比）", "统计近三个月外贸相关岗位招聘数及其占历史累计招聘数比例，并提取海外/境外招聘城市据点，作为企业海外渠道与本地化团队扩张的先行信号。"),
        ("当前及历史合规记录", "穿透各对标主体及对外投资子公司的行政处罚与经营异常，按「当前在列/近12个月」与「12个月前/已移出」严格分轨研判，避免历史已结记录误伤当前信用评价。"),
    ],
    "targeted_buyers": [
        ("买方总数和联系方式筛选范围", "全库基数为目标商品词与国别条件下的公开提单买方总量；联系方式筛选结果仅表示记录中列有电话或邮箱，尚未验证能否联系到采购人员。"),
        ("提单货代 / 3PL 通道方分离", "全球提单收货人常登记为国际货运代理、船代或 3PL 物流商；通过多语种物流规则自动隔离通道方并单列专区，确保 B2B 拓客名录聚焦真实终端采购决策人。"),
        ("近12个月活跃交易状态", "以最近交易日期距今 12 个月为窗口切分，优先核查近 12 个月有交易且提单数量持续增加的采购商，确认其近期采购需求。"),
        ("CRM 拓客优先级（P0 / P1 / P2）", "满分 100 分的确定性分层评分，综合近12月活跃度、留有电话和邮箱、历史订单频次、已披露采购额规模及能源/电气垂类相关性推算，用于指导销售首轮排期。"),
        ("共现 6 位 HS 编码", "统计目标采购商历史提单中除核心检索品外高频同时采购的 6 位海关商品编码，用于识别配套产品组合报价与交叉销售机会。"),
        ("同时留有电话和邮箱", "采购商同时留有电话和邮箱时，可先确认采购部门及其偏好的联系渠道。"),
    ],
    "enterprise": [
        ("出口目的国集中度（CR3 / HHI）", "CR3 为前 3 大有效出口目的国合计出口额占比（推算）；HHI（赫芬达尔指数，0–10000）为各有效目的国占比平方和，≥2500 提示单一市场高度依赖，<1500 代表全球多元分散。"),
        ("完整年度与 YTD 隔离", "年度同比增速与历史峰值严格采用相邻完整自然年度计算；当年未完整年度（YTD）单独标注展示，缺年不插值。"),
        ("具体 HS 编码与未分类记录隔离", "统计主营品类 CR3 集中度时严格剥离“其他/未分类”聚合桶，避免非具体商品编码掩盖真实出口核心品类结构。"),
        ("进出口双向趋势", "结合多年度出口趋势与进口趋势判断企业属于纯出口制造型，还是具备核心设备/原料全球采购能力的双向供应链主体。"),
        ("母公司与核心外贸子公司分列", "大型集团常通过供应链或贸易子公司报关，母公司本级与子公司记录严格按所属主体分列展示，不作未去重直接混加。"),
        ("当前及历史合规记录", "穿透外贸主主体及关联子公司行政处罚与经营异常，严格区分「当前在列/近12个月」与「12个月前/已移出」，避免历史记录误伤当前信用。"),
    ],
    "overseas_buyers": [
        ("全库匹配总量 vs 入库开发样本", "全库匹配总量为当前商品词、国别与联系方式条件下的公开提单买方基数；入库样本为本次多页采集纳入量化排序与分层分析的买方名录。"),
        ("直客与国际货代 / 3PL 通道方分离", "全球提单收货人常登记为国际货运代理、船代或 3PL 物流商；通过多语种物流词典自动隔离通道方并单列专区，确保优先直拓名录聚焦真实终端采购决策人。"),
        ("高频稳定买方（≥20 单 / ≥100 单）", "按历史公开提单频次分层，优先锁定 ≥20 单的稳定复购买方与 ≥100 单的高频大买家，区分长期稳定采购商与偶发试单买家。"),
        ("同时留有电话和邮箱覆盖率", "核查名录中同时具备联系电话与联系邮箱标识的买方占比，联系方式是否有效、是否属于采购部门，需另行确认。"),
        ("高频共现 6 位 HS 编码", "汇总样本海外买方历史提单中除主检索品外最常同步采购的 6 位海关编码，用于识别配套产品组合报价与交叉销售线索。"),
        ("披露金额与空值口径", "部分国家或航线提单不公开货值金额，统一标注为“-”；样本披露采购额合计仅统计已公开金额记录，不作人工外推估算。"),
    ],
}

# --------------------------------------------------------------------------- #
# HTML shared styling & interactive JS
# --------------------------------------------------------------------------- #

_INTERACTIVE_JS = r"""
function filterTableRows(inputId, bodyId, selId, selCol, sel2Id, sel2Col){
  var q = (document.getElementById(inputId) ? document.getElementById(inputId).value : '').trim().toLowerCase();
  var sv = (selId && document.getElementById(selId)) ? document.getElementById(selId).value : '';
  var sv2 = (sel2Id && document.getElementById(sel2Id)) ? document.getElementById(sel2Id).value : '';
  var tbody = document.getElementById(bodyId);
  if(!tbody) return;
  var filtering = !!(q || sv || sv2);
  var shown = 0;
  tbody.querySelectorAll('tr').forEach(function(tr){
    if(tr.classList.contains('empty-row')) return;
    var okQ = !q || tr.textContent.toLowerCase().indexOf(q) >= 0;
    var okS = true;
    if(sv && typeof selCol === 'number'){
      var td = tr.children[selCol];
      okS = td ? td.textContent.trim().indexOf(sv) >= 0 : false;
    }
    var okS2 = true;
    if(sv2 && typeof sel2Col === 'number'){
      var td2 = tr.children[sel2Col];
      okS2 = td2 ? td2.textContent.trim().indexOf(sv2) >= 0 : false;
    }
    var okFold = filtering || tr.getAttribute('data-expanded') === '1' || !tr.classList.contains('row-extra');
    var vis = okQ && okS && okS2 && okFold;
    tr.style.display = vis ? 'table-row' : 'none';
    if(vis) shown++;
  });
  var pill = document.getElementById(bodyId + '_cnt');
  if(pill) pill.textContent = '当前显示 ' + shown + ' 条';
}

function toggleFoldRows(bodyId, btn){
  var tbody = document.getElementById(bodyId);
  if(!tbody) return;
  var nextOpen = btn.getAttribute('data-open') !== '1';
  btn.setAttribute('data-open', nextOpen ? '1' : '0');
  tbody.querySelectorAll('tr.row-extra').forEach(function(tr){
    tr.setAttribute('data-expanded', nextOpen ? '1' : '0');
    tr.style.display = nextOpen ? 'table-row' : 'none';
  });
  var tot = btn.getAttribute('data-total') || '';
  var lim = btn.getAttribute('data-limit') || '20';
  btn.textContent = nextOpen ? ('收起至前 ' + lim + ' 条') : ('展开全部 ' + tot + ' 条');
  var vis = 0;
  tbody.querySelectorAll('tr').forEach(function(tr){
    if(!tr.classList.contains('empty-row') && window.getComputedStyle(tr).display !== 'none') vis++;
  });
  var pill = document.getElementById(bodyId + '_cnt');
  if(pill) pill.textContent = '当前显示 ' + vis + ' 条';
}

function exportScenarioCsv(tableId, filename){
  var tbl = document.getElementById(tableId);
  if(!tbl) return;
  var rows = [];
  tbl.querySelectorAll('tr').forEach(function(tr){
    if(tr.classList.contains('empty-row')) return;
    if(tr.style.display === 'none' && !tr.classList.contains('row-extra')) return;
    var cols = [];
    tr.querySelectorAll('th,td').forEach(function(cell){
      var t = (cell.textContent || '').replace(/\s+/g, ' ').trim().replace(/"/g, '""');
      cols.push('"' + t + '"');
    });
    if(cols.length) rows.push(cols.join(','));
  });
  var blob = new Blob(['\uFEFF' + rows.join('\n')], {type: 'text/csv;charset=utf-8;'});
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(function(){ URL.revokeObjectURL(a.href); a.remove(); }, 300);
}

(function(){
  if(typeof echarts === 'undefined' || typeof handaasChartOption !== 'function') return;
  var charts = [];
  document.querySelectorAll('.chart-frame').forEach(function(frame){
    var c = frame.querySelector('.chart-canvas');
    if(!c) return;
    try{
      var spec = JSON.parse(c.getAttribute('data-spec') || 'null');
      var opt = handaasChartOption(spec);
      if(!opt) return;
      var inst = echarts.init(c);
      inst.setOption(opt);
      frame.setAttribute('data-chart-state', 'ready');
      charts.push(inst);
    }catch(e){}
  });
  if(charts.length){
    window.addEventListener('resize', function(){
      charts.forEach(function(ch){ try{ ch.resize(); }catch(e){} });
    });
  }
})();
"""


def _esc(val: Any) -> str:
    return _html.escape(str(val if val is not None else "-"), quote=True)


def _sec_head(num: str, title: str, sub: str = "", badge: str = "") -> str:
    sub_h = f'<p class="bv-sec-sub">{_esc(sub)}</p>' if sub else ""
    bdg_h = f'<span class="v2-badge">{_esc(badge)}</span>' if badge else ""
    return (
        '<div class="bv-sec-head"><div>'
        f'<div class="bv-sec-title-row"><span class="bv-sec-num">{_esc(num)}</span><h2 class="bv-sec-h2">{_esc(title)}</h2></div>'
        f'{sub_h}</div>{bdg_h}</div>'
    )


def _caliber_bento_html(cf: Mapping[str, Any]) -> str:
    pts = [p for p in (cf.get("attention_points") or []) if str(p or "").strip()]
    attn_cards = "".join(
        f'<div class="bv-attn-item"><span class="bv-attn-num">{i:02d}</span><span>{highlight_conclusion_html(pt)}</span></div>'
        for i, pt in enumerate(pts, start=1)
    )
    attn_html = (
        f'<div class="bv-cal-attn"><div class="bv-cal-k">需要注意的点</div><div class="bv-attn-grid">{attn_cards}</div></div>'
        if attn_cards else ""
    )
    return (
        '<div class="bv-bento-caliber">'
        '<div class="bv-cal-top">'
        f'<div class="bv-cal-box"><div class="bv-cal-k">数据范围</div><div class="bv-cal-v">{highlight_conclusion_html(cf.get("data_scope") or "-")}</div></div>'
        f'<div class="bv-cal-box ref"><div class="bv-cal-k">参考依据</div><div class="bv-cal-v">{highlight_conclusion_html(cf.get("reference_basis") or "-")}</div></div>'
        '</div>'
        f'{attn_html}'
        '</div>'
    )


def _hygiene_cards_html(hyg: Mapping[str, Any]) -> str:
    raw_c = int(hyg.get("raw_records") or 0)
    cln_c = int(hyg.get("clean_records") or 0)
    ded_c = int(hyg.get("dedup_removed") or 0)
    ano_c = int(hyg.get("anomaly_count") or 0)
    funnel = (
        '<div class="bv-funnel">'
        f'<div class="bv-fcard"><div class="bv-flbl">原始核查记录</div><div class="bv-fval">{raw_c:,} 条</div></div>'
        f'<div class="bv-fcard ok"><div class="bv-flbl">清洗有效可用</div><div class="bv-fval">{cln_c:,} 条</div></div>'
        f'<div class="bv-fcard info"><div class="bv-flbl">去重归并拦截</div><div class="bv-fval">{ded_c:,} 条</div></div>'
        f'<div class="bv-fcard warn"><div class="bv-flbl">隔离/标注事项</div><div class="bv-fval">{ano_c:,} 项</div></div>'
        '</div>'
    )
    cards = "".join(
        '<article class="bv-issue-card">'
        f'<div class="bv-issue-head"><span class="bv-issue-title">{_esc(x.get("问题类型") or "数据核查")}</span><span class="bv-issue-badge">已核查处理</span></div>'
        f'<div class="bv-issue-find"><strong>发现情况：</strong>{highlight_conclusion_html(x.get("发现情况") or "-")}</div>'
        f'<div class="bv-issue-fix"><strong>处理方式：</strong>{highlight_conclusion_html(x.get("处理方式") or "-")}</div>'
        '</article>'
        for x in (hyg.get("findings_and_actions") or [])
    )
    return f'{funnel}<div class="bv-issue-grid">{cards}</div>'


def _glossary_html(glossary: Sequence[Tuple[str, str]]) -> str:
    items = "".join(
        f'<div class="bv-gloss-item"><div class="bv-gloss-term">{_esc(t)}</div><div class="bv-gloss-def">{_esc(d)}</div></div>'
        for t, d in glossary
    )
    return f'<div class="bv-gloss-grid">{items}</div>'


def _chart_card_html(title: str, subtitle: str, spec: Mapping[str, Any]) -> str:
    spec_json = _html.escape(json.dumps(spec, ensure_ascii=False), quote=True)
    sub = f'<div class="chart-sub">{_esc(subtitle)}</div>' if subtitle else ""
    return (
        '<div class="chart-card">'
        f'<div class="panel-title"><span>{_esc(title)}</span><span class="badge">矢量图表</span></div>'
        f'{sub}'
        f'<div class="chart-canvas" data-chart="{_esc(spec.get("type", "bar"))}" data-spec="{spec_json}"></div>'
        '</div>'
    )


def _exec_strip_html(cards: Sequence[Mapping[str, Any]], gen_date: str, tag_label: str) -> str:
    parts: List[str] = []
    for c in cards[:4]:
        tone = str(c.get("tone") or "navy")
        cls = f"exec-card tone-{tone}" if tone in ("accent", "warn", "ok", "risk") else "exec-card"
        parts.append(
            f'<div class="{cls}">'
            f'<div class="exec-head"><span class="exec-tag">{_esc(c.get("tag", "核心结论"))}</span>'
            f'<strong class="exec-title">{_esc(c.get("title", ""))}</strong></div>'
            f'<div class="exec-body">{highlight_conclusion_html(c.get("body", ""))}</div>'
            '</div>'
        )
    return (
        '<section class="exec-strip" id="v2-exec">'
        '<div class="exec-strip-head">'
        f'<span class="exec-strip-pill">{_esc(tag_label)}</span>'
        f'<span class="exec-strip-meta">数据生成日期：{_esc(gen_date)} ｜ 多维结构化交叉核验</span>'
        '</div>'
        f'<div class="exec-grid">{"".join(parts)}</div>'
        '</section>'
    )


def _scenario_html_shell(
    *,
    title: str,
    subject_name: str,
    hero_sub: str,
    hero_pill: str,
    nav_links: Sequence[Tuple[str, str]],
    body_html: str,
    gen_date: str,
) -> str:
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""
    nav_html = (
        '<nav class="v2-quicknav" aria-label="板块快速导航"><div class="v2-quicknav-in">'
        '<span style="font-size:11.5px;font-weight:700;color:var(--muted);">板块直达：</span>'
        + "".join(f'<a class="v2-qlink" href="{h}">{_esc(l)}</a>' for h, l in nav_links)
        + '</div></nav>'
    )
    doc = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(subject_name)} · {_esc(title)}</title>
<style>
:root {{
  --bg:#f4f7fb; --card:#ffffff; --ink:#0f172a; --muted:#64748b;
  --navy:#0f3a6e; --accent:#0284c7; --border:#dbe5f0; --badge:#e8f2fc; --badge-fg:#0b4f94;
}}
body.theme-dark {{
  --bg:#09111f; --card:#101c30; --ink:#e2e8f0; --muted:#94a3b8;
  --navy:#1d4ed8; --accent:#38bdf8; --border:#1e304d; --badge:#172b4d; --badge-fg:#93c5fd;
}}
*{{box-sizing:border-box;}}
html{{scroll-behavior:smooth;}}
body{{margin:0;font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei','Noto Sans CJK SC','Noto Sans SC','Source Han Sans SC','WenQuanYi Micro Hei',sans-serif;background:var(--bg);color:var(--ink);line-height:1.55;}}
.topbar{{background:linear-gradient(120deg,#082040,#0f4c81 62%,#0284c7);color:#fff;padding:20px 26px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:14px;}}
.topbar-title-row{{display:flex;align-items:center;gap:10px;flex-wrap:wrap;}}
.topbar h1{{margin:0;font-size:20px;letter-spacing:.2px;}}
.hero-pill{{background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.32);color:#fff;padding:2px 10px;border-radius:999px;font-size:11px;font-weight:700;}}
.sub{{font-size:12px;opacity:.9;margin-top:5px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}
.btn{{border:1px solid rgba(255,255,255,.35);background:rgba(255,255,255,.12);color:#fff;padding:7px 12px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn:hover{{background:rgba(255,255,255,.24);}}
.btn-primary{{background:#ffffff;color:#0b2952;border-color:#ffffff;font-weight:700;}}
.btn-mini{{border:1px solid var(--border);background:var(--bg);color:var(--ink);padding:4px 10px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn-mini:hover{{background:var(--navy);color:#fff;border-color:var(--navy);}}
.wrap{{max-width:1380px;margin:0 auto;padding:18px 20px 44px;display:flex;flex-direction:column;gap:16px;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(215px,1fr));gap:12px;}}
.kpi{{background:var(--bg);border:1px solid var(--border);border-top:3px solid var(--navy);border-radius:10px;padding:12px 14px;}}
.kpi .label{{font-size:12px;color:var(--muted);font-weight:600;}}
.kpi .val{{font-size:20px;font-weight:800;color:var(--navy);margin:4px 0;font-variant-numeric:tabular-nums;}}
body.theme-dark .kpi .val{{color:var(--accent);}}
.kpi .hint{{font-size:11.5px;color:var(--muted);line-height:1.45;}}
.chart-grid{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px;}}
@media (max-width:920px){{.chart-grid{{grid-template-columns:1fr;}}}}
.chart-card,.card{{background:var(--card);border:1px solid var(--border);border-radius:11px;padding:16px 18px;scroll-margin-top:56px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:8px;border-bottom:2px solid var(--border);padding-bottom:6px;display:flex;justify-content:space-between;align-items:center;gap:8px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-sub{{font-size:11.5px;color:var(--muted);margin:-2px 0 8px;}}
.chart-canvas{{width:100%;height:300px;}}
.card-head-row{{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;}}
.filter-bar{{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px;}}
.filter-bar input[type="search"],.filter-bar select{{padding:6px 10px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:12.5px;}}
.filter-bar input[type="search"]{{min-width:240px;}}
.cnt-pill{{font-size:11.5px;color:var(--muted);margin-left:auto;}}
table{{width:100%;border-collapse:collapse;font-size:12.2px;}}
th{{background:var(--navy);color:#fff;text-align:left;padding:8px 10px;font-weight:600;white-space:nowrap;}}
td{{padding:7.5px 10px;border-bottom:1px solid var(--border);vertical-align:top;}}
tbody tr:nth-child(even){{background:rgba(148,163,184,.05);}}
.badge{{display:inline-block;padding:2px 8px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11px;font-weight:600;white-space:nowrap;}}
.pill-ok{{display:inline-block;padding:2px 8px;border-radius:999px;background:#dcfce7;color:#166534;font-size:11px;font-weight:700;white-space:nowrap;}}
.pill-warn{{display:inline-block;padding:2px 8px;border-radius:999px;background:#fef3c7;color:#92400e;font-size:11px;font-weight:700;white-space:nowrap;}}
.pill-risk{{display:inline-block;padding:2px 8px;border-radius:999px;background:#fee2e2;color:#b91c1c;font-size:11px;font-weight:700;white-space:nowrap;}}
.pill-p0{{display:inline-block;padding:2px 8px;border-radius:999px;background:#0f3a6e;color:#fff;font-size:11px;font-weight:700;white-space:nowrap;}}
.pill-p1{{display:inline-block;padding:2px 8px;border-radius:999px;background:#0284c7;color:#fff;font-size:11px;font-weight:700;white-space:nowrap;}}
.row-extra{{display:none;}}tr.row-extra[data-expanded="1"],tr.row-extra[data-open="1"]{{display:table-row;}}
.num-col{{text-align:right;font-variant-numeric:tabular-nums;font-weight:600;white-space:nowrap;}}
{V2_ENHANCE_CSS}
@media print{{
  .actions,.filter-bar,.btn-mini,.v2-quicknav{{display:none !important;}}
  .chart-grid{{grid-template-columns:repeat(2,minmax(0,1fr)) !important;gap:10px !important;}}
  .chart-frame{{height:245px !important;}}
}}
</style>
</head>
<body>
<header class="topbar">
  <div>
    <div class="topbar-title-row">
      <h1>{_esc(subject_name)} · {_esc(title)}</h1>
      <span class="hero-pill">{_esc(hero_pill)}</span>
    </div>
    <div class="sub">{_esc(hero_sub)}</div>
  </div>
  <div class="actions">
    <button class="btn" onclick="document.body.classList.toggle('theme-dark')">深浅切换</button>
    <button class="btn btn-primary" onclick="window.print()">打印 / 导出 PDF</button>
  </div>
</header>
{nav_html}
<main class="wrap">
{body_html}
<footer class="v2-print-footer">{_esc(subject_name)} · {_esc(title)}（A4 打印视图） · 生成日期 {_esc(gen_date)}</footer>
</main>
<script>{vendor_js}</script>
<script>{_INTERACTIVE_JS}</script>
</body>
</html>"""
    if 'class="chart-canvas"' in doc:
        return embed_static_charts(doc, vendor_path)
    return doc


# --------------------------------------------------------------------------- #
# 1. HTML Renderers (`compare` & `targeted_buyers`)
# --------------------------------------------------------------------------- #

def render_compare_cockpit_html(payload: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    m = core.get("peer_compare") or {}
    peers: List[Dict[str, Any]] = list(m.get("peers") or [])
    overlaps: List[Dict[str, Any]] = list(m.get("overlapping_markets") or [])
    exclusives: List[Dict[str, Any]] = list(m.get("exclusive_markets") or [])
    kpis = m.get("kpis") or {}
    charts = m.get("charts") or {}
    dual = payload.get("risk_dual_track") or m.get("risk_dual_track") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    sname = str(m.get("subject_name") or "多企出海对标")

    sec = 0

    def _sh(title: str, sub: str = "", badge: str = "") -> str:
        nonlocal sec
        sec += 1
        return _sec_head(f"{sec:02d}", title, sub, badge)

    blocks: List[str] = []
    blocks.append(_exec_strip_html(m.get("executive_highlights") or [], gen_date, "核心出海格局研判摘要"))

    # 01 Caliber
    blocks.append(
        '<section class="card" id="v2-caliber">'
        + _sh("口径与边界", "明确对标企业、全量目的国与多年度进出口统计口径及阅读提示", "数据范围 · 参考依据 · 注意事项")
        + _caliber_bento_html(m.get("caliber_formal") or {})
        + '</section>'
    )

    # 02 Data Issues & Hygiene
    blocks.append(
        '<section class="card" id="v2-issues">'
        + _sh("数据问题发现以及处理方式", "透明披露全量目的国拉取、未披露目的国桶隔离、YTD 区分及风险时效切分", "透明披露 · 口径对齐")
        + _hygiene_cards_html(m.get("data_hygiene") or {})
        + '</section>'
    )

    # 03 KPIs + Comprehensive Peer Matrix + 4 Charts
    kpi_html = (
        '<div class="kpi-grid">'
        f'<div class="kpi"><div class="label">参与对标出海企业</div><div class="val">{kpis.get("peer_count", len(peers))} 家</div><div class="hint">{" ｜ ".join(p["short_name"] for p in peers)}</div></div>'
        f'<div class="kpi"><div class="label">已披露出口总额合计</div><div class="val">{_esc(kpis.get("combined_export_usd_display", "-"))}</div><div class="hint">覆盖最长 {max((p["export_years"] for p in peers), default=0)} 个出口年度</div></div>'
        f'<div class="kpi"><div class="label">正面重合出口目的国</div><div class="val">{len(overlaps)} 国</div><div class="hint">独占市场合计 {len(exclusives)} 国（全量拉取无截断）</div></div>'
        f'<div class="kpi"><div class="label">近3月外贸岗位发布情况</div><div class="val">{int(kpis.get("total_recruit_3m") or 0):,} 岗</div><div class="hint">当前/近12月合规风险 {kpis.get("current_compliance_alerts", 0)} 项 · 历史已结 {kpis.get("historical_compliance_records", 0)} 项</div></div>'
        '</div>'
    )
    peer_tr = "".join(
        f'<tr><td><strong>{_esc(p["name"])}</strong><div style="font-size:11px;color:var(--muted);">出口年度：{p["export_years"]}年（{_esc(p["year_span"])}） ｜ 进口：{p["import_years"]}年（{_esc(p["import_total_usd_display"])}）</div></td>'
        f'<td class="num-col">{_esc(p["export_total_usd_display"])}<div style="font-size:11px;color:var(--muted);">{p["export_total_orders"]:,} 单</div></td>'
        f'<td class="num-col">{_esc(p["latest_full_usd_display"])}<div style="font-size:11px;color:var(--muted);">峰值 {p["peak_year"]}({_esc(p["peak_usd_display"])})</div></td>'
        f'<td><span class="{"pill-ok" if (p.get("yoy_pct") or 0) > 0 else "pill-warn"}">{_esc(p["yoy_label"])}</span></td>'
        f'<td class="num-col">{p["valid_country_count"]} 国<div style="font-size:11px;color:var(--muted);">拉取 {p["region_fetched_total"]}/{p["region_upstream_total"]}</div></td>'
        f'<td><strong>Top1：{_esc(p["top1_country"])}({p["top1_share_pct"]:.1f}%)</strong><div style="font-size:11px;color:var(--muted);">CR3 约 {p["cr3_pct"]:.1f}% ｜ HHI {p["hhi_usd"]:.0f}（{_esc(p["hhi_grade"])}）</div></td>'
        f'<td>{_esc(p["top_hs_display"])}</td>'
        f'<td><strong>近3月 {p["recruit_3m"]:,} 岗</strong><div style="font-size:11px;color:var(--muted);">累计 {p["recruit_total"]:,} ｜ 境外据点 {p["overseas_hub_count"]} 处</div></td></tr>'
        for p in peers
    ) or '<tr class="empty-row"><td colspan="8" style="color:var(--muted);">暂无对标企业数据。</td></tr>'

    charts_html = (
        '<div class="chart-grid" style="margin-top:14px;">'
        + _chart_card_html("多年度出口金额趋势对比（百万美元）", "严格区分完整年度与当年 YTD，呈现长期出海扩张节奏", charts.get("export_usd_line") or {})
        + _chart_card_html("全量重合与核心目的国出口额 TOP 12（百万美元）", "基于全量拉取目的国数据横向对比主力国家体量", charts.get("market_hbar") or {})
        + _chart_card_html("市场集中度与近3月招聘动能对照（%）", "Top1 / CR3 / CR5 依赖度与外贸人才扩张脉冲", charts.get("conc_bar") or {})
        + _chart_card_html("五维出海竞争力相对雷达图", "组内相对归一化（满分 100），覆盖规模、广度、分散度与人才脉冲", charts.get("radar") or {})
        + '</div>'
    )
    blocks.append(
        '<section class="card" id="sec-matrix">'
        + _sh("全景出海实力对照与四维可视化", "从出口/进口周期、全量目的国集中度、HS 品类到外贸岗位发布情况全方位横向对标", "全量拉取 · 横向对标")
        + kpi_html
        + '<div class="card-head-row" style="margin-top:14px;"><div class="panel-title" style="margin:0;border:0;padding:0;"><span>多企出海核心指标对照矩阵</span></div>'
        + f'<button class="btn-mini" onclick="exportScenarioCsv(\'peerMatrixTable\',\'出海格局对照_{_esc(sname)}.csv\')">导出 CSV</button></div>'
        + '<div style="overflow-x:auto;"><table id="peerMatrixTable"><thead><tr><th>对标企业与双向周期</th><th>累计出口额/单量</th><th>近完整年与峰值</th><th>完整年同比</th><th>有效目的国</th><th>市场集中度(CR3/HHI)</th><th>核心具体HS品类</th><th>外贸岗位发布情况</th></tr></thead>'
        + f'<tbody>{peer_tr}</tbody></table></div>'
        + charts_html
        + '</section>'
    )

    # 04 Overlapping vs Exclusive Export Markets
    ov_limit = 20
    ov_tr_parts: List[str] = []
    for idx, o in enumerate(overlaps):
        ec = ' class="row-extra"' if idx >= ov_limit else ""
        ov_tr_parts.append(
            f'<tr{ec}><td><strong>{_esc(o["country"])}</strong></td>'
            f'<td><span class="badge">{_esc(o["leader"])} 领先</span></td>'
            f'<td class="num-col">{_esc(o["combined_usd_display"])}</td>'
            f'<td class="num-col">{o["combined_orders"]:,}</td>'
            f'<td>{_esc(o["breakdown_display"])}</td></tr>'
        )
    ov_tr = "".join(ov_tr_parts) or '<tr class="empty-row"><td colspan="5" style="color:var(--muted);">当前对标企业暂无重合出口目的国。</td></tr>'
    ov_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(overlaps)}" data-limit="{ov_limit}" '
        f'onclick="toggleFoldRows(\'ovMktBody\',this)">展开全部 {len(overlaps)} 条</button>'
        if len(overlaps) > ov_limit else ""
    )

    ex_limit = 20
    ex_tr_parts: List[str] = []
    for idx, e in enumerate(exclusives):
        ec = ' class="row-extra"' if idx >= ex_limit else ""
        ex_tr_parts.append(
            f'<tr{ec}><td><span class="badge">{_esc(e["owner"])}</span></td>'
            f'<td><strong>{_esc(e["country"])}</strong></td>'
            f'<td class="num-col">{_esc(e["amount_display"])}</td>'
            f'<td class="num-col">{e["orders"]:,}</td>'
            f'<td class="num-col">{e["weight_ton"]:,.1f} 吨</td>'
            f'<td>{_esc(e["share_display"])}</td></tr>'
        )
    ex_tr = "".join(ex_tr_parts) or '<tr class="empty-row"><td colspan="6" style="color:var(--muted);">当前无单方独占出口目的国记录。</td></tr>'
    ex_opts = "".join(f'<option value="{_esc(p["short_name"])}">仅看 {_esc(p["short_name"])} 独占国别</option>' for p in peers)
    ex_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(exclusives)}" data-limit="{ex_limit}" '
        f'onclick="toggleFoldRows(\'exclMktBody\',this)">展开全部 {len(exclusives)} 条</button>'
        if len(exclusives) > ex_limit else ""
    )
    blocks.append(
        '<section class="card" id="sec-markets">'
        + _sh("重合出口阵地与独占前沿市场全景", "基于全量拉取目的国明细，识别正面竞争主战场与差异化出海纵深", f"重合 {len(overlaps)} 国 · 独占 {len(exclusives)} 国")
        + '<div class="card-head-row"><div class="panel-title" style="margin:0;border:0;padding:0;">'
        + f'<span>正面重合出口目的国清单（共 {len(overlaps)} 国）</span></div>'
        + f'<div style="display:flex;gap:6px;">{ov_btn}<button class="btn-mini" onclick="exportScenarioCsv(\'ovMktTable\',\'重合出口市场_{_esc(sname)}.csv\')">导出 CSV</button></div></div>'
        + '<div class="filter-bar">'
        + '<input id="ovMktFilter" type="search" placeholder="筛选重合国家或领先企业..." oninput="filterTableRows(\'ovMktFilter\',\'ovMktBody\')">'
        + f'<span class="cnt-pill" id="ovMktBody_cnt">当前显示 {min(len(overlaps), ov_limit)} 条</span></div>'
        + '<table id="ovMktTable"><thead><tr><th>重合出口目的国</th><th>体量占优方</th><th>双方合计出口额</th><th>双方合计订单</th><th>各方金额、订单与内部占比明细</th></tr></thead>'
        + f'<tbody id="ovMktBody">{ov_tr}</tbody></table>'
        + '<div class="card-head-row" style="margin-top:18px;"><div class="panel-title" style="margin:0;border:0;padding:0;">'
        + f'<span>各方独占出口前沿市场清单（共 {len(exclusives)} 国）</span></div>'
        + f'<div style="display:flex;gap:6px;">{ex_btn}<button class="btn-mini" onclick="exportScenarioCsv(\'exclMktTable\',\'独占出口市场_{_esc(sname)}.csv\')">导出 CSV</button></div></div>'
        + '<div class="filter-bar">'
        + '<input id="exclMktFilter" type="search" placeholder="筛选独占国家..." oninput="filterTableRows(\'exclMktFilter\',\'exclMktBody\',\'exclMktSel\',0)">'
        + f'<select id="exclMktSel" onchange="filterTableRows(\'exclMktFilter\',\'exclMktBody\',\'exclMktSel\',0)"><option value="">全部独占归属方</option>{ex_opts}</select>'
        + f'<span class="cnt-pill" id="exclMktBody_cnt">当前显示 {min(len(exclusives), ex_limit)} 条</span></div>'
        + '<table id="exclMktTable"><thead><tr><th>独占企业</th><th>目的国/地区</th><th>出口金额(美元)</th><th>订单数</th><th>净重(吨)</th><th>占该企出口比</th></tr></thead>'
        + f'<tbody id="exclMktBody">{ex_tr}</tbody></table>'
        + '</section>'
    )

    # 05 Product Mix, Overseas Certs & Export Hiring Pulse
    org_tr = "".join(
        f'<tr><td><strong>{_esc(p["short_name"])}</strong></td>'
        f'<td>{_esc(p["top_hs_display"])}<div style="font-size:11px;color:var(--muted);">具体编码 {p["hs_specific_count"]} 类 · 品类CR3 约 {p["hs_cr3_pct"]:.1f}%</div></td>'
        f'<td>{p["cert_count"]} 项<div style="font-size:11px;color:var(--muted);">{_esc(p["cert_types_display"])}</div></td>'
        f'<td><strong>近3月 {p["recruit_3m"]:,} / 累计 {p["recruit_total"]:,}</strong><div style="font-size:11px;color:var(--muted);">平台：{_esc(p["recruit_platforms_display"])} ｜ 岗位：{_esc(p["recruit_positions_display"])}</div></td>'
        f'<td>{p["overseas_hub_count"]} 处<div style="font-size:11px;color:var(--muted);">{_esc(p["overseas_hubs_display"])}</div></td></tr>'
        for p in peers
    ) or '<tr class="empty-row"><td colspan="5" style="color:var(--muted);">暂无品类与招聘对比数据。</td></tr>'
    blocks.append(
        '<section class="card" id="sec-org">'
        + _sh("HS 品类结构、海外认证与外贸人才脉冲", "对比核心出口产品编码集中度、海外资质储备及全球化本地招聘据点", "品类 · 资质 · 人才")
        + '<table><thead><tr><th>对标企业</th><th>核心具体 HS 编码与集中度</th><th>海外认证</th><th>外贸招聘体量与渠道岗位</th><th>境外/海外招聘据点</th></tr></thead>'
        + f'<tbody>{org_tr}</tbody></table>'
        + '</section>'
    )

    # 06 Dual-Track Compliance (Current vs Historical)
    dual_card_html = _rts.render_risk_dual_track_html(dual) if isinstance(dual, Mapping) else ""
    probe_rows_html: List[str] = []
    for p in peers:
        for ep in (p.get("entity_probes") or []):
            tier = str(ep.get("compliance_tier") or "当前及历史清洁")
            pill_cls = "pill-risk" if "高关注" in tier else ("pill-warn" if "历史" in tier else "pill-ok")
            probe_rows_html.append(
                f'<tr><td><span class="badge">{_esc(p["short_name"])}</span></td>'
                f'<td><strong>{_esc(ep.get("name"))}</strong><div style="font-size:11px;color:var(--muted);">{_esc(ep.get("role"))}（持股 {_esc(ep.get("ratio"))}）</div></td>'
                f'<td><span class="{pill_cls}">{_esc(tier)}</span></td>'
                f'<td class="num-col">{ep.get("current_alert_count", 0)}（罚{ep.get("current_penalty_count", 0)}/异{ep.get("current_anomaly_count", 0)}）</td>'
                f'<td class="num-col">{ep.get("historical_record_count", 0)}（罚{ep.get("historical_penalty_count", 0)}/异{ep.get("historical_anomaly_count", 0)}）</td>'
                f'<td>{_esc(ep.get("compliance_flags"))}</td></tr>'
            )
    comp_tr = "".join(probe_rows_html) or '<tr class="empty-row"><td colspan="6" style="color:var(--muted);">已核查对标主体，当前及历史均未检出行政处罚或经营异常。</td></tr>'
    blocks.append(
        '<section class="card" id="sec-compliance">'
        + _sh("进出口主体与关联子公司近期与历史合规记录核查", "严格切分当前在列/近12个月新增实质风险与12个月前/已移出历史背景记录", "当前风险 · 历史已结双轨")
        + dual_card_html
        + '<table><thead><tr><th>所属集团</th><th>核查主体与角色</th><th>时效分层评级</th><th>当前/近12月风险</th><th>历史已结记录</th><th>核查明细说明</th></tr></thead>'
        + f'<tbody>{comp_tr}</tbody></table>'
        + '</section>'
    )

    # 07 Glossary
    blocks.append(
        '<section class="card" id="v2-glossary">'
        + _sh("指标口径与专业术语注释", "统一核心外贸指标、集中度模型与合规记录口径定义", "术语注释")
        + _glossary_html(_SCENARIO_GLOSSARY["compare"])
        + '</section>'
    )

    nav_links = [
        ("#v2-exec", "核心研判"),
        ("#v2-caliber", "口径与边界"),
        ("#v2-issues", "数据核查"),
        ("#sec-matrix", "全景与图表"),
        ("#sec-markets", "重合与独占国"),
        ("#sec-org", "品类与招聘"),
        ("#sec-compliance", "合规记录"),
        ("#v2-glossary", "术语注释"),
    ]
    return _scenario_html_shell(
        title="进出口情况比较看板",
        subject_name=sname,
        hero_sub=f"生成时间：{gen_date} ｜ 数据模式：{'样例演练' if ds.get('dry_run') else '实时海关与工商公开数据'} ｜ 对标主体：{'、'.join(m.get('full_names') or [])}",
        hero_pill="多企出海对标",
        nav_links=nav_links,
        body_html="\n".join(blocks),
        gen_date=gen_date,
    )


def _buyer_universe_display(kpis: Mapping[str, Any]) -> str:
    total = kpis.get("universe_total")
    return f"{int(total):,} 家" if total is not None else "暂缺"


def render_targeted_buyers_cockpit_html(payload: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    m = core.get("targeted_buyers") or {}
    kpis = m.get("kpis") or {}
    charts = m.get("charts") or {}
    crm_direct: List[Dict[str, Any]] = list(m.get("crm_direct") or [])
    crm_3pl: List[Dict[str, Any]] = list(m.get("crm_logistics") or [])
    hs6_dist: List[Dict[str, Any]] = list(m.get("hs6_dist") or [])
    top_ports: List[Dict[str, Any]] = list(m.get("top_ports") or [])
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"
    sname = str(m.get("subject_name") or "海外精准采购商")

    sec = 0

    def _sh(title: str, sub: str = "", badge: str = "") -> str:
        nonlocal sec
        sec += 1
        return _sec_head(f"{sec:02d}", title, sub, badge)

    blocks: List[str] = []
    blocks.append(_exec_strip_html(m.get("executive_highlights") or [], gen_date, "精准海外拓客核心研判"))

    # 01 Caliber
    blocks.append(
        '<section class="card" id="v2-caliber">'
        + _sh("口径与边界", "明确检索条件、全库与有联系方式漏斗口径、3PL 货代隔离规则及使用提示", "数据范围 · 参考依据 · 注意事项")
        + _caliber_bento_html(m.get("caliber_formal") or {})
        + '</section>'
    )

    # 02 Data Issues & Hygiene
    blocks.append(
        '<section class="card" id="v2-issues">'
        + _sh("数据问题发现以及处理方式", "说明货运代理识别、邮箱记录和近12个月交易情况", "货代剥离 · 直客筛选")
        + _hygiene_cards_html(m.get("data_hygiene") or {})
        + '</section>'
    )

    # 03 KPI Strip + 4 Charts
    email_coverage = kpis.get("email_rate_universe_pct")
    coverage_hint = f"全库邮箱覆盖约 {email_coverage:.1f}% · " if email_coverage is not None else ""
    kpi_html = (
        '<div class="kpi-grid">'
        f'<div class="kpi"><div class="label">全库买方 / 留有邮箱池</div><div class="val">{_buyer_universe_display(kpis)} / {int(kpis.get("filtered_total") or 0):,} 家</div><div class="hint">{coverage_hint}本次入库 {kpis.get("sample_count", 0)} 家</div></div>'
        f'<div class="kpi"><div class="label">筛选终端直客 / 货代通道</div><div class="val">{kpis.get("direct_count", 0)} / {kpis.get("logistics_3pl_count", 0)} 家</div><div class="hint">P0 优先直拓 {kpis.get("p0_count", 0)} 家 ｜ P1 重点跟进 {kpis.get("p1_count", 0)} 家</div></div>'
        f'<div class="kpi"><div class="label">近12个月活跃交易占比</div><div class="val">{kpis.get("active_12m_pct", 0):.1f}%</div><div class="hint">活跃 {kpis.get("active_12m_count", 0)} 家（直客活跃 {kpis.get("direct_active_12m_count", 0)} 家）</div></div>'
        f'<div class="kpi"><div class="label">留有电话和邮箱 / 直客披露额</div><div class="val">{kpis.get("both_contact_count", 0)} 家</div><div class="hint">直客同时留有电话和邮箱 {kpis.get("direct_both_contact_count", 0)} 家 · 披露采购额 {_esc(kpis.get("total_usd_direct_display", "-"))}</div></div>'
        '</div>'
    )
    charts_html = (
        '<div class="chart-grid" style="margin-top:14px;">'
        + _chart_card_html("B2B 拓客分层与买方身份构成", "自动分离国际货代/3PL 通道方，聚焦 P0/P1 终端直客", charts.get("tier_pie") or {})
        + _chart_card_html("采购订单频次分层（全样本 vs 终端直客）", "按历史提单订单频次划分超高频/高频/稳定/成长梯队", charts.get("freq_bar") or {})
        + _chart_card_html("已披露采购额规模分层（美元）", "识别百万美元级与十万美元级高价值重点客户", charts.get("usd_bar") or {})
        + _chart_card_html("共现 6 位 HS 编码 TOP 10（覆盖买方数）", "挖掘目标采购商交叉采购品类与配套报价切入点", charts.get("hs_hbar") or {})
        + '</div>'
    )
    blocks.append(
        '<section class="card" id="sec-strat">'
        + _sh("买方分层漏斗与四维结构可视化", "按身份类型、订单频次、披露采购额与共现 6 位 HS 编码全面剖析目标客群", "漏斗分层 · 共现品类")
        + kpi_html
        + charts_html
        + '</section>'
    )

    # 04 Prioritized B2B Direct Buyer Outreach CRM Table
    crm_limit = 25
    crm_tr_parts: List[str] = []
    for idx, b in enumerate(crm_direct):
        ec = ' class="row-extra"' if idx >= crm_limit else ""
        t_lbl = b["crm_tier"]
        t_cls = "pill-p0" if "P0" in t_lbl else ("pill-p1" if "P1" in t_lbl else "badge")
        rec_cls = "pill-ok" if b["is_active_12m"] else "pill-warn"
        crm_tr_parts.append(
            f'<tr{ec}><td><span class="{t_cls}">{_esc(t_lbl)}</span><div style="font-size:11px;color:var(--muted);margin-top:2px;">评分 {b["crm_score"]}</div></td>'
            f'<td><strong>{_esc(b["buyer_name"])}</strong><div style="font-size:11px;color:var(--muted);">{_esc(b["entity_type"])} ｜ {_esc(b["country_display"])}</div></td>'
            f'<td class="num-col">{_esc(b["trade_count"])}<div style="font-size:11px;color:var(--muted);">{_esc(b["rank_display"])}</div></td>'
            f'<td class="num-col">{_esc(b["order_amount_compact"])}</td>'
            f'<td><span class="{rec_cls}">{_esc(b["recency_status"])}</span><div style="font-size:11px;color:var(--muted);">{_esc(b["latest_date"])}</div></td>'
            f'<td><span class="badge">{_esc(b["contact_label"])}</span><div style="font-size:11px;color:var(--muted);">港：{_esc(b["ports_display"])}</div></td>'
            f'<td><code>{_esc(b["hs6_display"])}</code><div style="font-size:11px;color:var(--muted);margin-top:2px;">{_esc(b["outreach_pitch"])}</div></td></tr>'
        )
    crm_tr = "".join(crm_tr_parts) or '<tr class="empty-row"><td colspan="7" style="color:var(--muted);">当前样本暂未提取到终端直客记录。</td></tr>'
    crm_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(crm_direct)}" data-limit="{crm_limit}" '
        f'onclick="toggleFoldRows(\'crmDirectBody\',this)">展开全部 {len(crm_direct)} 条</button>'
        if len(crm_direct) > crm_limit else ""
    )
    blocks.append(
        '<section class="card" id="sec-crm">'
        + _sh("优先直拓 B2B 终端采购商 CRM 名录（已剥离货代）", "按拓客优先级评分降序排列，支持按 P0/P1/P2 分层、活跃度与关键词筛选及一键 CSV 导出", f"终端直客 {len(crm_direct)} 家")
        + '<div class="card-head-row"><div></div>'
        + f'<div style="display:flex;gap:6px;">{crm_btn}<button class="btn-mini" onclick="exportScenarioCsv(\'crmDirectTable\',\'海外精准直客CRM_{_esc(sname)}.csv\')">导出 CRM CSV</button></div></div>'
        + '<div class="filter-bar">'
        + '<input id="crmFilter" type="search" placeholder="筛选企业名称、港口、HS编码或商品..." oninput="filterTableRows(\'crmFilter\',\'crmDirectBody\',\'crmTierSel\',0,\'crmActSel\',4)">'
        + '<select id="crmTierSel" onchange="filterTableRows(\'crmFilter\',\'crmDirectBody\',\'crmTierSel\',0,\'crmActSel\',4)"><option value="">全部优先级</option><option value="P0">仅看 P0 优先直拓</option><option value="P1">仅看 P1 重点跟进</option><option value="P2">仅看 P2 培育跟进</option></select>'
        + '<select id="crmActSel" onchange="filterTableRows(\'crmFilter\',\'crmDirectBody\',\'crmTierSel\',0,\'crmActSel\',4)"><option value="">全部活跃度</option><option value="近12月活跃">仅看近12月活跃</option><option value="12月前静默">12月前静默</option></select>'
        + f'<span class="cnt-pill" id="crmDirectBody_cnt">当前显示 {min(len(crm_direct), crm_limit)} 条</span></div>'
        + '<div style="overflow-x:auto;"><table id="crmDirectTable"><thead><tr><th>拓客分层</th><th>终端采购商与身份</th><th>订单数/排位</th><th>披露采购额</th><th>活跃状态</th><th>联系方式与港口</th><th>共现HS与联系建议</th></tr></thead>'
        + f'<tbody id="crmDirectBody">{crm_tr}</tbody></table></div>'
        + '</section>'
    )

    # 05 Co-occurring HS Codes, Top Ports & Separated 3PL Logistics Reference
    hs_tr = "".join(
        f'<tr><td><code><strong>{_esc(h["hs6"])}</strong></code></td><td>{_esc(h["desc"])}</td>'
        f'<td class="num-col">{h["direct_buyers"]} 家</td><td class="num-col">{h["all_buyers"]} 家</td><td>{_esc(h["share_pct"])}</td></tr>'
        for h in hs6_dist
    ) or '<tr class="empty-row"><td colspan="5" style="color:var(--muted);">暂无共现 HS 编码记录。</td></tr>'

    port_chips = "".join(
        f'<span class="badge" style="margin:2px 5px 4px 0;">{_esc(p["port"])}（{p["buyer_count"]}家 · {_esc(p["share_pct"])}）</span>'
        for p in top_ports
    )
    port_box = f'<div style="margin:12px 0;padding:10px 12px;background:var(--bg);border:1px solid var(--border);border-radius:8px;font-size:12px;"><strong>核心目的港分布 TOP {len(top_ports)}：</strong><div style="margin-top:6px;">{port_chips}</div></div>' if port_chips else ""

    l3_limit = 10
    l3_tr_parts: List[str] = []
    for idx, b in enumerate(crm_3pl):
        ec = ' class="row-extra"' if idx >= l3_limit else ""
        l3_tr_parts.append(
            f'<tr{ec}><td><strong>{_esc(b["buyer_name"])}</strong></td>'
            f'<td>{_esc(b["country_display"])}</td>'
            f'<td>{_esc(b["ports_display"])}</td>'
            f'<td class="num-col">{_esc(b["trade_count"])}</td>'
            f'<td class="num-col">{_esc(b["order_amount_compact"])}</td>'
            f'<td><span class="badge">{_esc(b["contact_label"])}</span></td>'
            f'<td>{_esc(b["latest_date"])}</td></tr>'
        )
    l3_tr = "".join(l3_tr_parts) or '<tr class="empty-row"><td colspan="7" style="color:var(--muted);">当前样本未检出货代/3PL 通道方记录。</td></tr>'
    l3_btn = (
        f'<button class="btn-mini" data-open="0" data-total="{len(crm_3pl)}" data-limit="{l3_limit}" '
        f'onclick="toggleFoldRows(\'l3Body\',this)">展开全部 {len(crm_3pl)} 条</button>'
        if len(crm_3pl) > l3_limit else ""
    )
    blocks.append(
        '<section class="card" id="sec-hs-3pl">'
        + _sh("共现 6 位 HS 编码、核心港口与货代通道方分列", "支撑配套交叉报价决策，并将国际货代/3PL 收货人单独归档供物流合作参考", f"共现HS {len(hs6_dist)} 类 · 货代分列 {len(crm_3pl)} 家")
        + '<div class="panel-title"><span>高频共现 6 位 HS 编码明细（交叉销售指南）</span></div>'
        + '<table><thead><tr><th>6位 HS 编码</th><th>品类参考说明</th><th>覆盖终端直客</th><th>覆盖全部样本</th><th>样本占比</th></tr></thead>'
        + f'<tbody>{hs_tr}</tbody></table>'
        + port_box
        + '<div class="card-head-row" style="margin-top:16px;"><div class="panel-title" style="margin:0;border:0;padding:0;">'
        + f'<span>已隔离的货代 / 国际物流通道方参考池（共 {len(crm_3pl)} 家 · 非终端买方）</span></div>'
        + f'<div style="display:flex;gap:6px;">{l3_btn}<button class="btn-mini" onclick="exportScenarioCsv(\'l3Table\',\'货代通道方参考_{_esc(sname)}.csv\')">导出 CSV</button></div></div>'
        + '<table id="l3Table"><thead><tr><th>货代/物流企业名称</th><th>涉及国家/地区</th><th>主要目的港</th><th>历史提单数</th><th>披露金额</th><th>联系方式</th><th>最近提单日</th></tr></thead>'
        + f'<tbody id="l3Body">{l3_tr}</tbody></table>'
        + '</section>'
    )

    # 06 Glossary
    blocks.append(
        '<section class="card" id="v2-glossary">'
        + _sh("指标口径与专业术语注释", "便于外贸销售、市场与管理层统一解读 CRM 分层与提单口径", "术语注释")
        + _glossary_html(_SCENARIO_GLOSSARY["targeted_buyers"])
        + '</section>'
    )

    nav_links = [
        ("#v2-exec", "核心研判"),
        ("#v2-caliber", "口径与边界"),
        ("#v2-issues", "货代剥离"),
        ("#sec-strat", "漏斗与图表"),
        ("#sec-crm", "优先直客CRM"),
        ("#sec-hs-3pl", "共现HS与货代池"),
        ("#v2-glossary", "术语注释"),
    ]
    return _scenario_html_shell(
        title="海外采购商精准拓客看板",
        subject_name=sname,
        hero_sub=f"生成时间：{gen_date} ｜ 全库 {_buyer_universe_display(kpis)} → 有联系方式 {int(kpis.get('filtered_total') or 0):,} 家 → 入库 {kpis.get('sample_count', 0)} 家（直客 {len(crm_direct)} 家）",
        hero_pill="精准B2B拓客CRM",
        nav_links=nav_links,
        body_html="\n".join(blocks),
        gen_date=gen_date,
    )


# --------------------------------------------------------------------------- #
# 2. Multi-sheet Excel Workbooks (`compare` & `targeted_buyers`)
# --------------------------------------------------------------------------- #

_NAVY_FILL = PatternFill("solid", fgColor="FF0B3768")
_SUB_FILL = PatternFill("solid", fgColor="FF1E4E8C")
_WHITE_FILL = PatternFill("solid", fgColor="FFFFFFFF")
_ZEBRA_FILL = PatternFill("solid", fgColor="FFF8FBFF")
_HDR_FONT = Font(name="PingFang SC", size=10, bold=True, color="FFFFFFFF")
_TITLE_FONT = Font(name="PingFang SC", size=13, bold=True, color="FF0B3768")
_SEC_FONT = Font(name="PingFang SC", size=11, bold=True, color="FF0B3768")
_BODY_FONT = Font(name="PingFang SC", size=10, color="FF1E293B")
_BOLD_FONT = Font(name="PingFang SC", size=10, bold=True, color="FF0F172A")
_MUTED_FONT = Font(name="PingFang SC", size=9, color="FF64748B")
_THIN = Side(style="thin", color="FFCBD5E1")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _vw(text: str) -> float:
    return sum(2.05 if unicodedata.east_asian_width(ch) in ("W", "F") else 1.0 for ch in text)


def _lines(text: str, width: float) -> int:
    if not text:
        return 1
    usable = max(8.0, width - 2.5)
    return max(1, sum(max(1, math.ceil((_vw(ln) * 1.08) / usable)) for ln in str(text).split("\n")))


def _x_banner(ws, max_col: int, title: str, subtitle: str) -> int:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(1, 1, sanitize_scope_copy(title)).font = _TITLE_FONT
    ws.cell(2, 1, sanitize_scope_copy(subtitle)).font = _MUTED_FONT
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    return 4


def _x_table(
    ws,
    start_row: int,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths: Sequence[float],
    *,
    wrap_cols: set[int] | None = None,
    center_cols: set[int] | None = None,
    fill: PatternFill = _NAVY_FILL,
    empty_msg: str = "当前未返回该维度记录。",
) -> int:
    wrap_cols = wrap_cols or set()
    center_cols = center_cols or set()
    ws.row_dimensions[start_row].height = 26
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
        c = ws.cell(start_row, idx, h)
        c.fill = fill
        c.font = _HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _BORDER
    if not rows:
        ws.merge_cells(start_row=start_row + 1, start_column=1, end_row=start_row + 1, end_column=len(headers))
        c = ws.cell(start_row + 1, 1, empty_msg)
        c.fill = _ZEBRA_FILL
        c.font = _MUTED_FONT
        for idx in range(1, len(headers) + 1):
            ws.cell(start_row + 1, idx).border = _BORDER
        ws.row_dimensions[start_row + 1].height = 24
        return start_row + 3
    cur = start_row + 1
    for r_i, row in enumerate(rows):
        zebra = r_i % 2 == 1
        max_ln = 1
        for c_i, val in enumerate(row, start=1):
            v_clean = sanitize_scope_copy(val) if isinstance(val, str) else (val if val not in (None, "") else "-")
            cell = ws.cell(cur, c_i, v_clean)
            cell.fill = _ZEBRA_FILL if zebra else _WHITE_FILL
            cell.font = _BOLD_FONT if c_i == 1 else _BODY_FONT
            horiz = "center" if c_i in center_cols else ("right" if isinstance(val, (int, float)) else "left")
            cell.alignment = Alignment(horizontal=horiz, vertical="top" if c_i in wrap_cols else "center", wrap_text=(c_i in wrap_cols))
            cell.border = _BORDER
            if c_i in wrap_cols:
                max_ln = max(max_ln, _lines(str(cell.value), widths[c_i - 1]))
        ws.row_dimensions[cur].height = max(22, min(115, max_ln * 15 + 8))
        cur += 1
    return cur + 1


def _xl_trade_summary(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    value = re.sub(
        r"^全库 ([\d,]+) 家 → 精准筛选可触达 ([\d,]+) 家",
        r"匹配 \1 家，\2 家符合联系方式条件",
        value,
    )
    replacements = {
        "其中含有效联系留有邮箱买方": "其中留有邮箱的采购商",
        "在公开海关提单库共匹配全量买方": "在公开海关提单中共匹配",
        "未披露金额的航线/国家提单标记为“-”，不作人工估算补齐。": "金额未披露的记录标为「-」。",
        "头部重合": "合计出口额较高的共同市场",
        "时间切分点": "近12个月的起算日期",
        "当前清洁 · 仅存历史记录（近12月无新增实质风险，历史风险已过窗口或已移出）": "仅发现较早或已移出的历史记录，近12个月未发现新增重大事项",
        "建议围绕双方核心 HS 品类配套件与境外本地化招聘据点研判区域产能与渠道扩张重心。": "如需比较境外产能或销售布局，应另查当地工厂和渠道披露。",
        "涉海外/境外据点": "涉及境外招聘地",
        "完整年度与 YTD 口径": "年度统计",
        "当年未完整年度（YTD）单独标注不与完整年度直接同比": "当年数据截至最近一次披露，年度同比只比较完整年份",
        "剔除未披露目的国后的有效全量目的国推算；五维雷达为对标组内相对得分": "已披露目的国的数据计算",

        "全量出口目的国提单聚合": "按目的国汇总的出口提单",
        "全量出口目的国": "已查阅的出口目的国",
        "外贸招聘画像": "外贸招聘记录",
        "全周期出海体量与增速": "出口金额及同比变化",
        "出口规模占优，周期节奏分化明显": "已披露出口额较高",
        "，呈现以出口主导、关键物料双向协同的全球供应链特征": "",
        "全量版图与重合/独占市场": "出口目的国分布",
        "正面重合出口国": "共同出口目的国",
        "独占市场": "仅一家有公开出口记录的市场",
        "，适合按「重合阵地正面抢单 + 独占前沿错位开拓」制定出海策略": "",
        "出海人才脉冲": "外贸招聘",
        "近3月外贸招聘脉冲领跑": "近三个月的外贸招聘岗位较多",
        "海外/境外据点": "境外招聘地",
        "当前存续及近12月风险清洁": "未见当前在列或近12个月新增记录",
        "当前及历史清洁": "未见相关公开记录",
        "仅存历史记录": "仅见历史记录",
        "，均不构成当前贸易履约障碍": "",
        "全量拉取": "查阅",
        "公开性边界": "公开记录范围",
        "年度同比与峰值研判严格采用": "年度同比和峰值比较采用",
        "集中度与雷达推算": "集中度计算",
        "穿透各主体及核心子公司": "查阅纳入企业及其子公司的",
        "双轨展示，不以历史已结记录否定当前信用": "分列",
        "多页深采入库": "查阅",
        "多页采集入库": "查阅",
        "（入库 ": "（本次查阅 ",
        "在入库 ": "在本次查阅的 ",
        "终端直客筛选与货代隔离": "直接采购商和物流企业分类",
        "精准分离": "列出",
        "通过多语种物流词典自动识别出": "按名称及物流业务关键词识别出",
        "真实终端工业/分销直客": "工业或分销类直接采购商",
        "国际货代/3PL 通道方": "国际货代或第三方物流商",
        "货代通道方": "货代或物流商",
        "P0 优先直拓": "优先联系",
        "P1 重点跟进": "重点跟进",
        "P2 培育跟进": "后续跟进",
        "能源/电气垂类直客": "能源或电气领域的直接采购商",
        "代表优先标的包括": "优先联系的采购商包括",
        "高频共现机电/光储配套编码，助力组合报价切入": "常见关联商品编码及目的港",
        "目标采购商历史提单高频共现": "采购商历史提单中常见的",
        "系统已通过多语种规则自动分离": "按业务关键词识别",
        "活跃切分窗口": "活跃统计时段",
        "CRM 优先级口径": "跟进评分依据",
        "穿透各对标主体及对外投资子公司": "查阅参与比较的企业及其子公司",
        "严格分轨研判，避免历史已结记录误伤当前信用评价": "分列，较早或已移出的记录供背景核查",
    }
    for original, edited in replacements.items():
        value = value.replace(original, edited)
    return value


def _xl_trade_highlights(model: Mapping[str, Any]) -> List[List[Any]]:
    return [[_xl_trade_summary(item.get(field, "-")) for field in ("tag", "title", "body")]
            for item in (model.get("executive_highlights") or [])]


def _append_caliber_sheet(
    wb: openpyxl.Workbook,
    *,
    subject_name: str,
    caliber_formal: Mapping[str, Any],
    hygiene: Mapping[str, Any],
    glossary: Sequence[Tuple[str, str]],
) -> None:
    _ = hygiene
    ws = wb.create_sheet("口径与术语说明")
    r = _x_banner(ws, 3, f"{subject_name} · 数据来源与统计说明", "")
    ws.cell(r, 1, "一、统计范围").font = _SEC_FONT
    r = _x_table(
        ws, r + 1,
        ["口径项", "说明"],
        [
            ["数据范围", _xl_trade_summary(caliber_formal.get("data_scope") or "-")],
            ["参考依据", _xl_trade_summary(caliber_formal.get("reference_basis") or "-")],
            ["需要注意的点", _xl_trade_summary(caliber_formal.get("attention_text") or "-")],
        ],
        [20, 66, 28],
        wrap_cols={2, 3},
    )
    ws.cell(r, 1, "二、术语及指标").font = _SEC_FONT
    _x_table(
        ws, r + 1,
        ["术语或指标", "说明"],
        [[t, d] for t, d in glossary],
        [28, 66, 16],
        wrap_cols={2},
        center_cols={3},
    )
    ws.freeze_panes = "A5"


def build_compare_workbook(payload: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    core = payload.get("core_analysis") or {}
    m = core.get("peer_compare") or {}
    peers: List[Dict[str, Any]] = list(m.get("peers") or [])
    overlaps: List[Dict[str, Any]] = list(m.get("overlapping_markets") or [])
    exclusives: List[Dict[str, Any]] = list(m.get("exclusive_markets") or [])
    sname = str(m.get("subject_name") or "多企出海对标")

    wb = openpyxl.Workbook()

    # Sheet 1: 全景对标总览
    ws1 = wb.active
    ws1.title = "企业进出口比较"
    r = _x_banner(ws1, 9, f"{sname} · 企业进出口比较", f"对标主体：{'、'.join(m.get('full_names') or [])}")
    ws1.cell(r, 1, "一、进出口主要指标").font = _SEC_FONT
    r = _x_table(
        ws1, r + 1,
        ["企业全称", "出口年度跨度", "累计出口额", "累计订单数", "近完整年同比", "有效目的国", "最大出口市场及前三国占比", "HHI指数", "近3月外贸招聘"],
        [
            [
                p["name"], f"{p['export_years']}年({p['year_span']})", p["export_total_usd_display"],
                p["export_total_orders"], p["yoy_label"], p["valid_country_count"],
                f"{p['top1_country']}({p['top1_share_pct']:.1f}%) / CR3 {p['cr3_pct']:.1f}%",
                f"{p['hhi_usd']:.0f} ({p['hhi_grade']})", p["recruit_3m"],
            ]
            for p in peers
        ],
        [30, 16, 16, 14, 22, 12, 28, 16, 14],
        wrap_cols={1, 7},
        center_cols={2, 6, 8},
    )
    ws1.cell(r, 1, "二、主要发现").font = _SEC_FONT
    _x_table(
        ws1, r + 1,
        ["事项", "主要发现", "依据及建议"],
        _xl_trade_highlights(m),
        [24, 30, 68],
        wrap_cols={2, 3},
        fill=_SUB_FILL,
    )
    ws1.freeze_panes = "A5"

    # Sheet 2: 进出口年度走势
    ws2 = wb.create_sheet("进出口年度走势")
    r2 = _x_banner(ws2, 1 + 2 * len(peers), f"{sname} · 多年度出口与进口趋势对比（美元）", "当年数据截至最近一次披露。企业在个别年份缺少公开记录时，该年度的指标不参与同比计算。")
    all_yrs = sorted({y for p in peers for y in (p.get("export_by_year") or {}).keys()})
    ws2.cell(r2, 1, "一、历年出口金额（美元）与订单数对比").font = _SEC_FONT
    hdr_e = ["年份"] + [item for p in peers for item in (f"{p['short_name']}出口额($)", f"{p['short_name']}出口单量")]
    rows_e = [
        [y] + [
            item
            for p in peers
            for item in (
                round((p.get("export_by_year") or {}).get(y, {}).get("amount", 0.0), 2),
                int((p.get("export_by_year") or {}).get(y, {}).get("count", 0)),
            )
        ]
        for y in all_yrs
    ]
    r2 = _x_table(ws2, r2 + 1, hdr_e, rows_e, [12] + [18, 14] * len(peers), center_cols={1})
    imp_yrs = sorted({y for p in peers for y in (p.get("import_by_year") or {}).keys()})
    if imp_yrs:
        ws2.cell(r2, 1, "二、历年进口金额（美元）对比").font = _SEC_FONT
        hdr_i = ["年份"] + [f"{p['short_name']}进口额($)" for p in peers]
        rows_i = [[y] + [round((p.get("import_by_year") or {}).get(y, 0.0), 2) for p in peers] for y in imp_yrs]
        _x_table(ws2, r2 + 1, hdr_i, rows_i, [12] + [20] * len(peers), center_cols={1}, fill=_SUB_FILL)
    ws2.freeze_panes = "A5"

    # Sheet 3: 重合与独占目的国全量
    ws3 = wb.create_sheet("共同及各自出口目的国")
    r3 = _x_banner(ws3, 6, f"{sname} · 各企业出口目的国", f"共同出口目的国 {len(overlaps)} 个 ｜ 仅一家有出口记录的目的国 {len(exclusives)} 个")
    ws3.cell(r3, 1, f"一、共同出口目的国（共 {len(overlaps)} 国）").font = _SEC_FONT
    r3 = _x_table(
        ws3, r3 + 1,
        ["重合目的国", "出口金额较高企业", "双方合计出口额($)", "合计展示", "双方合计订单数", "各方金额与占比对照"],
        [[o["country"], o["leader"], o["combined_usd"], o["combined_usd_display"], o["combined_orders"], o["breakdown_display"]] for o in overlaps],
        [18, 16, 18, 14, 15, 58],
        wrap_cols={6},
        center_cols={2, 4},
    )
    ws3.cell(r3, 1, f"二、仅一家企业有出口记录的目的国（共 {len(exclusives)} 国）").font = _SEC_FONT
    _x_table(
        ws3, r3 + 1,
        ["有出口记录的企业", "目的国/地区", "出口金额($)", "出口额展示", "订单数", "占该企出口比"],
        [[e["owner"], e["country"], e["amount"], e["amount_display"], e["orders"], e["share_display"]] for e in exclusives],
        [18, 18, 18, 14, 14, 16],
        center_cols={1, 4, 6},
        fill=_SUB_FILL,
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: HS品类、海外认证与外贸招聘
    ws4 = wb.create_sheet("商品编码、认证及招聘")
    r4 = _x_banner(ws4, 5, f"{sname} · 具体 HS 品类、海外认证与外贸招聘对比", "本表只统计有具体 HS 编码的记录。")
    hs_rows_x: List[List[Any]] = []
    for p in peers:
        for h in (p.get("top_hs") or []):
            hs_rows_x.append([p["short_name"], h["hs_code"], h["label"], h["orders"], f"该企具体HS CR3 约 {p['hs_cr3_pct']:.1f}%"])
    ws4.cell(r4, 1, "一、核心具体 HS 编码结构对比").font = _SEC_FONT
    r4 = _x_table(ws4, r4 + 1, ["企业", "HS 编码", "品类参考说明", "历史订单数", "集中度参考"], hs_rows_x, [16, 16, 36, 14, 24], wrap_cols={3}, center_cols={1, 2})
    ws4.cell(r4, 1, "二、海外认证与外贸岗位发布情况").font = _SEC_FONT
    _x_table(
        ws4, r4 + 1,
        ["企业", "海外认证数", "近3月/累计招聘", "境外招聘地", "招聘渠道与岗位"],
        [[p["short_name"], p["cert_count"], f"{p['recruit_3m']:,} / {p['recruit_total']:,} ({p['recruit_3m_share_pct']:.1f}%)", f"{p['overseas_hub_count']}处：{p['overseas_hubs_display']}", f"{p['recruit_platforms_display']} ｜ {p['recruit_positions_display']}"] for p in peers],
        [16, 14, 24, 38, 36],
        wrap_cols={4, 5},
        center_cols={1, 2},
        fill=_SUB_FILL,
    )
    ws4.freeze_panes = "A5"

    # Sheet 5: 近期与历史合规记录核查
    ws5 = wb.create_sheet("关联主体合规记录")
    r5 = _x_banner(ws5, 6, f"{sname} · 进出口主体及关联子公司近期与历史合规记录核查", "当前在列及近12个月新增记录与较早或已移出的记录分列。")
    probe_x: List[List[Any]] = []
    for p in peers:
        for ep in (p.get("entity_probes") or []):
            probe_x.append([
                p["short_name"], ep.get("name"), f"{ep.get('role')} ({ep.get('ratio')})",
                _xl_trade_summary(ep.get("compliance_tier") or "已查阅记录未见异常"),
                f"{ep.get('current_alert_count', 0)}（罚{ep.get('current_penalty_count', 0)}/异{ep.get('current_anomaly_count', 0)}）",
                f"{ep.get('historical_record_count', 0)}（罚{ep.get('historical_penalty_count', 0)}/异{ep.get('historical_anomaly_count', 0)}）｜ {ep.get('compliance_flags')}",
            ])
    _x_table(ws5, r5, ["所属集团", "核查主体", "股权角色", "核查结果", "当前/近12月风险", "历史记录与核查说明"], probe_x, [16, 32, 20, 20, 18, 46], wrap_cols={2, 6}, center_cols={1, 4, 5})
    ws5.freeze_panes = "A5"

    # Sheet 6: 口径与术语
    _append_caliber_sheet(wb, subject_name=sname, caliber_formal=m.get("caliber_formal") or {}, hygiene=m.get("data_hygiene") or {}, glossary=[
        ("出口目的国集中度（CR3、CR5、HHI）", "前 3 国或前 5 国的出口额合计占比为 CR3 或 CR5。HHI 为各已知目的国占比的平方和，按 0–10,000 计。"),
        ("共同及各自出口目的国", "按本次查阅的公开出口记录判断企业是否在同一目的国有记录。"),
        ("年度统计", "同比比较相邻的完整自然年度，当年数据截至最近一次披露。"),
        ("进出口统计", "以各年已披露的进出口记录为准。"),
        ("外贸招聘占比", "近三个月的公开外贸岗位数除以本次查阅的累计招聘数。"),
        ("当前及历史合规记录", "现有或近12个月新增的公开记录，与较早或已移出的记录分列。"),
    ])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


def build_targeted_buyers_workbook(payload: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    core = payload.get("core_analysis") or {}
    m = core.get("targeted_buyers") or {}
    kpis = m.get("kpis") or {}
    crm_direct: List[Dict[str, Any]] = list(m.get("crm_direct") or [])
    crm_3pl: List[Dict[str, Any]] = list(m.get("crm_logistics") or [])
    sname = str(m.get("subject_name") or "海外精准采购商")

    wb = openpyxl.Workbook()

    # Sheet 1: 拓客漏斗与分层总览
    ws1 = wb.active
    ws1.title = "采购商筛选概况"
    r = _x_banner(ws1, 4, f"{sname} · 海外采购商筛选结果", f"查询匹配 {_buyer_universe_display(kpis)}，其中 {int(kpis.get('filtered_total') or 0):,} 家符合联系方式条件。已查阅 {kpis.get('sample_count', 0)} 家，其中列为直接采购商的有 {len(crm_direct)} 家。")
    ws1.cell(r, 1, "一、采购商概况").font = _SEC_FONT
    r = _x_table(
        ws1, r + 1,
        ["事项", "主要发现", "依据及建议"],
        _xl_trade_highlights(m),
        [22, 30, 62, 12],
        wrap_cols={2, 3},
        center_cols={4},
    )
    ws1.cell(r, 1, "二、订单数量分组（全部样本及直接采购商）").font = _SEC_FONT
    r = _x_table(
        ws1, r + 1,
        ["订单数量分组", "全部样本家数", "直接采购商家数", "全样本占比"],
        [[x["tier"], x["all_count"], x["direct_count"], x["share_pct"]] for x in (m.get("freq_tiers") or [])],
        [26, 16, 16, 16],
        center_cols={4},
        fill=_SUB_FILL,
    )
    ws1.cell(r, 1, "三、已披露采购额规模分层对照（美元）").font = _SEC_FONT
    _x_table(
        ws1, r + 1,
        ["已披露采购额区间", "全部样本家数", "直接采购商家数", "全样本占比"],
        [[x["tier"], x["all_count"], x["direct_count"], x["share_pct"]] for x in (m.get("usd_tiers") or [])],
        [26, 16, 16, 16],
        center_cols={4},
    )
    ws1.freeze_panes = "A5"

    # Sheet 2: P0-P2 优先直拓 CRM 名录
    ws2 = wb.create_sheet("直接采购商名录")
    r2 = _x_banner(ws2, 13, f"{sname} · 直接采购商名录（共 {len(crm_direct)} 家）", "按跟进评分从高到低排列。货代、船代及第三方物流商另表列出。")
    _x_table(
        ws2, r2,
        ["序号", "跟进分级", "评分", "采购商名称", "身份分类", "涉足国家/地区", "主要目的港", "历史订单数", "披露采购额($)", "活跃状态", "最近交易日", "联系渠道", "关联商品编码及联系建议"],
        [
            [
                idx, _xl_trade_summary(b["crm_tier"]), b["crm_score"], b["buyer_name"], b["entity_type"],
                b["country_display"], b["ports_display"], b["order_count"] if b["order_count"] > 0 else "-",
                round(b["order_amount_usd"], 2) if b["order_amount_usd"] > 0 else "-",
                b["recency_status"], b["latest_date"], b["contact_label"],
                f"HS: {b['hs6_display']} | {b['outreach_pitch']}",
            ]
            for idx, b in enumerate(crm_direct, start=1)
        ],
        [7, 14, 8, 32, 18, 18, 22, 12, 16, 13, 13, 13, 48],
        wrap_cols={4, 6, 7, 13},
        center_cols={1, 2, 3, 5, 10, 11, 12},
    )
    ws2.freeze_panes = "A5"

    # Sheet 3: 货代与物流通道方分列
    ws3 = wb.create_sheet("货代及物流商名录")
    r3 = _x_banner(ws3, 9, f"{sname} · 货代和第三方物流商名录（共 {len(crm_3pl)} 家）", "本表收录提单上登记为货代、船代或物流商的收货人。")
    _x_table(
        ws3, r3,
        ["序号", "货代/物流企业名称", "涉足国家/地区", "主要目的港", "历史提单数", "披露金额($)", "活跃状态", "最近交易日", "联系渠道"],
        [
            [idx, b["buyer_name"], b["country_display"], b["ports_display"], b["order_count"], round(b["order_amount_usd"], 2) if b["order_amount_usd"] > 0 else "-", b["recency_status"], b["latest_date"], b["contact_label"]]
            for idx, b in enumerate(crm_3pl, start=1)
        ],
        [7, 34, 20, 26, 13, 16, 13, 13, 13],
        wrap_cols={2, 3, 4},
        center_cols={1, 7, 8, 9},
        fill=_SUB_FILL,
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: 共现HS编码与港口分布
    ws4 = wb.create_sheet("关联商品编码及目的港")
    r4 = _x_banner(ws4, 5, f"{sname} · 关联商品编码及目的港", "按提单中的采购商家数统计。")
    ws4.cell(r4, 1, "一、关联商品编码（前 12 项）").font = _SEC_FONT
    r4 = _x_table(
        ws4, r4 + 1,
        ["6位 HS 编码", "品类参考说明", "覆盖直接采购商", "覆盖全部样本", "全样本占比"],
        [[h["hs6"], h["desc"], h["direct_buyers"], h["all_buyers"], h["share_pct"]] for h in (m.get("hs6_dist") or [])],
        [16, 30, 16, 16, 16],
        center_cols={1, 5},
    )
    ws4.cell(r4, 1, "二、主要目的港（前 12 位）").font = _SEC_FONT
    _x_table(
        ws4, r4 + 1,
        ["目的港代码或名称", "关联买方家数", "样本占比"],
        [[p["port"], p["buyer_count"], p["share_pct"]] for p in (m.get("top_ports") or [])],
        [24, 16, 16, 38, 10],
        center_cols={3},
        fill=_SUB_FILL,
    )
    ws4.freeze_panes = "A5"

    # Sheet 5: 口径与术语
    _append_caliber_sheet(wb, subject_name=sname, caliber_formal=m.get("caliber_formal") or {}, hygiene=m.get("data_hygiene") or {}, glossary=[
        ("买方总数及联系方式", "总数按检索关键词和国家统计。联系方式来自公开记录，联系前请核对现任采购负责人的信息。"),
        ("货代及物流商", "提单收货人可能是货代、船代或第三方物流商。按名称及业务关键词识别，综合贸易公司需另行核实。"),
        ("近期交易", "以最近一笔公开交易日期判断该买方近12个月是否有记录。"),
        ("跟进评分", "满分 100 分，综合交易日期、联系方式、订单数量、已披露采购金额和行业相关性。75 分及以上优先联系，55–74 分重点跟进，低于 55 分后续跟进。"),
        ("六位商品编码", "统计目标买方历史提单中的六位商品编码，可用来核对其关联采购品类。"),
        ("同时留有电话和邮箱", "联系前可先确认采购部门及其常用联系渠道。"),
    ])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


# --------------------------------------------------------------------------- #
# 3. Editable Word (.docx) Renderer with Full-Bleed Cover & 2x Retina Figures
#    (Supports ALL 4 scenarios: compare, targeted_buyers, enterprise, overseas_buyers)
# --------------------------------------------------------------------------- #

_DOC_COVER_BG = "0F2744"
_DOC_GOLD = "D4AF6A"
_DOC_NAVY = "0B3768"
_DOC_ACCENT = "0369A1"
_DOC_INK = "0F172A"
_DOC_SLATE = "334155"
_DOC_MUTED = "64748B"
_DOC_RISK = "B91C1C"
_DOC_WARN = "B45309"
_DOC_UP = "047857"
_DOC_TONE: Dict[str, Tuple[str, str]] = {
    "navy": ("0B3768", "E8F1FA"),
    "accent": ("0369A1", "E8F1FA"),
    "ok": ("047857", "ECFDF5"),
    "warn": ("B45309", "FEF3C7"),
    "risk": ("B91C1C", "FEE2E2"),
}

_D_HL_RE = re.compile(
    r"(?P<tag>【[^】]{1,42}】)"
    r"|(?P<risk>单一市场高依赖|高度集中|显著回落拐点|高风险|高关注|下降\s*\d+(?:\.\d+)?%|同比约?\s*-\d+(?:\.\d+)?%|行政处罚|经营异常|国际货代/3PL)"
    r"|(?P<warn>中关注|中度集中|未披露目的国|未完整年度\(YTD\)|YTD|公开性边界|统计口径分层|需人工复核)"
    r"|(?P<up>当前及历史清洁|低风险清洁|显著跃升拐点|增长\s*\+?\d+(?:\.\d+)?%|同比约?\s*\+\d+(?:\.\d+)?%|电话\+邮箱|同时留有电话和邮箱|高频大买家|高频稳定|P0\s*优先直拓|终端直客|高置信(?:（[^）]{1,18}）)?)"
    r"|(?P<act>联系采购方|重点跟进|优先直拓|组合报价|交叉销售|原件核验|渠道拓展|分散区域)"
    r"|(?P<kw>「[^」]{1,42}」)"
    r"|(?P<num>\$\d[\d,]*(?:\.\d+)?[BMK]?|(?:CR[1-5]\s*约?\s*|HHI\s*|约\s*)?\d[\d,]*(?:\.\d+)?(?:\s*(?:亿元|万元|亿|万|%|项|条|家|国|单|笔|岗|个|年|个月|天))|P[012](?:/P[12])?|\b20\d{2}-\d{2}-\d{2}\b)"
)

_D_HL_STYLE: Dict[str, Tuple[str, bool]] = {
    "tag": (_DOC_NAVY, True),
    "risk": (_DOC_RISK, True),
    "warn": (_DOC_WARN, True),
    "up": (_DOC_UP, True),
    "act": (_DOC_ACCENT, True),
    "kw": (_DOC_NAVY, True),
    "num": (_DOC_ACCENT, True),
}


def _d_clean(val: Any, default: str = "-") -> str:
    if val in (None, "", [], {}):
        return default
    if isinstance(val, (list, tuple)):
        parts = [str(x).strip() for x in val if x not in (None, "", [], {})]
        txt = "、".join(parts)
    else:
        txt = str(val)
    txt = sanitize_scope_copy(txt)
    txt = txt.replace("**", "").replace("`", "")
    txt = re.sub(r"\s+", " ", txt).strip()
    return txt or default


def _d_run(run, *, size: float = 9.0, bold: bool = False, color: str = _DOC_INK) -> None:
    run.font.name = "PingFang SC"
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for k in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        r_fonts.set(qn(k), "PingFang SC")
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def _d_add_highlighted_runs(
    paragraph,
    text: Any,
    *,
    base_size: float = 8.8,
    base_color: str = _DOC_INK,
    base_bold: bool = False,
) -> None:
    clean = _d_clean(text, default="-")
    if clean == "-":
        _d_run(paragraph.add_run("-"), size=base_size, bold=base_bold, color=_DOC_MUTED)
        return
    pos = 0
    for m in _D_HL_RE.finditer(clean):
        if m.start() > pos:
            _d_run(paragraph.add_run(clean[pos : m.start()]), size=base_size, bold=base_bold, color=base_color)
        grp = m.lastgroup or "num"
        hc, hb = _D_HL_STYLE.get(grp, (_DOC_ACCENT, True))
        _d_run(paragraph.add_run(m.group(0)), size=base_size, bold=hb, color=hc)
        pos = m.end()
    if pos < len(clean):
        _d_run(paragraph.add_run(clean[pos:]), size=base_size, bold=base_bold, color=base_color)


def _d_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(old)
    tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))


def _d_margins(cell, *, top: int = 65, bottom: int = 65, left: int = 90, right: int = 90) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(old)
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _d_borders(table, *, box: bool = False, color: str = "CBD5E1") -> None:
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    if box:
        xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
            f'<w:left w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
            f'<w:right w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            "</w:tblBorders>"
        )
    else:
        xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{_DOC_NAVY}"/>'
            '<w:left w:val="none"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{_DOC_NAVY}"/>'
            '<w:right w:val="none"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
            "</w:tblBorders>"
        )
    tbl_pr.append(parse_xml(xml))


def _d_section(doc: docx.Document, title: str, subtitle: str = "") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    _d_run(p.add_run(title), size=11.8, bold=True, color=_DOC_NAVY)
    p._p.get_or_add_pPr().append(
        parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="3" w:color="{_DOC_NAVY}"/></w:pBdr>')
    )
    if subtitle:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.keep_with_next = True
        _d_run(sp.add_run(_d_clean(subtitle, "")), size=8.5, color=_DOC_MUTED)


def _d_sub(doc: docx.Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    _d_run(p.add_run(_d_clean(title, "")), size=10.0, bold=True, color=_DOC_ACCENT)


def _d_callout(doc: docx.Document, title: str, body: str, tone: str = "navy") -> None:
    bd_hex, bg_hex = _DOC_TONE.get(tone, _DOC_TONE["navy"])
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
            f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{bd_hex}"/>'
            "</w:tblBorders>"
        )
    )
    row = tbl.rows[0]
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    c = row.cells[0]
    c.width = Cm(17.0)
    _d_shading(c, bg_hex)
    _d_margins(c, top=80, bottom=80, left=130, right=115)
    p0 = c.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(3)
    _d_run(p0.add_run(_d_clean(title)), size=9.5, bold=True, color=bd_hex)
    p1 = c.add_paragraph()
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(0)
    p1.paragraph_format.line_spacing = 1.24
    _d_add_highlighted_runs(p1, body, base_size=8.8, base_color=_DOC_SLATE)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def _d_status_style(txt: str) -> Optional[Tuple[str, str]]:
    if any(k in txt for k in ("高风险", "单一市场高依赖", "显著回落", "当前异常", "阻断")):
        return (_DOC_RISK, "FEE2E2")
    if any(k in txt for k in ("中关注", "高关注", "高度集中", "中度集中", "货代", "3PL", "YTD")):
        return (_DOC_WARN, "FEF3C7")
    if any(k in txt for k in ("当前及历史清洁", "低风险清洁", "P0", "电话+邮箱", "多元分散", "终端直客", "垂直")):
        return (_DOC_UP, "ECFDF5")
    return None


def _d_table(
    doc: docx.Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths_cm: Sequence[float],
    *,
    highlight_cols: Optional[set[int]] = None,
    status_cols: Optional[set[int]] = None,
) -> None:
    if not rows:
        return
    highlight_cols = highlight_cols or set()
    status_cols = status_cols or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _d_borders(tbl, box=False)
    hdr_row = tbl.rows[0]
    hdr_row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    hdr_row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for i, h in enumerate(headers):
        c = hdr_row.cells[i]
        c.width = Cm(widths_cm[i])
        _d_shading(c, _DOC_NAVY)
        _d_margins(c, top=68, bottom=68, left=80, right=80)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        _d_run(p.add_run(_d_clean(h)), size=8.5, bold=True, color="FFFFFF")
    for r_i, rv in enumerate(rows):
        row = tbl.rows[r_i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        bg = "F8FBFF" if r_i % 2 == 1 else "FFFFFF"
        for c_i, val in enumerate(rv):
            c = row.cells[c_i]
            c.width = Cm(widths_cm[c_i])
            txt = _d_clean(val)
            st = _d_status_style(txt) if c_i in status_cols else None
            _d_shading(c, st[1] if st else bg)
            _d_margins(c, top=55, bottom=55, left=80, right=80)
            c.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.18
            if st:
                _d_run(p.add_run(txt), size=8.2, bold=True, color=st[0])
            elif c_i in highlight_cols:
                _d_add_highlighted_runs(p, txt, base_size=8.2, base_color=_DOC_INK, base_bold=(c_i == 0))
            else:
                _d_run(p.add_run(txt), size=8.2, bold=(c_i == 0), color=_DOC_INK if txt != "-" else _DOC_MUTED)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def _extract_cockpit_svgs(cockpit_html: str) -> List[Tuple[str, str, str, int]]:
    """Extract (fig_id, title, svg_markup, width_px) from BOTH scenario & board HTML."""
    out: List[Tuple[str, str, str, int]] = []
    if not cockpit_html or "<svg" not in cockpit_html:
        return out
    for idx, m in enumerate(
        re.finditer(r'<div class="chart-card">([\s\S]*?)(<svg[\s\S]*?</svg>)', cockpit_html),
        start=1,
    ):
        head, svg = m.group(1), m.group(2)
        mt = re.search(r'<div class="panel-title"[^>]*>(?:<span>)?([^<]+)', head)
        title = _html.unescape(mt.group(1)).strip() if mt else f"核心分析图表 {idx}"
        out.append((f"fig_{idx}", title, svg, 960))
    return out


from chart_evidence import bind_chart_sources, launch_chart_browser


@bind_chart_sources
def _rasterize_svgs(items: Sequence[Tuple[str, str, int]]) -> Dict[str, bytes]:
    if not items:
        return {}
    blocks = [
        f'<div class="svg-wrap" id="svg_{i}" style="display:inline-block;background:#ffffff;padding:8px 10px;width:{int(w)}px;box-sizing:border-box;">{svg}</div>'
        for i, (_k, svg, w) in enumerate(items)
    ]
    doc_html = (
        "<!doctype html><html><head><meta charset='utf-8'><style>"
        "body{margin:0;padding:12px;background:#ffffff;font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei','Noto Sans CJK SC','Noto Sans SC','Source Han Sans SC','WenQuanYi Micro Hei',sans-serif;}"
        ".svg-wrap{margin-bottom:14px;}.svg-wrap svg{display:block;width:100%;height:auto;}"
        "</style></head><body>" + "".join(blocks) + "</body></html>"
    )
    png_map: Dict[str, bytes] = {}
    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = launch_chart_browser(p)
        try:
            ctx = browser.new_context(viewport={"width": 1120, "height": 1400}, device_scale_factor=2)
            page = ctx.new_page()
            page.set_content(doc_html, wait_until="load")
            page.wait_for_timeout(120)
            for i, (k, _svg, _w) in enumerate(items):
                b = page.locator(f"#svg_{i}").screenshot(type="png")
                if b:
                    png_map[k] = b
        finally:
            browser.close()
    return png_map


def _add_cover_banner(
    doc: docx.Document,
    *,
    tag: str,
    title: str,
    subject: str,
    subtitle: str,
    gen_date: str,
    kpis: Optional[Sequence[Mapping[str, Any]]] = None,
) -> None:
    """Clean institutional hardcover-inspired Page-1 cover with `#0F2744` banner + optional KPI strip."""
    tbl = doc.add_table(rows=2, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _d_borders(tbl, box=True, color=_DOC_COVER_BG)

    c0 = tbl.rows[0].cells[0]
    c0.width = Cm(17.0)
    _d_shading(c0, _DOC_COVER_BG)
    _d_margins(c0, top=400, bottom=340, left=260, right=260)
    p_tag = c0.paragraphs[0]
    p_tag.paragraph_format.space_after = Pt(14)
    _d_run(p_tag.add_run(_d_clean(tag)), size=10.0, bold=True, color=_DOC_GOLD)

    p_sub = c0.add_paragraph()
    p_sub.paragraph_format.space_after = Pt(10)
    _d_run(p_sub.add_run(_d_clean(subject)), size=20.0, bold=True, color="FFFFFF")

    p_t = c0.add_paragraph()
    p_t.paragraph_format.space_after = Pt(14)
    _d_run(p_t.add_run(_d_clean(title)), size=14.0, bold=True, color="93C5FD")

    p_d = c0.add_paragraph()
    p_d.paragraph_format.space_after = Pt(0)
    p_d.paragraph_format.line_spacing = 1.28
    _d_run(p_d.add_run(_d_clean(subtitle)), size=9.5, color="CBD5E1")

    c1 = tbl.rows[1].cells[0]
    c1.width = Cm(17.0)
    _d_shading(c1, "F8FAFC")
    _d_margins(c1, top=140, bottom=140, left=260, right=260)
    pm = c1.paragraphs[0]
    pm.paragraph_format.space_after = Pt(0)
    _d_run(pm.add_run(f"生成日期：{gen_date}   ｜   海关进出口与全球贸易专项分析   ｜   数据口径与边界详见文末附录"), size=8.6, color=_DOC_MUTED)

    if kpis:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(8)
        sp.paragraph_format.space_after = Pt(4)
        _d_run(sp.add_run("核心业务指标总览"), size=10.5, bold=True, color=_DOC_NAVY)
        _d_table(
            doc,
            ["核心评估指标", "当前量化值", "口径与结构说明"],
            [[k.get("label", "-"), k.get("value", "-"), k.get("hint", "-")] for k in list(kpis)[:6]],
            [4.2, 4.0, 8.8],
            highlight_cols={1, 2},
        )

    doc.add_page_break()


def _d_figure(doc: docx.Document, title: str, png_bytes: bytes) -> None:
    tbl = doc.add_table(rows=2, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _d_borders(tbl, box=True, color="CBD5E1")
    r0, r1 = tbl.rows[0], tbl.rows[1]
    r0._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    r1._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    c0, c1 = r0.cells[0], r1.cells[0]
    c0.width = c1.width = Cm(17.0)
    _d_shading(c0, "F8FAFC")
    _d_margins(c0, top=60, bottom=60, left=110, right=110)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(0)
    p0.paragraph_format.keep_with_next = True
    _d_run(p0.add_run(_d_clean(title)), size=9.0, bold=True, color=_DOC_NAVY)

    _d_shading(c1, "FFFFFF")
    _d_margins(c1, top=75, bottom=75, left=75, right=75)
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(0)
    p1.add_run().add_picture(io.BytesIO(png_bytes), width=Cm(15.8))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(5)


def _d_fmt_usd_compact(raw_val: Any) -> str:
    if raw_val in (None, "", "-"):
        return "-"
    try:
        v = float(str(raw_val).replace("$", "").replace(",", "").strip())
    except Exception:
        return _d_clean(raw_val)
    if v <= 0:
        return "$0" if v == 0 else "-"
    if v >= 1e9:
        return f"${v / 1e9:,.2f}B"
    if v >= 1e6:
        return f"${v / 1e6:,.2f}M"
    if v >= 1e3:
        return f"${v / 1e3:,.1f}K"
    return f"${v:,.0f}"


def _d_fmt_weight(raw_val: Any) -> str:
    if raw_val in (None, "", "-"):
        return "-"
    try:
        v = float(str(raw_val).replace(",", "").strip())
    except Exception:
        return _d_clean(raw_val)
    if v < 0:
        return "-"
    if v >= 1e6:
        return f"{v / 1e3:,.1f} 吨"
    return f"{v:,.0f} kg"


def _d_tone_from_severity(sev: str) -> str:
    s = str(sev or "")
    if any(k in s for k in ("高风险", "单一市场高依赖", "阻断")):
        return "risk"
    if any(k in s for k in ("高关注", "中关注", "预警")):
        return "warn"
    if any(k in s for k in ("低风险", "清洁", "领先", "优势")):
        return "ok"
    return "accent"


def _append_docx_appendices(
    doc: docx.Document,
    *,
    caliber_formal: Mapping[str, Any],
    glossary: Sequence[Tuple[str, str]],
) -> None:
    """Append clean bottom appendices (ZERO 数据问题发现以及处理方式!)."""
    _d_section(doc, "附录一：口径与边界", "明确本次分析的数据范围、参考依据与使用边界")
    _d_table(
        doc,
        ["口径项", "详细说明"],
        [
            ["数据范围", caliber_formal.get("data_scope") or "-"],
            ["参考依据", caliber_formal.get("reference_basis") or "-"],
            ["需要注意的点", caliber_formal.get("attention_text") or "-"],
        ],
        [3.4, 13.6],
        highlight_cols={1},
    )
    _d_section(doc, "附录二：指标口径与专业术语注释", "统一核心贸易指标、集中度与合规时效口径定义")
    _d_table(doc, ["专业术语 / 指标", "口径定义与解读提示"], [[t, d] for t, d in glossary], [4.2, 12.8])


def _build_enterprise_docx_body(
    doc: docx.Document,
    sec0: Any,
    payload: Mapping[str, Any],
    meta: Mapping[str, str],
    svgs: Sequence[Tuple[str, str, str, int]],
    png_map: Mapping[str, bytes],
    gen_date: str,
) -> None:
    """Bespoke institutional Word builder for `enterprise` mode (e.g., customs_catl)."""
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    model = core.get("customs_trade") or build_customs_trade_model(payload, dry_run=bool(ds.get("dry_run")))
    forensics = core.get("customs_forensics") if isinstance(core.get("customs_forensics"), Mapping) else {}
    fkpis = forensics.get("summary_kpis") if isinstance(forensics.get("summary_kpis"), Mapping) else {}
    dual = payload.get("risk_dual_track") or forensics.get("risk_dual_track") or {}

    sname = str(model.get("subject_name") or (payload.get("subject") or {}).get("enterprise") or "目标企业")
    yearly_trade = list(model.get("yearly_trade") or [])
    regs = list(model.get("regions") or [])
    hs_specific = list(model.get("hs_specific") or [])
    hs_unclassified = list(model.get("hs_unclassified") or [])
    overseas_buyers = list(model.get("overseas_buyers") or [])
    recruitment_kv = list(model.get("recruitment_kv") or [])
    certs = list(model.get("certs") or [])
    sub_trade = model.get("subsidiary_trade") if isinstance(model.get("subsidiary_trade"), Mapping) else {}
    sub_checked = list(sub_trade.get("subsidiaries_checked") or [])

    valid_regs = [
        r for r in regs
        if not str(r.get("country") or "").startswith("未披露目的国") and str(r.get("country") or "-") != "-"
    ]
    exp_total_usd = sum(float(r.get("amount_usd") or 0) for r in (model.get("export_trends") or []))
    sub_bits = [
        f"出口跨度 {len(model.get('export_trends') or [])} 个年度",
        f"已返回出口额合计 {_d_fmt_usd_compact(exp_total_usd)}",
        f"有效目的国 {len(valid_regs)} 国",
        f"具体 HS 编码 {len(hs_specific)} 类",
    ]
    if dual.get("verdict"):
        sub_bits.append(f"合规记录：{__import__('docx_report_kit')._fit_complete_clauses(str(dual['verdict']), max_chars=48, end_period=False)}")

    _add_cover_banner(
        doc,
        tag=meta["cover_tag"],
        title=meta["docx_prefix"],
        subject=sname,
        subtitle=" · ".join(sub_bits),
        gen_date=gen_date,
        kpis=list(model.get("kpis") or []),
    )
    p_h = sec0.header.paragraphs[0]
    _d_run(p_h.add_run(f"{sname} · {meta['docx_prefix']}"), size=8.0, color=_DOC_MUTED)

    # Map charts to chapters cleanly
    fig_slots: Dict[str, Tuple[str, str, bytes]] = {}
    used_f: set[str] = set()
    for cid, ctitle, _s, _w in svgs:
        png = png_map.get(cid)
        if not png:
            continue
        if "出口年度趋势" in ctitle and "export_trend" not in fig_slots:
            fig_slots["export_trend"] = (cid, ctitle, png)
            used_f.add(cid)
        elif "进口年度趋势" in ctitle and "import_trend" not in fig_slots:
            fig_slots["import_trend"] = (cid, ctitle, png)
            used_f.add(cid)
        elif "目的国" in ctitle and "regions" not in fig_slots:
            fig_slots["regions"] = (cid, ctitle, png)
            used_f.add(cid)
        elif "HS" in ctitle and "hs" not in fig_slots:
            fig_slots["hs"] = (cid, ctitle, png)
            used_f.add(cid)
    extra_figs = [(cid, ct, png_map[cid]) for cid, ct, _s, _w in svgs if cid not in used_f and png_map.get(cid)]
    fig_no = 1

    # Chapter 1: 进出口规模走势与年度拐点分析
    _d_section(doc, "一、进出口规模走势与年度拐点分析", "核查母公司本级多年度双向贸易规模、历史峰值与相邻完整年度拐点")
    conclusions = [c for c in (forensics.get("synthesized_conclusions") or []) if isinstance(c, Mapping)]
    for c in conclusions[:3]:
        ev = str(c.get("evidence") or "").strip().rstrip("。")
        act = str(c.get("action") or "").strip()
        body = f"{ev}。建议：{act}" if (ev and act) else (ev or act)
        _d_callout(
            doc,
            f"【{c.get('layer', '核心研判')}｜{c.get('severity', '关注')}】{c.get('headline', '')}",
            body,
            tone=_d_tone_from_severity(str(c.get("severity") or "")),
        )

    for key in ("export_trend", "import_trend"):
        if key in fig_slots:
            _cid, ct, png = fig_slots[key]
            _d_figure(doc, f"图 {fig_no}：{ct}", png)
            fig_no += 1

    if yearly_trade:
        _d_sub(doc, "1.1 母公司本级进出口年度明细（区分完整年度与当年 YTD）")
        _d_table(
            doc,
            ["年度", "统计口径说明", "出口额（美元）", "出口订单", "进口额（美元）", "进口订单"],
            [
                [
                    y.get("year", "-"),
                    y.get("note", "-"),
                    _d_fmt_usd_compact(y.get("export_usd")),
                    f"{int(float(y['export_orders'])):,}" if str(y.get("export_orders") or "").replace(".", "").isdigit() else y.get("export_orders", "-"),
                    _d_fmt_usd_compact(y.get("import_usd")),
                    f"{int(float(y['import_orders'])):,}" if str(y.get("import_orders") or "").replace(".", "").isdigit() else y.get("import_orders", "-"),
                ]
                for y in yearly_trade
            ],
            [1.8, 3.6, 3.2, 2.4, 3.2, 2.8],
            highlight_cols={2, 4},
            status_cols={1},
        )

    inf_rows = [x for x in (forensics.get("inflection_points") or []) if isinstance(x, Mapping)]
    if inf_rows:
        _d_sub(doc, "1.2 相邻完整年度趋势拐点（自动排除未完整年度与缺年插值）")
        _d_table(
            doc,
            ["周期 / 拐点", "变动量化事实", "口径说明"],
            [[x.get("period"), x.get("change_text"), x.get("note")] for x in inf_rows[:10]],
            [4.0, 7.6, 5.4],
            highlight_cols={1},
        )

    # Chapter 2: 出口目的地与市场集中度
    _d_section(doc, "二、出口目的地与市场集中度", f"全量覆盖有效目的国 {len(valid_regs)} 个（另隔离未披露聚合桶），识别单一市场依赖度与多元化空间")
    dep_rows = [x for x in (forensics.get("dependency_analysis") or []) if isinstance(x, Mapping)]
    if dep_rows:
        _d_sub(doc, "2.1 目的国与品类集中度结构诊断")
        _d_table(
            doc,
            ["分析维度", "量化指标（推算）", "结构评级", "口径与说明"],
            [[x.get("dimension"), x.get("metric_value"), x.get("risk_level"), x.get("note")] for x in dep_rows],
            [3.6, 5.4, 2.4, 5.6],
            highlight_cols={1},
            status_cols={2},
        )

    if "regions" in fig_slots:
        _cid, ct, png = fig_slots["regions"]
        _d_figure(doc, f"图 {fig_no}：{ct}", png)
        fig_no += 1

    if valid_regs:
        tot_reg_usd = sum(float(r.get("amount_usd") or 0) for r in valid_regs)
        sorted_regs = sorted(valid_regs, key=lambda r: (-float(r.get("amount_usd") or 0), -int(r.get("orders") or 0)))
        _d_sub(doc, f"2.2 核心出口目的国 Top {min(len(sorted_regs), 20)}（共 {len(valid_regs)} 国；全量明细见同目录 Excel）")
        _d_table(
            doc,
            ["#", "目的国 / 地区", "出口订单数", "披露出口额（美元）", "占披露出口额比", "净重规模"],
            [
                [
                    str(i),
                    r.get("country", "-"),
                    f"{int(r.get('orders') or 0):,}",
                    _d_fmt_usd_compact(r.get("amount_usd") or r.get("amount_display")),
                    f"约 {float(r.get('amount_usd') or 0) * 100.0 / tot_reg_usd:.1f}%" if (tot_reg_usd > 0 and float(r.get("amount_usd") or 0) > 0) else "-",
                    _d_fmt_weight(r.get("weight_kg") or r.get("weight_display")),
                ]
                for i, r in enumerate(sorted_regs[:20], start=1)
            ],
            [1.0, 3.6, 2.8, 3.4, 3.0, 3.2],
            highlight_cols={3, 4},
        )

    # Chapter 3: 主营 HS 商品结构、海外认证与外贸人才信号
    _d_section(doc, "三、主营 HS 商品结构、海外认证与外贸人才信号", "出口品类按已分类记录统计，外贸岗位招聘情况另列")
    if "hs" in fig_slots:
        _cid, ct, png = fig_slots["hs"]
        _d_figure(doc, f"图 {fig_no}：{ct}", png)
        fig_no += 1

    if hs_specific or hs_unclassified:
        tot_hs_orders = max(1, sum(int(h.get("orders") or 0) for h in hs_specific))
        hs_rows_tbl = [
            [
                str(i),
                hs_label(h.get("hs_code")),
                f"{int(h.get('orders') or 0):,}",
                f"约 {int(h.get('orders') or 0) * 100.0 / tot_hs_orders:.1f}%",
                "具体 HS 编码",
            ]
            for i, h in enumerate(hs_specific[:12], start=1)
        ]
        for u in hs_unclassified:
            hs_rows_tbl.append(["-", u.get("hs_code", "其他（未分类）"), f"{int(u.get('orders') or 0):,}", "单独隔离不计入CR3", "未分类记录"])
        _d_sub(doc, "3.1 主营出口 HS 编码品类结构")
        _d_table(
            doc,
            ["#", "HS 编码与品类参考", "出口订单数", "占具体HS订单比", "归类说明"],
            hs_rows_tbl,
            [1.0, 7.0, 2.8, 3.4, 2.8],
            highlight_cols={2, 3},
        )

    if recruitment_kv or certs:
        _d_sub(doc, "3.2 外贸人才招聘脉冲与海外合规产品认证")
        rec_rows = [[kv.get("label", "-"), kv.get("value", "-"), "公开外贸/出海招聘统计"] for kv in recruitment_kv]
        if certs:
            for c in certs[:10]:
                rec_rows.append([f"海外认证 · {c.get('cert_type', '-')}", f"{c.get('domain', '-')} / {c.get('product', '-')}", "公开产品认证记录"])
        else:
            rec_rows.append(["海外产品认证记录", "0 项（当前公开库未披露）", "建议结合 CE/UL/UN38.3 证书原件复核"])
        _d_table(doc, ["指标 / 资质维度", "数值 / 明细", "核查说明"], rec_rows, [4.6, 6.4, 6.0], highlight_cols={1})

    # Chapter 4: 海外采购商线索与核心外贸子公司分列核查
    if overseas_buyers or sub_checked or extra_figs:
        _d_section(doc, "四、海外采购商线索与核心外贸子公司分列核查", "展示主营 HS 关联海外买家样本，并按独立法人分列核查核心外贸子公司报关记录")
        for _cid, ct, png in extra_figs:
            _d_figure(doc, f"图 {fig_no}：{ct}", png)
            fig_no += 1

        if overseas_buyers:
            _d_sub(doc, f"4.1 关联海外采购商代表线索（共 {len(overseas_buyers)} 家）")
            _d_table(
                doc,
                ["采购商名称", "涉足国家/地区", "主要港口", "关联 HS 与采购产品", "最近交易"],
                [
                    [
                        b.get("buyer_name", "-"),
                        b.get("country_display") or b.get("country") or "-",
                        b.get("ports_display") or "-",
                        f"{str(b.get('hs_code') or '-')}｜{str(b.get('product') or '-')}",
                        b.get("latest_date") or "-",
                    ]
                    for b in overseas_buyers[:12]
                ],
                [4.0, 2.6, 2.6, 5.8, 2.0],
            )

        if sub_checked:
            _d_sub(doc, "4.2 集团母公司与核心外贸子公司分列核查（不作未去重直接混加）")
            parent_orders = sum(int(r.get("orders") or 0) for r in (model.get("export_trends") or []))
            parent_top_c = "、".join(r["country"] for r in valid_regs[:3]) or "-"
            comp_rows = [
                [sname, "母公司本级", "本级", f"{len(model.get('export_trends') or [])} 年", _d_fmt_usd_compact(exp_total_usd), f"{parent_orders:,}", f"{len(valid_regs)} 国（{parent_top_c}）"]
            ]
            for s in sub_checked:
                comp_rows.append([
                    s.get("name", "-"),
                    "核心外贸子公司",
                    s.get("ratio", "-"),
                    f"{s.get('export_years', 0)} 年",
                    s.get("export_usd_display", "-"),
                    f"{int(s.get('export_orders_sum') or 0):,}",
                    f"{s.get('region_count', 0)} 国（{s.get('top_countries', '-')}）",
                ])
            _d_table(
                doc,
                ["所属主体", "主体层级", "持股", "出口年度", "出口额", "订单数", "主要目的国"],
                comp_rows,
                [4.0, 2.2, 1.3, 1.6, 2.2, 1.7, 4.0],
            )

    # Chapter 5: 海关信用与关联主体近期与历史合规记录核查
    e_probes = [x for x in (forensics.get("entity_probes") or []) if isinstance(x, Mapping)]
    _d_section(doc, "五、海关信用与关联主体近期与历史合规记录核查", "严格区分「当前在列/近12个月新增风险」与「12个月前/已移出历史记录」")
    cur_cnt = int(dual.get("current_count") or fkpis.get("current_compliance_alerts") or 0)
    hist_cnt = int(dual.get("historical_count") or fkpis.get("historical_compliance_records") or 0)
    verdict_txt = str(dual.get("verdict") or "低风险清洁（当前及历史公开维度均未见行政处罚或经营异常）")
    cutoff_txt = str(dual.get("cutoff_date") or "-")
    _d_callout(
        doc,
        "【合规核查结果】外贸主主体及核心关联子公司信用核查",
        f"共穿透核查 {len(e_probes) or int(fkpis.get('probed_entities') or 1)} 家关联主体（时效切分窗口：{cutoff_txt} 至今）："
        f"当前在列/近 12 个月风险 {cur_cnt} 项，12 个月前/已移出历史记录 {hist_cnt} 项；综合研判：{verdict_txt}。",
        tone="risk" if cur_cnt > 0 else ("warn" if hist_cnt > 0 else "ok"),
    )
    if e_probes:
        _d_table(
            doc,
            ["核查主体", "股权角色", "时效分层评级", "当前风险", "历史记录", "核查说明"],
            [
                [
                    x.get("name", "-"),
                    f"{x.get('role', '-')} ({x.get('ratio', '-')})",
                    x.get("compliance_tier") or x.get("risk_level") or "当前及历史清洁",
                    f"{x.get('current_alert_count', 0)} 项",
                    f"{x.get('historical_record_count', 0)} 项",
                    x.get("compliance_flags") or "-",
                ]
                for x in e_probes[:12]
            ],
            [4.2, 2.6, 2.6, 1.5, 1.5, 4.6],
            status_cols={2},
        )

    cf = _extract_caliber(payload)
    _append_docx_appendices(doc, caliber_formal=cf, glossary=_SCENARIO_GLOSSARY["enterprise"])


def _build_overseas_buyers_docx_body(
    doc: docx.Document,
    sec0: Any,
    payload: Mapping[str, Any],
    meta: Mapping[str, str],
    svgs: Sequence[Tuple[str, str, str, int]],
    png_map: Mapping[str, bytes],
    gen_date: str,
) -> None:
    """Bespoke institutional Word builder for `overseas_buyers` mode (e.g., customs_overseas_battery)."""
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    model = core.get("customs_trade") or build_customs_trade_model(payload, dry_run=bool(ds.get("dry_run")))
    forensics = core.get("customs_forensics") if isinstance(core.get("customs_forensics"), Mapping) else {}

    sname = str(model.get("subject_name") or (payload.get("subject") or {}).get("enterprise") or "海外采购商开发")
    buyers = list(model.get("overseas_buyers") or [])
    country_dist = list(model.get("buyer_country_dist") or [])
    scale_tiers = list(model.get("buyer_scale_tiers") or [])
    contact_sum = dict(model.get("contact_summary") or {})
    hs_dist = list(model.get("buyer_hs_dist") or [])
    bstats = dict(model.get("buyer_stats") or {})
    total_matches = model.get("total_matches")
    total_display = f"{int(total_matches):,} 家" if total_matches is not None else "待核实"

    # Classify Direct Buyers vs Freight-Forwarder / 3PL Channel Entities deterministically
    direct_buyers: List[Dict[str, Any]] = []
    logistics_buyers: List[Dict[str, Any]] = []
    port_all_counter: Counter[str] = Counter()
    port_direct_counter: Counter[str] = Counter()

    for b in buyers:
        bname = str(b.get("buyer_name") or "").strip()
        is_3pl = bool(_LOGISTICS_3PL_RE.search(bname))
        is_vert = (not is_3pl) and bool(_ENERGY_VERTICAL_RE.search(bname) or any(str(h).startswith(("8507", "8504", "8541")) for h in (b.get("hs_codes") or [])))
        orders = int(b.get("order_count") or 0)
        usd = float(b.get("order_amount_usd") or 0.0)
        has_phone = bool(b.get("has_phone"))
        has_email = bool(b.get("has_email"))
        latest = str(b.get("latest_date") or "")

        # Deterministic outreach priority score (0-100) for direct buyers
        score = 0
        if latest >= "2026-01-01":
            score += 28
        elif latest >= "2025-01-01":
            score += 20
        elif latest >= "2024-01-01":
            score += 10
        if has_phone and has_email:
            score += 24
        elif has_phone or has_email:
            score += 14
        if orders >= 100:
            score += 20
        elif orders >= 20:
            score += 14
        elif orders >= 5:
            score += 8
        if usd >= 5e6:
            score += 16
        elif usd >= 5e5:
            score += 12
        elif usd > 0:
            score += 6
        if is_vert:
            score += 12

        tier = "P0 优先直拓" if score >= 76 else ("P1 重点跟进" if score >= 58 else "P2 培育跟进")
        rec = dict(b)
        rec["is_3pl"] = is_3pl
        rec["entity_type"] = "国际货代/3PL通道" if is_3pl else ("能源/电池垂直直客" if is_vert else "综合终端采购商")
        rec["outreach_score"] = score
        rec["outreach_tier"] = tier

        seen_ports: set[str] = set()
        for pt in (b.get("ports") or []):
            pt_clean = str(pt or "").strip()
            if pt_clean and pt_clean != "-" and pt_clean not in seen_ports:
                seen_ports.add(pt_clean)
                port_all_counter[pt_clean] += 1
                if not is_3pl:
                    port_direct_counter[pt_clean] += 1

        if is_3pl:
            logistics_buyers.append(rec)
        else:
            direct_buyers.append(rec)

    direct_buyers.sort(key=lambda x: (-x["outreach_score"], -float(x.get("order_amount_usd") or 0), -int(x.get("order_count") or 0)))
    logistics_buyers.sort(key=lambda x: (-int(x.get("order_count") or 0), -float(x.get("order_amount_usd") or 0)))

    p0_cnt = sum(1 for x in direct_buyers if x["outreach_tier"].startswith("P0"))
    p1_cnt = sum(1 for x in direct_buyers if x["outreach_tier"].startswith("P1"))
    p2_cnt = sum(1 for x in direct_buyers if x["outreach_tier"].startswith("P2"))
    vert_cnt = sum(1 for x in direct_buyers if "垂直" in x["entity_type"])
    direct_both_cnt = sum(1 for x in direct_buyers if x.get("has_phone") and x.get("has_email"))
    direct_usd_sum = sum(float(x.get("order_amount_usd") or 0) for x in direct_buyers)

    _add_cover_banner(
        doc,
        tag=meta["cover_tag"],
        title=meta["docx_prefix"],
        subject=sname,
        subtitle=(
            f"匹配总量 {total_display} → 入库分析 {len(buyers)} 家 → 筛选终端直客 {len(direct_buyers)} 家"
            f"（分离国际货代/3PL {len(logistics_buyers)} 家）· 联系方式披露比例 {contact_sum.get('contact_rate_pct', '-')}"
        ),
        gen_date=gen_date,
        kpis=list(model.get("kpis") or []),
    )
    p_h = sec0.header.paragraphs[0]
    _d_run(p_h.add_run(f"{sname} · {meta['docx_prefix']}"), size=8.0, color=_DOC_MUTED)

    # Chapter 1: 采购商数量与筛选结果
    _d_section(doc, "一、采购商数量与筛选结果", "分别列出直接采购商和物流企业，说明联系方式和跟进顺序")
    conclusions = [c for c in (forensics.get("synthesized_conclusions") or []) if isinstance(c, Mapping)]
    for c in conclusions[:3]:
        ev = str(c.get("evidence") or "").strip().rstrip("。")
        act = str(c.get("action") or "").strip()
        body = f"{ev}。建议：{act}" if (ev and act) else (ev or act)
        _d_callout(
            doc,
            f"【{c.get('layer', '拓客研判')}｜{c.get('severity', '核心发现')}】{c.get('headline', '')}",
            body,
            tone=_d_tone_from_severity(str(c.get("severity") or "")),
        )

    _d_sub(doc, "1.1 直接采购商与货运代理数量")
    samp_n = max(1, len(buyers))
    _d_table(
        doc,
        ["漏斗 / 筛选层级", "企业数量", "占比 / 转化说明", "业务动作建议"],
        [
            ["筛选条件下的采购商匹配总量", total_display, "公开提单检索披露的匹配量", "与本次纳入样本对照"],
            ["本次入库量化分析样本", f"{len(buyers)} 家", f"高频稳定(≥20单) {bstats.get('freq20_count', 0)} 家 · 中位 {bstats.get('median_orders', 0)} 单", "完整名录见同目录 Excel 台账"],
            ["筛选终端直客（剥离货代）", f"{len(direct_buyers)} 家", f"占样本约 {len(direct_buyers) * 100.0 / samp_n:.1f}%（含能源/电池垂直直客 {vert_cnt} 家）", "外贸 B2B 首轮开发核心目标池"],
            ["其中：P0 / P1 / P2 分层", f"P0 {p0_cnt} / P1 {p1_cnt} / P2 {p2_cnt}", f"直客留有电话和邮箱 {direct_both_cnt} 家 · 披露采购额 {_d_fmt_usd_compact(direct_usd_sum)}", "按 P0 → P1 顺序启动开发信+电话跟进"],
            ["已分离国际货代 / 3PL 通道方", f"{len(logistics_buyers)} 家", f"占样本约 {len(logistics_buyers) * 100.0 / samp_n:.1f}%（如 DSV、货代/船代收货人）", "单独归入国际物流与清关合作池，不混入直客 KPI"],
        ],
        [4.2, 3.0, 5.2, 4.6],
        highlight_cols={1, 2},
    )

    dep_rows = [x for x in (forensics.get("dependency_analysis") or []) if isinstance(x, Mapping)]
    if dep_rows:
        _d_sub(doc, "1.2 采购商结构与开发优先级评估")
        _d_table(
            doc,
            ["评估维度", "量化指标", "结论评级", "口径说明"],
            [[x.get("dimension"), x.get("metric_value"), x.get("risk_level"), x.get("note")] for x in dep_rows],
            [3.6, 5.4, 2.2, 5.8],
            highlight_cols={1},
            status_cols={2},
        )

    # Chapter 2: 核心可视化图表（2x Retina PNG，内存栅格化）
    if svgs and any(png_map.get(cid) for cid, _t, _s, _w in svgs):
        _d_section(doc, "二、目标国别、采购频次、联系方式与共现 HS 可视化分析", "四维可视化图表直观呈现目标市场集中度、大买家占比、联系方式覆盖与配套品类")
        for idx, (cid, ctitle, _s, _w) in enumerate(svgs, start=1):
            if png_map.get(cid):
                _d_figure(doc, f"图 {idx}：{ctitle}", png_map[cid])

    # Chapter 3: 目的国、高频目的港与联系方式分布
    _d_section(doc, "三、目的国、高频目的港与联系方式分布", "定位主力市场国家、核心清关目的港及电话和邮箱披露情况")
    if country_dist:
        _d_sub(doc, "3.1 海外采购商目的国分布汇总")
        _d_table(
            doc,
            ["国家 / 地区", "买方家数", "样本占比", "高频(≥20单)", "含联系方式", "订单合计", "披露采购额"],
            [
                [c.get("country"), f"{c.get('buyer_count', 0)} 家", c.get("share_pct", "-"), f"{c.get('freq20_count', 0)} 家", f"{c.get('contact_count', 0)} 家", f"{int(c.get('orders_sum') or 0):,}", c.get("amount_display", "-")]
                for c in country_dist[:12]
            ],
            [2.8, 2.0, 2.0, 2.2, 2.2, 2.6, 3.2],
            highlight_cols={1, 6},
        )

    top_ports = port_all_counter.most_common(12)
    if top_ports:
        _d_sub(doc, "3.2 高频清关目的港分布 Top 12（区分终端直客与全部样本）")
        _d_table(
            doc,
            ["#", "目的港名称 / 代码", "关联全部买方", "关联终端直客", "样本覆盖占比"],
            [
                [str(i), pt, f"{cnt} 家", f"{port_direct_counter.get(pt, 0)} 家", f"约 {cnt * 100.0 / samp_n:.1f}%"]
                for i, (pt, cnt) in enumerate(top_ports, start=1)
            ],
            [1.0, 7.6, 2.8, 2.8, 2.8],
            highlight_cols={2, 3, 4},
        )

    c_breakdown = [x for x in (contact_sum.get("breakdown") or []) if isinstance(x, Mapping)]
    if scale_tiers or c_breakdown:
        _d_sub(doc, "3.3 采购频次梯队与联系方式类型")
        combo_rows: List[List[Any]] = []
        for t in scale_tiers:
            combo_rows.append(["采购频次分层", t.get("tier"), f"{t.get('count', 0)} 家", t.get("share_pct", "-")])
        for cb in c_breakdown:
            cnt = int(cb.get("count") or 0)
            combo_rows.append(["联系方式通道", cb.get("label"), f"{cnt} 家", f"约 {cnt * 100.0 / samp_n:.1f}%"])
        _d_table(doc, ["维度", "分层 / 通道类型", "覆盖买方数", "占样本比"], combo_rows, [3.2, 6.4, 3.6, 3.8], highlight_cols={2, 3})

    # Chapter 4: 优先直拓终端采购商短名单 & 货代通道方分列
    _d_section(
        doc,
        "四、直客 vs 货代通道分离与优先拓客短名单",
        f"优先直拓名单未计入 {len(logistics_buyers)} 家国际货代/3PL 通道方，按同时留有电话和邮箱、近12月活跃度、订单规模与垂类相关性排序",
    )
    if direct_buyers:
        _d_sub(doc, f"4.1 优先直拓终端采购商 Top {min(len(direct_buyers), 20)}（共 {len(direct_buyers)} 家直客，全量见 Excel 名录）")
        _d_table(
            doc,
            ["优先级", "采购商名称", "身份属性", "主要港口 / 国家", "订单 / 披露额", "最近交易", "触达"],
            [
                [
                    f"{b['outreach_tier']}\n({b['outreach_score']}分)",
                    b.get("buyer_name", "-"),
                    b.get("entity_type", "-"),
                    f"{b.get('country', '-')}｜{str(b.get('ports_display') or '-')}",
                    f"{int(b.get('order_count') or 0):,}单 / {_d_fmt_usd_compact(b.get('order_amount_usd'))}",
                    b.get("latest_date", "-"),
                    b.get("contact_label", "-"),
                ]
                for b in direct_buyers[:20]
            ],
            [2.0, 3.5, 2.3, 3.1, 2.7, 1.8, 1.6],
            status_cols={0, 6},
        )

    if logistics_buyers:
        _d_sub(doc, f"4.2 已分离国际货代与 3PL 物流通道方代表（Top {min(len(logistics_buyers), 12)} / 共 {len(logistics_buyers)} 家）")
        _d_table(
            doc,
            ["货代 / 物流商名称", "涉足国家/地区", "主要目的港", "历史提单数", "最近交易", "触达"],
            [
                [
                    b.get("buyer_name", "-"),
                    str(b.get("country_display") or "-"),
                    str(b.get("ports_display") or "-"),
                    f"{int(b.get('order_count') or 0):,}",
                    b.get("latest_date", "-"),
                    b.get("contact_label", "-"),
                ]
                for b in logistics_buyers[:12]
            ],
            [4.2, 2.8, 3.8, 2.2, 2.0, 2.0],
        )

    # Chapter 5: 高频共现 HS 编码与配套报价线索
    if hs_dist:
        _d_section(doc, "五、高频共现 HS 编码与组合报价线索", "识别样本海外买方高频同步采购的 6 位 HS 编码，支撑交叉销售与配套报价")
        _d_table(
            doc,
            ["#", "6 位 HS 编码与品类参考", "覆盖买方数", "样本占比", "业务拓展提示"],
            [
                [
                    str(i),
                    hs_label(h.get("hs_code")),
                    f"{h.get('buyer_count', 0)} 家",
                    h.get("share_pct", "-"),
                    "可纳入组合报价与配套方案目录" if i <= 5 else "可作为差异化交叉销售备选",
                ]
                for i, h in enumerate(hs_dist[:12], start=1)
            ],
            [1.0, 6.2, 2.6, 2.4, 4.8],
            highlight_cols={2, 3},
        )

    cf = _extract_caliber(payload)
    _append_docx_appendices(doc, caliber_formal=cf, glossary=_SCENARIO_GLOSSARY["overseas_buyers"])


def build_scenario_docx(
    payload: Mapping[str, Any],
    output_path: pathlib.Path,
    *,
    cockpit_html: str = "",
) -> pathlib.Path:
    mode = resolve_scenario_mode(payload)
    meta = get_scenario_meta(mode)
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(1.8)
    sec0.bottom_margin = Cm(1.8)
    sec0.left_margin = Cm(2.0)
    sec0.right_margin = Cm(2.0)
    sec0.different_first_page_header_footer = True

    p_ft = sec0.footer.paragraphs[0]
    p_ft.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _d_run(p_ft.add_run(f"海关进出口与全球外贸专项分析   ｜   {gen_date}"), size=8.0, color=_DOC_MUTED)

    svgs = _extract_cockpit_svgs(cockpit_html)
    png_map = _rasterize_svgs([(cid, s, w) for cid, _t, s, w in svgs])

    if mode == "compare":
        m = core.get("peer_compare") or {}
        sname = str(m.get("subject_name") or "多企出海对标")
        peers = list(m.get("peers") or [])
        overlaps = list(m.get("overlapping_markets") or [])
        exclusives = list(m.get("exclusive_markets") or [])
        _add_cover_banner(
            doc,
            tag=meta["cover_tag"],
            title=meta["docx_prefix"],
            subject=sname,
            subtitle=f"对标主体：{'、'.join(m.get('full_names') or [])} · 覆盖多年度进出口、全量目的国与近期与历史合规记录",
            gen_date=gen_date,
            kpis=list(payload.get("metrics") or []),
        )
        p_h = sec0.header.paragraphs[0]
        _d_run(p_h.add_run(f"{sname} · {meta['docx_prefix']}"), size=8.0, color=_DOC_MUTED)

        _d_section(doc, "一、多企出海实力对照与核心研判", "全量出口规模、目的国集中度、HS 品类与外贸人才脉冲")
        for c in (m.get("executive_highlights") or [])[:4]:
            _d_callout(doc, f"【{c.get('tag', '研判')}】{c.get('title', '')}", str(c.get("body", "")), tone=str(c.get("tone") or "navy"))
        _d_table(
            doc,
            ["对标企业", "出口跨度", "累计出口额", "近完整年同比", "有效目的国", "CR3 / HHI(推算)", "近3月招聘"],
            [
                [p["short_name"], f"{p['export_years']}年", p["export_total_usd_display"], p["yoy_label"], f"{p['valid_country_count']}国", f"{p['cr3_pct']:.1f}% / {p['hhi_usd']:.0f}", f"{p['recruit_3m']:,}岗"]
                for p in peers
            ],
            [2.4, 1.5, 2.3, 3.0, 1.8, 3.6, 2.4],
            highlight_cols={2, 3, 5},
        )
        for idx, (cid, ctitle, _s, _w) in enumerate(svgs, start=1):
            if png_map.get(cid):
                _d_figure(doc, f"图 {idx}：{ctitle}", png_map[cid])

        _d_section(doc, "二、重合出口阵地与独占前沿市场", f"正面重合 {len(overlaps)} 国 · 独占前沿 {len(exclusives)} 国")
        _d_sub(doc, f"2.1 正面重合出口目的国 Top {min(len(overlaps), 15)}")
        _d_table(
            doc,
            ["重合目的国", "领先方", "合计出口额", "合计订单", "各方金额与占比明细"],
            [[o["country"], o["leader"], o["combined_usd_display"], f"{o['combined_orders']:,}", o["breakdown_display"]] for o in overlaps[:15]],
            [2.2, 2.0, 2.3, 2.0, 8.5],
            highlight_cols={2, 4},
        )
        _d_sub(doc, f"2.2 各方独占出口目的国代表（前 {min(len(exclusives), 16)} 国）")
        _d_table(
            doc,
            ["独占企业", "目的国/地区", "出口金额", "订单数", "占该企出口比"],
            [[e["owner"], e["country"], e["amount_display"], f"{e['orders']:,}", e["share_display"]] for e in exclusives[:16]],
            [3.2, 3.8, 3.5, 3.0, 3.5],
            highlight_cols={2, 4},
        )

        _d_section(doc, "三、关联主体近期与历史合规记录核查", "严格区分当前在列/近12个月新增风险与12个月前/已移出历史记录")
        ep_rows: List[List[Any]] = []
        for p in peers:
            for ep in (p.get("entity_probes") or [])[:8]:
                ep_rows.append([p["short_name"], ep.get("name"), ep.get("compliance_tier"), str(ep.get("current_alert_count", 0)), str(ep.get("historical_record_count", 0)), ep.get("compliance_flags")])
        _d_table(
            doc,
            ["集团", "核查主体", "时效评级", "当前风险", "历史记录", "核查说明"],
            ep_rows or [["-", "当前及历史均清洁", "-", "0", "0", "-"]],
            [2.0, 4.4, 2.6, 1.4, 1.4, 5.2],
            status_cols={2},
        )

        _append_docx_appendices(doc, caliber_formal=m.get("caliber_formal") or _extract_caliber(payload), glossary=_SCENARIO_GLOSSARY["compare"])

    elif mode == "targeted_buyers":
        m = core.get("targeted_buyers") or {}
        sname = str(m.get("subject_name") or "海外精准采购商")
        kpis = m.get("kpis") or {}
        crm_direct = list(m.get("crm_direct") or [])
        hs6_dist = list(m.get("hs6_dist") or [])
        _add_cover_banner(
            doc,
            tag=meta["cover_tag"],
            title=meta["docx_prefix"],
            subject=sname,
            subtitle=f"全库 {_buyer_universe_display(kpis)} → 有联系方式 {int(kpis.get('filtered_total') or 0):,} 家 → 筛选终端直客 {len(crm_direct)} 家（已分离 {kpis.get('logistics_3pl_count', 0)} 家货代）",
            gen_date=gen_date,
            kpis=list(payload.get("metrics") or []),
        )
        p_h = sec0.header.paragraphs[0]
        _d_run(p_h.add_run(f"{sname} · {meta['docx_prefix']}"), size=8.0, color=_DOC_MUTED)

        _d_section(doc, "一、精准拓客核心研判与买方四维图表", "全库漏斗转化、货代通道剥离与 P0/P1 直客切入策略")
        for c in (m.get("executive_highlights") or [])[:4]:
            _d_callout(doc, f"【{c.get('tag', '研判')}】{c.get('title', '')}", str(c.get("body", "")), tone=str(c.get("tone") or "navy"))
        for idx, (cid, ctitle, _s, _w) in enumerate(svgs, start=1):
            if png_map.get(cid):
                _d_figure(doc, f"图 {idx}：{ctitle}", png_map[cid])

        _d_section(doc, "二、优先直拓 B2B 终端采购商 Top 20 短名单", "已剥离国际货代/3PL 通道方；完整直客与货代分列名录见同目录 Excel CRM 台账")
        _d_table(
            doc,
            ["分层/分", "采购商名称", "身份类型", "订单/披露额", "最近交易", "触达", "核心共现HS与切入建议"],
            [
                [f"{b['crm_tier']}\n({b['crm_score']}分)", b["buyer_name"], b["entity_type"], f"{b['trade_count']}单 / {b['order_amount_compact']}", b["latest_date"], b["contact_label"], f"{b['hs6_display']}｜{b['outreach_pitch']}"]
                for b in crm_direct[:20]
            ],
            [2.0, 3.4, 2.2, 2.3, 1.9, 1.5, 3.7],
            status_cols={0, 5},
        )

        _d_section(doc, "三、高频共现 6 位 HS 编码（交叉报价指南）", "识别德国/欧洲终端采购商高频配套采购品类，支撑组合报价")
        _d_table(
            doc,
            ["6位HS编码", "品类参考说明", "覆盖终端直客", "覆盖全部样本", "全样本占比"],
            [[h["hs6"], h["desc"], f"{h['direct_buyers']}家", f"{h['all_buyers']}家", h["share_pct"]] for h in hs6_dist[:10]],
            [2.5, 5.5, 3.0, 3.0, 3.0],
            highlight_cols={2, 4},
        )

        _append_docx_appendices(doc, caliber_formal=m.get("caliber_formal") or _extract_caliber(payload), glossary=_SCENARIO_GLOSSARY["targeted_buyers"])

    elif mode == "overseas_buyers":
        _build_overseas_buyers_docx_body(doc, sec0, payload, meta, svgs, png_map, gen_date)

    else:  # enterprise
        _build_enterprise_docx_body(doc, sec0, payload, meta, svgs, png_map, gen_date)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


# --------------------------------------------------------------------------- #
# 4. IM Markdown Brief Renderer (`compare` & `targeted_buyers`)
# --------------------------------------------------------------------------- #

def render_scenario_brief_markdown(payload: Mapping[str, Any]) -> str:
    mode = resolve_scenario_mode(payload)
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    gen_date = str(ds.get("generated_at") or "")[:10] or "-"

    if mode == "compare":
        m = core.get("peer_compare") or {}
        sname = str(m.get("subject_name") or "多企出海对标")
        cf = m.get("caliber_formal") or {}
        hyg = m.get("data_hygiene") or {}
        peers = list(m.get("peers") or [])
        overlaps = list(m.get("overlapping_markets") or [])
        exclusives = list(m.get("exclusive_markets") or [])
        dual = payload.get("risk_dual_track") or m.get("risk_dual_track") or {}

        lines: List[str] = [
            f"# 出海格局对标速报 · {sname}",
            "",
            "## 一、核心出海研判",
            "",
        ]
        for c in (m.get("executive_highlights") or [])[:4]:
            lines.append(f"- **【{c.get('tag', '-')}】{c.get('title', '-')}**：{highlight_conclusion_markdown(c.get('body', '-'))}")
        lines.extend([
            "",
            "## 二、口径与边界",
            "",
            f"- **数据范围**：{sanitize_scope_copy(cf.get('data_scope', '-'))}",
            f"- **参考依据**：{sanitize_scope_copy(cf.get('reference_basis', '-'))}",
            f"- **需要注意的点**：{sanitize_scope_copy(cf.get('attention_text', '-'))}",
            "",
            "## 三、多企出海核心指标对照",
            "",
            "| 对标企业 | 出口跨度 | 累计出口额 | 近完整年同比 | 有效目的国 | Top1 / CR3 / HHI(推算) | 近3月招聘 | 合规记录(当前/历史) |",
            "| --- | --- | ---: | --- | ---: | --- | ---: | --- |",
        ])
        for p in peers:
            lines.append(
                f"| **{p['short_name']}** | `{p['export_years']} 年` | `{p['export_total_usd_display']}` | {p['yoy_label']} | `{p['valid_country_count']} 国` | `{p['top1_country']}({p['top1_share_pct']:.1f}%)` / CR3 `{p['cr3_pct']:.1f}%` / HHI `{p['hhi_usd']:.0f}` | `{p['recruit_3m']:,} 岗` | `{p['current_compliance_alerts']} / {p['historical_compliance_records']}` |"
            )
        lines.extend(["", f"## 四、重合出口市场（共 {len(overlaps)} 国）与独占前沿（共 {len(exclusives)} 国）", ""])
        for o in overlaps[:10]:
            lines.append(f"- **重合市场**：`{o['country']}`（{o['leader']} 领先，合计 `{o['combined_usd_display']}`）｜{o['breakdown_display']}")
        lines.append("")
        for p in peers:
            ex_p = [e for e in exclusives if e["owner"] == p["short_name"]]
            top_ex = "、".join(f"{e['country']}({e['amount_display']})" for e in ex_p[:6]) or "无"
            lines.append(f"- **[{p['short_name']} 独占 {len(ex_p)} 国]**：代表市场 {top_ex}")
        lines.extend([
            "",
            "## 五、近期与历史合规记录摘要（当前存续/近12月 vs 历史已结）",
            "",
            f"- **综合研判**：{dual.get('verdict', '当前清洁')}（切分窗口：`{dual.get('cutoff_date', '-')}`）",
        ])
        for p in peers:
            lines.append(f"- **{p['short_name']}**：核查 `{p['probed_entities']}` 家关联主体，当前/近12月风险 `{p['current_compliance_alerts']}` 项，历史已结/已移出 `{p['historical_compliance_records']}` 项（{p['compliance_verdict']}）。")
        lines.extend([
            "",
            "## 六、数据问题发现以及处理方式",
            "",
            f"- **核查总览**：{highlight_conclusion_markdown(hyg.get('summary_text', '-'))}",
        ])
        for fa in (hyg.get("findings_and_actions") or []):
            lines.append(f"- **{fa.get('问题类型', '-')}**：{fa.get('发现情况', '-')} → 处理方式：{fa.get('处理方式', '-')}")
        lines.extend(["", "## 七、指标口径与专业术语注释", ""])
        for t, d in _SCENARIO_GLOSSARY["compare"]:
            lines.append(f"- **{t}**：{d}")
        lines.extend(["", "---", f"注：完整交互式对标看板、离线矢量图表、可编辑 Word 专报与多页 Excel 台账请查看同目录 `.html`、`.pdf`、`.docx` 与 `.xlsx` 文件（生成时间：{gen_date}）。"])
        return sanitize_scope_copy("\n".join(lines).rstrip() + "\n")

    # targeted_buyers
    m = core.get("targeted_buyers") or {}
    sname = str(m.get("subject_name") or "海外精准采购商")
    cf = m.get("caliber_formal") or {}
    hyg = m.get("data_hygiene") or {}
    kpis = m.get("kpis") or {}
    crm_direct = list(m.get("crm_direct") or [])
    hs6_dist = list(m.get("hs6_dist") or [])
    email_coverage = kpis.get("email_rate_universe_pct")
    coverage_hint = f"（覆盖约 `{email_coverage:.1f}%`）" if email_coverage is not None else ""

    lines = [
        f"# 海外采购商精准拓客速报 · {sname}",
        "",
        "## 一、精准拓客核心研判",
        "",
    ]
    for c in (m.get("executive_highlights") or [])[:4]:
        lines.append(f"- **【{c.get('tag', '-')}】{c.get('title', '-')}**：{highlight_conclusion_markdown(c.get('body', '-'))}")
    lines.extend([
        "",
        "## 二、口径与边界",
        "",
        f"- **数据范围**：{sanitize_scope_copy(cf.get('data_scope', '-'))}",
        f"- **参考依据**：{sanitize_scope_copy(cf.get('reference_basis', '-'))}",
        f"- **需要注意的点**：{sanitize_scope_copy(cf.get('attention_text', '-'))}",
        "",
        "## 三、拓客漏斗与核心量化指标",
        "",
        f"- **全库买方总量**：`{_buyer_universe_display(kpis)}` → **留有邮箱池**：`{int(kpis.get('filtered_total') or 0):,} 家`{coverage_hint}",
        f"- **本次多页入库**：`{kpis.get('sample_count', 0)} 家` → 筛选 **终端直客** `{kpis.get('direct_count', 0)} 家`（剥离国际货代/3PL `{kpis.get('logistics_3pl_count', 0)} 家`）",
        f"- **CRM 分层结构**：`P0 优先直拓 {kpis.get('p0_count', 0)} 家` ｜ `P1 重点跟进 {kpis.get('p1_count', 0)} 家` ｜ `P2 培育跟进 {kpis.get('p2_count', 0)} 家`",
        f"- **近12个月活跃**：`{kpis.get('active_12m_count', 0)} 家（{kpis.get('active_12m_pct', 0):.1f}%）` ｜ **留有电话和邮箱**：`{kpis.get('both_contact_count', 0)} 家` ｜ **直客披露采购额**：`{kpis.get('total_usd_direct_display', '-')}`",
        "",
        "## 四、P0 / P1 优先直拓终端采购商代表（Top 10）",
        "",
        "| 分层(分) | 采购商名称 | 身份类型 | 历史订单 / 披露额 | 最近交易 | 触达 | 共现HS |",
        "| --- | --- | --- | --- | --- | --- | --- |",
    ])
    for b in crm_direct[:10]:
        lines.append(
            f"| **{b['crm_tier']}** (`{b['crm_score']}`) | `{b['buyer_name']}` | {b['entity_type']} | `{b['trade_count']} 单` / `{b['order_amount_compact']}` | `{b['latest_date']}` | {b['contact_label']} | `{b['hs6_display']}` |"
        )
    lines.extend(["", "## 五、高频共现 6 位 HS 编码（组合报价线索）", ""])
    for h in hs6_dist[:8]:
        lines.append(f"- **`{h['hs6']}`（{h['desc']}）**：覆盖终端直客 `{h['direct_buyers']} 家` / 全样本 `{h['all_buyers']} 家`（占比 `{h['share_pct']}`）")
    lines.extend([
        "",
        "## 六、数据问题发现以及处理方式",
        "",
        f"- **核查总览**：{highlight_conclusion_markdown(hyg.get('summary_text', '-'))}",
    ])
    for fa in (hyg.get("findings_and_actions") or []):
        lines.append(f"- **{fa.get('问题类型', '-')}**：{fa.get('发现情况', '-')} → 处理方式：{fa.get('处理方式', '-')}")
    lines.extend(["", "## 七、指标口径与专业术语注释", ""])
    for t, d in _SCENARIO_GLOSSARY["targeted_buyers"]:
        lines.append(f"- **{t}**：{d}")
    lines.extend(["", "---", f"注：完整可筛选 CRM 看板、离线矢量图表、可编辑 Word 专报与 5 表 Excel CRM 台账请查看同目录 `.html`、`.pdf`、`.docx` 与 `.xlsx` 文件（生成时间：{gen_date}）。"])
    return sanitize_scope_copy("\n".join(lines).rstrip() + "\n")
