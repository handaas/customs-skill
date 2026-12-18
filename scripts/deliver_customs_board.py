#!/usr/bin/env python3
"""Offline interactive Customs Foreign Trade, Overseas Buyer Discovery & Subsidiary Trade Board HTML generator."""
from __future__ import annotations

import html
import json
import pathlib
from typing import Any, Dict, List, Mapping

from customs_trade_model import build_customs_trade_model
from static_charts import embed_static_charts


def _esc(val: Any) -> str:
    return html.escape("" if val is None else str(val), quote=True)


def _chart_block(title: str, chart_type: str, spec: Dict[str, Any]) -> str:
    spec_json = html.escape(json.dumps(spec, ensure_ascii=False), quote=True)
    return (
        '<div class="chart-card">'
        f'<div class="panel-title">{_esc(title)}</div>'
        f'<div class="chart-canvas" data-chart="{_esc(chart_type)}" data-spec="{spec_json}"></div>'
        '</div>'
    )


def _render_overseas_buyers_board_html(payload: Mapping[str, Any], model: Mapping[str, Any]) -> str:
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    hygiene = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}
    forensics = core.get("customs_forensics") if isinstance(core.get("customs_forensics"), Mapping) else {}
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""

    buyers = list(model.get("overseas_buyers") or [])
    country_dist = list(model.get("buyer_country_dist") or [])
    scale_tiers = list(model.get("buyer_scale_tiers") or [])
    contact_sum = dict(model.get("contact_summary") or {})
    hs_dist = list(model.get("buyer_hs_dist") or [])

    charts: List[str] = []
    if country_dist:
        top_c = country_dist[:10][::-1]
        charts.append(
            _chart_block(
                "海外采购商目的国分布 TOP10（家数）",
                "bar",
                {"type": "bar", "orient": "h", "names": [c["country"][:16] for c in top_c], "values": [int(c["buyer_count"]) for c in top_c]},
            )
        )
    if scale_tiers:
        charts.append(
            _chart_block(
                "海外采购商历史采购频次分层（按订单数）",
                "bar",
                {"type": "bar", "orient": "v", "names": [t["tier"] for t in scale_tiers], "values": [int(t["count"]) for t in scale_tiers]},
            )
        )
    c_breakdown = [x for x in (contact_sum.get("breakdown") or []) if int(x.get("count") or 0) > 0]
    if c_breakdown:
        charts.append(
            _chart_block(
                "有联系方式联系方式构成（电话/邮箱覆盖）",
                "pie",
                {"type": "pie", "donut": True, "data": [{"name": x["label"], "value": int(x["count"])} for x in c_breakdown]},
            )
        )
    if hs_dist:
        top_h = hs_dist[:10][::-1]
        charts.append(
            _chart_block(
                "高频共现 HS 编码 TOP10（覆盖买方数）",
                "bar",
                {"type": "bar", "orient": "h", "names": [h["hs_code"] for h in top_h], "values": [int(h["buyer_count"]) for h in top_h]},
            )
        )
    if not charts:
        charts.append(
            _chart_block(
                "海外采购商检索命中状态",
                "gauge",
                {"type": "gauge", "value": 0, "max": 100, "level": "当前检索条件暂无命中记录"},
            )
        )
    charts_html = f'<div class="chart-grid">{"".join(charts)}</div>'

    kpi_html = "".join(
        f'<div class="kpi"><div class="kl">{_esc(k["label"])}</div>'
        f'<div class="kv">{_esc(k["value"])}</div>'
        f'<div class="kh">{_esc(k["hint"])}</div></div>'
        for k in model.get("kpis") or []
    )
    disc_html = (
        '<div class="notice">'
        + "".join(f'<div>• {_esc(d)}</div>' for d in model.get("disclosures") or [])
        + "</div>"
    )
    hygiene_html = (
        f'<div class="hygiene-bar"><strong>首步数据核查：</strong>{_esc(hygiene.get("summary_text"))}</div>'
        if hygiene.get("summary_text") else ""
    )

    dep_rows = list(forensics.get("dependency_analysis") or [])
    dep_panel = ""
    if dep_rows:
        tr = "".join(
            f'<tr><td><strong>{_esc(x["dimension"])}</strong></td><td>{_esc(x["metric_value"])}</td>'
            f'<td><span class="badge">{_esc(x["risk_level"])}</span></td><td>{_esc(x["note"])}</td></tr>'
            for x in dep_rows
        )
        dep_panel = (
            '<div class="card"><div class="panel-title">海外采购商结构与开发优先级研判</div>'
            '<table><thead><tr><th>分析维度</th><th>量化指标</th><th>评估结论</th><th>口径说明</th></tr></thead>'
            f'<tbody>{tr}</tbody></table></div>'
        )

    country_tr = "".join(
        f'<tr><td><strong>{_esc(c["country"])}</strong></td><td>{c["buyer_count"]}</td><td>{_esc(c["share_pct"])}</td>'
        f'<td>{c["freq20_count"]}</td><td>{c["contact_count"]}</td><td>{c["orders_sum"]}</td><td>{_esc(c["amount_display"])}</td></tr>'
        for c in country_dist
    ) or '<tr><td colspan="7" style="color:#64748b;">当前未汇总到目的国分布数据。</td></tr>'

    countries_opt = '<option value="">全部目的国</option>' + "".join(
        f'<option value="{_esc(c["country"])}">{_esc(c["country"])} ({c["buyer_count"]})</option>'
        for c in country_dist
    )
    buyer_limit = 25
    buyer_tr_parts: List[str] = []
    for idx, b in enumerate(buyers):
        ec = ' class="row-extra"' if idx >= buyer_limit else ""
        buyer_tr_parts.append(
            f'<tr{ec} data-country="{_esc(b["country"])}" data-contact="{_esc(b["contact_label"])}">'
            f'<td><strong>{_esc(b["buyer_name"])}</strong></td>'
            f'<td>{_esc(b["country_display"])}</td>'
            f'<td>{_esc(b["ports_display"])}</td>'
            f'<td>{_esc(b["trade_count"])}</td>'
            f'<td>{_esc(b["order_amount_display"])}</td>'
            f'<td><span class="badge">{_esc(b["contact_label"])}</span></td>'
            f'<td>{_esc(b["latest_date"])}</td>'
            f'<td><code>{_esc(b["hs_code"])}</code><div style="font-size:11.5px;color:var(--muted);margin-top:3px;">{_esc(b["product"])}</div></td></tr>'
        )
    buyer_tr = "".join(buyer_tr_parts) or '<tr><td colspan="8" style="color:#64748b;">当前检索条件下暂未匹配到海外采购商记录。</td></tr>'
    buyer_fold_btn = (
        f'<button class="btn-mini" type="button" data-open="0" data-total="{len(buyers)}" data-limit="{buyer_limit}" '
        f'onclick="toggleFold(\'buyerBody\',this,\'buyerCnt\')">展开全部 {len(buyers)} 家</button>'
        if len(buyers) > buyer_limit else ""
    )

    buyers_json = json.dumps({"subject": model.get("subject_name"), "rows": buyers}, ensure_ascii=False).replace("</", "<\\/")

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(model.get('subject_name'))} · 海外采购商开发看板</title>
<style>
:root{{--bg:#f4f7fb;--card:#fff;--ink:#0f172a;--muted:#475569;--navy:#0b3768;--accent:#0284c7;--border:#dbe3ef;--amber-bg:#fef3c7;--amber-fg:#92400e;--badge:#e8f1fa;--badge-fg:#0b3768;}}
body.theme-dark{{--bg:#0b1220;--card:#111a2e;--ink:#e2e8f0;--muted:#94a3b8;--navy:#1e3a5f;--accent:#38bdf8;--border:#24324d;--amber-bg:#3b2d12;--amber-fg:#fcd34d;--badge:#1b2c48;--badge-fg:#93c5fd;}}
*{{box-sizing:border-box;}}body{{margin:0;background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;line-height:1.55;}}
.topbar{{background:var(--navy);color:#fff;padding:18px 28px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;}}
.topbar h1{{margin:0;font-size:20px;}}.topbar .sub{{font-size:12px;opacity:.85;margin-top:4px;}}
.actions{{display:flex;gap:8px;flex-wrap:wrap;}}.btn{{border:1px solid rgba(255,255,255,.3);background:rgba(255,255,255,.12);color:#fff;padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;}}
.wrap{{max-width:1280px;margin:0 auto;padding:20px;display:flex;flex-direction:column;gap:16px;}}
.notice{{background:var(--amber-bg);color:var(--amber-fg);border-left:4px solid #d97706;padding:10px 14px;border-radius:8px;font-size:12.5px;}}
.hygiene-bar{{background:var(--card);border:1px solid var(--border);border-left:4px solid var(--accent);padding:10px 14px;border-radius:8px;font-size:12.5px;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px;}}
.kpi{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px;}}
.kl{{font-size:12px;color:var(--muted);}}.kv{{font-size:22px;font-weight:700;color:var(--navy);margin:4px 0;}}body.theme-dark .kv{{color:var(--accent);}}.kh{{font-size:11.5px;color:var(--muted);}}
.chart-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:16px;}}
.chart-card,.card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:15px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:10px;border-bottom:2px solid var(--border);padding-bottom:6px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-canvas{{width:100%;height:280px;}}
.badge{{display:inline-block;padding:3px 9px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:11.5px;}}
.btn-mini{{border:1px solid var(--border);background:var(--bg);color:var(--ink);padding:4px 10px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn-mini:hover{{background:var(--navy);color:#fff;border-color:var(--navy);}}
.row-extra{{display:none;}}tr.row-extra[data-expanded="1"],tr.row-extra[data-open="1"]{{display:table-row;}}
.filter-bar{{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px;align-items:center;}}
.filter-bar input,.filter-bar select{{padding:6px 10px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:13px;}}
table{{width:100%;border-collapse:collapse;font-size:12.5px;}}th{{background:var(--navy);color:#fff;text-align:left;padding:8px 10px;}}td{{padding:8px 10px;border-bottom:1px solid var(--border);vertical-align:top;}}
@media print{{.actions,.filter-bar,.btn-mini{{display:none !important;}}}}
</style>
</head>
<body>
<div class="topbar">
  <div>
    <h1>{_esc(model.get('subject_name'))} · 海外采购商开发看板</h1>
    <div class="sub">生成时间：{_esc(model.get('generated_at'))} ｜ 入库名录：{len(buyers)} 家 ｜ 离线自包含</div>
  </div>
  <div class="actions">
    <button class="btn" onclick="document.body.classList.toggle('theme-dark')">深浅切换</button>
    <button class="btn" id="btnBuyerCsv" type="button">导出采购商 CSV</button>
    <button class="btn" onclick="window.print()">打印/导出 PDF</button>
  </div>
</div>
<div class="wrap">
  {disc_html}
  {hygiene_html}
  <div class="kpi-grid">{kpi_html}</div>
  {charts_html}
  {dep_panel}
  <div class="card">
    <div class="panel-title">目的国与海外采购商分布汇总</div>
    <div style="overflow-x:auto;">
      <table><thead><tr><th>国家/地区</th><th>买方家数</th><th>样本占比</th><th>高频稳定(≥20单)</th><th>含联系方式</th><th>样本订单合计</th><th>披露采购额合计</th></tr></thead><tbody>{country_tr}</tbody></table>
    </div>
  </div>
  <div class="card">
    <div class="panel-title" style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
      <span>海外采购商开发名录（显示 <span id="buyerCnt">{min(len(buyers), buyer_limit)}</span> / 共 {len(buyers)} 家）</span>
      {buyer_fold_btn}
    </div>
    <div class="filter-bar">
      <input id="buyerQ" type="search" placeholder="筛选采购商名称 / 港口 / HS编码 / 商品..." oninput="filterBuyers()">
      <select id="buyerCountrySel" onchange="filterBuyers()">{countries_opt}</select>
      <select id="buyerContactSel" onchange="filterBuyers()">
        <option value="">全部联系方式状态</option>
        <option value="电话+邮箱">电话+邮箱</option>
        <option value="有电话">有电话</option>
        <option value="有邮箱">有邮箱</option>
        <option value="待补采">待补采</option>
      </select>
    </div>
    <div style="overflow-x:auto;">
      <table>
        <thead><tr><th>采购商名称</th><th>国家/地区</th><th>主要目的港</th><th>历史订单数</th><th>披露采购额</th><th>联系方式</th><th>最近交易</th><th>HS编码与近期采购商品</th></tr></thead>
        <tbody id="buyerBody">{buyer_tr}</tbody>
      </table>
    </div>
  </div>
</div>
<script>{vendor_js}</script>
<script>
const BUYER_DATA = {buyers_json};
function toggleFold(bodyId,btn,cntId){{
  var tb=document.getElementById(bodyId);if(!tb)return;
  var open=btn.getAttribute('data-open')!=='1';
  btn.setAttribute('data-open',open?'1':'0');
  tb.querySelectorAll('tr.row-extra').forEach(function(tr){{
    tr.setAttribute('data-expanded',open?'1':'0');
    tr.style.display=open?'table-row':'none';
  }});
  btn.textContent=open?('收起至前 '+btn.getAttribute('data-limit')+' 家'):('展开全部 '+btn.getAttribute('data-total')+' 家');
  var vis=0;tb.querySelectorAll('tr').forEach(function(tr){{if(window.getComputedStyle(tr).display !== 'none')vis++;}});
  var el=document.getElementById(cntId);if(el)el.textContent=vis;
}}
function filterBuyers(){{
  var q=(document.getElementById('buyerQ').value||'').trim().toLowerCase();
  var ct=document.getElementById('buyerCountrySel').value||'';
  var cc=document.getElementById('buyerContactSel').value||'';
  var filtering=!!(q||ct||cc);
  var vis=0;
  document.querySelectorAll('#buyerBody tr[data-country]').forEach(function(tr){{
    var ok=(!q||tr.textContent.toLowerCase().indexOf(q)>=0)&&(!ct||tr.getAttribute('data-country')===ct)&&(!cc||tr.getAttribute('data-contact')===cc);
    var foldOk=filtering||tr.getAttribute('data-expanded')==='1'||!tr.classList.contains('row-extra');
    var show=ok&&foldOk;
    tr.style.display=show?'table-row':'none';
    if(show)vis++;
  }});
  var el=document.getElementById('buyerCnt');if(el)el.textContent=vis;
}}
document.getElementById('btnBuyerCsv').onclick=function(){{
  var head=['采购商名称','所在国家/地区','主要目的港','历史订单数','披露采购额(美元)','联系方式','最近交易日期','关联HS编码','近期采购商品'];
  var lines=[head.join(',')].concat((BUYER_DATA.rows||[]).map(function(b){{
    return [b.buyer_name,b.country_display,b.ports_display,b.trade_count,b.order_amount_display,b.contact_label,b.latest_date,b.hs_code,b.product]
      .map(function(v){{return '"'+String(v==null?'':v).replace(/"/g,'""')+'"';}}).join(',');
  }}));
  var blob=new Blob(['\\uFEFF'+lines.join('\\n')],{{type:'text/csv;charset=utf-8;'}});
  var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=(BUYER_DATA.subject||'海外采购商')+'_开发名录.csv';a.click();
}};
(function(){{
  if(typeof echarts==='undefined'||typeof handaasChartOption!=='function')return;
  document.querySelectorAll('.chart-frame').forEach(function(frame){{
    var c=frame.querySelector('.chart-canvas');if(!c)return;
    try{{
      var spec=JSON.parse(c.getAttribute('data-spec')||'null');
      var opt=handaasChartOption(spec);if(!opt)return;
      c.style.display='block';
      var chart=echarts.init(c);chart.setOption(opt);
      frame.setAttribute('data-chart-state','interactive');
      var st=frame.querySelector('.chart-static');if(st)st.style.display='none';
    }}catch(e){{}}
  }});
}})();
</script>
</body>
</html>"""
    if 'class="chart-canvas"' in html_doc:
        return embed_static_charts(html_doc, vendor_path)
    return html_doc


def render_customs_board_html(payload: Mapping[str, Any]) -> str:
    """Render standalone offline Customs Board HTML (supports Enterprise & Overseas Buyer Discovery modes)."""
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    ds_enabled = ds.get("enabled_modules") or {}
    forensics = core.get("customs_forensics") if isinstance(core.get("customs_forensics"), Mapping) else {}
    hygiene = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}

    model = core.get("customs_trade") or build_customs_trade_model(
        payload, dry_run=bool(ds.get("dry_run"))
    )
    if model.get("mode") == "overseas_buyers":
        return _render_overseas_buyers_board_html(payload, model)

    extended_enabled = bool(
        forensics.get("extended_enabled")
        if "extended_enabled" in forensics
        else ds_enabled.get("extended_enabled", True)
    )
    deep_probe_enabled = bool(
        forensics.get("deep_probe_enabled")
        if "deep_probe_enabled" in forensics
        else ds_enabled.get("deep_probe_enabled", bool(forensics.get("entity_probes")))
    )

    fkpis = forensics.get("summary_kpis") if isinstance(forensics.get("summary_kpis"), Mapping) else {}
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""

    charts: List[str] = []
    et = list(model.get("export_trends") or [])
    it = list(model.get("import_trends") or [])
    if et:
        charts.append(
            _chart_block(
                "母公司本级出口年度趋势（百万美元；不含缺年插值）",
                "line",
                {
                    "type": "line",
                    "area": True,
                    "unit": "M",
                    "x": [f"{r['year']}{'(YTD)' if r.get('is_ytd') else ''}" for r in et],
                    "series": [{"name": "出口额(百万美元)", "data": [round(float(r["amount_usd"]) / 1e6, 2) for r in et]}],
                },
            )
        )
    if extended_enabled and it and any(float(r.get("import_amount_usd") or 0) > 0 for r in it):
        charts.append(
            _chart_block(
                "母公司本级进口年度趋势（万美元；双向供应链核查）",
                "bar",
                {
                    "type": "bar",
                    "orient": "v",
                    "unit": "万$",
                    "names": [str(r["year"]) for r in it],
                    "values": [round(float(r.get("import_amount_usd") or 0) / 1e4, 2) for r in it],
                },
            )
        )
    regs = list(model.get("regions") or [])
    valid_regs_chart = [r for r in regs if not str(r.get("country") or "").startswith("未披露目的国") and str(r.get("country") or "-") != "-"]
    if valid_regs_chart:
        use_usd_r = any(float(r.get("amount_usd") or 0) > 0 for r in valid_regs_chart)
        top_r = sorted(valid_regs_chart, key=lambda r: -(float(r.get("amount_usd") or 0) if use_usd_r else int(r.get("orders") or 0)))[:12][::-1]
        if use_usd_r:
            charts.append(
                _chart_block(
                    f"母公司本级全量出口目的国 TOP{len(top_r)}（百万美元，共 {len(valid_regs_chart)} 国）",
                    "bar",
                    {"type": "bar", "orient": "h", "unit": "M", "names": [r["country"][:16] for r in top_r], "values": [round(float(r["amount_usd"]) / 1e6, 2) for r in top_r]},
                )
            )
        else:
            charts.append(
                _chart_block(
                    f"母公司本级出口目的国 TOP{len(top_r)}（订单数，共 {len(valid_regs_chart)} 国）",
                    "bar",
                    {"type": "bar", "orient": "h", "names": [r["country"][:16] for r in top_r], "values": [r["orders"] for r in top_r]},
                )
            )
    hs = list(model.get("hs_specific") or [])
    if hs:
        top_h = hs[:10][::-1]
        charts.append(
            _chart_block(
                "具体 HS 编码订单分布（不含未分类记录）",
                "bar",
                {"type": "bar", "orient": "h", "names": [h["hs_code"][:18] for h in top_h], "values": [h["orders"] for h in top_h]},
            )
        )
    sub_trade = model.get("subsidiary_trade") if isinstance(model.get("subsidiary_trade"), Mapping) else {}
    sub_checked = list(sub_trade.get("subsidiaries_checked") or [])
    active_sub_chart = [s for s in sub_checked if int(s.get("export_orders_sum") or 0) > 0]
    if active_sub_chart:
        charts.append(
            _chart_block(
                "核心外贸子公司分列出口订单对比（独立主体，不盲目加总）",
                "bar",
                {
                    "type": "bar",
                    "orient": "h",
                    "names": [str(s["name"])[:18] for s in active_sub_chart[::-1]],
                    "values": [int(s.get("export_orders_sum") or 0) for s in active_sub_chart[::-1]],
                },
            )
        )
    if not charts:
        qr = ds.get("quality_report") or {}
        cov = int(qr.get("coverage_pct") or 0)
        pop, tot = qr.get("populated_sections", 0), qr.get("total_sections", 0)
        charts.append(
            _chart_block(
                "海关维度证据覆盖度（稀疏样本不外推外贸总额）",
                "gauge",
                {"type": "gauge", "value": cov, "max": 100, "level": f"覆盖 {cov}%（{pop}/{tot} 节）"},
            )
        )
    charts_html = f'<div class="chart-grid">{"".join(charts)}</div>'

    kpi_cards: List[str] = []
    for k in model.get("kpis") or []:
        lbl, val, hint = k["label"], k["value"], k["hint"]
        if not extended_enabled and "海外买家" in lbl:
            lbl = "纳入出口目的国"
            val = f"{len(regs)} 国"
            hint = "当前响应出口目的国样本"
        kpi_cards.append(
            f'<div class="kpi"><div class="kl">{_esc(lbl)}</div>'
            f'<div class="kv">{_esc(val)}</div>'
            f'<div class="kh">{_esc(hint)}</div></div>'
        )
    if deep_probe_enabled and forensics:
        cur_a = int(fkpis.get("current_compliance_alerts") or 0)
        hist_r = int(fkpis.get("historical_compliance_records") or 0)
        kpi_cards.append(
            f'<div class="kpi"><div class="kl">外贸主体合规时效核查</div>'
            f'<div class="kv">{_esc(fkpis.get("probed_entities", 0))} 家</div>'
            f'<div class="kh">当前/近12月 {cur_a} 项 ｜ 历史已结 {hist_r} 项</div></div>'
        )
    kpi_html = "".join(kpi_cards)

    disc_html = (
        '<div class="notice">'
        + "".join(f'<div>• {_esc(d)}</div>' for d in model.get("disclosures") or [])
        + "</div>"
    )
    hygiene_html = (
        f'<div class="hygiene-bar"><strong>首步数据核查：</strong>{_esc(hygiene.get("summary_text"))}</div>'
        if hygiene.get("summary_text") else ""
    )

    # Trade structure & forensics panels
    struct_panels: List[str] = []
    dep_rows = list(forensics.get("dependency_analysis") or [])
    if dep_rows:
        tr = "".join(
            f'<tr><td><strong>{_esc(x["dimension"])}</strong></td><td>{_esc(x["metric_value"])}</td>'
            f'<td><span class="badge">{_esc(x["risk_level"])}</span></td><td>{_esc(x["note"])}</td></tr>'
            for x in dep_rows
        )
        struct_panels.append(
            '<div class="card"><div class="panel-title">市场与 HS 品类集中度及贸易结构核查</div>'
            '<table><thead><tr><th>分析维度</th><th>指标推算</th><th>结构评级</th><th>口径说明</th></tr></thead>'
            f'<tbody>{tr}</tbody></table></div>'
        )
    inf_rows = list(forensics.get("inflection_points") or [])
    if inf_rows:
        tr = "".join(
            f'<tr><td><strong>{_esc(x["period"])}</strong></td><td>{_esc(x["change_text"])}</td><td>{_esc(x["note"])}</td></tr>'
            for x in inf_rows
        )
        struct_panels.append(
            '<div class="card"><div class="panel-title">相邻完整年度趋势拐点（排除 YTD 与缺年插值）</div>'
            '<table><thead><tr><th>周期/拐点</th><th>变动事实</th><th>口径说明</th></tr></thead>'
            f'<tbody>{tr}</tbody></table></div>'
        )
    if extended_enabled and forensics.get("buyer_clustering"):
        bc_rows = list(forensics.get("buyer_clustering") or [])
        tr = "".join(
            f'<tr><td><strong>{_esc(x["country"])}</strong></td><td>{_esc(x["buyer_count"])}</td>'
            f'<td>{_esc(x["repeat_buyers"])}</td><td>{_esc(x["note"])}</td></tr>'
            for x in bc_rows
        )
        struct_panels.append(
            '<div class="card"><div class="panel-title">海外采购商国别与复购聚类</div>'
            '<table><thead><tr><th>国别</th><th>买方数</th><th>多次复购买方</th><th>说明</th></tr></thead>'
            f'<tbody>{tr}</tbody></table></div>'
        )

    # Scenario B: Group-Parent vs Core Trading Subsidiaries Separated Panel
    sub_panel = ""
    if sub_checked:
        parent_usd = sum(float(r.get("amount_usd") or 0) for r in et)
        parent_orders = sum(int(r.get("orders") or 0) for r in et)
        parent_usd_disp = f"${parent_usd / 1e6:.2f}M" if parent_usd >= 1e6 else (f"${parent_usd:,.0f}" if parent_usd > 0 else "-")
        parent_top_c = "、".join(r["country"] for r in regs[:3] if r.get("country") not in (None, "", "-")) or "-"
        comp_rows = [
            f'<tr><td><strong>母公司本级（{_esc(model.get("subject_name"))}）</strong></td><td><span class="badge">母公司本级</span></td>'
            f'<td>本级</td><td>{len(et)} 年</td><td>{_esc(parent_usd_disp)}</td><td>{parent_orders}</td><td>{len(regs)} 国</td><td>{_esc(parent_top_c)}</td></tr>'
        ]
        for s in sub_checked:
            comp_rows.append(
                f'<tr><td><strong>{_esc(s["name"])}</strong></td><td><span class="badge">核心外贸子公司补充明细</span></td>'
                f'<td>{_esc(s.get("ratio", "-"))}</td><td>{s.get("export_years", 0)} 年</td>'
                f'<td>{_esc(s.get("export_usd_display", "-"))}</td><td>{s.get("export_orders_sum", 0)}</td>'
                f'<td>{s.get("region_count", 0)} 国</td><td>{_esc(s.get("top_countries", "-"))}</td></tr>'
            )
        sub_reg_rows = list(sub_trade.get("subsidiary_order_regions") or [])
        sub_reg_html = ""
        if sub_reg_rows:
            sr_tr = "".join(
                f'<tr><td><strong>{_esc(r.get("所属主体"))}</strong></td><td>{_esc(r.get("国家/地区"))}</td>'
                f'<td>{_esc(r.get("订单数"))}</td><td>{_esc(r.get("金额(美元)"))}</td><td>{_esc(r.get("净重(千克)"))}</td></tr>'
                for r in sub_reg_rows[:30]
            )
            sub_reg_html = (
                '<div class="panel-title" style="margin-top:14px;">核心外贸子公司补充明细 · 出口目的国分布（按所属主体分列）</div>'
                '<table><thead><tr><th>所属主体</th><th>国家/地区</th><th>订单数</th><th>金额(美元)</th><th>净重(千克)</th></tr></thead>'
                f'<tbody>{sr_tr}</tbody></table>'
            )
        sub_panel = (
            '<div class="card">'
            '<div class="panel-title">集团母公司与核心外贸子公司贸易分列核查（不作未去重直接加总）</div>'
            f'<div class="notice" style="margin-bottom:10px;">{_esc(sub_trade.get("triggered_reason") or "核心外贸子公司补充核查")}；母公司本级与核心外贸子公司报关记录严格分列展示，避免关联内部转口或代报关重复计数。</div>'
            '<table><thead><tr><th>所属主体</th><th>主体层级</th><th>持股比例</th><th>出口年度</th><th>已获取出口额</th><th>订单数</th><th>目的国数</th><th>主要目的国</th></tr></thead>'
            f'<tbody>{"".join(comp_rows)}</tbody></table>'
            f'{sub_reg_html}</div>'
        )

    # Compliance & Trading Subsidiaries panel (Current vs Historical dual-track)
    compliance_panel = ""
    if deep_probe_enabled and forensics:
        e_probes = list(forensics.get("entity_probes") or [])
        if e_probes:
            ep_tr = "".join(
                f'<tr><td><strong>{_esc(x.get("name"))}</strong></td><td>{_esc(x.get("role"))} ({_esc(x.get("ratio"))})</td>'
                f'<td><span class="badge">{_esc(x.get("compliance_tier") or x.get("risk_level") or "当前及历史清洁")}</span></td>'
                f'<td>{_esc(x.get("current_alert_count", 0))}（罚{_esc(x.get("current_penalty_count", 0))}/异{_esc(x.get("current_anomaly_count", 0))}）</td>'
                f'<td>{_esc(x.get("historical_record_count", 0))}（罚{_esc(x.get("historical_penalty_count", 0))}/异{_esc(x.get("historical_anomaly_count", 0))}）</td>'
                f'<td>{_esc(x.get("compliance_flags"))}</td></tr>'
                for x in e_probes
            )
            compliance_panel = (
                f'<div class="card"><div class="panel-title">外贸主体与贸易子公司合规时效核查（已核查 {len(e_probes)} 家 · 当前/近12月 vs 历史已结）</div>'
                '<table><thead><tr><th>核查主体</th><th>股权角色</th><th>时效分层评级</th><th>当前/近12月风险</th><th>历史已结记录</th><th>核查明细提示</th></tr></thead>'
                f'<tbody>{ep_tr}</tbody></table></div>'
            )
        else:
            compliance_panel = (
                '<div class="card"><div class="panel-title">外贸主体与贸易子公司合规时效核查</div>'
                f'<p style="font-size:12.5px;color:var(--muted);margin:0;">已核查工商与合规记录 {_esc(fkpis.get("probed_entities", 0))} 家主体，当前及历史均未检出行政处罚或经营异常。</p></div>'
            )

    reg_limit = 20
    reg_tr_parts: List[str] = []
    for idx, r in enumerate(regs):
        ec = ' class="row-extra"' if idx >= reg_limit else ""
        reg_tr_parts.append(
            f'<tr{ec}><td><span class="badge">母公司本级</span></td><td><strong>{_esc(r["country"])}</strong></td><td>{_esc(r["orders_display"])}</td>'
            f'<td>{_esc(r["amount_display"])}</td><td>{_esc(r["weight_display"])}</td></tr>'
        )
    reg_rows = "".join(reg_tr_parts) or '<tr><td colspan="5" style="color:#64748b;">当前母公司本级未返回目的国分布样本。</td></tr>'
    reg_fold_btn = (
        f'<button class="btn-mini" type="button" data-open="0" data-total="{len(regs)}" data-limit="{reg_limit}" '
        f'onclick="toggleRegFold(\'regBody\',this,\'regCnt\')">展开全部 {len(regs)} 条</button>'
        if len(regs) > reg_limit else ""
    )

    buyer_card_html = ""
    if extended_enabled:
        buyer_rows = "".join(
            f'<tr><td><strong>{_esc(b["buyer_name"])}</strong></td><td>{_esc(b["country_display"])}</td>'
            f'<td>{_esc(b["product"])}</td><td><code>{_esc(b["hs_code"])}</code></td><td>{_esc(b["latest_date"])}</td></tr>'
            for b in model.get("overseas_buyers") or []
        ) or '<tr><td colspan="5" style="color:#64748b;">当前检索批次暂未匹配到海外采购商记录。</td></tr>'
        buyer_card_html = (
            '<div class="card">'
            '<div class="panel-title">海外采购商线索（基于主营 HS 编码扩展）</div>'
            '<table><thead><tr><th>采购商名称</th><th>国家/地区</th><th>采购产品</th><th>HS 编码</th><th>最近交易日期</th></tr></thead>'
            f'<tbody>{buyer_rows}</tbody></table></div>'
        )

    cert_badges = "".join(
        f'<span class="badge">{_esc(c["cert_type"])} · {_esc(c["domain"])}（{_esc(c["product"])}）</span>'
        for c in model.get("certs") or []
    ) or '<span style="color:#64748b;font-size:13px;">当前未返回海外产品认证证书记录。</span>'

    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{_esc(model.get('subject_name'))} · 海关外贸走势与合规看板</title>
<style>
:root{{--bg:#f4f7fb;--card:#fff;--ink:#0f172a;--muted:#475569;--navy:#0b3768;--accent:#0284c7;--border:#dbe3ef;--amber-bg:#fef3c7;--amber-fg:#92400e;--badge:#e8f1fa;--badge-fg:#0b3768;}}
body.theme-dark{{--bg:#0b1220;--card:#111a2e;--ink:#e2e8f0;--muted:#94a3b8;--navy:#1e3a5f;--accent:#38bdf8;--border:#24324d;--amber-bg:#3b2d12;--amber-fg:#fcd34d;--badge:#1b2c48;--badge-fg:#93c5fd;}}
*{{box-sizing:border-box;}}body{{margin:0;background:var(--bg);color:var(--ink);font-family:-apple-system,BlinkMacSystemFont,'PingFang SC','Microsoft YaHei',sans-serif;line-height:1.55;}}
.topbar{{background:var(--navy);color:#fff;padding:18px 28px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;}}
.topbar h1{{margin:0;font-size:20px;}}.topbar .sub{{font-size:12px;opacity:.85;margin-top:4px;}}
.actions{{display:flex;gap:8px;}}.btn{{border:1px solid rgba(255,255,255,.3);background:rgba(255,255,255,.12);color:#fff;padding:6px 12px;border-radius:6px;cursor:pointer;font-size:12px;}}
.wrap{{max-width:1280px;margin:0 auto;padding:20px;display:flex;flex-direction:column;gap:16px;}}
.notice{{background:var(--amber-bg);color:var(--amber-fg);border-left:4px solid #d97706;padding:10px 14px;border-radius:8px;font-size:12.5px;}}
.hygiene-bar{{background:var(--card);border:1px solid var(--border);border-left:4px solid var(--accent);padding:10px 14px;border-radius:8px;font-size:12.5px;}}
.kpi-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:12px;}}
.kpi{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:14px;}}
.kl{{font-size:12px;color:var(--muted);}}.kv{{font-size:22px;font-weight:700;color:var(--navy);margin:4px 0;}}body.theme-dark .kv{{color:var(--accent);}}.kh{{font-size:11.5px;color:var(--muted);}}
.chart-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:16px;}}
.chart-card,.card{{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:15px;}}
.panel-title{{font-weight:700;color:var(--navy);font-size:14px;margin-bottom:10px;border-bottom:2px solid var(--border);padding-bottom:6px;}}
body.theme-dark .panel-title{{color:var(--accent);}}
.chart-canvas{{width:100%;height:280px;}}
.badge-wrap{{display:flex;flex-wrap:wrap;gap:8px;}}
.badge{{display:inline-block;padding:4px 10px;border-radius:999px;background:var(--badge);color:var(--badge-fg);font-size:12px;}}
.btn-mini{{border:1px solid var(--border);background:var(--bg);color:var(--ink);padding:4px 10px;border-radius:6px;cursor:pointer;font-size:12px;font-weight:600;}}
.btn-mini:hover{{background:var(--navy);color:#fff;border-color:var(--navy);}}
.row-extra{{display:none;}}tr.row-extra[data-expanded="1"],tr.row-extra[data-open="1"]{{display:table-row;}}
.filter-bar input{{padding:6px 10px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:13px;min-width:260px;margin-bottom:10px;}}
table{{width:100%;border-collapse:collapse;font-size:13px;}}th{{background:var(--navy);color:#fff;text-align:left;padding:8px 10px;}}td{{padding:8px 10px;border-bottom:1px solid var(--border);vertical-align:top;}}
@media print{{.actions,.filter-bar,.btn-mini{{display:none !important;}}}}
</style>
</head>
<body>
<div class="topbar">
  <div>
    <h1>{_esc(model.get('subject_name'))} · 海关外贸走势与海外合规看板</h1>
    <div class="sub">生成时间：{_esc(model.get('generated_at'))} | 美元口径与 HS 编码分类缺口已标注 | 离线自包含</div>
  </div>
  <div class="actions">
    <button class="btn" onclick="document.body.classList.toggle('theme-dark')">深浅切换</button>
    <button class="btn" onclick="window.print()">打印/导出 PDF</button>
  </div>
</div>
<div class="wrap">
  {disc_html}
  {hygiene_html}
  <div class="kpi-grid">{kpi_html}</div>
  {charts_html}
  {"".join(struct_panels)}
  {sub_panel}
  {compliance_panel}
  <div class="card">
    <div class="panel-title">海外合规认证资质矩阵</div>
    <div class="badge-wrap">{cert_badges}</div>
  </div>
  <div class="card">
    <div class="panel-title" style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
      <span>出口目的国分布明细（母公司本级 · 显示 <span id="regCnt">{min(len(regs), reg_limit)}</span> / 共 {len(regs)} 条）</span>
      {reg_fold_btn}
    </div>
    <div class="filter-bar"><input id="regFilter" type="search" placeholder="筛选国家或地区..." oninput="filterTable('regFilter','regBody','regCnt')"></div>
    <table><thead><tr><th>所属主体</th><th>国家/地区</th><th>订单数</th><th>金额(美元)</th><th>净重(千克)</th></tr></thead><tbody id="regBody">{reg_rows}</tbody></table>
  </div>
  {buyer_card_html}
</div>
<script>{vendor_js}</script>
<script>
function toggleRegFold(bodyId,btn,cntId){{
  var tb=document.getElementById(bodyId);if(!tb)return;
  var open=btn.getAttribute('data-open')!=='1';
  btn.setAttribute('data-open',open?'1':'0');
  tb.querySelectorAll('tr.row-extra').forEach(function(tr){{
    tr.setAttribute('data-expanded',open?'1':'0');
    tr.style.display=open?'table-row':'none';
  }});
  btn.textContent=open?('收起至前 '+btn.getAttribute('data-limit')+' 条'):('展开全部 '+btn.getAttribute('data-total')+' 条');
  var vis=0;tb.querySelectorAll('tr').forEach(function(tr){{if(window.getComputedStyle(tr).display !== 'none')vis++;}});
  var el=document.getElementById(cntId);if(el)el.textContent=vis;
}}
function filterTable(inputId, bodyId, cntId){{
  var q=(document.getElementById(inputId).value||'').trim().toLowerCase();
  var vis=0;
  document.querySelectorAll('#'+bodyId+' tr').forEach(function(tr){{
    var ok=!q||tr.textContent.toLowerCase().indexOf(q)>=0;
    var foldOk=!!q||tr.getAttribute('data-expanded')==='1'||!tr.classList.contains('row-extra');
    var show=ok&&foldOk;
    tr.style.display=show?'table-row':'none';
    if(show)vis++;
  }});
  if(cntId){{var el=document.getElementById(cntId);if(el)el.textContent=vis;}}
}}
(function(){{
  if(typeof echarts==='undefined'||typeof handaasChartOption!=='function')return;
  document.querySelectorAll('.chart-frame').forEach(function(frame){{
    var c=frame.querySelector('.chart-canvas');
    if(!c)return;
    try{{
      var spec=JSON.parse(c.getAttribute('data-spec')||'null');
      var opt=handaasChartOption(spec);
      if(!opt)return;
      c.style.display='block';
      var chart=echarts.init(c);
      chart.setOption(opt);
      frame.setAttribute('data-chart-state','interactive');
      var st=frame.querySelector('.chart-static');if(st)st.style.display='none';
    }}catch(e){{}}
  }});
}})();
</script>
</body>
</html>"""
    if 'class="chart-canvas"' in html_doc:
        return embed_static_charts(html_doc, vendor_path)
    return html_doc


def write_customs_board_html(payload: Mapping[str, Any], output_path: str | pathlib.Path) -> pathlib.Path:
    out = pathlib.Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(render_customs_board_html(payload), encoding="utf-8")
    return out
