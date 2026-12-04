#!/usr/bin/env python3
"""Offline interactive Customs Foreign Trade, HS Structure & Overseas Compliance Board HTML generator."""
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


def render_customs_board_html(payload: Mapping[str, Any]) -> str:
    """Render standalone offline Customs Export/Import, L3 Forensics & Optional L4 Compliance Board HTML."""
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    ds_enabled = ds.get("enabled_modules") or {}
    forensics = core.get("customs_forensics") if isinstance(core.get("customs_forensics"), Mapping) else {}
    hygiene = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}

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

    model = core.get("customs_trade") or build_customs_trade_model(
        payload, dry_run=bool(ds.get("dry_run"))
    )
    fkpis = forensics.get("summary_kpis") if isinstance(forensics.get("summary_kpis"), Mapping) else {}
    vendor_path = pathlib.Path(__file__).resolve().parents[1] / "assets" / "vendor" / "echarts.min.js"
    vendor_js = vendor_path.read_text(encoding="utf-8") if vendor_path.exists() else ""

    charts: List[str] = []
    et = list(model.get("export_trends") or [])
    if et:
        charts.append(
            _chart_block(
                "出口年度趋势（美元；注：不含缺年插值）",
                "line",
                {
                    "type": "line",
                    "area": True,
                    "x": [f"{r['year']}{'(YTD)' if r.get('is_ytd') else ''}" for r in et],
                    "series": [{"name": "出口金额(美元)", "data": [r["amount_usd"] for r in et]}],
                },
            )
        )
    regs = list(model.get("regions") or [])
    if regs:
        top_r = regs[:10][::-1]
        charts.append(
            _chart_block(
                "出口订单目的国样本 TOP10（订单数）",
                "bar",
                {"type": "bar", "orient": "h", "names": [r["country"][:16] for r in top_r], "values": [r["orders"] for r in top_r]},
            )
        )
    hs = list(model.get("hs_specific") or [])
    if hs:
        top_h = hs[:10][::-1]
        charts.append(
            _chart_block(
                "具体 HS 编码订单分布（不含未分类桶）",
                "bar",
                {"type": "bar", "orient": "h", "names": [h["hs_code"][:18] for h in top_h], "values": [h["orders"] for h in top_h]},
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
        kpi_cards.append(
            f'<div class="kpi"><div class="kl">L4 外贸合规穿透</div>'
            f'<div class="kv">{_esc(fkpis.get("probed_entities", 0))} 家</div>'
            f'<div class="kh">处罚/异常提示 {_esc(fkpis.get("compliance_alerts", 0))} 家</div></div>'
        )
    kpi_html = "".join(kpi_cards)

    disc_html = (
        '<div class="notice">'
        + "".join(f'<div>• {_esc(d)}</div>' for d in model.get("disclosures") or [])
        + "</div>"
    )
    hygiene_html = (
        f'<div class="hygiene-bar"><strong>MCP 首步数据质检：</strong>{_esc(hygiene.get("summary_text"))}</div>'
        if hygiene.get("summary_text") else ""
    )

    # L3 Forensics panels
    l3_panels: List[str] = []
    dep_rows = list(forensics.get("dependency_analysis") or [])
    if dep_rows:
        tr = "".join(
            f'<tr><td><strong>{_esc(x["dimension"])}</strong></td><td>{_esc(x["metric_value"])}</td>'
            f'<td><span class="badge">{_esc(x["risk_level"])}</span></td><td>{_esc(x["note"])}</td></tr>'
            for x in dep_rows
        )
        l3_panels.append(
            '<div class="card"><div class="panel-title">L3 市场/HS 品类 CR3 依赖度与贸易结构取证</div>'
            '<table><thead><tr><th>取证维度</th><th>指标推算</th><th>结构评级</th><th>口径说明</th></tr></thead>'
            f'<tbody>{tr}</tbody></table></div>'
        )
    inf_rows = list(forensics.get("inflection_points") or [])
    if inf_rows:
        tr = "".join(
            f'<tr><td><strong>{_esc(x["period"])}</strong></td><td>{_esc(x["change_text"])}</td><td>{_esc(x["note"])}</td></tr>'
            for x in inf_rows
        )
        l3_panels.append(
            '<div class="card"><div class="panel-title">L3 相邻完整年度趋势拐点（排除 YTD 与缺年插值）</div>'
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
        l3_panels.append(
            '<div class="card"><div class="panel-title">L3 海外采购商国别与复购聚类</div>'
            '<table><thead><tr><th>国别</th><th>买方数</th><th>多次复购买方</th><th>说明</th></tr></thead>'
            f'<tbody>{tr}</tbody></table></div>'
        )

    # L4 Cross-MCP Compliance & Trading Subsidiaries (STRICTLY hidden when deep_probe_enabled=False)
    l4_panel = ""
    if deep_probe_enabled and forensics:
        e_probes = list(forensics.get("entity_probes") or [])
        if e_probes:
            ep_tr = "".join(
                f'<tr><td><strong>{_esc(x.get("name"))}</strong></td><td>{_esc(x.get("role"))} ({_esc(x.get("ratio"))})</td>'
                f'<td>{_esc(x.get("risk_score"))} / {_esc(x.get("risk_level"))}</td>'
                f'<td>{_esc(x.get("penalty_count", 0))}</td><td>{_esc(x.get("anomaly_count", 0))}</td>'
                f'<td>{_esc(x.get("compliance_flags"))}</td></tr>'
                for x in e_probes
            )
            l4_panel = (
                f'<div class="card"><div class="panel-title">L4 外贸主体与贸易子公司合规穿透（已探测 {len(e_probes)} 家）</div>'
                '<table><thead><tr><th>穿透主体</th><th>股权角色</th><th>风险评分/等级</th><th>行政处罚</th><th>经营异常</th><th>合规提示</th></tr></thead>'
                f'<tbody>{ep_tr}</tbody></table></div>'
            )
        else:
            l4_panel = (
                '<div class="card"><div class="panel-title">L4 外贸主体与贸易子公司合规穿透</div>'
                f'<p style="font-size:12.5px;color:var(--muted);margin:0;">已跨工商/风险 MCP 穿透 {_esc(fkpis.get("probed_entities", 0))} 家主体，暂未检出行政处罚或经营异常。</p></div>'
            )

    reg_rows = "".join(
        f'<tr><td><strong>{_esc(r["country"])}</strong></td><td>{_esc(r["orders_display"])}</td>'
        f'<td>{_esc(r["amount_display"])}</td><td>{_esc(r["weight_display"])}</td></tr>'
        for r in regs
    ) or '<tr><td colspan="4" style="color:#64748b;">当前未返回目的国分布样本。</td></tr>'

    # Extended Overseas Buyers card STRICTLY hidden when extended_enabled=False (--basic-only)
    buyer_card_html = ""
    if extended_enabled:
        buyer_rows = "".join(
            f'<tr><td><strong>{_esc(b["buyer_name"])}</strong></td><td>{_esc(b["country"])}</td>'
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
.filter-bar input{{padding:6px 10px;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--ink);font-size:13px;min-width:260px;margin-bottom:10px;}}
table{{width:100%;border-collapse:collapse;font-size:13px;}}th{{background:var(--navy);color:#fff;text-align:left;padding:8px 10px;}}td{{padding:8px 10px;border-bottom:1px solid var(--border);vertical-align:top;}}
@media print{{.actions,.filter-bar{{display:none !important;}}}}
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
  {"".join(l3_panels)}
  {l4_panel}
  <div class="card">
    <div class="panel-title">海外合规认证资质矩阵</div>
    <div class="badge-wrap">{cert_badges}</div>
  </div>
  <div class="card">
    <div class="panel-title">出口目的国分布明细</div>
    <div class="filter-bar"><input id="regFilter" type="search" placeholder="筛选国家或地区..." oninput="filterTable('regFilter','regBody')"></div>
    <table><thead><tr><th>国家/地区</th><th>订单数</th><th>金额(美元)</th><th>净重(千克)</th></tr></thead><tbody id="regBody">{reg_rows}</tbody></table>
  </div>
  {buyer_card_html}
</div>
<script>{vendor_js}</script>
<script>
function filterTable(inputId, bodyId){{
  var q=(document.getElementById(inputId).value||'').trim().toLowerCase();
  document.querySelectorAll('#'+bodyId+' tr').forEach(function(tr){{
    tr.style.display=(!q||tr.textContent.toLowerCase().indexOf(q)>=0)?'':'none';
  }});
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
