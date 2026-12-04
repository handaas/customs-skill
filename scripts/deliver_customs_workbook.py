#!/usr/bin/env python3
"""Generate 5-Sheet Customs Foreign Trade, HS Mix & Overseas Buyer Workbook (.xlsx) for customs-skill."""
from __future__ import annotations

import math
import pathlib
import unicodedata
from typing import Any, Mapping, Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from customs_trade_model import build_customs_trade_model


_NAVY_FILL = PatternFill("solid", fgColor="FF0B3768")
_WHITE_FILL = PatternFill("solid", fgColor="FFFFFFFF")
_ZEBRA_FILL = PatternFill("solid", fgColor="FFF8FBFF")

_HEADER_FONT = Font(name="PingFang SC", size=10, bold=True, color="FFFFFFFF")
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


def _banner(ws, max_col: int, title: str, subtitle: str) -> int:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(1, 1, title).font = _TITLE_FONT
    ws.cell(2, 1, subtitle).font = _MUTED_FONT
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 24
    return 4


def _table(ws, start_row: int, headers: Sequence[str], rows: Sequence[Sequence[Any]], widths: Sequence[float], *, wrap_cols: set[int] | None = None, center_cols: set[int] | None = None, empty_msg: str = "当前未返回该维度明细记录。") -> int:
    wrap_cols = wrap_cols or set()
    center_cols = center_cols or set()
    ws.row_dimensions[start_row].height = 26
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
        c = ws.cell(start_row, idx, h)
        c.fill = _NAVY_FILL
        c.font = _HEADER_FONT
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
            cell = ws.cell(cur, c_i, val if val not in (None, "") else "-")
            cell.fill = _ZEBRA_FILL if zebra else _WHITE_FILL
            cell.font = _BOLD_FONT if c_i == 1 else _BODY_FONT
            horiz = "center" if c_i in center_cols else ("right" if isinstance(val, (int, float)) else "left")
            cell.alignment = Alignment(horizontal=horiz, vertical="top" if c_i in wrap_cols else "center", wrap_text=(c_i in wrap_cols))
            cell.border = _BORDER
            if c_i in wrap_cols:
                max_ln = max(max_ln, _lines(str(cell.value), widths[c_i - 1]))
        ws.row_dimensions[cur].height = max(22, min(110, max_ln * 15 + 8))
        cur += 1
    return cur + 1


def build_customs_workbook(payload: Mapping[str, Any], output_path: str | pathlib.Path) -> pathlib.Path:
    """Write Customs Export/Import, HS Mix, L3 Forensics & Optional L4 Compliance Workbook (.xlsx)."""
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
    wb = openpyxl.Workbook()

    # Sheet 1: 外贸趋势总览
    ws1 = wb.active
    ws1.title = "外贸趋势总览"
    sub1 = f"生成时间：{model['generated_at']} | 金额单位：美元（仅已返回年度，不等同海关全量）"
    if hygiene.get("summary_text"):
        sub1 += f" | 首步质检：{hygiene['summary_text']}"
    r = _banner(ws1, 3, f"{model['subject_name']} · 外贸进出口与海外合规总览", sub1)
    ws1.cell(r, 1, "一、外贸关键指标").font = _SEC_FONT
    kpi_rows = []
    for k in model["kpis"]:
        lbl, val, hint = k["label"], k["value"], k["hint"]
        if not extended_enabled and "海外买家" in lbl:
            lbl = "纳入出口目的国"
            val = f"{len(model['regions'])} 国"
            hint = "当前响应出口目的国样本数"
        kpi_rows.append([lbl, val, hint])
    if forensics:
        kpi_rows.append([
            "L3 市场/HS CR3 依赖度",
            f"市场 {fkpis.get('market_cr3_text', '-')} ｜ HS {fkpis.get('hs_cr3_text', '-')}",
            "已剥离“其他/未分类”桶并排除 YTD 同比失真",
        ])
    if deep_probe_enabled and forensics:
        kpi_rows.append([
            "L4 外贸主体与贸易子公司合规穿透",
            f"已穿透 {fkpis.get('probed_entities', 0)} 家（风险提示 {fkpis.get('compliance_alerts', 0)} 家）",
            "详见 L4 外贸合规与关联主体穿透 Sheet",
        ])
    r = _table(ws1, r + 1, ["指标名称", "当前值", "口径提示"], kpi_rows, [28, 28, 52], wrap_cols={2, 3})

    if forensics.get("dependency_analysis"):
        ws1.cell(r, 1, "二、L3 市场/品类依赖度与贸易结构取证").font = _SEC_FONT
        dep_rows = [[x["dimension"], x["metric_value"], f"[{x['risk_level']}] {x['note']}"] for x in (forensics.get("dependency_analysis") or [])]
        r = _table(ws1, r + 1, ["取证维度", "结构指标", "风险研判与口径"], dep_rows, [26, 42, 46], wrap_cols={2, 3})

    if forensics.get("inflection_points"):
        ws1.cell(r, 1, "三、L3 相邻完整年度拐点识别（排除 YTD 与缺年）").font = _SEC_FONT
        inf_rows = [[x["period"], x["change_text"], x["note"]] for x in (forensics.get("inflection_points") or [])]
        r = _table(ws1, r + 1, ["周期/拐点", "变化事实", "口径说明"], inf_rows, [24, 42, 46], wrap_cols={2, 3})

    ws1.cell(r, 1, "边界披露与研判要点").font = _SEC_FONT
    disc_rows = [["边界提示", d, "严格保留缺年与 YTD 口径"] for d in model["disclosures"]]
    ins_rows = [[i.get("feature", "-"), i.get("evidence", "-"), i.get("interpretation", "-")] for i in model["insights"]]
    _table(ws1, r + 1, ["维度", "证据事实", "风控/外贸解读"], disc_rows + ins_rows, [22, 46, 48], wrap_cols={2, 3})
    ws1.freeze_panes = "A6"

    # Sheet 2: 出口与进口年度对比 (or 出口年度序列趋势 when --basic-only)
    ws2 = wb.create_sheet("出口与进口年度对比" if extended_enabled else "出口年度序列趋势")
    if extended_enabled:
        r2 = _banner(ws2, 6, f"{model['subject_name']} · 出口与进口年度序列对比", "缺年保留空白不插值；当前年度标注 YTD 未完整年度")
        _table(
            ws2,
            r2,
            ["年份", "年度口径说明", "出口金额(美元)", "出口订单数", "进口金额(美元)", "进口订单数"],
            [[y["year"], y["note"], y["export_usd"], y["export_orders"], y["import_usd"], y["import_orders"]] for y in model["yearly_trade"]],
            [12, 22, 20, 16, 20, 16],
            center_cols={1, 2},
            empty_msg="当前未返回出口或进口年度趋势记录。",
        )
    else:
        r2 = _banner(ws2, 4, f"{model['subject_name']} · 出口年度序列趋势", "缺年保留空白不插值；当前年度标注 YTD 未完整年度")
        _table(
            ws2,
            r2,
            ["年份", "年度口径说明", "出口金额(美元)", "出口订单数"],
            [[y["year"], y["note"], y["export_usd"], y["export_orders"]] for y in model["yearly_trade"]],
            [14, 24, 22, 18],
            center_cols={1, 2},
            empty_msg="当前未返回出口年度趋势记录。",
        )
    ws2.freeze_panes = "A5"

    # Sheet 3: HS编码与品类结构
    ws3 = wb.create_sheet("HS编码与品类结构")
    r3 = _banner(ws3, 4, f"{model['subject_name']} · HS 编码结构（可识别编码 vs 未分类桶）", "将具体 HS 编码与“其他/未分类”桶分开列示，避免误作单一品类")
    ws3.cell(r3, 1, "已识别具体 HS 商品编码").font = _SEC_FONT
    r3 = _table(
        ws3,
        r3 + 1,
        ["HS 商品编码", "订单数量(数值)", "订单数量展示", "分类属性"],
        [[h["hs_code"], h["orders"], h["orders_display"], "具体HS编码"] for h in model["hs_specific"]],
        [24, 16, 16, 24],
        empty_msg="未识别到具体 HS 商品编码（请检查是否存在仅“其他/未分类”记录）。",
    )
    ws3.cell(r3, 1, "未分类 / 其他类别桶").font = _SEC_FONT
    _table(
        ws3,
        r3 + 1,
        ["分类标记", "订单数量(数值)", "订单数量展示", "处理原则"],
        [[h["hs_code"], h["orders"], h["orders_display"], "分类缺口：禁止用于品类竞争力结论"] for h in model["hs_unclassified"]],
        [24, 16, 16, 42],
        empty_msg="无未分类/其他桶记录。",
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: 目的国分布与海外采购商 (omit overseas buyer subtable cleanly when --basic-only)
    ws4 = wb.create_sheet("目的国与海外采购商" if extended_enabled else "出口目的国分布")
    r4_sub = (
        f"地区样本 {len(model['regions'])} 个 | 海外采购商扩展线索 {len(model['overseas_buyers'])} 条"
        if extended_enabled
        else f"当前响应出口目的国样本 {len(model['regions'])} 个"
    )
    r4 = _banner(ws4, 6, f"{model['subject_name']} · {'出口目的国分布与海外采购商线索' if extended_enabled else '出口目的国样本分布'}", r4_sub)
    ws4.cell(r4, 1, "出口订单目的国样本分布").font = _SEC_FONT
    r4 = _table(
        ws4,
        r4 + 1,
        ["国家/地区", "订单数", "订单数值", "金额(美元)", "金额数值", "净重(千克)"],
        [[g["country"], g["orders_display"], g["orders"], g["amount_display"], g["amount_usd"], g["weight_display"]] for g in model["regions"]],
        [22, 14, 12, 18, 18, 16],
        empty_msg="当前未返回出口订单地区分布记录。",
    )
    if extended_enabled:
        if forensics.get("buyer_clustering"):
            ws4.cell(r4, 1, "L3 海外采购商区域复购聚类").font = _SEC_FONT
            r4 = _table(
                ws4,
                r4 + 1,
                ["采购商国别", "买方数量", "多次复购买方", "说明", "", ""],
                [[x["country"], x["buyer_count"], x["repeat_buyers"], x["note"], "", ""] for x in (forensics.get("buyer_clustering") or [])],
                [22, 14, 14, 42, 10, 10],
                wrap_cols={4},
            )
        ws4.cell(r4, 1, "海外采购商线索（基于主营/热门 HS 编码扩展检索）").font = _SEC_FONT
        _table(
            ws4,
            r4 + 1,
            ["采购商名称", "所在国别", "匹配产品", "HS 编码", "交易次数", "最近交易日期"],
            [[b["buyer_name"], b["country"], b["product"], b["hs_code"], b["trade_count"], b["latest_date"]] for b in model["overseas_buyers"]],
            [34, 16, 30, 14, 14, 16],
            wrap_cols={1, 3},
            empty_msg="当前检索批次暂未匹配到海外买家记录。",
        )
    ws4.freeze_panes = "A5"

    # Sheet 5: 海外认证与外贸团队
    ws5 = wb.create_sheet("海外认证与外贸团队")
    r5 = _banner(ws5, 4, f"{model['subject_name']} · 海外认证与外贸招聘画像", f"海外认证 {len(model['certs'])} 项 | 外贸团队字段 {len(model['recruitment_kv'])} 项")
    ws5.cell(r5, 1, "海外合规认证清单").font = _SEC_FONT
    r5 = _table(
        ws5,
        r5 + 1,
        ["认证类别", "认证领域", "证书编号", "认证产品名称"],
        [[c["cert_type"], c["domain"], c["cert_id"], c["product"]] for c in model["certs"]],
        [18, 22, 28, 36],
        wrap_cols={3, 4},
        center_cols={1},
        empty_msg="当前未返回海外产品认证记录。",
    )
    ws5.cell(r5, 1, "外贸招聘团队画像（职能线索，不等同独立电商证实）").font = _SEC_FONT
    _table(
        ws5,
        r5 + 1,
        ["画像维度", "字段值"],
        [[kv["label"], kv["value"]] for kv in model["recruitment_kv"]],
        [24, 72],
        wrap_cols={2},
        empty_msg="当前未返回外贸招聘画像数据。",
    )
    ws5.freeze_panes = "A5"

    # Sheet 6: L4 Compliance & Trading Subsidiaries (STRICTLY omitted when deep_probe_enabled=False)
    if deep_probe_enabled and forensics:
        ws6 = wb.create_sheet("外贸合规与关联主体穿透(L4)")
        r6 = _banner(
            ws6, 7,
            f"{model['subject_name']} · 外贸主体及进出口关联子公司合规穿透（L4）",
            "跨工商对外投资与企业风险（评分/行政处罚/经营异常）MCP 穿透，核验贸易实体合规状态。",
        )
        e_probes = list(forensics.get("entity_probes") or [])
        if e_probes:
            ep_rows = [
                [
                    x.get("name"), x.get("role"), x.get("ratio"),
                    f"{x.get('risk_score', '-')} / {x.get('risk_level', '-')}",
                    x.get("penalty_count", 0), x.get("anomaly_count", 0),
                    x.get("compliance_flags"),
                ]
                for x in e_probes
            ]
            _table(
                ws6, r6,
                ["穿透主体", "角色定位", "持股比例", "风险评分/等级", "行政处罚", "经营异常", "外贸合规排查提示"],
                ep_rows,
                [30, 18, 12, 16, 12, 12, 38],
                wrap_cols={1, 7},
                center_cols={2, 3, 4, 5, 6},
            )
        else:
            ws6.cell(r6, 1, f"已执行 L4 跨工商/风险 MCP 穿透（探测 {fkpis.get('probed_entities', 0)} 家主体），暂未检出行政处罚或经营异常记录。").font = _MUTED_FONT
        ws6.freeze_panes = "A5"

    out = pathlib.Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
