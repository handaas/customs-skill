#!/usr/bin/env python3
"""Generate Customs Foreign Trade, Overseas Buyer Discovery & Subsidiary Trade Workbook (.xlsx) for customs-skill."""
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


def _build_overseas_buyers_workbook(payload: Mapping[str, Any], model: Mapping[str, Any], output_path: pathlib.Path) -> pathlib.Path:
    ds = payload.get("data_source") or {}
    hygiene = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}
    buyers = list(model.get("overseas_buyers") or [])
    country_dist = list(model.get("buyer_country_dist") or [])
    scale_tiers = list(model.get("buyer_scale_tiers") or [])
    contact_sum = dict(model.get("contact_summary") or {})
    hs_dist = list(model.get("buyer_hs_dist") or [])

    wb = openpyxl.Workbook()

    # Sheet 1: 海外采购商开发总览
    ws1 = wb.active
    ws1.title = "海外采购商开发总览"
    sub1 = f"生成时间：{model['generated_at']} | 金额单位：美元（仅汇总样本已披露金额）"
    if hygiene.get("summary_text"):
        sub1 += f" | 首步核查：{hygiene['summary_text']}"
    r = _banner(ws1, 3, f"{model['subject_name']} · 海外采购商开发总览", sub1)
    ws1.cell(r, 1, "一、开发检索核心指标").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["指标名称", "当前值", "口径说明"],
        [[k["label"], k["value"], k["hint"]] for k in (model.get("kpis") or [])],
        [28, 28, 56],
        wrap_cols={2, 3},
    )
    if scale_tiers:
        ws1.cell(r, 1, "二、海外买方采购频次分层").font = _SEC_FONT
        r = _table(
            ws1, r + 1,
            ["采购频次分层", "买方家数", "样本占比"],
            [[t["tier"], t["count"], t["share_pct"]] for t in scale_tiers],
            [28, 18, 22],
            center_cols={2, 3},
        )
    if contact_sum:
        ws1.cell(r, 1, "三、联系方式可触达覆盖概况").font = _SEC_FONT
        c_rows = [[x["label"], x["count"], f"{x['count'] / max(1, len(buyers)) * 100:.1f}%"] for x in (contact_sum.get("breakdown") or [])]
        r = _table(ws1, r + 1, ["联系方式类型", "买方家数", "样本占比"], c_rows, [28, 18, 22], center_cols={2, 3})
    ws1.cell(r, 1, "四、口径边界与开发研判要点").font = _SEC_FONT
    disc_rows = [["口径边界", d, "严格保留样本覆盖边界"] for d in (model.get("disclosures") or [])]
    ins_rows = [[i.get("feature", "-"), i.get("evidence", "-"), i.get("interpretation", "-")] for i in (model.get("insights") or [])]
    _table(ws1, r + 1, ["维度", "客观事实依据", "外贸开发建议"], disc_rows + ins_rows, [24, 48, 48], wrap_cols={2, 3})
    ws1.freeze_panes = "A6"

    # Sheet 2: 海外采购商开发名录
    ws2 = wb.create_sheet("海外采购商开发名录")
    r2 = _banner(ws2, 11, f"{model['subject_name']} · 海外采购商开发名录", f"共入库 {len(buyers)} 家买方，按历史订单频次与采购额降序排列")
    b_rows = [
        [
            idx + 1,
            b["buyer_name"],
            b["country_display"],
            b["ports_display"],
            b["order_count"] if b["order_count"] > 0 else "-",
            b["order_amount_usd"] if b["order_amount_usd"] > 0 else "-",
            b["rank_display"],
            "有" if b["has_phone"] else "-",
            "有" if b["has_email"] else "-",
            b["latest_date"],
            f"HS: {b['hs_code']} | {b['product']}",
        ]
        for idx, b in enumerate(buyers)
    ]
    _table(
        ws2, r2,
        ["序号", "采购商名称", "所在国家/地区", "主要目的港", "历史订单数", "披露采购额(美元)", "活跃排位", "联系电话", "联系邮箱", "最近交易日期", "关联HS与采购商品"],
        b_rows,
        [8, 34, 16, 24, 13, 18, 12, 10, 10, 14, 46],
        wrap_cols={2, 4, 11},
        center_cols={1, 7, 8, 9, 10},
        empty_msg="当前检索条件下未匹配到海外采购商记录。",
    )
    ws2.freeze_panes = "A5"

    # Sheet 3: 目的国与海外采购商
    ws3 = wb.create_sheet("目的国与海外采购商")
    r3 = _banner(ws3, 7, f"{model['subject_name']} · 目的国与海外采购商分布统计", f"共覆盖 {len(country_dist)} 个目的国/地区（多目的国买方按主目的国归类确保占比不重叠）")
    _table(
        ws3, r3,
        ["国家/地区", "采购商家数", "样本占比", "高频稳定买方(≥20单)", "含联系方式买方", "样本订单合计", "样本披露采购额(美元)"],
        [
            [c["country"], c["buyer_count"], c["share_pct"], c["freq20_count"], c["contact_count"], c["orders_sum"], c["amount_usd"] if c["amount_usd"] > 0 else "-"]
            for c in country_dist
        ],
        [20, 14, 14, 18, 16, 16, 20],
        center_cols={2, 3, 4, 5},
        empty_msg="当前未汇总到目的国分布数据。",
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: 关联HS编码分布
    ws4 = wb.create_sheet("关联HS编码分布")
    r4 = _banner(ws4, 3, f"{model['subject_name']} · 采购商共现 HS 编码 TOP12", "统计目标采购商历史提单中共现频率最高的 6 位 HS 编码前缀")
    _table(
        ws4, r4,
        ["HS 编码前缀", "覆盖采购商家数", "覆盖买方占比"],
        [[h["hs_code"], h["buyer_count"], h["share_pct"]] for h in hs_dist],
        [22, 18, 18],
        center_cols={1, 2, 3},
        empty_msg="当前样本未披露关联 HS 编码。",
    )
    ws4.freeze_panes = "A5"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def build_customs_workbook(payload: Mapping[str, Any], output_path: str | pathlib.Path) -> pathlib.Path:
    """Write Customs Export/Import, Overseas Buyer Prospecting & Subsidiary Trade Workbook (.xlsx)."""
    out = pathlib.Path(output_path)
    core = payload.get("core_analysis") or {}
    ds = payload.get("data_source") or {}
    ds_enabled = ds.get("enabled_modules") or {}
    forensics = core.get("customs_forensics") if isinstance(core.get("customs_forensics"), Mapping) else {}
    hygiene = ds.get("data_hygiene") if isinstance(ds.get("data_hygiene"), Mapping) else {}

    model = core.get("customs_trade") or build_customs_trade_model(
        payload, dry_run=bool(ds.get("dry_run"))
    )
    if model.get("mode") == "overseas_buyers":
        return _build_overseas_buyers_workbook(payload, model, out)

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
    sub_trade = model.get("subsidiary_trade") if isinstance(model.get("subsidiary_trade"), Mapping) else {}
    sub_checked = list(sub_trade.get("subsidiaries_checked") or [])
    wb = openpyxl.Workbook()

    # Sheet 1: 外贸趋势总览
    ws1 = wb.active
    ws1.title = "外贸趋势总览"
    sub1 = f"生成时间：{model['generated_at']} | 金额单位：美元（仅已获取年度，不等同海关全量）"
    if hygiene.get("summary_text"):
        sub1 += f" | 首步核查：{hygiene['summary_text']}"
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
            "市场与 HS 品类 CR3 依赖度",
            f"市场 {fkpis.get('market_cr3_text', '-')} ｜ HS {fkpis.get('hs_cr3_text', '-')}",
            "已剥离“其他/未分类”桶并排除 YTD 同比失真",
        ])
    if deep_probe_enabled and forensics:
        kpi_rows.append([
            "外贸主体与贸易子公司合规核查",
            f"已核查 {fkpis.get('probed_entities', 0)} 家（风险提示 {fkpis.get('compliance_alerts', 0)} 家）",
            "详见外贸合规与关联主体核查工作表",
        ])
    r = _table(ws1, r + 1, ["指标名称", "当前值", "口径提示"], kpi_rows, [28, 28, 52], wrap_cols={2, 3})

    if forensics.get("dependency_analysis"):
        ws1.cell(r, 1, "二、市场与品类依赖度及贸易结构核查").font = _SEC_FONT
        dep_rows = [[x["dimension"], x["metric_value"], f"[{x['risk_level']}] {x['note']}"] for x in (forensics.get("dependency_analysis") or [])]
        r = _table(ws1, r + 1, ["分析维度", "结构指标", "风险研判与口径"], dep_rows, [26, 42, 46], wrap_cols={2, 3})

    if forensics.get("inflection_points"):
        ws1.cell(r, 1, "三、相邻完整年度拐点识别（排除 YTD 与缺年）").font = _SEC_FONT
        inf_rows = [[x["period"], x["change_text"], x["note"]] for x in (forensics.get("inflection_points") or [])]
        r = _table(ws1, r + 1, ["周期/拐点", "变化事实", "口径说明"], inf_rows, [24, 42, 46], wrap_cols={2, 3})

    ws1.cell(r, 1, "边界披露与研判要点").font = _SEC_FONT
    disc_rows = [["边界提示", d, "严格保留缺年、YTD 及分主体口径"] for d in model["disclosures"]]
    ins_rows = [[i.get("feature", "-"), i.get("evidence", "-"), i.get("interpretation", "-")] for i in model["insights"]]
    _table(ws1, r + 1, ["维度", "证据事实", "风控/外贸解读"], disc_rows + ins_rows, [22, 46, 48], wrap_cols={2, 3})
    ws1.freeze_panes = "A6"

    # Sheet 2: 出口与进口年度对比 (with 所属主体 column when subsidiaries present)
    ws2 = wb.create_sheet("出口与进口年度对比" if extended_enabled else "出口年度序列趋势")
    if extended_enabled:
        r2 = _banner(ws2, 7, f"{model['subject_name']} · 出口与进口年度序列对比", "缺年保留空白不插值；当前年度标注 YTD 未完整年度；母公司与子公司分列不盲目加总")
        ws2.cell(r2, 1, "母公司本级年度进出口序列").font = _SEC_FONT
        r2 = _table(
            ws2,
            r2 + 1,
            ["所属主体", "年份", "年度口径说明", "出口金额(美元)", "出口订单数", "进口金额(美元)", "进口订单数"],
            [["母公司本级", y["year"], y["note"], y["export_usd"], y["export_orders"], y["import_usd"], y["import_orders"]] for y in model["yearly_trade"]],
            [18, 12, 22, 18, 14, 18, 14],
            center_cols={1, 2, 3},
            empty_msg="母公司本级当前未返回出口或进口年度趋势记录。",
        )
    else:
        r2 = _banner(ws2, 5, f"{model['subject_name']} · 出口年度序列趋势", "缺年保留空白不插值；当前年度标注 YTD 未完整年度")
        ws2.cell(r2, 1, "母公司本级出口年度序列").font = _SEC_FONT
        r2 = _table(
            ws2,
            r2 + 1,
            ["所属主体", "年份", "年度口径说明", "出口金额(美元)", "出口订单数"],
            [["母公司本级", y["year"], y["note"], y["export_usd"], y["export_orders"]] for y in model["yearly_trade"]],
            [18, 14, 24, 22, 18],
            center_cols={1, 2, 3},
            empty_msg="母公司本级当前未返回出口年度趋势记录。",
        )
    sub_trends = list(sub_trade.get("subsidiary_export_trends") or [])
    if sub_trends:
        ws2.cell(r2, 1, "核心外贸子公司补充明细 · 年度出口趋势（与母公司本级分列，不作未去重直接加总）").font = _SEC_FONT
        _table(
            ws2, r2 + 1,
            ["所属主体", "主体层级", "持股比例", "年份", "出口金额(美元)", "订单数量"],
            [[x.get("所属主体"), x.get("主体层级"), x.get("持股比例"), x.get("年份"), x.get("出口金额(美元)"), x.get("订单数量")] for x in sub_trends],
            [32, 22, 12, 12, 18, 14],
            wrap_cols={1},
            center_cols={2, 3, 4},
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
        [[h["hs_code"], h["orders"], h["orders_display"], "分类缺口：不用于品类竞争力结论"] for h in model["hs_unclassified"]],
        [24, 16, 16, 42],
        empty_msg="无未分类/其他桶记录。",
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: 目的国分布与海外采购商
    ws4 = wb.create_sheet("目的国与海外采购商" if extended_enabled else "出口目的国分布")
    r4_sub = (
        f"母公司地区样本 {len(model['regions'])} 个 | 海外采购商扩展线索 {len(model['overseas_buyers'])} 条"
        if extended_enabled
        else f"当前母公司本级出口目的国样本 {len(model['regions'])} 个"
    )
    r4 = _banner(ws4, 7, f"{model['subject_name']} · {'出口目的国分布与海外采购商线索' if extended_enabled else '出口目的国样本分布'}", r4_sub)
    ws4.cell(r4, 1, "母公司本级 · 出口订单目的国样本分布").font = _SEC_FONT
    r4 = _table(
        ws4,
        r4 + 1,
        ["所属主体", "国家/地区", "订单数", "订单数值", "金额(美元)", "金额数值", "净重(千克)"],
        [["母公司本级", g["country"], g["orders_display"], g["orders"], g["amount_display"], g["amount_usd"], g["weight_display"]] for g in model["regions"]],
        [18, 20, 14, 12, 18, 18, 16],
        center_cols={1},
        empty_msg="母公司本级当前未返回出口订单地区分布记录。",
    )
    sub_regions = list(sub_trade.get("subsidiary_order_regions") or [])
    if sub_regions:
        ws4.cell(r4, 1, "核心外贸子公司补充明细 · 出口目的国分布（与母公司分列，不作未去重直接加总）").font = _SEC_FONT
        r4 = _table(
            ws4, r4 + 1,
            ["所属主体", "主体层级", "持股比例", "国家/地区", "订单数", "金额(美元)", "净重(千克)"],
            [[x.get("所属主体"), x.get("主体层级"), x.get("持股比例"), x.get("国家/地区"), x.get("订单数"), x.get("金额(美元)"), x.get("净重(千克)")] for x in sub_regions],
            [32, 22, 12, 18, 12, 18, 16],
            wrap_cols={1},
            center_cols={2, 3},
        )
    if extended_enabled:
        if forensics.get("buyer_clustering"):
            ws4.cell(r4, 1, "海外采购商区域复购聚类").font = _SEC_FONT
            r4 = _table(
                ws4,
                r4 + 1,
                ["采购商国别", "买方数量", "多次复购买方", "说明", "", "", ""],
                [[x["country"], x["buyer_count"], x["repeat_buyers"], x["note"], "", "", ""] for x in (forensics.get("buyer_clustering") or [])],
                [22, 14, 14, 42, 10, 10, 10],
                wrap_cols={4},
            )
        ws4.cell(r4, 1, "海外采购商线索（基于主营/热门 HS 编码扩展检索）").font = _SEC_FONT
        _table(
            ws4,
            r4 + 1,
            ["采购商名称", "所在国别", "匹配产品", "HS 编码", "交易次数", "联系方式", "最近交易日期"],
            [[b["buyer_name"], b["country_display"], b["product"], b["hs_code"], b["trade_count"], b["contact_label"], b["latest_date"]] for b in model["overseas_buyers"]],
            [34, 16, 30, 16, 12, 12, 14],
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

    # Sheet 6: 外贸子公司分列补充明细 (when Scenario B ran)
    if sub_checked:
        ws_sub = wb.create_sheet("外贸子公司分列核查")
        rs = _banner(
            ws_sub, 8,
            f"{model['subject_name']} · 核心外贸/供应链子公司分列核查台账",
            "母公司本级与核心外贸子公司补充明细严格分列展示，不作未去重直接加总。",
        )
        parent_usd = sum(float(r.get("amount_usd") or 0) for r in (model.get("export_trends") or []))
        parent_orders = sum(int(r.get("orders") or 0) for r in (model.get("export_trends") or []))
        parent_usd_disp = f"${parent_usd / 1e6:.2f}M" if parent_usd >= 1e6 else (f"${parent_usd:,.0f}" if parent_usd > 0 else "-")
        parent_top_c = "、".join(g["country"] for g in (model.get("regions") or [])[:3]) or "-"
        comp_rows = [[
            f"母公司本级（{model['subject_name']}）", "母公司本级", "本级",
            len(model.get("export_trends") or []), parent_usd_disp, parent_orders,
            len(model.get("regions") or []), parent_top_c,
        ]]
        for s in sub_checked:
            comp_rows.append([
                s["name"], "核心外贸子公司补充明细", s.get("ratio", "-"),
                s.get("export_years", 0), s.get("export_usd_display", "-"), s.get("export_orders_sum", 0),
                s.get("region_count", 0), s.get("top_countries", "-"),
            ])
        _table(
            ws_sub, rs,
            ["所属主体", "主体层级", "持股比例", "出口年度数", "已获取出口额", "已获取订单数", "目的国数", "主要目的国"],
            comp_rows,
            [34, 22, 12, 12, 18, 14, 12, 26],
            wrap_cols={1, 8},
            center_cols={2, 3, 4, 7},
        )
        ws_sub.freeze_panes = "A5"

    # Sheet 7: 外贸合规与关联主体核查
    if deep_probe_enabled and forensics:
        ws6 = wb.create_sheet("外贸合规与关联主体核查")
        r6 = _banner(
            ws6, 7,
            f"{model['subject_name']} · 外贸主体及进出口关联子公司合规核查",
            "穿透对外投资与行政处罚/经营异常记录，核验贸易实体合规状态。",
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
                ["核查主体", "角色定位", "持股比例", "风险评分/等级", "行政处罚", "经营异常", "外贸合规排查提示"],
                ep_rows,
                [30, 18, 12, 16, 12, 12, 38],
                wrap_cols={1, 7},
                center_cols={2, 3, 4, 5, 6},
            )
        else:
            ws6.cell(r6, 1, f"已执行工商与风控深度核查（核查 {fkpis.get('probed_entities', 0)} 家主体），暂未检出行政处罚或经营异常记录。").font = _MUTED_FONT
        ws6.freeze_panes = "A5"

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
