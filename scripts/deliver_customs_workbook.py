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

from customs_trade_model import build_customs_trade_model, format_source_ratio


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


def _table(ws, start_row: int, headers: Sequence[str], rows: Sequence[Sequence[Any]], widths: Sequence[float], *, wrap_cols: set[int] | None = None, center_cols: set[int] | None = None, empty_msg: str = "本次查阅未取得明细。") -> int:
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


def _trade_record_note(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    replacements = {
        "出口/进口金额按已获取年度汇总展示，可能含当年未完整年度(YTD)，不保证序列连续且不等于海关全量统计。": "金额汇总采用本次查阅取得的年度记录，可能含当年尚未结束时披露的数据。未取得记录的年份留空。",
        "当年未完整年度(YTD)": "当年截至最近一次披露",
        "当年未完整年度（YTD）": "当年截至最近一次披露",
        "当年当年截至最近一次披露": "当年截至最近一次披露",
        "母公司本级美元合计，不等同海关全量": "母公司本次查阅到的年度出口额合计，以美元计。",
        "地区数量仅说明上游产品返回的订单地区计数，不能单独评价市场多元化程度或经营稳健性。": "地区数量按本次查阅的出口订单统计。评价市场集中度还需核对各地区的订单或金额占比。",
        "本次海外采购商开发检索命中总计": "本次查询匹配",
        "核查海关/外贸原始明细": "已查阅外贸记录",
        "清洗后有效": "核对后保留",
        "标注年份/负值异常": "年份或负数金额待核对的有",
        "全量涉足国家与目的港完整保留在开发名录明细中": "其他关联国家和目的港均列在名录明细中",
        "已返回年度": "有公开记录",

        "未完整年度(YTD)": "当年截至最近一次披露",
        "未完整年度（YTD）": "当年截至最近一次披露",
        "当前响应": "本次查阅的",
        "已获行政处罚": "公开行政处罚",
        "低风险清洁（当前及历史公开维度均未见异常或涉诉记录）": "在已查阅的当前及历史公开记录中未见异常或诉讼。",
        "当前及历史清洁": "已查阅记录未见异常",
        "相邻完整年度实采对比": "按相邻两个完整年度的已披露数值计算。",
        "已自动排除当前未完整年度": "只比较完整年度。",
        "未披露目的国聚合桶已隔离": "未披露目的国的合计记录单列",
        "不作未去重直接加总": "按所属企业分别统计",
        "（未插值补齐）": "",
    }
    for original, edited in replacements.items():
        value = value.replace(original, edited)
    return value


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
        sub1 += f" ｜ {_trade_record_note(hygiene['summary_text'])}"
    r = _banner(ws1, 3, f"{model['subject_name']} · 海外采购商开发总览", sub1)
    ws1.cell(r, 1, "一、采购商查询概况").font = _SEC_FONT
    r = _table(
        ws1, r + 1,
        ["指标名称", "当前值", "口径说明"],
        [
            ["有联系方式的采购商" if k["label"] in ("可触达联系方式", "有联系方式联系方式") else k["label"], k["value"], k["hint"]]
            for k in (model.get("kpis") or [])
        ],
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
        ws1.cell(r, 1, "三、联系方式披露情况").font = _SEC_FONT
        c_rows = [[x["label"], x["count"], f"{x['count'] / max(1, len(buyers)) * 100:.1f}%"] for x in (contact_sum.get("breakdown") or [])]
        r = _table(ws1, r + 1, ["联系方式类型", "买方家数", "样本占比"], c_rows, [28, 18, 22], center_cols={2, 3})
    ws1.cell(r, 1, "四、统计范围和采购商核查建议").font = _SEC_FONT
    disc_rows = [["统计范围", _trade_record_note(str(d)), None] for d in (model.get("disclosures") or [])]
    ins_rows = [[i.get("feature", "-"), _trade_record_note(i.get("evidence", "-")), _trade_record_note(i.get("interpretation", "-"))] for i in (model.get("insights") or [])]
    _table(ws1, r + 1, ["事项", "公开记录及说明", "跟进建议"], disc_rows + ins_rows, [24, 48, 48], wrap_cols={2, 3})
    ws1.freeze_panes = "A6"

    # Sheet 2: 海外采购商开发名录
    ws2 = wb.create_sheet("海外采购商开发名录")
    r2 = _banner(ws2, 11, f"{model['subject_name']} · 海外采购商开发名录", f"本表列出 {len(buyers)} 家采购商，按历史订单数和已披露采购额排序。")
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
        ["序号", "采购商名称", "所在国家/地区", "主要目的港", "历史订单数", "披露采购额(美元)", "采购活跃度", "联系电话", "联系邮箱", "最近交易日期", "关联HS与采购商品"],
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
        empty_msg="本次查阅未取得目的国分布。",
    )
    ws3.freeze_panes = "A5"

    # Sheet 4: 关联HS编码分布
    ws4 = wb.create_sheet("关联HS编码分布")
    r4 = _banner(ws4, 3, f"{model['subject_name']} · 采购商关联商品编码（前 12 项）", "按关联采购商家数统计历史提单中的六位 HS 编码。")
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
    sub1 = f"生成时间：{model['generated_at']} | 金额以美元计，只汇总已取得记录的年度。"
    if hygiene.get("summary_text"):
        sub1 += f" ｜ {_trade_record_note(hygiene['summary_text'])}"
    r = _banner(ws1, 3, f"{model['subject_name']} · 外贸进出口与海外合规总览", sub1)
    ws1.cell(r, 1, "一、外贸关键指标").font = _SEC_FONT
    kpi_rows = []
    for k in model["kpis"]:
        lbl, val, hint = k["label"], k["value"], k["hint"]
        if not extended_enabled and "海外买家" in lbl:
            lbl = "纳入出口目的国"
            val = f"{len(model['regions'])} 国"
            hint = "本次查阅记录涉及的出口目的国数"
        kpi_rows.append([lbl, val, _trade_record_note(hint)])
    if forensics:
        kpi_rows.append([
            "出口目的国及商品的前三项占比",
            f"市场 {fkpis.get('market_cr3_text', '-')} ｜ HS {fkpis.get('hs_cr3_text', '-')}",
            "商品占比按已识别的 HS 编码计算，年度同比采用完整年度。",
        ])
    if deep_probe_enabled and forensics:
        kpi_rows.append([
            "贸易相关企业的合规记录",
            f"已核查 {fkpis.get('probed_entities', 0)} 家（当前/近12月 {fkpis.get('current_compliance_alerts', 0)} 项 ｜ 历史已结 {fkpis.get('historical_compliance_records', 0)} 项）",
            _trade_record_note(str(fkpis.get("risk_dual_verdict", "详见「外贸合规与关联主体核查」工作表"))),
        ])
    r = _table(ws1, r + 1, ["指标名称", "当前值", "口径提示"], kpi_rows, [28, 28, 52], wrap_cols={2, 3})

    if forensics.get("dependency_analysis"):
        ws1.cell(r, 1, "二、出口市场及商品集中度").font = _SEC_FONT
        dep_rows = [[x["dimension"], x["metric_value"], _trade_record_note(str(x["note"]))] for x in (forensics.get("dependency_analysis") or [])]
        r = _table(ws1, r + 1, ["分析维度", "结构指标", "风险事项及统计范围"], dep_rows, [26, 42, 46], wrap_cols={2, 3})

    if forensics.get("inflection_points"):
        ws1.cell(r, 1, "三、相邻完整年度的贸易变化").font = _SEC_FONT
        inf_rows = [[x["period"], x["change_text"], _trade_record_note(str(x["note"]))] for x in (forensics.get("inflection_points") or [])]
        r = _table(ws1, r + 1, ["周期/拐点", "变化事实", "口径说明"], inf_rows, [24, 42, 46], wrap_cols={2, 3})

    ws1.cell(r, 1, "统计范围及注意事项").font = _SEC_FONT
    disc_rows = [["统计范围", _trade_record_note(str(d)), None] for d in model["disclosures"]]
    ins_rows = [[i.get("feature", "-"), _trade_record_note(i.get("evidence", "-")), _trade_record_note(i.get("interpretation", "-"))] for i in model["insights"]]
    _table(ws1, r + 1, ["事项", "公开记录及说明", "解读"], disc_rows + ins_rows, [22, 46, 48], wrap_cols={2, 3})
    ws1.freeze_panes = "A6"

    # Sheet 2: 出口与进口年度对比 (with 所属主体 column when subsidiaries present)
    ws2 = wb.create_sheet("出口与进口年度对比" if extended_enabled else "出口年度序列趋势")
    if extended_enabled:
        r2 = _banner(ws2, 7, f"{model['subject_name']} · 出口与进口年度序列对比", "缺少记录的年份留空。当年仅统计已披露月份；母公司与子公司分列。")
        ws2.cell(r2, 1, "母公司本级年度进出口序列").font = _SEC_FONT
        r2 = _table(
            ws2,
            r2 + 1,
            ["所属主体", "年份", "年度口径说明", "出口金额(美元)", "出口订单数", "进口金额(美元)", "进口订单数"],
            [["母公司本级", y["year"], _trade_record_note(y["note"]), y["export_usd"], y["export_orders"], y["import_usd"], y["import_orders"]] for y in model["yearly_trade"]],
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
            [["母公司本级", y["year"], _trade_record_note(y["note"]), y["export_usd"], y["export_orders"]] for y in model["yearly_trade"]],
            [18, 14, 24, 22, 18],
            center_cols={1, 2, 3},
            empty_msg="母公司本级当前未返回出口年度趋势记录。",
        )
    sub_trends = list(sub_trade.get("subsidiary_export_trends") or [])
    if sub_trends:
        ws2.cell(r2, 1, "核心外贸子公司补充明细 · 年度出口趋势（与母公司记录分列）").font = _SEC_FONT
        _table(
            ws2, r2 + 1,
            ["所属主体", "主体层级", "持股比例", "年份", "出口金额(美元)", "订单数量"],
            [[x.get("所属主体"), x.get("主体层级"), format_source_ratio(x.get("持股比例")), x.get("年份"), x.get("出口金额(美元)"), x.get("订单数量")] for x in sub_trends],
            [32, 22, 12, 12, 18, 14],
            wrap_cols={1},
            center_cols={2, 3, 4},
        )
    ws2.freeze_panes = "A5"

    # Sheet 3: HS编码与品类结构
    ws3 = wb.create_sheet("HS编码与品类结构")
    r3 = _banner(ws3, 4, f"{model['subject_name']} · 商品编码及未分类记录", "具体商品编码与「其他或未分类」记录分列。")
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
        ws4.cell(r4, 1, "核心外贸子公司补充明细 · 出口目的国分布（与母公司分列）").font = _SEC_FONT
        r4 = _table(
            ws4, r4 + 1,
            ["所属主体", "主体层级", "持股比例", "国家/地区", "订单数", "金额(美元)", "净重(千克)"],
            [[x.get("所属主体"), x.get("主体层级"), format_source_ratio(x.get("持股比例")), x.get("国家/地区"), x.get("订单数"), x.get("金额(美元)"), x.get("净重(千克)")] for x in sub_regions],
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
        ws4.cell(r4, 1, "海外采购商线索（按主营商品及常见 HS 编码查询）").font = _SEC_FONT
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
    r5 = _banner(ws5, 4, f"{model['subject_name']} · 海外认证与外贸招聘", f"海外认证 {len(model['certs'])} 项 | 招聘信息项 {len(model['recruitment_kv'])} 项")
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
    ws5.cell(r5, 1, "外贸招聘岗位及职能").font = _SEC_FONT
    _table(
        ws5,
        r5 + 1,
        ["招聘信息", "字段值"],
        [[kv["label"], kv["value"]] for kv in model["recruitment_kv"]],
        [24, 72],
        wrap_cols={2},
        empty_msg="本次查阅未取得相关招聘记录。",
    )
    ws5.freeze_panes = "A5"

    # Sheet 6: 外贸子公司分列补充明细 (when Scenario B ran)
    if sub_checked:
        ws_sub = wb.create_sheet("外贸子公司分列核查")
        rs = _banner(
            ws_sub, 8,
            f"{model['subject_name']} · 外贸及供应链子公司的贸易记录",
            "母公司与子公司的数据可能涉及同一业务，本表按主体分别列出记录。",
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
                s["name"], "核心外贸子公司补充明细", format_source_ratio(s.get("ratio", "-")),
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
            f"{model['subject_name']} · 贸易相关企业的合规记录",
            "当前在列及近12个月新增记录与较早或已移出的记录分列。",
        )
        e_probes = list(forensics.get("entity_probes") or [])
        if e_probes:
            ep_rows = [
                [
                    x.get("name"), x.get("role"), format_source_ratio(x.get("ratio")),
                    x.get("compliance_tier") or x.get("risk_level") or "当前及历史清洁",
                    f"{x.get('current_alert_count', 0)}（罚{x.get('current_penalty_count', 0)}/异{x.get('current_anomaly_count', 0)}）",
                    f"{x.get('historical_record_count', 0)}（罚{x.get('historical_penalty_count', 0)}/异{x.get('historical_anomaly_count', 0)}）",
                    x.get("compliance_flags"),
                ]
                for x in e_probes
            ]
            _table(
                ws6, r6,
                ["核查主体", "角色定位", "持股比例", "核查结果", "当前/近12月风险", "历史已结记录", "外贸合规排查提示"],
                ep_rows,
                [30, 18, 12, 20, 16, 16, 40],
                wrap_cols={1, 7},
                center_cols={2, 3, 4, 5, 6},
            )
        else:
            ws6.cell(r6, 1, f"已执行工商与合规时效核查（核查 {fkpis.get('probed_entities', 0)} 家主体），当前及历史均未检出行政处罚或经营异常记录。").font = _MUTED_FONT
        ws6.freeze_panes = "A5"

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
