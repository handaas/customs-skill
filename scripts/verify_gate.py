#!/usr/bin/env python3
"""V3 Step 3 — Deliverable Quality Gate for `customs-skill` (Word .docx + Excel .xlsx + data.json)."""
from __future__ import annotations

import argparse
import json
import pathlib
import re
import sys
from typing import Any, Dict, List

from report_layout_flow import has_ordered_insight_copy

_VISIBLE_MCP_RE = re.compile(r"(?:\bMCP\b|[a-z]+(?:-[a-z]+)*-mcp-server)", re.I)

_VISIBLE_SKILL_META_RE = re.compile(
    r"(?:智能模式识别|当前自动启用|自动路由依据|识别依据：自动识别"
    r"|\b[a-z]+(?:-[a-z]+)+-skill\b|本\s*Skill|专项\s*Skill"
    r"|--max-pages|--deep-probe|--sweep-top|china-geo\.json|无外链\s*CDN|回归审查工具)",
    re.I,
)

_VISIBLE_TIER_LEAK_RE = re.compile(
    r"(?:(?:穿透|核验|核查|投资|股东|关联|风控|传导|取证)\s*[（(]L[1-4][)）]"
    r"|(?<![A-Za-z0-9/-])L[34](?![店层楼号铺室区座馆期门])(?=[\u4e00-\u9fff]{2}))"
)

FORBIDDEN_PHRASES = (
    "数据问题发现以及处理方式",
    "MCP 回数质检与清洗",
    "回数质检与清洗",
    "MCP回数质检与清洗",
    "不能据此推断总体",
    "明细含未完整采集的来源",
    "数据草稿（待AI语义审校）",
    "严禁将样本金额",
    "V2 旗舰",
    "旗舰出版级",
    "出版级",
    "作战驾驶舱",
    "按需模块直隐",
    "未选即直隐",
    "零空壳",
    "严禁甩锅",
    "草稿黄条",
    "宿主 AI",
    "跨源核验",
    "跨源穿透",
    "上游开放标记",
    "-公开数据源",
    "AI 潜在机会",
    "AI 机会排雷",
    "多因子智能研判",
    "客户心智占位",
    "商业落地抓手",
)

RETIRED_FILE_GLOBS = ("*.html", "*.md", "*.pdf", "*.pptx")



def _find_matches(rx: re.Pattern[str], text: str) -> List[str]:
    if not text:
        return []
    hits: List[str] = []
    for m in rx.finditer(text):
        s = max(0, m.start() - 10)
        e = min(len(text), m.end() + 12)
        frag = " ".join(text[s:e].split())
        if frag not in hits:
            hits.append(frag)
        if len(hits) >= 4:
            break
    return hits


def _find_visible_mcp_leaks(text: str) -> List[str]:
    if not text or "mcp" not in text.lower():
        return []
    return _find_matches(_VISIBLE_MCP_RE, text)


def _find_visible_skill_meta_leaks(text: str) -> List[str]:
    return _find_matches(_VISIBLE_SKILL_META_RE, text)


def _find_visible_tier_leaks(text: str) -> List[str]:
    return _find_matches(_VISIBLE_TIER_LEAK_RE, text)


def _check_docx_caliber_attention(doc: Any) -> bool:
    """Return True if 需要注意的点 row is missing or empty/placeholder."""
    found_attn = False
    for tb in doc.tables:
        for row in tb.rows:
            if len(row.cells) >= 2:
                k = (row.cells[0].text or "").strip()
                v = (row.cells[1].text or "").strip()
                if "需要注意的点" in k:
                    found_attn = True
                    if not v or v in ("-", "—", "无", "暂无"):
                        return True
    return not found_attn


def _check_cross_file_consistency(
    data: Dict[str, Any],
    *,
    docx_text: str,
    errors: List[str],
    checks: Dict[str, Any],
) -> None:
    ds = data.get("data_source") or {}
    is_dry = bool(ds.get("dry_run"))
    if not is_dry and docx_text and "样例演练" in docx_text:
        errors.append("Word 专报残留演练占位文本（样例演练），与实采 data.json 不一致")

    metrics = [m for m in (data.get("metrics") or []) if isinstance(m, dict)]
    checked = 0
    mismatches: List[str] = []
    if docx_text and metrics:
        docx_compact = docx_text.replace(",", "")
        for m in metrics:
            lbl = str(m.get("label") or "").strip()
            val = str(m.get("value") or "").strip()
            if not lbl or not val or val in ("-", "0", "0 条", "0 家"):
                continue
            checked += 1
            val_compact = val.replace(",", "")
            if val not in docx_text and val_compact not in docx_compact:
                mismatches.append(f"{lbl}={val}")
            if checked >= 3:
                break
    checks["cross_file_metrics_checked"] = checked
    if mismatches and checked > 0 and len(mismatches) == checked:
        errors.append(f"Word 专报与 data.json 核心指标不一致：{'、'.join(mismatches)}")


def _verify_data_insights_gate(docx_paragraphs: List[str], errors: List[str], checks: Dict[str, Any], data: dict) -> None:
    joined = "\n".join(docx_paragraphs)
    from data_insights_engine import INSIGHTS_INSUFFICIENT_NOTICE

    has_dx_di = "数据洞察" in joined and (
        has_ordered_insight_copy(joined, data)
        or INSIGHTS_INSUFFICIENT_NOTICE in joined
    )
    checks["data_insights_docx_ok"] = has_dx_di
    if not has_dx_di:
        errors.append("Word 专报缺少「数据洞察」先事实后判断的条目")


def verify_directory(out_dir: pathlib.Path, *, require_ai_insights: bool = False) -> Dict[str, Any]:
    out_dir = out_dir.expanduser().resolve()
    errors: List[str] = []
    warnings: List[str] = []
    checks: Dict[str, Any] = {}

    # 1. Fail if ANY retired file exists in out_dir
    retired_found: List[str] = []
    for pat in RETIRED_FILE_GLOBS:
        for f in sorted(out_dir.glob(pat)):
            if f.is_file():
                retired_found.append(f.name)
    checks["retired_files_found"] = retired_found
    if retired_found:
        errors.append(f"存在已退场交付物文件（V3 仅允许 .docx + .xlsx + data.json）：{'、'.join(retired_found)}")

    # 2. Required V3 deliverables: data.json + .docx + .xlsx
    data_json = out_dir / "data.json"
    docx_files = sorted(p for p in out_dir.glob("*.docx") if p.is_file() and not p.name.startswith("~$"))
    xlsx_files = sorted(p for p in out_dir.glob("*.xlsx") if p.is_file() and not p.name.startswith("~$"))
    files_found = {
        "data_json": str(data_json) if data_json.is_file() else None,
        "docx": str(docx_files[0]) if docx_files else None,
        "xlsx": str(xlsx_files[0]) if xlsx_files else None,
    }
    for req_k in ("data_json", "docx", "xlsx"):
        if not files_found[req_k]:
            errors.append(f"缺少 V3 必需交付物：{req_k}")
    if len(docx_files) > 1:
        errors.append(f"输出目录存在多个 Word 文件（期望仅 1 份）：{'、'.join(p.name for p in docx_files)}")
    if len(xlsx_files) > 1:
        errors.append(f"输出目录存在多个 Excel 文件（期望仅 1 份）：{'、'.join(p.name for p in xlsx_files)}")

    # 3. Validate data.json
    data: Dict[str, Any] = {}
    if data_json.is_file():
        data = json.loads(data_json.read_text(encoding="utf-8"))
        ds = data.get("data_source") or {}
        checks["schema_version"] = data.get("schema_version") or "v3"
        checks["scenario_mode"] = str(ds.get("scenario_mode") or (data.get("subject") or {}).get("mode") or "enterprise")
        checks["ai_insights_applied"] = bool(ds.get("ai_insights_applied"))
        if require_ai_insights and not checks["ai_insights_applied"]:
            errors.append("未检测到宿主 AI 深度研判注入（ai_insights_applied=false）")
        deliv_items = [d for d in (data.get("deliverables") or []) if isinstance(d, dict)]
        bad_delivs = [
            str(d.get("kind") or d.get("path"))
            for d in deliv_items
            if str(d.get("kind") or "").lower() not in ("docx", "xlsx", "data_json")
            or str(d.get("path") or "").lower().endswith((".html", ".md", ".pdf", ".pptx"))
        ]
        if bad_delivs:
            errors.append(f"data.json deliverables 字段仍包含已退场格式：{'、'.join(bad_delivs)}")

    # 4. Validate Word (.docx)
    d_joined = ""
    if docx_files:
        try:
            import docx

            d = docx.Document(str(docx_files[0]))
            checks["docx_paragraphs"] = len(d.paragraphs)
            checks["docx_tables"] = len(d.tables)
            checks["docx_images"] = len(d.inline_shapes)
            checks["docx_bytes"] = docx_files[0].stat().st_size

            if len(d.inline_shapes) < 1:
                errors.append("Word 专报未嵌入可视化图表图片（docx_images < 1）")
            if len(d.tables) < 4:
                errors.append(f"Word 专报结构化表格数过少（{len(d.tables)} < 4）")

            para_texts = [p.text for p in d.paragraphs if p.text]
            d_parts = list(para_texts)
            for s in d.sections:
                for p in list(s.header.paragraphs) + list(s.footer.paragraphs):
                    if p.text:
                        d_parts.append(p.text)
            for tb in d.tables:
                for row in tb.rows:
                    for c in row.cells:
                        if c.text:
                            d_parts.append(c.text)
            d_joined = "\n".join(d_parts)

            if "**" in d_joined:
                errors.append("Word 专报残留原始 Markdown 加粗符（**）")

            for req in ("口径与边界", "数据范围", "参考依据", "需要注意的点", "术语注释"):
                if req not in d_joined:
                    errors.append(f"Word 专报缺少必需口径/附录项：{req}")

            if _check_docx_caliber_attention(d):
                errors.append("Word 专报「需要注意的点」为空或占位文本")

            for bad in FORBIDDEN_PHRASES:
                if bad in d_joined:
                    errors.append(f"Word 文档残留禁用文案：{bad}")
            mcp_leaks = _find_visible_mcp_leaks(d_joined)
            if mcp_leaks:
                errors.append(f"Word 文档残留底层术语 MCP：{'；'.join(mcp_leaks)}")
            meta_leaks = _find_visible_skill_meta_leaks(d_joined)
            if meta_leaks:
                errors.append(f"Word 文档残留 Skill 自述/工程元描述：{'；'.join(meta_leaks)}")
            tier_leaks = _find_visible_tier_leaks(d_joined)
            if tier_leaks:
                errors.append(f"Word 文档残留内部层级标签：{'；'.join(tier_leaks)}")

            _verify_data_insights_gate(d_parts, errors, checks, data=data)
        except Exception as exc:
            errors.append(f"Word DOCX 校验失败：{exc}")

    # 5. Validate Excel (.xlsx)
    if xlsx_files:
        try:
            import openpyxl

            wb = openpyxl.load_workbook(xlsx_files[0])
            checks["excel_sheets"] = len(wb.sheetnames)
            checks["excel_sheetnames"] = list(wb.sheetnames)
            if len(wb.sheetnames) < 2:
                errors.append("Excel 工作表数量过少")
            x_parts = list(wb.sheetnames)
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    for cell in row:
                        if isinstance(cell, str):
                            x_parts.append(cell)
            x_joined = "\n".join(x_parts)
            mcp_leaks = _find_visible_mcp_leaks(x_joined)
            if mcp_leaks:
                errors.append(f"Excel 台账残留底层术语 MCP：{'；'.join(mcp_leaks)}")
            meta_leaks = _find_visible_skill_meta_leaks(x_joined)
            if meta_leaks:
                errors.append(f"Excel 台账残留 Skill 自述/工程元描述：{'；'.join(meta_leaks)}")
            tier_leaks = _find_visible_tier_leaks(x_joined)
            if tier_leaks:
                errors.append(f"Excel 台账残留内部层级标签：{'；'.join(tier_leaks)}")
            for bad in FORBIDDEN_PHRASES:
                if bad in x_joined:
                    errors.append(f"Excel 台账残留禁用文案：{bad}")
        except Exception as exc:
            errors.append(f"Excel 打开校验失败：{exc}")

    if data and d_joined:
        _check_cross_file_consistency(data, docx_text=d_joined, errors=errors, checks=checks)

    # Universal V3 30-point Word (.docx) + HTML JS hard-gate (cover, font, insights, appendices, zero leaks)
    _vg_scripts_dir = str(pathlib.Path(__file__).resolve().parent)
    if _vg_scripts_dir not in sys.path:
        sys.path.insert(0, _vg_scripts_dir)
    from report_layout_flow import enforce_v3_directory_quality
    enforce_v3_directory_quality(out_dir, checks, errors, files_map=files_found)

    return {
        "ok": len(errors) == 0,
        "dir": str(out_dir),
        "files": files_found,
        "checks": checks,
        "errors": errors,
        "warnings": warnings,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("bundle_dir", nargs="?", help="Deliverable output directory (positional)")
    parser.add_argument("--dir", dest="dir_flag", help="Deliverable output directory (named flag)")
    parser.add_argument("--require-ai-insights", action="store_true")
    args = parser.parse_args()
    target_dir = args.dir_flag or args.bundle_dir
    if not target_dir:
        parser.error("请提供交付物目录（位置参数 <bundle_dir> 或 --dir <bundle_dir>）")
    res = verify_directory(pathlib.Path(target_dir), require_ai_insights=args.require_ai_insights)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if not res["ok"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
