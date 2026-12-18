#!/usr/bin/env python3
"""First-step MCP data hygiene (dedup, normalization, anomaly flags) for customs-skill."""
from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Mapping, Sequence, Tuple

_SENTINELS = {"", "-", "—", "--", "null", "none", "n/a", "暂无", "无", "未知"}


def norm_key(val: Any) -> str:
    if val in (None, ""):
        return ""
    s = str(val).strip().replace("（", "(").replace("）", ")").replace("　", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return "" if s.casefold() in _SENTINELS else s.casefold()


def _normalize_date(val: Any) -> Tuple[str, str | None]:
    if val in (None, "", "-"):
        return "", None
    now_year = dt.datetime.now().year
    s = str(val).strip()
    if s.casefold() in _SENTINELS:
        return "", None
    if re.fullmatch(r"-?\d{10,13}", s):
        try:
            iv = int(s)
            ts = iv / 1000.0 if abs(iv) >= 10**11 else float(iv)
            d = dt.datetime.fromtimestamp(ts, tz=dt.timezone.utc).date()
            if d.year < 1949 or d.year > now_year + 5:
                return d.isoformat(), f"时间戳年份越界({val}->{d.isoformat()})"
            return d.isoformat(), None
        except (ValueError, OSError, OverflowError):
            return s, f"时间戳异常({val})"
    if re.fullmatch(r"\d{4}", s):
        y = int(s)
        if y < 1949 or y > now_year + 5:
            return s, f"年份异常({s})"
        return s, None
    m = re.search(r"(\d{4})[-/.年](\d{1,2})(?:[-/.月](\d{1,2}))?", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        da = int(m.group(3)) if m.group(3) else 1
        if y < 1949 or y > now_year + 5:
            return s, f"日期年份异常({s})"
        if 1 <= mo <= 12 and 1 <= da <= 31:
            return f"{y:04d}-{mo:02d}-{da:02d}" if m.group(3) else f"{y:04d}-{mo:02d}", None
    return s, None


def clean_records_payload(
    payload: Any,
    *,
    dataset: str,
    key_fields: Sequence[str],
    date_fields: Sequence[str] = ("year", "tradeYear", "年份", "latestTradeDate", "tradeDate"),
    num_fields: Sequence[str] = ("amount", "exportAmount", "importAmount", "count", "orderCount", "tradeCount", "weight", "订单数", "订单数量", "金额(美元)", "出口金额(美元)"),
) -> Tuple[Any, Dict[str, Any]]:
    """Deduplicate list-carrying customs MCP payloads while preserving original envelope & precision."""
    if not isinstance(payload, (Mapping, list)):
        return payload, {"dataset": dataset, "raw_count": 0, "dedup_removed": 0, "clean_count": 0, "anomaly_count": 0, "anomalies": []}

    list_key: str | None = None
    container = payload
    nested_result = False
    if isinstance(payload, list):
        rows = payload
    else:
        if isinstance(payload.get("result"), Mapping):
            container = payload["result"]
            nested_result = True
        elif isinstance(payload.get("result"), list):
            rows = payload["result"]
            list_key = "result"
        if list_key is None:
            rows = []
            for k in (
                "resultList",
                "exportTrend",
                "importTrend",
                "exportGoodsOrderDistribution",
                "trendList",
                "buyerList",
                "certList",
                "items",
                "list",
                "records",
                "rows",
                "data",
            ):
                if isinstance(container.get(k), list):
                    list_key = k
                    rows = container[k]
                    break
            if list_key is None:
                return payload, {"dataset": dataset, "raw_count": 0, "dedup_removed": 0, "clean_count": 0, "anomaly_count": 0, "anomalies": []}

    raw_count = 0
    dedup_removed = 0
    seen: set[Tuple[str, ...]] = set()
    cleaned: List[Any] = []
    anomalies: List[Dict[str, str]] = []

    for row in rows:
        if not isinstance(row, Mapping):
            continue
        raw_count += 1
        sig = tuple(norm_key(row.get(k)) for k in key_fields)
        if any(sig):
            if sig in seen:
                dedup_removed += 1
                continue
            seen.add(sig)

        item_label = next((str(row.get(k))[:36] for k in key_fields if row.get(k) not in (None, "")), "-")
        out_row = dict(row)

        if any(k in ("destCountry", "country", "国家/地区") for k in key_fields):
            dc = str(out_row.get("destCountry") or out_row.get("country") or out_row.get("国家/地区") or "").strip()
            if not dc or dc.casefold() in _SENTINELS:
                cnt_v = out_row.get("count") or out_row.get("订单数") or 0
                out_row["destCountry"] = "未披露目的国（提单未标注）"
                anomalies.append({
                    "dataset": dataset,
                    "item": "未披露目的国",
                    "issue": f"提单未标注目的国（聚合 {cnt_v} 笔订单，已单独隔离不混入有效国别计数与集中度）",
                })

        for dk in date_fields:
            if dk in out_row and out_row[dk] not in (None, "", "-"):
                nd, err = _normalize_date(out_row[dk])
                if nd:
                    out_row[dk] = nd
                if err:
                    anomalies.append({"dataset": dataset, "item": item_label, "issue": err})

        for nk in num_fields:
            nv = out_row.get(nk)
            if nv not in (None, "", "-") and not isinstance(nv, bool):
                s = str(nv).strip()
                if s.casefold() in _SENTINELS:
                    out_row[nk] = None
                    continue
                m = re.search(r"-?\d+(?:\.\d+)?", s.replace(",", ""))
                if m and float(m.group(0)) < 0:
                    anomalies.append({"dataset": dataset, "item": item_label, "issue": f"负值异常({nk}={nv})"})

        cleaned.append(out_row)

    audit = {
        "dataset": dataset,
        "raw_count": raw_count,
        "dedup_removed": dedup_removed,
        "clean_count": len(cleaned),
        "anomaly_count": len(anomalies),
        "anomalies": anomalies[:8],
    }
    if isinstance(payload, list):
        return cleaned, audit
    if nested_result:
        out_top = dict(payload)
        out_res = dict(container)
        out_res[list_key] = cleaned
        out_top["result"] = out_res
        return out_top, audit
    out = dict(payload)
    out[list_key] = cleaned
    return out, audit


def summarize_hygiene(audits: Sequence[Mapping[str, Any]]) -> Dict[str, Any]:
    raw_total = sum(int(a.get("raw_count") or 0) for a in audits)
    dedup_total = sum(int(a.get("dedup_removed") or 0) for a in audits)
    clean_total = sum(int(a.get("clean_count") or 0) for a in audits)
    anoms: List[Dict[str, str]] = []
    for a in audits:
        anoms.extend(a.get("anomalies") or [])
    parts = [f"核查海关/外贸原始明细 {raw_total} 条，清洗后有效 {clean_total} 条"]
    if dedup_total:
        parts.append(f"去重剔除 {dedup_total} 条")
    if anoms:
        parts.append(f"标注年份/负值异常 {len(anoms)} 处")
    return {
        "raw_records": raw_total,
        "dedup_removed": dedup_total,
        "clean_records": clean_total,
        "anomaly_count": len(anoms),
        "anomalies": anoms[:10],
        "datasets": [dict(a) for a in audits],
        "summary_text": "；".join(parts) + "。",
    }
