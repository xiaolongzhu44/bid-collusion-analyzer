"""Excel and HTML report exporters for Bid Collusion Analyzer."""

from __future__ import annotations

import html
import json
import math
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.models import AnalysisReport, PairRiskSummary, QuoteItem, RiskFinding, SupplierQuote


# ---------------------------------------------------------------------------
# Severity / Risk Level Normalization & Palette
# ---------------------------------------------------------------------------

_LEVEL_MAP = {
    "HIGH": "高风险",
    "高": "高风险",
    "高风险": "高风险",
    "MEDIUM": "中风险",
    "中": "中风险",
    "中风险": "中风险",
    "LOW": "低风险",
    "低": "低风险",
    "低风险": "低风险",
}

_LEVEL_RANK = {"高风险": 0, "中风险": 1, "低风险": 2}

_EXCEL_COLORS = {
    "header_bg": "1E3A5F",
    "header_fg": "FFFFFF",
    "subheader_bg": "EBF1F8",
    "title_bg": "0F2744",
    "stripe_bg": "F8FAFC",
    "border": "CBD5E1",
    "高风险": ("FEE2E2", "B91C1C"),  # (fill_hex, font_hex)
    "中风险": ("FFEDD5", "C2410C"),
    "低风险": ("DCFCE7", "15803D"),
    "anomaly_bg": "FEF3C7",
    "anomaly_fg": "92400E",
}


def normalize_risk_level(level: str) -> str:
    """Normalize English or Chinese risk level string to 高风险 / 中风险 / 低风险."""
    if not level:
        return "低风险"
    cleaned = str(level).strip().upper()
    if cleaned in _LEVEL_MAP:
        return _LEVEL_MAP[cleaned]
    raw = str(level).strip()
    return _LEVEL_MAP.get(raw, raw)


def score_to_risk_level(score: float) -> str:
    """Fallback mapping from 0-100 risk score to Chinese risk level."""
    if score >= 60:
        return "高风险"
    if score >= 30:
        return "中风险"
    return "低风险"


def format_dt(dt: Optional[datetime]) -> str:
    """Format an optional datetime safely."""
    if dt is None:
        return "-"
    if isinstance(dt, datetime):
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    return str(dt)


def format_evidence_list(evidence: list[dict[str, Any]]) -> str:
    """Format RiskFinding.evidence list into readable multiline Chinese text."""
    if not evidence:
        return "-"
    lines: list[str] = []
    for idx, item in enumerate(evidence, 1):
        if isinstance(item, dict):
            parts = []
            for k, v in item.items():
                if isinstance(v, float):
                    v_str = f"{v:.4f}".rstrip("0").rstrip(".")
                elif isinstance(v, (list, dict)):
                    v_str = json.dumps(v, ensure_ascii=False)
                else:
                    v_str = str(v)
                parts.append(f"{k}: {v_str}")
            lines.append(f"[{idx}] " + " | ".join(parts))
        else:
            lines.append(f"[{idx}] {item}")
    return "\n".join(lines)


def _item_match_key(item: QuoteItem) -> tuple[str, str]:
    """Generate a normalized alignment key for matching items across suppliers."""
    name = " ".join((item.item_name or "").strip().lower().split())
    spec = " ".join((item.spec or "").strip().lower().split())
    code = " ".join((item.item_code or "").strip().lower().split())
    if name:
        return (name, spec)
    return (code or f"row_{item.row_index}", spec)


def build_aligned_item_matrix(
    quotes: list[SupplierQuote],
) -> tuple[list[str], list[dict[str, Any]]]:
    """Align line items across suppliers into a unified row list.

    Returns:
        (supplier_names, rows) where each row dict has:
        item_code, item_name, spec, unit, quantity,
        prices: {supplier_name: unit_price | None},
        totals: {supplier_name: total_price | None},
        items: {supplier_name: QuoteItem | None},
        has_exact_match: bool,
        has_calc_mismatch: bool,
        price_spread_ratio: float | None,
    """
    supplier_names = [q.supplier_name for q in quotes]
    ordered_keys: list[tuple[str, str]] = []
    meta_by_key: dict[tuple[str, str], dict[str, Any]] = {}
    items_by_key: dict[tuple[str, str], dict[str, QuoteItem]] = defaultdict(dict)

    for quote in quotes:
        seen_in_supplier: dict[tuple[str, str], int] = defaultdict(int)
        for item in quote.items:
            base_key = _item_match_key(item)
            occ = seen_in_supplier[base_key]
            seen_in_supplier[base_key] += 1
            key = base_key if occ == 0 else (f"{base_key[0]}#{occ + 1}", base_key[1])
            if key not in meta_by_key:
                ordered_keys.append(key)
                meta_by_key[key] = {
                    "item_code": item.item_code,
                    "item_name": item.item_name or item.item_code or f"行{item.row_index}",
                    "spec": item.spec,
                    "unit": item.unit,
                    "quantity": item.quantity,
                }
            else:
                meta = meta_by_key[key]
                if not meta["item_code"] and item.item_code:
                    meta["item_code"] = item.item_code
                if not meta["unit"] and item.unit:
                    meta["unit"] = item.unit
                if meta["quantity"] is None and item.quantity is not None:
                    meta["quantity"] = item.quantity
            items_by_key[key][quote.supplier_name] = item

    rows: list[dict[str, Any]] = []
    for key in ordered_keys:
        meta = meta_by_key[key]
        s_items = items_by_key[key]
        prices: dict[str, Optional[float]] = {}
        totals: dict[str, Optional[float]] = {}
        valid_prices: list[float] = []
        has_calc_mismatch = False

        for s_name in supplier_names:
            it = s_items.get(s_name)
            if it is not None:
                prices[s_name] = it.unit_price
                totals[s_name] = it.total_price
                if it.unit_price is not None and it.unit_price > 0:
                    valid_prices.append(it.unit_price)
                if it.calc_mismatch:
                    has_calc_mismatch = True
            else:
                prices[s_name] = None
                totals[s_name] = None

        # Check exact duplicate unit prices among distinct suppliers
        rounded_prices = [round(p, 4) for p in valid_prices]
        has_exact_match = len(rounded_prices) >= 2 and len(set(rounded_prices)) < len(rounded_prices)
        spread_ratio = None
        if len(valid_prices) >= 2 and min(valid_prices) > 0:
            spread_ratio = max(valid_prices) / min(valid_prices)

        rows.append(
            {
                "item_code": meta["item_code"],
                "item_name": meta["item_name"],
                "spec": meta["spec"],
                "unit": meta["unit"],
                "quantity": meta["quantity"],
                "prices": prices,
                "totals": totals,
                "items": s_items,
                "has_exact_match": has_exact_match,
                "has_calc_mismatch": has_calc_mismatch,
                "price_spread_ratio": spread_ratio,
            }
        )

    return supplier_names, rows


# ---------------------------------------------------------------------------
# Excel Exporter
# ---------------------------------------------------------------------------

def _display_width(value: Any) -> int:
    """Estimate terminal/Excel display width accounting for CJK characters."""
    if value is None:
        return 0
    text = str(value)
    max_line = 0
    for line in text.splitlines() or [""]:
        w = 0
        for ch in line:
            w += 2 if ord(ch) > 127 else 1
        max_line = max(max_line, w)
    return max_line


def _auto_fit_sheet(ws, min_width: int = 10, max_width: int = 56) -> None:
    """Auto-fit column widths and wrap long cells nicely."""
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        best = min_width
        for row_idx in range(1, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.row == 1 and ws.merged_cells.ranges:
                # Skip wide merged title banner cells from inflating column 1
                is_merged = any(
                    cell.coordinate in rng and rng.min_col != rng.max_col
                    for rng in ws.merged_cells.ranges
                )
                if is_merged:
                    continue
            w = _display_width(cell.value) + 4
            if w > best:
                best = w
        ws.column_dimensions[col_letter].width = min(best, max_width)


def _apply_severity_badge(cell, level_text: str) -> None:
    """Style an Excel cell as a color-coded severity badge."""
    norm = normalize_risk_level(level_text)
    fill_hex, font_hex = _EXCEL_COLORS.get(norm, ("E2E8F0", "334155"))
    cell.value = norm
    cell.fill = PatternFill("solid", fgColor=fill_hex)
    cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color=font_hex)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _thin_border() -> Border:
    side = Side(border_style="thin", color=_EXCEL_COLORS["border"])
    return Border(left=side, right=side, top=side, bottom=side)


def _style_header_row(ws, row_idx: int, col_count: int) -> None:
    fill = PatternFill("solid", fgColor=_EXCEL_COLORS["header_bg"])
    font = Font(name="Microsoft YaHei", size=10, bold=True, color=_EXCEL_COLORS["header_fg"])
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    border = _thin_border()
    ws.row_dimensions[row_idx].height = 26
    for col in range(1, col_count + 1):
        c = ws.cell(row=row_idx, column=col)
        c.fill = fill
        c.font = font
        c.alignment = align
        c.border = border


def _add_banner(ws, title: str, col_count: int, subtitle: str = "") -> int:
    """Add a styled title banner at the top of a worksheet and return next row index."""
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(col_count, 1))
    cell = ws.cell(row=1, column=1, value=title)
    cell.fill = PatternFill("solid", fgColor=_EXCEL_COLORS["title_bg"])
    cell.font = Font(name="Microsoft YaHei", size=14, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(col_count, 1))
        sub = ws.cell(row=2, column=1, value=subtitle)
        sub.fill = PatternFill("solid", fgColor=_EXCEL_COLORS["subheader_bg"])
        sub.font = Font(name="Microsoft YaHei", size=9, color="334155")
        sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20
        return 3
    return 2


def export_excel_report(report: AnalysisReport, output_path: str) -> str:
    """Export an AnalysisReport to a multi-sheet styled Excel (.xlsx) workbook.

    Sheets:
      1. 总览摘要
      2. 风险明细与证据
      3. 供应商两两关联矩阵
      4. 报价对比明细
      5. 文件元数据取证
    """
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    default_font = Font(name="Microsoft YaHei", size=10, color="1E293B")
    bold_font = Font(name="Microsoft YaHei", size=10, bold=True, color="0F172A")
    border = _thin_border()
    stripe_fill = PatternFill("solid", fgColor=_EXCEL_COLORS["stripe_bg"])

    overall_level = normalize_risk_level(report.overall_risk_level)
    high_cnt = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "高风险")
    med_cnt = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "中风险")
    low_cnt = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "低风险")

    # ------------------------------------------------------------------
    # Sheet 1: 总览摘要
    # ------------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "总览摘要"
    ws1.views.sheetView[0].showGridLines = True
    row = _add_banner(
        ws1,
        "围串标风险智能分析报告 — 总览摘要",
        6,
        f"生成时间：{format_dt(report.created_at)}  |  参与供应商：{report.total_suppliers} 家  |  分析明细项：{report.total_items} 条",
    )

    kv_rows = [
        ("综合风险评分 (0-100)", f"{report.overall_risk_score:.1f}", "综合风险等级", overall_level),
        ("高风险发现项", high_cnt, "中风险发现项", med_cnt),
        ("低风险发现项", low_cnt, "发现风险总数", len(report.findings)),
    ]
    for r_data in kv_rows:
        ws1.cell(row=row, column=1, value=r_data[0]).font = bold_font
        c2 = ws1.cell(row=row, column=2, value=r_data[1])
        c2.font = Font(name="Microsoft YaHei", size=11, bold=True, color="0F172A")
        ws1.cell(row=row, column=3, value=r_data[2]).font = bold_font
        c4 = ws1.cell(row=row, column=4, value=r_data[3])
        if r_data[2] == "综合风险等级":
            _apply_severity_badge(c4, str(r_data[3]))
        else:
            c4.font = bold_font
        for col in range(1, 5):
            cell = ws1.cell(row=row, column=col)
            cell.border = border
            if col in (1, 3):
                cell.fill = PatternFill("solid", fgColor="F1F5F9")
            if col != 4 or r_data[2] != "综合风险等级":
                cell.alignment = Alignment(horizontal="left" if col in (1, 3) else "center", vertical="center")
        ws1.row_dimensions[row].height = 22
        row += 1

    # Executive Summary box
    row += 1
    ws1.cell(row=row, column=1, value="智能分析结论摘要").font = bold_font
    ws1.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    ws1.cell(row=row, column=1).fill = PatternFill("solid", fgColor=_EXCEL_COLORS["subheader_bg"])
    row += 1
    summary_text = report.summary_text.strip() if report.summary_text else "暂无总结说明。"
    ws1.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    sc = ws1.cell(row=row, column=1, value=summary_text)
    sc.font = default_font
    sc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    for col in range(1, 7):
        ws1.cell(row=row, column=col).border = border
    line_est = max(3, summary_text.count("\n") + math.ceil(len(summary_text) / 55) + 1)
    ws1.row_dimensions[row].height = min(220, line_est * 18)
    row += 2

    # Supplier Ranking Table
    ws1.cell(row=row, column=1, value="供应商风险评分排名").font = Font(name="Microsoft YaHei", size=11, bold=True, color="0F172A")
    row += 1
    sup_headers = ["排名", "供应商名称", "风险评分", "风险等级", "申报总价", "计算总价"]
    for col, h in enumerate(sup_headers, 1):
        ws1.cell(row=row, column=col, value=h)
    _style_header_row(ws1, row, len(sup_headers))
    sup_header_row = row
    row += 1

    quote_map = {q.supplier_name: q for q in report.quotes}
    all_suppliers = list(report.supplier_scores.keys()) or [q.supplier_name for q in report.quotes]
    sorted_suppliers = sorted(
        all_suppliers,
        key=lambda s: report.supplier_scores.get(s, 0.0),
        reverse=True,
    )
    for idx, s_name in enumerate(sorted_suppliers, 1):
        s_score = float(report.supplier_scores.get(s_name, 0.0))
        q = quote_map.get(s_name)
        declared = q.declared_total if q and q.declared_total is not None else None
        computed = q.computed_total if q else 0.0
        vals = [idx, s_name, round(s_score, 1), score_to_risk_level(s_score), declared, computed]
        for col, v in enumerate(vals, 1):
            c = ws1.cell(row=row, column=col, value=v)
            c.font = default_font
            c.border = border
            if idx % 2 == 0 and col != 4:
                c.fill = stripe_fill
            if col == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col == 3:
                c.number_format = "0.0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col == 4:
                _apply_severity_badge(c, str(v))
            elif col in (5, 6):
                if v is not None:
                    c.number_format = "#,##0.00"
                else:
                    c.value = "-"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws1.row_dimensions[row].height = 22
        row += 1

    # Top Suspicious Pairs
    row += 1
    ws1.cell(row=row, column=1, value="重点疑似关联供应商对").font = Font(name="Microsoft YaHei", size=11, bold=True, color="0F172A")
    row += 1
    pair_headers = ["供应商 A", "供应商 B", "关联风险分", "风险等级", "相同单价项", "核心疑点"]
    for col, h in enumerate(pair_headers, 1):
        ws1.cell(row=row, column=col, value=h)
    _style_header_row(ws1, row, len(pair_headers))
    row += 1

    sorted_pairs = sorted(report.pair_summaries, key=lambda p: p.risk_score, reverse=True)
    for idx, p in enumerate(sorted_pairs[:10], 1):
        reasons = "；".join(p.key_reasons) if p.key_reasons else "无明显异常"
        vals = [p.supplier_a, p.supplier_b, round(p.risk_score, 1), normalize_risk_level(p.risk_level), p.exact_price_matches, reasons]
        for col, v in enumerate(vals, 1):
            c = ws1.cell(row=row, column=col, value=v)
            c.font = default_font
            c.border = border
            if idx % 2 == 0 and col != 4:
                c.fill = stripe_fill
            if col == 3:
                c.number_format = "0.0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col == 4:
                _apply_severity_badge(c, str(v))
            elif col == 5:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.row_dimensions[row].height = 24
        row += 1

    ws1.freeze_panes = f"A{sup_header_row + 1}" if sorted_suppliers else "A3"
    _auto_fit_sheet(ws1, min_width=12, max_width=52)

    # ------------------------------------------------------------------
    # Sheet 2: 风险明细与证据
    # ------------------------------------------------------------------
    ws2 = wb.create_sheet("风险明细与证据")
    ws2.views.sheetView[0].showGridLines = True
    row = _add_banner(ws2, "风险明细与取证记录", 8, f"共识别 {len(report.findings)} 条风险线索")
    headers2 = ["编号", "风险类别", "严重程度", "分值影响", "风险标题", "涉及供应商", "详细描述与证据", "核查建议"]
    for col, h in enumerate(headers2, 1):
        ws2.cell(row=row, column=col, value=h)
    _style_header_row(ws2, row, len(headers2))
    ws2.freeze_panes = f"A{row + 1}"
    row += 1

    sorted_findings = sorted(
        report.findings,
        key=lambda f: (_LEVEL_RANK.get(normalize_risk_level(f.severity), 9), -f.score_impact),
    )
    for idx, f in enumerate(sorted_findings, 1):
        ev_text = format_evidence_list(f.evidence)
        desc_full = f.description
        if ev_text != "-":
            desc_full = f"{f.description}\n--- 证据明细 ---\n{ev_text}"
        vals = [
            f.finding_id,
            f.category,
            normalize_risk_level(f.severity),
            round(f.score_impact, 1),
            f.title,
            "、".join(f.involved_suppliers) if f.involved_suppliers else "-",
            desc_full,
            f.recommendation or "-",
        ]
        for col, v in enumerate(vals, 1):
            c = ws2.cell(row=row, column=col, value=v)
            c.font = default_font
            c.border = border
            if idx % 2 == 0 and col != 3:
                c.fill = stripe_fill
            if col == 3:
                _apply_severity_badge(c, str(v))
            elif col == 4:
                c.number_format = "0.0"
                c.alignment = Alignment(horizontal="right", vertical="top")
            else:
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        est_lines = max(2, desc_full.count("\n") + 1)
        ws2.row_dimensions[row].height = min(180, max(26, est_lines * 16))
        row += 1

    _auto_fit_sheet(ws2, min_width=10, max_width=58)

    # ------------------------------------------------------------------
    # Sheet 3: 供应商两两关联矩阵
    # ------------------------------------------------------------------
    ws3 = wb.create_sheet("供应商两两关联矩阵")
    ws3.views.sheetView[0].showGridLines = True
    sup_list = [q.supplier_name for q in report.quotes]
    if not sup_list:
        sup_set = sorted({p.supplier_a for p in report.pair_summaries} | {p.supplier_b for p in report.pair_summaries})
        sup_list = sup_set

    matrix_cols = max(11, len(sup_list) + 1)
    row = _add_banner(ws3, "供应商两两关联矩阵与指标明细", matrix_cols, "上半部分为两两风险分矩阵（0-100），下半部分为详细对比指标")

    # Matrix grid
    pair_lookup: dict[tuple[str, str], PairRiskSummary] = {}
    for p in report.pair_summaries:
        pair_lookup[(p.supplier_a, p.supplier_b)] = p
        pair_lookup[(p.supplier_b, p.supplier_a)] = p

    ws3.cell(row=row, column=1, value="供应商 \\ 供应商")
    for j, s_col in enumerate(sup_list, 2):
        ws3.cell(row=row, column=j, value=s_col)
    _style_header_row(ws3, row, len(sup_list) + 1)
    row += 1

    for s_row in sup_list:
        hdr_c = ws3.cell(row=row, column=1, value=s_row)
        hdr_c.font = bold_font
        hdr_c.fill = PatternFill("solid", fgColor="F1F5F9")
        hdr_c.border = border
        hdr_c.alignment = Alignment(horizontal="left", vertical="center")
        for j, s_col in enumerate(sup_list, 2):
            c = ws3.cell(row=row, column=j)
            c.border = border
            if s_row == s_col:
                c.value = "-"
                c.fill = PatternFill("solid", fgColor="E2E8F0")
                c.font = default_font
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                p = pair_lookup.get((s_row, s_col))
                if p:
                    c.value = round(p.risk_score, 1)
                    c.number_format = "0.0"
                    lvl = normalize_risk_level(p.risk_level)
                    fill_hex, font_hex = _EXCEL_COLORS.get(lvl, ("FFFFFF", "1E293B"))
                    c.fill = PatternFill("solid", fgColor=fill_hex)
                    c.font = Font(name="Microsoft YaHei", size=10, bold=True, color=font_hex)
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.value = 0.0
                    c.font = default_font
                    c.alignment = Alignment(horizontal="center", vertical="center")
        ws3.row_dimensions[row].height = 24
        row += 1

    row += 1
    ws3.cell(row=row, column=1, value="供应商两两对比详细指标").font = Font(name="Microsoft YaHei", size=11, bold=True, color="0F172A")
    row += 1
    detail_headers = [
        "供应商 A",
        "供应商 B",
        "关联风险分",
        "风险等级",
        "共同报价项数",
        "完全一致单价数",
        "价格相关系数",
        "平均比值(B/A)",
        "比值变异系数(CV)",
        "关联线索数",
        "主要疑点原因",
    ]
    for col, h in enumerate(detail_headers, 1):
        ws3.cell(row=row, column=col, value=h)
    _style_header_row(ws3, row, len(detail_headers))
    ws3.freeze_panes = "B4"
    row += 1

    for idx, p in enumerate(sorted_pairs, 1):
        vals = [
            p.supplier_a,
            p.supplier_b,
            round(p.risk_score, 1),
            normalize_risk_level(p.risk_level),
            p.common_items,
            p.exact_price_matches,
            round(p.price_correlation, 4) if p.price_correlation is not None else None,
            round(p.ratio_mean, 4) if p.ratio_mean is not None else None,
            round(p.ratio_cv, 5) if p.ratio_cv is not None else None,
            p.findings_count,
            "；".join(p.key_reasons) if p.key_reasons else "-",
        ]
        for col, v in enumerate(vals, 1):
            c = ws3.cell(row=row, column=col, value=v if v is not None else "-")
            c.font = default_font
            c.border = border
            if idx % 2 == 0 and col != 4:
                c.fill = stripe_fill
            if col == 4:
                _apply_severity_badge(c, str(v))
            elif col in (3, 7, 8, 9) and isinstance(v, (int, float)):
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col in (5, 6, 10):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws3.row_dimensions[row].height = 24
        row += 1

    _auto_fit_sheet(ws3, min_width=11, max_width=48)

    # ------------------------------------------------------------------
    # Sheet 4: 报价对比明细
    # ------------------------------------------------------------------
    ws4 = wb.create_sheet("报价对比明细")
    ws4.views.sheetView[0].showGridLines = True
    s_names, matrix_rows = build_aligned_item_matrix(report.quotes)
    col_count4 = 5 + len(s_names) + 2
    row = _add_banner(
        ws4,
        "分项报价横向对比明细",
        col_count4,
        "黄色高亮表示存在同价雷同或算术校验异常（数量×单价≠合价）",
    )
    headers4 = ["序号", "项目名称", "规格型号", "单位", "数量"] + [f"{s}\n(单价)" for s in s_names] + ["最高/最低比值", "异常标记"]
    for col, h in enumerate(headers4, 1):
        ws4.cell(row=row, column=col, value=h)
    _style_header_row(ws4, row, len(headers4))
    ws4.freeze_panes = f"C{row + 1}"
    row += 1

    anomaly_fill = PatternFill("solid", fgColor=_EXCEL_COLORS["anomaly_bg"])
    anomaly_font = Font(name="Microsoft YaHei", size=10, bold=True, color=_EXCEL_COLORS["anomaly_fg"])

    for idx, mr in enumerate(matrix_rows, 1):
        flags = []
        if mr["has_exact_match"]:
            flags.append("单价完全一致")
        if mr["has_calc_mismatch"]:
            flags.append("算术乘积不符")
        flag_str = " / ".join(flags) if flags else "正常"

        base_vals: list[Any] = [
            idx,
            mr["item_name"],
            mr["spec"] or "-",
            mr["unit"] or "-",
            mr["quantity"],
        ]
        for s_name in s_names:
            base_vals.append(mr["prices"].get(s_name))
        base_vals.append(round(mr["price_spread_ratio"], 4) if mr["price_spread_ratio"] is not None else "-")
        base_vals.append(flag_str)

        # Find exact duplicate price values in this row to highlight specific supplier cells
        price_counts: dict[float, int] = defaultdict(int)
        for s_name in s_names:
            p = mr["prices"].get(s_name)
            if p is not None and p > 0:
                price_counts[round(p, 4)] += 1

        for col, v in enumerate(base_vals, 1):
            c = ws4.cell(row=row, column=col, value=v if v is not None else "-")
            c.font = default_font
            c.border = border
            if idx % 2 == 0:
                c.fill = stripe_fill

            if col == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col == 5:
                if isinstance(v, (int, float)):
                    c.number_format = "#,##0.##"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="center", vertical="center")
            elif 6 <= col < 6 + len(s_names):
                s_name = s_names[col - 6]
                it = mr["items"].get(s_name)
                if isinstance(v, (int, float)):
                    c.number_format = "#,##0.00"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                    if price_counts.get(round(v, 4), 0) >= 2 or (it and it.calc_mismatch):
                        c.fill = anomaly_fill
                        c.font = anomaly_font
                else:
                    c.alignment = Alignment(horizontal="center", vertical="center")
            elif col == 6 + len(s_names):
                if isinstance(v, (int, float)):
                    c.number_format = "0.0000"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="center", vertical="center")
            elif col == len(headers4):
                c.alignment = Alignment(horizontal="center", vertical="center")
                if flags:
                    c.fill = anomaly_fill
                    c.font = anomaly_font
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

        ws4.row_dimensions[row].height = 21
        row += 1

    _auto_fit_sheet(ws4, min_width=10, max_width=40)

    # ------------------------------------------------------------------
    # Sheet 5: 文件元数据取证
    # ------------------------------------------------------------------
    ws5 = wb.create_sheet("文件元数据取证")
    ws5.views.sheetView[0].showGridLines = True
    headers5 = [
        "供应商名称",
        "文件名",
        "工作表",
        "作者 (Author)",
        "最后修改人 (LastModifiedBy)",
        "公司 (Company)",
        "创建时间",
        "修改时间",
        "公式数",
        "硬编码合价数",
        "样式指纹",
        "SHA256 摘要",
    ]
    row = _add_banner(ws5, "报价文件元数据与数字取证", len(headers5), "用于核查文件同源性、批量生成及共同编辑痕迹")
    for col, h in enumerate(headers5, 1):
        ws5.cell(row=row, column=col, value=h)
    _style_header_row(ws5, row, len(headers5))
    ws5.freeze_panes = f"B{row + 1}"
    row += 1

    # Detect shared author / last_modified_by / sha256 to highlight
    author_cnt: dict[str, int] = defaultdict(int)
    mod_cnt: dict[str, int] = defaultdict(int)
    sha_cnt: dict[str, int] = defaultdict(int)
    for q in report.quotes:
        m = q.metadata
        if m.author and m.author.strip():
            author_cnt[m.author.strip().lower()] += 1
        if m.last_modified_by and m.last_modified_by.strip():
            mod_cnt[m.last_modified_by.strip().lower()] += 1
        if m.sha256 and m.sha256.strip():
            sha_cnt[m.sha256.strip().lower()] += 1

    for idx, q in enumerate(report.quotes, 1):
        m = q.metadata
        vals = [
            q.supplier_name,
            m.file_name,
            q.sheet_name or "-",
            m.author or "-",
            m.last_modified_by or "-",
            m.company or "-",
            format_dt(m.created_time),
            format_dt(m.modified_time),
            m.formula_count,
            m.hardcoded_total_count,
            m.style_signature or "-",
            m.sha256 or "-",
        ]
        for col, v in enumerate(vals, 1):
            c = ws5.cell(row=row, column=col, value=v)
            c.font = default_font
            c.border = border
            if idx % 2 == 0:
                c.fill = stripe_fill

            if col == 4 and m.author and author_cnt.get(m.author.strip().lower(), 0) >= 2:
                c.fill = anomaly_fill
                c.font = anomaly_font
            elif col == 5 and m.last_modified_by and mod_cnt.get(m.last_modified_by.strip().lower(), 0) >= 2:
                c.fill = anomaly_fill
                c.font = anomaly_font
            elif col == 12 and m.sha256 and sha_cnt.get(m.sha256.strip().lower(), 0) >= 2:
                c.fill = anomaly_fill
                c.font = anomaly_font

            if col in (9, 10):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws5.row_dimensions[row].height = 22
        row += 1

    _auto_fit_sheet(ws5, min_width=12, max_width=48)

    wb.save(str(out))
    return str(out.resolve())


# ---------------------------------------------------------------------------
# Standalone HTML Exporter
# ---------------------------------------------------------------------------

def _badge_class(level: str) -> str:
    norm = normalize_risk_level(level)
    if norm == "高风险":
        return "badge-high"
    if norm == "中风险":
        return "badge-med"
    return "badge-low"


def _esc(val: Any) -> str:
    return html.escape("" if val is None else str(val))


def export_html_report(report: AnalysisReport, output_path: str) -> str:
    """Export an AnalysisReport to a standalone Chinese HTML visualization report."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    overall_level = normalize_risk_level(report.overall_risk_level)
    high_cnt = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "高风险")
    med_cnt = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "中风险")
    low_cnt = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "低风险")

    quote_map = {q.supplier_name: q for q in report.quotes}
    all_suppliers = list(report.supplier_scores.keys()) or [q.supplier_name for q in report.quotes]
    sorted_suppliers = sorted(
        all_suppliers,
        key=lambda s: report.supplier_scores.get(s, 0.0),
        reverse=True,
    )

    # Supplier Ranking Rows
    supplier_rows_html = []
    for idx, s_name in enumerate(sorted_suppliers, 1):
        s_score = float(report.supplier_scores.get(s_name, 0.0))
        lvl = score_to_risk_level(s_score)
        q = quote_map.get(s_name)
        declared = f"{q.declared_total:,.2f}" if q and q.declared_total is not None else "-"
        computed = f"{q.computed_total:,.2f}" if q else "-"
        bar_color = "#dc2626" if lvl == "高风险" else ("#ea580c" if lvl == "中风险" else "#16a34a")
        supplier_rows_html.append(
            f"<tr>"
            f"<td class='center'>{idx}</td>"
            f"<td><strong>{_esc(s_name)}</strong></td>"
            f"<td><div class='score-bar-wrap'><div class='score-bar' style='width:{min(100, max(2, s_score)):.0f}%;background:{bar_color}'></div><span>{s_score:.1f}</span></div></td>"
            f"<td class='center'><span class='badge {_badge_class(lvl)}'>{lvl}</span></td>"
            f"<td class='num'>{declared}</td>"
            f"<td class='num'>{computed}</td>"
            f"</tr>"
        )

    # Pairwise Matrix
    sup_list = [q.supplier_name for q in report.quotes] or sorted(
        {p.supplier_a for p in report.pair_summaries} | {p.supplier_b for p in report.pair_summaries}
    )
    pair_lookup: dict[tuple[str, str], PairRiskSummary] = {}
    for p in report.pair_summaries:
        pair_lookup[(p.supplier_a, p.supplier_b)] = p
        pair_lookup[(p.supplier_b, p.supplier_a)] = p

    matrix_head_cells = "".join(f"<th>{_esc(s)}</th>" for s in sup_list)
    matrix_body_rows = []
    for s_row in sup_list:
        cells = [f"<th>{_esc(s_row)}</th>"]
        for s_col in sup_list:
            if s_row == s_col:
                cells.append("<td class='diag'>—</td>")
            else:
                p = pair_lookup.get((s_row, s_col))
                if p:
                    lvl = normalize_risk_level(p.risk_level)
                    cls = "cell-high" if lvl == "高风险" else ("cell-med" if lvl == "中风险" else "cell-low")
                    cells.append(
                        f"<td class='{cls}' title='{_esc('；'.join(p.key_reasons))}'>"
                        f"<strong>{p.risk_score:.1f}</strong><br><small>{lvl}</small></td>"
                    )
                else:
                    cells.append("<td class='center'>0.0</td>")
        matrix_body_rows.append("<tr>" + "".join(cells) + "</tr>")

    # Pairwise detail rows
    sorted_pairs = sorted(report.pair_summaries, key=lambda p: p.risk_score, reverse=True)
    pair_detail_rows = []
    for p in sorted_pairs:
        lvl = normalize_risk_level(p.risk_level)
        pair_detail_rows.append(
            f"<tr>"
            f"<td>{_esc(p.supplier_a)}</td>"
            f"<td>{_esc(p.supplier_b)}</td>"
            f"<td class='num'><strong>{p.risk_score:.1f}</strong></td>"
            f"<td class='center'><span class='badge {_badge_class(lvl)}'>{lvl}</span></td>"
            f"<td class='center'>{p.common_items}</td>"
            f"<td class='center'>{p.exact_price_matches}</td>"
            f"<td class='num'>{p.price_correlation:.4f}</td>"
            f"<td class='num'>{f'{p.ratio_mean:.4f}' if p.ratio_mean is not None else '-'}</td>"
            f"<td class='num'>{f'{p.ratio_cv:.5f}' if p.ratio_cv is not None else '-'}</td>"
            f"<td>{_esc('；'.join(p.key_reasons) if p.key_reasons else '-')}</td>"
            f"</tr>"
        )

    # Expandable Findings Cards
    sorted_findings = sorted(
        report.findings,
        key=lambda f: (_LEVEL_RANK.get(normalize_risk_level(f.severity), 9), -f.score_impact),
    )
    findings_html = []
    for f in sorted_findings:
        lvl = normalize_risk_level(f.severity)
        ev_items = []
        for idx, ev in enumerate(f.evidence, 1):
            if isinstance(ev, dict):
                kv = " | ".join(f"<b>{_esc(k)}</b>: {_esc(v)}" for k, v in ev.items())
                ev_items.append(f"<li><span class='ev-idx'>#{idx}</span> {kv}</li>")
            else:
                ev_items.append(f"<li><span class='ev-idx'>#{idx}</span> {_esc(ev)}</li>")
        ev_block = (
            "<ul class='ev-list'>" + "".join(ev_items) + "</ul>"
            if ev_items
            else "<p class='muted'>无额外结构化证据项。</p>"
        )
        sup_tags = "".join(f"<span class='tag'>{_esc(s)}</span>" for s in f.involved_suppliers) or "<span class='muted'>-</span>"
        findings_html.append(
            f"<details class='finding-card' {'open' if lvl == '高风险' else ''}>"
            f"<summary>"
            f"<span class='badge {_badge_class(lvl)}'>{lvl}</span>"
            f"<span class='cat-pill'>{_esc(f.category)}</span>"
            f"<span class='finding-title'>{_esc(f.title)}</span>"
            f"<span class='finding-meta'>影响分 +{f.score_impact:.1f}</span>"
            f"</summary>"
            f"<div class='finding-body'>"
            f"<p><strong>涉及供应商：</strong>{sup_tags}</p>"
            f"<p><strong>风险说明：</strong>{_esc(f.description)}</p>"
            f"<p><strong>核查建议：</strong>{_esc(f.recommendation or '-')}</p>"
            f"<div class='ev-box'><strong>取证详情 ({len(f.evidence)} 条)：</strong>{ev_block}</div>"
            f"</div>"
            f"</details>"
        )

    # Price Matrix Table (cap display columns gracefully, still show all)
    s_names, matrix_rows = build_aligned_item_matrix(report.quotes)
    price_head = "".join(f"<th>{_esc(s)}</th>" for s in s_names)
    price_rows_html = []
    for idx, mr in enumerate(matrix_rows[:200], 1):
        price_counts: dict[float, int] = defaultdict(int)
        for s_name in s_names:
            p = mr["prices"].get(s_name)
            if p is not None and p > 0:
                price_counts[round(p, 4)] += 1
        p_cells = []
        for s_name in s_names:
            p = mr["prices"].get(s_name)
            it = mr["items"].get(s_name)
            if p is None:
                p_cells.append("<td class='center muted'>-</td>")
            else:
                is_anom = price_counts.get(round(p, 4), 0) >= 2 or (it and it.calc_mismatch)
                cls = "num anom-cell" if is_anom else "num"
                p_cells.append(f"<td class='{cls}'>{p:,.2f}</td>")
        flags = []
        if mr["has_exact_match"]:
            flags.append("同价")
        if mr["has_calc_mismatch"]:
            flags.append("乘积异常")
        flag_html = f"<span class='badge badge-med'>{' / '.join(flags)}</span>" if flags else "<span class='muted'>正常</span>"
        price_rows_html.append(
            f"<tr>"
            f"<td class='center'>{idx}</td>"
            f"<td>{_esc(mr['item_name'])}</td>"
            f"<td>{_esc(mr['spec'] or '-')}</td>"
            f"<td class='center'>{_esc(mr['unit'] or '-')}</td>"
            f"<td class='num'>{mr['quantity'] if mr['quantity'] is not None else '-'}</td>"
            f"{''.join(p_cells)}"
            f"<td class='center'>{flag_html}</td>"
            f"</tr>"
        )

    # Metadata rows
    meta_rows_html = []
    for q in report.quotes:
        m = q.metadata
        meta_rows_html.append(
            f"<tr>"
            f"<td><strong>{_esc(q.supplier_name)}</strong></td>"
            f"<td>{_esc(m.file_name)}</td>"
            f"<td>{_esc(m.author or '-')}</td>"
            f"<td>{_esc(m.last_modified_by or '-')}</td>"
            f"<td>{_esc(m.company or '-')}</td>"
            f"<td>{_esc(format_dt(m.created_time))}</td>"
            f"<td>{_esc(format_dt(m.modified_time))}</td>"
            f"<td class='center'>{m.formula_count} / {m.hardcoded_total_count}</td>"
            f"<td class='mono'>{_esc(m.sha256[:16] + '...' if len(m.sha256) > 16 else (m.sha256 or '-'))}</td>"
            f"</tr>"
        )

    html_content = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>围串标风险智能分析报告</title>
<style>
  :root {{
    --bg: #f1f5f9;
    --card: #ffffff;
    --text: #0f172a;
    --muted: #64748b;
    --border: #e2e8f0;
    --primary: #1e3a8a;
    --high-bg: #fee2e2; --high-fg: #b91c1c;
    --med-bg: #ffedd5; --med-fg: #c2410c;
    --low-bg: #dcfce7; --low-fg: #15803d;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0; padding: 24px; background: var(--bg); color: var(--text);
    font-family: "Microsoft YaHei", "PingFang SC", -apple-system, BlinkMacSystemFont, sans-serif;
    line-height: 1.6;
  }}
  .container {{ max-width: 1280px; margin: 0 auto; }}
  .hero {{
    background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
    color: #fff; border-radius: 14px; padding: 24px 28px; margin-bottom: 20px;
    box-shadow: 0 10px 25px rgba(15, 23, 42, 0.14);
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 16px;
  }}
  .hero h1 {{ margin: 0 0 6px 0; font-size: 24px; letter-spacing: 0.5px; }}
  .hero .sub {{ color: #cbd5e1; font-size: 13px; }}
  .hero-score {{
    text-align: center; background: rgba(255,255,255,0.12); border: 1px solid rgba(255,255,255,0.2);
    border-radius: 12px; padding: 12px 22px; min-width: 170px;
  }}
  .hero-score .val {{ font-size: 34px; font-weight: 700; line-height: 1.1; }}
  .cards {{
    display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
    gap: 14px; margin-bottom: 20px;
  }}
  .card {{
    background: var(--card); border-radius: 12px; padding: 16px 18px;
    border: 1px solid var(--border); box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
  }}
  .card .label {{ font-size: 12px; color: var(--muted); margin-bottom: 6px; }}
  .card .metric {{ font-size: 26px; font-weight: 700; }}
  .section {{
    background: var(--card); border-radius: 12px; padding: 20px 22px; margin-bottom: 20px;
    border: 1px solid var(--border); box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
  }}
  .section h2 {{
    margin: 0 0 14px 0; font-size: 17px; color: #0f172a;
    border-left: 4px solid #1d4ed8; padding-left: 10px;
  }}
  .summary-box {{
    background: #f8fafc; border: 1px solid var(--border); border-radius: 8px;
    padding: 14px 16px; white-space: pre-wrap; font-size: 14px;
  }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th, td {{ border: 1px solid var(--border); padding: 8px 10px; text-align: left; }}
  th {{ background: #f1f5f9; font-weight: 600; color: #1e293b; white-space: nowrap; }}
  tr:nth-child(even) td {{ background: #fafcff; }}
  .table-wrap {{ overflow-x: auto; }}
  .center {{ text-align: center; }}
  .num {{ text-align: right; font-variant-numeric: tabular-nums; }}
  .muted {{ color: var(--muted); }}
  .mono {{ font-family: Consolas, monospace; font-size: 12px; }}
  .diag {{ background: #e2e8f0 !important; text-align: center; color: #64748b; }}
  .cell-high {{ background: var(--high-bg) !important; color: var(--high-fg); text-align: center; }}
  .cell-med {{ background: var(--med-bg) !important; color: var(--med-fg); text-align: center; }}
  .cell-low {{ background: var(--low-bg) !important; color: var(--low-fg); text-align: center; }}
  .anom-cell {{ background: #fef3c7 !important; color: #92400e; font-weight: 700; }}
  .badge {{
    display: inline-block; padding: 2px 10px; border-radius: 999px;
    font-size: 12px; font-weight: 700; white-space: nowrap;
  }}
  .badge-high {{ background: var(--high-bg); color: var(--high-fg); }}
  .badge-med {{ background: var(--med-bg); color: var(--med-fg); }}
  .badge-low {{ background: var(--low-bg); color: var(--low-fg); }}
  .score-bar-wrap {{ display: flex; align-items: center; gap: 8px; }}
  .score-bar {{ height: 10px; border-radius: 5px; min-width: 4px; }}
  details.finding-card {{
    border: 1px solid var(--border); border-radius: 10px; margin-bottom: 10px; background: #fff;
  }}
  details.finding-card summary {{
    padding: 12px 14px; cursor: pointer; display: flex; align-items: center; gap: 10px;
    list-style: none; user-select: none; background: #f8fafc; border-radius: 10px;
  }}
  details.finding-card[open] summary {{ border-bottom: 1px solid var(--border); border-radius: 10px 10px 0 0; }}
  .cat-pill {{
    background: #e0e7ff; color: #1e40af; padding: 2px 8px; border-radius: 6px;
    font-size: 12px; font-weight: 600; white-space: nowrap;
  }}
  .finding-title {{ font-weight: 600; flex: 1; }}
  .finding-meta {{ color: var(--muted); font-size: 12px; white-space: nowrap; }}
  .finding-body {{ padding: 12px 16px; font-size: 13.5px; }}
  .finding-body p {{ margin: 6px 0; }}
  .tag {{
    display: inline-block; background: #e2e8f0; color: #0f172a; padding: 1px 8px;
    border-radius: 5px; font-size: 12px; margin-right: 6px;
  }}
  .ev-box {{ background: #f8fafc; border: 1px solid var(--border); border-radius: 8px; padding: 10px 12px; margin-top: 8px; }}
  .ev-list {{ margin: 6px 0 0 0; padding-left: 18px; }}
  .ev-list li {{ margin-bottom: 4px; font-size: 12.5px; }}
  .ev-idx {{ color: #1d4ed8; font-weight: 700; margin-right: 4px; }}
  .footer {{ text-align: center; color: var(--muted); font-size: 12px; margin-top: 24px; }}
</style>
</head>
<body>
<div class="container">
  <div class="hero">
    <div>
      <h1>围串标风险智能分析报告</h1>
      <div class="sub">生成时间：{_esc(format_dt(report.created_at))} &nbsp;|&nbsp; 参与供应商：{report.total_suppliers} 家 &nbsp;|&nbsp; 报价明细项：{report.total_items} 条</div>
    </div>
    <div class="hero-score">
      <div style="font-size:12px;color:#cbd5e1;">综合风险评分</div>
      <div class="val">{report.overall_risk_score:.1f}</div>
      <div style="margin-top:4px;"><span class="badge {_badge_class(overall_level)}">{overall_level}</span></div>
    </div>
  </div>

  <div class="cards">
    <div class="card"><div class="label">参与分析供应商</div><div class="metric">{report.total_suppliers}</div></div>
    <div class="card"><div class="label">高风险线索</div><div class="metric" style="color:#b91c1c;">{high_cnt}</div></div>
    <div class="card"><div class="label">中风险线索</div><div class="metric" style="color:#c2410c;">{med_cnt}</div></div>
    <div class="card"><div class="label">低风险线索</div><div class="metric" style="color:#15803d;">{low_cnt}</div></div>
  </div>

  <div class="section">
    <h2>分析结论摘要</h2>
    <div class="summary-box">{_esc(report.summary_text or '暂无结论摘要。')}</div>
  </div>

  <div class="section">
    <h2>供应商风险评分排名</h2>
    <div class="table-wrap">
      <table>
        <thead><tr><th>排名</th><th>供应商</th><th>风险评分</th><th>风险等级</th><th>申报总价</th><th>计算总价</th></tr></thead>
        <tbody>{''.join(supplier_rows_html) or '<tr><td colspan="6" class="center muted">暂无数据</td></tr>'}</tbody>
      </table>
    </div>
  </div>

  <div class="section">
    <h2>供应商两两关联矩阵</h2>
    <div class="table-wrap">
      <table>
        <thead><tr><th>供应商 \\ 供应商</th>{matrix_head_cells}</tr></thead>
        <tbody>{''.join(matrix_body_rows) or '<tr><td class="center muted">暂无数据</td></tr>'}</tbody>
      </table>
    </div>
    <h3 style="font-size:14px;margin:16px 0 8px 0;">两两对比量化指标</h3>
    <div class="table-wrap">
      <table>
        <thead>
          <tr><th>供应商 A</th><th>供应商 B</th><th>风险分</th><th>等级</th><th>共同项</th><th>同价项</th><th>相关系数</th><th>均比值</th><th>比值CV</th><th>主要疑点</th></tr>
        </thead>
        <tbody>{''.join(pair_detail_rows) or '<tr><td colspan="10" class="center muted">暂无数据</td></tr>'}</tbody>
      </table>
    </div>
  </div>

  <div class="section">
    <h2>风险明细与取证记录（可展开查看证据）</h2>
    {''.join(findings_html) or '<p class="muted">未检测到显著风险线索。</p>'}
  </div>

  <div class="section">
    <h2>分项报价横向对比（高亮为同价雷同或算术异常）</h2>
    <div class="table-wrap">
      <table>
        <thead><tr><th>#</th><th>项目名称</th><th>规格型号</th><th>单位</th><th>数量</th>{price_head}<th>标记</th></tr></thead>
        <tbody>{''.join(price_rows_html) or '<tr><td colspan="7" class="center muted">暂无明细</td></tr>'}</tbody>
      </table>
    </div>
  </div>

  <div class="section">
    <h2>文件元数据取证</h2>
    <div class="table-wrap">
      <table>
        <thead><tr><th>供应商</th><th>文件名</th><th>作者</th><th>最后修改人</th><th>公司</th><th>创建时间</th><th>修改时间</th><th>公式/硬编码</th><th>SHA256</th></tr></thead>
        <tbody>{''.join(meta_rows_html) or '<tr><td colspan="9" class="center muted">暂无数据</td></tr>'}</tbody>
      </table>
    </div>
  </div>

  <div class="footer">围串标风险智能分析系统自动生成 &bull; 仅供招投标审计核查参考，请结合原始标书复核</div>
</div>
</body>
</html>
"""
    out.write_text(html_content, encoding="utf-8")
    return str(out.resolve())