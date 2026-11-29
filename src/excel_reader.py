"""Excel quote reader supporting multi-file, multi-sheet, and summary comparison modes."""

from __future__ import annotations

import ast
import hashlib
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

from src.models import FileMetadata, QuoteItem, SupplierQuote


EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
LEGACY_XLS_EXTENSIONS = {".xls"}
EXCEL_ERROR_TOKENS = {"#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}

MODE_ALIASES = {
    "auto": "auto",
    "自动识别": "auto",
    "multi_file": "multi_file",
    "多文件单供应商": "multi_file",
    "single_supplier": "multi_file",
    "multi_sheet": "multi_sheet",
    "单文件多sheet": "multi_sheet",
    "单文件多表": "multi_sheet",
    "summary_table": "summary_table",
    "横向报价对比表": "summary_table",
    "summary": "summary_table",
    "comparison": "summary_table",
}

FIELD_ALIASES: dict[str, list[str]] = {
    "item_code": [
        "物料编码", "物料编号", "项目编码", "项目编号", "产品编码", "产品编号",
        "商品编码", "商品编号", "物资编码", "物资编号", "设备编码", "货号", "图号",
        "编码", "编号", "itemcode", "materialcode", "productcode", "code", "sku", "partno",
    ],
    "item_name": [
        "物料名称", "项目名称", "货物名称", "设备名称", "材料名称", "产品名称",
        "商品名称", "服务名称", "清单名称", "工程名称", "标的物名称", "品名", "名称",
        "itemname", "materialname", "productname", "description", "item", "name",
    ],
    "spec": [
        "规格型号", "型号规格", "规格及型号", "技术参数", "技术规格", "规格",
        "型号", "参数", "配置", "材质", "specification", "spec", "model",
    ],
    "unit": [
        "计量单位", "计价单位", "单位", "unit", "uom",
    ],
    "quantity": [
        "采购数量", "招标数量", "需求数量", "工程量", "数量", "quantity", "qty",
    ],
    "unit_price": [
        "含税单价", "不含税单价", "未税单价", "投标单价", "报价单价", "综合单价",
        "协议单价", "单价", "unitprice", "price", "rate",
    ],
    "total_price": [
        "含税合价", "含税总价", "不含税合价", "不含税总价", "投标总价", "投标合价",
        "报价金额", "报价合价", "合价", "总价", "金额", "小计",
        "totalprice", "linetotal", "subtotal", "total", "amount",
    ],
    "remark": [
        "备注", "说明", "附注", "remarks", "remark", "notes", "note", "comment",
    ],
    "supplier": [
        "供应商名称", "投标单位", "报价单位", "投标人", "报价人", "供应单位",
        "供应商", "厂商", "suppliername", "supplier", "vendor", "bidder", "company",
    ],
    "row_seq": [
        "序号", "行号", "seq", "no", "index", "sn",
    ],
}

TOTAL_ROW_KEYWORDS = (
    "合计", "总计", "总金额", "投标总价", "报价合计", "报价总计", "总报价",
    "含税总价", "汇总", "grandtotal", "totalamount", "total",
)

SKIP_SHEET_KEYWORDS = ("填写说明", "填表说明", "说明", "目录", "封面", "instructions", "readme")


class UnsupportedExcelFormatError(ValueError):
    """Raised when a legacy or unsupported Excel format (e.g. .xls) is provided."""


def normalize_mode(mode: str) -> str:
    """Normalize parse mode string into canonical internal mode name."""
    key = (mode or "auto").strip().lower()
    if key in MODE_ALIASES:
        return MODE_ALIASES[key]
    for alias, target in MODE_ALIASES.items():
        if alias.lower() == key:
            return target
    raise ValueError(f"Unsupported parse mode: {mode!r}")


def scan_excel_files(folder_path: str | Path) -> list[str]:
    """Recursively scan a folder for Excel files (excluding Office temp lock files)."""
    root = Path(folder_path)
    if not root.exists() or not root.is_dir():
        raise FileNotFoundError(f"Folder not found: {folder_path}")
    files: list[str] = []
    for entry in sorted(root.rglob("*")):
        if not entry.is_file():
            continue
        if entry.name.startswith("~$"):
            continue
        if entry.suffix.lower() in EXCEL_EXTENSIONS | LEGACY_XLS_EXTENSIONS:
            files.append(str(entry))
    return files


def _clean_header_text(value: Any) -> str:
    """Normalize header cell text for fuzzy column matching."""
    if value is None:
        return ""
    text = str(value).strip().lower()
    text = re.sub(r"[\s\r\n\t]+", "", text)
    text = re.sub(r"[（(][^）)]*[）)]", "", text)
    text = re.sub(r"[:：*￥$%/_\\\-.,，。\[\]【】]", "", text)
    return text


def _match_field_name(header_text: Any) -> Optional[str]:
    """Match a raw header string to a canonical QuoteItem field or 'supplier'/'row_seq'."""
    raw = "" if header_text is None else str(header_text).strip().lower()
    cleaned = _clean_header_text(header_text)
    if not cleaned:
        return None

    # Exact match across normalized aliases first
    for field_name, aliases in FIELD_ALIASES.items():
        for alias in aliases:
            if cleaned == _clean_header_text(alias):
                return field_name

    # Substring match ordered by specificity (avoid matching '单价' inside '单位')
    priority_order = [
        "unit_price", "total_price", "quantity", "item_code",
        "item_name", "spec", "unit", "supplier", "remark", "row_seq",
    ]
    for field_name in priority_order:
        for alias in FIELD_ALIASES[field_name]:
            norm_alias = _clean_header_text(alias)
            if len(norm_alias) >= 2 and (norm_alias in cleaned or norm_alias in raw):
                if field_name == "unit" and ("单价" in cleaned or "单位名" in cleaned or "投标单位" in cleaned):
                    continue
                if field_name == "item_name" and any(k in cleaned for k in ("单价", "总价", "合价", "数量", "供应商")):
                    continue
                return field_name
    return None


def _parse_number(value: Any) -> Optional[float]:
    """Convert Excel cell value (numeric or formatted string) into float."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if value != value:  # NaN check
            return None
        return float(value)
    text = str(value).strip()
    if not text or text.startswith("#") or text.startswith("="):
        return None
    # Strip currency symbols, spaces, commas, trailing units like 元/台/个
    cleaned = text.replace(",", "").replace("，", "").replace(" ", "")
    cleaned = re.sub(r"^[¥￥$€£]+", "", cleaned)
    cleaned = re.sub(r"(元|rmb|cny|usd)$", "", cleaned, flags=re.IGNORECASE)
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _is_error_value(value: Any) -> bool:
    """Return True if the cell value represents an Excel formula error."""
    if not isinstance(value, str):
        return False
    upper = value.strip().upper()
    return upper in EXCEL_ERROR_TOKENS or any(upper.startswith(tok) for tok in EXCEL_ERROR_TOKENS)


class _SheetGrid:
    """Helper to resolve merged cells, raw formulas, and cached/evaluated values."""

    def __init__(self, ws_formula: Any, ws_data: Any) -> None:
        self.ws_formula = ws_formula
        self.ws_data = ws_data
        self.title = ws_formula.title
        self.max_row = max(ws_formula.max_row or 1, 1)
        self.max_col = max(ws_formula.max_column or 1, 1)
        self._merged_anchor: dict[tuple[int, int], tuple[int, int]] = {}
        for rng in ws_formula.merged_cells.ranges:
            anchor = (rng.min_row, rng.min_col)
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    self._merged_anchor[(r, c)] = anchor
        self._eval_cache: dict[tuple[int, int], Any] = {}
        self._visiting: set[tuple[int, int]] = set()

    def anchor(self, row: int, col: int) -> tuple[int, int]:
        return self._merged_anchor.get((row, col), (row, col))

    def raw_value(self, row: int, col: int) -> Any:
        ar, ac = self.anchor(row, col)
        return self.ws_formula.cell(ar, ac).value

    def data_value(self, row: int, col: int) -> Any:
        ar, ac = self.anchor(row, col)
        if (ar, ac) in self._eval_cache:
            return self._eval_cache[(ar, ac)]

        cached = self.ws_data.cell(ar, ac).value
        raw = self.ws_formula.cell(ar, ac).value
        if cached is not None:
            self._eval_cache[(ar, ac)] = cached
            return cached

        if isinstance(raw, str) and raw.startswith("="):
            val = self._evaluate_formula(raw, ar, ac)
            self._eval_cache[(ar, ac)] = val
            return val

        self._eval_cache[(ar, ac)] = raw
        return raw

    def _cell_ref_to_value(self, col_letters: str, row_str: str) -> float:
        col_idx = column_index_from_string(col_letters.upper())
        row_idx = int(row_str)
        val = self.data_value(row_idx, col_idx)
        num = _parse_number(val)
        return 0.0 if num is None else num

    def _evaluate_formula(self, formula: str, row: int, col: int) -> Optional[float]:
        """Safely evaluate basic arithmetic, SUM, AVERAGE, and ROUND Excel formulas."""
        if (row, col) in self._visiting:
            return None
        self._visiting.add((row, col))
        try:
            expr = formula.lstrip("=").strip()
            if not expr:
                return None

            # Expand SUM(A1:B2) and AVERAGE(A1:B2)
            def _replace_agg(match: re.Match[str]) -> str:
                func_name = match.group(1).upper()
                c1, r1, c2, r2 = match.group(2), int(match.group(3)), match.group(4), int(match.group(5))
                col1 = column_index_from_string(c1.upper())
                col2 = column_index_from_string(c2.upper())
                vals: list[float] = []
                for rr in range(min(r1, r2), max(r1, r2) + 1):
                    for cc in range(min(col1, col2), max(col1, col2) + 1):
                        v = _parse_number(self.data_value(rr, cc))
                        if v is not None:
                            vals.append(v)
                if func_name == "SUM":
                    return repr(sum(vals))
                if func_name == "AVERAGE":
                    return repr(sum(vals) / len(vals) if vals else 0.0)
                return "0.0"

            expr = re.sub(
                r"\b(SUM|AVERAGE)\s*\(\s*\$?([A-Za-z]{1,3})\$?(\d+)\s*:\s*\$?([A-Za-z]{1,3})\$?(\d+)\s*\)",
                _replace_agg,
                expr,
                flags=re.IGNORECASE,
            )

            # Replace standalone cell references like $D$5 or E12
            def _replace_cell(match: re.Match[str]) -> str:
                return repr(self._cell_ref_to_value(match.group(1), match.group(2)))

            expr = re.sub(r"\$?([A-Za-z]{1,3})\$?(\d+)\b", _replace_cell, expr)
            expr = re.sub(r"\bROUND\s*\(", "round(", expr, flags=re.IGNORECASE)
            expr = expr.replace("^", "**")

            tree = ast.parse(expr, mode="eval")
            return float(self._eval_ast(tree.body))
        except Exception:
            return None
        finally:
            self._visiting.discard((row, col))

    def _eval_ast(self, node: ast.AST) -> float:
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            val = self._eval_ast(node.operand)
            return val if isinstance(node.op, ast.UAdd) else -val
        if isinstance(node, ast.BinOp):
            left = self._eval_ast(node.left)
            right = self._eval_ast(node.right)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            if isinstance(node.op, ast.Div):
                if right == 0:
                    raise ZeroDivisionError("Division by zero in formula")
                return left / right
            if isinstance(node.op, ast.Pow):
                return left ** right
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "round":
            args = [self._eval_ast(a) for a in node.args]
            if len(args) == 1:
                return float(round(args[0]))
            if len(args) == 2:
                return float(round(args[0], int(args[1])))
        raise ValueError("Unsupported formula AST node")


def _compute_sha256(file_path: Path) -> str:
    h = hashlib.sha256()
    with file_path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _extract_zip_docprops(file_path: Path) -> tuple[str, dict[str, Any]]:
    """Extract Company, Application, and custom properties from OOXML ZIP XML."""
    company = ""
    props: dict[str, Any] = {}
    try:
        with zipfile.ZipFile(file_path, "r") as zf:
            names = set(zf.namelist())
            if "docProps/app.xml" in names:
                app_root = ET.fromstring(zf.read("docProps/app.xml"))
                for elem in app_root:
                    tag = elem.tag.split("}")[-1]
                    text = (elem.text or "").strip()
                    if not text:
                        continue
                    if tag == "Company":
                        company = text
                    elif tag in {"Application", "AppVersion", "Template", "TotalTime", "DocSecurity"}:
                        props[tag[0].lower() + tag[1:]] = text

            if "docProps/custom.xml" in names:
                cust_root = ET.fromstring(zf.read("docProps/custom.xml"))
                custom_fields: dict[str, str] = {}
                for prop in cust_root:
                    name = prop.attrib.get("name", "").strip()
                    val = "".join(prop.itertext()).strip()
                    if name and val:
                        custom_fields[name] = val
                if custom_fields:
                    props["custom_xml"] = custom_fields
    except Exception:
        pass
    return company, props


def _compute_style_signature(wb_formula: Any) -> str:
    """Compute a deterministic fingerprint of workbook styles/fonts/layout (excluding values)."""
    parts: list[str] = []
    for sheetname in wb_formula.sheetnames:
        ws = wb_formula[sheetname]
        parts.append(f"S:{ws.sheet_state}")
        max_r = min(ws.max_row or 1, 120)
        max_c = min(ws.max_column or 1, 30)
        for col_idx in range(1, max_c + 1):
            col_letter = get_column_letter(col_idx)
            dim = ws.column_dimensions.get(col_letter)
            if dim and dim.width is not None:
                parts.append(f"W:{col_letter}={round(float(dim.width), 2)}")
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                cell = ws.cell(r, c)
                if not cell.has_style:
                    continue
                font = cell.font
                fill = cell.fill
                border = cell.border
                align = cell.alignment
                f_sig = (
                    f"{font.name}|{font.size}|{font.bold}|{font.italic}|"
                    f"{getattr(font.color, 'rgb', '')}"
                )
                bg_sig = f"{fill.fill_type}|{getattr(fill.fgColor, 'rgb', '')}"
                b_sig = (
                    f"{getattr(border.top, 'style', '')}|"
                    f"{getattr(border.bottom, 'style', '')}|"
                    f"{getattr(border.left, 'style', '')}|"
                    f"{getattr(border.right, 'style', '')}"
                )
                a_sig = f"{align.horizontal}|{align.vertical}|{align.wrap_text}"
                parts.append(f"{r},{c}:{f_sig}/{bg_sig}/{b_sig}/{a_sig}/{cell.number_format}")
    joined = "\n".join(parts).encode("utf-8", errors="ignore")
    return hashlib.sha256(joined).hexdigest()[:24]


def _scan_workbook_stats(wb_formula: Any, wb_data: Any) -> tuple[int, int, list[str]]:
    """Scan workbook sheets for formula counts and Excel error cells."""
    formula_count = 0
    error_cells: list[str] = []
    for sheetname in wb_formula.sheetnames:
        ws_f = wb_formula[sheetname]
        ws_d = wb_data[sheetname]
        max_r = min(ws_f.max_row or 1, 5000)
        max_c = min(ws_f.max_column or 1, 80)
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                raw = ws_f.cell(r, c).value
                cached = ws_d.cell(r, c).value
                if isinstance(raw, str) and raw.startswith("="):
                    formula_count += 1
                for val in (raw, cached):
                    if _is_error_value(val):
                        coord = f"{sheetname}!{get_column_letter(c)}{r}:{str(val).strip()}"
                        if coord not in error_cells:
                            error_cells.append(coord)
                        break
    return formula_count, 0, error_cells


def _extract_file_metadata(file_path: Path, wb_formula: Any, wb_data: Any) -> FileMetadata:
    """Extract comprehensive core_properties, app.xml, style signature, and formula stats."""
    props = wb_formula.properties
    company, zip_props = _extract_zip_docprops(file_path)

    custom_props: dict[str, Any] = dict(zip_props)
    for attr in ("subject", "keywords", "category", "comments", "identifier", "language", "version"):
        val = getattr(props, attr, None)
        if val:
            custom_props[attr] = str(val)

    formula_count, _, error_cells = _scan_workbook_stats(wb_formula, wb_data)
    style_signature = _compute_style_signature(wb_formula)

    return FileMetadata(
        file_path=str(file_path),
        file_name=file_path.name,
        supplier_name="",
        author=(props.creator or "").strip(),
        last_modified_by=(props.lastModifiedBy or "").strip(),
        company=company,
        created_time=props.created if isinstance(props.created, datetime) else None,
        modified_time=props.modified if isinstance(props.modified, datetime) else None,
        title=(props.title or "").strip(),
        revision=str(props.revision).strip() if props.revision is not None else "",
        sha256=_compute_sha256(file_path),
        custom_props=custom_props,
        style_signature=style_signature,
        formula_count=formula_count,
        hardcoded_total_count=0,
        error_cells=error_cells,
    )


def _infer_supplier_name_from_sheet(grid: _SheetGrid, header_row: int, fallback: str) -> str:
    """Look above the header row for an explicit supplier label, else use fallback."""
    max_scan_row = min(header_row - 1, 10)
    for r in range(1, max_scan_row + 1):
        row_texts: list[str] = []
        for c in range(1, min(grid.max_col, 15) + 1):
            val = grid.data_value(r, c)
            if val is not None and str(val).strip():
                row_texts.append(str(val).strip())
        if not row_texts:
            continue
        for idx, text in enumerate(row_texts):
            m = re.search(
                r"(?:供应商名称|投标单位|报价单位|投标人|报价人|供应商|Supplier|Vendor|Bidder)\s*[:：]\s*(.+)",
                text,
                flags=re.IGNORECASE,
            )
            if m and m.group(1).strip():
                return m.group(1).strip()
            if re.fullmatch(
                r"(?:供应商名称|投标单位|报价单位|投标人|报价人|供应商|Supplier|Vendor|Bidder)\s*[:：]?",
                text,
                flags=re.IGNORECASE,
            ) and idx + 1 < len(row_texts):
                candidate = row_texts[idx + 1].strip()
                if candidate:
                    return candidate
    return fallback


def _clean_filename_to_supplier(file_path: Path) -> str:
    """Derive a readable supplier name from a quote filename."""
    stem = file_path.stem
    cleaned = re.sub(r"^(报价单|投标报价|供应商报价|报价表|quote|bid)[_\-\s]*", "", stem, flags=re.IGNORECASE)
    cleaned = re.sub(r"[_\-\s]*(报价单|投标报价|报价表|报价|quote|bid)$", "", cleaned, flags=re.IGNORECASE)
    return cleaned.strip() or stem


def _detect_standard_header(grid: _SheetGrid) -> Optional[tuple[int, dict[str, int]]]:
    """Detect the best single-row item table header and map fields to 1-based column indices."""
    best_row: Optional[int] = None
    best_map: dict[str, int] = {}
    best_score = -1

    scan_rows = min(grid.max_row, 35)
    scan_cols = min(grid.max_col, 40)

    for r in range(1, scan_rows + 1):
        col_map: dict[str, int] = {}
        for c in range(1, scan_cols + 1):
            val = grid.raw_value(r, c)
            if val is None or isinstance(val, (int, float)):
                continue
            field_name = _match_field_name(val)
            if field_name and field_name not in col_map:
                col_map[field_name] = c

        has_item = ("item_name" in col_map) or ("item_code" in col_map)
        has_price = ("unit_price" in col_map) or ("total_price" in col_map)
        score = len(col_map) + (3 if has_item else 0) + (3 if has_price else 0)
        if has_item and has_price and score > best_score:
            best_score = score
            best_row = r
            best_map = col_map

    if best_row is None:
        return None
    return best_row, best_map


def _is_total_row(row_texts: list[str]) -> bool:
    """Return True if row appears to be a grand-total or subtotal summary row."""
    joined = _clean_header_text("".join(row_texts))
    if not joined:
        return False
    return any(kw in joined for kw in TOTAL_ROW_KEYWORDS)


def _check_calc_mismatch(
    quantity: Optional[float],
    unit_price: Optional[float],
    total_price: Optional[float],
) -> bool:
    """Return True when quantity * unit_price materially disagrees with total_price."""
    if quantity is None or unit_price is None or total_price is None:
        return False
    expected = quantity * unit_price
    tolerance = max(0.05, abs(expected) * 0.005)
    return abs(expected - total_price) > tolerance


def _extract_items_from_standard_sheet(
    grid: _SheetGrid,
    header_row: int,
    col_map: dict[str, int],
) -> tuple[list[QuoteItem], Optional[float], int]:
    """Parse QuoteItem rows and declared_total from a standard single-supplier sheet."""
    items: list[QuoteItem] = []
    declared_total: Optional[float] = None
    hardcoded_totals = 0
    max_col = min(grid.max_col, 50)

    for r in range(header_row + 1, grid.max_row + 1):
        row_texts = []
        for c in range(1, max_col + 1):
            v = grid.data_value(r, c)
            if v is not None and str(v).strip():
                row_texts.append(str(v).strip())
        if not row_texts:
            continue

        # Check summary/total row before item parsing
        if _is_total_row(row_texts):
            if "total_price" in col_map:
                tot_val = _parse_number(grid.data_value(r, col_map["total_price"]))
                if tot_val is not None:
                    declared_total = tot_val
                    continue
            # Fallback: take largest numeric value on the total row
            nums = [
                n for n in (_parse_number(grid.data_value(r, c)) for c in range(1, max_col + 1))
                if n is not None
            ]
            if nums:
                declared_total = max(nums)
            continue

        def _get_str(field_key: str) -> str:
            idx = col_map.get(field_key)
            if idx is None:
                return ""
            val = grid.data_value(r, idx)
            return "" if val is None else str(val).strip()

        def _get_num(field_key: str) -> Optional[float]:
            idx = col_map.get(field_key)
            if idx is None:
                return None
            return _parse_number(grid.data_value(r, idx))

        item_code = _get_str("item_code")
        item_name = _get_str("item_name")
        spec = _get_str("spec")
        unit = _get_str("unit")
        remark = _get_str("remark")
        quantity = _get_num("quantity")
        unit_price = _get_num("unit_price")
        total_price = _get_num("total_price")

        # Skip note/footer rows without item identity or prices
        if not item_name and not item_code:
            continue
        if unit_price is None and total_price is None and quantity is None:
            continue

        raw_formula: Optional[str] = None
        has_formula = False
        if "total_price" in col_map:
            raw_tot = grid.raw_value(r, col_map["total_price"])
            if isinstance(raw_tot, str) and raw_tot.startswith("="):
                raw_formula = raw_tot
                has_formula = True
            elif total_price is not None and quantity is not None and unit_price is not None:
                hardcoded_totals += 1

        if total_price is None and quantity is not None and unit_price is not None:
            total_price = round(quantity * unit_price, 4)

        mismatch = _check_calc_mismatch(quantity, unit_price, total_price)

        items.append(
            QuoteItem(
                row_index=r,
                item_code=item_code,
                item_name=item_name or item_code,
                spec=spec,
                unit=unit,
                quantity=quantity,
                unit_price=unit_price,
                total_price=total_price,
                raw_total_formula=raw_formula,
                remark=remark,
                calc_mismatch=mismatch,
                has_formula=has_formula,
            )
        )

    return items, declared_total, hardcoded_totals


def _detect_wide_summary_header(
    grid: _SheetGrid,
) -> Optional[tuple[int, dict[str, int], dict[str, dict[str, int]]]]:
    """
    Detect a horizontal comparison table where columns belong to different suppliers.

    Supports both:
    - Two-row headers (Row r has merged/grouped supplier names; Row r+1 has 单价/合价)
    - Single-row headers (Row r has '<Supplier>_单价', '<Supplier>报价', or supplier names)
    """
    scan_rows = min(grid.max_row, 25)
    scan_cols = min(grid.max_col, 80)

    # 1) Try 2-row grouped header first
    for r in range(1, scan_rows):
        base_cols: dict[str, int] = {}
        supplier_cols: dict[str, dict[str, int]] = {}
        sub_matches = 0

        for c in range(1, scan_cols + 1):
            top_raw = grid.raw_value(r, c)
            sub_raw = grid.raw_value(r + 1, c)
            top_str = "" if top_raw is None else str(top_raw).strip()
            sub_str = "" if sub_raw is None else str(sub_raw).strip()

            sub_field = _match_field_name(sub_str) if sub_str else None
            top_field = _match_field_name(top_str) if top_str else None

            if top_field in {"item_code", "item_name", "spec", "unit", "quantity", "remark", "row_seq"}:
                if top_field not in base_cols:
                    base_cols[top_field] = c
                continue
            if sub_field in {"item_code", "item_name", "spec", "unit", "quantity", "remark", "row_seq"} and not top_str:
                if sub_field not in base_cols:
                    base_cols[sub_field] = c
                continue

            if sub_field in {"unit_price", "total_price"} and top_str and top_field not in base_cols:
                sub_matches += 1
                sup_entry = supplier_cols.setdefault(top_str, {})
                if sub_field not in sup_entry:
                    sup_entry[sub_field] = c

        has_item = ("item_name" in base_cols) or ("item_code" in base_cols)
        if has_item and len(supplier_cols) >= 2 and sub_matches >= 2:
            return r + 1, base_cols, supplier_cols

    # 2) Try 1-row wide comparison header
    non_supplier_attrs = {
        "品牌", "产地", "厂家", "交货期", "货期", "质保期", "税率", "材质", "颜色",
        "brand", "origin", "manufacturer", "delivery", "warranty", "tax", "rate",
    }
    for r in range(1, scan_rows + 1):
        base_cols = {}
        supplier_cols = {}
        explicit_sup_cols = 0
        has_generic_price = False
        for c in range(1, scan_cols + 1):
            raw = grid.raw_value(r, c)
            if raw is None or isinstance(raw, (int, float)):
                continue
            text = str(raw).strip()
            if not text:
                continue

            # Check explicit '<Supplier> - 单价/合价/报价' pattern
            m = re.match(
                r"^(.+?)[_\-\s（(]*(含税单价|不含税单价|单价|含税合价|合价|总价|金额|报价|unit\s*price|total\s*price|price)[）)]*$",
                text,
                flags=re.IGNORECASE,
            )
            if m and m.group(1).strip():
                sup_name = m.group(1).strip(" _-：:")
                metric = m.group(2).lower()
                if _match_field_name(text) in {"item_code", "item_name", "spec", "unit", "quantity", "remark", "row_seq"}:
                    field_name = _match_field_name(text)
                    if field_name and field_name not in base_cols:
                        base_cols[field_name] = c
                    continue
                if sup_name.lower() in {"含税", "不含税", "未税", "投标", "综合", "采购", "unit", "total"}:
                    field_name = _match_field_name(text)
                    if field_name in {"unit_price", "total_price"}:
                        has_generic_price = True
                    elif field_name and field_name not in base_cols:
                        base_cols[field_name] = c
                    continue
                sup_entry = supplier_cols.setdefault(sup_name, {})
                explicit_sup_cols += 1
                if any(k in metric for k in ("合价", "总价", "金额", "total")):
                    sup_entry.setdefault("total_price", c)
                else:
                    sup_entry.setdefault("unit_price", c)
                continue

            field_name = _match_field_name(text)
            if field_name in {"item_code", "item_name", "spec", "unit", "quantity", "remark", "row_seq"}:
                base_cols.setdefault(field_name, c)
            elif field_name in {"unit_price", "total_price"}:
                has_generic_price = True
            elif (
                field_name is None
                and ("item_name" in base_cols or "item_code" in base_cols)
                and _clean_header_text(text) not in non_supplier_attrs
            ):
                # Unknown column after item metadata in a summary table -> likely a supplier name column
                supplier_cols.setdefault(text, {}).setdefault("unit_price", c)

        has_item = ("item_name" in base_cols) or ("item_code" in base_cols)
        if has_item and len(supplier_cols) >= 2 and (explicit_sup_cols >= 2 or not has_generic_price):
            return r, base_cols, supplier_cols

    return None


def _extract_summary_table_quotes(
    grid: _SheetGrid,
    base_meta: FileMetadata,
    start_id: int,
) -> list[SupplierQuote]:
    """Parse either a wide horizontal comparison sheet or a long supplier-column table."""
    # Check Layout B (long table with explicit 'supplier' column) first
    std = _detect_standard_header(grid)
    if std is not None:
        header_row, col_map = std
        if "supplier" in col_map and ("unit_price" in col_map or "total_price" in col_map):
            grouped: dict[str, list[QuoteItem]] = {}
            declared_totals: dict[str, Optional[float]] = {}
            hardcoded_counts: dict[str, int] = {}
            sup_col = col_map["supplier"]

            for r in range(header_row + 1, grid.max_row + 1):
                sup_val = grid.data_value(r, sup_col)
                sup_name = "" if sup_val is None else str(sup_val).strip()
                if not sup_name:
                    continue
                item_name_val = grid.data_value(r, col_map["item_name"]) if "item_name" in col_map else None
                item_code_val = grid.data_value(r, col_map["item_code"]) if "item_code" in col_map else None
                item_name = "" if item_name_val is None else str(item_name_val).strip()
                item_code = "" if item_code_val is None else str(item_code_val).strip()

                if _is_total_row([item_name, item_code]):
                    if "total_price" in col_map:
                        dt = _parse_number(grid.data_value(r, col_map["total_price"]))
                        if dt is not None:
                            declared_totals[sup_name] = dt
                    continue

                if not item_name and not item_code:
                    continue

                qty = _parse_number(grid.data_value(r, col_map["quantity"])) if "quantity" in col_map else None
                up = _parse_number(grid.data_value(r, col_map["unit_price"])) if "unit_price" in col_map else None
                tp = _parse_number(grid.data_value(r, col_map["total_price"])) if "total_price" in col_map else None
                if up is None and tp is None:
                    continue

                raw_formula = None
                has_formula = False
                if "total_price" in col_map:
                    rf = grid.raw_value(r, col_map["total_price"])
                    if isinstance(rf, str) and rf.startswith("="):
                        raw_formula = rf
                        has_formula = True
                    elif tp is not None and qty is not None and up is not None:
                        hardcoded_counts[sup_name] = hardcoded_counts.get(sup_name, 0) + 1

                if tp is None and qty is not None and up is not None:
                    tp = round(qty * up, 4)

                grouped.setdefault(sup_name, []).append(
                    QuoteItem(
                        row_index=r,
                        item_code=item_code,
                        item_name=item_name or item_code,
                        spec=str(grid.data_value(r, col_map["spec"]) or "").strip() if "spec" in col_map else "",
                        unit=str(grid.data_value(r, col_map["unit"]) or "").strip() if "unit" in col_map else "",
                        quantity=qty,
                        unit_price=up,
                        total_price=tp,
                        raw_total_formula=raw_formula,
                        remark=str(grid.data_value(r, col_map["remark"]) or "").strip() if "remark" in col_map else "",
                        calc_mismatch=_check_calc_mismatch(qty, up, tp),
                        has_formula=has_formula,
                    )
                )

            quotes: list[SupplierQuote] = []
            for idx, (sup_name, items) in enumerate(grouped.items()):
                meta = _clone_metadata(base_meta, sup_name, hardcoded_counts.get(sup_name, 0))
                computed = round(sum(i.total_price or 0.0 for i in items), 4)
                quotes.append(
                    SupplierQuote(
                        supplier_id=f"SUP_{start_id + idx:03d}",
                        supplier_name=sup_name,
                        metadata=meta,
                        items=items,
                        declared_total=declared_totals.get(sup_name),
                        computed_total=computed,
                        sheet_name=grid.title,
                    )
                )
            if quotes:
                return quotes

    # Check Layout A (wide horizontal comparison sheet)
    wide = _detect_wide_summary_header(grid)
    if wide is None:
        return []

    data_header_row, base_cols, supplier_cols = wide
    sup_items: dict[str, list[QuoteItem]] = {s: [] for s in supplier_cols}
    sup_declared: dict[str, Optional[float]] = {s: None for s in supplier_cols}
    sup_hardcoded: dict[str, int] = {s: 0 for s in supplier_cols}

    for r in range(data_header_row + 1, grid.max_row + 1):
        row_texts = []
        for c in range(1, min(grid.max_col, 40) + 1):
            v = grid.data_value(r, c)
            if v is not None and str(v).strip():
                row_texts.append(str(v).strip())
        if not row_texts:
            continue

        if _is_total_row(row_texts):
            for sup_name, cols in supplier_cols.items():
                col_idx = cols.get("total_price") or cols.get("unit_price")
                if col_idx is not None:
                    val = _parse_number(grid.data_value(r, col_idx))
                    if val is not None:
                        sup_declared[sup_name] = val
            continue

        item_code = str(grid.data_value(r, base_cols["item_code"]) or "").strip() if "item_code" in base_cols else ""
        item_name = str(grid.data_value(r, base_cols["item_name"]) or "").strip() if "item_name" in base_cols else ""
        if not item_name and not item_code:
            continue

        spec = str(grid.data_value(r, base_cols["spec"]) or "").strip() if "spec" in base_cols else ""
        unit = str(grid.data_value(r, base_cols["unit"]) or "").strip() if "unit" in base_cols else ""
        remark = str(grid.data_value(r, base_cols["remark"]) or "").strip() if "remark" in base_cols else ""
        qty = _parse_number(grid.data_value(r, base_cols["quantity"])) if "quantity" in base_cols else None

        for sup_name, cols in supplier_cols.items():
            up = _parse_number(grid.data_value(r, cols["unit_price"])) if "unit_price" in cols else None
            tp = _parse_number(grid.data_value(r, cols["total_price"])) if "total_price" in cols else None
            if up is None and tp is None:
                continue

            raw_formula = None
            has_formula = False
            if "total_price" in cols:
                rf = grid.raw_value(r, cols["total_price"])
                if isinstance(rf, str) and rf.startswith("="):
                    raw_formula = rf
                    has_formula = True
                elif tp is not None and qty is not None and up is not None:
                    sup_hardcoded[sup_name] += 1

            if tp is None and qty is not None and up is not None:
                tp = round(qty * up, 4)

            sup_items[sup_name].append(
                QuoteItem(
                    row_index=r,
                    item_code=item_code,
                    item_name=item_name or item_code,
                    spec=spec,
                    unit=unit,
                    quantity=qty,
                    unit_price=up,
                    total_price=tp,
                    raw_total_formula=raw_formula,
                    remark=remark,
                    calc_mismatch=_check_calc_mismatch(qty, up, tp),
                    has_formula=has_formula,
                )
            )

    quotes = []
    for idx, (sup_name, items) in enumerate(sup_items.items()):
        if not items:
            continue
        meta = _clone_metadata(base_meta, sup_name, sup_hardcoded[sup_name])
        computed = round(sum(i.total_price or 0.0 for i in items), 4)
        quotes.append(
            SupplierQuote(
                supplier_id=f"SUP_{start_id + idx:03d}",
                supplier_name=sup_name,
                metadata=meta,
                items=items,
                declared_total=sup_declared[sup_name],
                computed_total=computed,
                sheet_name=grid.title,
            )
        )
    return quotes


def _clone_metadata(base: FileMetadata, supplier_name: str, hardcoded_total_count: int) -> FileMetadata:
    """Create a per-supplier FileMetadata copy preserving workbook forensic attributes."""
    return FileMetadata(
        file_path=base.file_path,
        file_name=base.file_name,
        supplier_name=supplier_name,
        author=base.author,
        last_modified_by=base.last_modified_by,
        company=base.company,
        created_time=base.created_time,
        modified_time=base.modified_time,
        title=base.title,
        revision=base.revision,
        sha256=base.sha256,
        custom_props=dict(base.custom_props),
        style_signature=base.style_signature,
        formula_count=base.formula_count,
        hardcoded_total_count=hardcoded_total_count,
        error_cells=list(base.error_cells),
    )


def _open_workbooks(file_path: Path) -> tuple[Any, Any]:
    """Open workbook in both formula and data_only modes, handling .xls gracefully."""
    suffix = file_path.suffix.lower()
    if suffix in LEGACY_XLS_EXTENSIONS:
        raise UnsupportedExcelFormatError(
            f"不支持旧版二进制 .xls 文件 ({file_path.name})，请先在 Excel 中另存为 .xlsx 格式后重试。"
        )
    if suffix not in EXCEL_EXTENSIONS:
        raise UnsupportedExcelFormatError(
            f"不支持的文件格式 ({file_path.name})，仅支持 .xlsx / .xlsm 文件。"
        )
    wb_formula = openpyxl.load_workbook(file_path, data_only=False)
    wb_data = openpyxl.load_workbook(file_path, data_only=True)
    return wb_formula, wb_data


def _parse_single_sheet_quote(
    grid: _SheetGrid,
    base_meta: FileMetadata,
    supplier_id: str,
    fallback_supplier_name: str,
) -> Optional[SupplierQuote]:
    """Parse one standard sheet into a SupplierQuote if an item table header exists."""
    detected = _detect_standard_header(grid)
    if detected is None:
        return None
    header_row, col_map = detected
    items, declared_total, hardcoded_count = _extract_items_from_standard_sheet(grid, header_row, col_map)
    if not items:
        return None

    sup_name = _infer_supplier_name_from_sheet(grid, header_row, fallback_supplier_name)
    meta = _clone_metadata(base_meta, sup_name, hardcoded_count)
    computed_total = round(sum(i.total_price or 0.0 for i in items), 4)
    return SupplierQuote(
        supplier_id=supplier_id,
        supplier_name=sup_name,
        metadata=meta,
        items=items,
        declared_total=declared_total,
        computed_total=computed_total,
        sheet_name=grid.title,
    )


def _detect_effective_mode(paths: list[Path], wb_pairs: list[tuple[Path, Any, Any]]) -> str:
    """Auto-detect the appropriate input mode based on file count and sheet structure."""
    if len(paths) > 1:
        return "multi_file"

    _, wb_f, wb_d = wb_pairs[0]
    visible_sheets = [
        name for name in wb_f.sheetnames
        if wb_f[name].sheet_state == "visible" and not any(k in name.lower() for k in SKIP_SHEET_KEYWORDS)
    ] or list(wb_f.sheetnames)

    # Check if multiple sheets each contain a standard supplier quote table
    standard_sheet_count = 0
    has_summary = False
    for name in visible_sheets:
        grid = _SheetGrid(wb_f[name], wb_d[name])
        std = _detect_standard_header(grid)
        if std is not None and "supplier" in std[1]:
            has_summary = True
        elif _detect_wide_summary_header(grid) is not None:
            has_summary = True
        if std is not None and "supplier" not in std[1]:
            standard_sheet_count += 1

    if standard_sheet_count >= 2:
        return "multi_sheet"
    if has_summary:
        return "summary_table"
    return "multi_file"


def _ensure_unique_supplier_names(quotes: list[SupplierQuote]) -> None:
    """Disambiguate duplicate supplier names so pairwise maps remain collision-free."""
    seen: dict[str, int] = {}
    for q in quotes:
        name = q.supplier_name.strip() or q.supplier_id
        count = seen.get(name, 0) + 1
        seen[name] = count
        if count > 1:
            new_name = f"{name} ({count})"
            q.supplier_name = new_name
            q.metadata.supplier_name = new_name
        else:
            q.supplier_name = name
            q.metadata.supplier_name = name


def load_quotes(paths: list[str] | str, mode: str = "auto") -> list[SupplierQuote]:
    """
    Load supplier quotations from Excel files using auto-detected or explicit mode.

    Args:
        paths: A folder path, single Excel file path, or list of Excel file paths.
        mode: One of 'auto', 'multi_file', 'multi_sheet', 'summary_table'
              (also accepts Chinese UI labels).

    Returns:
        List of parsed SupplierQuote objects.
    """
    canonical_mode = normalize_mode(mode)
    if isinstance(paths, (str, Path)):
        p = Path(paths)
        raw_paths = [Path(x) for x in scan_excel_files(p)] if p.is_dir() else [p]
    else:
        raw_paths = [Path(x) for x in paths]

    file_paths = [p for p in raw_paths if p.exists() and not p.name.startswith("~$")]
    if not file_paths:
        raise FileNotFoundError("未找到可用的 Excel 报价文件。")

    wb_pairs: list[tuple[Path, Any, Any]] = []
    for fp in file_paths:
        wb_f, wb_d = _open_workbooks(fp)
        wb_pairs.append((fp, wb_f, wb_d))

    effective_mode = _detect_effective_mode(file_paths, wb_pairs) if canonical_mode == "auto" else canonical_mode

    quotes: list[SupplierQuote] = []
    next_id = 1

    try:
        if effective_mode == "multi_file":
            for fp, wb_f, wb_d in wb_pairs:
                base_meta = _extract_file_metadata(fp, wb_f, wb_d)
                fallback_name = _clean_filename_to_supplier(fp)
                parsed: Optional[SupplierQuote] = None

                # Prefer visible non-instruction sheets with the most parsed items
                candidates: list[SupplierQuote] = []
                for name in wb_f.sheetnames:
                    ws_f = wb_f[name]
                    if ws_f.sheet_state != "visible":
                        continue
                    grid = _SheetGrid(ws_f, wb_d[name])
                    q = _parse_single_sheet_quote(grid, base_meta, f"SUP_{next_id:03d}", fallback_name)
                    if q is not None:
                        candidates.append(q)

                if candidates:
                    parsed = max(candidates, key=lambda x: len(x.items))
                    quotes.append(parsed)
                    next_id += 1

        elif effective_mode == "multi_sheet":
            for fp, wb_f, wb_d in wb_pairs:
                base_meta = _extract_file_metadata(fp, wb_f, wb_d)
                for name in wb_f.sheetnames:
                    ws_f = wb_f[name]
                    if ws_f.sheet_state != "visible":
                        continue
                    if any(k in name.lower() for k in SKIP_SHEET_KEYWORDS):
                        continue
                    grid = _SheetGrid(ws_f, wb_d[name])
                    q = _parse_single_sheet_quote(grid, base_meta, f"SUP_{next_id:03d}", name.strip())
                    if q is not None:
                        quotes.append(q)
                        next_id += 1

        elif effective_mode == "summary_table":
            for fp, wb_f, wb_d in wb_pairs:
                base_meta = _extract_file_metadata(fp, wb_f, wb_d)
                for name in wb_f.sheetnames:
                    if wb_f[name].sheet_state != "visible":
                        continue
                    grid = _SheetGrid(wb_f[name], wb_d[name])
                    sheet_quotes = _extract_summary_table_quotes(grid, base_meta, next_id)
                    if sheet_quotes:
                        quotes.extend(sheet_quotes)
                        next_id += len(sheet_quotes)
                        break
    finally:
        for _, wb_f, wb_d in wb_pairs:
            try:
                wb_f.close()
            except Exception:
                pass
            try:
                wb_d.close()
            except Exception:
                pass

    _ensure_unique_supplier_names(quotes)
    return quotes


def load_quote_file(path: str | Path, mode: str = "auto") -> list[SupplierQuote]:
    """Convenience wrapper to load quotes from a single workbook path."""
    return load_quotes([str(path)], mode=mode)