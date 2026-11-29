"""Comprehensive test suite for Bid Collusion Analyzer."""

from __future__ import annotations

import shutil
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path

import openpyxl

from src.analyzer import analyze_quotes
from src.demo_generator import generate_demo_quotes
from src.excel_reader import (
    UnsupportedExcelFormatError,
    load_quote_file,
    load_quotes,
    scan_excel_files,
)
from src.exporter import export_excel_report, export_html_report
from src.models import (
    AnalysisConfig,
    FileMetadata,
    QuoteItem,
    SupplierQuote,
)


def _inject_app_company(xlsx_path: Path, company: str) -> None:
    """Set Company in docProps/app.xml of an .xlsx file."""
    tmp_path = xlsx_path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/app.xml":
                ns = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
                ET.register_namespace("", ns)
                root = ET.fromstring(data)
                el = root.find(f"{{{ns}}}Company")
                if el is None:
                    el = ET.SubElement(root, f"{{{ns}}}Company")
                el.text = company
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    tmp_path.replace(xlsx_path)


def _make_quote(
    supplier_id: str,
    supplier_name: str,
    prices: list[float],
    *,
    author: str = "",
    last_modified_by: str = "",
    company: str = "",
    created_time: datetime | None = None,
    modified_time: datetime | None = None,
    sha256: str = "",
    style_signature: str = "",
    remarks: dict[int, str] | None = None,
    mismatch_rows: dict[int, float] | None = None,
    hardcoded_rows: set[int] | None = None,
    error_cells: list[str] | None = None,
    item_codes: list[str] | None = None,
    item_names: list[str] | None = None,
    quantities: list[float] | None = None,
) -> SupplierQuote:
    """Build a synthetic SupplierQuote for isolated analyzer tests."""
    remarks = remarks or {}
    mismatch_rows = mismatch_rows or {}
    hardcoded_rows = hardcoded_rows or set()
    qty_list = quantities or [10.0, 5.0, 20.0, 8.0, 12.0, 15.0, 4.0, 6.0, 30.0, 2.0]

    items: list[QuoteItem] = []
    for idx, price in enumerate(prices):
        q = qty_list[idx] if idx < len(qty_list) else 10.0
        code = item_codes[idx] if item_codes and idx < len(item_codes) else f"IT-{idx + 1:03d}"
        name = item_names[idx] if item_names and idx < len(item_names) else f"设备物料{idx + 1}"
        if idx in mismatch_rows:
            total = mismatch_rows[idx]
            mismatch = True
            has_formula = False
            raw_formula = None
        elif idx in hardcoded_rows:
            total = round(q * price, 2) if price is not None else None
            mismatch = False
            has_formula = False
            raw_formula = None
        else:
            total = round(q * price, 2) if price is not None else None
            mismatch = False
            has_formula = True
            raw_formula = f"=F{idx + 5}*G{idx + 5}"

        items.append(
            QuoteItem(
                row_index=idx + 5,
                item_code=code,
                item_name=name,
                spec=f"SPEC-{idx + 1}",
                unit="台",
                quantity=q,
                unit_price=price,
                total_price=total,
                raw_total_formula=raw_formula,
                remark=remarks.get(idx, ""),
                calc_mismatch=mismatch,
                has_formula=has_formula,
            )
        )

    computed = round(sum(i.total_price or 0.0 for i in items), 2)
    hardcoded_cnt = sum(1 for i in items if not i.has_formula and i.total_price is not None)
    formula_cnt = sum(1 for i in items if i.has_formula)

    meta = FileMetadata(
        file_path=f"/tmp/{supplier_id}.xlsx",
        file_name=f"{supplier_name}.xlsx",
        supplier_name=supplier_name,
        author=author,
        last_modified_by=last_modified_by,
        company=company,
        created_time=created_time,
        modified_time=modified_time,
        sha256=sha256 or f"sha_{supplier_id}",
        style_signature=style_signature or f"style_{supplier_id}",
        formula_count=formula_cnt,
        hardcoded_total_count=hardcoded_cnt,
        error_cells=error_cells or [],
    )
    return SupplierQuote(
        supplier_id=supplier_id,
        supplier_name=supplier_name,
        metadata=meta,
        items=items,
        declared_total=computed,
        computed_total=computed,
        sheet_name="报价清单",
    )


class TestExcelReaderAndDemo(unittest.TestCase):
    """Tests for excel_reader (3 modes, metadata, edge cases) and demo_generator."""

    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="bca_test_reader_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_demo_generator_and_multi_file_auto_mode(self) -> None:
        demo_dir = self.tmp_dir / "demo"
        files = generate_demo_quotes(demo_dir)
        self.assertEqual(len(files), 5)
        for fp in files:
            self.assertTrue(Path(fp).exists())

        quotes = load_quotes(files, mode="auto")
        self.assertEqual(len(quotes), 5)
        names = {q.supplier_name for q in quotes}
        self.assertIn("宏达建设工程有限公司", names)
        self.assertIn("盛世物资贸易有限公司", names)
        self.assertIn("鼎盛商贸有限公司", names)

        # Verify metadata & anomaly extraction on colluding files
        by_name = {q.supplier_name: q for q in quotes}
        hongda = by_name["宏达建设工程有限公司"]
        shengshi = by_name["盛世物资贸易有限公司"]
        self.assertEqual(hongda.metadata.author, "张伟")
        self.assertEqual(shengshi.metadata.author, "张伟")
        self.assertEqual(hongda.metadata.company, "宏达联合投标工作组")
        self.assertEqual(shengshi.metadata.company, "宏达联合投标工作组")
        self.assertEqual(hongda.metadata.style_signature, shengshi.metadata.style_signature)
        self.assertGreater(hongda.metadata.formula_count, 0)
        self.assertGreaterEqual(hongda.metadata.hardcoded_total_count, 2)
        self.assertTrue(any(it.calc_mismatch for it in hongda.items))
        self.assertTrue(any(it.calc_mismatch for it in shengshi.items))
        self.assertEqual(len(hongda.items), 10)

    def test_multi_sheet_mode_with_hidden_and_instruction_sheets(self) -> None:
        wb_path = self.tmp_dir / "multi_sheet.xlsx"
        wb = openpyxl.Workbook()

        # Instruction sheet (should be skipped)
        ws_info = wb.active
        ws_info.title = "填写说明"
        ws_info["A1"] = "请各供应商按要求填写"

        # Hidden sheet (should be skipped)
        ws_hidden = wb.create_sheet("隐藏报价表")
        ws_hidden.sheet_state = "hidden"
        ws_hidden.append(["品名", "数量", "单价", "合价"])
        ws_hidden.append(["测试项", 1, 100, 100])

        # Supplier 1 sheet
        ws1 = wb.create_sheet("甲供应商")
        ws1.merge_cells("A1:F1")
        ws1["A1"] = "投标单位：甲科技有限公司"
        ws1.append(["序号", "物料编码", "物料名称", "单位", "数量", "含税单价", "含税合价"])
        ws1.append([1, "M01", "交换机", "台", 5, 1000, "=E3*F3"])
        ws1.append([2, "M02", "网线", "箱", 10, "¥500.00元", 5000])
        ws1.append(["合计", "", "", "", "", "", "=SUM(G3:G4)"])

        # Supplier 2 sheet
        ws2 = wb.create_sheet("乙供应商")
        ws2["A1"] = "投标人：乙贸易有限公司"
        ws2.append(["Item Code", "Description", "Unit", "Qty", "Unit Price", "Total"])
        ws2.append(["M01", "交换机", "台", 5, 1100, 5500])
        ws2.append(["M02", "网线", "箱", 10, 520, 5200])

        wb.properties.creator = "制表人A"
        wb.properties.lastModifiedBy = "修改人B"
        wb.save(wb_path)
        wb.close()
        _inject_app_company(wb_path, "招标中心")

        quotes_auto = load_quote_file(wb_path, mode="auto")
        quotes_explicit = load_quotes(str(wb_path), mode="单文件多Sheet")
        self.assertEqual(len(quotes_auto), 2)
        self.assertEqual(len(quotes_explicit), 2)
        self.assertEqual({q.supplier_name for q in quotes_auto}, {"甲科技有限公司", "乙贸易有限公司"})
        self.assertEqual(quotes_auto[0].metadata.company, "招标中心")
        self.assertEqual(quotes_auto[0].metadata.author, "制表人A")

    def test_summary_table_mode_vertical_and_wide(self) -> None:
        # 1) Vertical supplier-column table
        vert_path = self.tmp_dir / "summary_vertical.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "报价汇总表"
        ws.append(["供应商名称", "物料编码", "品名", "规格", "单位", "数量", "单价", "合价", "备注"])
        ws.append(["供应商A", "C01", "传感器", "S1", "个", 10, 120.5, 1205.0, "现货"])
        ws.append(["供应商A", "C02", "控制器", "K1", "台", 2, 3000.0, 6000.0, ""])
        ws.append(["供应商B", "C01", "传感器", "S1", "个", 10, 125.0, 1250.0, "现货"])
        ws.append(["供应商B", "C02", "控制器", "K1", "台", 2, 3100.0, 6200.0, ""])
        wb.save(vert_path)
        wb.close()

        q_vert = load_quote_file(vert_path, mode="auto")
        self.assertEqual(len(q_vert), 2)
        self.assertEqual(q_vert[0].items[0].unit_price, 120.5)
        self.assertEqual(q_vert[1].items[1].unit_price, 3100.0)

        # 2) Wide horizontal comparison table (merged supplier headers)
        wide_path = self.tmp_dir / "summary_wide.xlsx"
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.title = "横向报价对比表"
        ws2.merge_cells("E1:F1")
        ws2["E1"] = "北方科技"
        ws2.merge_cells("G1:H1")
        ws2["G1"] = "南方实业"
        ws2.append(["序号", "品名", "单位", "数量", "单价", "合价", "单价", "合价"])
        ws2.append([1, "服务器", "台", 2, 20000, 40000, 21000, 42000])
        ws2.append([2, "交换机", "台", 4, 3000, 12000, 3150, 12600])
        wb2.save(wide_path)
        wb2.close()

        q_wide = load_quote_file(wide_path, mode="横向报价对比表")
        self.assertEqual(len(q_wide), 2)
        self.assertEqual({q.supplier_name for q in q_wide}, {"北方科技", "南方实业"})
        by_s = {q.supplier_name: q for q in q_wide}
        self.assertEqual(by_s["北方科技"].computed_total, 52000.0)
        self.assertEqual(by_s["南方实业"].items[1].unit_price, 3150.0)

    def test_malformed_sheets_error_cells_and_legacy_xls(self) -> None:
        # Legacy .xls raises UnsupportedExcelFormatError
        xls_path = self.tmp_dir / "legacy.xls"
        xls_path.write_bytes(b"fake xls")
        with self.assertRaises(UnsupportedExcelFormatError):
            load_quote_file(xls_path)

        # Missing file raises FileNotFoundError
        with self.assertRaises(FileNotFoundError):
            load_quotes([str(self.tmp_dir / "not_exists.xlsx")])

        # Scan skips ~$ lock files
        lock_file = self.tmp_dir / "~$temp.xlsx"
        lock_file.write_bytes(b"lock")
        valid_file = self.tmp_dir / "dirty_quote.xlsx"
        wb = openpyxl.Workbook()
        ws_empty = wb.active
        ws_empty.title = "空白页"
        ws_dirty = wb.create_sheet("报价")
        ws_dirty.append(["无关标题"])
        ws_dirty.append(["品名", "数量", "单价", "合价", "备注"])
        ws_dirty.append(["", "", "", "", ""])  # blank row
        ws_dirty.append(["说明行：以下为不含税参考", None, None, None, None])  # dirty non-numeric row
        ws_dirty.append(["工业网关", 3, 1500, 4600, "含税"])  # calc mismatch (3*1500=4500 != 4600)
        ws_dirty.append(["光纤模块", 10, 200, "#DIV/0!", "异常公式"])
        wb.save(valid_file)
        wb.close()

        scanned = scan_excel_files(self.tmp_dir)
        self.assertNotIn(str(lock_file), scanned)
        self.assertIn(str(valid_file), scanned)

        quotes = load_quote_file(valid_file, mode="multi_file")
        self.assertEqual(len(quotes), 1)
        q = quotes[0]
        self.assertEqual(len(q.items), 2)
        self.assertTrue(q.items[0].calc_mismatch)
        self.assertTrue(any("#DIV/0!" in c for c in q.metadata.error_cells))


class TestCollusionAnalyzer(unittest.TestCase):
    """Tests for all 5 collusion detection dimensions and false-positive guards."""

    def test_demo_quotes_end_to_end_detection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            files = generate_demo_quotes(tmp)
            quotes = load_quotes(files, mode="auto")
            report = analyze_quotes(quotes)

        self.assertEqual(report.total_suppliers, 5)
        self.assertEqual(report.total_items, 10)
        self.assertEqual(report.overall_risk_level, "高风险")
        self.assertGreaterEqual(report.overall_risk_score, 80.0)
        self.assertGreater(report.supplier_scores["宏达建设工程有限公司"], 80.0)
        self.assertGreater(report.supplier_scores["盛世物资贸易有限公司"], 80.0)
        self.assertLess(
            report.supplier_scores["华信智能科技有限公司"],
            report.supplier_scores["宏达建设工程有限公司"],
        )
        self.assertLess(
            report.supplier_scores["瑞通机电设备有限公司"],
            report.supplier_scores["盛世物资贸易有限公司"],
        )

        # Verify top suspicious pair is the two colluding bidders
        top_pair = report.pair_summaries[0]
        self.assertEqual(
            {top_pair.supplier_a, top_pair.supplier_b},
            {"宏达建设工程有限公司", "盛世物资贸易有限公司"},
        )
        self.assertEqual(top_pair.risk_level, "高风险")
        self.assertGreaterEqual(top_pair.exact_price_matches, 2)

    def test_metadata_and_close_timestamps(self) -> None:
        t0 = datetime(2026, 11, 20, 10, 0, 0)
        p_base = [100.0, 200.0, 300.0, 400.0, 500.0]
        q1 = _make_quote(
            "S1", "甲公司", [x * 1.01 for x in p_base],
            author="王某", last_modified_by="李某", company="联合体A",
            created_time=t0, modified_time=t0 + timedelta(minutes=5),
            style_signature="shared_tpl_hash",
        )
        q2 = _make_quote(
            "S2", "乙公司", [x * 1.13 for x in p_base],
            author="王某", last_modified_by="李某", company="联合体A",
            created_time=t0 + timedelta(minutes=8), modified_time=t0 + timedelta(minutes=12),
            style_signature="shared_tpl_hash",
        )
        q3 = _make_quote(
            "S3", "丙公司", [118.0, 189.0, 335.0, 370.0, 540.0],
            author="独立人员", last_modified_by="独立人员", company="丙独立公司",
            created_time=t0 - timedelta(days=3), modified_time=t0 - timedelta(days=2),
            style_signature="other_tpl",
        )
        report = analyze_quotes([q1, q2, q3], AnalysisConfig(timestamp_window_minutes=60))
        titles = " | ".join(f.title for f in report.findings)
        self.assertIn("作者", titles)
        self.assertIn("最后修改人", titles)
        self.assertIn("所属单位", titles)
        self.assertIn("时间戳", titles)
        self.assertIn("样式指纹", titles)

    def test_exact_matches_and_fixed_markup_ratio(self) -> None:
        base = [
            1234.56, 2345.67, 3456.78, 4567.89, 5678.90,
            6789.12, 7890.34, 8901.56, 9123.45, 10234.67,
        ]
        # S2 matches 3 non-round prices exactly and applies 1.05x fixed markup on 7/10 (70%)
        s2_prices = [
            base[0], base[1], base[2],
            *(round(p * 1.05, 2) for p in base[3:]),
        ]
        q1 = _make_quote("S1", "基准方", base, author="A1", company="C1")
        q2 = _make_quote("S2", "跟随方", s2_prices, author="A2", company="C2")
        report = analyze_quotes([q1, q2])

        cats = {f.category for f in report.findings}
        titles = " | ".join(f.title for f in report.findings)
        self.assertIn("报价雷同与规律性比例", cats)
        self.assertIn("完全雷同", titles)
        self.assertIn("固定", titles)
        self.assertGreaterEqual(report.pair_summaries[0].exact_price_matches, 3)

    def test_shared_arithmetic_errors_and_typos(self) -> None:
        prices_a = [400.0, 850.0, 1200.0, 560.0, 920.0]
        prices_b = [430.0, 910.0, 1280.0, 610.0, 990.0]
        # Both make +500 error on item idx 2 (qty=20) and share non-boilerplate typo remark
        q1 = _make_quote(
            "S1", "东海公司", prices_a,
            author="独立1", company="东海",
            remarks={4: "含税专票现扬安装调式费用"},
            mismatch_rows={2: 20 * 1200.0 + 500.0},
        )
        q2 = _make_quote(
            "S2", "西山公司", prices_b,
            author="独立2", company="西山",
            remarks={4: "含税专票现扬安装调式费用"},
            mismatch_rows={2: 20 * 1280.0 + 500.0},
        )
        report = analyze_quotes([q1, q2])
        titles = " | ".join(f.title for f in report.findings)
        self.assertIn("雷同计算错误", titles)
        self.assertIn("异常备注", titles)

    def test_cover_bidding_and_bid_rotation(self) -> None:
        # Cover bidding: S2 consistently ~4% higher on 9/10 items with slight jitter
        base = [500.0, 1200.0, 3400.0, 880.0, 2150.0, 670.0, 4900.0, 1550.0, 920.0, 3100.0]
        mults = [1.038, 1.042, 1.031, 1.045, 1.035, 1.048, 1.033, 1.041, 1.039, 0.99]
        cover = [round(p * m, 2) for p, m in zip(base, mults)]
        q1 = _make_quote("S1", "中标候选人", base, author="甲", company="甲公司")
        q2 = _make_quote("S2", "陪标人", cover, author="乙", company="乙公司")
        report_cover = analyze_quotes([q1, q2])
        self.assertTrue(
            any("陪标" in f.title for f in report_cover.findings),
            f"Expected cover bidding finding, got: {[f.title for f in report_cover.findings]}",
        )

        # Bid rotation: two item groups A-* and B-*, alternating 25% higher/lower
        codes = ["A-01", "A-02", "A-03", "B-01", "B-02", "B-03"]
        rot_a = [1000.0, 2000.0, 1500.0, 1300.0, 2600.0, 1950.0]
        rot_b = [1320.0, 2580.0, 1960.0, 1000.0, 2000.0, 1500.0]
        qa = _make_quote("RA", "轮流方A", rot_a, item_codes=codes, author="X1", company="X1")
        qb = _make_quote("RB", "轮流方B", rot_b, item_codes=codes, author="X2", company="X2")
        report_rot = analyze_quotes([qa, qb])
        self.assertTrue(
            any("轮流低价" in f.title or "分标段" in f.title for f in report_rot.findings),
            f"Expected bid rotation finding, got: {[f.title for f in report_rot.findings]}",
        )

    def test_clean_competitive_bids_low_false_positives(self) -> None:
        t_base = datetime(2026, 11, 10, 9, 0, 0)
        q1 = _make_quote(
            "C1", "独立投标人甲",
            [4720.0, 25800.0, 17950.0, 665.0, 7.6, 595.0, 13450.0, 2380.0],
            author="张三", last_modified_by="张三", company="甲科技",
            created_time=t_base - timedelta(days=3),
            modified_time=t_base - timedelta(days=2, hours=5),
            remarks={0: "含税", 1: "含运费"},
        )
        q2 = _make_quote(
            "C2", "独立投标人乙",
            [5120.0, 24100.0, 19200.0, 620.0, 8.4, 655.0, 12800.0, 2590.0],
            author="李四", last_modified_by="李四", company="乙设备",
            created_time=t_base - timedelta(days=1),
            modified_time=t_base - timedelta(hours=8),
            remarks={0: "含税", 2: "现货"},
        )
        q3 = _make_quote(
            "C3", "独立投标人丙",
            [4890.0, 28300.0, 16800.0, 710.0, 7.2, 610.0, 14600.0, 2240.0],
            author="王五", last_modified_by="王五", company="丙工程",
            created_time=t_base - timedelta(days=5),
            modified_time=t_base - timedelta(days=4),
            remarks={1: "含税"},
        )
        report = analyze_quotes([q1, q2, q3])
        self.assertEqual(report.overall_risk_level, "低风险")
        self.assertLess(report.overall_risk_score, 30.0)
        self.assertEqual([f for f in report.findings if f.severity == "HIGH"], [])

    def test_edge_cases_empty_single_duplicate_items(self) -> None:
        # Empty quotes
        empty_report = analyze_quotes([])
        self.assertEqual(empty_report.total_suppliers, 0)
        self.assertEqual(empty_report.overall_risk_level, "低风险")
        self.assertEqual(empty_report.overall_risk_score, 0.0)

        # Single supplier with >=2 mismatches gets non-zero single score
        single = _make_quote(
            "ONLY", "唯一供应商", [100.0, 200.0],
            mismatch_rows={0: 9999.0, 1: 8888.0},
        )
        single_report = analyze_quotes([single])
        self.assertEqual(single_report.total_suppliers, 1)
        self.assertEqual(single_report.pair_summaries, [])
        self.assertGreater(single_report.supplier_scores["唯一供应商"], 0.0)

        # Duplicate item names + zero/missing prices should not crash
        dup1 = _make_quote(
            "D1", "重复项A", [100.0, 0.0, 200.0],
            item_names=["通用线缆", "通用线缆", "交换机"],
            item_codes=["A1", "A2", "B1"],
        )
        dup2 = _make_quote(
            "D2", "重复项B", [110.0, 0.0, 220.0],
            item_names=["通用线缆", "通用线缆", "交换机"],
            item_codes=["A1", "A2", "B1"],
        )
        dup2.items[1].unit_price = None
        dup2.items[1].total_price = None
        dup_report = analyze_quotes([dup1, dup2])
        self.assertEqual(dup_report.total_suppliers, 2)
        self.assertEqual(dup_report.total_items, 3)


class TestExporter(unittest.TestCase):
    """Tests for export_excel_report and export_html_report."""

    def setUp(self) -> None:
        self.tmp_dir = Path(tempfile.mkdtemp(prefix="bca_test_exp_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_export_excel_and_html_on_demo_report(self) -> None:
        demo_files = generate_demo_quotes(self.tmp_dir / "demo")
        quotes = load_quotes(demo_files, mode="auto")
        report = analyze_quotes(quotes)

        xlsx_path = self.tmp_dir / "out" / "report.xlsx"
        html_path = self.tmp_dir / "out" / "report.html"

        res_xlsx = export_excel_report(report, str(xlsx_path))
        res_html = export_html_report(report, str(html_path))

        self.assertTrue(Path(res_xlsx).is_file())
        self.assertTrue(Path(res_html).is_file())

        # Validate Excel structure
        wb = openpyxl.load_workbook(res_xlsx)
        expected_sheets = [
            "总览摘要",
            "风险明细与证据",
            "供应商两两关联矩阵",
            "报价对比明细",
            "文件元数据取证",
        ]
        self.assertEqual(wb.sheetnames, expected_sheets)
        for sname in expected_sheets:
            ws = wb[sname]
            self.assertGreater(ws.max_row, 2)
            self.assertGreater(ws.max_column, 2)
            self.assertIsNotNone(ws.freeze_panes)
        wb.close()

        # Validate HTML content
        html_text = Path(res_html).read_text(encoding="utf-8")
        self.assertIn("<!DOCTYPE html>", html_text)
        self.assertIn("围串标风险智能分析报告", html_text)
        self.assertIn("宏达建设工程有限公司", html_text)
        self.assertIn("盛世物资贸易有限公司", html_text)
        self.assertIn("高风险", html_text)
        self.assertIn("<details", html_text)

    def test_export_html_escapes_special_characters_and_empty_report(self) -> None:
        q_xss = _make_quote(
            "XSS", "<script>alert('xss')</script>", [100.0, 200.0],
            author="<b>evil</b>",
        )
        rep = analyze_quotes([q_xss])
        html_file = self.tmp_dir / "xss.html"
        xlsx_file = self.tmp_dir / "single.xlsx"

        export_html_report(rep, str(html_file))
        export_excel_report(rep, str(xlsx_file))

        html_text = html_file.read_text(encoding="utf-8")
        self.assertNotIn("<script>alert('xss')</script>", html_text)
        self.assertIn("&lt;script&gt;", html_text)
        self.assertTrue(xlsx_file.is_file())


if __name__ == "__main__":
    unittest.main()