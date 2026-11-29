"""Realistic demo supplier quotation generator for collusion analysis testing."""

from __future__ import annotations

import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


BASE_ITEMS: list[dict[str, Any]] = [
    {"code": "EQ-101", "name": "工业级核心交换机", "spec": "24口千兆+4口万兆SFP+", "unit": "台", "qty": 12, "base_price": 4850.0, "remark": "含3年原厂质保"},
    {"code": "EQ-102", "name": "机架式应用服务器", "spec": "双路至强/128G内存/4T NVMe", "unit": "台", "qty": 4, "base_price": 26500.0, "remark": "含上架及系统安装"},
    {"code": "EQ-103", "name": "智能UPS不间断电源", "spec": "20KVA/三进三出/配电池柜", "unit": "套", "qty": 2, "base_price": 18400.0, "remark": "含蓄电池及连接线"},
    {"code": "EQ-104", "name": "六类非屏蔽双绞线", "spec": "305米/箱 阻燃LSZH", "unit": "箱", "qty": 45, "base_price": 680.0, "remark": "国标纯铜线芯"},
    {"code": "EQ-105", "name": "单模室外铠装光缆", "spec": "12芯 GYTA53", "unit": "米", "qty": 1500, "base_price": 7.8, "remark": "含熔接辅材"},
    {"code": "EQ-106", "name": "高清红外枪式摄像机", "spec": "400万像素/POE供电/IP67", "unit": "台", "qty": 36, "base_price": 620.0, "remark": "含支架及防水箱"},
    {"code": "EQ-107", "name": "网络视频录像机NVR", "spec": "64路/8盘位/含48T企业盘", "unit": "台", "qty": 2, "base_price": 13800.0, "remark": "支持RAID5"},
    {"code": "EQ-108", "name": "标准42U网络机柜", "spec": "800*1000*2000mm 冷轧钢", "unit": "台", "qty": 6, "base_price": 2450.0, "remark": "含PDU及散热风扇"},
    {"code": "EQ-109", "name": "热镀锌桥架及配件", "spec": "200*100mm 厚度1.5mm", "unit": "米", "qty": 320, "base_price": 56.0, "remark": "含弯头三通吊杆"},
    {"code": "EQ-110", "name": "系统集成及调试服务", "spec": "整体布线联调与验收文档", "unit": "项", "qty": 1, "base_price": 24000.0, "remark": "含现场培训及验收"},
]


def _set_app_company(xlsx_path: Path, company: str, application: str = "Microsoft Excel") -> None:
    """Inject Company and Application tags into docProps/app.xml inside an .xlsx archive."""
    tmp_path = xlsx_path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/app.xml":
                ns = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
                ET.register_namespace("", ns)
                root = ET.fromstring(data)

                def _upsert(tag_name: str, text_val: str) -> None:
                    el = root.find(f"{{{ns}}}{tag_name}")
                    if el is None:
                        el = ET.SubElement(root, f"{{{ns}}}{tag_name}")
                    el.text = text_val

                _upsert("Company", company)
                _upsert("Application", application)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    tmp_path.replace(xlsx_path)


def _apply_style_profile(ws: Any, profile: str, max_row: int) -> None:
    """Apply distinct or shared visual templates to simulate independent vs shared authoring."""
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if profile == "collusion_template":
        font_name = "微软雅黑"
        header_fill = PatternFill("solid", fgColor="1E3A5F")
        title_color = "1E3A5F"
        zebra_fill = PatternFill("solid", fgColor="F1F5F9")
        widths = [8, 12, 24, 28, 8, 10, 14, 15, 24]
    elif profile == "competitive_blue":
        font_name = "宋体"
        header_fill = PatternFill("solid", fgColor="2563EB")
        title_color = "1D4ED8"
        zebra_fill = PatternFill("solid", fgColor="EFF6FF")
        widths = [7, 13, 22, 26, 7, 9, 13, 14, 22]
    elif profile == "competitive_green":
        font_name = "Arial"
        header_fill = PatternFill("solid", fgColor="0F766E")
        title_color = "115E59"
        zebra_fill = PatternFill("solid", fgColor="F0FDFA")
        widths = [9, 14, 25, 30, 8, 11, 15, 16, 20]
    else:  # cover_bidder
        font_name = "Calibri"
        header_fill = PatternFill("solid", fgColor="475569")
        title_color = "334155"
        zebra_fill = PatternFill("solid", fgColor="F8FAFC")
        widths = [8, 12, 23, 27, 8, 10, 14, 15, 23]

    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws["A1"].font = Font(name=font_name, size=14, bold=True, color=title_color)
    ws["A2"].font = Font(name=font_name, size=10, bold=True, color="334155")

    header_row = 4
    for c in range(1, 10):
        cell = ws.cell(header_row, c)
        cell.font = Font(name=font_name, size=10, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for r in range(header_row + 1, max_row):
        for c in range(1, 10):
            cell = ws.cell(r, c)
            cell.font = Font(name=font_name, size=10)
            cell.border = border
            if r % 2 == 1:
                cell.fill = zebra_fill
            if c in (1, 5):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c in (6, 7, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0.00" if c in (7, 8) else "#,##0"
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Total row styling
    for c in range(1, 10):
        cell = ws.cell(max_row, c)
        cell.font = Font(name=font_name, size=10, bold=True)
        cell.border = border
        if c == 8:
            cell.number_format = "#,##0.00"
            cell.alignment = Alignment(horizontal="right", vertical="center")


def _write_supplier_workbook(
    file_path: Path,
    supplier_name: str,
    author: str,
    last_modified_by: str,
    company: str,
    created_time: datetime,
    modified_time: datetime,
    style_profile: str,
    unit_prices: list[float],
    remarks_override: dict[int, str] | None = None,
    arithmetic_error_rows: dict[int, float] | None = None,
    hardcoded_rows: set[int] | None = None,
) -> Path:
    """Create one formatted supplier quote workbook with realistic formulas and metadata."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "报价清单"

    ws.merge_cells("A1:I1")
    ws["A1"] = "智能化弱电与网络设备采购项目 - 投标报价表"
    ws.merge_cells("A2:I2")
    ws["A2"] = f"投标单位：{supplier_name}"

    headers = ["序号", "物料编码", "品名", "规格型号", "单位", "数量", "含税单价(元)", "含税合价(元)", "备注"]
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(4, c_idx, h)

    start_row = 5
    arithmetic_error_rows = arithmetic_error_rows or {}
    hardcoded_rows = hardcoded_rows or set()
    remarks_override = remarks_override or {}

    for idx, (item, unit_price) in enumerate(zip(BASE_ITEMS, unit_prices), start=0):
        r = start_row + idx
        ws.cell(r, 1, idx + 1)
        ws.cell(r, 2, item["code"])
        ws.cell(r, 3, item["name"])
        ws.cell(r, 4, item["spec"])
        ws.cell(r, 5, item["unit"])
        ws.cell(r, 6, item["qty"])
        ws.cell(r, 7, round(unit_price, 2))

        if idx in arithmetic_error_rows:
            # Intentional arithmetic discrepancy (hardcoded or wrong manual sum)
            ws.cell(r, 8, round(arithmetic_error_rows[idx], 2))
        elif idx in hardcoded_rows:
            ws.cell(r, 8, round(item["qty"] * round(unit_price, 2), 2))
        else:
            ws.cell(r, 8, f"=F{r}*G{r}")

        ws.cell(r, 9, remarks_override.get(idx, item["remark"]))

    total_row = start_row + len(BASE_ITEMS)
    ws.cell(total_row, 1, "合计")
    ws.cell(total_row, 8, f"=SUM(H{start_row}:H{total_row - 1})")

    _apply_style_profile(ws, style_profile, total_row)

    wb.properties.creator = author
    wb.properties.lastModifiedBy = last_modified_by
    wb.properties.created = created_time
    wb.properties.modified = modified_time
    wb.properties.title = f"{supplier_name}报价单"
    wb.properties.revision = "2"

    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    _set_app_company(file_path, company=company)
    return file_path


def generate_demo_quotes(output_dir: str | Path) -> list[str]:
    """
    Generate 5 realistic sample .xlsx supplier quote files into output_dir.

    Includes:
    - 2 normal competitive bidders with independent metadata, styles, and pricing
    - 2 tightly colluding bidders sharing author/company/template, close timestamps,
      ~1.05x fixed markup ratio, exact price matches, identical typo, and identical
      arithmetic error
    - 1 cover bidder (陪标方) systematically ~4% above the colluding leader
    """
    target = Path(output_dir)
    target.mkdir(parents=True, exist_ok=True)
    base_time = datetime(2026, 11, 20, 9, 30, 0)

    # 1) Normal competitive bidder A
    normal_a_prices = [4720.0, 25800.0, 17950.0, 665.0, 7.6, 595.0, 13450.0, 2380.0, 54.5, 22500.0]
    p1 = _write_supplier_workbook(
        file_path=target / "报价单_华信智能科技有限公司.xlsx",
        supplier_name="华信智能科技有限公司",
        author="陈明",
        last_modified_by="陈明",
        company="华信智能科技",
        created_time=base_time - timedelta(days=2, hours=4),
        modified_time=base_time - timedelta(days=2, hours=1),
        style_profile="competitive_blue",
        unit_prices=normal_a_prices,
    )

    # 2) Normal competitive bidder B
    normal_b_prices = [5010.0, 27100.0, 18900.0, 645.0, 8.1, 640.0, 14100.0, 2520.0, 58.0, 21800.0]
    p2 = _write_supplier_workbook(
        file_path=target / "报价单_瑞通机电设备有限公司.xlsx",
        supplier_name="瑞通机电设备有限公司",
        author="林志强",
        last_modified_by="林志强",
        company="瑞通机电设备",
        created_time=base_time - timedelta(days=1, hours=7),
        modified_time=base_time - timedelta(days=1, hours=5),
        style_profile="competitive_green",
        unit_prices=normal_b_prices,
    )

    # 3) Colluding bidder A (leader / base template)
    collude_a_prices = [4900.0, 26800.0, 18500.0, 690.0, 8.0, 630.0, 14000.0, 2480.0, 57.0, 25000.0]
    shared_typo_remarks = {
        9: "含整体联调与现扬验收培训（含税专票调式）",  # Identical typos: 现扬 / 调式
    }
    # Item 5 (qty=36, price=630 -> expected 22680) has an identical +1200 arithmetic mistake (23880)
    collude_a_err = {5: 36 * 630.0 + 1200.0}
    p3 = _write_supplier_workbook(
        file_path=target / "报价单_宏达建设工程有限公司.xlsx",
        supplier_name="宏达建设工程有限公司",
        author="张伟",
        last_modified_by="张伟",
        company="宏达联合投标工作组",
        created_time=base_time,
        modified_time=base_time + timedelta(minutes=8),
        style_profile="collusion_template",
        unit_prices=collude_a_prices,
        remarks_override=shared_typo_remarks,
        arithmetic_error_rows=collude_a_err,
        hardcoded_rows={2, 7},
    )

    # 4) Colluding bidder B (~1.05x fixed markup + 2 exact price matches + shared metadata/template/error/typo)
    collude_b_prices = [
        round(p * 1.05, 2) if idx not in (4, 8) else p
        for idx, p in enumerate(collude_a_prices)
    ]
    # Identical +1200 arithmetic error on the same item index 5
    collude_b_err = {5: round(36 * collude_b_prices[5] + 1200.0, 2)}
    p4 = _write_supplier_workbook(
        file_path=target / "报价单_盛世物资贸易有限公司.xlsx",
        supplier_name="盛世物资贸易有限公司",
        author="张伟",
        last_modified_by="张伟",
        company="宏达联合投标工作组",
        created_time=base_time + timedelta(minutes=11),
        modified_time=base_time + timedelta(minutes=19),
        style_profile="collusion_template",
        unit_prices=collude_b_prices,
        remarks_override=shared_typo_remarks,
        arithmetic_error_rows=collude_b_err,
        hardcoded_rows={2, 7},
    )

    # 5) Cover bidder (陪标方: systematically ~3.5% above collude_a_prices across every item)
    cover_prices = [round(p * 1.035, 2) for p in collude_a_prices]
    p5 = _write_supplier_workbook(
        file_path=target / "报价单_鼎盛商贸有限公司.xlsx",
        supplier_name="鼎盛商贸有限公司",
        author="赵敏",
        last_modified_by="张伟",  # Also touched by same reviewer
        company="鼎盛商贸",
        created_time=base_time + timedelta(minutes=28),
        modified_time=base_time + timedelta(minutes=34),
        style_profile="cover_bidder",
        unit_prices=cover_prices,
    )

    return [str(p1), str(p2), str(p3), str(p4), str(p5)]