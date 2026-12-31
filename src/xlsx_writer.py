"""零依赖纯标准库 OOXML (.xlsx) 导出器。

生成标准 Excel 2007+ `.xlsx` 文件（兼容 Microsoft Excel / WPS / LibreOffice / 企业微信智能表格）：
- 支持多工作表、冻结首行、表头底色加粗、细边框、自动换行与合理列宽/行高。
- 使用 inlineStr 并保留换行符（xml:space="preserve"），确保多行「拆解任务」粘贴到多维表格不丢换行。
"""

from __future__ import annotations

import math
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

# XML 1.0 非法控制字符过滤（保留 \t \n \r）
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


@dataclass
class SheetColumn:
    header: str
    width: float = 18.0
    align: str = "left"  # left | center | right
    is_number: bool = False


@dataclass
class SheetSpec:
    name: str
    columns: list[SheetColumn]
    rows: list[list[Any]]
    highlight_rows: set[int] = field(default_factory=set)  # 0-based data row indices to tint softly


def _clean_xml_text(text: str) -> str:
    return _ILLEGAL_XML_RE.sub("", text).replace("\r\n", "\n").replace("\r", "\n")


def _col_letter(col_idx_1based: int) -> str:
    result = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def _sanitize_sheet_name(name: str, fallback: str) -> str:
    cleaned = re.sub(r"[:\\/?*\[\]]", "_", name).strip()
    return (cleaned or fallback)[:31]


def _estimate_row_height(row: list[Any], columns: list[SheetColumn]) -> float:
    max_lines = 1
    for idx, val in enumerate(row):
        if val is None:
            continue
        text = str(val)
        if not text:
            continue
        width = columns[idx].width if idx < len(columns) else 20.0
        # 粗估中文全角占 2 个字符宽，单行可容纳约 width * 0.85 个半角字符
        capacity = max(8.0, width * 0.85)
        lines = 0
        for part in text.split("\n"):
            visual_len = sum(2.0 if ord(ch) > 127 else 1.0 for ch in part)
            lines += max(1, int(math.ceil(visual_len / capacity)))
        if lines > max_lines:
            max_lines = lines
    return min(260.0, max(21.0, max_lines * 16.5 + 6.0))


def _build_styles_xml() -> str:
    # Styles index:
    # 0 = default
    # 1 = header (bold, #E8F0FE fill, center, border)
    # 2 = text wrap top-left (border)
    # 3 = text wrap top-center (border)
    # 4 = number top-right (border, 0.000)
    # 5 = highlighted text wrap top-left (#FFF8E1 fill, border)
    # 6 = highlighted text wrap top-center (#FFF8E1 fill, border)
    # 7 = highlighted number top-right (#FFF8E1 fill, border, 0.000)
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="0.000"/>
  </numFmts>
  <fonts count="2">
    <font>
      <sz val="10"/>
      <color rgb="FF1F2329"/>
      <name val="Microsoft YaHei"/>
    </font>
    <font>
      <b/>
      <sz val="10"/>
      <color rgb="FF1F2329"/>
      <name val="Microsoft YaHei"/>
    </font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill>
      <patternFill patternType="solid">
        <fgColor rgb="FFE8F0FE"/>
        <bgColor indexed="64"/>
      </patternFill>
    </fill>
    <fill>
      <patternFill patternType="solid">
        <fgColor rgb="FFFFF8E1"/>
        <bgColor indexed="64"/>
      </patternFill>
    </fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD0D7DE"/></left>
      <right style="thin"><color rgb="FFD0D7DE"/></right>
      <top style="thin"><color rgb="FFD0D7DE"/></top>
      <bottom style="thin"><color rgb="FFD0D7DE"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="left" vertical="top" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="top" wrapText="1"/>
    </xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="top"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="left" vertical="top" wrapText="1"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="top" wrapText="1"/>
    </xf>
    <xf numFmtId="164" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="top"/>
    </xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
"""


def _build_cell_xml(ref: str, value: Any, style_id: int, *, is_number: bool = False) -> str:
    if value is None or value == "":
        return f'<c r="{ref}" s="{style_id}"/>'
    if is_number and isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}" s="{style_id}"><v>{value}</v></c>'
    text = escape(_clean_xml_text(str(value)))
    return f'<c r="{ref}" s="{style_id}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def _build_sheet_xml(spec: SheetSpec, *, is_first: bool) -> str:
    cols_xml_parts: list[str] = []
    for idx, col in enumerate(spec.columns, start=1):
        cols_xml_parts.append(
            f'<col min="{idx}" max="{idx}" width="{col.width:.2f}" customWidth="1"/>'
        )
    cols_block = "<cols>" + "".join(cols_xml_parts) + "</cols>" if cols_xml_parts else ""

    rows_xml_parts: list[str] = []
    # Header row (row 1)
    header_cells = "".join(
        _build_cell_xml(f"{_col_letter(c_idx)}1", col.header, style_id=1)
        for c_idx, col in enumerate(spec.columns, start=1)
    )
    rows_xml_parts.append(f'<row r="1" ht="26" customHeight="1">{header_cells}</row>')

    # Data rows
    for data_idx, row_vals in enumerate(spec.rows):
        excel_row = data_idx + 2
        highlighted = data_idx in spec.highlight_rows
        ht = _estimate_row_height(row_vals, spec.columns)
        cell_parts: list[str] = []
        for c_idx, col in enumerate(spec.columns, start=1):
            val = row_vals[c_idx - 1] if (c_idx - 1) < len(row_vals) else ""
            if col.is_number and isinstance(val, (int, float)) and not isinstance(val, bool):
                style_id = 7 if highlighted else 4
                cell_parts.append(
                    _build_cell_xml(f"{_col_letter(c_idx)}{excel_row}", val, style_id=style_id, is_number=True)
                )
            else:
                if col.align == "center":
                    style_id = 6 if highlighted else 3
                else:
                    style_id = 5 if highlighted else 2
                cell_parts.append(
                    _build_cell_xml(f"{_col_letter(c_idx)}{excel_row}", val, style_id=style_id, is_number=False)
                )
        rows_xml_parts.append(
            f'<row r="{excel_row}" ht="{ht:.1f}" customHeight="1">{"".join(cell_parts)}</row>'
        )

    tab_selected = ' tabSelected="1"' if is_first else ""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetViews>"
        f'<sheetView{tab_selected} workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        "</sheetView>"
        "</sheetViews>"
        '<sheetFormatPr defaultRowHeight="20"/>'
        f"{cols_block}"
        f"<sheetData>{''.join(rows_xml_parts)}</sheetData>"
        "</worksheet>"
    )


def write_xlsx_workbook(output_path: Path, sheets: list[SheetSpec]) -> Path:
    """将一个或多个 SheetSpec 写入标准 .xlsx 文件。"""
    if not sheets:
        raise ValueError("至少需要提供 1 个工作表")

    output_path.parent.mkdir(parents=True, exist_ok=True)

    sheet_overrides: list[str] = []
    wb_sheets: list[str] = []
    wb_rels: list[str] = []

    used_names: set[str] = set()
    normalized_sheets: list[tuple[str, SheetSpec]] = []
    for idx, spec in enumerate(sheets, start=1):
        base = _sanitize_sheet_name(spec.name, f"Sheet{idx}")
        unique = base
        suffix = 2
        while unique in used_names:
            tail = f"_{suffix}"
            unique = base[: 31 - len(tail)] + tail
            suffix += 1
        used_names.add(unique)
        normalized_sheets.append((unique, spec))

        sheet_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        wb_sheets.append(f'<sheet name="{escape(unique)}" sheetId="{idx}" r:id="rId{idx}"/>')
        wb_rels.append(
            f'<Relationship Id="rId{idx}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )

    styles_rid = f"rId{len(normalized_sheets) + 1}"
    wb_rels.append(
        f'<Relationship Id="{styles_rid}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f'{"".join(sheet_overrides)}'
        "</Types>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{"".join(wb_sheets)}</sheets>'
        "</workbook>"
    )

    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'{"".join(wb_rels)}'
        "</Relationships>"
    )

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml.encode("utf-8"))
        zf.writestr("xl/styles.xml", _build_styles_xml().encode("utf-8"))
        for idx, (_name, spec) in enumerate(normalized_sheets, start=1):
            sheet_xml = _build_sheet_xml(spec, is_first=(idx == 1))
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", sheet_xml.encode("utf-8"))

    return output_path
