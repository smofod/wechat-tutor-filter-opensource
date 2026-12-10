# -*- coding: utf-8 -*-
"""
纯标准库（零第三方依赖）Excel (.xlsx) 美化导出模块。
自动设置列宽、合理行高、表头深色加粗、斑马纹、细边框、冻结首行与表头自动筛选，
彻底解决 CSV 在 Excel 中打开时列太窄（时间变 ######）、原文换行把行撑成半屏高的问题。
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Sequence
from xml.sax.saxutils import escape as _xml_escape


# XML 1.0 禁止的控制字符（保留 \t \n \r）
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean_xml_text(val: object) -> str:
    s = "" if val is None else str(val)
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = _ILLEGAL_XML_RE.sub("", s)
    return _xml_escape(s)


def _col_letter(idx_1based: int) -> str:
    """1 -> A, 2 -> B, ..., 26 -> Z, 27 -> AA"""
    out = []
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def _estimate_row_height(row: Sequence[str], col_widths: Sequence[float]) -> float:
    """根据每列折行后的行数估算舒适行高（上限 72pt，避免超长原文把单行撑成半屏高）。"""
    max_lines = 1
    for idx, cell in enumerate(row):
        txt = str(cell or "")
        if not txt:
            continue
        w = col_widths[idx] if idx < len(col_widths) else 20.0
        # 中文字符约占 2 个英文字符宽度
        eff_chars_per_line = max(6.0, (w - 2.0) / 1.85)
        lines = 0
        for part in txt.split("\n"):
            lines += max(1, int((len(part) + eff_chars_per_line - 1) // eff_chars_per_line))
        if lines > max_lines:
            max_lines = lines
    # 1 行 24pt，每多 1 行 +15pt，封顶 72pt（约 4~5 行高度，点开编辑栏可看全）
    return float(min(72, max(24, 10 + max_lines * 15)))


def write_styled_xlsx(
    path: str | Path,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    col_widths: Sequence[float],
    center_cols: Sequence[int] = (),
    sheet_name: str = "家教单",
) -> None:
    """将二维数据写成排版美观的标准 .xlsx 文件（兼容 Microsoft Excel 与 WPS）。"""
    out_path = Path(path)
    n_cols = len(headers)
    n_rows = len(rows) + 1
    last_col = _col_letter(n_cols)
    center_set = set(center_cols)

    # 样式索引说明（对应 styles.xml 中 cellXfs 顺序）：
    # 0: 默认
    # 1: 表头（深蓝底 #1E293B + 白字加粗 + 居中 + 细边框）
    # 2: 偶数行-左对齐（白底 + 自动换行 + 垂直居中 + 细边框）
    # 3: 偶数行-居中（白底 + 自动换行 + 居中 + 细边框）
    # 4: 奇数行-左对齐（浅灰底 #F8FAFC + 自动换行 + 垂直居中 + 细边框）
    # 5: 奇数行-居中（浅灰底 #F8FAFC + 自动换行 + 居中 + 细边框）

    # 1. 构建 cols XML
    cols_xml_parts = ["<cols>"]
    for i, w in enumerate(col_widths, start=1):
        cols_xml_parts.append(
            f'<col min="{i}" max="{i}" width="{w:.1f}" customWidth="1"/>'
        )
    cols_xml_parts.append("</cols>")
    cols_xml = "".join(cols_xml_parts)

    # 2. 构建 sheetData XML（全部使用 inlineStr，绝不触发科学计数法或日期变 ######）
    row_xml_parts = ["<sheetData>"]

    # 第 1 行：表头
    hdr_cells = []
    for c_idx, h_txt in enumerate(headers, start=1):
        ref = f"{_col_letter(c_idx)}1"
        hdr_cells.append(
            f'<c r="{ref}" t="inlineStr" s="1"><is><t>{_clean_xml_text(h_txt)}</t></is></c>'
        )
    row_xml_parts.append(
        f'<row r="1" ht="28" customHeight="1">{"".join(hdr_cells)}</row>'
    )

    # 数据行
    for r_offset, row in enumerate(rows):
        r_num = r_offset + 2
        is_alt = (r_offset % 2 == 1)
        ht = _estimate_row_height(row, col_widths)
        cells = []
        for c_idx in range(n_cols):
            val = row[c_idx] if c_idx < len(row) else ""
            ref = f"{_col_letter(c_idx + 1)}{r_num}"
            is_center = c_idx in center_set
            if is_alt:
                s_idx = 5 if is_center else 4
            else:
                s_idx = 3 if is_center else 2
            cells.append(
                f'<c r="{ref}" t="inlineStr" s="{s_idx}"><is><t xml:space="preserve">{_clean_xml_text(val)}</t></is></c>'
            )
        row_xml_parts.append(
            f'<row r="{r_num}" ht="{ht:.1f}" customHeight="1">{"".join(cells)}</row>'
        )
    row_xml_parts.append("</sheetData>")
    sheet_data_xml = "".join(row_xml_parts)

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:{last_col}{n_rows}"/>'
        '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '</sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="24"/>'
        f"{cols_xml}"
        f"{sheet_data_xml}"
        f'<autoFilter ref="A1:{last_col}{n_rows}"/>'
        "</worksheet>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="10"/><color rgb="FF0F172A"/><name val="Microsoft YaHei"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/></font>'
        '</fonts>'
        '<fills count="4">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills>'
        '<borders count="2">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border>'
        '<left style="thin"><color rgb="FFE2E8F0"/></left>'
        '<right style="thin"><color rgb="FFE2E8F0"/></right>'
        '<top style="thin"><color rgb="FFE2E8F0"/></top>'
        '<bottom style="thin"><color rgb="FFE2E8F0"/></bottom>'
        '<diagonal/>'
        '</border>'
        '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="6">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="left" vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
        '</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>'
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>'
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{_clean_xml_text(sheet_name)}" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )

    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
