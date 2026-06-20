"""
Minimal XLSX writer using only Python standard library (zipfile + xml).
Supports: multiple sheets, cell values (text/number), basic formatting,
merged cells, column widths. No external dependencies required.
"""
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO
import re

class MiniWorkbook:
    def __init__(self, filename):
        self.filename = filename
        self.sheets = []
        self.shared_strings = []
        self.ss_map = {}

    def add_worksheet(self, name):
        ws = MiniWorksheet(name, self)
        self.sheets.append(ws)
        return ws

    def _get_ss_index(self, text):
        if text not in self.ss_map:
            self.ss_map[text] = len(self.shared_strings)
            self.shared_strings.append(text)
        return self.ss_map[text]

    def close(self):
        self._write_file()


    def _write_file(self):
        with zipfile.ZipFile(self.filename, 'w', zipfile.ZIP_DEFLATED) as zf:
            # Generate sheets FIRST to populate shared_strings
            sheet_xmls = []
            for ws in self.sheets:
                sheet_xmls.append(ws._to_xml())
            # Now write everything
            zf.writestr('[Content_Types].xml', self._content_types())
            zf.writestr('_rels/.rels', self._rels())
            zf.writestr('xl/workbook.xml', self._workbook())
            zf.writestr('xl/_rels/workbook.xml.rels', self._wb_rels())
            zf.writestr('xl/styles.xml', self._styles())
            zf.writestr('xl/sharedStrings.xml', self._shared_strings())
            for i, xml_data in enumerate(sheet_xmls):
                zf.writestr(f'xl/worksheets/sheet{i+1}.xml', xml_data)

    def _content_types(self):
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
            '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
        ]
        for i in range(len(self.sheets)):
            parts.append(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        parts.append('</Types>')
        return '\n'.join(parts)


    def _rels(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''

    def _workbook(self):
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
            '<sheets>',
        ]
        for i, ws in enumerate(self.sheets):
            name_esc = ws.name.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')
            parts.append(f'<sheet name="{name_esc}" sheetId="{i+1}" r:id="rId{i+1}"/>')
        parts.append('</sheets></workbook>')
        return '\n'.join(parts)

    def _wb_rels(self):
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        ]
        for i in range(len(self.sheets)):
            parts.append(f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>')
        parts.append(f'<Relationship Id="rId{len(self.sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
        parts.append(f'<Relationship Id="rId{len(self.sheets)+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
        parts.append('</Relationships>')
        return '\n'.join(parts)


    def _styles(self):
        # Define styles: 0=general, 1=bold header (blue bg white text), 2=money, 
        # 3=critical (green bg bold), 4=critical money, 5=title bold large, 6=subtitle
        # 7=text wrap, 8=node blue, 9=node green critical
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1">
<numFmt numFmtId="164" formatCode="$#,##0"/>
</numFmts>
<fonts count="6">
<font><sz val="10"/><name val="Calibri"/></font>
<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
<font><b/><sz val="10"/><name val="Calibri"/></font>
<font><b/><sz val="14"/><name val="Calibri"/></font>
<font><b/><sz val="12"/><name val="Calibri"/></font>
<font><b/><sz val="9"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
</fonts>
<fills count="5">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF70AD47"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFBDD7EE"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="10">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="164" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="0" fontId="5" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
</cellXfs>
</styleSheet>'''


    def _shared_strings(self):
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(self.shared_strings)}" uniqueCount="{len(self.shared_strings)}">',
        ]
        for s in self.shared_strings:
            s_esc = s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            parts.append(f'<si><t>{s_esc}</t></si>')
        parts.append('</sst>')
        return '\n'.join(parts)


def col_letter(col_idx):
    """Convert 0-based column index to Excel letter (0->A, 25->Z, 26->AA)"""
    result = ''
    while True:
        result = chr(65 + col_idx % 26) + result
        col_idx = col_idx // 26 - 1
        if col_idx < 0:
            break
    return result


def cell_ref(row, col):
    """Convert 0-based row,col to Excel cell ref like A1, B2"""
    return f'{col_letter(col)}{row+1}'


# Style constants matching cellXfs indices
S_DEFAULT = 0      # default wrap text
S_HEADER = 1       # bold, blue bg, white text, border, center
S_MONEY = 2        # money format, border, center
S_CRITICAL = 3     # bold, green bg, border, center
S_CRIT_MONEY = 4   # money + green bg bold
S_TITLE = 5        # bold 14pt, center
S_SUBTITLE = 6     # bold 12pt
S_TEXT = 7          # wrap text (same as default but explicit)
S_NODE = 8          # light blue bg, border, center
S_NODE_CRIT = 9     # green bg, white bold, border, center


class MiniWorksheet:
    def __init__(self, name, workbook):
        self.name = name
        self.wb = workbook
        self.cells = {}  # (row, col) -> (value, style_id)
        self.merges = []  # list of "A1:C1" style merge ranges
        self.col_widths = {}  # col_idx -> width

    def write(self, row, col, value, style=S_DEFAULT):
        """Write a value to a cell. row and col are 0-based."""
        self.cells[(row, col)] = (value, style)

    def write_rc(self, row_str, value, style=S_DEFAULT):
        """Write using Excel-style ref like 'A1'"""
        m = re.match(r'([A-Z]+)(\d+)', row_str)
        if m:
            col_s, row_s = m.groups()
            col = 0
            for ch in col_s:
                col = col * 26 + (ord(ch) - 64)
            col -= 1
            row = int(row_s) - 1
            self.cells[(row, col)] = (value, style)

    def merge_range(self, r1, c1, r2, c2, value, style=S_DEFAULT):
        """Merge cells and write value to top-left"""
        ref = f'{cell_ref(r1, c1)}:{cell_ref(r2, c2)}'
        self.merges.append(ref)
        self.cells[(r1, c1)] = (value, style)

    def set_column(self, col_idx, width):
        """Set column width"""
        self.col_widths[col_idx] = width


    def _to_xml(self):
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
        ]

        # Column widths
        if self.col_widths:
            parts.append('<cols>')
            for col_idx in sorted(self.col_widths.keys()):
                w = self.col_widths[col_idx]
                parts.append(f'<col min="{col_idx+1}" max="{col_idx+1}" width="{w}" customWidth="1"/>')
            parts.append('</cols>')

        parts.append('<sheetData>')

        # Group cells by row
        if self.cells:
            rows_data = {}
            for (r, c), (val, style) in self.cells.items():
                if r not in rows_data:
                    rows_data[r] = []
                rows_data[r].append((c, val, style))

            for row_idx in sorted(rows_data.keys()):
                parts.append(f'<row r="{row_idx+1}">')
                for col_idx, val, style in sorted(rows_data[row_idx]):
                    ref = cell_ref(row_idx, col_idx)
                    if val is None or val == '':
                        parts.append(f'<c r="{ref}" s="{style}"/>')
                    elif isinstance(val, (int, float)):
                        parts.append(f'<c r="{ref}" s="{style}"><v>{val}</v></c>')
                    else:
                        # String - use shared strings
                        ss_idx = self.wb._get_ss_index(str(val))
                        parts.append(f'<c r="{ref}" t="s" s="{style}"><v>{ss_idx}</v></c>')
                parts.append('</row>')

        parts.append('</sheetData>')

        # Merge cells
        if self.merges:
            parts.append(f'<mergeCells count="{len(self.merges)}">')
            for m in self.merges:
                parts.append(f'<mergeCell ref="{m}"/>')
            parts.append('</mergeCells>')

        parts.append('</worksheet>')
        return '\n'.join(parts)
