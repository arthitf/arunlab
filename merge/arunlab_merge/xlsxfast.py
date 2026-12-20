"""เขียนไฟล์ Excel (.xlsx) แบบเร็ว
สร้าง XML ของชีตทีละคอลัมน์ด้วย polars (ไม่วนเขียนทีละช่องใน Python) เร็วกว่าเขียนทีละช่องหลายเท่า
รองรับเท่าที่โปรแกรมใช้: หัวตาราง สีพื้นแถว/ช่อง ตัวเลข วันที่ ความกว้างคอลัมน์ ตรึงแถวแรก ตัวกรอง
ตั้งหน้ากระดาษ A4 แนวนอนพอดีความกว้าง และพิมพ์หัวตารางซ้ำทุกหน้า
ไฟล์ไม่มีข้อมูลแฝงของผู้สร้าง (ไม่มี docProps)
"""
from __future__ import annotations

import datetime as _dt
import zipfile
from dataclasses import dataclass, field
from xml.sax.saxutils import escape as _esc

import polars as pl

CHUNK = 20_000
BGS = [None, "#FDE2E1", "#FFF2CC", "#DCFCE7", "#FFE0B2"]   # 0 ไม่มี, ไม่พบใน B, ไม่พบใน A, เติม, ไม่ตรง
NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' \
     'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
_ILLEGAL = r"[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]"


class Cancelled(Exception):
    pass


@dataclass
class Sheet:
    name: str
    df: pl.DataFrame                      # ชนิดข้อมูลจริง (String / Int / Float / Date / Datetime)
    widths: list[float]
    row_bg: pl.Series | None = None       # ดัชนีสีพื้นของแถว (0-4) ยาวเท่า df
    cell_bg: list[tuple[str, pl.Series, int]] = field(default_factory=list)  # (คอลัมน์, mask, ดัชนีสี)
    header: bool = True                   # แถวแรกเป็นหัวตาราง (ตรึง ตัวกรอง พิมพ์ซ้ำ)
    bold_rows: pl.Series | None = None    # ชีตสรุป: แถวหัวข้อตัวหนา


def col_letter(i: int) -> str:
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _kind(dt) -> int:
    if dt == pl.Date:
        return 1
    if dt == pl.Datetime or isinstance(dt, pl.Datetime):
        return 2
    if dt.is_numeric():
        return 3
    return 0


# ดัชนีรูปแบบช่อง (cellXfs): สีพื้น 5 แบบ × ชนิด 3 แบบ (ข้อความ/ตัวเลข, วันที่, วันเวลา) + หัวตาราง + ตัวหนา
def _xf(bg: int, kind: int) -> int:
    return bg * 3 + (kind if kind in (1, 2) else 0)


XF_HEAD = len(BGS) * 3
XF_BOLD = XF_HEAD + 1


def _styles() -> str:
    fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
    for c in BGS[1:]:
        fills.append(f'<fill><patternFill patternType="solid"><fgColor rgb="FF{c[1:]}"/><bgColor indexed="64"/>'
                     f'</patternFill></fill>')
    fills.append('<fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/><bgColor indexed="64"/>'
                 '</patternFill></fill>')
    head_fill = len(fills) - 1
    xfs = []
    for bi in range(len(BGS)):
        fill = 0 if bi == 0 else bi + 1
        for kind in (0, 1, 2):
            nf = {0: 0, 1: 164, 2: 165}[kind]
            attrs = f'numFmtId="{nf}" fontId="0" fillId="{fill}" borderId="0" xfId="0"'
            if nf:
                attrs += ' applyNumberFormat="1"'
            if fill:
                attrs += ' applyFill="1"'
            xfs.append(f"<xf {attrs}/>")
    xfs.append(f'<xf numFmtId="0" fontId="1" fillId="{head_fill}" borderId="1" xfId="0" applyFont="1" applyFill="1" '
               'applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>')
    xfs.append('<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<numFmts count="2"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/>'
            '<numFmt numFmtId="165" formatCode="dd/mm/yyyy hh:mm:ss"/></numFmts>'
            '<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'
            '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>'
            '<font><b/><sz val="11"/><color rgb="FF0F766E"/><name val="Calibri"/><family val="2"/></font></fonts>'
            f'<fills count="{len(fills)}">{"".join(fills)}</fills>'
            '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
            '<border><left style="thin"><color rgb="FF0B5D57"/></left><right style="thin"><color rgb="FF0B5D57"/></right>'
            '<top style="thin"><color rgb="FF0B5D57"/></top><bottom style="thin"><color rgb="FF0B5D57"/></bottom>'
            '<diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            f'<cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>')


_EPOCH = _dt.date(1899, 12, 30)


def _cell_exprs(df: pl.DataFrame, row_col: str, style_cols: list[str]) -> list[pl.Expr]:
    """นิพจน์ polars ที่สร้าง XML ของแต่ละช่อง (ทีละคอลัมน์ ทุกแถวพร้อมกัน)"""
    out = []
    for ci, c in enumerate(df.columns):
        if c in style_cols or c == row_col:
            continue
        kind = _kind(df.schema[c])
        s_expr = pl.col(f"__s{ci}").cast(pl.String)
        ref = pl.concat_str([pl.lit(f'<c r="{col_letter(ci)}'), pl.col(row_col), pl.lit('" s="'), s_expr])
        if kind == 0:
            v = (pl.col(c).cast(pl.String).str.replace_all(_ILLEGAL, "").str.slice(0, 32767)
                 .str.replace_all("&", "&amp;", literal=True).str.replace_all("<", "&lt;", literal=True)
                 .str.replace_all(">", "&gt;", literal=True))
            body = pl.concat_str([ref, pl.lit('" t="inlineStr"><is><t xml:space="preserve">'), v, pl.lit("</t></is></c>")])
        elif kind == 1:
            v = (pl.col(c).cast(pl.Date) - pl.lit(_EPOCH)).dt.total_days().cast(pl.String)
            body = pl.concat_str([ref, pl.lit('"><v>'), v, pl.lit("</v></c>")])
        elif kind == 2:
            v = ((pl.col(c).cast(pl.Datetime("us")) - pl.lit(_dt.datetime(1899, 12, 30))).dt.total_microseconds()
                 / 86_400_000_000).cast(pl.String)
            body = pl.concat_str([ref, pl.lit('"><v>'), v, pl.lit("</v></c>")])
        else:
            num = pl.col(c).cast(pl.Float64)
            body = pl.when(num.is_finite()).then(
                pl.concat_str([ref, pl.lit('"><v>'), pl.col(c).cast(pl.String), pl.lit("</v></c>")]))
        styled_empty = pl.concat_str([ref, pl.lit('"/>')])
        out.append(pl.when(pl.col(c).is_null() | body.is_null())
                   .then(pl.when(pl.col(f"__s{ci}") > 2).then(styled_empty).otherwise(pl.lit("")))
                   .otherwise(body).alias(f"__x{ci}"))
    return out


def _sheet_xml_parts(sh: Sheet, first: bool, progress, cancel, done_rows: int, total_rows: int):
    df = sh.df
    n, ncol = df.height, df.width
    last = f"{col_letter(max(ncol - 1, 0))}{n + 1}"
    head = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', f"<worksheet {NS}>",
            '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>', f'<dimension ref="A1:{last}"/>',
            '<sheetViews><sheetView workbookViewId="0"' + (' tabSelected="1"' if first else "") + ">"]
    if sh.header:
        head.append('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                    '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>')
    head.append('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>')
    head += [f'<col min="{i + 1}" max="{i + 1}" width="{w:.2f}" customWidth="1"/>' for i, w in enumerate(sh.widths)]
    head.append("</cols><sheetData>")
    if sh.header:
        cells = "".join(f'<c r="{col_letter(i)}1" s="{XF_HEAD}" t="inlineStr"><is><t xml:space="preserve">'
                        f"{_esc(str(c))}</t></is></c>" for i, c in enumerate(df.columns))
        head.append(f'<row r="1" ht="30" customHeight="1">{cells}</row>')
    yield "".join(head)
    if n:
        base = 2 if sh.header else 1
        work = df.with_columns(pl.int_range(base, n + base, eager=False).cast(pl.String).alias("__r"))
        row_bg = sh.row_bg if sh.row_bg is not None else pl.Series([0] * n, dtype=pl.Int32)
        work = work.with_columns(row_bg.cast(pl.Int32).alias("__bg"))
        cell_masks = {}
        for col, mask, bgi in sh.cell_bg:
            if col in df.columns:
                ci = df.columns.index(col)
                cell_masks.setdefault(ci, []).append((mask, bgi))
        for ci, c in enumerate(df.columns):
            kind = _kind(df.schema[c])
            bg = pl.col("__bg")
            for mask, bgi in cell_masks.get(ci, []):
                work = work.with_columns(mask.fill_null(False).alias(f"__m{ci}_{bgi}"))
                bg = pl.when(pl.col(f"__m{ci}_{bgi}")).then(pl.lit(bgi)).otherwise(bg)
            k = kind if kind in (1, 2) else 0
            work = work.with_columns((bg * 3 + k).cast(pl.Int32).alias(f"__s{ci}"))
        if sh.bold_rows is not None:
            work = work.with_columns(pl.when(sh.bold_rows).then(pl.lit(XF_BOLD)).otherwise(pl.col("__s0"))
                                     .cast(pl.Int32).alias("__s0"))
        style_cols = [c for c in work.columns if c.startswith("__")]
        exprs = _cell_exprs(work.select([*df.columns, *style_cols]), "__r", style_cols)
        row_expr = pl.concat_str([pl.lit('<row r="'), pl.col("__r"), pl.lit('">'),
                                  *[pl.col(f"__x{ci}") for ci in range(ncol)], pl.lit("</row>")])
        for start in range(0, n, CHUNK):
            if cancel is not None and cancel():
                raise Cancelled
            part = work.slice(start, CHUNK).with_columns(exprs).select(row_expr.alias("x")).to_series()
            yield "".join(part.to_list())
            if progress:
                progress(min(1.0, (done_rows + start + CHUNK) / max(total_rows, 1)))
    tail = ["</sheetData>"]
    if sh.header:
        tail.append(f'<autoFilter ref="A1:{last}"/>')
    tail.append('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
                '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>')
    yield "".join(tail)


def _qname(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def write(path: str, sheets: list[Sheet], progress=None, cancel=None) -> None:
    total = sum(s.df.height for s in sheets) or 1
    done = 0
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1) as z:
        for i, sh in enumerate(sheets, 1):
            with z.open(f"xl/worksheets/sheet{i}.xml", "w", force_zip64=True) as f:
                for part in _sheet_xml_parts(sh, i == 1, progress, cancel, done, total):
                    f.write(part.encode("utf-8"))
            done += sh.df.height
        z.writestr("xl/styles.xml", _styles())
        names, defined = [], []
        for i, sh in enumerate(sheets, 1):
            names.append(f'<sheet name="{_esc(sh.name, {chr(34): "&quot;"})}" sheetId="{i}" r:id="rId{i}"/>')
            if sh.header:
                last = f"${col_letter(max(sh.df.width - 1, 0))}${sh.df.height + 1}"
                q = _esc(_qname(sh.name))
                defined.append(f'<definedName name="_xlnm._FilterDatabase" localSheetId="{i - 1}" hidden="1">'
                               f"{q}!$A$1:{last}</definedName>")
                defined.append(f'<definedName name="_xlnm.Print_Titles" localSheetId="{i - 1}">{q}!$1:$1</definedName>')
        z.writestr("xl/workbook.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   f"<workbook {NS}><bookViews><workbookView/></bookViews><sheets>{''.join(names)}</sheets>"
                   + (f"<definedNames>{''.join(defined)}</definedNames>" if defined else "") + "</workbook>")
        rels = "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                       f'relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets) + 1))
        rels += (f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                 'relationships/styles" Target="styles.xml"/>')
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>')
        z.writestr("_rels/.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                   'officeDocument" Target="xl/workbook.xml"/></Relationships>')
        ov = "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/'
                     f'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1, len(sheets) + 1))
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                   'spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.'
                   f'spreadsheetml.styles+xml"/>{ov}</Types>')
    if progress:
        progress(1.0)
