#!/usr/bin/env python3
"""Writes tests/xlsb/Fixture.xlsb, a small hand-built Excel Binary Workbook.

The records follow [MS-XLSB] and cover what Excel itself writes but the
Sheets writer does not: RK numbers, inline and rich strings, shared
formulas (PtgExp, BrtShrFmla, PtgRefN), PtgAttrSum and PtgAttrSpace, a
built-in name, a hidden sheet, a tab color and styles with a custom number
format, italic and bold fonts and a solid fill. Run it from the repository
root: python3 tests/xlsb/make_fixture.py
"""
import struct
import zipfile
from pathlib import Path


def rec(kind, body=b""):
    out = bytearray()
    if kind < 128:
        out.append(kind)
    else:
        out += bytes([(kind & 127) | 128, kind >> 7])
    n = len(body)
    while True:
        b = n & 127
        n >>= 7
        if n:
            out.append(b | 128)
        else:
            out.append(b)
            break
    return bytes(out) + body


def wide(s):
    units = s.encode("utf-16-le")
    return struct.pack("<I", len(units) // 2) + units


def u32(*v):
    return struct.pack("<" + "I" * len(v), *v)


def u16(*v):
    return struct.pack("<" + "H" * len(v), *v)


def cell(col, style=0):
    return u32(col, style)


def col_rel(c, row_rel=True, col_rel=True):
    return c | (0x4000 if col_rel else 0) | (0x8000 if row_rel else 0)


def ref(row, c, cls=0x40, row_rel=True, colr=True):
    return bytes([0x04 | cls]) + u32(row) + u16(col_rel(c, row_rel, colr))


def area(r1, r2, c1, c2, cls=0x20):
    return bytes([0x05 | cls]) + u32(r1, r2) + u16(col_rel(c1), col_rel(c2))


def formula(rgce, rgcb=b""):
    return u32(len(rgce)) + rgce + u32(len(rgcb)) + rgcb


def color_rgb(r, g, b):
    return bytes([0x05, 0]) + u16(0) + bytes([r, g, b, 255])


def color_theme(i):
    return bytes([0x06, i]) + u16(0) + bytes(4)


def font(name, height=220, italic=False, bold=False):
    return (u16(height, 2 if italic else 0, 700 if bold else 400, 0) + bytes([0, 2, 0, 0])
            + color_theme(1) + bytes([2]) + wide(name))


def fill(kind, fore=bytes(8)):
    return u32(kind) + fore + bytes([0x02, 64, 0, 0, 0, 0, 0, 0]) + u32(0) + bytes(40) + u32(0)


def xf(parent, fmt, font_id, fill_id, atr):
    return u16(parent, fmt, font_id, fill_id, 0) + bytes([0, 0]) + u16(0x1010) + bytes([atr, 0])


def rk_int(n):
    return (n << 2) | 2


def sheet1(strings):
    out = bytearray(rec(129))
    out += rec(147, bytes([0xC1, 0x04, 0x00]) + color_rgb(0x11, 0x22, 0x33) + u32(0xFFFFFFFF, 0xFFFFFFFF) + wide("Sheet1"))
    out += rec(148, u32(0, 5, 0, 3))
    out += rec(390) + rec(60, u32(1, 1, 20 * 256, 0) + u16(2)) + rec(391)
    out += rec(145)

    def row(r, height=None):
        flags = 0x20 if height else 0
        return rec(0, u32(r, 0) + u16(height * 20 if height else 300) + bytes([0, flags, 0]) + u32(1, 0, 3))

    # Row 1: an RK integer, an RK decimal (x100), a real, a shared string.
    out += row(0)
    out += rec(2, cell(0, 1) + u32(rk_int(10)))
    out += rec(2, cell(1) + u32((1234 << 2) | 3))
    out += rec(5, cell(2, 2) + struct.pack("<d", 0.1))
    out += rec(7, cell(3, 3) + u32(strings.index("Shared")))
    # Row 2: inline text, rich text, a boolean and an error.
    out += row(1, 30)
    out += rec(6, cell(0) + wide("Inline"))
    out += rec(62, cell(1) + bytes([1]) + wide("Rich") + u32(1) + u16(0, 1))
    out += rec(4, cell(2) + bytes([1]))
    out += rec(3, cell(3) + bytes([0x07]))
    # Row 3: =SUM(A1:C1) through PtgAttrSum with a PtgAttrSpace, and
    # =A1&" items" as a string result.
    out += row(2)
    sum_rgce = bytes([0x19, 0x40, 0, 1]) + area(0, 0, 0, 2) + bytes([0x19, 0x10]) + u16(0)
    out += rec(9, cell(0) + struct.pack("<d", 22.44) + u16(0) + formula(sum_rgce))
    text_rgce = ref(0, 0) + bytes([0x17]) + u16(6) + " items".encode("utf-16-le") + bytes([0x08])
    out += rec(8, cell(1) + wide("10 items") + u16(0) + formula(text_rgce))
    # =A1>5 and =1/0 as boolean and error results.
    out += rec(10, cell(2) + bytes([1]) + u16(0) + formula(ref(0, 0) + bytes([0x1E]) + u16(5) + bytes([0x0D])))
    out += rec(11, cell(3) + bytes([0x07]) + u16(0) + formula(bytes([0x1E]) + u16(1) + bytes([0x1E]) + u16(0) + bytes([0x06])))
    # Rows 4 to 6: A4:A6 share =B4*2, a PtgRefN one column to the right.
    shared = bytes([0x4C]) + u32(0) + u16(col_rel(1)) + bytes([0x1E]) + u16(2) + bytes([0x05])
    for r in (3, 4, 5):
        out += row(r)
        value = [28.0, 10.0, 12.0][r - 3]
        out += rec(9, cell(0) + struct.pack("<d", value) + u16(0) + formula(bytes([0x01]) + u32(3)))
        if r == 3:
            out += rec(427, u32(3, 5, 0, 0) + formula(shared))
            # =Rate*2 through the workbook name and =Hidden!A1+1 through an XTI.
            out += rec(9, cell(1) + struct.pack("<d", 14.0) + u16(0) + formula(bytes([0x43]) + u32(2) + bytes([0x1E]) + u16(2) + bytes([0x05])))
            out += rec(9, cell(2) + struct.pack("<d", 8.0) + u16(0) + formula(bytes([0x5A]) + u16(1) + u32(0) + u16(0xC000) + bytes([0x1E]) + u16(1) + bytes([0x03])))
        else:
            out += rec(2, cell(1) + u32(rk_int(r + 1)))
    out += rec(146)
    out += rec(177, u32(1)) + rec(176, u32(1, 1, 2, 3)) + rec(178)
    out += rec(476, struct.pack("<6d", 0.7, 0.7, 0.75, 0.75, 0.3, 0.3))
    out += rec(130)
    return bytes(out)


def sheet2():
    out = bytearray(rec(129))
    out += rec(145)
    out += rec(0, u32(0, 0) + u16(300) + bytes([0, 0, 0]) + u32(1, 0, 0))
    out += rec(2, cell(0) + u32(rk_int(7)))
    out += rec(146)
    out += rec(130)
    return bytes(out)


def workbook():
    out = bytearray(rec(131))
    out += rec(128, bytes(16) + wide("xl") + wide("7") + wide("7") + wide("24430"))
    out += rec(153, u32(0, 0) + wide("ThisWorkbook"))
    out += rec(135) + rec(158, u32(0, 0, 28800, 17600, 600, 0, 0) + bytes([0x78])) + rec(136)
    out += rec(143)
    out += rec(156, u32(0, 1) + wide("rId1") + wide("Sheet1"))
    out += rec(156, u32(1, 2) + wide("rId2") + wide("Hidden"))
    out += rec(144)
    # XTI 0 is Sheet1 and XTI 1 is Hidden, both in this workbook.
    out += rec(353) + rec(357) + rec(362, u32(2, 0, 0, 0, 0, 1, 1)) + rec(354)
    # Print_Area is built in and stored without its _xlnm. prefix.
    print_area = bytes([0x3B]) + u16(0) + u32(0, 5) + u16(0, 3)
    out += rec(39, u32(0x20) + bytes([0]) + u32(0) + wide("Print_Area") + formula(print_area) + u32(0xFFFFFFFF))
    rate = bytes([0x3A]) + u16(1) + u32(0) + u16(0)
    out += rec(39, u32(0) + bytes([0]) + u32(0xFFFFFFFF) + wide("Rate") + formula(rate) + u32(0xFFFFFFFF))
    out += rec(132)
    return bytes(out)


def styles():
    out = bytearray(rec(278))
    out += rec(615, u32(1)) + rec(44, u16(164) + wide("0.000")) + rec(616)
    out += rec(611, u32(3)) + rec(43, font("Calibri")) + rec(43, font("Calibri", italic=True)) + rec(43, font("Calibri", bold=True)) + rec(612)
    out += rec(603, u32(3)) + rec(45, fill(0)) + rec(45, fill(17)) + rec(45, fill(1, color_rgb(0xFF, 0xED, 0xCB))) + rec(604)
    out += rec(613, u32(1)) + rec(46, bytes(51)) + rec(614)
    out += rec(626, u32(1)) + rec(47, xf(0xFFFF, 0, 0, 0, 0)) + rec(627)
    out += rec(617, u32(4))
    out += rec(47, xf(0, 0, 0, 0, 0))
    out += rec(47, xf(0, 164, 0, 0, 1))
    out += rec(47, xf(0, 0, 1, 0, 2))
    out += rec(47, xf(0, 0, 2, 2, 18))
    out += rec(618)
    out += rec(619, u32(1)) + rec(48, u32(0) + u16(1) + bytes([0, 0]) + wide("Normal")) + rec(620)
    out += rec(505, u32(0)) + rec(506)
    out += rec(279)
    return bytes(out)


def main():
    strings = ["Shared"]
    sst = rec(159, u32(1, 1)) + b"".join(rec(19, bytes([0]) + wide(s)) for s in strings) + rec(160)
    ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    start = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    parts = {
        "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.bin" ContentType="application/vnd.ms-excel.worksheet"/>'
        '<Override PartName="/xl/worksheets/sheet2.bin" ContentType="application/vnd.ms-excel.worksheet"/>'
        '<Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/>'
        '<Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>'
        '</Types>',
        "_rels/.rels": start + f'<Relationship Id="rId1" Type="{ns}/officeDocument" Target="xl/workbook.bin"/></Relationships>',
        "xl/_rels/workbook.bin.rels": start
        + f'<Relationship Id="rId1" Type="{ns}/worksheet" Target="worksheets/sheet1.bin"/>'
        + f'<Relationship Id="rId2" Type="{ns}/worksheet" Target="worksheets/sheet2.bin"/>'
        + f'<Relationship Id="rId3" Type="{ns}/styles" Target="styles.bin"/>'
        + f'<Relationship Id="rId4" Type="{ns}/sharedStrings" Target="sharedStrings.bin"/></Relationships>',
        "xl/workbook.bin": workbook(),
        "xl/worksheets/sheet1.bin": sheet1(strings),
        "xl/worksheets/sheet2.bin": sheet2(),
        "xl/styles.bin": styles(),
        "xl/sharedStrings.bin": sst,
    }
    target = Path(__file__).with_name("Fixture.xlsb")
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, (2024, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data)
    print(target)


if __name__ == "__main__":
    main()
