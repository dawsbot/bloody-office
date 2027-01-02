"""Build the Excel 97-2003 (.xls) fixtures in tests/xls.

Every byte is written here from the [MS-XLS] BIFF8 and [MS-CFB] layouts,
independently of the Sheets reader and writer, so the fixtures test one
against the other. The cached formula results are worked out by hand and
have not been recalculated in desktop Excel.

Usage: python3 scripts/xls-fixtures.py tests/xls
"""
import struct
import sys
from pathlib import Path

CONTINUE = 0x003C


def rec(kind, data=b''):
    assert len(data) <= 8224, hex(kind)
    return struct.pack('<HH', kind, len(data)) + data


def short_string(text):
    """ShortXLUnicodeString: 8-bit count, flags, characters."""
    try:
        return struct.pack('<BB', len(text), 0) + text.encode('latin-1')
    except UnicodeEncodeError:
        return struct.pack('<BB', len(text), 1) + text.encode('utf-16-le')


def long_string(text):
    """XLUnicodeString: 16-bit count, flags, characters."""
    try:
        return struct.pack('<HB', len(text), 0) + text.encode('latin-1')
    except UnicodeEncodeError:
        return struct.pack('<HB', len(text), 1) + text.encode('utf-16-le')


def bof(kind):
    return rec(0x0809, struct.pack('<HHHHII', 0x0600, kind, 0x0DBB, 0x07CC, 0, 0x0006))


def window1():
    return rec(0x003D, struct.pack('<hhhhHHHHH', 0, 0, 0x3000, 0x2000, 0x0038, 0, 0, 1, 600))


def window2(selected):
    grbit = 0x06B6 if selected else 0x02B6
    return rec(0x023E, struct.pack('<HHHIHHI', grbit, 0, 0, 64, 0, 0, 0))


def font(height, bold=False, italic=False, color=0x7FFF, name='Arial'):
    grbit = 0x02 if italic else 0
    weight = 700 if bold else 400
    return rec(0x0031, struct.pack('<HHHHHBBBB', height, grbit, color, weight, 0, 0, 0, 0, 0) + short_string(name))


def xf(font_index=0, fmt=0, style=False, fill=None, align=0x20, used=0, left=(0, 0), bottom=(0, 0)):
    """left and bottom are (line style, colour index) pairs."""
    flags = 0xFFF5 if style else 0x0001
    fls = 0
    fore, back = 64, 65
    if fill is not None:
        fls, fore, back = 1, fill, 64
        used |= 0x40
    if left[0] or bottom[0]:
        used |= 0x20
    lines = left[0] | bottom[0] << 12 | left[1] << 16
    pattern = bottom[1] << 7 | fls << 26
    return rec(0x00E0, struct.pack('<HHHBBBBIIH', font_index, fmt, flags, align, 0, 0, used, lines, pattern, fore | back << 7))


def rk_number(value):
    """Encode an RK value: integers as 30-bit signed, others as the top of a double."""
    if value == int(value) and -(1 << 29) <= value < (1 << 29):
        return (int(value) << 2 | 2) & 0xFFFFFFFF
    if value * 100 == int(value * 100):
        return (int(value * 100) << 2 | 3) & 0xFFFFFFFF
    bits = struct.unpack('<Q', struct.pack('<d', value))[0]
    assert bits & 0xFFFFFFFF == 0, value
    return bits >> 32


def number(row, col, xf_index, value):
    return rec(0x0203, struct.pack('<HHHd', row, col, xf_index, value))


def formula(row, col, xf_index, tokens, cached, extra=b'', shared=False):
    """FORMULA with a cached result. A string result is followed by STRING."""
    tail = b''
    if isinstance(cached, bool):
        value = struct.pack('<BBBBHH', 1, 0, int(cached), 0, 0, 0xFFFF)
    elif isinstance(cached, str) and cached.startswith('#'):
        codes = {'#NULL!': 0, '#DIV/0!': 7, '#VALUE!': 15, '#REF!': 23, '#NAME?': 29, '#NUM!': 36, '#N/A': 42}
        value = struct.pack('<BBBBHH', 2, 0, codes[cached], 0, 0, 0xFFFF)
    elif isinstance(cached, str):
        value = struct.pack('<BBBBHH', 0, 0, 0, 0, 0, 0xFFFF)
        tail = rec(0x0207, long_string(cached))
    else:
        value = struct.pack('<d', cached)
    grbit = 0x0008 if shared else 0
    body = struct.pack('<HHH', row, col, xf_index) + value + struct.pack('<HIH', grbit, 0, len(tokens)) + tokens + extra
    return rec(0x0006, body) + tail


# Ptg helpers. Row and column flags mark relative references.
def ref(row, col, kind=0x44, row_rel=True, col_rel=True):
    return struct.pack('<BHH', kind, row, col | (0x4000 if col_rel else 0) | (0x8000 if row_rel else 0))


def area(r1, r2, c1, c2, kind=0x25, rel=True):
    flags = 0xC000 if rel else 0
    return struct.pack('<BHHHH', kind, r1, r2, c1 | flags, c2 | flags)


def area3d(ixti, r1, r2, c1, c2, kind=0x3B, rel=False):
    flags = 0xC000 if rel else 0
    return struct.pack('<BHHHHH', kind, ixti, r1, r2, c1 | flags, c2 | flags)


def ref3d(ixti, row, col, kind=0x5A):
    return struct.pack('<BHHH', kind, ixti, row, col | 0xC000)


def integer(n):
    return struct.pack('<BH', 0x1E, n)


def string(text):
    return b'\x17' + short_string(text)


def func(index, kind=0x41):
    return struct.pack('<BH', kind, index)


def funcvar(index, argc, kind=0x42):
    return struct.pack('<BBH', kind, argc, index)


ADD, SUB, MUL, DIV, POWER, CONCAT, LT, LE, EQ, GE, GT, NE = (bytes([n]) for n in range(3, 15))
UMINUS, PERCENT, PAREN, MISSING = b'\x13', b'\x14', b'\x15', b'\x16'
SUM_ATTR = b'\x19\x10\x00\x00'


def sst(strings):
    """SST split over CONTINUE records, repeating the flags byte when a
    string's characters cross a record boundary."""
    records = [bytearray(struct.pack('<II', len(strings), len(strings)))]
    limit = 8224
    for text, runs in strings:
        try:
            chars, wide, width = text.encode('latin-1'), 0, 1
        except UnicodeEncodeError:
            chars, wide, width = text.encode('utf-16-le'), 1, 2
        flags = wide | (0x08 if runs else 0)
        header = struct.pack('<HB', len(text), flags) + (struct.pack('<H', len(runs)) if runs else b'')
        if limit - len(records[-1]) < len(header) + width:
            records.append(bytearray())
        records[-1] += header
        at = 0
        while at < len(chars):
            room = (limit - len(records[-1])) // width * width
            if room == 0:
                records.append(bytearray([wide]))
                continue
            records[-1] += chars[at:at + room]
            at += room
        for first, font_index in runs:
            if limit - len(records[-1]) < 4:
                records.append(bytearray())
            records[-1] += struct.pack('<HH', first, font_index)
    out = rec(0x00FC, bytes(records[0]))
    for more in records[1:]:
        out += rec(CONTINUE, bytes(more))
    return out


def globals_stream(sheets, date1904=False, extra=b'', names=b'', strings=None, palette=None, code_name=None):
    """Returns the globals substream with placeholders for sheet offsets."""
    out = bof(0x0005)
    out += rec(0x00E1, struct.pack('<H', 1200)) + rec(0x00C1, b'\x00\x00') + rec(0x00E2)
    out += rec(0x0042, struct.pack('<H', 1200))
    if code_name:
        out += rec(0x00D3) + rec(0x01BA, long_string(code_name))
    out += window1()
    out += rec(0x0022, struct.pack('<H', 1 if date1904 else 0))
    out += font(200) + font(200, bold=True) + font(200, italic=True) + font(200)
    out += font(280, bold=True, color=10, name='Times New Roman')
    out += rec(0x041E, struct.pack('<H', 164) + long_string('0.000'))
    for _ in range(15):
        out += xf(style=True)
    out += xf()                          # 15 default
    out += xf(font_index=1, used=0x08)   # 16 bold
    out += xf(font_index=2, used=0x08)   # 17 italic
    out += xf(fill=13)                   # 18 yellow fill
    out += xf(fmt=164, used=0x04)        # 19 0.000
    out += xf(font_index=5, used=0x08)   # 20 Times New Roman 14 bold red
    out += xf(fmt=14, used=0x04)         # 21 date
    out += xf(align=0x2A, used=0x10)     # 22 centered and wrapped
    out += xf(fill=40)                   # 23 palette slot 40
    out += xf(left=(2, 10), bottom=(1, 8))  # 24 medium red left, thin black bottom
    out += rec(0x0293, struct.pack('<HBB', 0x8000, 0, 0xFF))
    if palette:
        out += rec(0x0092, struct.pack('<H', len(palette)) + b''.join(struct.pack('<BBBB', c >> 16, c >> 8 & 255, c & 255, 0) for c in palette))
    positions = []
    for name, state in sheets:
        positions.append(len(out) + 4)
        out += rec(0x0085, struct.pack('<IBB', 0, state, 0) + short_string(name))
    out += extra + names
    if strings:
        out += sst(strings)
    out += rec(0x000A)
    return bytearray(out), positions


def link_sheet_offsets(stream, positions, offsets):
    for at, offset in zip(positions, offsets):
        stream[at:at + 4] = struct.pack('<I', offset)


def dimensions(rows, cols):
    return rec(0x0200, struct.pack('<IIHHH', 0, rows, 0, cols, 0))


def workbook(globals_part, positions, sheets):
    offsets, body = [], b''
    for sheet in sheets:
        offsets.append(len(globals_part) + len(body))
        body += sheet
    link_sheet_offsets(globals_part, positions, offsets)
    return bytes(globals_part) + body


DEFAULT_PALETTE = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
    0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
    0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF,
    0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF,
    0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99,
    0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
    0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
]


def basic():
    long_text = 'x' * 9000
    strings = [('Hello', []), ('Wörld ünïcode', []), ('日本語', []), (long_text, []), ('after long', []), ('Rich', [(0, 1), (2, 2)])]
    palette = list(DEFAULT_PALETTE)
    palette[40 - 8] = 0x12ABEF
    extra = rec(0x01AE, struct.pack('<HH', 2, 0x0401))
    extra += rec(0x01AE, struct.pack('<HH', 1, 0x3A01))
    extra += rec(0x0023, struct.pack('<HI', 0, 0) + short_string('EOMONTH') + struct.pack('<H', 2) + b'\x1C\x17')
    # Excel 2007 functions keep the _xlfn. prefix in BIFF8.
    extra += rec(0x0023, struct.pack('<HI', 0, 0) + short_string('_xlfn.IFERROR') + struct.pack('<H', 2) + b'\x1C\x17')
    extra += rec(0x0017, struct.pack('<H', 3) + struct.pack('<HHH', 0, 0, 0) + struct.pack('<HHH', 0, 1, 1) + struct.pack('<HHH', 1, 0xFFFE, 0xFFFE))
    # NAME: grbit, key, name length, cce, ixals, itab, four lengths, name, rgce.
    def name(text, tokens, itab=0, builtin=False):
        raw = bytes([text]) if builtin else text.encode('latin-1')
        grbit = 0x0020 if builtin else 0
        return rec(0x0018, struct.pack('<HBBHHHBBBB', grbit, 0, len(raw), len(tokens), 0, itab, 0, 0, 0, 0) + b'\x00' + raw + tokens)
    names = name('Total', area3d(0, 0, 2, 0, 0))
    names += name(0x06, area3d(0, 0, 4, 0, 2), itab=1, builtin=True)
    names += name('Rate', b'\x1F' + struct.pack('<d', 0.5), itab=2)
    glob, positions = globals_stream([('Data', 0), ('Other Sheet', 0)], extra=extra, names=names, strings=strings, palette=palette)

    data = bof(0x0010)
    data += rec(0x0055, struct.pack('<H', 8))
    data += rec(0x007D, struct.pack('<HHHHHH', 0, 0, 20 * 256, 15, 0, 0))
    data += rec(0x007D, struct.pack('<HHHHHH', 2, 3, 2000, 15, 1, 0))
    data += dimensions(29, 8)
    data += rec(0x0208, struct.pack('<HHHHHHHH', 0, 0, 8, 600, 0, 0, 0x0140, 15))
    data += rec(0x0208, struct.pack('<HHHHHHHH', 5, 0, 1, 255, 0, 0, 0x0120, 15))
    data += number(0, 0, 16, 2)
    data += rec(0x027E, struct.pack('<HHHI', 1, 0, 15, rk_number(3)))
    data += rec(0x027E, struct.pack('<HHHI', 2, 0, 20, rk_number(1.25)))
    data += rec(0x027E, struct.pack('<HHHI', 3, 0, 19, rk_number(12.34)))
    # B1:B3 share =A1*10 through SHRFMLA, anchored at B1.
    exp = struct.pack('<BHH', 0x01, 0, 1)
    data += formula(0, 1, 15, exp, 20.0, shared=True)
    shared = struct.pack('<BHH', 0x4C, 0, 0xFF | 0x4000 | 0x8000) + integer(10) + MUL
    data += rec(0x04BC, struct.pack('<HHBBBBH', 0, 2, 1, 1, 0, 3, len(shared)) + shared)
    data += formula(1, 1, 15, exp, 30.0, shared=True)
    data += formula(2, 1, 15, exp, 12.5, shared=True)
    for row, index in enumerate(range(6)):
        data += rec(0x00FD, struct.pack('<HHHI', row, 2, 17 if row == 0 else 15, index))
    data += rec(0x0205, struct.pack('<HHHBB', 0, 3, 15, 1, 0))
    data += rec(0x0205, struct.pack('<HHHBB', 1, 3, 15, 7, 1))
    data += rec(0x00BD, struct.pack('<HH', 0, 4) + struct.pack('<HI', 15, rk_number(10)) + struct.pack('<HI', 19, rk_number(20)) + struct.pack('<HI', 15, rk_number(30)) + struct.pack('<H', 6))
    data += rec(0x00BE, struct.pack('<HHHHH', 1, 5, 18, 18, 6))
    data += rec(0x0201, struct.pack('<HHH', 1, 7, 23))
    cells = [
        (ref(0, 0) + ref(1, 0) + integer(2) + MUL + ADD, 8.0),
        (area(0, 2, 0, 0) + SUM_ATTR, 5.25),
        (ref(0, 0) + integer(1) + GT + string('big') + string('small') + funcvar(1, 3), 'big'),
        (ref3d(1, 0, 0) + integer(2) + MUL, 14.0),
        (struct.pack('<BHH', 0x23, 1, 0) + funcvar(4, 1), 5.25),
        (func(19) + integer(2) + func(27), 3.14),
        (ref(0, 0) + UMINUS + integer(2) + POWER, 4.0),
        (integer(1) + integer(2) + ADD + PAREN + integer(3) + MUL, 9.0),
        (b'\x60' + b'\x00' * 7 + funcvar(4, 1), 10.0),
        (string('a') + string('b') + CONCAT, 'ab'),
        (area(0, 3, 0, 0) + string('>1') + func(346), 4.0),
        (ref(0, 0, row_rel=False, col_rel=False) + ref(1, 0, row_rel=False) + ADD + ref(2, 0, col_rel=False) + ADD, 6.25),
        (struct.pack('<BHHH', 0x39, 2, 1, 0) + ref(20, 0) + integer(0) + funcvar(255, 3), 40025.0),
    ]
    array_data = struct.pack('<BH', 1, 1) + b''.join(b'\x01' + struct.pack('<d', v) for v in (1, 2, 3, 4))
    for i, (tokens, cached) in enumerate(cells):
        extra_data = array_data if tokens.startswith(b'\x60') else b''
        data += formula(7 + i, 0, 15, tokens, cached, extra_data)
    data += number(20, 0, 21, 40000)
    data += number(21, 1, 22, 5) + number(22, 1, 24, 6)
    more = [
        (ref(0, 0) + MISSING + integer(1) + funcvar(1, 3), 0.0),
        (b'\x1C\x2A' + func(2), True),
        (integer(1) + integer(0) + DIV, '#DIV/0!'),
        (area(0, 1, 0, 0) + area(0, 0, 4, 6) + funcvar(5, 2), 13.0),
        (ref(0, 0) + ref(1, 0) + NE, True),
        (integer(50) + PERCENT, 0.5),
        (integer(2) + area(0, 2, 0, 1) + integer(2) + b'\x1D\x00' + funcvar(102, 4), 20.0),
        (area3d(1, 0, 1, 0, 0, rel=True) + funcvar(4, 1), 15.0),
        (struct.pack('<BHHH', 0x39, 2, 2, 0) + integer(1) + integer(0) + DIV + b'\x17\x04\x00none' + funcvar(255, 3), 'none'),
    ]
    for i, (tokens, cached) in enumerate(more):
        data += formula(21 + i, 0, 15, tokens, cached)
    data += rec(0x00E5, struct.pack('<HHHHH', 1, 7, 8, 2, 3))
    data += window2(True)
    data += rec(0x000A)

    other = bof(0x0010) + dimensions(3, 2)
    other += number(0, 0, 15, 7) + number(1, 0, 15, 8)
    other += rec(0x0204, struct.pack('<HHH', 2, 0, 15) + long_string('legacy label'))
    array = area(0, 1, 0, 0, kind=0x65) + integer(2) + MUL
    anchor = struct.pack('<BHH', 0x01, 0, 1)
    other += formula(0, 1, 15, anchor, 14.0)
    other += rec(0x0221, struct.pack('<HHBBHIH', 0, 1, 1, 1, 0, 0, len(array)) + array)
    other += formula(1, 1, 15, anchor, 16.0)
    other += window2(False) + rec(0x000A)
    return workbook(glob, positions, [data, other])


def dates1904():
    glob, positions = globals_stream([('Dates', 0), ('Hidden', 1)], date1904=True)
    sheet = bof(0x0010) + dimensions(1, 1) + number(0, 0, 21, 0) + window2(True) + rec(0x000A)
    hidden = bof(0x0010) + dimensions(0, 0) + window2(False) + rec(0x000A)
    return workbook(glob, positions, [sheet, hidden])


def encrypted():
    return bof(0x0005) + rec(0x002F, struct.pack('<HHH', 1, 1, 1) + b'\x00' * 48) + rec(0x000A)


def macros_stub():
    """A workbook with a code name and a VBA storage that is not a real
    project. Opening it must keep the storage and run nothing."""
    glob, positions = globals_stream([('Sheet1', 0)], code_name='ThisWorkbook')
    sheet = bof(0x0010) + dimensions(1, 1) + number(0, 0, 15, 1) + window2(True)
    sheet += rec(0x01BA, long_string('Sheet1')) + rec(0x000A)
    return workbook(glob, positions, [sheet])


# A compound file with 512-byte sectors. Streams under 4096 bytes live in
# the mini stream, as [MS-CFB] requires.
FREE, END, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def compound(streams):
    """streams: list of (path, bytes); storages are created from paths."""
    nodes = [{'name': 'Root Entry', 'kind': 5, 'children': [], 'data': b''}]
    index = {'': 0}
    for path, data in streams:
        parent = 0
        parts = path.split('/')
        for i, part in enumerate(parts):
            key = '/'.join(parts[:i + 1]).upper()
            if key not in index:
                last = i == len(parts) - 1
                nodes.append({'name': part, 'kind': 2 if last else 1, 'children': [], 'data': data if last else b''})
                index[key] = len(nodes) - 1
                nodes[parent]['children'].append(len(nodes) - 1)
            parent = index[key]
    mini = bytearray()
    minifat = []
    big = []
    for node in nodes:
        if node['kind'] != 2:
            continue
        data = node['data']
        node['size'] = len(data)
        if not data:
            node['start'] = END
        elif len(data) < 4096:
            node['start'] = len(minifat)
            count = (len(data) + 63) // 64
            minifat += [len(minifat) + j + 1 for j in range(count - 1)] + [END]
            mini += data + b'\x00' * (count * 64 - len(data))
        else:
            big.append(node)
    sectors = []
    fat = []

    def place(data):
        start = len(sectors)
        count = max(1, (len(data) + 511) // 512)
        for j in range(count):
            sectors.append(data[j * 512:(j + 1) * 512].ljust(512, b'\x00'))
            fat.append(start + j + 1 if j + 1 < count else END)
        return start

    for node in big:
        node['start'] = place(node['data'])
    root_start = place(bytes(mini)) if mini else END
    minifat_start = place(b''.join(struct.pack('<I', v) for v in minifat)) if minifat else END
    minifat_count = (len(minifat) * 4 + 511) // 512
    nodes[0]['start'], nodes[0]['size'] = root_start, len(mini)

    def order(i):
        name = nodes[i]['name'].upper()
        return (len(name), name)

    for node in nodes:
        node.setdefault('left', FREE)
        node.setdefault('right', FREE)
        node['child'] = FREE
    for node in nodes:
        kids = sorted(node['children'], key=order)
        if not kids:
            continue
        node['child'] = kids[0]
        for a, b in zip(kids, kids[1:]):
            nodes[a]['right'] = b
    directory = bytearray()
    for node in nodes:
        name = node['name'].encode('utf-16-le') + b'\x00\x00'
        entry = name.ljust(64, b'\x00') + struct.pack('<HBB', len(name), node['kind'], 1)
        entry += struct.pack('<III', node['left'], node['right'], node['child'])
        entry += b'\x00' * 36
        entry += struct.pack('<IQ', node.get('start', 0), node.get('size', 0))
        directory += entry
    while len(directory) % 512:
        directory += b'\x00' * 64 + struct.pack('<HBB', 0, 0, 0) + struct.pack('<III', FREE, FREE, FREE) + b'\x00' * 48
    dir_start = place(bytes(directory))
    fat_count = 1
    while fat_count * 128 < len(sectors) + fat_count:
        fat_count += 1
    fat_start = len(sectors)
    fat += [FATSECT] * fat_count
    fat += [FREE] * (fat_count * 128 - len(fat))
    table = b''.join(struct.pack('<I', v) for v in fat)
    for j in range(fat_count):
        sectors.append(table[j * 512:(j + 1) * 512])
    header = bytearray(512)
    header[0:8] = bytes([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])
    struct.pack_into('<HHHHH', header, 24, 0x003E, 3, 0xFFFE, 9, 6)
    struct.pack_into('<IIIIIIII', header, 40, 0, fat_count, dir_start, 0, 4096, minifat_start, minifat_count, END)
    struct.pack_into('<I', header, 72, 0)
    for j in range(109):
        struct.pack_into('<I', header, 76 + j * 4, fat_start + j if j < fat_count else FREE)
    return bytes(header) + b''.join(sectors)


def main():
    out = Path(sys.argv[1] if len(sys.argv) > 1 else 'tests/xls')
    out.mkdir(parents=True, exist_ok=True)
    (out / 'Basic.xls').write_bytes(compound([('Workbook', basic())]))
    (out / 'Dates1904.xls').write_bytes(compound([('Workbook', dates1904())]))
    (out / 'Encrypted.xls').write_bytes(compound([('Workbook', encrypted())]))
    (out / 'Biff5.xls').write_bytes(compound([('Book', rec(0x0809, struct.pack('<HHHH', 0x0500, 5, 0, 0)) + rec(0x000A))]))
    stub = [('Workbook', macros_stub()), ('_VBA_PROJECT_CUR/PROJECT', b'ID="{00000000-0000-0000-0000-000000000000}"\r\n'),
            ('_VBA_PROJECT_CUR/VBA/dir', b'\x01\x00\x00')]
    (out / 'MacroStub.xls').write_bytes(compound(stub))


if __name__ == '__main__':
    main()
