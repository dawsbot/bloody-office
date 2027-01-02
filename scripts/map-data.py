#!/usr/bin/env python3
"""Build src/map_data.blood, the outlines behind Insert > Maps > Filled Map.

    python3 scripts/map-data.py NATURAL_EARTH_GEOJSON_DIR

The folder holds ne_110m_admin_0_countries.geojson and
ne_110m_admin_1_states_provinces.geojson from Natural Earth 1:110m
(public domain; https://www.naturalearthdata.com, GeoJSON copies from
https://github.com/nvkelso/natural-earth-vector). The script keeps each
region's names, ISO codes and outer rings, simplifies the rings
(Douglas-Peucker, 0.2 degrees), drops islands under 0.3 square degrees,
encodes them with Bing's point compression algorithm (the pcaRings format
of a chartex geoCache) and writes src/map_data.blood relative to the
current folder. assets/THIRD_PARTY_NOTICES.txt records the source.
"""
import base64, json, os, sys, zlib

SAFE = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-"

def pca(points):
    lat = lon = 0
    out = []
    last = None
    for x, y in points:
        ny, nx = round(y * 100000), round(x * 100000)
        if (nx, ny) == last:
            continue
        last = (nx, ny)
        dy, dx = ny - lat, nx - lon
        lat, lon = ny, nx
        dy = (dy << 1) ^ (dy >> 63)
        dx = (dx << 1) ^ (dx >> 63)
        index = (dy + dx) * (dy + dx + 1) // 2 + dy
        while index > 0:
            rem = index & 31
            index = (index - rem) // 32
            if index > 0:
                rem += 32
            out.append(SAFE[rem])
    return "".join(out)

def dp(points, tol):
    if len(points) < 3:
        return points
    keep = [False] * len(points)
    keep[0] = keep[-1] = True
    stack = [(0, len(points) - 1)]
    while stack:
        a, b = stack.pop()
        ax, ay = points[a]; bx, by = points[b]
        best, at = -1.0, -1
        for i in range(a + 1, b):
            px, py = points[i]
            dx, dy = bx - ax, by - ay
            if dx == 0 and dy == 0:
                d = ((px - ax) ** 2 + (py - ay) ** 2) ** 0.5
            else:
                d = abs(dy * px - dx * py + bx * ay - by * ax) / (dx * dx + dy * dy) ** 0.5
            if d > best:
                best, at = d, i
        if best > tol:
            keep[at] = True
            stack += [(a, at), (at, b)]
    return [p for p, k in zip(points, keep) if k]

def area(ring):
    s = 0.0
    for i in range(len(ring)):
        x0, y0 = ring[i]; x1, y1 = ring[(i + 1) % len(ring)]
        s += x0 * y1 - x1 * y0
    return abs(s) / 2

def rings(geom):
    polys = geom["coordinates"] if geom["type"] == "MultiPolygon" else [geom["coordinates"]]
    outer = [[(round(x, 2), round(y, 2)) for x, y in p[0]] for p in polys]
    outer.sort(key=area, reverse=True)
    kept = []
    for r in outer:
        if kept and area(r) < 0.3:
            continue
        s = dp(r[:-1] if r[0] == r[-1] else r, 0.2)
        if len(s) >= 3:
            kept.append(s)
    if not kept:
        # Too small to simplify (District of Columbia): keep it as drawn.
        kept.append(outer[0][:-1] if outer[0][0] == outer[0][-1] else outer[0])
    return kept

EXTRA = {
    "USA": "US,USA,United States,United States of America,America,U.S.,U.S.A.",
    "GBR": "UK,United Kingdom,Great Britain,Britain,England",
    "RUS": "Russia,Russian Federation",
    "KOR": "South Korea,Korea,Republic of Korea",
    "PRK": "North Korea",
    "CZE": "Czech Republic,Czechia",
    "COD": "DR Congo,Democratic Republic of the Congo,Congo (Kinshasa),DRC",
    "COG": "Congo,Republic of the Congo,Congo (Brazzaville)",
    "CIV": "Ivory Coast,Cote d'Ivoire",
    "IRN": "Iran", "SYR": "Syria", "LAO": "Laos", "VNM": "Vietnam", "TZA": "Tanzania",
    "BOL": "Bolivia", "VEN": "Venezuela", "MDA": "Moldova", "MKD": "Macedonia,North Macedonia",
    "SWZ": "Swaziland,Eswatini", "TWN": "Taiwan", "BRN": "Brunei", "TLS": "East Timor,Timor-Leste",
    "MMR": "Burma,Myanmar", "BIH": "Bosnia,Bosnia and Herzegovina", "CAF": "Central African Republic,CAR",
    "ARE": "UAE,United Arab Emirates", "NLD": "Holland,Netherlands", "PSE": "Palestine",
}

def main():
    src = sys.argv[1]
    lines = []
    countries = json.load(open(os.path.join(src, "ne_110m_admin_0_countries.geojson")))
    for f in countries["features"]:
        p = f["properties"]
        iso3 = p["ISO_A3"] if p["ISO_A3"] != "-99" else p["ADM0_A3"]
        iso2 = p["ISO_A2"] if p["ISO_A2"] != "-99" else p["ISO_A2_EH"]
        if iso2 == "-99":
            iso2 = ""
        names = [p["NAME"], p["NAME_LONG"], p["ADMIN"], p["FORMAL_EN"] or "", p["NAME_SORT"], p["ABBREV"].rstrip(".")]
        names += EXTRA.get(iso3, "").split(",")
        seen = []
        for n in names:
            n = (n or "").strip()
            if n and n not in seen and "|" not in n and "\t" not in n:
                seen.append(n)
        codes = [c for c in [iso2, iso3] if c]
        lines.append("\t".join(["c", iso3, p["NAME"], "|".join(seen[1:]), "|".join(codes), ",".join(pca(r) for r in rings(f["geometry"]))]))
    states = json.load(open(os.path.join(src, "ne_110m_admin_1_states_provinces.geojson")))
    for f in states["features"]:
        p = f["properties"]
        code = p["iso_3166_2"]
        lines.append("\t".join(["s", code, p["name"], "", "|".join([p["postal"], code]), ",".join(pca(r) for r in rings(f["geometry"]))]))
    text = "\n".join(lines).encode()
    blob = base64.b64encode(zlib.compress(text, 9)).decode()
    with open("src/map_data.blood", "w") as out:
        out.write("namespace sheets\n\n")
        out.write("// Generated by scripts/map-data.py; do not edit. Outlines from Natural\n")
        out.write("// Earth 1:110m admin-0 countries and admin-1 US states (public domain,\n")
        out.write("// https://www.naturalearthdata.com); see assets/THIRD_PARTY_NOTICES.txt.\n\n")
        out.write("// %d regions, one per line: c (country) or s (US state), entity ID,\n" % len(lines))
        out.write("// name, other names (|), codes (|), and the outer rings in Bing's point\n")
        out.write("// compression format separated by commas; tab-separated.\n")
        out.write("// zlib-compressed, then base64.\n")
        out.write('priv const MAP_DATA: str = "%s"\n' % blob)
    print(len(lines), "regions,", len(text), "bytes raw,", len(blob), "bytes base64")

main()
