#!/usr/bin/env python3
"""Build src/icons_data.blood, the icons behind Insert > Icons.

    python3 scripts/icons-data.py LUCIDE_STATIC_DIR

LUCIDE_STATIC_DIR is the unpacked `package/` folder of the lucide-static
npm package (ISC licence; https://lucide.dev). The script was last run on
lucide-static 1.98.0. It picks the icons listed below, files them under
Excel-style categories, and writes src/icons_data.blood relative to the
current folder. assets/THIRD_PARTY_NOTICES.txt carries the licence.
"""
import base64, json, os, re, sys, zlib

CATEGORIES = [
    ("Analytics", "chart-bar chart-column chart-line chart-pie chart-area chart-scatter chart-candlestick chart-gantt chart-network chart-spline chart-radar trending-up trending-down activity gauge sigma percent calculator database table presentation"),
    ("Arrows", "arrow-up arrow-down arrow-left arrow-right arrow-up-right arrow-down-right arrow-up-left arrow-down-left arrow-big-up arrow-big-down arrow-big-left arrow-big-right arrow-left-right arrow-up-down chevron-up chevron-down chevron-left chevron-right chevrons-right chevrons-left corner-down-right corner-up-left move refresh-cw rotate-ccw redo undo repeat shuffle"),
    ("Business", "briefcase building building-2 factory handshake id-card landmark presentation clipboard clipboard-list clipboard-check calendar calendar-check calendar-days clock timer hourglass target award trophy medal crown flag goal milestone network workflow"),
    ("Commerce", "shopping-cart shopping-bag shopping-basket store credit-card wallet banknote coins dollar-sign euro pound-sterling japanese-yen indian-rupee bitcoin piggy-bank receipt tag tags gift package truck barcode scale"),
    ("Communication", "mail mail-open inbox send message-circle message-square messages-square phone phone-call smartphone voicemail at-sign megaphone bell rss radio podcast video mic headphones share-2 reply contact"),
    ("Education", "book book-open library graduation-cap school notebook notebook-pen pencil pen ruler backpack microscope flask-conical atom lightbulb brain globe languages puzzle"),
    ("Faces", "smile frown meh laugh angry annoyed smile-plus skull ghost bot"),
    ("Interface", "house menu search settings cog sliders-horizontal filter funnel plus minus x check circle-check circle-x circle-alert info circle-help triangle-alert ban eye eye-off lock lock-open key log-in log-out power download upload external-link link paperclip copy scissors clipboard-paste trash-2 pencil-line save printer folder folder-open file file-text files image list list-checks grid-3x3 layout-grid layers maximize minimize zoom-in zoom-out ellipsis bookmark star heart thumbs-up thumbs-down"),
    ("Location", "map map-pin navigation compass globe locate signpost route milestone earth"),
    ("Medical", "heart-pulse stethoscope pill syringe thermometer hospital ambulance bandage activity cross dna microscope accessibility baby brain"),
    ("Nature and outdoors", "tree-pine trees leaf flower flower-2 sprout mountain mountain-snow tent waves droplet flame sun moon star sparkles shell clover palmtree"),
    ("Animals", "cat dog bird fish rabbit squirrel snail turtle bug paw-print rat panda duck"),
    ("Food and drinks", "coffee cup-soda beer wine martini apple cherry grape banana carrot pizza sandwich cake cookie ice-cream-cone egg croissant soup salad utensils chef-hat cooking-pot milk"),
    ("People", "user users user-plus user-check user-round person-standing baby contact hand hand-heart handshake footprints accessibility"),
    ("Security and justice", "shield shield-check shield-alert lock key fingerprint scale gavel siren cctv eye badge-check"),
    ("Signs and symbols", "circle square triangle hexagon octagon diamond star heart plus minus x check equal hash asterisk infinity percent ampersand at-sign copyright circle-alert triangle-alert info ban recycle radiation biohazard quote"),
    ("Sports", "bike dumbbell trophy medal volleyball football basketball baseball tennis-ball goal timer flag sailboat kayak"),
    ("Technology and electronics", "monitor laptop tablet smartphone keyboard mouse printer server cpu hard-drive wifi bluetooth battery plug cable camera video tv gamepad-2 headphones speaker mic watch cloud cloud-upload cloud-download code terminal bot qr-code satellite"),
    ("Tools and building", "hammer wrench screwdriver drill shovel pickaxe axe paintbrush paint-roller ruler construction hard-hat cone scissors magnet bolt settings-2 cog"),
    ("Vehicles", "car bus truck train-front plane ship bike tram-front rocket tractor motorbike scooter fuel"),
    ("Weather and seasons", "sun moon cloud cloud-rain cloud-snow cloud-lightning cloud-sun cloud-fog snowflake wind umbrella thermometer rainbow sunrise sunset tornado leaf"),
    ("Home", "house bed sofa lamp armchair bath shower-head refrigerator microwave washing-machine door-open key plug fan heater tv"),
]

ATTRS = ["d", "cx", "cy", "r", "rx", "ry", "x", "y", "x1", "y1", "x2", "y2", "width", "height", "points"]


def body(nodes):
    out = []
    for tag, attrs in nodes:
        parts = [tag]
        for k in ATTRS:
            if k in attrs:
                v = re.sub(r"\s+", " ", str(attrs[k])).strip()
                parts.append('%s="%s"' % (k, v))
        out.append("<%s/>" % " ".join(parts))
    return "".join(out)


def svg_nodes(path):
    """The drawn elements of one icon file (aliases are not in icon-nodes.json)."""
    import xml.etree.ElementTree as ET
    root = ET.parse(path).getroot()
    return [(e.tag.split("}")[-1], e.attrib) for e in root]


def main():
    folder = sys.argv[1]
    nodes = json.load(open(os.path.join(folder, "icon-nodes.json")))
    tags = json.load(open(os.path.join(folder, "tags.json")))
    lines, seen, missing = [], set(), []
    for i, (cat, names) in enumerate(CATEGORIES):
        for name in names.split():
            if name not in nodes:
                path = os.path.join(folder, "icons", name + ".svg")
                if not os.path.exists(path):
                    missing.append(name)
                    continue
                nodes[name] = svg_nodes(path)
            if name in seen:
                # An icon in two categories is listed once; the extra
                # categories follow its first.
                for k, line in enumerate(lines):
                    if line.split("\t")[0] == name:
                        f = line.split("\t")
                        f[1] = f[1] + "," + str(i)
                        lines[k] = "\t".join(f)
                continue
            seen.add(name)
            words = [w for w in tags.get(name, []) if "\t" not in w][:8]
            lines.append("\t".join([name, str(i), ",".join(words), body(nodes[name])]))
    if missing:
        print("missing:", " ".join(missing), file=sys.stderr)
    raw = "\n".join(lines).encode()
    packed = base64.b64encode(zlib.compress(raw, 9)).decode()
    version = json.load(open(os.path.join(folder, "package.json")))["version"]
    out = [
        "namespace sheets",
        "",
        "// Generated by scripts/icons-data.py; do not edit. The icons are from",
        "// Lucide (lucide-static %s, ISC licence, https://lucide.dev); the" % version,
        "// licence is in assets/THIRD_PARTY_NOTICES.txt.",
        "",
        "// The Insert > Icons categories, in the order ICON_DATA numbers them.",
        "priv const ICON_CATEGORIES: str = \"%s\"" % "|".join(c for c, _ in CATEGORIES),
        "",
        "// %d icons, one per line: the Lucide name, its category numbers" % len(lines),
        "// (comma-separated), up to eight search tags (comma-separated) and the",
        "// SVG elements drawn on a 24 by 24 grid with a 2-unit round stroke,",
        "// separated by tabs. zlib-compressed, then base64.",
        "priv const ICON_DATA: str = \"%s\"" % packed,
        "",
    ]
    open("src/icons_data.blood", "w").write("\n".join(out))
    print(len(lines), len(raw), len(packed))


main()
