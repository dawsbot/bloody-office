from pathlib import Path
import gzip, re, base64


def encode(b):
    return base64.b64encode(b).decode()


html = Path("web/index.html").read_text()
html = re.sub(
    r"@([a-z0-9-]+)@",
    lambda m: Path("node_modules/lucide-static/icons/" + m[1] + ".svg").read_text(),
    html,
)
app = (
    Path("web/app.js")
    .read_text()
    .replace("WASM_DATA", encode(Path("build/core.wasm").read_bytes()))
)
excel = (
    Path("node_modules/exceljs/dist/exceljs.min.js")
    .read_text()
    .split("//# sourceMappingURL")[0]
)
html = html.replace("APP_CODE", app).replace(
    "EXCEL_LIBRARY", excel.replace("</script", "<\\/script") + "\n"
)
Path("dist/Sheets.html").write_text(html)
asset = encode(gzip.compress(html.encode(), mtime=0))
Path("asset.blood").write_text(
    'namespace office\npriv fn asset() -> str { "' + asset + '" }\n'
)
