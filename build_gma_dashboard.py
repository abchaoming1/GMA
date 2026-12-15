"""Build the standalone dashboard from the reviewed Google Sheets snapshot."""
import argparse
import csv
import datetime
import io
import json
import os
from pathlib import Path
import re
import subprocess
from urllib.request import urlopen

ROOT = Path(__file__).resolve().parent


def read(name):
    return (ROOT / name).read_text(encoding="utf-8")


def download(key, gid):
    url = f"https://docs.google.com/spreadsheets/d/{key}/export?format=csv&gid={gid}"
    try:
        with urlopen(url, timeout=30) as response:
            data = response.read(3000000).decode("utf-8-sig")
    except Exception:
        raise SystemExit("Google Sheets download failed. Check link permissions.") from None
    return [row for row in csv.reader(io.StringIO(data)) if any(row)]


def refresh():
    key = os.getenv("GMA_SHEET_ID", "")
    if not re.fullmatch(r"[\w-]{20,100}", key):
        raise SystemExit("Set GMA_SHEET_ID locally, without the URL.")
    rows, shows = download(key, 0), download(key, 1286215150)
    if rows[0][16] != "仓库 / 备注":
        raise SystemExit("Unexpected source columns")
    # Publish only the required fields. Do not copy free-text notes or the source URL.
    details = [rows[0][:15] + ["仓库"]]
    for row in rows[1:]:
        row += [""] * max(0, 17 - len(row))
        warehouse = row[16] if re.fullmatch(r"[\w -]{1,24}仓", row[16]) else ""
        details.append(row[:15] + [warehouse])
    return dict(asOf=datetime.date.today().isoformat(), details=details, shows=[r[:16] for r in shows])


def main():
    args = argparse.ArgumentParser()
    args.add_argument("--refresh", action="store_true", help="Read both source tabs before building")
    update = args.parse_args().refresh
    snapshot = refresh() if update else json.loads(read("snapshot.json"))
    payload = json.dumps(snapshot, ensure_ascii=False).replace("<", "\\u003c")
    logic = "\n".join(["const SNAPSHOT = " + payload + ";", read("model.js"), read("source.js"),
                       "const INITIAL_STATE = sheetState(SNAPSHOT);"])
    # Validate both tabs and reconcile the data before replacing a working build.
    subprocess.run(["node", "-"], input=(logic + "\nsummarize(normalizeState(INITIAL_STATE));").encode(), check=True)
    page = "\n".join([
        '<!doctype html><html lang="zh-CN"><head><meta charset="UTF-8">',
        '<meta name="viewport" content="width=device-width,initial-scale=1">',
        '<title>GMA 2026 销售看板</title><link rel="icon" href="data:,">',
        '<style>', read("dashboard.css"), '</style></head><body>',
        '<header id="header"></header><main id="main"></main>',
        '<dialog id="editor"></dialog><div id="toast" role="status"></div>',
        '<input id="importFile" type="file" accept=".json" hidden>',
        '<script>', read("assets/write-excel-file.min.js"), '</script>',
        '<script>', read("assets/papaparse.min.js"), '</script>',
        '<script>', logic, 'const ICONS = ' + read("assets/icons.json") + ';',
        read("dashboard.js"), '</script></body></html>',
    ])
    if update:
        (ROOT / "snapshot.json").write_text(json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8")
    (ROOT / "index.html").write_text(page, encoding="utf-8")
    print("Built index.html:", len(snapshot["shows"]) - 1, "shows,", len(snapshot["details"]) - 1, "lines")


if __name__ == "__main__":
    main()
