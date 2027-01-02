#!/usr/bin/env python3
"""
Assemble dashboard.html + index.html from scripts/dashboard_template.html + data.json.

Usage:
    python3 build_dashboard.py [path/to/data.json]

Run this after parse_global_sales.py (or the legacy parse_sales.py) has (re)generated data.json.

Two identical output files are written on purpose:
  - dashboard.html — used when publishing the private Claude Artifact.
  - index.html     — used when serving the same page via GitHub Pages (which requires
                      an index.html at the repo root).
"""
import sys
import json
from pathlib import Path


def main():
    project_root = Path(__file__).resolve().parent.parent
    scripts_dir = Path(__file__).resolve().parent

    template = (scripts_dir / "dashboard_template.html").read_text()

    # data.json (newest year) -> index/dashboard.html, data-<year>.json -> <year>.html
    pages = {project_root / "data.json": ("dashboard.html", "index.html")}
    for p in project_root.glob("data-20*.json"):
        pages[p] = (p.stem[5:] + ".html",)

    for data_path, names in pages.items():
        data = json.loads(data_path.read_text())
        data_json = json.dumps(data, ensure_ascii=False).replace("</script", "<\\/script")
        html = template.replace("__DATA_JSON__", data_json)
        for name in names:
            out_path = project_root / name
            out_path.write_text(html)
            print(f"Wrote {out_path} ({out_path.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()
