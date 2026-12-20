# -*- coding: utf-8 -*-
import json
import re
import sys
from datetime import datetime
from pathlib import Path


def parse_onenote(ts: str) -> datetime:
    ts = ts.replace(".000Z", "Z")
    if ts.endswith("Z"):
        return datetime.fromisoformat(ts.replace("Z", "+00:00")).astimezone().replace(tzinfo=None)
    return datetime.fromisoformat(ts)


def read_created(md: Path):
    text = md.read_text(encoding="utf-8", errors="replace")
    m = re.search(r"^created:\s*(\S+)", text, re.M)
    if not m:
        return None
    return datetime.fromisoformat(m.group(1))


def collect_md_created(root: Path):
    found = []
    if not root.exists():
        return found
    for md in root.rglob("*.md"):
        if md.name.endswith(".pandoc.md"):
            continue
        found.append((md, read_created(md)))
    return found


def load_pages(pages_json: Path):
    pages = json.loads(pages_json.read_text(encoding="utf-8"))
    if isinstance(pages, dict):
        return [pages]
    return pages


def main():
    if len(sys.argv) != 4:
        raise SystemExit("用法: py find-missing-pages.py 笔记本名 导出目录 页面清单.json")
    notebook = sys.argv[1]
    export_root = Path(sys.argv[2])
    pages = load_pages(Path(sys.argv[3]))
    nb_dir = export_root / notebook
    # 在整个笔记本目录里按创建时间匹配。标题被清理后，文件可能不在原分区文件夹里。
    exported = collect_md_created(nb_dir)
    missing = []
    for p in pages:
        if p["section"].startswith("OneNote_RecycleBin"):
            continue
        created = parse_onenote(p["created"])
        hits = []
        for md, md_created in exported:
            if md_created and abs((md_created - created).total_seconds()) <= 1:
                hits.append(md)
        if not hits:
            missing.append(p)
    print("missing", len(missing))
    for p in missing:
        print(p["section"], "|", p["level"], "|", p["title"], "|", p["created"], "|", p["updated"])


if __name__ == "__main__":
    main()
