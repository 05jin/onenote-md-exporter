# -*- coding: utf-8 -*-
import json
import sys
from pathlib import Path

INVALID_FILE_CHARS = set('<>:"/\\|?*') | {chr(i) for i in range(32)}


def to_safe_file_name(name: str, max_length=None) -> str:
    cleaned = "".join(ch for ch in (name or "") if ch not in INVALID_FILE_CHARS)
    cleaned = cleaned.strip().rstrip(". ")
    if max_length is not None and len(cleaned) > max_length:
        cleaned = cleaned[:max_length].rstrip(". ")
    if not cleaned.strip():
        return "untitled"
    return cleaned


def count_md(section_dir: Path):
    if not section_dir.exists():
        return 0
    return len([p for p in section_dir.rglob("*.md") if not p.name.endswith(".pandoc.md")])


def load_pages(pages_json: Path):
    pages = json.loads(pages_json.read_text(encoding="utf-8"))
    if isinstance(pages, dict):
        return [pages]
    return pages


def compare(notebook, export_root: Path, pages_json: Path, title_max_length: int):
    pages = load_pages(pages_json)
    by_sec = {}
    for p in pages:
        by_sec.setdefault(p["section"], []).append(p)
    nb_dir = export_root / to_safe_file_name(notebook)
    mismatches = []
    missing_sections = []
    recycle_pages = 0
    for sec, plist in sorted(by_sec.items()):
        if sec.startswith("OneNote_RecycleBin"):
            recycle_pages += len(plist)
            continue
        safe_parts = [to_safe_file_name(part, title_max_length) for part in sec.split("\\")]
        sec_dir = nb_dir.joinpath(*safe_parts)
        md_count = count_md(sec_dir)
        if not sec_dir.exists():
            missing_sections.append((sec, len(plist), md_count))
        elif md_count != len(plist):
            mismatches.append((sec, len(plist), md_count, plist))
    live_pages = len(pages) - recycle_pages
    print("notebook", notebook)
    print("onenote_pages", len(pages))
    print("recycle_pages", recycle_pages)
    print("live_pages", live_pages)
    print("md_files", count_md(nb_dir))
    print("sections", len(by_sec))
    print("missing_sections", len(missing_sections))
    for sec, pc, mc in missing_sections:
        print("MISSING_SECTION", sec, "pages", pc, "md", mc)
    print("count_mismatches", len(mismatches))
    for sec, pc, mc, plist in mismatches:
        print("MISMATCH", sec, "onenote", pc, "md", mc)
        for item in plist:
            print("  PAGE", item["level"], item["title"], item["created"], item["updated"])


if __name__ == "__main__":
    if len(sys.argv) not in (4, 5):
        raise SystemExit("用法: py compare-onenote-md.py 笔记本名 导出目录 页面清单.json [标题最大长度]")
    max_length = int(sys.argv[4]) if len(sys.argv) == 5 else 50
    compare(sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3]), max_length)
