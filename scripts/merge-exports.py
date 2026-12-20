# -*- coding: utf-8 -*-
import re
import shutil
import sys
from pathlib import Path


def created_of(md: Path):
    text = md.read_text(encoding="utf-8", errors="replace")
    m = re.search(r"^created:\s*(\S+)", text, re.M)
    return m.group(1) if m else None


def md_files(root: Path):
    if not root.exists():
        return []
    return [p for p in root.rglob("*.md") if not p.name.endswith(".pandoc.md")]


def copy_resources(src_root: Path, dest_root: Path):
    src_res = src_root / "resources"
    dest_res = dest_root / "resources"
    dest_res.mkdir(exist_ok=True)
    copied = 0
    if not src_res.exists():
        return 0
    for f in src_res.iterdir():
        if f.is_file():
            target = dest_res / f.name
            if not target.exists():
                shutil.copy2(f, target)
                copied += 1
    return copied


def merge(src_root: Path, dest_root: Path, notebook: str):
    src_nb = src_root / notebook
    dest_nb = dest_root / notebook
    dest_nb.mkdir(parents=True, exist_ok=True)
    existing = {}
    for md in md_files(dest_nb):
        created = created_of(md)
        if created:
            existing[created] = md
    added = []
    skipped = []
    for md in md_files(src_nb):
        created = created_of(md)
        if created and created in existing:
            skipped.append(str(md.relative_to(src_nb)))
            continue
        rel = md.relative_to(src_nb)
        dest = dest_nb / rel
        dest.parent.mkdir(parents=True, exist_ok=True)
        if dest.exists():
            stem = dest.stem
            i = 1
            while dest.exists():
                dest = dest.with_name(f"{stem}-{i}.md")
                i += 1
        shutil.copy2(md, dest)
        added.append(str(dest.relative_to(dest_nb)))
        if created:
            existing[created] = dest
    res_copied = copy_resources(src_root, dest_root)
    print("merge", src_root.name, "->", dest_root.name)
    print("  added", len(added), "skipped_existing", len(skipped), "resources_copied", res_copied)
    for item in added:
        print("  ADD", item)


def main():
    if len(sys.argv) < 4:
        raise SystemExit("用法: py merge-exports.py 笔记本名 主目录 补导目录 [补导目录...]")
    notebook = sys.argv[1]
    dest = Path(sys.argv[2])
    for src in sys.argv[3:]:
        merge(Path(src), dest, notebook)


if __name__ == "__main__":
    main()
