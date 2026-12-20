# -*- coding: utf-8 -*-
import re
import sys
from pathlib import Path
from urllib.parse import unquote


def is_temp_ref(path: str) -> bool:
    normalized = path.replace("/", "\\")
    lower = normalized.lower()
    if "appdata\\local\\temp" in lower:
        return True
    parts = [part.lower() for part in normalized.split("\\") if part]
    return any(part in ("temp", "tmp") for part in parts)


def audit(root: Path):
    mds = [p for p in root.rglob("*.md") if not p.name.endswith(".pandoc.md")]
    total_refs = total_ok = total_temp = total_missing = 0
    pages_with_temp = 0
    pages_with_missing = 0
    missing_examples = []
    for md in mds:
        text = md.read_text(encoding="utf-8", errors="replace")
        srcs = re.findall(r'(?:src="([^"]+)"|!\[[^\]]*\]\(([^)]+)\))', text)
        paths = [a or b for a, b in srcs]
        temp = [p for p in paths if is_temp_ref(p)]
        missing = []
        ok = 0
        for p in paths:
            if p.startswith("http"):
                continue
            cand = (md.parent / unquote(p)).resolve()
            if cand.exists():
                ok += 1
            else:
                missing.append(p)
        total_refs += len(paths)
        total_ok += ok
        total_temp += len(temp)
        total_missing += len(missing)
        if temp:
            pages_with_temp += 1
        if missing:
            pages_with_missing += 1
            if len(missing_examples) < 10:
                missing_examples.append((str(md.relative_to(root)), missing[0]))
    res = root / "resources"
    res_files = [f for f in res.iterdir() if f.is_file()] if res.exists() else []
    print("root", root.name)
    print("md_files", len(mds))
    print("refs", total_refs, "ok", total_ok, "temp", total_temp, "missing", total_missing)
    print("pages_with_temp", pages_with_temp, "pages_with_missing", pages_with_missing)
    print("resource_files", len(res_files))
    for rel, sample in missing_examples:
        print("MISSING", rel, sample)
    return total_temp == 0 and total_missing == 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("用法: py audit-export-images.py 导出目录")
    ok = audit(Path(sys.argv[1]))
    raise SystemExit(0 if ok else 1)
