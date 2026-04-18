#!/usr/bin/env python3
"""Workaround: strip aliased namespace declarations from a docx's
<w:document> root.

Rule: remove every `xmlns:<prefix><digits>="<uri>"` declaration when
an `xmlns:<base>="<uri>"` (same URI, no trailing digits) already
exists on the same element. Body content is not modified, since
aliased prefixes are never actually referenced.
"""
import re
import shutil
import sys
import zipfile
from pathlib import Path


ROOT_RE = re.compile(rb"<w:document\b[^>]*>", re.DOTALL)
DECL_RE = re.compile(rb' xmlns:([A-Za-z][A-Za-z0-9]*)="([^"]+)"')


def dedupe_root_namespaces(xml: bytes) -> tuple[bytes, int]:
    m = ROOT_RE.search(xml)
    if not m:
        return xml, 0
    root = m.group(0)
    decls = DECL_RE.findall(root)
    decl_uris: dict[bytes, bytes] = dict(decls)
    dropped = 0

    def is_alias(prefix: bytes, uri: bytes) -> bool:
        for i in range(len(prefix) - 1, 0, -1):
            base, tail = prefix[:i], prefix[i:]
            if (tail.isdigit()
                    and decl_uris.get(base) == uri
                    and base != prefix):
                return True
        return False

    def replacer(match: "re.Match[bytes]") -> bytes:
        nonlocal dropped
        prefix, uri = match.group(1), match.group(2)
        if is_alias(prefix, uri):
            dropped += 1
            return b""
        return match.group(0)

    new_root = DECL_RE.sub(replacer, root)
    return xml[: m.start()] + new_root + xml[m.end():], dropped


def fix(docx_path: Path) -> int:
    tmp = docx_path.with_suffix(".docx.tmp")
    dropped = 0
    with zipfile.ZipFile(docx_path, "r") as src, \
         zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "word/document.xml":
                data, dropped = dedupe_root_namespaces(data)
            dst.writestr(item, data)
    shutil.move(str(tmp), str(docx_path))
    return dropped


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("usage: fix_namespaces.py <path/to/file.docx>")
    n = fix(Path(sys.argv[1]))
    print(f"Removed {n} aliased namespace declarations.")
