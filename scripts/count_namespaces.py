#!/usr/bin/env python3
"""Diagnostic: count aliased namespace declarations on a docx's
<w:document> root.

Prints a per-URI summary of duplicate prefix declarations. An alias
is any `xmlns:<prefix><digits>` whose base (letters-only) prefix is
also declared against the same URI. Exits non-zero if any aliases
are found, so the script can double as a CI assertion.
"""
import re
import sys
import zipfile
from collections import defaultdict
from pathlib import Path


DECL_RE = re.compile(rb' xmlns:([A-Za-z][A-Za-z0-9]*)="([^"]+)"')


def root_element(xml: bytes) -> bytes:
    m = re.search(rb"<w:document\b[^>]*>", xml, re.DOTALL)
    if not m:
        raise ValueError("<w:document> root not found")
    return m.group(0)


def classify(prefix: bytes, uri: bytes,
             decls: dict[bytes, bytes]) -> bytes | None:
    """Return the base prefix if this is an alias, else None."""
    for i in range(len(prefix) - 1, 0, -1):
        base, tail = prefix[:i], prefix[i:]
        if tail.isdigit() and decls.get(base) == uri and base != prefix:
            return base
    return None


def main(docx_path: Path) -> int:
    with zipfile.ZipFile(docx_path) as z:
        xml = z.read("word/document.xml")
    root = root_element(xml)
    decls = dict(DECL_RE.findall(root))
    grouped: dict[bytes, list[bytes]] = defaultdict(list)
    aliases = 0
    for prefix, uri in DECL_RE.findall(root):
        base = classify(prefix, uri, decls)
        if base is not None:
            aliases += 1
            grouped[base].append(prefix)

    print(f"{docx_path}: {len(decls)} total xmlns decls on root, "
          f"{aliases} aliased")
    for base, aliased in sorted(grouped.items()):
        print(f"  {base.decode()} has {len(aliased)} aliases: "
              f"{aliased[0].decode()}..{aliased[-1].decode()}")
    return 1 if aliases > 0 else 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("usage: count_namespaces.py <path/to/file.docx>")
    sys.exit(main(Path(sys.argv[1])))
