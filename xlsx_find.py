#!/usr/bin/env python3
"""xlsx-find: search every sheet of an .xlsx workbook for a value and list where it is.

Prints sheet name and cell address for each match (any row or column, hidden sheets
included). Standard library only, no Excel or openpyxl needed.
"""
import argparse
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}


def _text(si):
    return "".join(t.text or "" for t in si.iter("{%s}t" % NS["m"]))


def sheets(z):
    """Return [(sheet name, path inside zip)] in workbook order."""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = {r.get("Id"): r.get("Target") for r in rels.findall("pr:Relationship", NS)}
    out = []
    for s in wb.find("m:sheets", NS):
        t = target[s.get("{%s}id" % NS["r"])]
        t = t.lstrip("/")
        out.append((s.get("name"), t if t.startswith("xl/") else "xl/" + t))
    return out


def shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    return [_text(si) for si in root.findall("m:si", NS)]


def find(path, query, exact=False, case=False):
    q = query if case else query.lower()
    hits = []
    with zipfile.ZipFile(path) as z:
        ss = shared_strings(z)
        for name, p in sheets(z):
            root = ET.fromstring(z.read(p))
            for c in root.iter("{%s}c" % NS["m"]):
                t = c.get("t")
                v = c.find("m:v", NS)
                if t == "s" and v is not None:
                    val = ss[int(v.text)]
                elif t == "inlineStr":
                    is_ = c.find("m:is", NS)
                    val = _text(is_) if is_ is not None else ""
                elif v is not None and v.text is not None:
                    val = v.text
                else:
                    continue
                cmp = val if case else val.lower()
                if (cmp == q) if exact else (q in cmp):
                    hits.append((name, c.get("r"), val))
    return hits


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("file")
    ap.add_argument("value")
    ap.add_argument("--exact", action="store_true", help="whole-cell match instead of contains")
    ap.add_argument("--case", action="store_true", help="case-sensitive")
    a = ap.parse_args(argv)
    hits = find(a.file, a.value, a.exact, a.case)
    for sheet, cell, val in hits:
        print("%s!%s\t%s" % (sheet, cell, val))
    print("%d match(es)" % len(hits), file=sys.stderr)
    return 0 if hits else 1


if __name__ == "__main__":
    sys.exit(main())
