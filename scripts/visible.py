#!/usr/bin/env python3
"""Flag visible-text discrepancies between a DOCX and a renderer's whole PDF."""
import argparse
from collections import Counter
import json
import sys
import unicodedata
from pypdf import PdfReader
from template import DOC, W, parse, read_package


def normalize(s):
    return "".join(c for c in unicodedata.normalize("NFKC", s)
                   if not c.isspace() and unicodedata.category(c) != "Cf")


def paragraphs(blob):
    root = parse(blob)
    for i, p in enumerate(root.iter(W+"p")):
        if any(a.tag == W+"del" or a.tag.endswith("}Fallback") for a in p.iterancestors()):
            continue
        words = []
        for t in p.iter(W+"t"):
            if next(t.iterancestors(W+"p")) is not p:
                continue
            run = t.getparent()
            hidden = run.find(W+"rPr/"+W+"vanish")
            if hidden is None or hidden.get(W+"val") in ("0","false","off"):
                words.append(t.text or "")
        word = normalize("".join(words))
        if word:
            yield i, word


def coverage(parts, texts):
    pages = [normalize(t) for t in texts]
    full = "".join(pages)
    report = dict(pages=len(pages), characters_per_page=list(map(len, pages)),
                  empty_text_pages=[i+1 for i,t in enumerate(pages) if not t],
                  suspicious_glyphs={c: full.count(c) for c in "�□\x00" if c in full},
                  unmatched=[])
    for name, blob in parts.items():
        if not (name == DOC or (name.startswith(("word/header","word/footer")) and name.endswith(".xml"))):
            continue
        seen = Counter()
        for i, s in paragraphs(blob):
            seen[s] += 1
            if (s not in full or (seen[s] > 1 and full.count(s) < seen[s])):
                report["unmatched"].append({"part":name, "p":i, "preview":s[:70]})
    return report


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("docx")
    cli.add_argument("pdf")
    args = cli.parse_args()
    _, data = read_package(args.docx)
    report = coverage(data, [p.extract_text() for p in PdfReader(args.pdf).pages])
    # Subset fonts and fallback faces can be emitted in separate PDF text streams.
    # A coordinate-ordered reading can recover text in its displayed order.
    if report["unmatched"]:
        try:
            import pdfplumber
        except ImportError:
            pass
        else:
            with pdfplumber.open(args.pdf) as pdf:
                visual = coverage(data, [p.extract_text(y_tolerance=3) or "" for p in pdf.pages])
            missing = {(x["part"], x["p"]) for x in visual["unmatched"]}
            report["unmatched"] = [x for x in report["unmatched"] if (x["part"], x["p"]) in missing]
            report["checked_visual_order"] = True
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if not report["pages"] or report["unmatched"] or report["empty_text_pages"] or report["suspicious_glyphs"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
