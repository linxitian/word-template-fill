#!/usr/bin/env python3
"""Inspect native PDF layout; compare selected lines or horizontal rules in points."""
import argparse
import json
import math
import re
import sys
from pathlib import Path
from statistics import median

import pdfplumber


def clean(s):
    return "".join(s.split())


def face(char):
    return re.sub(r"^[A-Z]{6}\+", "", char["fontname"])


def glyphs(page):
    for line in page.extract_text_lines(return_chars=True):
        chars = [c for c in line["chars"] if clean(c["text"])]
        if chars:
            yield chars


def rules(page, bounds):
    top, bottom = bounds
    return sorted((round(o["top"], 2), round(o["x0"], 2), round(o["x1"], 2),
                   round(o["linewidth"] if o["object_type"] == "line" else o["height"], 2))
                  for o in page.lines + page.rects if top <= o["top"] <= bottom
                  and o["width"] > 0 and o["width"] > o["height"] * 10)


def locate(page, token):
    key = clean(token)
    if not key:
        raise ValueError("use a nonempty anchor")
    hits = []
    for chars in glyphs(page):
        joined = "".join(clean(c["text"]) for c in chars)
        index = [c for c in chars for _ in clean(c["text"])]
        for start in re.finditer(re.escape(key), joined):
            hits.append(index[start.start():start.end()])
    if len(hits) != 1:
        raise ValueError(f"{token!r}: expected one match on page {page.page_number}, got {len(hits)}")
    return hits[0]


def baseline(page, row):
    # The top of the glyph box depends on the font, even for the same baseline.
    if page.rotation or any(not c["upright"] or abs(c["matrix"][1]) > 1e-5
                            or c["matrix"][0] <= 0 for c in row):
        raise ValueError("pitch requires horizontal text on an unrotated page")
    return page.bbox[3] - median(c["matrix"][5] for c in row)


def pitches(page, tokens):
    if (not isinstance(tokens, list) or len(tokens) < 2
            or not all(isinstance(t, str) for t in tokens)):
        raise ValueError("pitch needs at least two consecutive line anchors per page")
    heights = [baseline(page, locate(page, t)) for t in tokens]
    gaps = [y - x for x, y in zip(heights, heights[1:])]
    if any(g <= 0 for g in gaps):
        raise ValueError(f"page {page.page_number}: select distinct lines in top-to-bottom order")
    return gaps


def inventory(pdf):
    for p in pdf.pages:
        print(f"page {p.page_number}   {p.width:.2f} x {p.height:.2f} pt")
        for row in glyphs(p):
            first = row[0]
            fonts = list(dict.fromkeys(f"{face(c)} {c['size']:.1f}" for c in row))
            try:
                y = f"{baseline(p, row):.2f}"
            except ValueError:
                y = "n/a"
            print(f"  x={first['x0']:.2f} top={first['top']:.2f} base={y}  {','.join(fonts)}  "
                  + "".join(c["text"] for c in row)[:80])
        print("  rules [top,x0,x1,stroke]", rules(p, (0,p.height)))


def compare(a, b, group):
    allowed = {"page","out_page","anchors","rules","pitch","relative","tolerance_pt"}
    if set(group)-allowed or not any(group.get(k) for k in ("anchors","rules","pitch")):
        raise ValueError("use anchors, rules or pitch and known keys only")
    page = group["page"]
    out = group.get("out_page",page)
    if not 1 <= page <= len(a.pages) or not 1 <= out <= len(b.pages):
        raise ValueError("page out of bounds")
    ref, result = a.pages[page-1], b.pages[out-1]
    eps = float(group.get("tolerance_pt",0.5))
    if not math.isfinite(eps) or eps < 0:
        raise ValueError("tolerance_pt must be finite and nonnegative")
    errors = []
    def check(name,x,y):
        if not abs(x-y) <= eps:
            errors.append(f"{name}: {x:.2f} -> {y:.2f} pt")
    check("width", ref.width, result.width)
    check("height", ref.height, result.height)
    stats = dict(page=page,out_page=out)
    if "pitch" in group:
        spec = group["pitch"]
        if not isinstance(spec, dict) or set(spec) != {"source", "target"}:
            raise ValueError("pitch requires source and target line anchors")
        original = pitches(ref, spec["source"])
        actual = pitches(result, spec["target"])
        expected = median(original)
        if max(original) - min(original) > eps:
            raise ValueError(f"page {page}: inconsistent reference pitch, select one text role")
        for i, gap in enumerate(actual):
            check(f"pitch {spec['target'][i]!r} to {spec['target'][i+1]!r}", expected, gap)
        stats["pitch_pt"] = dict(reference=round(expected, 2), measured=[round(g, 2) for g in actual])
    if "rules" in group:
        before, after = [rules(p, group["rules"]) for p in (ref,result)]
        if not before or len(before) != len(after):
            errors.append(f"expected nonempty matching rules, got {len(before)} -> {len(after)}")
        for j,(left,right) in enumerate(zip(before,after)):
            for key,u,v in zip(("top","x0","x1","thickness"),left,right):
                check(f"rule {j+1} {key}",u,v)
        stats["rules"] = after
    if group.get("anchors"):
        delta = None
        anchors = group["anchors"]
        if not isinstance(anchors,list) or (group.get("relative") and len(anchors)<2):
            raise ValueError("relative comparison needs at least two anchors")
        for text in anchors:
            left,right = locate(ref,text),locate(result,text)
            if delta is None:
                delta = right[0]["top"]-left[0]["top"] if group.get("relative") else 0
            for u,v in zip(left,right):
                if face(u)!=face(v):
                    errors.append(f"{text!r} font: {face(u)} -> {face(v)}")
                check(f"{text!r} size",u["size"],v["size"])
                check(f"{text!r} x",u["x0"],v["x0"])
                check(f"{text!r} top",u["top"]+delta,v["top"])
            stats.setdefault("anchors",[]).append([text,round(right[0]["x0"],2),round(right[0]["top"],2)])
        stats["offset_pt"] = round(delta,2)
    stats["differences"] = list(dict.fromkeys(errors))
    return stats


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("reference")
    cli.add_argument("result",nargs="?")
    cli.add_argument("--plan",type=Path)
    args = cli.parse_args()
    with pdfplumber.open(args.reference) as ref:
        if not args.result and not args.plan:
            return inventory(ref)
        if not args.plan or not args.result:
            cli.error("supply both the second PDF and --plan")
        plan = json.loads(args.plan.read_text(encoding="utf-8"))
        if not isinstance(plan,list) or not plan:
            cli.error("expected a nonempty list of checks")
        with pdfplumber.open(args.result) as result:
            reports = [compare(ref,result,g) for g in plan]
        print(json.dumps(reports,ensure_ascii=False,indent=2))
        if any(r["differences"] for r in reports):
            sys.exit(1)


if __name__ == "__main__":
    try:
        main()
    except (ValueError,KeyError,OSError) as exc:
        sys.exit(f"layout: {exc}")
