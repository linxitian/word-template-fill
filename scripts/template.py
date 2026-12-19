#!/usr/bin/env python3
"""Inspect or fill existing WordprocessingML parts without a whole-document save."""
import argparse
import copy
import hashlib
import io
import json
import posixpath
import re
import sys
from pathlib import Path
from zipfile import ZipFile, BadZipFile, ZIP_DEFLATED

from lxml import etree as ET

DOC = "word/document.xml"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
STORY = re.compile(r"word/(document|header[^/]*|footer[^/]*|footnotes|endnotes|comments)\.xml$")
XML = ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)


def require(ok, why):
    if not ok:
        raise ValueError(why)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def read_package(path):
    raw = Path(path).read_bytes()
    with ZipFile(io.BytesIO(raw)) as z:
        names = z.namelist()
        require(len(set(names)) == len(names), "duplicate package paths")
        require(DOC in names and "[Content_Types].xml" in names, "expected a Word Open XML package")
        parts = {name: z.read(name) for name in names}
    return sha(raw), parts


def parse(blob):
    root = ET.fromstring(blob, parser=XML)
    require(not root.getroottree().docinfo.doctype, "unexpected DTD in Word XML")
    return root


def serialize(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def at(seq, i):
    require(type(i) is int and 0 <= i < len(seq), f"index {i!r} out of range")
    return seq[i]


def strict(obj, allowed):
    require(isinstance(obj, dict), "expected a JSON object")
    require(not set(obj).difference(allowed), f"unknown key(s): {sorted(set(obj).difference(allowed))}")


def relpath(name):
    folder, base = posixpath.split(name)
    return posixpath.join(folder, "_rels", base + ".rels")


def rels_for(data, name):
    path = relpath(name)
    return {r.get("Id"): r for r in parse(data[path])} if path in data else {}


def target(name, rel):
    if rel is None or rel.get("TargetMode") == "External":
        return None
    return posixpath.normpath(posixpath.join(posixpath.dirname(name), rel.get("Target"))).lstrip("/")


def compact(node):
    if node is None:
        return None
    return re.sub(r' xmlns(?::[\w.-]+)?="[^"]*"', '', ET.tostring(node, encoding="unicode", with_tail=False))


def props(run):
    return compact(run.find(W + "rPr"))


def text_of(node):
    return "".join(t.text or "" for t in node.iter(W + "t"))


def loc(node):
    return node.getroottree().getpath(node)


def frames(root, data, name):
    rels = rels_for(data, name)
    for i, drawing in enumerate(root.iter(W+"drawing")):
        frame = next((x for x in drawing if x.tag in (WP+"inline", WP+"anchor")), None)
        if frame is None:
            continue
        blips = list(frame.iter(A+"blip"))
        extent = frame.find(WP+"extent")
        desc = frame.find(WP+"docPr")
        yield dict(drawing=i, path=loc(drawing), layout=ET.QName(frame).localname,
                   size_emu=dict(extent.attrib) if extent is not None else {},
                   label=dict(desc.attrib) if desc is not None else {},
                   images=[(b.get(R+"embed"), target(name, rels.get(b.get(R+"embed")))) for b in blips])


def inspect(path, detail):
    digest, data = read_package(path)
    report = {"sha256": digest, "source": str(Path(path).resolve()), "parts": {}, "stories": {}}
    if not detail:
        print("sha256", digest)
    for name, blob in data.items():
        report["parts"][name] = {"bytes": len(blob), "sha256": sha(blob)}
        if name.endswith(".rels"):
            report["parts"][name]["relations"] = [dict(r.attrib) for r in parse(blob)]
        if not STORY.fullmatch(name):
            continue
        root = parse(blob)
        paragraphs = []
        meta = report["stories"][name] = {
            "paragraphs": paragraphs, "drawings": list(frames(root, data, name)),
            "sections": [compact(s) for s in root.iter(W+"sectPr")],
            "tables": [{"path": loc(t), "properties": compact(t.find(W+"tblPr")),
                        "grid": compact(t.find(W+"tblGrid")),
                        "rows": [compact(x.find(W+"trPr")) for x in t.findall(W+"tr")],
                        "cells": [compact(x.find(W+"tcPr")) for x in t.iter(W+"tc")]}
                       for t in root.iter(W+"tbl")],
            "fields": [s.text for s in root.iter(W+"instrText")] +
                      [s.get(W+"instr") for s in root.iter(W+"fldSimple")],
            "controls": [{"path":loc(s),"properties":compact(s.find(W+"sdtPr")),
                          "text":text_of(s)} for s in root.iter(W+"sdt")]}
        if not detail:
            print(f"\n{name}: {len(meta['sections'])} sections, {len(meta['tables'])} tables",
                  "fields", meta["fields"], "controls", len(meta["controls"]))
        for i, p in enumerate(root.iter(W+"p")):
            runs = p.findall(W+"r")
            flags = sorted({ET.QName(x).localname for x in p.iter() if isinstance(x.tag, str)
                            and x.tag in {W+k for k in ("tab","br","drawing","pict","object","sdt","fldChar",
                                                       "hyperlink","bookmarkStart","sectPr","del","ins","fldSimple")}})
            own_text = "".join(t.text or "" for t in p.iter(W+"t") if next(t.iterancestors(W+"p")) is p)
            style = p.find(W+"pPr/"+W+"pStyle")
            row = dict(p=i, path=loc(p), text=own_text, flags=flags, style=style.get(W+"val") if style is not None else None,
                       pPr=compact(p.find(W+"pPr")), runs=[dict(text=text_of(r), rPr=props(r)) for r in runs])
            paragraphs.append(row)
            if not detail:
                print(f"{i:>4} {row['path'].split('w:body/')[-1]} [{row['style'] or '-'}] {','.join(flags)} {own_text!r}")
        if not detail:
            for pic in meta["drawings"]:
                print("  drawing", pic)
    if detail:
        for name in ("word/styles.xml", "word/numbering.xml"):
            if name in data:
                report["parts"][name]["definitions"] = [compact(x) for x in parse(data[name])]
        print(json.dumps(report, ensure_ascii=False, indent=2))


def plain_run(r):
    return r.tag == W+"r" and all(x.tag in (W+"rPr", W+"t") for x in r)


def in_field(node):
    """Word can open a complex field in one paragraph and close it in another."""
    depth = 0
    for item in node.getroottree().getroot().iter():
        if item is node:
            return depth > 0
        if item.tag == W+"fldChar":
            event = item.get(W+"fldCharType")
            depth += (event == "begin") - (event == "end")
            require(depth >= 0, "unbalanced field markers")
    raise ValueError("detached target")


def fill_control(root, spec):
    strict(spec, {"part", "tag", "expect", "text"})
    label = spec["tag"]
    require(isinstance(label, str) and label, "need nonempty control tag")
    matches = [s for s in root.iter(W+"sdt") if any(
        t.get(W+"val") == label for t in s.findall(W+"sdtPr/"+W+"tag"))]
    require(len(matches) == 1, f"need exactly one control tagged {label!r}")
    control = matches[0]
    pr = control.find(W+"sdtPr")
    content = control.find(W+"sdtContent")
    require(pr.find(W+"text") is not None and content is not None, "expected plain text control")
    require(not any(ET.QName(x).localname in {"lock", "dataBinding", "showingPlcHdr", "temporary",
                                            "repeatingSection","repeatingSectionItem"} for x in pr.iter()),
            "locked, bound, temporary, repeating or placeholder control")
    require(not in_field(control) and not any(a.tag in (W+"sdt",W+"ins",W+"del",W+"fldSimple",
            W+"moveFrom",W+"moveTo") for a in control.iterancestors()), "structured ancestor")
    block = content[0] if len(content) == 1 and content[0].tag == W+"p" else content
    require(text_of(content) == spec["expect"] and spec["expect"], "check current control value")
    replace(block, {"old":spec["expect"], "text":spec["text"]})


def plain(p):
    require(all(x.tag == W+"pPr" or plain_run(x) for x in p),
            "structured paragraph: use a targeted simple run or a scoped XML edit")


def put(t, value):
    require(isinstance(value, str) and not re.search(r"[\t\r\n]", value), "use native paragraph/tab/break nodes")
    t.text = value
    if value != value.strip():
        t.set(SPACE, "preserve")


def set_run(r, value):
    require(plain_run(r), "run contains a field, object, line break or other structure")
    nodes = r.findall(W+"t")
    if not nodes:
        nodes = [ET.SubElement(r, W+"t")]
    put(nodes[0], value)
    for t in nodes[1:]:
        put(t, "")


def apply_line_spacing(p, spec, source, target_index):
    """Transfer only the line-height attributes from an actual text paragraph."""
    strict(spec, {"p"})
    sample = at(source, spec["p"])
    require(any(plain_run(r) and text_of(r).strip() and not in_field(r)
                and r.find(W+"rPr/"+W+"vanish") is None for r in sample.findall(W+"r")),
            "choose a visible body paragraph as the line spacing source")
    require(not any(a.tag in {W+"del", W+"moveFrom", W+"fldSimple"} for a in sample.iterancestors()),
            "invalid line spacing source")
    plain(p)
    require(p.find(W+"pPr/"+W+"pPrChange") is None, "revised paragraph properties")
    source_spacing = sample.find(W+"pPr/"+W+"spacing")
    keys = (W+"line", W+"lineRule")
    vals = {k:source_spacing.get(k) for k in keys
            if source_spacing is not None and k in source_spacing.attrib}
    if len(vals) != 2:
        # A missing direct value means inheritance, not necessarily single spacing.
        def context(node):
            style = node.find(W+"pPr/"+W+"pStyle")
            return (style.get(W+"val") if style is not None else None,
                    compact(node.find(W+"pPr/"+W+"numPr")),
                    next(node.iterancestors(W+"tc", W+"txbxContent", W+"footnote", W+"endnote"), None))
        # Compare the original containers. Expanding a preceding row can change paths.
        require(context(sample) == context(at(source, target_index)),
                "inherited spacing: use the same paragraph style and cell or resolve the style chain")
    pp = p.find(W+"pPr")
    if pp is None:
        if not vals:
            return
        pp = ET.Element(W+"pPr")
        p.insert(0, pp)
    spacing = pp.find(W+"spacing")
    if spacing is None:
        if not vals:
            return
        spacing = ET.Element(W+"spacing")
        following = {W+k for k in ("ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
                     "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId",
                     "cnfStyle", "rPr", "sectPr", "pPrChange")}
        index = next((i for i,child in enumerate(pp) if child.tag in following), len(pp))
        pp.insert(index, spacing)
    for key in keys:
        spacing.attrib.pop(key, None)
    spacing.attrib.update(vals)
    if not spacing.attrib and not len(spacing):
        pp.remove(spacing)


def apply_fonts(p, spec, source):
    """Borrow explicit typefaces from visible peer text, without copying list properties."""
    strict(spec, {"p", "run", "targets"})
    sample = at(source, spec["p"])
    run = at(sample.findall(W+"r"), spec["run"])
    require(plain_run(run) and text_of(run).strip() and not in_field(run),
            "choose a visible sample run, not the paragraph mark or a field")
    fonts = run.find(W+"rPr/"+W+"rFonts")
    require(fonts is not None and any(key != W+"hint" for key in fonts.attrib),
            "resolve inherited font from the style chain first")
    require(run.find(W+"rPr/"+W+"vanish") is None, "hidden font sample")
    runs = p.findall(W+"r")
    if "targets" in spec:
        require(isinstance(spec["targets"], list) and spec["targets"], "select the run indexes to style")
        selected = [at(runs,k) for k in spec["targets"]]
    else:
        plain(p)
        selected = runs
    require(selected and all(plain_run(r) and not in_field(r) for r in selected),
            "select ordinary text runs outside fields")
    def copy_into(parent):
        props = parent.find(W+"rPr")
        if props is None:
            props = ET.Element(W+"rPr")
            parent.insert(0 if parent.tag == W+"r" else len(parent),props)
        if props.find(W+"rFonts") is not None:
            props.remove(props.find(W+"rFonts"))
        props.insert(1 if props.find(W+"rStyle") is not None else 0,copy.deepcopy(fonts))
    for r in selected:
        copy_into(r)
    if "targets" not in spec:
        pp = p.find(W+"pPr")
        if pp is None:
            pp = ET.Element(W+"pPr")
            p.insert(0,pp)
        require(pp.find(W+"sectPr") is None and pp.find(W+"pPrChange") is None,
                "do not style a section break or revised paragraph")
        copy_into(pp)


def replace(p, e):
    runs = p.findall(W+"r")
    if "runs" in e:
        require(bool(e["runs"]) and isinstance(e["runs"], dict), "supply run indexes and text")
        for j, value in e["runs"].items():
            require(re.fullmatch(r"0|[1-9]\d*", j), "invalid run number")
            run = at(runs, int(j))
            require(not in_field(run), "target run is part of a field")
            set_run(run, value)
        return
    plain(p)
    value = e["text"]
    if "old" not in e:
        require(not text_of(p).strip(), "nonempty paragraph: provide a unique old span or explicit runs")
        if not runs:
            run = ET.SubElement(p, W+"r")
            rp = p.find(W+"pPr/"+W+"rPr")
            if rp is not None:
                run.append(copy.deepcopy(rp))
            runs = [run]
        require(len(runs) == 1, "several whitespace runs: choose explicit runs to preserve formatting")
        set_run(runs[0], value)
        return
    old, whole = e["old"], text_of(p)
    require(isinstance(old, str) and old and whole.count(old) == 1, "old must match exactly once")
    start = whole.index(old)
    end = start + len(old)
    pos, spans = 0, []
    for t in p.iter(W+"t"):
        stop = pos + len(t.text or "")
        if pos < end and start < stop and stop > pos:
            spans.append((t, max(0, start-pos), min(stop, end)-pos))
        pos = stop
    require(len({props(t.getparent()) for t, _, _ in spans}) == 1, "mixed formatting: edit each run explicitly")
    for j, (t, left, right) in enumerate(spans):
        put(t, t.text[:left] + (value if j == 0 else "") + t.text[right:])


def check_plain_block(p):
    plain(p)
    require(p.getparent().tag in (W+"body", W+"tc", W+"hdr", W+"ftr"), "not an ordinary body/cell paragraph")
    require(not any(x.tag in (W+"sectPr", W+"pageBreakBefore", W+"numPr", W+"pPrChange", W+"rPrChange")
                    for x in p.iter()), "structural break, list or revision")


def clone_block(node):
    new = copy.deepcopy(node)
    for p in new.iter(W+"p"):
        for attr in list(p.attrib):
            if ET.QName(attr).localname in ("paraId", "textId"):
                del p.attrib[attr]
    return new


def repeat_rows(root, spec):
    """Extend a simple data row, keeping its physical cells, styles and native grid."""
    strict(spec, {"part", "table", "row", "values"})
    table = at(list(root.iter(W+"tbl")), spec["table"])
    row = at(table.findall(W+"tr"), spec["row"])
    require(not any(x.tag in (W+"sdt",W+"del",W+"ins",W+"moveFrom",W+"moveTo") for x in row.iterancestors())
            and not in_field(row), "structured table")
    require(not any(x.tag in {W+t for t in ("tblHeader","vMerge","hMerge","trPrChange","tcPrChange",
                                              "cellIns","cellDel","cellMerge","ins","del")} for x in row.iter()),
            "header, revision or vertical merge: clone a verified row group manually")
    require(all(x.tag in (W+"tblPrEx",W+"trPr",W+"tc") for x in row), "complex row")
    cells = row.findall(W+"tc")
    require(cells and isinstance(spec["values"], list) and spec["values"], "expected nonempty rows")
    for cell in cells:
        ps = cell.findall(W+"p")
        require(len(ps) == 1 and all(x.tag in (W+"p", W+"tcPr") for x in cell),
                "use one simple paragraph per physical cell")
        check_plain_block(ps[0])
    cursor = row
    for values in spec["values"]:
        require(isinstance(values, list) and len(values) == len(cells), "check physical cell count")
        new = clone_block(row)
        for cell, value in zip(new.findall(W+"tc"), values):
            p = cell.find(W+"p")
            if text_of(p):
                replace(p, {"text":value, "old":text_of(p)})
            else:
                replace(p, {"text":value})
        cursor.addnext(new)
        cursor = new


def clone_after(p, values):
    check_plain_block(p)
    require(isinstance(values, list) and values, "after must be a nonempty list")
    cursor = p
    for value in values:
        new = clone_block(p)
        require(len(new.findall(W+"r")) <= 1, "only clone a single-format paragraph")
        for t in new.iter(W+"t"):
            t.text = ""
        replace(new, {"text": value})
        cursor.addnext(new)
        cursor = new


def check_flow_paragraph(p):
    """Allow self-contained example text, lists, soft breaks and inline pictures."""
    require(p.getparent().tag in (W+"body", W+"tc") and
            not any(a.tag in (W+"sdt", W+"ins", W+"del", W+"moveFrom", W+"moveTo",
                              W+"txbxContent", W+"fldSimple") for a in p.iterancestors()),
            "reflow requires ordinary body or cell paragraphs")
    require(all(child.tag in (W+"pPr", W+"r") for child in p),
            "reflow would remove a bookmark, control or other structure")
    require(not any(x.tag in (W+"sectPr", W+"pageBreakBefore", W+"pPrChange", W+"rPrChange",
                              W+"del", W+"ins", W+"moveFrom", W+"moveTo") for x in p.iter()),
            "keep section breaks, page breaks and revisions outside reflow")
    fields, code = [], []
    for r in p.findall(W+"r"):
        for obj in r:
            if obj.tag == W+"br":
                require(obj.get(W+"type","textWrapping") == "textWrapping", "hard break in reflow")
            elif obj.tag == W+"drawing":
                blips = list(obj.iter(A+"blip"))
                require(obj.find(WP+"inline") is not None and len(blips) == 1
                        and obj.find(".//{http://schemas.openxmlformats.org/drawingml/2006/picture}pic") is not None
                        and blips[0].get(R+"embed") and not blips[0].get(R+"link")
                        and obj.find(".//"+W+"p") is None, "not a simple inline picture")
            elif obj.tag == W+"fldChar":
                fields.append(obj.get(W+"fldCharType"))
            elif obj.tag == W+"instrText":
                code.append(obj.text or "")
            else:
                require(obj.tag in (W+"rPr", W+"t", W+"tab", W+"lastRenderedPageBreak"),
                        "complex content in reflow: use a scoped XML edit")
    require((not fields and not code) or
            (fields == ["begin","separate","end"] and
             re.match(r"^\s*HYPERLINK\s", "".join(code), re.I)),
            "preserve non-link and cross-paragraph fields")


def flow_text(sample, spec):
    """Keep the paragraph and run properties, without carrying over sample content."""
    strict(spec, {"from","text","run"})
    plain(sample)
    runs = sample.findall(W+"r")
    choices = [r for r in runs if text_of(r).strip() and r.find(W+"rPr/"+W+"vanish") is None]
    require(choices, "pick a visible text exemplar for reflow")
    if "run" in spec:
        donor = at(runs, spec["run"])
        require(donor in choices, "select a visible text run")
    else:
        require(len({props(r) for r in choices}) == 1, "mixed exemplar: specify the run to borrow")
        donor = choices[0]
    new = clone_block(sample)
    for r in new.findall(W+"r"):
        new.remove(r)
    run = ET.SubElement(new, W+"r")
    rp = donor.find(W+"rPr")
    if rp is not None:
        run.append(copy.deepcopy(rp))
    set_run(run, spec["text"])
    return new


def flow_picture(data, sample, spec, folder, uid):
    """Borrow an inline image paragraph and fit new content at its original width."""
    strict(spec, {"from","image"})
    image = spec["image"]
    strict(image, {"file","alt"})
    require(isinstance(image.get("alt"), str) and image["alt"].strip(), "supply image alt text")
    require(not text_of(sample).strip() and len(list(sample.iter(W+"drawing"))) == 1
            and all(x.tag in (W+"rPr", W+"drawing") for r in sample.findall(W+"r") for x in r),
            "choose a standalone inline picture")
    new = clone_block(sample)
    frame = next(new.iter(WP+"inline"))
    blip = next(frame.iter(A+"blip"))
    require(not any(k.startswith(R) for x in frame.iter() if x is not blip for k in x.attrib),
            "linked picture, fallback or hyperlink: use a scoped edit")
    require(not any(any(int(v) for v in crop.attrib.values()) for crop in frame.iter(A+"srcRect")),
            "cropped picture: fit the new image to its frame explicitly")
    blob, ext, (width,height) = bitmap(folder / image["file"])
    blip.set(R+"embed", add_media(data, DOC, blob, ext))
    extent = frame.find(WP+"extent")
    require(extent is not None and frame.find(WP+"docPr") is not None, "missing inline picture geometry")
    for box in [extent, *frame.iterfind(".//"+A+"xfrm/"+A+"ext")]:
        box.set("cy", str(round(int(box.get("cx"))*height/width)))
    for tag in (WP+"docPr","{http://schemas.openxmlformats.org/drawingml/2006/picture}cNvPr"):
        for prop in frame.iter(tag):
            prop.set("id",str(uid))
            prop.set("name",f"Picture {uid}")
            prop.attrib.pop("title",None)
            prop.attrib.pop("descr",None)
    frame.find(WP+"docPr").set("descr",image["alt"])
    for k in list(frame.attrib):
        if ET.QName(k).localname in ("anchorId","editId"):
            del frame.attrib[k]
    return new


def reflow(data, root, current, specs, folder, seen):
    """Replace explicit original ranges with independently ordered, reusable exemplars."""
    require(isinstance(specs,list) and specs, "expected nonempty reflow array")
    originals = list(parse(data[DOC]).iter(W+"p"))
    used_ids = {int(x.get("id")) for x in root.iter(WP+"docPr")}
    uid = 0
    removed_images, checked = set(), set()
    for spec in specs:
        strict(spec, {"start","end","blocks"})
        lo, hi, blocks = spec["start"], spec["end"], spec["blocks"]
        first,last = at(current,lo),at(current,hi)
        require(lo <= hi and isinstance(blocks,list), "bad reflow range or blocks")
        parent = first.getparent()
        old = current[lo:hi+1]
        require(parent is not None and last.getparent() is parent and
                list(parent)[parent.index(first):parent.index(last)+1] == old,
                "reflow must be contiguous and cannot cross tables, cells or other edits")
        require(not in_field(first), "reflow begins inside a field")
        for i,p in enumerate(old,lo):
            require((DOC,"p",i) not in seen and compact(p) == compact(originals[i]),
                    f"reflow overlaps another edit at p={i}")
            check_flow_paragraph(p)
            removed_images.update(b.get(R+"embed") for b in p.iter(A+"blip") if b.get(R+"embed"))
        for block in blocks:
            require(isinstance(block,dict), "expected a reflow block")
            sample = at(originals,block["from"])
            if sample not in checked:
                check_flow_paragraph(sample)
                require(not in_field(sample), "do not sample text inside a field")
                checked.add(sample)
            require(sample.getparent() is originals[lo].getparent(),
                    "use a format exemplar in the same body or cell")
            if "image" in block:
                uid += 1
                while uid in used_ids:
                    uid += 1
                new = flow_picture(data, sample, block, folder, uid)
            else:
                new = flow_text(sample, block)
            first.addprevious(new)
        for p in old:
            parent.remove(p)
        if parent.tag == W+"tc":
            require(len(parent) and parent[-1].tag == W+"p", "keep a final paragraph in the cell")
        else:
            require(any(n.tag in (W+"p",W+"tbl") for n in parent), "empty document")
    return removed_images


def prune_flow_pictures(data, root, candidates):
    """Only unlink replaced pictures, retaining every other part's shared assets."""
    used = {v for node in root.iter() for k,v in node.attrib.items() if k.startswith(R)}
    path = relpath(DOC)
    if not candidates - used or path not in data:
        return
    rels = parse(data[path])
    dropped = set()
    for rel in list(rels):
        name = target(DOC, rel)
        if (rel.get("Id") in candidates - used and rel.get("Type") == R[1:-1]+"/image"
                and name in data and name.startswith("word/media/")):
            dropped.add(name)
            rels.remove(rel)
    if not dropped:
        return
    data[path] = serialize(rels)
    for member,blob in data.items():
        if not member.endswith(".rels"):
            continue
        folder,filename = posixpath.split(member)
        owner = posixpath.join(posixpath.dirname(folder),filename[:-5])
        for rel in parse(blob):
            dropped.discard(target(owner,rel))
    # Keep explicitly declared parts, including nonstandard and opaque formats.
    for entry in parse(data["[Content_Types].xml"]):
        dropped.discard(entry.get("PartName","").lstrip("/"))
    for name in dropped:
        del data[name]


def bitmap(filename):
    from PIL import Image
    blob = Path(filename).read_bytes()
    with Image.open(io.BytesIO(blob)) as im:
        require(im.format in ("PNG", "JPEG"), "use PNG or JPEG for new image data")
        require(im.getexif().get(274, 1) == 1, "normalize EXIF orientation before placing the image")
        im.load()
        return blob, ("png" if im.format == "PNG" else "jpeg"), im.size


def add_media(data, name, blob, ext):
    fname = f"word/media/fill-{sha(blob)[:20]}.{ext}"
    require(fname not in data or data[fname] == blob, "media name collision")
    data[fname] = blob
    relfile = relpath(name)
    rels = parse(data[relfile]) if relfile in data else ET.Element(REL+"Relationships", nsmap={None: REL[1:-1]})
    ids = {r.get("Id") for r in rels}
    rid = next("rId"+str(i) for i in range(1, len(ids)+2) if "rId"+str(i) not in ids)
    ET.SubElement(rels, REL+"Relationship", Id=rid, Type=R[1:-1]+"/image",
                  Target=posixpath.relpath(fname, posixpath.dirname(name)))
    data[relfile] = serialize(rels)
    ct = parse(data["[Content_Types].xml"])
    if not any(r.get("Extension", "").lower() == ext and r.get("ContentType") == "image/"+ext for r in ct):
        require(not any(r.get("Extension", "").lower() == ext for r in ct), "conflicting content type")
        ct.insert(0, ET.Element(CT+"Default", Extension=ext, ContentType="image/"+ext))
        data["[Content_Types].xml"] = serialize(ct)
    return rid


def place_image(data, root, name, spec, folder, p=None):
    blob, ext, size = bitmap(folder / spec["file"])
    if p is None:
        strict(spec, {"part","drawing","file","alt","expect_id"})
        drawing = at(list(root.iter(W+"drawing")), spec["drawing"])
        blips = list(drawing.iter(A+"blip"))
        require(len(blips) == 1 and blips[0].get(R+"link") is None and
                all(x.tag in (A+"extLst", A+"ext", "{http://schemas.microsoft.com/office/drawing/2010/main}useLocalDpi")
                    for x in blips[0].iterdescendants()),
                "complex image, effects or linked resource: inspect XML")
        require(not any(x.tag in (W+"sdt",W+"del",W+"ins",W+"moveFrom",W+"moveTo")
                        for x in drawing.iterancestors()) and not in_field(drawing), "protected picture context")
        b = blips[0]
        rid = b.get(R+"embed")
        require(rid and rid == spec["expect_id"], "unexpected original picture relationship")
        source = target(name, rels_for(data, name).get(rid))
        require(source in data and source.startswith("word/media/"), "unknown image source")
        from PIL import Image
        with Image.open(io.BytesIO(data[source])) as old:
            require(abs((size[0]*old.height)/(size[1]*old.width)-1) < .005, "match the original canvas aspect ratio first")
        require(not any(ET.QName(x).localname == "AlternateContent" for x in drawing.iterancestors()),
                "synchronized fallback drawing requires a scoped XML edit")
        b.set(R+"embed", add_media(data, name, blob, ext))
    else:
        strict(spec, {"file","width_mm","alt"})
        require(not text_of(p).strip(), "inline insertion requires an empty paragraph")
        check_plain_block(p)
        require(isinstance(spec.get("alt"), str) and spec["alt"].strip(), "give new figures an accessible description")
        from docx import Document
        from docx.shared import Mm
        mm = float(spec["width_mm"])
        require(0 < mm < 1000, "invalid width")
        tmp = Document()
        tmp.add_paragraph().add_run().add_picture(io.BytesIO(blob), width=Mm(mm), height=Mm(mm*size[1]/size[0]))
        drawing = copy.deepcopy(next(tmp.element.iter(W+"drawing")))
        next(drawing.iter(A+"blip")).set(R+"embed", add_media(data, name, blob, ext))
        uid = 1 + max((int(n.get("id")) for n in root.iter(WP+"docPr")), default=0)
        prop = next(drawing.iter(WP+"docPr"))
        prop.set("id", str(uid))
        prop.set("name", f"Picture {uid}")
        runs = p.findall(W+"r")
        if not runs:
            replace(p, {"text": ""})
            runs = p.findall(W+"r")
        for t in p.iter(W+"t"):
            put(t, "")
        runs[0].append(drawing)
    if "alt" in spec:
        next(drawing.iter(WP+"docPr")).set("descr", spec["alt"])


def patch(source, plan_path):
    digest, data = read_package(source)
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    strict(plan, {"sha256", "edits", "pictures", "controls", "rows", "reflow", "update_fields"})
    require(digest == plan["sha256"], "source changed: inspect the exact input again")
    require(any(plan.get(k) for k in ("edits", "pictures", "controls", "rows", "reflow")), "no edits")
    require(not any(n.lower().startswith("_xmlsignatures/") for n in data), "document has a digital signature")
    ct = parse(data["[Content_Types].xml"])
    main = next(x for x in ct if x.get("PartName") == "/"+DOC)
    doc_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    require(main.get("ContentType") in (doc_type, doc_type.replace(".document.", ".template.")),
            "expected DOCX or DOTX, do not drop macros")
    if main.get("ContentType") != doc_type:
        main.set("ContentType", doc_type)
        data["[Content_Types].xml"] = serialize(ct)
    roots, by_p, seen = {}, {}, set()
    original_paragraphs = {}
    settings = "word/settings.xml"
    if settings in data:
        config = parse(data[settings])
        protect = config.find(W+"documentProtection")
        require(protect is None or protect.get(W+"enforcement") not in ("1", "true", "on"),
                "protected document: use permitted form controls in its native editor")
    if plan.get("update_fields"):
        require(plan["update_fields"] is True and settings in data, "expected true and existing settings")
        flag = config.find(W+"updateFields")
        if flag is None:
            flag = ET.Element(W+"updateFields")
            follower = next((x for x in config if x.tag in {W+t for t in
                ("hdrShapeDefaults", "footnotePr","endnotePr","compat","docVars","rsids","themeFontLang","shapeDefaults")}), None)
            if follower is None:
                config.append(flag)
            else:
                follower.addprevious(flag)
        flag.set(W+"val", "true")
        data[settings] = serialize(config)

    def story(name):
        require(STORY.fullmatch(name) and name in data, f"invalid part {name}")
        if name not in roots:
            root = roots[name] = parse(data[name])
            require(root.nsmap.get("w", W[1:-1]) == W[1:-1], "unrecognized Word namespace")
            by_p[name] = list(root.iter(W+"p"))
        return roots[name]

    # Original paragraph references are captured before inserting new rows.
    def row_key(spec):
        return spec.get("part", DOC), spec["table"], spec["row"]

    for spec in sorted(plan.get("rows", []), key=row_key, reverse=True):
        key = row_key(spec)
        require(key not in seen, "duplicate row edit")
        seen.add(key)
        repeat_rows(story(key[0]), spec)
    for control in plan.get("controls", []):
        name = control.get("part", DOC)
        key = (name, "control", control["tag"])
        require(key not in seen, "duplicate control edit")
        seen.add(key)
        fill_control(story(name), control)
    for pic in plan.get("pictures", []):
        name = pic.get("part", DOC)
        key = (name, "drawing", pic["drawing"])
        require(key not in seen, "duplicate drawing edit")
        seen.add(key)
        place_image(data, story(name), name, pic, plan_path.parent)
    for e in plan.get("edits", []):
        strict(e, {"part","p","expect","text","old","runs","after","drop_blank","inline","font_from","line_from"})
        name = e.get("part", DOC)
        root = story(name)
        key = (name, "p", e["p"])
        require(key not in seen, f"duplicate edit {key}")
        seen.add(key)
        p = at(by_p[name], e["p"])
        try:
            require(not any(a.tag in (W+"sdt",W+"del",W+"ins",W+"fldSimple",W+"moveFrom",W+"moveTo")
                            for a in p.iterancestors()), "structured control, field or revision: use a scoped edit")
            require(not in_field(p) or "runs" in e, "paragraph starts in a field")
            if "expect" in e:
                require(text_of(p) == e["expect"], "unexpected original text")
            modes = set(e).intersection(("text","runs","drop_blank","inline"))
            formatting = set(e).intersection(("font_from","line_from"))
            require(len(modes) == 1 or (not modes and ("after" in e or formatting)), "select one edit mode")
            require(not formatting or not modes.intersection(("drop_blank","inline")), "invalid formatting target")
            require("old" not in e or "text" in e, "old needs text")
            require("after" not in e or not modes.intersection(("drop_blank","inline")), "incompatible after")
            if "drop_blank" in e:
                check_plain_block(p)
                require(e["drop_blank"] is True and not text_of(p).strip(), "not a blank paragraph")
                if p.getparent().tag == W+"tc":
                    require(p.getnext() is not None and len(p.getparent().findall(W+"p")) > 1,
                            "keep the cell's final paragraph")
                require(len(p.getparent().findall(W+"p")) > 1, "last paragraph in container")
                p.getparent().remove(p)
            elif "inline" in e:
                if text_of(p).strip():
                    require("expect" in e, "verify the complete image marker with expect")
                    check_plain_block(p)
                    for t in p.iter(W+"t"):
                        put(t, "")
                place_image(data, root, name, e["inline"], plan_path.parent, p)
            elif modes:
                replace(p, e)
            if formatting:
                require("expect" in e, "check target text before changing formatting")
                if name not in original_paragraphs:
                    original_paragraphs[name] = list(parse(data[name]).iter(W+"p"))
                if "font_from" in e:
                    apply_fonts(p, e["font_from"], original_paragraphs[name])
                if "line_from" in e:
                    apply_line_spacing(p, e["line_from"], original_paragraphs[name], e["p"])
            if "after" in e:
                clone_after(p, e["after"])
        except (ValueError, KeyError, TypeError) as ex:
            raise ValueError(f"{name} p={e['p']}: {ex}") from ex
    if "reflow" in plan:
        root = story(DOC)
        removed = reflow(data, root, by_p[DOC], plan["reflow"], plan_path.parent, seen)
        prune_flow_pictures(data, root, removed)
    for name, root in roots.items():
        data[name] = serialize(root)
    return digest, data


def run(args):
    if args.mode == "inspect":
        inspect(args.source, args.json)
        return
    digest, expected = patch(args.source, args.plan)
    out = args.output
    require(out.suffix.lower() == ".docx" and args.source.resolve() != out.resolve(), "use a separate .docx")
    require(sha(args.source.read_bytes()) == digest, "input changed during processing")
    if args.mode == "fill":
        buf = io.BytesIO()
        with ZipFile(buf, "w", compression=ZIP_DEFLATED) as z:
            for name, contents in expected.items():
                z.writestr(name, contents)
        with out.open("xb") as dest:
            dest.write(buf.getvalue())
    _, actual = read_package(out)
    wrong = [n for n in set(actual).union(expected) if actual.get(n) != expected.get(n)]
    require(not wrong, f"output does not match plan: {sorted(wrong)}")
    with ZipFile(args.source) as src:
        old = set(src.namelist())
        common = old.intersection(actual)
        changed = sorted(n for n in common if src.read(n) != actual[n])
        report = dict(unchanged=len(common)-len(changed), changed=changed, added=sorted(set(actual)-old),
                      source_sha256=digest)
        if old - common:
            report["removed"] = sorted(old - common)
        print(json.dumps(report, ensure_ascii=False))


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    modes = cli.add_subparsers(dest="mode", required=True)
    for name in ("inspect", "fill", "check"):
        parser = modes.add_parser(name)
        parser.add_argument("source", type=Path)
        if name == "inspect":
            parser.add_argument("--json", action="store_true", help="include exact properties and part inventory")
        else:
            parser.add_argument("plan", type=Path)
            parser.add_argument("output", type=Path)
    try:
        run(cli.parse_args())
    except (ValueError, TypeError, KeyError, OSError, BadZipFile, ET.XMLSyntaxError) as ex:
        sys.exit(f"template: {ex}")


if __name__ == "__main__":
    main()
