#!/usr/bin/env python3
"""
ppsplit.py — Split PPTX animations into one slide per click step.

Works with appear / disappear (style.visibility) animations as produced by
LibreOffice Impress and OnlyOffice.

Usage:
    python ppsplit.py input.pptx [output.pptx]

Each animated click on a slide becomes its own static slide.
All split copies of a slide keep the original slide number displayed.
"""

import copy
import re
import sys
import zipfile
from pathlib import Path
from lxml import etree

# ── Namespaces ────────────────────────────────────────────────────────────────

P   = "http://schemas.openxmlformats.org/presentationml/2006/main"
A   = "http://schemas.openxmlformats.org/drawingml/2006/main"
R   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR  = "http://schemas.openxmlformats.org/package/2006/relationships"
CT  = "http://schemas.openxmlformats.org/package/2006/content-types"

SLIDE_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument"
    ".presentationml.slide+xml"
)
SLIDE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument"
    "/2006/relationships/slide"
)

def ptag(local): return f"{{{P}}}{local}"
def atag(local): return f"{{{A}}}{local}"


# ── Animation parsing ─────────────────────────────────────────────────────────

def parse_click_steps(slide_xml_bytes):
    root = etree.fromstring(slide_xml_bytes)
    timing = root.find(f".//{ptag('timing')}")
    if timing is None:
        return [], set()

    mainSeq_ctn = timing.find(f".//{ptag('cTn')}[@nodeType='mainSeq']")
    if mainSeq_ctn is None:
        return [], set()

    childTnLst = mainSeq_ctn.find(ptag("childTnLst"))
    if childTnLst is None:
        return [], set()

    clicks = []
    all_animated = set()

    for par in childTnLst:
        ctn = par.find(ptag("cTn"))
        if ctn is None:
            continue
        cond = ctn.find(f".//{ptag('stCondLst')}/{ptag('cond')}")
        if cond is None or cond.get("delay") != "indefinite":
            continue

        step = {}
        for set_el in par.iter(ptag("set")):
            spTgt  = set_el.find(f".//{ptag('tgtEl')}/{ptag('spTgt')}")
            strVal = set_el.find(f".//{ptag('to')}/{ptag('strVal')}")
            if spTgt is not None and strVal is not None:
                spid = spTgt.get("spid")
                val  = strVal.get("val")
                if spid:
                    step[spid] = val
                    all_animated.add(spid)
        if step:
            clicks.append(step)

    return clicks, all_animated


# ── Shape helpers ─────────────────────────────────────────────────────────────

def get_shape_id(shape_el):
    for cNvPr in shape_el.iter(ptag("cNvPr")):
        return cNvPr.get("id")
    return None


def set_shape_visibility(shape_el, visible: bool):
    for cNvPr in shape_el.iter(ptag("cNvPr")):
        if visible:
            cNvPr.attrib.pop("hidden", None)
        else:
            cNvPr.set("hidden", "1")
        break


# ── Slide-number fix ──────────────────────────────────────────────────────────

def freeze_slide_numbers(root_el, number: int):
    """
    Replace every dynamic <a:fld type="slidenum"> with a static <a:r> run.
    Patching <a:t> inside the field is not enough — PowerPoint and Keynote
    recompute the field value from the slide's actual position at render time.
    Replacing the fld with a plain run makes the number truly static.
    """
    for fld in root_el.findall(f".//{atag('fld')}[@type='slidenum']"):
        parent = fld.getparent()
        if parent is None:
            continue
        idx = list(parent).index(fld)

        run = etree.Element(atag("r"))
        rPr = fld.find(atag("rPr"))
        if rPr is not None:
            run.append(copy.deepcopy(rPr))
        t_el = etree.SubElement(run, atag("t"))
        t_el.text = str(number)

        parent.remove(fld)
        parent.insert(idx, run)


# ── Slide expansion ───────────────────────────────────────────────────────────

def expand_slide(slide_xml_bytes, original_slide_number: int):
    clicks, all_animated = parse_click_steps(slide_xml_bytes)
    root = etree.fromstring(slide_xml_bytes)

    def strip_timing(r):
        t = r.find(ptag("timing"))
        if t is not None:
            r.remove(t)

    if not clicks:
        strip_timing(root)
        freeze_slide_numbers(root, original_slide_number)
        return [etree.tostring(root, xml_declaration=True,
                               encoding="UTF-8", standalone=True)]

    visibility = {spid: "hidden" for spid in all_animated}
    steps = [dict(visibility)]
    for click in clicks:
        visibility.update(click)
        steps.append(dict(visibility))

    result = []
    for state in steps:
        slide_copy = copy.deepcopy(root)
        strip_timing(slide_copy)

        spTree = slide_copy.find(f".//{ptag('spTree')}")
        if spTree is not None:
            for child in list(spTree):
                sid = get_shape_id(child)
                if sid in state:
                    set_shape_visibility(child, state[sid] == "visible")

        freeze_slide_numbers(slide_copy, original_slide_number)
        result.append(etree.tostring(slide_copy, xml_declaration=True,
                                     encoding="UTF-8", standalone=True))
    return result


# ── Structural XML rebuilders ─────────────────────────────────────────────────

def rebuild_content_types(ct_xml_bytes, n_output_slides: int):
    root = etree.fromstring(ct_xml_bytes)
    # Remove old slide Override entries
    for override in root.findall(f"{{{CT}}}Override"):
        if re.match(r"^/ppt/slides/slide\d+\.xml$", override.get("PartName", "")):
            root.remove(override)
    # Add fresh entries
    for i in range(1, n_output_slides + 1):
        el = etree.SubElement(root, f"{{{CT}}}Override")
        el.set("PartName", f"/ppt/slides/slide{i}.xml")
        el.set("ContentType", SLIDE_CONTENT_TYPE)
    return etree.tostring(root, xml_declaration=True,
                          encoding="UTF-8", standalone=True)


def rebuild_presentation_xml(prs_xml_bytes, ordered_entries):
    """ordered_entries: list of (rId, target) in output order."""
    root = etree.fromstring(prs_xml_bytes)
    sldIdLst = root.find(ptag("sldIdLst"))
    if sldIdLst is None:
        sldIdLst = etree.SubElement(root, ptag("sldIdLst"))
    for child in list(sldIdLst):
        sldIdLst.remove(child)
    for slide_id, (rId, _) in enumerate(ordered_entries, start=256):
        el = etree.SubElement(sldIdLst, ptag("sldId"))
        el.set("id", str(slide_id))
        el.set(f"{{{R}}}id", rId)
    return etree.tostring(root, xml_declaration=True,
                          encoding="UTF-8", standalone=True)


def rebuild_prs_rels(prs_rels_bytes, new_slide_entries):
    root = etree.fromstring(prs_rels_bytes)
    # Remove existing slide rels
    for rel in root.findall(f"{{{PR}}}Relationship"):
        t = rel.get("Type", "")
        if "slide" in t and "Layout" not in t and "Master" not in t:
            root.remove(rel)
    # Add new ones
    for rId, target in new_slide_entries:
        el = etree.SubElement(root, f"{{{PR}}}Relationship")
        el.set("Id", rId)
        el.set("Type", SLIDE_REL_TYPE)
        el.set("Target", target)
    return etree.tostring(root, xml_declaration=True,
                          encoding="UTF-8", standalone=True)


# ── Main ──────────────────────────────────────────────────────────────────────

def split_pptx(input_path: Path, output_path: Path):
    with zipfile.ZipFile(input_path, "r") as zin:
        names = set(zin.namelist())

        prs_xml      = zin.read("ppt/presentation.xml")
        prs_rels_xml = zin.read("ppt/_rels/presentation.xml.rels")
        ct_xml       = zin.read("[Content_Types].xml")

        prs_root      = etree.fromstring(prs_xml)
        prs_rels_root = etree.fromstring(prs_rels_xml)

        rid_to_target = {
            rel.get("Id"): rel.get("Target")
            for rel in prs_rels_root.findall(f"{{{PR}}}Relationship")
        }

        sldIdLst = prs_root.find(ptag("sldIdLst"))
        original_slides = []
        if sldIdLst is not None:
            for sldId in sldIdLst:
                rid = sldId.get(f"{{{R}}}id")
                if rid and rid in rid_to_target:
                    original_slides.append((rid, rid_to_target[rid]))

        # Expand every slide into steps
        expanded = []  # list of (step_xml_bytes, slide_rels_bytes)
        for slide_num, (_, target) in enumerate(original_slides, start=1):
            slide_xml = zin.read(f"ppt/{target}")
            rels_path = (
                "ppt/" +
                target.replace("slides/", "slides/_rels/")
                      .replace(".xml", ".xml.rels")
            )
            slide_rels = zin.read(rels_path) if rels_path in names else None
            for step_xml in expand_slide(slide_xml, original_slide_number=slide_num):
                expanded.append((step_xml, slide_rels))

        # Assign fresh rIds beyond the current maximum
        existing_nums = [
            int(m.group(1))
            for rel in prs_rels_root.findall(f"{{{PR}}}Relationship")
            if (m := re.search(r"(\d+)$", rel.get("Id", "")))
        ]
        next_rid = max(existing_nums, default=0) + 1

        new_slide_entries = []
        for seq in range(1, len(expanded) + 1):
            new_slide_entries.append((f"rId{next_rid}", f"slides/slide{seq}.xml"))
            next_rid += 1

        # Write output zip
        SKIP_PATTERNS = [
            r"^ppt/slides/slide\d+\.xml$",
            r"^ppt/slides/_rels/slide\d+\.xml\.rels$",
        ]
        REBUILD = {
            "ppt/presentation.xml",
            "ppt/_rels/presentation.xml.rels",
            "[Content_Types].xml",
        }

        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
            # Pass-through everything we don't touch
            for name in names:
                if name in REBUILD:
                    continue
                if any(re.match(p, name) for p in SKIP_PATTERNS):
                    continue
                zout.writestr(name, zin.read(name))

            # Write expanded slides
            for seq, ((step_xml, slide_rels), (rId, target)) in enumerate(
                    zip(expanded, new_slide_entries), start=1):
                zout.writestr(f"ppt/slides/slide{seq}.xml", step_xml)
                if slide_rels is not None:
                    zout.writestr(
                        f"ppt/slides/_rels/slide{seq}.xml.rels", slide_rels)

            # Write rebuilt structural files
            zout.writestr("ppt/presentation.xml",
                          rebuild_presentation_xml(prs_xml, new_slide_entries))
            zout.writestr("ppt/_rels/presentation.xml.rels",
                          rebuild_prs_rels(prs_rels_xml, new_slide_entries))
            zout.writestr("[Content_Types].xml",
                          rebuild_content_types(ct_xml, len(expanded)))

    return len(expanded)


# ── Entry point ───────────────────────────────────────────────────────────────

def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    input_path = Path(sys.argv[1])
    if not input_path.exists():
        print(f"Error: file not found: {input_path}")
        sys.exit(1)

    output_path = (Path(sys.argv[2]) if len(sys.argv) >= 3
                   else input_path.with_stem(input_path.stem + "_split"))

    print(f"Input : {input_path}")
    print(f"Output: {output_path}")
    total = split_pptx(input_path, output_path)
    print(f"Done  : {total} slides written.")


if __name__ == "__main__":
    main()
