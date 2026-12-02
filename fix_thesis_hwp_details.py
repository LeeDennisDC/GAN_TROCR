"""Change only TOC styling, English author order and symbol readability."""

import copy
import hashlib
import json
import re
import shutil
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

import pymupdf
import numpy as np

from src.write_thesis_hwp import ROOT, WORK, HWP, PDF, automation, chars, normalize, page_map


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def signature(element):
    return (element.tag, tuple(sorted((k, v) for k, v in element.attrib.items() if k != "Id")),
            element.text, tuple(signature(child) for child in element))


def tab_label_number(p):
    before, after, found = [], [], False
    for c in p.findall("./TEXT/CHAR"):
        (after if found else before).append(c.text or "")
        for child in c:
            if child.tag == "TAB":
                found = True
            (after if found else before).append(child.tail or "")
    return "".join(before), "".join(after)


def set_tab_number(p, number):
    for c in p.findall("./TEXT/CHAR"):
        tab = c.find("TAB")
        if tab is not None:
            tab.tail = str(number)
            return
    raise ValueError("Missing TOC tab")


def map_definition(source, target, tag, identifier):
    list_tag = {"CHARSHAPE": "CHARSHAPELIST", "PARASHAPE": "PARASHAPELIST"}[tag]
    candidate = next(x for x in source.findall(".//" + tag) if x.get("Id") == identifier)
    collection = target.find("./HEAD/MAPPINGTABLE/" + list_tag)
    for item in collection:
        if signature(candidate) == signature(item):
            return item.get("Id")
    item = copy.deepcopy(candidate)
    item.set("Id", str(max(int(x.get("Id")) for x in collection) + 1))
    collection.append(item);collection.set("Count", str(len(collection)))
    return item.get("Id")


def bold_variant(root, identifier, enabled):
    shapes = root.find("./HEAD/MAPPINGTABLE/CHARSHAPELIST")
    shape = copy.deepcopy(next(x for x in shapes if x.get("Id") == identifier))
    for child in list(shape.findall("BOLD")):
        shape.remove(child)
    if enabled: ET.SubElement(shape, "BOLD")
    for item in shapes:
        if signature(item) == signature(shape): return item.get("Id")
    shape.set("Id", str(max(int(x.get("Id")) for x in shapes) + 1))
    shapes.append(shape);shapes.set("Count", str(len(shapes)))
    return shape.get("Id")


def modified_xml():
    before = ET.fromstring((WORK / "current_before_three_fixes.hml").read_text(encoding="utf-8"))
    root = copy.deepcopy(before)
    source = ET.fromstring((WORK / "main_template.hml").read_text(encoding="utf-8"))
    original_toc = {}
    for p in source.findall("./BODY/SECTION/P"):
        if p.find(".//TAB") is not None:
            label, number = tab_label_number(p)
            if number and not label.startswith(("표 ", "그림 ")):
                original_toc[normalize(label)] = p
    section = root.find("./BODY/SECTION")
    paragraphs = list(section)
    touched = set()
    toc_count = 0
    for index, p in enumerate(paragraphs):
        if p.find(".//TAB") is None:
            continue
        label, number = tab_label_number(p)
        template = original_toc.get(normalize(label))
        if template is None:
            continue
        replacement = copy.deepcopy(template)
        # Restore only weight/indent, keeping the approved current TOC size.
        replacement.attrib = dict(p.attrib)
        current_shape = p.find("TEXT").get("CharShape")
        for t in replacement.findall("TEXT"):
            original_shape = next(x for x in source.findall(".//CHARSHAPE") if x.get("Id") == t.get("CharShape"))
            t.set("CharShape", bold_variant(root, current_shape, original_shape.find("BOLD") is not None))
        set_tab_number(replacement, number)
        section.remove(p);section.insert(index, replacement)
        touched.add(index);toc_count += 1
    assert toc_count == 26
    paragraphs = list(section)
    names = 0
    for index, p in enumerate(paragraphs):
        if chars(p).strip() == "DongChae Lee":
            cs = p.findall(".//CHAR")
            for c in cs:
                c.text = ""
            cs[0].text = "Lee, DongChae"
            touched.add(index);names += 1
    assert names == 1
    sym_index = next(i for i, p in enumerate(paragraphs) if chars(p).strip() == "기호")
    body_index = next(i for i, p in enumerate(paragraphs) if chars(p).strip() == "I. 서론")
    assert body_index == sym_index + 2
    old_symbol = paragraphs[sym_index + 1]
    symbol_text = chars(old_symbol)
    labels = ["c", "z, z1, z2", "s", "x", "G, D", "h(x), e(c)", "P2, P4", "dI, dz", "r",
              "tau", "epsilon", "lambdaGP", "lambda(t)", "B, A", "rho", "S, D_e, I_e, N", "CER", "MAE", "NFD, NFC"]
    pattern = "(" + "|".join(re.escape(label) for label in sorted(labels, key=len, reverse=True)) + "):"
    matches = list(re.finditer(pattern, symbol_text))
    assert [m.group(1) for m in matches] == labels
    entries = [(m.group(1), symbol_text[m.end():matches[i + 1].start() if i + 1 < len(matches) else None].strip())
               for i, m in enumerate(matches)]
    base_char = old_symbol.find("TEXT").get("CharShape")
    bold_id = bold_variant(root, base_char, True)
    table = copy.deepcopy(before.find(".//TABLE"))
    clear_border = next(x.get("Id") for x in root.findall(".//BORDERFILL")
                        if all(x.find(side) is not None and x.find(side).get("Type") == "None"
                               for side in ("LEFTBORDER", "RIGHTBORDER", "TOPBORDER", "BOTTOMBORDER")))
    table.attrib.update(RowCount=str(len(entries)), ColCount="2", BorderFill=clear_border,
                        PageBreak="Cell", RepeatHeader="false")
    shape = table.find("SHAPEOBJECT")
    shape.set("InstId", "1800000000");shape.set("TextWrap", "TopAndBottom")
    shape.find("SIZE").set("Width", "39686");shape.find("SIZE").set("Height", "0")
    shape.find("POSITION").set("TreatAsChar", "false")
    shape.find("POSITION").set("FlowWithText", "true")
    for key in ("Left", "Right", "Top", "Bottom"): shape.find("OUTSIDEMARGIN").set(key, "0")
    cell_template = copy.deepcopy(table.find("./ROW/CELL"))
    for row in list(table.findall("ROW")): table.remove(row)
    for index, (label, meaning) in enumerate(entries):
        row = ET.SubElement(table, "ROW")
        for column, (value, width, font) in enumerate(((label + ":", 10000, bold_id), (meaning, 29686, base_char))):
            cell = copy.deepcopy(cell_template)
            cell.attrib.update(RowAddr=str(index), ColAddr=str(column), Width=str(width), Height="300",
                               Header="false", BorderFill=clear_border)
            for key in ("Top", "Bottom", "Left", "Right"): cell.find("CELLMARGIN").set(key, "80")
            plist = cell.find("PARALIST")
            for child in list(plist): plist.remove(child)
            pp = ET.SubElement(plist, "P", ParaShape=old_symbol.get("ParaShape"), Style=old_symbol.get("Style"))
            tt = ET.SubElement(pp, "TEXT", CharShape=font);ET.SubElement(tt, "CHAR").text = value
            row.append(cell)
    position = list(section).index(old_symbol)
    section.remove(old_symbol)
    p = ET.Element("P", **old_symbol.attrib)
    ET.SubElement(p, "TEXT", CharShape=base_char).append(table)
    section.insert(position, p);symbol_paragraphs = [p]
    touched.add(sym_index + 1)
    protected_before = [ET.tostring(p) for i, p in enumerate(before.find("./BODY/SECTION")) if i not in touched]
    replacement_nodes = {id(p) for p in symbol_paragraphs}
    # Remove only the 26 replaced TOC paragraphs, name, and symbol paragraphs.
    protected_after = []
    for p in section:
        if id(p) in replacement_nodes: continue
        label, _ = tab_label_number(p)
        if p.find(".//TAB") is not None and normalize(label) in original_toc: continue
        if chars(p).strip() == "Lee, DongChae": continue
        protected_after.append(ET.tostring(p))
    assert protected_before == protected_after, "An unrelated paragraph changed"
    for a, b in zip(before.findall(".//PICTURE"), root.findall(".//PICTURE")):
        assert ET.tostring(a) == ET.tostring(b)
    assert [ET.tostring(t) for t in before.findall(".//TABLE")] == [ET.tostring(t) for t in root.findall(".//TABLE")
        if t.find("SHAPEOBJECT").get("InstId") != "1800000000"]
    return root, {"toc_paragraphs_restored": toc_count, "english_name": "Lee, DongChae", "symbols": len(entries),
                  "unrelated_paragraphs_byte_identical_before_conversion": True,
                  "all_tables_and_figures_unchanged_before_conversion": True}


def native_export(input_path, hwp_path, pdf_path, format):
    h = automation()
    try:
        assert h.Open(str(input_path), format, "forceopen:true")
        if hwp_path is not None: assert h.SaveAs(str(hwp_path), "HWP", "backup:false")
        assert h.SaveAs(str(pdf_path), "PDF", "")
    finally:
        h.Clear(1);h.Quit()


def page_hashes(pdf):
    pages, start, count = page_map(pdf)
    with pymupdf.open(pdf) as doc:
        hashes = [hashlib.sha256(p.get_pixmap(matrix=pymupdf.Matrix(.7, .7), alpha=False).samples).hexdigest()
                  for p in list(doc)[start:]]
    return pages, start, count, hashes


def verify_unchanged_body(before, after, start_before, start_after):
    variations = []
    with pymupdf.open(before) as a, pymupdf.open(after) as b:
        assert len(a) - start_before == len(b) - start_after
        for index in range(len(a) - start_before):
            pa, pb = a[start_before + index], b[start_after + index]
            wa, wb = pa.get_text("words"), pb.get_text("words")
            assert [w[4:] for w in wa] == [w[4:] for w in wb], ("Body text differs", index + 1)
            assert np.allclose([w[:4] for w in wa], [w[:4] for w in wb], atol=.001, rtol=0), ("Body positions differ", index + 1)
            ia = [(x["bbox"], x["digest"]) for x in pa.get_image_info(hashes=True)]
            ib = [(x["bbox"], x["digest"]) for x in pb.get_image_info(hashes=True)]
            assert ia == ib, ("Body image/position differs", index + 1)
            xa = pa.get_pixmap(matrix=pymupdf.Matrix(1, 1), alpha=False)
            xb = pb.get_pixmap(matrix=pymupdf.Matrix(1, 1), alpha=False)
            aa = np.frombuffer(xa.samples, dtype=np.uint8).reshape(xa.height, xa.width, 3)
            bb = np.frombuffer(xb.samples, dtype=np.uint8).reshape(xb.height, xb.width, 3)
            different = int(np.any(aa != bb, axis=2).sum())
            # Hancom font subsetting can round a few antialiased edge pixels.
            # Text geometry and image content above must still match exactly.
            assert different <= 100, ("Unexpected body rendering change", index + 1, different)
            if different: variations.append({"body_page": index + 1, "edge_pixels": different})
    return variations


def main():
    starting_hash = digest(HWP)
    temp = Path(tempfile.mkdtemp(prefix="hwp-preserve-current-")) / "current.hwp"
    shutil.copy2(HWP, temp)
    baseline = WORK / "current_before_three_fixes.pdf"
    native_export(temp, None, baseline, "HWP")
    root, report = modified_xml()
    candidate_hwp = WORK / "three_fixes_candidate.hwp"
    candidate_pdf = WORK / "three_fixes_candidate.pdf"
    input_hml = WORK / "three_fixes_candidate.hml"
    ET.ElementTree(root).write(input_hml, encoding="utf-16", xml_declaration=True)
    native_export(input_hml, candidate_hwp, candidate_pdf, "HWPML2X")
    for _ in range(3):
        pages, _, _, _ = page_hashes(candidate_pdf)
        normalized_pages = {normalize(label): value for label, value in pages.items()}
        changed = False
        for p in root.findall("./BODY/SECTION/P"):
            if p.find(".//TAB") is None: continue
            label, number = tab_label_number(p)
            if normalize(label) in normalized_pages and number != normalized_pages[normalize(label)]:
                set_tab_number(p, normalized_pages[normalize(label)]);changed = True
        if not changed: break
        ET.ElementTree(root).write(input_hml, encoding="utf-16", xml_declaration=True)
        native_export(input_hml, candidate_hwp, candidate_pdf, "HWPML2X")
    before_pages, before_start, before_count, before_hashes = page_hashes(baseline)
    after_pages, after_start, after_count, after_hashes = page_hashes(candidate_pdf)
    variations = verify_unchanged_body(baseline, candidate_pdf, before_start, after_start)
    assert digest(HWP) == starting_hash, "User saved new changes during editing; preserve them"
    report.update({"input_hwp_sha256": starting_hash,
                   "body_text_and_image_placement_unchanged": True,
                   "word_bbox_float_tolerance_points": .001,
                   "font_raster_edge_rounding": variations,
                   "unchanged_body_and_backmatter_pages": len(before_hashes),
                   "before_pdf_pages": before_count, "after_pdf_pages": after_count,
                   "body_first_pdf_page": after_start + 1, "actual_pages": after_pages})
    candidate_hwp.replace(HWP);candidate_pdf.replace(PDF)
    report.update({"hwp_sha256": digest(HWP), "pdf_sha256": digest(PDF)})
    (WORK / "three_fixes_verification.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({k: v for k, v in report.items() if k != "actual_pages"}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
