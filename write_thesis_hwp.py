"""Populate the supplied Hancom template without changing its style definitions.

Uses native Hancom automation for embedded pictures and final HWP/PDF saving.
Original source HWP files and the user's open Hancom window are never edited.
"""

import copy
import hashlib
import json
import re
import xml.etree.ElementTree as ET
from pathlib import Path

import pymupdf
from PIL import Image
import win32com.client

ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "outputs/thesis_hwp_tools"
HWP = ROOT / "docs/학위논문_이동채_작성본.hwp"
PDF = ROOT / "docs/학위논문_이동채_한글양식.pdf"
MODULE = "CodexThesisHwpPathCheck"


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def chars(element):
    return "".join("".join(c.itertext()) for c in element.findall(".//CHAR"))


def set_chars(paragraph, text):
    """Replace only glyph text; preserve runs, control objects and formatting."""
    runs = paragraph.findall(".//CHAR")
    if not runs:
        run = paragraph.find("TEXT")
        runs = [ET.SubElement(run, "CHAR")]
    for run in runs:
        for child in list(run):
            run.remove(child)
        run.text = ""
    runs[0].text = text


def paragraph(text="", para="6", char="18", style="9", page=False):
    p = ET.Element("P", ParaShape=para, Style=style)
    if page:
        p.set("PageBreak", "true")
        p.set("ColumnBreak", "false")
    t = ET.SubElement(p, "TEXT", CharShape=char)
    ET.SubElement(t, "CHAR").text = text
    return p


def tab_entry(template, label, number="0"):
    p = copy.deepcopy(template)
    for child in list(p):
        p.remove(child)
    t = ET.SubElement(p, "TEXT", CharShape="38" if p.get("ParaShape") == "31" else "18")
    c = ET.SubElement(t, "CHAR")
    c.text = label
    ET.SubElement(c, "TAB").tail = str(number)
    return p


def table_element(lines, proto, instance):
    rows = [line.split("\t") for line in lines]
    columns = max(map(len, rows))
    width = 39686
    # More room for descriptive columns while keeping all tables inside margins.
    scores = [max(len(row[i]) if i < len(row) else 0 for row in rows) for i in range(columns)]
    weights = [max(5, min(22, score)) for score in scores]
    widths = [int(width * value / sum(weights)) for value in weights]
    widths[-1] += width - sum(widths)
    table = copy.deepcopy(proto)
    table.set("ColCount", str(columns)); table.set("RowCount", str(len(rows)))
    table.set("BorderFill", "2"); table.set("PageBreak", "Cell")
    shape = table.find("SHAPEOBJECT")
    shape.set("InstId", str(instance)); shape.set("ZOrder", "0")
    shape.find("SIZE").set("Width", str(width))
    shape.find("SIZE").set("Height", "0")
    position = shape.find("POSITION")
    position.set("TreatAsChar", "false"); position.set("FlowWithText", "true")
    position.set("HorzAlign", "Center")
    cell_template = copy.deepcopy(table.find("./ROW/CELL"))
    for row in list(table.findall("ROW")):
        table.remove(row)
    for ri, values in enumerate(rows):
        row = ET.SubElement(table, "ROW")
        for ci in range(columns):
            cell = copy.deepcopy(cell_template)
            cell.attrib.update(BorderFill="2", ColAddr=str(ci), RowAddr=str(ri),
                               Width=str(widths[ci]), Height="300", Header="true" if ri == 0 else "false")
            margin = cell.find("CELLMARGIN")
            margin.set("Left", "180"); margin.set("Right", "180")
            plist = cell.find("PARALIST")
            for child in list(plist):
                plist.remove(child)
            plist.append(paragraph(values[ci] if ci < len(values) else "", para="0",
                                   char="5" if ri == 0 else "2", style="0"))
            row.append(cell)
    p = paragraph("", para="3", char="2", style="0")
    p.find("TEXT").insert(0, table)
    return p


def parse_manuscript():
    text = (ROOT / "docs/논문_상세본문.txt").read_text(encoding="utf-8")
    blocks = re.split(r"\n\s*\n", text.strip())
    start = next(i for i, b in enumerate(blocks) if b == "I. 서론")
    abstract = blocks[blocks.index("Abstract") + 1:blocks.index("차례")]
    symbol = blocks[blocks.index("기호") + 1:blocks.index("I. 서론")]
    # The symbol section ends at the first standalone chapter heading.
    body = [b for b in blocks[start:] if not b.startswith("[원고 검토 메모")]
    tables = [b.splitlines()[0] for b in body if b.startswith("표 ") and "\t" in b]
    figure_block = next(b for b in blocks if b.startswith("그림 3-1.") and "그림 4-11." in b)
    figures = figure_block.splitlines()
    captions = {}
    for line in figures:
        match = re.match(r"그림 (\d)-(\d+)\.", line)
        if match:
            captions[f"fig{match[1]}_{match[2]}"] = line
    return blocks, abstract, symbol, body, tables, captions


def build_document():
    original = ET.fromstring((WORK / "main_template.hml").read_text(encoding="utf-8"))
    root = copy.deepcopy(original)
    section = root.find("./BODY/SECTION")
    templates = original.find("./BODY/SECTION").findall("P")
    _, abstract, symbols, body, table_names, captions = parse_manuscript()
    mapping = root.find("./HEAD/MAPPINGTABLE/PARASHAPELIST")
    # Only add a keep-with-next variant; every existing format remains intact.
    heading = copy.deepcopy(next(p for p in mapping if p.get("Id") == "6"))
    heading.set("Id", "32"); heading.set("KeepWithNext", "true")
    mapping.append(heading)
    for source, target in (("0", "33"), ("3", "34")):
        variant = copy.deepcopy(next(p for p in mapping if p.get("Id") == source))
        variant.set("Id", target); variant.set("KeepWithNext", "true")
        mapping.append(variant)
    mapping.set("Count", str(len(mapping)))
    for child in list(section):
        section.remove(child)
    for p in templates[:90]:
        section.append(copy.deepcopy(p))
    ps = section.findall("P")
    # Metadata directly available in the supplied colloquium paper.
    for i in (4, 35): set_chars(ps[i], "근대 국어 문서 해석을 위한")
    for i in (5, 36): set_chars(ps[i], "OCR 인식 방식 개선 연구")
    for i in (7, 38): set_chars(ps[i], "Improving OCR for Modern Korean Handwritten")
    for i in (8, 39): set_chars(ps[i], "Documents Using GAN-based Data Augmentation")
    set_chars(ps[64], "본 논문을 이동채의 공학석사학위 논문으로 인정함.")
    toc_heading = copy.deepcopy(templates[90])
    section.append(toc_heading)
    section.append(copy.deepcopy(templates[91]))
    toc = ["Abstract", "표차례", "그림차례", "기호"]
    outline = [b for b in body if re.fullmatch(r"(?:I|II|III|IV|V)\. .+|[1-5]\.[1-4] .+", b)]
    toc.extend(outline); toc.append("감사의 글")
    for label in toc:
        section.append(tab_entry(templates[93], label))
    # Keep the abstract's title/name/affiliation layout from the original.
    front = [copy.deepcopy(p) for p in templates[126:139]]
    set_chars(front[0], "Improving OCR for Modern Korean Handwritten")
    set_chars(front[1], "Documents Using GAN-based Data Augmentation")
    set_chars(front[3], "DongChae Lee")
    set_chars(front[5], "Department of Industrial AI")
    set_chars(front[8], "Supervised by Professor ○ ○ ○")
    for p in front: section.append(p)
    for block in abstract:
        section.append(paragraph("  " + block, para="0", char="18", style="0"))
    footnote = copy.deepcopy(templates[156])
    set_chars(footnote, "* A thesis for the degree of Master in [Month] [Year].")
    section.append(footnote)
    section.append(copy.deepcopy(templates[157]))
    for label in table_names:
        section.append(tab_entry(templates[159], label))
    section.append(copy.deepcopy(templates[164]))
    for label in captions.values():
        section.append(tab_entry(templates[166], label))
    section.append(paragraph("기호", para="30", char="35", style="0", page=True))
    for block in symbols:
        section.append(paragraph(block, para="0", char="18", style="0"))
    placements = {
        "3.2 근대 국어 손글씨 데이터셋 구축": ["fig3_1"],
        "3.4 생성 데이터 기반 OCR 학습 및 적용 방법": ["fig3_2", "fig3_3", "fig3_4"],
        "IV. 실험 및 결과 분석": ["fig3_5"],
        "4.4 GAN 데이터셋에 따른 OCR 모델별 학습 성능 비교": ["fig4_1", "fig4_2"],
        "문자 보존용 분류기의 사전 검증 결과": ["fig4_3", "fig4_4", "fig4_5", "fig4_6"],
        "위치 정보를 남긴 Q1의 개발용 비교": ["fig4_7"],
        "정정 자료에서 학습 입력 변형을 추가한 Q2 비교": ["fig4_8"],
        "문자 보존 B3-C의 정정 자료 공통 수량 비교": ["fig4_9"],
        "V. 결론": ["fig4_10", "fig4_11"],
    }
    proto = ET.fromstring((WORK / "table_prototype.hml").read_text(encoding="utf-8")).find(".//TABLE")
    image_tokens = []
    chapter_first = True
    table_count = 0
    for block in body:
        for name in placements.get(block, []):
            token = "CODXFIG" + name.upper().replace("_", "X")
            section.append(paragraph(token, para="34", char="18", style="0"))
            section.append(paragraph(captions[name], para="3", char="3", style="12"))
            image_tokens.append((token, name))
        if re.fullmatch(r"(?:I|II|III|IV|V)\. .+", block):
            if chapter_first:
                p = copy.deepcopy(templates[171]);set_chars(p, block)
                chapter_first = False
            else:
                p = paragraph(block, para="27", char="25", style="9", page=True)
            section.append(p);section.append(paragraph("", char="1"))
        elif re.match(r"^[1-5]\.[1-4] ", block):
            section.append(paragraph(block, para="32", char="26"))
        elif block.startswith("표 ") and "\t" in block:
            lines = block.splitlines()
            section.append(paragraph(lines[0], para="33", char="3", style="13"))
            section.append(table_element(lines[1:], proto, 1500000000 + table_count))
            table_count += 1
        elif block in ("감사의 글", "참고문헌"):
            section.append(paragraph(block, para="27", char="25", style="0", page=True))
        elif block.startswith("[제출 전 작성자"):
            # Do not put editorial directions into the thesis acknowledgements.
            section.append(paragraph(""))
        elif len(block) < 90 and "\n" not in block and not block.endswith(("다.", "이다.", "%")):
            section.append(paragraph(block, para="32", char="24"))
        else:
            for line in block.splitlines():
                section.append(paragraph("  " + line))
    # Verify exact source definitions and page geometry before native conversion.
    for tag in ("CHARSHAPELIST", "STYLELIST", "TABDEFLIST", "FACENAMELIST", "BORDERFILLLIST"):
        left = original.find("./HEAD/MAPPINGTABLE/" + tag)
        right = root.find("./HEAD/MAPPINGTABLE/" + tag)
        assert ET.tostring(left) == ET.tostring(right), tag
    assert ET.tostring(original.find(".//PAGEDEF")) == ET.tostring(root.find(".//PAGEDEF"))
    for before, after in zip(original.findall(".//PARASHAPE"), root.findall(".//PARASHAPE")):
        assert ET.tostring(before) == ET.tostring(after)
    path = WORK / "thesis_populated.hml"
    ET.ElementTree(root).write(path, encoding="utf-16", xml_declaration=True)
    return path, image_tokens, {"native_tables": table_count, "embedded_figures": len(image_tokens),
        "original_format_definitions_preserved": True, "body_font_points": 11, "body_line_spacing_percent": 230,
        "page_definition": original.find(".//PAGEDEF").attrib,
        "page_margins": original.find(".//PAGEMARGIN").attrib,
        "metadata_source": "2025254003 이동채 콜로키엄 논문.hwp",
        "unknown_metadata": ["지도교수", "심사위원", "제출 연월"],
        "title_source": "Supplied colloquium title; main-template formatting preserved"}


def automation():
    hwp = win32com.client.DispatchEx("HWPFrame.HwpObject")
    if (hwp.GetTextFile("TEXT", "") or "").strip():
        raise RuntimeError("Refusing to edit a nonblank existing Hancom instance")
    hwp.XHwpWindows.Item(0).Visible = False
    if not hwp.RegisterModule("FilePathCheckDLL", MODULE):
        hwp.Quit();raise RuntimeError("Official file access module unavailable")
    return hwp


def insert_figures(hwp, tokens):
    for token, name in tokens:
        hwp.HAction.Run("MoveDocBegin")
        find = hwp.HParameterSet.HFindReplace
        hwp.HAction.GetDefault("RepeatFind", find.HSet)
        find.FindString = token;find.IgnoreMessage = 1
        find.Direction = hwp.FindDir("Forward")
        if not hwp.HAction.Execute("RepeatFind", find.HSet):
            raise ValueError("Missing figure anchor: " + token)
        hwp.HAction.Run("Delete")
        path = ROOT / "docs/thesis_figures" / (name + ".png")
        with Image.open(path) as image:
            width, height = image.size
        mm_width = min(138, 170 * width / height)
        mm_height = mm_width * height / width
        ctrl = hwp.InsertPicture(str(path), True, 1, False, False, 0, round(mm_width), round(mm_height))
        if ctrl is None:
            raise RuntimeError("Picture insertion failed: " + name)
        props = ctrl.Properties
        props.SetItem("TreatAsChar", True)
        ctrl.Properties = props
        hwp.HAction.Run("Cancel")
        print("Embedded " + name, flush=True)


def save_native(hwp):
    if not hwp.SaveAs(str(HWP), "HWP", "backup:false"):
        raise RuntimeError("HWP save failed")
    if not hwp.SaveAs(str(PDF), "PDF", ""):
        raise RuntimeError("Native PDF export failed")


def normalize(text):
    return re.sub(r"\s+", "", text)


def page_map(pdf):
    _, _, _, body, tables, captions = parse_manuscript()
    with pymupdf.open(pdf) as document:
        lines = [p.get_text().splitlines() for p in document]
    def contains(page, label):
        return any(normalize("".join(page[i:i + count])) == normalize(label)
                   for i in range(len(page)) for count in (1, 2, 3))
    start = next(i for i, page in enumerate(lines) if contains(page, "I.서론"))
    toc = next(i for i, page in enumerate(lines) if contains(page, "차례"))
    candidates = [b for b in body if re.fullmatch(r"(?:I|II|III|IV|V)\. .+|[1-5]\.[1-4] .+", b)]
    candidates += ["감사의 글", "참고문헌", *tables, *captions.values()]
    pages = {}
    for label in candidates:
        target = normalize(label)
        for page_index in range(start, len(lines)):
            page = lines[page_index]
            if any(normalize("".join(page[i:i + count])) == target
                   for i in range(len(page)) for count in (1, 2, 3)):
                pages[label] = str(page_index - start + 1)
                break
        if label not in pages:
            raise ValueError("Cannot locate formatted heading/caption: " + label)
    for label, target in (("Abstract", "Abstract"), ("표차례", "표차례"),
                          ("그림차례", "그림차례"), ("기호", "기호")):
        index = next(i for i in range(toc + 1, start) if contains(lines[i], target))
        value = index - toc + 1
        pages[label] = chr(0x2170 + value - 1) if value <= 12 else str(value)
    return pages, start, len(lines)


def finish_pagination():
    """Refresh actual TOC page numbers after native Hancom pagination settles."""
    report_path = WORK / "format_verification.json"
    report = json.loads(report_path.read_text(encoding="utf-8"))
    if digest(HWP) != report["hwp_sha256"] or digest(PDF) != report["pdf_sha256"]:
        raise ValueError("Formatted draft changed outside this workflow; preserve it")
    root = ET.fromstring((WORK / "thesis_with_figures.hml").read_text(encoding="utf-8"))
    mapping = root.find("./HEAD/MAPPINGTABLE/PARASHAPELIST")
    variants = {}
    for source in ("0", "3"):
        variant = copy.deepcopy(next(p for p in mapping if p.get("Id") == source))
        identifier = str(max(int(p.get("Id")) for p in mapping) + 1)
        variant.set("Id", identifier);variant.set("KeepWithNext", "true")
        mapping.append(variant);variants[source] = identifier
    mapping.set("Count", str(len(mapping)))
    for p in root.findall("./BODY/SECTION/P"):
        if p.find(".//PICTURE") is not None:
            p.set("ParaShape", variants["3"])
        elif re.match(r"표 \d-\d+\.", chars(p)) and p.find(".//TAB") is None:
            p.set("ParaShape", variants["0"])
    last_pages = None
    for iteration in range(4):
        pages, body_start, total = page_map(PDF)
        entries = []
        for p in root.findall("./BODY/SECTION/P"):
            for c in p.findall("./TEXT/CHAR"):
                tab = c.find("TAB")
                if tab is not None and (c.text or "").strip() in pages:
                    label = (c.text or "").strip()
                    tab.tail = pages[label]
                    entries.append(label)
        if len(entries) != 67:  # 26 outline/front entries + 25 tables + 16 figures.
            raise ValueError("Unexpected TOC entry count: " + str(len(entries)))
        path = WORK / "thesis_paginated.hml"
        ET.ElementTree(root).write(path, encoding="utf-16", xml_declaration=True)
        hwp = automation()
        try:
            assert hwp.Open(str(path), "HWPML2X", "forceopen:true")
            save_native(hwp)
        finally:
            hwp.Clear(1);hwp.Quit()
        after, body_start, total = page_map(PDF)
        if after == pages:
            report.update({"toc_verified": True, "toc_entries": len(entries),
                "native_page_count": total, "body_first_pdf_page": body_start + 1,
                "body_last_pdf_page": body_start + int(after["감사의 글"]) - 1,
                "body_pages": int(after["감사의 글"]) - 1,
                "hwp_sha256": digest(HWP), "pdf_sha256": digest(PDF),
                "actual_pages": after})
            report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
            print("TOC and page numbering verified; pages=" + str(total), flush=True)
            return report
        print("Repaginating TOC: pass " + str(iteration + 1), flush=True)
    raise RuntimeError("Page numbers did not stabilize; do not deliver unchecked TOC")


def main():
    if HWP.exists() or PDF.exists():
        raise FileExistsError("Preserve existing formatted thesis before starting a new run")
    path, tokens, report = build_document()
    assert report["native_tables"] == 25 and report["embedded_figures"] == 16
    hwp = automation()
    try:
        assert hwp.Open(str(path), "HWPML2X", "forceopen:true")
        print("Opened populated template; pages=" + str(hwp.PageCount), flush=True)
        insert_figures(hwp, tokens)
        save_native(hwp)
        (WORK / "thesis_with_figures.hml").write_text(hwp.GetTextFile("HWPML2X", ""), encoding="utf-8")
        report["native_page_count"] = hwp.PageCount
    finally:
        hwp.Clear(1);hwp.Quit()
    report.update({"hwp": HWP.relative_to(ROOT).as_posix(), "pdf": PDF.relative_to(ROOT).as_posix(),
                   "hwp_sha256": digest(HWP), "pdf_sha256": digest(PDF)})
    (WORK / "format_verification.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
