#!/usr/bin/env python3
"""Deep coverage audit: S-44 6.3.0 source docx vs Metanorma output XML.

Checks, in document order:
  1. every source paragraph text (len >= 20) appears in the output
  2. every source table appears (count + per-table cell text coverage)
  3. figure/image counts match
  4. formula (OMML) count matches stem output
  5. no [NOTE]-style admonition artifacts for Note-led paragraphs
  6. heading-text coverage

Usage: python3 script/audit-coverage.py reference-docs/<doc>.docx sources/6.3.0/document.xml
"""
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def norm(s: str) -> str:
    s = s.replace(" ", " ")
    s = s.replace("’", "'").replace("‘", "'")
    s = s.replace("“", '"').replace("”", '"')
    s = s.replace("–", "-").replace("—", "-")
    return re.sub(r"\s+", " ", s).strip()


def docx_paragraphs(path):
    """All paragraph texts in document order, flagged with location."""
    xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
    # strip field instructions but keep cached field RESULTS (TOC pages etc.)
    xml = re.sub(r"<w:instrText[^>]*>.*?</w:instrText>", "", xml, flags=re.S)
    paras = []
    for pm in re.finditer(r"<w:p\b.*?</w:p>", xml, re.S):
        p = pm.group(0)
        text = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))
        paras.append(norm(text))
    return paras, xml


def output_text(path):
    root = ET.parse(path).getroot()
    return norm(" ".join(root.itertext()))


def main(docx_path, out_path):
    paras, docx_xml = docx_paragraphs(docx_path)
    out = output_text(out_path)

    content = [p for p in paras if len(p) >= 20]
    missing = [p for p in content if p not in out]
    print(f"paragraphs: {len(paras)} total, {len(content)} substantive (>=20 ch)")
    print(f"  covered:  {len(content) - len(missing)}")
    print(f"  MISSING:  {len(missing)}")
    for p in missing[:20]:
        print(f"    - {p[:110]}")

    # short texts (captions, labels, numbers): report ratio only
    shorts = [p for p in paras if 0 < len(p) < 20]
    short_missing = sum(1 for p in shorts if p not in out)
    print(f"short texts (<20 ch): {len(shorts)}, missing {short_missing}")

    # tables: source count vs output count
    src_tbls = docx_xml.count("<w:tbl>")
    out_root = ET.parse(out_path).getroot()
    out_tbls = len(out_root.findall(".//table")) + len(
        out_root.findall(".//{https://www.metanorma.org}table"))
    print(f"tables: source {src_tbls}, output {out_tbls}")

    # table cell coverage: every cell paragraph text (>=15 ch) in output
    cells = []
    for tm in re.finditer(r"<w:tbl>.*?</w:tbl>", docx_xml, re.S):
        for cm in re.finditer(r"<w:t[^>]*>([^<]*)</w:t>", tm.group(0)):
            t = norm(cm.group(1))
            if len(t) >= 15:
                cells.append(t)
    cell_missing = [c for c in cells if c not in out]
    print(f"table cell texts (>=15 ch): {len(cells)}, missing {len(cell_missing)}")
    for c in cell_missing[:10]:
        print(f"    - {c[:110]}")

    # figures: source drawings vs output figure/img
    src_imgs = len(re.findall(r"<a:blip ", docx_xml))
    out_figs = len(out_root.findall(".//figure")) + len(out_root.findall(".//img"))
    print(f"figures: source blips {src_imgs}, output figure/img {out_figs}")

    # formulas: OMML count vs stem
    src_math = docx_xml.count("<m:oMath")
    out_stem = len(out_root.findall(".//stem")) + len(out_root.findall(".//{https://www.metanorma.org}stem"))
    print(f"formulas: source OMML {src_math}, output stem {out_stem}")

    # no [NOTE] admonitions: Note-led paragraphs must be plain, and output
    # must contain no "Note:" doubled-label artifacts
    admon = [x for x in re.findall(r"[Nn]OTE\s*\d", out)]
    print(f"'NOTE n' artifacts in output: {len(admon)}")

    headings_src = []
    for pm in re.finditer(r"<w:p\b.*?</w:p>", docx_xml, re.S):
        p = pm.group(0)
        st = re.search(r'w:pStyle w:val="(Heading\d)"', p)
        if st:
            t = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))
            if norm(t):
                headings_src.append((st.group(1), norm(t)))
    miss_h = [h for h in headings_src if h[1] not in out]
    print(f"headings: source {len(headings_src)}, missing in output {len(miss_h)}")
    for h in miss_h[:10]:
        print(f"    - {h}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
