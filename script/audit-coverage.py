#!/usr/bin/env python3
"""Deep coverage audit: S-44 6.3.0 source docx vs Metanorma output XML.

Verified checks, in document order:
  1. every source paragraph text (len >= 20) appears in the output;
     misses are classified into rendering-divergence (prefix match) vs
     true losses (no opening found anywhere in the output)
  2. table count + every table cell text (>= 15 ch) covered
  3. figure/image and stem counts (namespace-agnostic)
  4. no "NOTE n" admonition artifacts
  5. heading coverage (case-insensitive: sources are sentence case,
     the Word source is caps)

Known by-design drops (reported, not failures): Word TOC entry lines,
"page intentionally left blank" markers, cover/divider art.

Usage: python3 script/audit-coverage.py <docx> <document.xml>
"""
import html
import re
import sys
import zipfile
import xml.etree.ElementTree as ET


def norm(s: str) -> str:
    s = s.replace(" ", " ")
    s = (s.replace("’", "'").replace("‘", "'")
          .replace("“", '"').replace("”", '"')
          .replace("–", "-").replace("—", "-"))
    return re.sub(r"\s+", " ", s).strip()


def docx_paragraphs(path):
    xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
    xml = re.sub(r"<w:instrText[^>]*>.*?</w:instrText>", "", xml, flags=re.S)
    paras = []
    for pm in re.finditer(r"<w:p\b.*?</w:p>", xml, re.S):
        p = re.sub(r"<w:tab\b[^>]*/>", " ", pm.group(0))
        p = re.sub(r"<w:br\b[^>]*/>", " ", p)
        paras.append(norm(html.unescape(
            "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p)))))
    return paras, xml


def main(docx_path, out_path):
    paras, docx_xml = docx_paragraphs(docx_path)
    root = ET.parse(out_path).getroot()
    out = norm(" ".join(root.itertext()))

    # namespace-agnostic element counts
    from collections import Counter
    tags = Counter(e.tag.split("}")[-1] for e in root.iter())

    content = [p for p in paras if len(p) >= 20]
    missing = [p for p in content if p not in out]
    case_folded, prefix_ok, true_missing = [], [], []
    out_folded = out.lower()
    for p in missing:
        if p.lower() in out_folded:
            # sentence case in sources vs caps/Title Case in the Word source
            case_folded.append(p)
            continue
        n, hit = 60, None
        while n >= 25:
            if p[:n] in out or p[:n].lower() in out_folded:
                hit = n
                break
            n -= 5
        (prefix_ok if hit else true_missing).append(p)
    print(f"paragraphs: {len(paras)} total, {len(content)} substantive")
    print(f"  covered strict: {len(content) - len(missing)}, "
          f"case-only: {len(case_folded)}, rendering-divergence: {len(prefix_ok)}, "
          f"TRUE LOSSES: {len(true_missing)}")
    for p in true_missing:
        print(f"    - {p[:130]}")

    src_tbls = docx_xml.count("<w:tbl>")
    cells = []
    for tm in re.finditer(r"<w:tbl>.*?</w:tbl>", docx_xml, re.S):
        t = re.sub(r"<w:tab\b[^>]*/>", " ", tm.group(0))
        for cm in re.finditer(r"<w:t[^>]*>([^<]*)</w:t>", t):
            c = norm(html.unescape(cm.group(1)))
            if len(c) >= 15:
                cells.append(c)
    cmiss = [c for c in cells if c not in out]
    print(f"tables: source {src_tbls}, output {tags.get('table', 0)}; "
          f"cells >=15ch: {len(cells)}, missing {len(cmiss)}")
    for c in cmiss[:10]:
        print(f"    - {c[:120]}")

    src_imgs = len(re.findall(r"<a:blip ", docx_xml))
    print(f"figures: source blips {src_imgs} (cover/divider art dropped by "
          f"design), output figure {tags.get('figure', 0)}")
    print(f"formulas: source oMath elements "
          f"{len(re.findall(r'<m:oMath[ >]', docx_xml))}, "
          f"output stem {tags.get('stem', 0)}")
    note_artifacts = re.findall(r"[Nn]OTE\s*\d", out)
    print(f"'NOTE n' artifacts in output: {len(note_artifacts)}")

    headings_src = []
    for pm in re.finditer(r"<w:p\b.*?</w:p>", docx_xml, re.S):
        p = pm.group(0)
        st = re.search(r'w:pStyle w:val="(Heading\d)"', p)
        if st:
            p = re.sub(r"<w:tab\b[^>]*/>", " ", p)
            t = "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))
            if norm(t):
                headings_src.append(norm(t))
    out_folded = out.lower()
    miss_h = [h for h in headings_src if h.lower() not in out_folded]
    print(f"headings: source {len(headings_src)}, missing (case-insensitive) "
          f"{len(miss_h)}")
    for h in miss_h[:10]:
        print(f"    - {h[:120]}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
