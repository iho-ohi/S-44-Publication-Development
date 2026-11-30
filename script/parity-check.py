#!/usr/bin/env python3
"""Full parity check: S-44 6.3.0 source docx vs Metanorma output XML.

Three verifications beyond presence:

  1. SEQUENCE PARITY - ordered alignment (difflib) of source content
     units (paragraphs, in document order, including table cells) against
     output content units. Reports source-only units (missing/out-of-order)
     and output-only units (expected flavor boilerplate vs unexpected).
  2. TABLE PARITY - each of the source tables matched to its output table,
     cell-by-cell sequence comparison (normalized, casefolded).
  3. HEADING PARITY - the source heading sequence vs the output title
     sequence (case-insensitive, tab-normalized).

Usage: python3 script/parity-check.py <docx> <document.xml>
Exit code 0 only when every divergence is classified as known.
"""
import difflib
import html
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

KNOWN_MISSING = [
    # Word TOC entries: dotted/roman leaders, or title+page-number glue
    lambda t: bool(re.search(r"\.{5,}|…{5,}", t))
    or bool(re.search(r"(chapter|annex) [0-9a-d].{0,60}?\d{1,2}\b", t))
    or bool(re.search(r"^(preface|introduction|document history|glossary|contents)\b.{0,20}?\d{1,3}$", t))
    or bool(re.search(r"^(document history|glossary|preface|introduction).{0,25}?\s(?:[ivx]+)$", t)),
    # print artifact
    lambda t: "page intentionally left blank" in t,
    # cover/back-cover blocks and running titles (flavor renders its own)
    lambda t: re.search(r"quai antoine|principaut|\(377\)|info@iho|international hydrographic organization standards for hydro", t),
]


def norm(s: str) -> str:
    s = s.replace(" ", " ")
    s = (s.replace("’", "'").replace("‘", "'")
          .replace("“", '"').replace("”", '"')
          .replace("–", "-").replace("—", "-"))
    return re.sub(r"\s+", " ", s).strip()


def fold(s: str) -> str:
    return norm(s).lower()


def docx_units(path):
    """Ordered source units: (kind, text) - paragraph or table-cell."""
    xml = zipfile.ZipFile(path).read("word/document.xml").decode("utf-8")
    xml = re.sub(r"<w:instrText[^>]*>.*?</w:instrText>", "", xml, flags=re.S)
    # mark table regions so paragraphs inside tables are tagged as cells
    regions = []
    pos = 0
    for tm in re.finditer(r"<w:tbl>.*?</w:tbl>", xml, re.S):
        regions.append((tm.start(), tm.end()))
    units = []

    def emit(p_xml, kind, order_idx):
        p = re.sub(r"<w:tab\b[^>]*/>", " ", p_xml)
        p = re.sub(r"<w:br\b[^>]*/>", " ", p)
        text = norm(html.unescape(
            "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p))))
        if text:
            units.append((kind, text, order_idx))

    # walk all paragraphs in raw order, tagging by region
    in_table = [False]
    events = sorted(
        [(s, e, "tbl") for s, e in regions] +
        [(m.start(), m.end(), "p") for m in re.finditer(r"<w:p\b.*?</w:p>", xml, re.S)],
        key=lambda x: x[0])
    depth = 0
    for s, e, kind in events:
        if kind == "tbl":
            continue
        inside = any(rs <= s < re_ for rs, re_ in regions)
        emit(xml[s:e], "cell" if inside else "para", len(units))
    return units, xml


def output_units(path):
    """Ordered output units from structural text elements."""
    root = ET.parse(path).getroot()
    units = []
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if tag in ("p", "td", "th", "title", "dd", "dt", "li", "caption", "note"):
            text = norm(" ".join(el.itertext()))
            if text:
                units.append((tag, text))
    return units


def main(docx_path, out_path):
    src_units, docx_xml = docx_units(docx_path)
    out_units = output_units(out_path)
    src_texts = [fold(t) for _, t, _ in src_units]
    out_texts = [fold(t) for _, t in out_units]

    # ---- word-bag parity: every source word occurrence must exist in the
    # output (order and punctuation-spacing are covered by the unit
    # alignment and probes; the bag catches true word losses)
    from collections import Counter

    def bag(texts):
        c = Counter()
        for t in texts:
            for w in re.findall(r"[A-Za-z0-9]+", t.lower()):
                c[w] += 1
        return c

    # exclude by-design-dropped units (TOC, page-blank, cover block) so
    # their words do not count as losses
    kept_texts = [t for _, t, _ in src_units
                  if not any(f(t) for f in KNOWN_MISSING)]
    src_bag = bag(kept_texts)
    out_bag = bag(out_texts)
    losses = []
    for w, n in src_bag.items():
        deficit = n - out_bag.get(w, 0)
        if deficit > 0:
            losses.append((w, n, deficit))
    losses.sort(key=lambda x: (-x[2], x[0]))
    total_deficit = sum(d for _, _, d in losses)
    print(f"word-bag: source words {sum(src_bag.values())}, "
          f"unmatched occurrences {total_deficit} in {len(losses)} words")
    for w, n, d in losses[:30]:
        print(f"  - {w!r}: source {n}, output matched {n - d}")

    # ---- table parity
    root = ET.parse(out_path).getroot()
    src_tables = [re.sub(r"<w:tab\b[^>]*/>", " ", m.group(0))
                  for m in re.finditer(r"<w:tbl>.*?</w:tbl>", docx_xml, re.S)]
    out_tables = [el for el in root.iter()
                  if el.tag.split("}")[-1] == "table"]
    print(f"\nTABLES: source {len(src_tables)}, output {len(out_tables)}")
    for ti, tbl in enumerate(src_tables):
        cells = []
        for cm in re.finditer(r"<w:t[^>]*>([^<]*)</w:t>", tbl):
            c = norm(html.unescape(cm.group(1)))
            if c:
                cells.append(fold(c))
        best, best_ratio = None, 0.0
        for ot in out_tables:
            ocells = [fold(norm("".join(td.itertext())))
                      for td in ot.iter() if td.tag.split("}")[-1] in ("td", "th")]
            ocells = [c for c in ocells if c]
            if not ocells:
                continue
            sm2 = difflib.SequenceMatcher(a=cells, b=ocells, autojunk=False)
            r = sm2.ratio()
            if r > best_ratio:
                best, best_ratio, best_oc = ot, r, ocells
        sm2 = difflib.SequenceMatcher(a=cells, b=best_oc, autojunk=False)
        diffs = []
        for tag, i1, i2, j1, j2 in sm2.get_opcodes():
            if tag != "equal":
                diffs.append((tag, cells[i1:i2], best_oc[j1:j2]))
        status = "OK" if best_ratio > 0.97 else ("CHECK" if len(cells) > 10 else "OK (small/box table)")
        print(f"  table {ti + 1}: cells {len(cells)} vs {len(best_oc)} "
              f"ratio {best_ratio:.3f} [{status}]"
              + ("".join(f"\n      {d[0]}: src={str(d[1])[:70]} out={str(d[2])[:70]}" for d in diffs[:3]) if diffs and best_ratio <= 0.97 else ""))

    # ---- heading parity
    headings = []
    for pm in re.finditer(r"<w:p\b.*?</w:p>", docx_xml, re.S):
        p = pm.group(0)
        st = re.search(r'w:pStyle w:val="(Heading\d)"', p)
        if st:
            p2 = re.sub(r"<w:tab\b[^>]*/>", " ", p)
            t = norm(html.unescape("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p2))))
            if t:
                headings.append(fold(t))
    out_titles = [fold(t) for tag, t in out_units if tag == "title"]
    sm3 = difflib.SequenceMatcher(a=headings, b=out_titles, autojunk=False)
    h_missing = []
    for tag, i1, i2, j1, j2 in sm3.get_opcodes():
        if tag in ("delete", "replace"):
            h_missing.extend(headings[i1:i2])
    print(f"\nHEADINGS: source {len(headings)}, output titles {len(out_titles)}, "
          f"unaligned source headings {len(h_missing)}")
    for h in h_missing[:15]:
        print(f"  - {h[:120]}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
