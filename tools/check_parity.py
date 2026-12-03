#!/usr/bin/env python3
"""Machine parity check: FINAL_clean docx  vs.  rebuilt LaTeX / compiled PDF.

    python3 tools/check_parity.py            # after compiling both volumes into build/

Four independent checks per volume (results -> build/parity_<vol>.json, summary on stdout):

 A. PDF text parity.  Text is read from the docx XML directly (w:t / m:t runs,
    no pandoc involved) and from the compiled PDF with pdftotext (running head
    and page number cropped away).  Both sides are normalised (Unicode NFKC,
    quotes, all white space and hyphens removed -- pdftotext rejoins words that
    TeX hyphenated) and every docx paragraph must then occur in the PDF, in
    document order, with nothing left over between two paragraphs except
    table text, list markers and repeated table header rows.
 B. Source text parity.  The .tex project is read back with pandoc into an AST
    and compared paragraph by paragraph with the docx text, this time keeping
    spaces and hyphens (only white-space runs are collapsed).
 C. Numbering.  Every heading / figure / table number typed in the docx (and
    used by its static cross-references) is compared with the number LaTeX
    generated (build/<vol>.aux).
 D. Key quantities.  Fixed strings from the change lists are counted in the
    docx text and in the PDF text; the counts must agree.
"""
import collections
import json
import pathlib
import re
import subprocess
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET

ROOT = pathlib.Path(__file__).resolve().parent.parent
# the Word source files: in "source/" inside this repository, or next to it in the review folder
SRC = ROOT / "source" if (ROOT / "source").is_dir() else ROOT.parent / "final_2026-11-23"
BUILD = ROOT / "build"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"

VOLUMES = {
    "main": ("dissertation_MAIN_FINAL_clean.docx", "main"),
    "app": ("dissertation_APPENDICES_FINAL_clean.docx", "appendices"),
}
NUMWORD = {"1": "One", "2": "Two", "3": "Three", "4": "Four", "5": "Five"}
HEADNUM = re.compile(r"^((?:\d+|[A-G])(?:\.\d+)*) (.+)$", re.S)

KEY_QUANTITIES = [
    "Holm-adjusted P = .01", "P = .012", ".012", "11/14", "82.7%", "158 files", "28,340",
    "92%", "19/365", "88.9%", "90.9%", "3/5", "20/20", "90.9", "49.1", "−0.045", "0.61",
    "0.35", "four published", "Faker", "PROT008-SR1", "sponsor permission",
    "private or access-restricted", "information-matched", "accepted JMIR", "71.5%",
    "24,335", "real, identifiable", "published article’s revision-1", "ρ = −0.78",
    "Claude Sonnet 4.6",
]


def balanced(s, i):
    """s[i] == '{'; index just past the matching '}'."""
    depth = 0
    while True:
        c = s[i]
        if c == "\\":
            i += 2
            continue
        if c == "{":
            depth += 1
        elif c == "}":
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1


# --------------------------------------------------------------------------- docx
MATHMARK = "\x00MATH\x00"


def para_text(p):
    """(full text, skeleton with each formula replaced by MATHMARK, [formula texts])."""
    full, skel, maths = [], [], []

    def walk(el, in_math):
        if el.tag == M + "oMath" and not in_math:
            buf = [t.text or "" for t in el.iter(M + "t")]
            maths.append("".join(buf))
            full.append("".join(buf))
            skel.append(MATHMARK)
            return
        if el.tag == W + "t":
            full.append(el.text or "")
            skel.append(el.text or "")
        elif el.tag in (W + "tab", W + "br", W + "cr"):
            full.append(" ")
            skel.append(" ")
        elif el.tag == W + "noBreakHyphen":
            full.append("-")
            skel.append("-")
        for ch in el:
            walk(ch, in_math)
    walk(p, False)
    return "".join(full), "".join(skel), maths


LABEL_COLON = re.compile(r"^((?:Figure|Table) [0-9A-G]+\.\d+):")


def caption_below_keys(key):
    """Tables whose caption LaTeX prints underneath (unbreakable tables): see tools/build_tex.py."""
    try:
        import tools  # noqa: F401  (not a package; only the constant is needed)
    except Exception:
        pass
    heights = json.loads((BUILD / f"measure_{key}_heights.json").read_text())
    limit = 600
    src = (ROOT / "tools" / "build_tex.py").read_text(encoding="utf8")
    m = re.search(r"^MAX_UNBREAKABLE = (\d+)", src, re.M)
    if m:
        limit = int(m.group(1))
    return {k for k, h in heights.items() if h <= limit}


def docx_blocks(path, caption_below=frozenset()):
    """Document-order list of dicts: kind p|cell, style, text, list, math, table."""
    root = ET.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    body = root.find(W + "body")
    blocks, tcount = [], [0]

    def walk(parent, table):
        for el in parent:
            if el.tag == W + "p":
                st = el.find(f"{W}pPr/{W}pStyle")
                blocks.append({
                    "kind": "cell" if table else "p",
                    "style": st.get(W + "val") if st is not None else "",
                    "text": para_text(el)[0],
                    "skeleton": para_text(el)[1],
                    "maths": para_text(el)[2],
                    "list": el.find(f"{W}pPr/{W}numPr") is not None,
                    "math": el.find(f".//{M}oMath") is not None,
                    "table": table,
                })
            elif el.tag == W + "tbl":
                tcount[0] += 1
                tid = table or tcount[0]
                first = True
                for tr in el.findall(W + "tr"):
                    n0 = len(blocks)
                    for tc in tr.findall(W + "tc"):
                        walk(tc, tid)
                    if first:
                        for b in blocks[n0:]:
                            b["header_row"] = True
                        first = False
            elif el.tag in (W + "sdt", W + "sdtContent"):
                walk(el, table)
    walk(body, 0)
    # "Open in Word to build the table of contents." etc.: placeholders under the
    # three generated-list headings of the Word file; LaTeX generates the real lists.
    for b in blocks:
        if re.fullmatch(r"Open in Word to build the (table of contents|list of figures|list of tables)\.", b["text"].strip()):
            b["style"] = "TOCHeading"
    return [b for b in blocks if b["text"].strip()]


# --------------------------------------------------------------------------- normalise
QUOTES = str.maketrans({"‘": "'", "’": "'", "“": '"', "”": '"', "`": "'", "′": "'"})


def squash(s):
    """Aggressive form used against PDF text: no white space, no hyphens."""
    s = unicodedata.normalize("NFKC", s).translate(QUOTES)
    s = s.replace("''", '"')
    # accents drawn over a formula symbol (\\hat p, \\bar x) are attributes in Word, glyphs in the PDF
    s = re.sub(r"[\u0302\u0304\u0305\u00af\u02c6\u005e]", "", unicodedata.normalize("NFD", s))
    s = unicodedata.normalize("NFC", s)
    s = s.replace("⋅", "·").replace("∆", "Δ").replace("√", "")      # radical sign: structure in Word, glyph in the PDF
    return re.sub(r"[\s\u200b\u00ad\u2010\u2011\-]", "", s)


def soft(s):
    """Mild form used against the LaTeX source: collapse white space only."""
    s = unicodedata.normalize("NFKC", s).translate(QUOTES).replace("\u200b", "")
    return re.sub(r"\s+", " ", s).strip()


# --------------------------------------------------------------------------- A: PDF
def pdf_pages(pdf):
    # crop: running head and rule (above y=95) and the page number (below y=750) are left out; the
    # text block of the submitted layout runs from y=104.7 to y=745
    txt = subprocess.run(["pdftotext", "-raw", "-x", "0", "-y", "95", "-W", "612", "-H", "655", str(pdf), "-"],
                         check=True, capture_output=True, text=True).stdout
    return txt.split("\f")


def heading_expected(b):
    """How a docx heading paragraph appears in the PDF."""
    m = HEADNUM.match(b["text"].strip())
    if b["style"] == "Heading1" and m:
        num, title = m.groups()
        return ("Chapter " + NUMWORD.get(num, num) if num.isdigit() else "Appendix " + num) + " " + title
    return b["text"]


LISTMARK = re.compile(r"(\d+\.|•|–|\([a-z0-9]+\)|[a-z]\))$")


def check_pdf(blocks, pdf, caption_below=frozenset()):
    pages = pdf_pages(pdf)
    # generated lists (Contents / List of Figures / List of Tables) are not docx text
    first = [p.strip().split("\n")[0].strip() if p.strip() else "" for p in pages]
    try:
        toc0 = first.index("Contents")
        toc1 = first.index("List of Abbreviations")
    except ValueError:
        sys.exit("cannot locate the generated lists in " + str(pdf))
    stream = squash("".join(pages[:toc0] + pages[toc1:]))
    res = {"pdf_pages": len(pages), "generated_list_pages": [toc0 + 1, toc1],
           "pdf_chars": len(stream), "issues": [], "cosmetic": collections.Counter()}

    # floats: figure captions, and the one-cell "Figure" tables (code excerpts)
    floats, fig_tables = [], set()
    table_cells = {}                     # caption block id -> cell blocks of a floated table
    for j, b in enumerate(blocks):
        if b["kind"] == "p" and re.match(r"Figure [0-9A-G]+\.\d+:", b["text"]):
            floats.append(b)
            # a one-cell table directly before its Figure caption is the figure body (a code or
            # data excerpt); a multi-cell table before a Figure caption is an ordinary table
            if j and blocks[j - 1]["kind"] == "cell" and \
                    sum(1 for c in blocks if c["kind"] == "cell" and c["table"] == blocks[j - 1]["table"]) == 1:
                fig_tables.add(blocks[j - 1]["table"])
    for b in blocks:
        if b["kind"] == "cell" and b["table"] in fig_tables:
            floats.append(b)
    # tables that LaTeX prints as one float (tabular with the caption underneath): the order
    # relative to the surrounding paragraphs may change, so the whole table -- cells, then
    # caption -- is compared as one item, like a figure float
    table_floats = set()
    for j, b in enumerate(blocks):
        if b["kind"] != "p" or b["style"] != "TableCaption":
            continue
        m = re.match(r"Table ([0-9A-G]+\.\d+): ", b["text"])
        if not m or ("Table " + m.group(1)) not in caption_below:
            continue
        k = j + 1
        cells = []
        while k < len(blocks) and blocks[k]["kind"] == "cell" and blocks[k]["table"] == blocks[j + 1]["table"]:
            cells.append(blocks[k]); k += 1
        assert cells, b["text"][:60]
        floats.append(b)                  # the caption alone must occur once anywhere in the PDF
        table_floats.update(id(c) for c in cells)
        table_cells[id(b)] = cells
        table_floats.add(id(b))
    floatset = set(map(id, floats)) | table_floats
    # group the cells of each figure-table into one item (they are contiguous in the PDF)
    items, cur = [], None
    for b in floats:
        if b["kind"] == "cell":
            if cur and cur["table"] == b["table"]:
                cur["text"] += b["text"]
                continue
            cur = {"table": b["table"], "text": b["text"], "kind": "figcell"}
            items.append(cur)
        else:
            items.append(b)
    res["floats"] = len(items)
    for it in sorted(items, key=lambda it: -len(it["text"])):
        t = squash(LABEL_COLON.sub(r"\1", it["text"]))
        n = stream.count(t)
        if n == 1 and id(it) in table_cells:
            # a floated table: the caption is printed directly under the table, whose cells fill
            # exactly the L characters before it (pdftotext reads the rows in order)
            cells = table_cells[id(it)]
            want = collections.Counter("".join(squash(c["text"]) for c in cells))
            c0 = stream.find(t)
            region = stream[max(0, c0 - sum(want.values())):c0]
            if collections.Counter(region) == want:
                stream = stream[:c0 - len(region)] + stream[c0 + len(t):]
                res["cosmetic"]["table with its caption underneath, compared as one block"] += 1
            else:
                res["issues"].append({"type": "cells of a floated table differ from the Word table",
                                      "text": it["text"][:60], "pdf_only": "".join(sorted((collections.Counter(region) - want).elements()))[:120],
                                      "docx_only": "".join(sorted((want - collections.Counter(region)).elements()))[:120]})
                stream = stream[:c0] + stream[c0 + len(t):]
        elif n == 1:
            stream = stream.replace(t, "", 1)
        elif n == 0 and it["kind"] == "figcell":
            # verbatim / tabular rows: allow a different reading order inside the float
            k = stream.find(t[:25])
            if k >= 0 and collections.Counter(stream[k:k + len(t)]) == collections.Counter(t):
                stream = stream[:k] + stream[k + len(t):]
                res["cosmetic"]["reading order inside a figure float"] += 1
            else:
                res["issues"].append({"type": "float text not found", "text": it["text"][:120]})
        else:
            res["issues"].append({"type": "float text found %d times" % n, "text": it["text"][:120]})

    pos, pending, matched = 0, [], 0
    todo = [b for b in blocks if id(b) not in floatset and b["style"] != "TOCHeading"]
    res["docx_blocks"] = len(blocks)
    res["skipped_generated_headings"] = sum(b["style"] == "TOCHeading" for b in blocks)

    def settle(residual, b):
        """residual = PDF text between two matched paragraphs."""
        if b is not None and b["list"]:
            m = LISTMARK.search(residual)
            if m:
                residual = residual[:m.start()]
                res["cosmetic"]["list marker generated by LaTeX"] += 1
        want = collections.Counter("".join(squash(c["text"]) for c in pending))
        got = collections.Counter(residual)
        if got == want:
            return True
        extra = got - want
        if not (want - got) and pending:
            # header rows repeated at the top of continuation pages
            tables = {}
            for c in pending:
                if c.get("header_row"):
                    tables.setdefault(c["table"], []).append(squash(c["text"]))
            for combo in tables.values():
                h = collections.Counter("".join(combo))
                while h and not (h - extra):
                    extra = extra - h
                    res["cosmetic"]["table header row repeated on a continuation page"] += 1
            if not extra:
                return True
        res["issues"].append({
            "type": "unexpected text between paragraphs",
            "before": (b["text"][:80] if b else "<end of document>"),
            "pdf_only": "".join(sorted((got - want).elements()))[:200],
            "docx_only": "".join(sorted((want - got).elements()))[:200],
            "residual_head": residual[:200]})
        return False

    slack = 0
    for b in todo:
        if b["kind"] == "cell":
            pending.append(b)
            continue
        t = squash(LABEL_COLON.sub(r"\1", heading_expected(b) if b["style"].startswith("Heading") else b["text"]))
        limit = sum(len(squash(c["text"])) for c in pending) * 3 + 400 + slack
        k = stream.find(t, pos)
        if k < 0 or k - pos > limit:
            # Same characters, different order?  Word stores a formula as a tree
            # (sub/superscripts, fractions); pdftotext reads its glyphs left to right.
            k0 = stream.find(t[:20], pos)
            if (b["math"] and 0 <= k0 <= pos + limit
                    and collections.Counter(stream[k0:k0 + len(t)]) == collections.Counter(t)):
                res["cosmetic"]["glyph order inside a formula"] += 1
                res.setdefault("formula_order_paragraphs", []).append(b["text"][:120])
                k = k0
            else:
                n = 0
                if k0 >= 0:
                    while n < len(t) and k0 + n < len(stream) and stream[k0 + n] == t[n]:
                        n += 1
                res["issues"].append({"type": "paragraph not found in PDF", "style": b["style"],
                                      "text": b["text"][:100], "diverges_docx": t[max(n - 30, 0):n + 50],
                                      "diverges_pdf": stream[k0 + max(n - 30, 0):k0 + n + 50] if k0 >= 0 else stream[pos:pos + 80],
                                      "pos": pos, "k": k, "k0": k0, "limit": limit, "n": n, "len_t": len(t)})
                slack += len(t) + 200
                continue
        if slack == 0:
            settle(stream[pos:k], b)
        slack = 0
        pending = []
        pos = k + len(t)
        matched += 1
    settle(stream[pos:], None)
    res["paragraphs_matched_in_order"] = matched
    res["paragraphs_to_match"] = sum(b["kind"] == "p" for b in todo)
    res["table_cells"] = sum(b["kind"] == "cell" for b in todo)
    res["cosmetic"] = dict(res["cosmetic"])
    return res, "".join(pages)


# --------------------------------------------------------------------------- B: source
def ast_blocks(master):
    js = json.loads(subprocess.run(["pandoc", "-f", "latex", "-t", "json", master], cwd=ROOT,
                                   check=True, capture_output=True, text=True).stdout)
    out, maths = [], []

    def inl(xs):
        s = []
        for x in xs:
            t, c = x["t"], x.get("c")
            if t == "Str":
                s.append(c)
            elif t in ("Space", "SoftBreak", "LineBreak"):
                s.append(" ")
            elif t in ("Emph", "Strong", "Underline", "Strikeout", "Superscript", "Subscript", "SmallCaps"):
                s.append(inl(c))
            elif t in ("Code", "Math", "RawInline"):
                s.append(c[1] if t != "RawInline" else "")
                if t == "Math":
                    maths.append(c[1])
                    s[-1] = MATHMARK
            elif t in ("Link", "Span", "Quoted", "Image"):
                if t == "Quoted":
                    q = '"' if c[0]["t"] == "DoubleQuote" else "'"
                    s.append(q + inl(c[1]) + q)
                elif t == "Image":
                    pass
                else:
                    s.append(inl(c[1]))
            elif t == "Cite":
                s.append(inl(c[1]))
        return "".join(s)

    def blk(bs):
        for b in bs:
            t, c = b["t"], b.get("c")
            if t in ("Para", "Plain"):
                out.append(inl(c))
            elif t == "Header":
                out.append(inl(c[2]))
            elif t == "CodeBlock":
                out.append(c[1])
            elif t in ("BlockQuote",):
                blk(c)
            elif t in ("BulletList",):
                for it in c:
                    blk(it)
            elif t == "OrderedList":
                for it in c[1]:
                    blk(it)
            elif t == "Div":
                blk(c[1])
            elif t == "Figure":
                blk(c[2])
                blk(c[1][1])
            elif t == "Table":
                cap = c[1][1]
                blk(cap)
                seen = []
                for row in c[3][1]:          # \\endfirsthead and \\endhead repeat the header row
                    if row[1] in seen:
                        continue
                    seen.append(row[1])
                    for cell in row[1]:
                        blk(cell[4])
                for body in c[4]:
                    for row in body[2] + body[3]:
                        for cell in row[1]:
                            blk(cell[4])
    blk(js["blocks"])
    return [o for o in out if o.strip()], maths


DETEX = {"kappa": "κ", "rho": "ρ", "delta": "δ", "Delta": "Δ", "alpha": "α", "epsilon": "ϵ",
         "chi": "χ", "rightarrow": "→", "times": "×", "approx": "≈", "pm": "±", "geq": "≥",
         "leq": "≤", "sim": "∼", "cap": "∩", "subseteq": "⊆", "cdot": "⋅", "ldots": "…",
         "max": "max", "min": "min", "Pr": "Pr", "lbrack": "[", "rbrack": "]",
         "%": "%", "_": "_", "{": "{", "}": "}", "&": "&", "#": "#", "$": "$"}


def detex(m):
    """LaTeX formula -> the characters Word stores for it (structure dropped)."""
    keep = "\x01"
    m = re.sub(r"\\([%_{}&#$])", lambda x: keep + str("%_{}&#$".index(x.group(1))), m)
    m = re.sub(r"\\(text|mathcal|mathrm|mathbf|mathit|frac|sqrt|bar|hat|left|right|operatorname)(?![a-zA-Z])", "", m)
    m = re.sub(r"\\([a-zA-Z]+)", lambda x: DETEX.get(x.group(1), "\\" + x.group(1)), m)
    m = re.sub(r"\\[,;:! ]", "", m)
    m = re.sub(r"[{}^_\s]", "", m)
    m = re.sub(keep + r"(\d)", lambda x: "%_{}&#$"[int(x.group(1))], m)
    return mathnorm(m)


def mathnorm(s):
    s = unicodedata.normalize("NFKC", s).translate(QUOTES)
    s = s.replace("−", "-").replace("ε", "ϵ").replace("∣", "|").replace("~", "∼").replace("⋯", "…").replace("·", "⋅")
    return re.sub(r"[\s\u200b\u2061]", "", s)


def check_source(blocks, master):
    """Compare docx paragraphs with the paragraphs pandoc reads back from the
    .tex project.  Spaces and hyphens are significant here.  Formulas are
    replaced by a marker on both sides and compared separately."""
    src = (ROOT / master).read_text(encoding="utf8")
    shim = (r"\newcommand{\fmheading}[2][0pt]{\par #2\par}"
            r"\newcommand{\signatureline}[1]{\par #1\par}"
            r"\newcommand{\sigblock}[2][0pt]{\par #2\par}"
            r"\newcommand{\captionof}[2]{\par #2\par}"
            r"\newcommand{\huchapstarskip}{}"
            r"\newcommand{\hulist}[1]{}")
    tmp = ROOT / ("_paritytmp_" + master)

    def flatten(text):
        return re.sub(r"\\input\{([^}]*)\}",
                      lambda m: flatten((ROOT / (m.group(1) + ".tex")).read_text(encoding="utf8")), text)

    def guard(m):
        # pandoc's LaTeX reader silently drops a number that opens a table cell
        # ("& 3.98 &" is read back as an empty cell).  An empty group in front of
        # the digit avoids that; this touches only the temporary copy pandoc reads.
        t = m.group(0)
        # the header row is written twice on purpose (\\endfirsthead + \\endhead): read it once
        t = re.sub(r"\\endfirsthead.*?\\endhead", r"\\endhead", t, flags=re.S)
        # pandoc does not read back the \\multicolumn{n}{<p-column spec>}{%...} cells it writes
        while "\\multicolumn{" in t:
            i = t.index("\\multicolumn{")
            j = balanced(t, i + len("\\multicolumn"))
            k = balanced(t, j)
            e = balanced(t, k)
            t = t[:i] + t[k + 1:e - 1].lstrip("%\n") + t[e:]
        return re.sub(r"(?m)(^|&[ ]?)(?=[+\-]?\d)", r"\1{}", t)
    flat = flatten(src).replace("\\usepackage{hudiss}", shim)
    flat = flat.replace("\\begin{spacing}{1.25}", "").replace("\\end{spacing}", "")
    flat = re.sub(r"\\begin\{(longtable|tabular)\}.*?\\end\{\1\}", guard, flat, flags=re.S)
    tmp.write_text(flat, encoding="utf8")
    try:
        tex, tex_math = ast_blocks(tmp.name)
    finally:
        tmp.unlink()
    doc, doc_math = [], []
    for b in blocks:
        t = b["skeleton"]
        if b["style"] == "TOCHeading":
            continue
        doc_math.extend(b["maths"])
        if b["style"].startswith("Heading"):
            m = HEADNUM.match(t.strip())
            if m:
                t = m.group(2)
        m = re.match(r"(Figure|Table) [0-9A-G]+\.\d+: ", t)
        if m and b["kind"] == "p":
            t = t[m.end():]
        doc.append(soft(t))
    texn = [soft(t) for t in tex]
    cd, ct = collections.Counter(doc), collections.Counter(texn)
    res = {"docx_paragraphs": len(doc), "tex_paragraphs": len(texn),
           "identical": sum((cd & ct).values()),
           "docx_only": [x.replace(MATHMARK, "<math>")[:300] for x in (cd - ct).elements()],
           "tex_only": [x.replace(MATHMARK, "<math>")[:300] for x in (ct - cd).elements()]}
    # document order (figure floats and their captions are compared as a multiset above)
    md, mt = collections.Counter(map(mathnorm, doc_math)), collections.Counter(map(detex, tex_math))
    res["formulas_docx"] = len(doc_math)
    res["formulas_tex"] = len(tex_math)
    res["formulas_identical"] = sum((md & mt).values())
    res["formulas_docx_only"] = list((md - mt).elements())
    res["formulas_tex_only"] = list((mt - md).elements())
    return res


# --------------------------------------------------------------------------- C: numbers
def check_numbers(key, jobname):
    exp = json.loads((BUILD / f"expected_numbers_{key}.json").read_text())
    aux = (BUILD / f"{jobname}.aux").read_text(encoding="utf8", errors="replace")
    got = {}
    for m in re.finditer(r"\\newlabel\{([^}]*)\}\{\{([^{}]*)\}", aux):
        got[m.group(1)] = m.group(2)
    bad = {k: (v, got.get(k)) for k, v in exp["expected"].items() if got.get(k) != v}
    return {"numbers_checked": len(exp["expected"]), "mismatches": bad,
            "cross_refs_left_as_plain_text": exp["unresolved_xrefs"]}


# --------------------------------------------------------------------------- D: key quantities
def check_quantities(blocks, pdf_text):
    d = soft(" \n ".join(b["text"] for b in blocks if b["style"] != "TOCHeading"))
    # the PDF also holds generated lists (captions are repeated there): count in body only
    p = soft(pdf_text)
    rows = []
    for q in KEY_QUANTITIES:
        qs = soft(q)
        rows.append({"string": q, "docx": squash(d).count(squash(qs)), "pdf": squash(p).count(squash(qs))})
    return rows


def main():
    summary = {}
    for key, (docx, job) in VOLUMES.items():
        blocks = docx_blocks(SRC / docx, caption_below_keys(key))
        pdf = BUILD / f"{job}.pdf"
        a, pdf_text = check_pdf(blocks, pdf, caption_below_keys(key))
        pages = pdf_pages(pdf)
        g0, g1 = a["generated_list_pages"]
        body_text = "".join(pages[:g0 - 1] + pages[g1:])
        out = {"A_pdf_text": a,
               "B_source_text": check_source(blocks, f"{job}.tex"),
               "C_numbering": check_numbers(key, job),
               "D_key_quantities": check_quantities(blocks, body_text)}
        (BUILD / f"parity_{key}.json").write_text(json.dumps(out, indent=1, ensure_ascii=False), encoding="utf8")
        summary[key] = out
        b, c = out["B_source_text"], out["C_numbering"]
        print(f"== {key}")
        print(f" A  PDF: {a['paragraphs_matched_in_order']}/{a['paragraphs_to_match']} paragraphs in order, "
              f"{a['table_cells']} table cells, {a['floats']} float items, issues: {len(a['issues'])}, cosmetic: {a['cosmetic']}")
        print(f" B  source: {b['identical']}/{b['docx_paragraphs']} paragraphs identical; docx-only {len(b['docx_only'])}, "
              f"tex-only {len(b['tex_only'])}; formulas {b['formulas_identical']}/{b['formulas_docx']} identical, "
              f"docx-only {len(b['formulas_docx_only'])}, tex-only {len(b['formulas_tex_only'])}")
        print(f" C  numbering: {c['numbers_checked']} checked, {len(c['mismatches'])} mismatches")
        diff = [r for r in out["D_key_quantities"] if r["docx"] != r["pdf"]]
        print(f" D  key quantities: {len(out['D_key_quantities'])} strings, {len(diff)} count differences {diff}")
    return summary


if __name__ == "__main__":
    main()
