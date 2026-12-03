#!/usr/bin/env python3
"""One-time converter: FINAL_clean docx -> LaTeX chapter files.

    python3 tools/build_tex.py

Reads   source/dissertation_{MAIN,APPENDICES}_FINAL_clean.docx
Writes  chapters/*.tex, appendices/*.tex, frontmatter/abbreviations.tex,
        frontmatter/abstract.tex, media/*, build/expected_numbers_{main,app}.json

The hand-written files (main.tex, appendices.tex, hudiss.sty and the
title/committee/acceptance/copyright/dedication/acknowledgments pages in
frontmatter/) are NOT touched by this script.

The text is never rewritten.  The script only changes markup:
  * heading numbers typed in the docx ("2.4.1 Study 1 ...") are stripped and
    LaTeX numbers the headings itself; the expected number is recorded and
    later compared with the .aux file by tools/check_parity.py;
  * the same for "Figure 2.6:" / "Table 2.4:" caption prefixes;
  * cross-references keep their static number from the docx and become
    \\hyperref[label]{number} links when the target exists in the volume;
  * single-cell "Figure" tables holding code become figure floats;
  * images are copied to media/ under stable names.
"""
import json
import pathlib
import re
import shutil
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
# the Word source files: in "source/" inside this repository, or next to it in the review folder
SRC = ROOT / "source" if (ROOT / "source").is_dir() else ROOT.parent / "final_2026-11-23"
BUILD = ROOT / "build"

HEAD_RE = re.compile(r"^\\(section|subsection|subsubsection|paragraph)\{(.*)\}\\label\{([^}]*)\}$")
NUM_RE = re.compile(r"^((?:\d+|[A-G])(?:\.\d+)*) (.*)$", re.S)
XREF_RE = re.compile(r"\\hyperref\[([^\]]+)\]\{\{?([^{}]*)\}\}?")
CAP_RE = re.compile(r"(\\caption|\\captionof\{table\})\{\\textbf\{(Figure|Table) ([0-9A-G]+\.\d+):\} ")
LEVEL = {"section": "chapter", "subsection": "section",
         "subsubsection": "subsection", "paragraph": "subsubsection"}


def balanced(s, i):
    """s[i] == '{'; return index just past the matching '}'."""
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


def slug(s):
    return re.sub(r"[^A-Za-z0-9]+", "-", s).strip("-").lower()


def pandoc(docx, mediadir):
    out = subprocess.run(
        ["pandoc", str(docx), "-f", "docx", "-t", "latex", "--wrap=none",
         f"--extract-media={mediadir}"],
        check=True, capture_output=True, text=True).stdout
    return out


# Total table width in pt, as printed in the submitted PDF (rules of each table measured on its
# pages; widths beyond the text block were capped at 468 pt).  Key = "Table N.M" of the Word file.
# Tables not listed keep the Word file's width (about 0.85 of the line).
TABLE_WIDTH = {
    "Table 2.1": 468, "Table 2.2": 335, "Table 2.3": 468, "Table 2.4": 444.6, "Table 2.5": 406.2,
    "Table 2.6": 422, "Table 2.7": 288.7, "Table 3.1": 468, "Table 3.2": 468, "Table 3.3": 255.3,
    "Table 3.4": 468, "Table 3.5": 253.8, "Table 3.6": 355.5, "Table 3.7": 364.9, "Table 4.1": 468,
    "Table 4.2": 468, "Table 4.3": 468, "Table 4.4": 468, "Table 4.5": 468, "Table 4.6": 468,
    "Table 4.7": 272.6, "Table 5.1": 468,
    "Table G.2": 447.7, "Table G.3": 450.3, "Table G.4": 447.7, "Table G.5": 455, "Figure G.1": 323.4,
}
# Hand-set column proportions (fractions must sum to 1) where a narrow column holds a long token,
# following the submitted PDF where the Word file's proportions squeeze a header.
WIDTH_OVERRIDE = {"Table 4.1": [0.30, 0.20, 0.25, 0.25], "Table 3.3": [0.27, 0.27, 0.21, 0.25]}
# Columns set flush right instead of flush left (0-based indices), as printed in the submitted PDF.
ALIGN_OVERRIDE = {"Table 3.3": [1, 2, 3]}

# Figure widths that differ from the Word file (displayed width of the vector figures in the
# submitted PDF, in pt); figures not listed keep the Word file's width (full line if >= 6.4 in).
FIG_WIDTH = {"figure_2-3": 446, "figure_2-5": 468, "figure_2-8": 327.6, "figure_3-1": 358.2,
             "figure_3-6": 374.4}

# Options of the fancyvrb listing environment: typewriter at the normal size on the document
# line spacing (22.5 pt), no frame, as the code excerpts are printed in the submitted PDF.
VERBATIM = "fontsize=\\normalsize,baselinestretch=1.552"

# Tables whose unbreakable form (tabular + caption) is taller than this stay longtables with the
# caption above the first row (645 pt is the text height).
MAX_UNBREAKABLE = 600

# Figures whose PNG carries stale in-image text (corrected in place by tools/patch_figures.py).
PATCHED = {"figure_2-6", "figure_3-5"}


def set_table_width(block):
    """Give the table the width it has in the submitted PDF (TABLE_WIDTH); the Word file's column
    proportions are kept, normalised (or replaced by WIDTH_OVERRIDE).  Tables not in TABLE_WIDTH
    keep the Word file's width (its fractions of the line)."""
    head_end = block.find("@{}}")
    head, tail = block[:head_end], block[head_end:]
    c = CAP_RE.search(block)
    key = "%s %s" % c.group(2, 3) if c else None
    vals = [float(v) for v in re.findall(r"\\real\{([0-9.]+)\}", head)]
    total = TABLE_WIDTH.get(key, 468 * sum(vals))
    if key in WIDTH_OVERRIDE:
        assert len(vals) == len(WIDTH_OVERRIDE[key])
        vals = WIDTH_OVERRIDE[key]
    vals = [v / sum(vals) for v in vals]
    head = head.replace("(\\linewidth - ", "(%gpt - " % total)
    head = re.sub(r"\\real\{[0-9.]+\}", lambda m: "\\real{%.4f}" % vals.pop(0), head)
    for col in ALIGN_OVERRIDE.get(key, []):
        head = nth_raggedright(head, col)
    return head + tail


def nth_raggedright(head, col):
    """make the col-th (0-based) p-column of the column specification flush right"""
    pat = re.compile(r">\{\\ragged(?:right|left)\\arraybackslash\}p\{")
    hits = list(pat.finditer(head))
    assert col < len(hits), (col, head)
    m = hits[col]
    return head[:m.start()] + ">{\\raggedleft\\arraybackslash}p{" + head[m.end():]


def key_id(block):
    c = CAP_RE.search(block)
    return "%s %s" % c.group(2, 3) if c else "notable%d" % (abs(hash(block)) % 100000)


def split_table(block):
    """(spec, header, body, capline) of a pandoc longtable (caption on top)."""
    spec = block[block.index("]{@{}") + len("]{@{}"):block.index("@{}}")]
    m = re.search(r"\\caption\{", block)
    start = m.start()
    end = balanced(block, start + len("\\caption"))
    k = end
    while block.startswith("\\label{", k):
        k = balanced(block, k + len("\\label"))
    assert block.startswith("\\tabularnewline", k), block[k:k + 40]
    capline = block[start:k + len("\\tabularnewline")]
    rest = block[k + len("\\tabularnewline"):]
    i_fh = rest.index("\\endfirsthead"); i_h = rest.index("\\endhead")
    header = rest[:i_fh]
    i_lf = rest.find("\\endlastfoot", i_h)
    assert i_lf >= 0, block[:300]
    body = rest[i_lf + len("\\endlastfoot"):]
    body = body[:body.rindex("\\end{longtable}")]
    body = re.sub(r"\n& &(?: &)*\\ ?\n$", "\n", body)          # pandoc's closing dummy row
    body = re.sub(r"\\bottomrule\\noalign\{\}\n?$", "", body).rstrip() + "\n"
    return spec, header.rstrip() + "\n", body, capline


def table_parts(block):
    """(spec, header, body, caption) of a pandoc longtable: caption = \\caption{\\textbf{Table N:} …}\\label{…}"""
    spec, header, body, capline = split_table(block)
    return spec, header, body, capline[:capline.rindex("\\tabularnewline")]


def unbreakable(block):
    """Table that fits on one page: a table float holding the tabular with the caption underneath,
    so that table and caption always stay together and never overrun the text block."""
    spec, header, body, caption = table_parts(block)
    return ("\\begin{table}[htbp]\\centering\\hutabfont\n"
            "\\begin{tabular}[]{@{}" + spec + "@{}}\n" + header + body
            + "\\bottomrule\\noalign{}\n\\end{tabular}\\par\\vspace{10pt}\n"
            + caption.rstrip() + "\n\\end{table}\n")


def unbreakable_inner(block):
    """The same table as plain boxes (for measuring its height)."""
    spec, header, body, caption = table_parts(block)
    return ("\\begin{minipage}{\\linewidth}\\hutabfont\\centering\n"
            "\\begin{tabular}[]{@{}" + spec + "@{}}\n" + header + body
            + "\\bottomrule\\noalign{}\n\\end{tabular}\\par\\vspace{10pt}\n"
            + caption.replace("\\caption{", "\\captionof{table}{", 1).rstrip() + "\n\\end{minipage}\n")


def key_id(block):
    c = CAP_RE.search(block)
    return "%s %s" % c.group(2, 3) if c else "notable%d" % (abs(hash(block)) % 100000)


def split_table(block):
    """(spec, header, body, capline) of a pandoc longtable (caption on top)."""
    spec = block[block.index("]{@{}") + len("]{@{}"):block.index("@{}}")]
    m = re.search(r"\\caption\{", block)
    start = m.start()
    end = balanced(block, start + len("\\caption"))
    k = end
    while block.startswith("\\label{", k):
        k = balanced(block, k + len("\\label"))
    assert block.startswith("\\tabularnewline", k), block[k:k + 40]
    capline = block[start:k + len("\\tabularnewline")]
    rest = block[k + len("\\tabularnewline"):]
    i_fh = rest.index("\\endfirsthead"); i_h = rest.index("\\endhead")
    header = rest[:i_fh]
    i_lf = rest.find("\\endlastfoot", i_h)
    assert i_lf >= 0, block[:300]
    body = rest[i_lf + len("\\endlastfoot"):]
    body = body[:body.rindex("\\end{longtable}")]
    body = re.sub(r"\n& &(?: &)*\\ ?\n$", "\n", body)          # pandoc's closing dummy row
    body = re.sub(r"\\bottomrule\\noalign\{\}\n?$", "", body).rstrip() + "\n"
    return spec, header.rstrip() + "\n", body, capline


def caption_on_top(block):
    """Table taller than a page: longtable, caption above the first row (pandoc's layout), so that
    the caption is never left alone on a page."""
    return block


def outer_longtables(text):
    """(start, end) of every outermost longtable environment."""
    depth, start, spans = 0, None, []
    for m in re.finditer(r"\\(begin|end)\{longtable\}", text):
        if m.group(1) == "begin":
            if depth == 0:
                start = m.start()
            depth += 1
        else:
            depth -= 1
            if depth == 0:
                spans.append((start, m.end()))
    return spans


class Volume:
    def __init__(self, key, docx, outdir, prefix):
        self.key, self.docx, self.outdir, self.prefix = key, docx, outdir, prefix
        self.expected = {}          # label -> number LaTeX must generate
        self.unresolved = []        # cross-volume references kept as plain text
        self.media_tmp = BUILD / f"pandoc_media_{key}"

    # ---- cross references -------------------------------------------------
    def collect_xrefs(self, raw):
        self.xref = {}
        for lab, num in XREF_RE.findall(raw):
            if self.xref.setdefault(lab, num) != num:
                sys.exit(f"label {lab} used with two numbers: {self.xref[lab]} / {num}")
        self.by_target = {}         # ('h'|'fig'|'tab', number) -> [labels]
        for lab, num in self.xref.items():
            kind = "fig" if lab.startswith("fig:") else "tab" if lab.startswith("tab:") else "h"
            self.by_target.setdefault((kind, num), []).append(lab)
        self.defined = set()

    def extra_labels(self, kind, num):
        labs = self.by_target.get((kind, num), [])
        self.defined.update(labs)
        for lab in labs:
            self.expected[lab] = num
        return "".join("\\label{%s}" % lab for lab in labs)

    def fix_xrefs(self, text):
        def rep(m):
            lab, num = m.groups()
            if lab in self.defined:
                return "\\hyperref[%s]{%s}" % (lab, num)
            self.unresolved.append((lab, num))
            return num
        return XREF_RE.sub(rep, text)

    # ---- headings ---------------------------------------------------------
    def heading(self, cmd, title, plabel):
        pdf = None
        if title.startswith("\\texorpdfstring{"):
            e = balanced(title, len("\\texorpdfstring"))
            title = title[len("\\texorpdfstring{"):e - 1]
        m = NUM_RE.match(title)
        new = LEVEL[cmd]
        plabel = f"{self.prefix}sec:{plabel}"
        if m:
            num, text = m.groups()
            self.expected[plabel] = num
            arg = text
            if "\\(" in text:
                pdf = text.replace("\\(\\rightarrow\\)", "\u2192")
                arg = "\\texorpdfstring{%s}{%s}" % (text, pdf)
            return "\\%s{%s}\\label{%s}%s" % (new, arg, plabel, self.extra_labels("h", num)), new, text
        # unnumbered heading in the docx -> starred
        out = "\\%s*{%s}\\label{%s}" % (new, title, plabel)
        if new == "chapter":
            out += "\n\\addcontentsline{toc}{chapter}{%s}\\markboth{%s}{%s}" % (title, title, title)
        elif new == "section":
            out += "\n\\addcontentsline{toc}{section}{%s}" % title
        return out, new, title

    # ---- captions / figures / tables ---------------------------------------
    def captions(self, text):
        out, pos = [], 0
        for m in CAP_RE.finditer(text):
            cmd, kind, num = m.groups()
            k = "fig" if kind == "Figure" else "tab"
            end = balanced(text, m.start() + len(cmd))
            auto = f"{self.prefix}{k}:n{num}"
            self.expected[auto] = num
            out.append(text[pos:m.start()])
            out.append(cmd + "{" + text[m.end():end] + "\\label{%s}" % auto + self.extra_labels(k, num))
            pos = end
        out.append(text[pos:])
        return "".join(out)

    def figures(self, text):
        def rep(m):
            w, path = float(m.group(1)), m.group(2)
            tail = text[m.end():m.end() + 400]
            c = CAP_RE.search(tail)
            src = BUILD / path if not pathlib.Path(path).is_absolute() else pathlib.Path(path)
            if c:
                name = "figure_%s%s" % (c.group(3).replace(".", "-"), src.suffix)
            else:
                name = "hu_logo" + src.suffix
            if pathlib.Path(name).stem in PATCHED:
                # in-image text is corrected by tools/patch_figures.py; keep
                # the untouched docx image next to it and do not overwrite
                (ROOT / "media" / "original").mkdir(exist_ok=True)
                shutil.copyfile(src, ROOT / "media" / "original" / name.replace(".png", "_original.png"))
            else:
                shutil.copyfile(src, ROOT / "media" / name)
            stem = pathlib.Path(name).stem
            if stem in FIG_WIDTH:
                width = "%gpt" % FIG_WIDTH[stem]
            else:
                width = "\\linewidth" if w >= 6.4 else "%gin" % w
            return "\\includegraphics[width=%s,height=0.78\\textheight,keepaspectratio]{media/%s}" % (width, name)
        text = re.sub(r"\\includegraphics\[width=([0-9.]+)in,height=[0-9.]+in\]\{([^}]*)\}", rep, text)
        return text.replace("\\begin{figure}\n", "\\begin{figure}[htbp]\n")

    def longtables(self, text):
        out, pos = [], 0
        numbered = self.numbered = getattr(self, "numbered", {})
        for start, end in outer_longtables(text):
            block = text[start:end]
            out.append(text[pos:start])
            pos = end
            c = CAP_RE.search(block)
            if c and c.group(2) == "Figure":
                out.append(self.figure_table(block, c))
            else:
                if "\\caption{" in block:            # tables without a caption keep their layout
                    numbered[key_id(block)] = set_table_width(block)
                    out.append("@@TABLE:%s@@\n" % key_id(block))
                else:
                    out.append(set_table_width(block))
        out.append(text[pos:])
        return "".join(out)

    def measure(self):
        """Keys of the tables whose unbreakable form is taller than a page (one scratch compile)."""
        numbered = getattr(self, "numbered", {})
        if not numbered:
            return set()
        lines = ["\\documentclass[12pt,letterpaper,oneside]{book}", "\\usepackage{hudiss}",
                 "\\begin{document}", "\\newsavebox\\tabbox"]
        for key, block in numbered.items():
            lines.append("\\setbox\\tabbox\\vbox{" + unbreakable_inner(block) + "}")
            lines.append("\\typeout{TABHEIGHT:" + key.replace(" ", "_") + "=\\the\\dimexpr\\ht\\tabbox+\\dp\\tabbox\\relax}")
        lines.append("\\null\\par")                   # one empty page, so that the engine succeeds
        lines.append("\\end{document}")
        name = "measure_" + self.key
        shutil.copyfile(ROOT / "hudiss.sty", BUILD / "hudiss.sty")     # tectonic looks next to the file
        (BUILD / (name + ".tex")).write_text("\n".join(lines) + "\n", encoding="utf8")
        subprocess.run(["tectonic", "-X", "compile", "build/" + name + ".tex", "--outdir", "build", "--keep-logs"],
                       cwd=ROOT, check=True, capture_output=True, text=True)
        log = (BUILD / (name + ".log")).read_text(encoding="utf8", errors="replace")
        heights = {k.replace("_", " ", 1): float(v) for k, v in re.findall(r"TABHEIGHT:(.+?)=([0-9.]+)pt", log)}
        assert len(heights) == len(numbered), (len(heights), len(numbered))
        (BUILD / (name + "_heights.json")).write_text(json.dumps(heights, indent=1), encoding="utf8")
        return {k for k, h in heights.items() if h > MAX_UNBREAKABLE}

    @staticmethod
    def figure_table(block, c):
        """A one-cell docx table that carries a Figure caption -> figure float."""
        cap_end = balanced(block, c.start() + len("\\caption"))
        caption = block[c.start():cap_end].replace("\\protect", "")
        inner = block[block.index("\\endlastfoot") + len("\\endlastfoot"):-len("\\end{longtable}")].strip()
        m = re.fullmatch(r"\\begin\{minipage\}\[t\]\{\\linewidth\}\\(?:centering|raggedright)\n(.*)\n\\end\{minipage\} \\\\", inner, re.S)
        if not m:
            sys.exit("unexpected figure-table layout:\n" + block[:300])
        inner = m.group(1)
        v = re.fullmatch(r"\\begin\{verbatim\}\n(.*?)\\end\{verbatim\}", inner, re.S)
        if v:                                   # code / data excerpt
            body = ("\\begin{Verbatim}[%s]\n" % VERBATIM
                    + v.group(1) + "\\end{Verbatim}")
        else:                                   # a small table shown as a figure
            t = re.fullmatch(r"\{\\def\\LTcaptype\{none\} % do not increment counter\n(\\begin\{longtable\}.*\\end\{longtable\})\n\}", inner, re.S)
            if not t:
                sys.exit("unexpected figure-table layout:\n" + block[:300])
            tab = set_table_width(t.group(1))
            tab = tab.replace("\\begin{longtable}[]{", "\\begin{tabular}{", 1)
            tab = tab.replace("\\endhead\n\\bottomrule\\noalign{}\n\\endlastfoot\n", "")
            tab = tab.replace("\\end{longtable}", "\\bottomrule\n\\end{tabular}")
            assert "\\end" + "head" not in tab and "longtable" not in tab, tab
            body = "\\centering\\small\n" + tab
        return "\\begin{figure}[htbp]\n" + body + "\n" + caption + "\n\\end{figure}"

    # ---- urls ---------------------------------------------------------------
    @staticmethod
    def urls(text):
        def rep(m):
            url, shown = m.groups()
            raw = shown.replace("\\_", "_")
            if re.search(r"[\\%#{}~^&$]", raw) or not re.match(r"(?i)https?://", raw):
                return m.group(0)
            return "\\href{%s}{\\nolinkurl{%s}}" % (url, raw)
        text = re.sub(r"\\texttt\{(https?://[^{}]*)\}",
                      lambda m: "{\\ttfamily\\nolinkurl{%s}}" % m.group(1).replace("\\_", "_"), text)
        return re.sub(r"\\href\{([^}]*)\}\{\{?([^{}]*)\}\}?", rep, text)

    # ---- main -----------------------------------------------------------------
    def run(self):
        raw = pandoc(self.docx, self.media_tmp.relative_to(BUILD))
        (BUILD / f"pandoc_raw_{self.key}.tex").write_text(raw, encoding="utf8")
        self.collect_xrefs(raw)
        front, body = raw.split("\\section{Contents}\\label{contents}", 1)
        body = body[body.index("\\section{List of Abbreviations}"):]

        # pass 1: headings (defines heading labels), split into files
        files, cur, titles = [], None, []
        for line in body.split("\n"):
            m = HEAD_RE.match(line)
            if m:
                new_line, level, title = self.heading(*m.groups())
                if level == "chapter":
                    cur = {"title": title, "num": NUM_RE.match(m.group(2)), "lines": []}
                    files.append(cur)
                line = new_line
            cur["lines"].append(line)
        written = []
        texts = [self.longtables("\n".join(f["lines"]).strip() + "\n") for f in files]
        tall = self.measure()                # tables taller than a page keep the longtable layout
        for f, text in zip(files, texts):
            for key, block in self.numbered.items():
                text = text.replace("@@TABLE:%s@@\n" % key, caption_on_top(block) if key in tall else unbreakable(block))
            text = self.figures(text)       # needs the "Figure N:" prefix
            text = self.captions(text)
            f["text"] = text
        for f in files:                       # pass 2: xrefs need every label
            text = self.urls(self.fix_xrefs(f["text"]))
            title = f["title"]
            if title == "List of Abbreviations":
                self.write_abbrev(text)
                continue
            if title == "References":
                head, _, refs = text.partition("\n\n")
                text = head + "\n\n\\begin{hangrefs}\n" + refs.strip() + "\n\\end{hangrefs}\n"
                name = "references.tex"
            else:
                num = f["num"].group(1)
                tag = ("ch%s" % num) if num.isdigit() else ("app%s" % num)
                name = "%s_%s.tex" % (tag, slug(title)[:40].strip("-"))
            path = self.outdir / name
            path.write_text(text, encoding="utf8")
            written.append(str(path.relative_to(ROOT)))
        if "\\includegraphics" in front:
            self.figures(front)               # copies the title-page logo
        (BUILD / f"expected_numbers_{self.key}.json").write_text(
            json.dumps({"expected": self.expected, "unresolved_xrefs": self.unresolved},
                       indent=1, ensure_ascii=False), encoding="utf8")
        return written

    def write_abbrev(self, text):
        head, _, rest = text.partition("\n\n")
        table_end = rest.index("\\end{longtable}\n}") + len("\\end{longtable}\n}")
        table, after = rest[:table_end], rest[table_end:].strip()
        vals = [float(v) for v in re.findall(r"\\real\{([0-9.]+)\}", table)]
        tot = sum(vals)
        table = re.sub(r"\((?:\\linewidth|[0-9.]+pt) - ", "(435pt - ", table)
        table = re.sub(r"\\real\{([0-9.]+)\}", lambda m: "\\real{%.4f}" % (float(m.group(1)) / tot), table)
        sub = "frontmatter" if self.key == "main" else "appendices"
        (ROOT / sub / "abbreviations.tex").write_text(
            "\\huchapstarskip\n\\chapter*{List of Abbreviations}\n\\addcontentsline{toc}{chapter}{List of Abbreviations}"
            "\\markboth{List of Abbreviations}{List of Abbreviations}\n\n"
            + table.replace("{\\def\\LTcaptype{none}", "{\\renewcommand{\\hutabfont}{\\normalsize}\\def\\LTcaptype{none}", 1)
            + "\n", encoding="utf8")
        if self.key == "main":
            first, _, paras = after.partition("\n\n")
            assert first == "ABSTRACT", first
            (ROOT / "frontmatter" / "abstract.tex").write_text(
                "\\clearpage\n\\fmheading[-1.7pt]{ABSTRACT}\\vspace{28.8pt}\n\n" + paras + "\n", encoding="utf8")
        else:
            assert after == "APPENDICES", after


def main():
    BUILD.mkdir(exist_ok=True)
    import os
    os.chdir(BUILD)
    vols = [
        Volume("main", SRC / "dissertation_MAIN_FINAL_clean.docx", ROOT / "chapters", ""),
        Volume("app", SRC / "dissertation_APPENDICES_FINAL_clean.docx", ROOT / "appendices", ""),
    ]
    for v in vols:
        files = v.run()
        print(v.key, "->", len(files), "files;", len(v.expected), "numbered labels;",
              len(v.unresolved), "cross-volume refs kept as plain text")
        for f in files:
            print("   ", f)


if __name__ == "__main__":
    main()
