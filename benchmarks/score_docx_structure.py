"""Score DOCX converters on Word files people made, against what each file's own XML says.

The DOCX edition of opendataloader-bench (`build_odl_docx.py`) is typeset from Markdown, and sound
converters all score about 0.99 on it. The files here are the .docx files of Apache POI's test data
(Apache-2.0): bug reports, forms and samples other people wrote in Word. Its fuzzer files are left
out, and so are packages that say two things (a part stored twice, a document with several bodies):
there is no right answer to compare with.

The reference is read from the package with the standard library and shares no code with any tool:

- **text** -- the words of the body as Word shows it: insertions in, deletions and hidden text out
  (ECMA-376 Part 1, 17.13.5 and 17.3.2.41). Score: the share of those words the
  output holds. Words the output has beyond them are not counted against it, since the reference reads
  neither text boxes, charts nor notes, which a tool may well write. What must not be there is counted
  apart: the documents whose deleted or hidden words come out.
- **tables** -- every table with at least two rows and two columns, nested ones as tables of their own.
  Each output table is paired with the reference table it shares most cells with. Score: the share of
  non-empty cells whose text stands at their row and column (a merged cell: at its first position).
  An empty row a tool puts over a table, where Markdown wants a header, is taken off first.
- **headings** -- paragraphs whose style, or a style it is based on, is `heading 1`-`6` or has an outline
  level. Score: F1 over the headings' text, without the number Word puts before it, which only some tools
  write. A `Title` or `Subtitle` is counted neither way: it is no part of Word's outline.

A tool that fails on a file scores zero there. Differences are paired by document, with a 95%
bootstrap interval; one that holds 0 says nothing about order.

Usage:
    python benchmarks/score_docx_structure.py convert <docx-dir> <out-dir> <tool>
        writes <out-dir>/<tool>/*.md; tools: undoc, markitdown, pandoc
    python benchmarks/score_docx_structure.py score <docx-dir> <out-dir> <tool>...
        prints the scores, the first tool compared with each other one, and writes <out-dir>/scores.json

Dependencies: none to score; the tool itself to convert (undoc, markitdown[docx], pypandoc_binary).
"""

from __future__ import annotations

import argparse
import datetime
import html
import json
import os
import random
import re
import sys
import zipfile
from collections import Counter
from html.parser import HTMLParser
from importlib.metadata import version
from pathlib import Path
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
OFF = {"0", "false", "off"}
METRICS = ("text", "tables", "headings")


# --- reference -------------------------------------------------------------------------------

def val(el, name="val"):
    return None if el is None else el.get(W + name)


def styles(package: zipfile.ZipFile) -> tuple[set[str], set[str], set[str]]:
    """The paragraph styles that are headings, the styles that hide their text, and the title styles."""
    if "word/styles.xml" not in package.namelist():
        return set(), set(), set()
    raw = {}
    for s in ET.fromstring(package.read("word/styles.xml")).iter(W + "style"):
        level = val(s.find(f"{W}pPr/{W}outlineLvl"))
        hide = s.find(f"{W}rPr/{W}vanish")
        raw[s.get(W + "styleId")] = (
            (val(s.find(W + "name")) or "").lower(), level, None if hide is None else val(hide) not in OFF,
            val(s.find(W + "basedOn")))

    def inherited(sid, pick):
        seen = set()
        while sid in raw and sid not in seen:
            seen.add(sid)
            found = pick(raw[sid])
            if found is not None:
                return found
            sid = raw[sid][3]
        return None

    def heading(s):
        if re.fullmatch(r"heading [1-6]", s[0]):
            return True
        return None if s[1] is None else s[1] in set("012345")
    return ({k for k in raw if inherited(k, heading)}, {k for k in raw if inherited(k, lambda s: s[2])},
            {k for k in raw if raw[k][0] in ("title", "subtitle")})


class Reference:
    """The words, tables and headings of a document's body."""

    def __init__(self, path: Path):
        with zipfile.ZipFile(path) as package:
            self.heading_styles, self.hiding, self.title_styles = styles(package)
            names = package.namelist()
            bodies = ET.fromstring(package.read("word/document.xml")).findall(W + "body")
        if len(set(names)) != len(names) or len(bodies) != 1:
            raise KeyError("not one document")
        body = bodies[0]
        self.unseen: list[str] = [d.text or "" for d in body.iter(W + "delText")]
        self.tables: list[list[list[tuple[int, str]]]] = []
        self.headings: list[str] = []
        self.titles: list[str] = []
        self.text = self.block(body)

    def run(self, r) -> str:
        pr = r.find(W + "rPr")
        hide = None if pr is None else pr.find(W + "vanish")
        style = None if pr is None else val(pr.find(W + "rStyle"))
        if (val(hide) not in OFF) if hide is not None else style in self.hiding:
            self.unseen += [t.text or "" for t in r.iter(W + "t")]
            return ""
        out = []
        for c in r:
            if c.tag == W + "t":
                out.append(c.text or "")
            elif c.tag in (W + "tab", W + "br", W + "cr"):
                out.append(" ")
            elif c.tag == W + "noBreakHyphen":
                out.append("-")
        return "".join(out)

    def inline(self, el) -> str:
        """Runs, through links, fields, content controls and insertions; not deletions or drawings."""
        out = []
        for c in el:
            if c.tag == W + "r":
                out.append(self.run(c))
            elif c.tag in {W + t for t in ("hyperlink", "ins", "moveTo", "fldSimple", "smartTag", "sdt", "sdtContent",
                                           "customXml", "dir", "bdo")}:
                out.append(self.inline(c))
        return "".join(out)

    def block(self, el, headings=True) -> str:
        out = []
        for c in el:
            if c.tag == W + "p":
                text = self.inline(c)
                pr = c.find(W + "pPr")
                style = None if pr is None else val(pr.find(W + "pStyle"))
                level = None if pr is None else val(pr.find(W + "outlineLvl"))
                is_heading = level in set("012345") if level is not None else style in self.heading_styles
                if headings and is_heading and words(text):
                    self.headings.append(text)
                elif style in self.title_styles:
                    self.titles.append(text)
                out.append(text)
            elif c.tag == W + "tbl":
                out.append(self.table(c))
            elif c.tag in {W + t for t in ("sdt", "sdtContent", "customXml", "ins", "moveTo")}:
                out.append(self.block(c, headings))
        return "\n".join(out)

    def table(self, tbl) -> str:
        grid, out = [], []
        at = len(self.tables)
        self.tables.append(grid)
        for tr in tbl.iter(W + "tr"):
            if not any(tr is x for x in own_rows(tbl)):
                continue
            row, col = [], 0
            before = val(tr.find(f"{W}trPr/{W}gridBefore"))
            col += int(before or 0)
            for tc in own(tr, "tc"):
                pr = tc.find(W + "tcPr")
                span = int(val(pr.find(W + "gridSpan")) or 1) if pr is not None and pr.find(W + "gridSpan") is not None else 1
                merge = None if pr is None else pr.find(W + "vMerge")
                text = self.block(tc, headings=False)
                if merge is None or val(merge) == "restart":
                    own_text = "\n".join(self.inline(p) for p in own(tc, "p"))
                    row.append((col, own_text))
                out.append(text)
                col += span
            grid.append(row)
        self.tables[at] = grid
        return "\n".join(out)


def own(el, tag):
    """Children named `tag`, through content controls and insertions."""
    for c in el:
        if c.tag == W + tag:
            yield c
        elif c.tag in {W + t for t in ("sdt", "sdtContent", "customXml", "ins")}:
            yield from own(c, tag)


def own_rows(tbl):
    return list(own(tbl, "tr"))


# --- output ----------------------------------------------------------------------------------

def plain(md: str) -> str:
    """Markdown and HTML markup out, the words left."""
    md = re.sub(r"<!--.*?-->", " ", md, flags=re.S)
    md = re.sub(r"!\[([^\]]*)\]\([^)]*\)", " ", md)
    md = re.sub(r"\[\^[^\]]+\]:?", "", md)
    md = re.sub(r"\[([^\]]*)\]\((?:[^()\s]|\([^)]*\))*(?:\s+\"[^\"]*\")?\)", r"\1", md)
    md = re.sub(r"<(https?:[^>]+)>", r"\1", md)
    md = re.sub(r"<img[^>]*>", " ", md)
    md = re.sub(r"</?(?:span|b|i|u|em|strong|sup|sub|s|del|a|mark)\b[^>]*>", "", md)
    md = re.sub(r"</?[A-Za-z][^<>]*>", " ", md)
    md = html.unescape(md)
    return re.sub(r"\\(\W)", r"\1", md)


def words(text: str) -> list[str]:
    return re.findall(r"\w+", re.sub("[*_`~\u00ad]", "", text).lower())


def key(text: str) -> str:
    return "".join(words(plain(text)))


class HtmlTables(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.done, self.stack = [], []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table":
            self.stack.append({"rows": [], "taken": set(), "cell": None})
        elif self.stack:
            t = self.stack[-1]
            if tag == "tr":
                t["rows"].append([])
            elif tag in ("td", "th") and t["rows"]:
                r, c = len(t["rows"]) - 1, 0
                while (r, c) in t["taken"]:
                    c += 1
                for i in range(int(a.get("rowspan") or 1)):
                    for j in range(int(a.get("colspan") or 1)):
                        t["taken"].add((r + i, c + j))
                t["cell"] = [c, ""]
                t["rows"][-1].append(t["cell"])
            elif t["cell"] is not None and tag in ("p", "br", "li", "div"):
                t["cell"][1] += " "

    def handle_endtag(self, tag):
        if tag == "table" and self.stack:
            self.done.append([[(c, s) for c, s in r] for r in self.stack.pop()["rows"]])

    def handle_data(self, text):
        if self.stack and self.stack[-1]["cell"] is not None:
            self.stack[-1]["cell"][1] += text


def pipe_tables(md: str):
    block = []
    for line in md.split("\n") + [""]:
        if line.lstrip().startswith("|"):
            block.append(line.strip())
            continue
        if len(block) >= 2:
            rows = [re.split(r"(?<!\\)\|", re.sub(r"^\||(?<!\\)\|$", "", b)) for b in block]
            yield [list(enumerate(r)) for i, r in enumerate(rows) if i != 1 or not all(
                re.fullmatch(r"\s*:?-+:?\s*", c) for c in r)]
        block = []


def output_tables(md: str):
    parser = HtmlTables()
    parser.feed(md)
    found = []
    for t in list(pipe_tables(md)) + parser.done:
        while t and not any(key(text) for _, text in t[0]):
            t = t[1:]
        if t:
            found.append(t)
    return found


def heading_key(text: str) -> str:
    return key(re.sub(r"^[\s*_\\]*(?:\d+\\?[.)])*\d*\s+(?=\S)", "", text))


def headings(ref: "Reference", md: str) -> float:
    titles = {key(t) for t in ref.titles}
    want = Counter(heading_key(h) for h in ref.headings)
    return f1(want, Counter(k for h in heads(md) if (k := heading_key(h)) and k not in titles - set(want)))


def heads(md: str) -> list[str]:
    found = re.findall(r"^#{1,6}\s+(.+?)\s*#*$", md, flags=re.M)
    return found + re.findall(r"<h[1-6][^>]*>(.*?)</h[1-6]>", md, flags=re.S)


# --- scoring ---------------------------------------------------------------------------------

def f1(want: Counter, got: Counter) -> float:
    if not want and not got:
        return 1.0
    both = sum((want & got).values())
    return 2 * both / (sum(want.values()) + sum(got.values()))


def recall(want: Counter, got: Counter) -> float:
    return sum((want & got).values()) / sum(want.values())


def leaked(ref: "Reference", got: Counter) -> bool:
    """Whether a word that stands only in deleted or hidden text comes out."""
    return any(got[w] for w in set(words(" ".join(ref.unseen))) - set(words(ref.text)))


def cells(table) -> dict[tuple[int, int], str]:
    return {(r, c): k for r, row in enumerate(table) for c, text in row if (k := key(text))}


def tables(want, got) -> tuple[int, int]:
    """Non-empty reference cells, and how many of them the paired output tables hold in place."""
    want = [c for t in want if len(t) >= 2 and max((len(r) for r in t), default=0) >= 2 and (c := cells(t))]
    got = [cells(t) for t in got]
    pairs = sorted(((sum(g.get(at) == k for at, k in w.items()), i, j)
                    for i, w in enumerate(want) for j, g in enumerate(got)), reverse=True)
    right, used_w, used_g = 0, set(), set()
    for n, i, j in pairs:
        if n and i not in used_w and j not in used_g:
            right += n
            used_w.add(i)
            used_g.add(j)
    return sum(map(len, want)), right


def interval(diffs: list[float]) -> tuple[float, float, float]:
    rng = random.Random(0)
    n = len(diffs)
    means = sorted(sum(rng.choices(diffs, k=n)) / n for _ in range(4000))
    return sum(diffs) / n, means[100], means[3899]


def corpus(folder: Path) -> dict[Path, Reference]:
    """The documents and what their XML says; one that is not a readable package is not a document."""
    found = {}
    for path in sorted(folder.glob("*.docx")):
        if path.name.startswith(("clusterfuzz", "crash-")):
            continue
        try:
            ref = Reference(path)
        except (zipfile.BadZipFile, KeyError, ET.ParseError, RuntimeError, OSError):
            continue
        if words(ref.text):
            found[path] = ref
    if not found:
        raise SystemExit(f"no Word documents in {folder}")
    return found


# --- commands --------------------------------------------------------------------------------

def converter(tool: str):
    if tool == "undoc":
        import undoc
        return version("undoc"), lambda p: undoc.parse_file(str(p)).to_markdown()
    if tool == "pandoc":
        import pypandoc
        return str(pypandoc.get_pandoc_version()), lambda p: pypandoc.convert_file(
            str(p), "gfm", format="docx", extra_args=["--wrap=none"])
    from markitdown import MarkItDown
    md = MarkItDown()
    return version("markitdown"), lambda p: md.convert(str(p)).text_content


def convert(folder: Path, out: Path, tool: str) -> None:
    ver, to_markdown = converter(tool)
    out = out / tool
    out.mkdir(parents=True, exist_ok=True)
    failed = {}
    for path in corpus(folder):
        try:
            text = to_markdown(path)
        except Exception as e:  # any failure is a score of zero, not an end to the run
            failed[path.name] = f"{type(e).__name__}: {e}"[:200]
            text = ""
        (out / f"{path.stem}.md").write_text(text.replace("\r\n", "\n"), encoding="utf-8", newline="\n")
    meta = {"tool": tool, "version": ver, "failed": failed, "date": datetime.date.today().isoformat(),
            "native": "build" if tool == "undoc" and os.environ.get("UNDOC_LIB_PATH") else "wheel"}
    (out / "meta.json").write_text(json.dumps(meta, indent=1), encoding="utf-8")


def score_document(ref: Reference, md: str) -> dict:
    want, right = tables(ref.tables, output_tables(md))
    got = Counter(words(plain(md)))
    return {"text": recall(Counter(words(ref.text)), got),
            "leaked": leaked(ref, got) if words(" ".join(ref.unseen)) else None,
            "tables": right / want if want else None,
            "headings": headings(ref, md) if ref.headings else None}


def summarize(rows: dict[str, dict[str, dict]]) -> dict:
    """Per metric: the documents it applies to, each tool's mean, and the first tool's lead over each other."""
    first, *others = rows
    out = {}
    for metric in METRICS:
        names = [n for n, r in rows[first].items() if r[metric] is not None]
        out[metric] = {
            "documents": len(names),
            "mean": {t: sum(rows[t][n][metric] for n in names) / len(names) for t in rows},
            "lead": {t: interval([rows[first][n][metric] - rows[t][n][metric] for n in names]) for t in others}}
    out["leaked"] = {t: [n for n, r in rows[t].items() if r["leaked"]] for t in rows}
    out["unseen_documents"] = sum(r["leaked"] is not None for r in rows[first].values())
    return out


def score(folder: Path, out: Path, tools: list[str]) -> None:
    docs = corpus(folder)
    metas = {t: json.loads((out / t / "meta.json").read_text(encoding="utf-8")) for t in tools}
    rows = {t: {p.name: score_document(ref, (out / t / f"{p.stem}.md").read_text(encoding="utf-8"))
                for p, ref in docs.items()} for t in tools}
    summary = summarize(rows)
    (out / "scores.json").write_text(json.dumps(
        {"documents": len(docs), "tools": metas, "summary": summary, "scores": rows}, indent=1), encoding="utf-8")
    print(f"{len(docs)} documents")
    for metric in METRICS:
        s = summary[metric]
        print(f"\n{metric} ({s['documents']} documents)")
        for t in tools:
            line = f"  {t:<11}{metas[t]['version']:<10}{s['mean'][t]:.3f}"
            if t in s["lead"]:
                line += "   {} - {}: {:+.3f} ({:+.3f} to {:+.3f})".format(tools[0], t, *s["lead"][t])
            print(line)
    print()
    for t in tools:
        seen = summary["leaked"][t]
        print(f"{t}: deleted or hidden words in {len(seen)} of {summary['unseen_documents']} documents that hold any",
              *seen)
        if metas[t]["failed"]:
            print(f"{t} failed on {len(metas[t]['failed'])}: {', '.join(metas[t]['failed'])}")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = ap.add_subparsers(dest="command", required=True)
    for name, nargs in (("convert", None), ("score", "+")):
        p = sub.add_parser(name)
        p.add_argument("folder", type=Path)
        p.add_argument("out", type=Path)
        p.add_argument("tool", nargs=nargs, metavar="tool")
    args = ap.parse_args()
    (convert if args.command == "convert" else score)(args.folder, args.out, args.tool)
    return 0


if __name__ == "__main__":
    sys.exit(main())
