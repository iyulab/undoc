"""Score converters of Excel workbooks and PowerPoint decks against what each file's own XML says.

The files are the .xlsx and .pptx files of Apache POI's test data (Apache-2.0): bug reports, forms and
samples other people made in Office. Its fuzzer files and attacks (`poc-`) are left out, and so is a file that is not a
readable package. Any other folder of workbooks or decks can be given.

The reference is read from the package with the standard library and shares no code with any tool:

Workbooks, their visible sheets in order
- **text cells** -- cells of text. Score: the share that stands in its row and column.
- **number cells** -- cells of numbers, as stored. Score: the share whose row and column holds the
  number, whole or rounded as its format shows it (`12%` for 0.12, `1,234.5` for 1234.48).
- **date cells** -- numbers a format shows as a date with a day, month and year in it. Score: the share
  whose row and column holds that date in any notation, and not the number Excel keeps for it. A time of
  day, or a date without its year or day, is not asked for: what is shown is less than what is kept.
  Nor is a number shown in thousands, a logical value or an error.

  Tools differ in the empty rows and columns they write, so those are taken out on both sides, and the
  place of a table within its sheet is read off the cells it shares with the sheet.

Decks, their visible slides in order
- **text** -- the words of the shapes, groups and tables of a slide. Score: the share the output holds.
  Slide numbers, dates, footers, notes, charts and diagrams are not asked for, nor counted against.
- **tables** -- as in `score_docx_structure.py`: the share of cells in their row and column. Empty rows and
  columns are taken out on both sides, and the number or bullet a list item in a cell may be written with.
- **titles** -- the text of each slide's title placeholder. Score: the share that is a heading, or headings
  under one another, and stands before the other text of its slide.

A tool that fails on a file, or takes more than a minute, scores zero there. Scores are means over documents, differences are paired
by document with a 95% bootstrap interval; one that holds 0 says nothing about order.

Usage:
    python benchmarks/score_sheets_slides.py convert <dir> <out-dir> <tool>
        writes <out-dir>/<tool>/*.md; tools: undoc, markitdown, pandoc
    python benchmarks/score_sheets_slides.py score <dir> <out-dir> <tool>...
        prints the scores, the first tool compared with each other one, and writes <out-dir>/scores.json

Dependencies: none to score; the tool itself to convert (undoc, markitdown[xlsx,pptx], pypandoc_binary).
"""

from __future__ import annotations

import argparse
import datetime
import json
import multiprocessing
import os
import posixpath
import queue
import re
import sys
import zipfile
from collections import Counter
from importlib.metadata import version
from pathlib import Path
from xml.etree import ElementTree as ET

from score_docx_structure import interval, key, output_tables, plain, recall, tables, words

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
METRICS = {"xlsx": ("text cells", "number cells", "date cells"), "pptx": ("text", "tables", "titles")}
SUFFIXES = {".xlsx": "xlsx", ".xlsm": "xlsx", ".pptx": "pptx", ".pptm": "pptx", ".ppsx": "pptx"}
ON = {"1", "true"}
# Number formats a file names by number alone that show a whole date (ECMA-376 Part 1, 18.8.30).
DATE_FORMATS = {14, 15, 22}
# Those that show a part of one, or a time.
TIME_FORMATS = {*range(16, 22), *range(45, 48)}
# The time a tool has for a file.
SECONDS = 60


def targets(package: zipfile.ZipFile, part: str) -> dict[str, str]:
    """The parts `part` refers to, by relationship id."""
    folder, name = posixpath.split(part)
    rels = f"{folder}/_rels/{name}.rels"
    if rels not in package.namelist():
        return {}
    return {r.get("Id"): posixpath.normpath(posixpath.join(folder, r.get("Target"))).lstrip("/")
            if not r.get("Target").startswith("/") else r.get("Target").lstrip("/")
            for r in ET.fromstring(package.read(rels)) if r.get("TargetMode") != "External"}


def main_part(package: zipfile.ZipFile) -> str:
    for r in ET.fromstring(package.read("_rels/.rels")):
        if r.get("Type").endswith("/officeDocument"):
            return r.get("Target").lstrip("/")
    raise KeyError("no main part")


# --- workbooks -------------------------------------------------------------------------------

class Workbook:
    """Each visible sheet as {(row, column): (kind, value)}, its empty rows and columns taken out."""

    def __init__(self, package: zipfile.ZipFile):
        main = main_part(package)
        book = ET.fromstring(package.read(main))
        parts = targets(package, main)
        names = {n.lower(): n for n in package.namelist()}
        folder = posixpath.dirname(main)
        # A name that differs in case only is the same part (ECMA-376 Part 2, 6.2.2.3).
        read = lambda name: ET.fromstring(package.read(names[name.lower()]))
        shared = []
        if f"{folder}/sharedstrings.xml".lower() in names:
            shared = [self.text(si) for si in read(f"{folder}/sharedstrings.xml").iter(S + "si")]
        dated = self.dated(read(f"{folder}/styles.xml")) if f"{folder}/styles.xml" in names else []
        pr = book.find(S + "workbookPr")
        self.from_1904 = pr is not None and pr.get("date1904") in ON
        self.sheets = []
        for sheet in book.iter(S + "sheet"):
            part = parts.get(sheet.get(R + "id"))
            if sheet.get("state", "visible") == "visible" and part and part.lower() in names:
                root = read(part)
                if root.tag == S + "worksheet":
                    self.sheets.append(packed(self.cells(root, shared, dated)))
        if all(kind == "other" for sheet in self.sheets for kind, _, _ in sheet.values()):
            raise KeyError("no cells")

    @staticmethod
    def text(el) -> str:
        """The text of a string, without the phonetic guide some have beside it."""
        runs = [t for c in el if c.tag in (S + "t", S + "r") for t in ([c] if c.tag == S + "t" else c.iter(S + "t"))]
        # A character XML cannot hold is written by its code (ECMA-376 Part 1, 22.9.2.19).
        return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m[1], 16)), "".join(t.text or "" for t in runs))

    @staticmethod
    def dated(styles) -> list[str]:
        """What each cell format shows a number as: a whole date, a part of one or a time, or a number."""
        codes = {int(f.get("numFmtId")): f.get("formatCode") or "" for f in styles.iter(S + "numFmt")}

        def shown_as(number: int) -> str:
            if number not in codes:
                return "date" if number in DATE_FORMATS else "time" if number in TIME_FORMATS else "number"
            code = re.sub(r'"[^"]*"|\\.|\[(?!h+\]|m+\]|s+\])[^\]]*\]|_.|\*.', "", codes[number]).lower()
            first = code.split(";")[0]
            if all(c in first for c in "ymd"):
                return "date"
            if any(c in code.replace("general", "") for c in "ymdhs"):
                return "time"
            # A comma after the last digit shows thousands for ones.
            return "other" if re.search(r"[0#?],+\.?[^0#?,.]*(;|$)", code) else "number"
        xfs = styles.find(S + "cellXfs")
        return [] if xfs is None else [shown_as(int(x.get("numFmtId") or 0)) for x in xfs]

    def cells(self, root, shared, dated) -> dict:
        found = {}
        hidden_columns = set()
        for c in root.iter(S + "col"):
            if c.get("hidden") in ON:
                hidden_columns.update(range(int(c.get("min")) - 1, min(int(c.get("max")), 16384)))
        row_at = -1
        for row in root.iter(S + "row"):
            row_at = int(row.get("r")) - 1 if row.get("r") else row_at + 1
            col_at = -1
            for c in row.iter(S + "c"):
                at = re.match(r"([A-Z]+)", c.get("r") or "")
                col_at = column(at[1]) if at else col_at + 1
                kind, v = c.get("t", "n"), c.find(S + "v")
                value = v.text if v is not None else None
                if kind == "inlineStr" and c.find(S + "is") is not None:
                    cell = ("text", self.text(c.find(S + "is")))
                elif kind == "s" and value and int(value) < len(shared):
                    cell = ("text", shared[int(value)])
                elif kind == "str" and value:
                    cell = ("text", value)
                elif kind == "n" and value:
                    style = int(c.get("s") or 0)
                    number = float(value)
                    kind = dated[style] if style < len(dated) else "number"
                    if kind == "date" and number < 61:
                        kind = "time"
                    cell = (kind, self.date(number) if kind == "date" else number)
                elif value:
                    # A logical value or an error: not asked for, and a cell of its row and column.
                    cell = ("other", value)
                else:
                    continue
                if cell[0] != "text" or cell[1].strip():
                    # What Excel does not show is asked of no tool, and keeps its place: the tools write it.
                    shown = row.get("hidden") not in ON and col_at not in hidden_columns
                    found[row_at, col_at] = (*cell, shown)
        return found

    def date(self, number: float) -> datetime.date:
        start = datetime.date(1904, 1, 1) if self.from_1904 else datetime.date(1899, 12, 30)
        try:
            return start + datetime.timedelta(days=int(number))
        except OverflowError:
            raise KeyError("a date past the calendar") from None


def column(letters: str) -> int:
    n = 0
    for c in letters:
        n = n * 26 + ord(c) - 64
    return n - 1


def packed(cells: dict) -> dict:
    """`cells` without the rows and columns that hold nothing."""
    rows = {r: i for i, r in enumerate(sorted({r for r, _ in cells}))}
    cols = {c: i for i, c in enumerate(sorted({c for _, c in cells}))}
    return {(rows[r], cols[c]): v for (r, c), v in cells.items()}


# A currency may be named by its code (`12,345.00 USD`).
NUMBER = re.compile(r"(?:[A-Z]{3}\s*)?[-+(]?[^\w.()-]{0,2}(\d[\d,]*(?:\.\d*)?|\.\d+)(?:[eE]([-+]?\d+))?\s*(%?)\)?[^\w%]{0,2}(?:[A-Z]{3})?")


def number_in(text: str) -> tuple[float, float] | None:
    """The number `text` is, and half of its last digit."""
    m = NUMBER.fullmatch(text.strip())
    if not m:
        return None
    digits = m[1].replace(",", "")
    scale = 10.0 ** int(m[2] or 0) / (100 if m[3] else 1)
    places = len(digits.partition(".")[2])
    value = float(digits) * scale
    return (-value if re.match(r"\s*[-(]", text) else value), 0.5 * 10.0 ** -places * scale


def is_number(text: str, number: float) -> bool:
    found = number_in(text)
    if found is None:
        return False
    value, half = found
    return abs(value - number) <= half * 1.0001 + abs(number) * 1e-9


MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()


def is_date(text: str, date: datetime.date) -> bool:
    """Whether `text` holds the day, the month -- by number or name -- and the year of `date`."""
    numbers = Counter(int(n) for n in re.findall(r"\d+", text))
    named = MONTHS[date.month - 1] in text.lower()
    for year in (date.year, date.year % 100):
        need = Counter([date.day, year] + ([] if named else [date.month]))
        if not need - numbers and len(re.findall(r"\d+", text)) >= len(list(need.elements())):
            return True
    return False


def mark(text: str) -> str:
    """The words of a cell, or its signs where it has no word (`-`, `(㎞)`)."""
    return key(text) or re.sub(r"\s", "", plain(text))


def holds(text: str, cell: tuple) -> bool:
    kind, value, _ = cell
    if kind in ("text", "time", "other"):
        return kind == "text" and mark(text) == mark(value)
    if kind == "date":
        return is_date(text, value)
    # Accounting formats show a dash for zero.
    return is_number(text, value) or value == 0 and bool(re.fullmatch(r"\W{0,2}[-\u2013]\W{0,2}", text.strip()))


def bare(text: str) -> str:
    # One of the tools writes a cell's comment in the cell.
    text = re.sub(r"\s*\*?\\?\[Comment: .*\]\*?\s*$", "", text, flags=re.S)
    text = re.sub(r"\s+\)", ")", text)  # a link whose address ends with a space
    text = plain(text).replace("*", "").strip()
    # What one of the tools writes for an empty cell, and for a column without a name.
    return "" if re.fullmatch(r"NaN|Unnamed: \d+", text) else text


def score_workbook(book: Workbook, md: str) -> dict:
    out = [packed({(r, c): t for r, row in enumerate(table) for c, cell in row if (t := bare(cell))})
           for table in output_tables(md)]
    want, right = Counter(), Counter()
    left = list(range(len(out)))
    for sheet in book.sheets:
        marks = {}
        for at, (kind, value, _) in sheet.items():
            marks.setdefault(mark(value) if kind == "text" else f"{value:g}" if kind == "number" else None, []).append(at)
        place = {}
        for i in left:
            votes = Counter()
            for (r, c), text in out[i].items():
                same = marks.get(mark(text)) or marks.get(f"{n[0]:g}" if (n := number_in(text)) else None) or ()
                # A value that stands everywhere says little about where the table is.
                for r0, c0 in same[:50]:
                    votes[r0 - r, c0 - c] += 1 / len(same)
            if votes:
                place[i] = votes.most_common(1)[0]
        # The output's tables are in the order of the sheets: those of this one end where another's begin.
        mine = [i for i in left if i in place and place[i][1] * 2 >= 1]
        found = set()
        for i in mine:
            (dr, dc), _ = place[i]
            hits = {at for at, cell in sheet.items()
                    if (t := out[i].get((at[0] - dr, at[1] - dc))) and holds(t, cell)}
            if len(hits - found) * 2 >= len(out[i]) or len(mine) == 1:
                left.remove(i)
                found |= hits
        for at, (kind, _, shown) in sheet.items():
            want[kind] += shown
            right[kind] += shown and at in found
    return {f"{k} cells": right[k] / want[k] if want[k] else None for k in ("text", "number", "date")}


# --- decks -----------------------------------------------------------------------------------

class Deck:
    def __init__(self, package: zipfile.ZipFile):
        main = main_part(package)
        parts = targets(package, main)
        self.slides = []
        for ref in ET.fromstring(package.read(main)).iter(P + "sldId"):
            part = parts.get(ref.get(R + "id"))
            if part not in package.namelist():
                continue
            root = ET.fromstring(package.read(part))
            if root.get("show", "1") in ON:
                self.slides.append(Slide(root.find(f"{P}cSld/{P}spTree")))
        if not any(s.text for s in self.slides):
            raise KeyError("no text")


class Slide:
    """The title of a slide, its other text and its tables."""

    def __init__(self, tree):
        self.titles: list[str] = []
        self.others: list[str] = []
        self.tables = []
        self.shapes(tree)
        self.text = " ".join(self.titles + self.others)

    def shapes(self, tree):
        for el in tree:
            if el.tag == P + "grpSp":
                self.shapes(el)
            elif el.tag == P + "sp":
                ph = el.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
                kind = None if ph is None else ph.get("type", "obj")
                text = self.paragraphs(el.find(P + "txBody"))
                if kind in ("sldNum", "dt", "ftr", "hdr") or not words(text):
                    continue
                (self.titles if kind in ("title", "ctrTitle") else self.others).append(text)
            elif el.tag == P + "graphicFrame":
                for tbl in el.iter(A + "tbl"):
                    grid = [[(c, self.paragraphs(tc.find(A + "txBody"))) for c, tc in enumerate(tr.findall(A + "tc"))
                             if tc.get("hMerge") not in ON and tc.get("vMerge") not in ON]
                            for tr in tbl.findall(A + "tr")]
                    self.tables.append(grid)
                    self.others += [t for row in grid for _, t in row if words(t)]

    @staticmethod
    def paragraphs(body) -> str:
        if body is None:
            return ""
        out = []
        for p in body.iter(A + "p"):
            # A field (`a:fld`) is a slide number or a date, which a tool may or may not fill in.
            out.append("".join((c.findtext(A + "t") or "") if c.tag == A + "r" else " " for c in p
                               if c.tag in (A + "r", A + "br")))
        return "\n".join(out)


def unmarked(text: str) -> str:
    return re.sub(r"^\s*(?:#{1,6}|[-*+•]|\d+\\?[.)])\s+", "", text)


def grid(table) -> list[list[tuple[int, str]]]:
    """`table` as rows of (column, text), without its empty rows and columns."""
    full = packed({(r, c): unmarked(t) for r, row in enumerate(table) for c, t in row if key(unmarked(t))})
    rows = [[] for _ in range(max((r for r, _ in full), default=-1) + 1)]
    for (r, c), text in sorted(full.items()):
        rows[r].append((c, text))
    return rows


def titles(deck: Deck, md: str) -> float | None:
    """The titles that are headings with no text of their own slide before them since the last title."""
    want, earlier = [], set()
    for s in deck.slides:
        others = {key(line) for t in s.others for line in t.split("\n")} - {""}
        if s.titles:
            # A line the slides since the last title have too may be theirs.
            want.append((key(s.titles[0]), others - earlier))
            earlier = set()
        earlier |= others
    if not want:
        return None
    lines = []
    for line in md.split("\n"):
        k = key(unmarked(line))
        if k:
            lines.append((k, bool(re.match(r"#{1,6}\s", line))))
    right, at = 0, 0
    for title, others in want:
        found = next((i for i in range(at, len(lines)) if headed(lines, i, title)), None)
        if found is None:
            continue
        before = {k for k, _ in lines[at:found]}
        right += not before & others
        at = found + 1
    return right / len(want)


def headed(lines: list[tuple[str, bool]], i: int, title: str) -> bool:
    """Whether the headings from line `i` on are `title`, which may take several."""
    while i < len(lines) and lines[i][1] and title.startswith(lines[i][0]):
        title = title[len(lines[i][0]):]
        if not title:
            return True
        i += 1
    return False


def score_deck(deck: Deck, md: str) -> dict:
    text = Counter(words(" ".join(s.text for s in deck.slides)))
    want, right = tables([grid(t) for s in deck.slides for t in s.tables], [grid(t) for t in output_tables(md)])
    return {"text": recall(text, Counter(words(plain(md)))), "tables": right / want if want else None,
            "titles": titles(deck, md)}


# --- commands --------------------------------------------------------------------------------

def corpus(folder: Path):
    """The documents and what their XML says, one after another: together they can be larger than memory."""
    kinds = set()
    for path in sorted(folder.iterdir()):
        kind = SUFFIXES.get(path.suffix.lower())
        if not kind or path.name.startswith(("clusterfuzz", "crash-", "poc-")):
            continue
        try:
            with zipfile.ZipFile(path) as package:
                ref = (Workbook if kind == "xlsx" else Deck)(package)
        except (zipfile.BadZipFile, KeyError, ValueError, ET.ParseError, RuntimeError, OSError, NotImplementedError):
            continue
        kinds.add(kind)
        yield path, ref
    if len(kinds) != 1:
        raise SystemExit(f"{folder} holds no workbooks and no decks, or both")


def converter(tool: str):
    if tool == "undoc":
        import undoc
        return version("undoc"), lambda p: undoc.parse_file(str(p)).to_markdown()
    if tool == "pandoc":
        import pypandoc
        return str(pypandoc.get_pandoc_version()), lambda p: pypandoc.convert_file(
            str(p), "gfm", format=SUFFIXES[p.suffix.lower()], extra_args=["--wrap=none"])
    from markitdown import MarkItDown
    md = MarkItDown()
    return version("markitdown"), lambda p: md.convert(str(p)).text_content


def work(tool: str, paths, results) -> None:
    _, to_markdown = converter(tool)
    results.put(None)
    while True:
        path = paths.get()
        try:
            results.put((to_markdown(path), None))
        except Exception as e:  # any failure is a score of zero, not an end to the run
            results.put(("", f"{type(e).__name__}: {e}"[:200]))


class Worker:
    """The tool in a process of its own, which is ended when a file takes too long."""

    def __init__(self, tool: str):
        self.tool, self.process = tool, None

    def convert(self, path: Path) -> tuple[str, str | None]:
        if self.process is None:
            self.paths, self.results = multiprocessing.Queue(), multiprocessing.Queue()
            self.process = multiprocessing.Process(target=work, args=(self.tool, self.paths, self.results), daemon=True)
            self.process.start()
            self.results.get(timeout=300)
        self.paths.put(path)
        try:
            return self.results.get(timeout=SECONDS)
        except queue.Empty:
            self.close()
            return "", f"not done after {SECONDS} seconds"

    def close(self) -> None:
        if self.process is not None:
            self.process.kill()
            self.process.join()
            self.process = None


def convert(folder: Path, out: Path, tool: str) -> None:
    ver, _ = converter(tool)
    worker = Worker(tool)
    out = out / tool
    out.mkdir(parents=True, exist_ok=True)
    failed = {}
    for path, _ in corpus(folder):
        text, error = worker.convert(path)
        if error:
            failed[path.name] = error
        (out / f"{path.name}.md").write_text(text.replace("\r\n", "\n"), encoding="utf-8", newline="\n")
    worker.close()
    meta = {"tool": tool, "version": ver, "failed": failed, "date": datetime.date.today().isoformat(),
            "native": "build" if tool == "undoc" and os.environ.get("UNDOC_LIB_PATH") else "wheel"}
    (out / "meta.json").write_text(json.dumps(meta, indent=1), encoding="utf-8")


def score(folder: Path, out: Path, tools: list[str]) -> None:
    metas = {t: json.loads((out / t / "meta.json").read_text(encoding="utf-8")) for t in tools}
    rows = {t: {} for t in tools}
    for path, ref in corpus(folder):
        kind = "xlsx" if isinstance(ref, Workbook) else "pptx"
        for t in tools:
            md = (out / t / f"{path.name}.md").read_text(encoding="utf-8")
            rows[t][path.name] = (score_workbook if kind == "xlsx" else score_deck)(ref, md)
    first, *others = tools
    summary = {}
    for metric in METRICS[kind]:
        names = [n for n, r in rows[first].items() if r[metric] is not None]
        summary[metric] = {
            "documents": len(names),
            "mean": {t: sum(rows[t][n][metric] for n in names) / len(names) for t in tools},
            "lead": {t: interval([rows[first][n][metric] - rows[t][n][metric] for n in names]) for t in others},
        } if names else {"documents": 0, "mean": {}, "lead": {}}
    (out / "scores.json").write_text(json.dumps(
        {"documents": len(rows[tools[0]]), "tools": metas, "summary": summary, "scores": rows}, indent=1), encoding="utf-8")
    print(f"{len(rows[first])} documents")
    for metric, s in summary.items():
        print(f"\n{metric} ({s['documents']} documents)")
        for t in s["mean"]:
            line = f"  {t:<11}{metas[t]['version']:<10}{s['mean'][t]:.3f}"
            if t in s["lead"]:
                line += "   {} - {}: {:+.3f} ({:+.3f} to {:+.3f})".format(first, t, *s["lead"][t])
            print(line)
    for t in tools:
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
