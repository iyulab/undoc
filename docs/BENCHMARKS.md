<!-- Generated from benchmark results; edit the generator, not this file. -->

# Benchmarks

Measured on **undoc 0.40.1** (the published package) on 2027-01-02. opendataloader-bench is scored by its own evaluator, the other tests by a script in this repository.

The benchmarks on this page are also run during development, as regression checks, and no held-out set exists: read the scores as results on public test sets the library has been developed against.

## opendataloader-bench, DOCX edition

There is no public DOCX-to-Markdown dataset with ground truth. This edition typesets the ground truth of [opendataloader-bench](https://github.com/opendataloader-project/opendataloader-bench) (200 real documents, Apache-2.0) as Word documents -- Markdown headings become Heading styles, HTML tables become Word tables with merged cells -- and scores the output with that benchmark's own evaluator. It measures whether the structure a document *declares* survives extraction, not layout inference, so it is an easier test than the PDF benchmark and the scores are not comparable to it.

NID = reading-order text similarity, TEDS = table structure, MHS = heading structure. Each is averaged over the documents it applies to (last column): TEDS only over documents whose ground truth has a table, MHS only over those with headings. A document's overall score is the mean of the metrics that apply to it, and Overall is that score averaged over all documents -- so it is not the mean of the three rows below it.

| Metric | Score | Documents scored |
|---|---|---|
| Overall | **0.992** | 200 |
| NID | 0.991 | 200 |
| TEDS | 0.970 | 42 |
| MHS | 0.996 | 107 |

### Compared with other tools

Converted here from the same files and scored with the same evaluator (markitdown `MarkItDown().convert(path).text_content`, pandoc `pypandoc.convert_file(path, "gfm", format="docx", extra_args=["--wrap=none"])`); a document that fails to convert is scored as empty output. The last column is the mean per-document difference in overall score, this library minus that tool, with its 95% bootstrap interval (200 documents, paired, resampled 10,000 times). Every interval includes zero: this corpus does not separate these tools, and a score near 0.99 on it is what a sound DOCX converter gets, not a distinction.

| Tool | Version | Overall | NID | TEDS | MHS | Difference |
|---|---|---|---|---|---|---|
| **undoc** | 0.40.1 | 0.992 | 0.991 | 0.970 | 0.996 | -- |
| markitdown | 0.1.10 | 0.993 | 0.991 | 0.968 | 0.996 | -0.0002 (-0.0006 to +0.0004) |
| pandoc | 3.9 | 0.992 | 0.990 | 0.975 | 0.996 | -0.0001 (-0.0010 to +0.0007) |

Nested tables, tracked changes, and documents people wrote in Word are not in this corpus.

Reproduce (the corpus builder is [`benchmarks/build_odl_docx.py`](https://github.com/iyulab/undoc/blob/main/benchmarks/build_odl_docx.py)):

```bash
# From a clone of this repository, with Python 3.13 or newer (what the evaluator declares)
git clone https://github.com/opendataloader-project/opendataloader-bench && git -C opendataloader-bench checkout 7af1d8f4d0c09f51ea1a5c6ba5f66e993286d109
pip install undoc==0.40.1 python-docx apted rapidfuzz beautifulsoup4 lxml
python benchmarks/build_odl_docx.py opendataloader-bench odl-docx
python benchmarks/build_odl_docx.py --convert odl-docx
# the evaluator resolves relative directories against its own checkout, so pass absolute ones
python opendataloader-bench/src/evaluator.py --ground-truth-dir "$PWD/odl-docx/ground-truth/markdown" --prediction-root "$PWD/odl-docx/prediction" --engine undoc
# scores: odl-docx/prediction/undoc/evaluation.json, under metrics.score
```

## Word files people made

The 92 readable `.docx` files of [Apache POI's test data](https://github.com/apache/poi) (Apache-2.0) that hold text: bug reports, forms and samples written in Word by other people, fuzzer files left out. The reference is read from each file's own XML by a script that shares no code with any tool. Text is the share of the body's words the output holds; tables, the share of non-empty cells whose text stands at their row and column; headings, F1 over the text of the paragraphs the file declares as headings.

Read these with care. The files were collected because each is unusual in some way, so the scores say nothing about an average document, and few of them hold tables or headings. The scorer is ours, not a third party's. undoc is developed against these files: 0.32.0 scored 0.994 on tables and 0.835 on headings here, and the two defects behind that were found with this test and fixed in 0.33.0.

| Tool | Version | Text (92 documents) | Tables (20 documents) | Headings (22 documents) |
|---|---|---|---|---|
| **undoc** | 0.40.1 | 0.989 | 1.000 | 0.978 |
| markitdown | 0.1.10 | 0.982; +0.007 (-0.024 to +0.040) | 0.903; +0.097 (+0.011 to +0.217) | 0.766; +0.212 (+0.045 to +0.409) |
| pandoc | 3.9 | 0.964; +0.025 (-0.014 to +0.070) | 1.000; +0.000 (+0.000 to +0.000) | 0.757; +0.221 (+0.080 to +0.402) |

After each other tool's score: undoc's mean per-document lead over it, with its 95% bootstrap interval. The interval leaves out zero for tables against markitdown, headings against markitdown, headings against pandoc; elsewhere the test does not separate the tools.

Of the 3 files that hold deleted or hidden text, it comes out in 0 with undoc, 1 with markitdown, 1 with pandoc.

Reproduce (the scorer is [`benchmarks/score_docx_structure.py`](https://github.com/iyulab/undoc/blob/main/benchmarks/score_docx_structure.py)):

```bash
# From a clone of this repository
git clone https://github.com/apache/poi && git -C poi checkout 31f805b7502e1a68e91f151622f063ff6dbcd457
pip install undoc==0.40.1 markitdown[docx]==0.1.10 pypandoc_binary==1.17
python benchmarks/score_docx_structure.py convert poi/test-data/document docx-structure undoc
python benchmarks/score_docx_structure.py convert poi/test-data/document docx-structure markitdown
python benchmarks/score_docx_structure.py convert poi/test-data/document docx-structure pandoc
python benchmarks/score_docx_structure.py score poi/test-data/document docx-structure undoc markitdown pandoc
```

## Workbooks and decks people made

The 296 Excel workbooks (`.xlsx`, `.xlsm`) and 66 PowerPoint decks (`.pptx`, `.pptm`, `.ppsx`) of [Apache POI's test data](https://github.com/apache/poi) (Apache-2.0) that can be read and hold something to score, fuzzer files and attacks left out. The reference is read from each file's own XML by a script that shares no code with any tool. For workbooks it is the share of the cells on visible sheets that stand in their row and column: cells of text, cells of numbers, and numbers a format shows as a whole date, which have to come out as that date. For decks it is the share of the words on a slide, the share of table cells in their row and column, and the share of slide titles that are headings before the other text of their slide.

Read these with care too: the files are bug reports more than average documents, few of them hold dates or tables, and the scorer is ours. undoc is developed against these files: 0.40.0 scored 0.923 on titles here, and the defect behind that, a title stored after the text of its slide, was found with this test and fixed in 0.40.1. A file a tool fails on, or takes more than a minute for, scores zero.

### Workbooks

| Tool | Version | Text cells (239 documents) | Number cells (192 documents) | Date cells (34 documents) |
|---|---|---|---|---|
| **undoc** | 0.40.1 | 0.999 | 0.998 | 0.971 |
| markitdown | 0.1.10 | 0.945; +0.054 (+0.031 to +0.080) | 0.933; +0.065 (+0.035 to +0.099) | 0.912; +0.059 (+0.000 to +0.147) |
| pandoc | 3.9 | 0.931; +0.068 (+0.039 to +0.100) | 0.951; +0.047 (+0.021 to +0.077) | 0.000; +0.971 (+0.912 to +1.000) |

The interval leaves out zero for text cells against markitdown, text cells against pandoc, number cells against markitdown, number cells against pandoc, date cells against pandoc. Failed: markitdown on 7, pandoc on 10.

### Decks

| Tool | Version | Text (66 documents) | Tables (14 documents) | Titles (44 documents) |
|---|---|---|---|---|
| **undoc** | 0.40.1 | 1.000 | 1.000 | 1.000 |
| markitdown | 0.1.10 | 0.985; +0.015 (-0.000 to +0.045) | 1.000; +0.000 (+0.000 to +0.000) | 0.925; +0.075 (+0.021 to +0.145) |
| pandoc | 3.9 | 0.958; +0.042 (+0.011 to +0.084) | 1.000; +0.000 (+0.000 to +0.000) | 1.000; +0.000 (+0.000 to +0.000) |

The interval leaves out zero for text against pandoc, titles against markitdown. Failed: markitdown on 1, pandoc on 1.

Reproduce (the scorer is [`benchmarks/score_sheets_slides.py`](https://github.com/iyulab/undoc/blob/main/benchmarks/score_sheets_slides.py)):

```bash
# From a clone of this repository
git clone https://github.com/apache/poi && git -C poi checkout 31f805b7502e1a68e91f151622f063ff6dbcd457
pip install undoc==0.40.1 markitdown[xlsx,pptx]==0.1.10 pypandoc_binary==1.17
for kind in spreadsheet slideshow; do
  for tool in undoc markitdown pandoc; do
    python benchmarks/score_sheets_slides.py convert poi/test-data/$kind sheets-slides/$kind $tool
  done
  python benchmarks/score_sheets_slides.py score poi/test-data/$kind sheets-slides/$kind undoc markitdown pandoc
done
```

<!-- benchmark-data {"benchmarks": ["odl", "docx-structure", "sheets-slides"], "compared": [["markitdown", "0.1.10"], ["pandoc", "3.9"]], "odl": {"mhs": 0.996, "nid": 0.991, "overall": 0.992, "teds": 0.97}, "office": {"pptx": {"tables": 1.0, "text": 1.0, "titles": 1.0}, "xlsx": {"date cells": 0.971, "number cells": 0.998, "text cells": 0.999}}, "structure": {"headings": 0.978, "tables": 1.0, "text": 0.989}, "version": "0.40.1"} -->
