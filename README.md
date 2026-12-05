# accessibility-doc-checker

A command-line checker that fails Word, PowerPoint, and PDF files that miss common accessibility minimums, before you hand them to students or customers. It exits non-zero on any failure, so it fits into a build script or a pre-delivery step.

## Why

I build course handouts, worksheets, and slide decks for a college program, and the learning management system's accessibility review rejects files with missing titles, untagged PDFs, images without alt text, or low-contrast text. Finding these by hand across hundreds of files is slow. This tool finds them in seconds.

## Checks

| Format | Checks |
|---|---|
| Word | Core title set, language set, Heading styles used, image alt text (or marked decorative), table header rows, text at least 11 pt, text contrast at least 4.5:1 |
| PowerPoint | Core title set, language set, every slide has a title, picture alt text, text at least 18 pt (titles exempt), contrast, warning for drawn grids made of connector lines |
| PDF | `/Title`, `/Lang`, `DisplayDocTitle`, tagged (`StructTreeRoot` and `MarkInfo`), heading tags, `Figure` alt text, table header (`TH`) cells, form-field tooltips (`/TU`), at most 5 percent of glyphs under 11 pt |

Optional extras:

- **Forbidden text.** Give `--forbid-file` a list of `regex | label` lines and any file containing a match fails. I use this to keep internal lesson IDs out of student-facing files. `--exempt-regex` skips the scan for files whose path matches, such as instructor answer keys.
- **Proofreading.** `--proof /path/to/proofcheck.py` adds a spelling, grammar, and Oxford comma pass using the companion [offline-proofcheck](https://github.com/rmlyman/offline-proofcheck) tool.

## Install

```bash
git clone https://github.com/rmlyman/accessibility-doc-checker.git
cd accessibility-doc-checker
python3 -m venv venv && . venv/bin/activate
pip install -r requirements.txt
```

## Use

```bash
python3 a11y_check.py handouts/                                # a folder, recursively
python3 a11y_check.py worksheet.pdf deck.pptx                  # specific files
python3 a11y_check.py out/ --forbid-file examples/forbid-patterns.txt --exempt-regex "answer key"
python3 a11y_check.py out/ --proof ../offline-proofcheck/proofcheck.py --report review.json
```

Each run prints PASS or FAIL per file, lists each failure, and writes a JSON report and a CSV with the same name (default `a11y_report.json` and `a11y_report.csv`).

## Test

```bash
pip install pytest
pytest
```

## Limits

This is an automated screen for common minimums. It does not replace a screen-reader pass or a full PDF/UA validator, and it can't judge whether alt text is actually good.

## Built with Grok Bot

This tool was built and iterated with Grok Bot (Grok Build) while producing accessible course materials, then generalized for reuse. It is released under the MIT license.

Author: Richard Lyman.
