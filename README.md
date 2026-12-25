English | [简体中文](README.zh-CN.md)

# texere — a verified Office document pipeline

[![CI](https://github.com/Rayminliu/texere/actions/workflows/ci.yml/badge.svg)](https://github.com/Rayminliu/texere/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/tag/Rayminliu/texere)](https://github.com/Rayminliu/texere/tags)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
![Python](https://img.shields.io/badge/python-3.10%2B-blue)
![pandoc](https://img.shields.io/badge/pandoc-3.11%2B-blue)
[![Ruff](https://img.shields.io/endpoint?url=https://raw.githubusercontent.com/astral-sh/ruff/main/assets/badge/v2.json)](https://github.com/astral-sh/ruff)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20Linux-lightgrey)

Deterministic document compilation with evidence-backed verification: Markdown + a Word template → DOCX → a real renderer (Word / WPS / LibreOffice) → PDF → visual regression → evidence.

![texere proof pipeline: plain Markdown becomes a Word-rendered document carrying a passing 9-check receipt](assets/hero-verified.png)

> **Status: Maintenance mode.** Core architecture and validation workflow are considered stable. Future changes are primarily bug fixes, compatibility fixes, and documentation updates.

```mermaid
flowchart LR
    subgraph IN["Author / source"]
        md["Markdown spec<br/>+ ref.docx / profile.json"]
    end
    subgraph CORE["Texere core"]
        merge["Merge + TOC"]
        pandoc["Pandoc<br/>--reference-doc + --lua-filter"]
        post["post.py<br/>OOXML real fields · page numbers · blank-page guards"]
        docx["DOCX"]
    end
    subgraph REND["Renderer"]
        renderer["Renderer → PDF<br/>Word / WPS / LibreOffice · --renderer"]
    end
    subgraph VERIFY["Acceptance & evidence"]
        validate["validate.py<br/>9 checks · four states"]
        evidence["Evidence<br/>report.json + screenshots + baseline"]
    end
    md --> merge --> pandoc --> post --> docx --> renderer --> validate --> evidence
    classDef inStyle fill:#eef2ff,stroke:#6366f1,color:#1e1b4b;
    classDef coreStyle fill:#eff6ff,stroke:#3b82f6,color:#0c2a5e;
    classDef rendStyle fill:#f0fdf4,stroke:#22c55e,color:#0f3d1e;
    classDef verifyStyle fill:#fef2f2,stroke:#ef4444,color:#5b1010;
    class md inStyle;
    class merge,pandoc,post,docx coreStyle;
    class renderer rendStyle;
    class validate,evidence verifyStyle;
```

Write Chinese tenders, reports and grant applications in Markdown and hand the most time-consuming part —
typesetting and acceptance — to one command: the result is opened in the chosen renderer (real Word by default),
exported to PDF, and compared page by page against a layout baseline. Don't trust "it read back fine"; trust a real render.

**Contents** · [Quick start](#quick-start) · [Examples](#see-the-result) ·
[Workflows](#usage) · [Validation](#validation-and-evidence-package) ·
[Editing](#editing-an-existing-docx) · [Verification layers](#verification-layers) ·
[Docs](#documentation-map)

## See the result

#### The document

**You write this** (`examples/tender/01_bid.md`):

```markdown
表 1-1 商务条款响应表

| 条款 | 招标要求 | 投标响应 |
|:---|:---|:---|
| 工期 | 90 日历天 | 完全响应 |
| 质量要求 | 符合国家验收标准 | 完全响应 |
| 付款方式 | 按招标文件 | 完全响应 |
```

**The client opens this** — same words, with the template's borders, header-row shading, a centred
caption, section page numbers and a TOC field applied:

![tender](assets/previews/tender.png)

The same pipeline on other document types — every directory in [`examples/`](examples/README.md)
ships its Markdown + config and runs with one command; regenerate these with
`python scripts/make_previews.py`.

| Official document (`gongwen/`) | Application form (`form/`) |
|---|---|
| ![gongwen](assets/previews/gongwen.png) | ![form](assets/previews/form.png) |
| Meeting minutes (`minutes/`) — cover carries the meeting metadata | Business analysis report (`report/`) — multi-file merge, Lead callout, grid header |
| ![minutes](assets/previews/minutes.png) | ![report](assets/previews/report.png) |
| Contract (`contract/`) — clause sections, in-cell line breaks, signature block | Table styling (`tables/`) — multi-level headers, merged cells, column widths |
| ![contract](assets/previews/contract.png) | ![tables](assets/previews/tables.png) |

One document traced end to end — Markdown → compiled → rendered → verified — is walked through step by step in the [Showcase](docs/showcase.md).

#### The receipt

Every delivery ships with a machine-readable receipt: a structured `report.json`,
sampled page screenshots, and a SHA-256 checksum manifest. Shape of a passing
report — same fields and check names as any real run:

```json
{
  "metadata": {
    "document": "bid.docx", "tool_version": "0.9.4",
    "pandoc_version": "pandoc 3.11",
    "renderer": { "name": "Microsoft Word" }
  },
  "checks": {
    "package_integrity":   { "status": "PASS" },
    "source_content":      { "status": "SKIP" },
    "image_embedding":     { "status": "PASS" },
    "section_count":       { "status": "PASS" },
    "toc_field":           { "status": "PASS" },
    "page_numbering":      { "status": "PASS" },
    "blank_pages":         { "status": "PASS" },
    "renderer_acceptance": { "status": "PASS" },
    "visual_drift":        { "status": "SKIP" }
  },
  "summary": { "total": 9, "passed": 7, "failed": 0, "skipped": 2 }
}
```

Each check reports `PASS` / `FAIL` / `SKIP` / `ERROR`; `SKIP` means a precondition was
missing and is **never counted as passed** — only `FAIL` / `ERROR` set exit code 1. Point
it at a corrupted docx and `package_integrity` fails immediately while the PDF-derived
checks auto-skip (see `tests/test_validate.py`). Re-exporting the same layout through the
same renderer measures **0.00 %** pixel drift against `baselines/word/`.

![rendered page 1](evidence/page-001.png) ![rendered page 4](evidence/page-004.png)

Full check-by-check detail: [Validation and evidence package](#validation-and-evidence-package).

> **Platform**: DOCX generation is cross-platform. PDF / renderer acceptance needs a renderer —
> **Word** (Windows + Microsoft Word), **LibreOffice** (soffice, any OS), or **WPS** (Windows + WPS Office).
> Pick one with `--renderer word|libreoffice|wps` (default `word`). On a machine with no renderer installed,
> only the docx half runs (see [Known limitations](#known-limitations)).

## 🔧 What it does and doesn't do

**Does**

- Markdown → docx / PDF, with cover page, TOC field, per-section page numbers and headers
- Table typesetting — borders, header rows, repeating headers, zebra stripes
- Caption conventions for tables and figures
- Layout baseline for English documents — neutral-en profile (Times New Roman block paragraphs, Arial headings, `Page {n}` footer)
- One-command pre-delivery acceptance: does the selected renderer open it, are there blank pages, did the layout drift
- **Targeted edits to an existing docx** — text, paragraphs, table cells, headers/footers — without
  re-typesetting the rest

**Doesn't**

- Comments, tracked changes, redaction, accessibility work, watermarks on an existing docx —
  use a general-purpose docx skill for those
- Automatic figure numbering — numbers are hand-written (see [Contract](#contract-layout-only-never-content))
- Thesis features: bibliography, equation numbering, odd/even page headers

Finer-grained limits — OOXML features that don't survive round-tripping, `.docm`, Word COM specifics —
are in [Known limitations](#known-limitations).

> **Scope note.** This tool is opinionated about *Chinese* formal documents: A4 paper, 宋体 (SimSun) body text,
> 黑体 (SimHei) headings, 2-character first-line indent, full-width punctuation. It is not a general
> Markdown → docx converter — that is what pandoc is. Enabling the `caption_words` option lets you
> work with non-Chinese caption keywords, but the typographic defaults stay Chinese.

## 🚀 Quick start

> **This repository is a collection of scripts, not a pip-installable package** — drop the folder anywhere and run the scripts in place (`pip install .` fails: no build backend, and the tool resolves `assets/ref.docx` / `scripts/` by relative path from each script).

```powershell
python scripts/render.py --doctor     # is my environment ready?

# First thing out of the box: render the bundled tender example (docx + PDF)
python scripts/render.py --src examples/tender --out bid.docx `
    --config examples/tender/config.json --pdf
```

This command needs **nothing configured first**: `examples/tender` is a complete bundled example
(body + config). After it runs you hold a real tender's docx + PDF. Then point `--src` at your own
Markdown and swap in your own config (or distill the client's template) — that is normal use; add
`--check` before delivery for the visual acceptance.

Short reports and notices get an out-of-the-box switch: one line `"mode": "simple-report"` in the config turns off the TOC and the
chapter page breaks, and keeps the title/author lines centered ahead of the body. ASCII quotes in Chinese text are paired into
full-width `“”` automatically.

**Pick the flow by stage**: iterate with the default (a docx in seconds); `--pdf` for the delivery draft; `--check` is a
pre-delivery visual acceptance — run it once, not on every iteration; for multi-page formal documents and bids add
`python scripts/validate.py bid.docx --out evidence/` (the 9-check gate) before delivery.

**Got a client-supplied template docx? Distill it before writing any config**:
`python scripts/distill.py client-template.docx --out cfg.json` reports what the template actually
contains (page setup, body fonts, headers/footers) and suggests a config. Note the cover can never
be inherited (`post.py` injects its own) — look at the template's cover once before building yours.
See [Reusing an existing template](#reusing-an-existing-template).

No renderer installed? Drop `--pdf --check` and run anyway (rendering and acceptance are separate) — the pure docx opens anywhere; add PDF acceptance once Word / WPS / LibreOffice is available.

**If `--doctor` complains** — `pandoc` is required; `--pdf` and the validator need a renderer (default Word; pick LibreOffice/WPS with `--renderer`):

| Dependency | Purpose | Install |
|---|---|---|
| pandoc >= 3.1 | **Required**, md → docx | `winget install --id JohnMacFarlane.Pandoc` |
| python-docx, lxml | **Required**, docx I/O and OOXML handling | see below |
| pywin32 | `--pdf` only (Word / WPS acceptance + PDF export; not needed for LibreOffice) | see below |
| PyMuPDF | `--check` only (PDF visual acceptance) | see below |
| Microsoft Word / WPS / LibreOffice | `--pdf` only (pick one via `--renderer`) | system-level; neither pip can install Word/WPS; LibreOffice via package manager |

```powershell
winget install --id JohnMacFarlane.Pandoc
pip install -r requirements.txt      # core deps + visual check (PyMuPDF)
```

`--doctor` **probes the renderers you can use**: it launches the default Word via COM and checks for `soffice` (LibreOffice) / `KWPS` (WPS) on PATH. It does not read the registry:
a stale `CurVer` key left over from an uninstalled Office can make that report lie.
Contributor tooling (ruff, pre-commit, the test suite) is in [Development](#development).

## 📊 Measured throughput

On Windows with a Microsoft Word renderer, with renderer acceptance and PDF export included:

69 pages / 63 tables / 28 images → **19.0 s** end-to-end

272 pages / 252 tables / 112 images → **66.9–69.7 s** end-to-end

Both runs produced a 2.9 MB docx and matched item by item (page count, word count, tables, images,
sampled page pixels), with no orphaned Word processes. Reproducible examples and benchmark details
→ [`examples/`](examples/README.md).

## 💡 Why not pandoc alone?

Pandoc generates DOCX. texere additionally:

1. treats a Word template as the presentation contract (`ref.docx` / `profile.json`);
2. applies deterministic OOXML post-processing — cover, TOC field, per-section page numbers, table styling;
3. opens the result in **real Microsoft Word** and exports PDF, because parseable is not the same as acceptable;
4. checks the rendered artifact — page numbering, blank pages, per-page visual regression;
5. produces evidence for the result: `report.json` + screenshots + a checksum manifest.

## 📄 Have an existing Word template? Keep it.

Point `reference_doc` at the client-supplied `.docx` and their design stays in charge:

| The template controls | texere supplies |
|---|---|
| page setup and margins | content from Markdown |
| body / heading / table / caption styles | deterministic post-processing |
| header (conditionally), table borders | renderer acceptance + PDF export |

Covers and section structure are **not** inherited — texere builds those itself. Full inheritance matrix:
[Reusing an existing template](#reusing-an-existing-template).

## 🛠️ Usage

The five flows you'll actually run; every flag for every script lives in
[`docs/SCRIPT_HELP.md`](docs/SCRIPT_HELP.md).

```bash
# 0. Environment
python scripts/render.py --doctor                                # self-check: pandoc / deps / Word engine

# Delivery shortcut: one command does render + export + all 9 checks + evidence.
# Exports the PDF once and validates *that* PDF; exit 1 if a required check fails or is skipped.
python scripts/build.py --src chapters/ --out bid.docx --config cfg.json --verify --json

# The same steps by hand (what build.py runs for you):
# 1. Render Markdown → DOCX + PDF + visual check (--check implies --pdf)
python scripts/render.py --src chapters/ --out bid.docx --config cfg.json --pdf --check
#    --keep-work keeps all.md / body.docx / check_pages/ so rework edits the
#    existing body.docx with patch.py / edit.py instead of re-rendering the chain

# 2. Accept before delivery (9 checks → report.json + screenshots + manifest)
python scripts/validate.py bid.docx --out evidence/
python scripts/validate.py bid.docx --profile profiles/formal-cn-v1.json   # + visual drift vs baseline
python scripts/verify_evidence.py evidence/ --docx bid.docx --pdf bid.pdf        # re-verify the evidence package

# 3. Edit an existing docx (targeted; the editing chain, opposite contract)
python scripts/edit.py bid.docx --replace "工期=进度" --verify
python scripts/edit.py bid.docx --fill data.json                 # batch table filling

# 4. Declarative Patch (Agent-friendly: dry-run, hash preconditions)
python scripts/patch.py bid.docx patch.json --dry-run
python scripts/patch.py bid.docx patch.json --apply --validate

# Supporting cast
python scripts/distill.py 甲方模板.docx --out cfg.json           # template → suggested config
python scripts/make_ref.py --body-font 楷体 --body-size 14       # rebuild the typesetting template
python scripts/snapshot.py bid.pdf --update                      # record baseline (after confirming layout)
python scripts/snapshot.py bid.pdf                               # regression compare; exit 1 on drift
python -m pytest -q                                              # layered suite (L1–L4), ~6 min — needs a renderer, Word by default
```

Runnable examples — each directory ships its Markdown + config and runs with one command
(see [examples/README.md](examples/README.md)):

```bash
python scripts/render.py --src examples/tables --out examples/tables/tables.docx \
       --config examples/tables/config.json --pdf --check
```

### Input requirements

- Put `01_xxx.md … 0N_xxx.md` in the source directory; they are merged **in filename order**.
  `#` is a chapter, `##` a section. A single `.md` file works too (`--src notice.md`) — no need to
  create a directory for a one-pager.
- Table captions are their own line: `表 1-1 Caption` (centred and greyed automatically). Figures:
  `![图 1-1 Caption](a.jpg){width=13cm}`.
- **Image search path**: the `src` directory, all of its subdirectories, and **the parent of `src` plus that
  parent's subdirectories** are added automatically; add more with `resource_paths`. The render prints
  `images: n/m ok`, and reports `[ERROR]` if the source references images that were not embedded.
- Cover and header are configured in the config file; without a `cover` only the TOC is injected.
  **Note**: after injecting cover lines, `post.py` appends one blank `CoverInfo` paragraph itself — so do
  not put leading/trailing blank lines in the config, or the cover overflows onto a second (blank) page.
- Emphasis is `**bold**`; a grey callout box is `::: {custom-style="Lead"} … :::`.
- **Do not put body text before the first `#`** (a title-like phrase, say): a YAML `title` / `author` block
  is kept and centered (when there is no cover), but plain paragraphs end up after the TOC — `post.py`
  prints a `[warn]` listing them and will not delete them for you (the contract forbids changing content).
- config.json and source `.md` files may carry a UTF-8 BOM (Windows Notepad writes one by default).
- **Raw HTML in the source lands in the docx as-is**: the pandoc reader enables `raw_html` (there when you
  need HTML structure), and the "never rewrite content" contract means it is not filtered — review Markdown
  pasted from untrusted sources before rendering.
- **Form-style / appendix documents** (no `#` headings) are supported: no TOC, no section split, just cover
  and table/caption typesetting. Their tables usually start with field names rather than column headers, so
  set `"style": {"header_rows": 0}` to keep the first row from being shaded as a header.

### Contract: layout only, never content

`post.py` never touches body or caption text — figure and table numbers are hand-written in the source.
That guarantee is enforced by `tests/test_postprocess.py::test_never_touches_text`. The render pipeline
*may* transform text, but only via an explicit `content_fixes` table you opt into; with it empty, every
output character comes from the source. Full contract, the `content_fixes` mechanism and the removed
auto-numbering feature → [`SKILL.md`](SKILL.md).

## ✅ Validation and evidence package

```bash
python scripts/validate.py bid.docx --out evidence/
```

Produces `report.json`, sampled page screenshots and a checksum manifest. Nine checks run against a
**single** shared export from the selected renderer. Every check reports `PASS` / `FAIL` / `SKIP` / `ERROR`: `SKIP` means a
precondition was missing so the check never ran, and it is **not** counted as passed — only `FAIL` and
`ERROR` set exit code 1. Check-by-check table, the manual gate and caveats:
[`docs/VALIDATION.md`](docs/VALIDATION.md).

## ✂️ Editing an existing docx

A **separate chain** from rendering, with the opposite contract: **change only what is asked; leave every
other byte alone** — never inject a cover, TOC, page numbers or re-typeset styles.

```bash
python scripts/edit.py bid.docx --replace "old=new" --scope body,tables
python scripts/edit.py bid.docx --after "anchor text" --text "new paragraph"
python scripts/edit.py bid.docx --cell 0 2 1 "1,060,000"
python scripts/patch.py bid.docx patch.json --dry-run --apply   # declarative Patch, agent-friendly
```

Operations, the Patch schema and re-typesetting: [`docs/EDITING.md`](docs/EDITING.md).

## ♻️ Reusing an existing template

Point `reference_doc` at any docx — a client-mandated bid template, or one of your own — and **more is
inherited than the previous README claimed**. Measured with a template carrying 3 cm margins, 楷体 14pt
body text and a custom header:

| In the template | Inherited? | Condition |
|---|---|---|
| Page setup (paper size, orientation, margins) | ✅ | automatic |
| Body / heading / table / caption styles (font, size, colour, spacing) | ✅ | automatic |
| **Header** | ✅ | **as long as you do not set `header` in config** |
| Footer / page numbers | ⚠️ | always rewritten — see below |
| Cover | ❌ | `post.py` injects its own |
| Section structure | ❌ | rebuilt as "cover + TOC" / "body" |

```json
{
  "reference_doc": "甲方模板.docx",
  "style": { "page_number": null }
}
```

**Footers**: by default the page number is *appended* to whatever the template already has
(`文件编号 XYZ-2026— 1 —`). To keep the template footer exactly as it is, set `"page_number": null`.

**Inspect a template before using it** — distill it:

```bash
python scripts/distill.py 甲方模板.docx                  # report + suggested config
python scripts/distill.py 甲方模板.docx --out cfg.json    # also write the config
```

The report lists page setup, body/heading fonts, per-section headers and footers, and prints the matching
`make_ref.py` command if you would rather rebuild your own template than reference theirs. Cover structure,
page-number format and table styling cannot be inferred — they are listed as items to confirm by hand.

> **Distillation, not conversion.** The script does not try to "understand" a template. It splits the
> template into config fields and lets you decide — the same division of labour as the rest of the tool.

## ⚙️ Configuration and tables

Reference material lives in the docs, so this manual can stay a product page. Start with the defaults —
they are what the bundled examples and `assets/sample_config.json` use — and open the reference when you need a key:

| Need | Where |
|---|---|
| Every `config.json` field, every `style` key | [`docs/CONFIG.md`](docs/CONFIG.md) |
| Table syntax, grid tables, visual control | [`docs/TABLES.md`](docs/TABLES.md) |

## 📑 Tender/bid notes

1. **When the client mandates a template, theirs wins** — see
   [Reusing an existing template](#reusing-an-existing-template) for what gets inherited. What that section
   can't cover for you: cover sheets, sealing, signature pages and page-number rules still need a manual pass
   against the tender document. This tool does not replace compliance review.
2. The usual bid structure (bid letter / commercial / technical / pricing / credentials) maps directly onto
   `#` chapters. Keep price tables as pipe tables so they are easy to swap for the client's own table later;
   use grid tables for complex headers.
3. Before delivery, run `--pdf --check` and look through the page images: Word opens it, no blank pages,
   header rows shaded, captions centred. Only then package it.

## 🧬 Verification layers

The suite is layered so a change's blast radius is obvious and the fast half runs
without Office:

- **L1 — pure-logic / structural invariants**: package integrity, image embedding
  identity + order, TOC field, section count — in-process, no renderer needed.
- **L2 — renderer-agnostic PDF invariants**: page numbering, blank pages, visual drift
  against a baseline; any renderer producing the same PDF yields the same verdict.
- **L3 — contract enforcement**: layout-only post-processing (never rewrites body or
  caption text), `content_fixes` as an explicit opt-in table, profile→assertion,
  `--verify` after edits.
- **L4 — governance guards**: CLI options ↔ SCRIPT_HELP two-way, config schema ↔ CONFIG
  ↔ render, style-key four-way sync, EN/ZH README mirror structure, module dependency
  direction (`test_module_boundaries.py`), and the docs-count guard in this file's tests.

Per-check detail lives in [`docs/VALIDATION.md`](docs/VALIDATION.md) — the single source,
not duplicated here.

## 🏛️ Three pillars

1. **Compiler, not converter** — Markdown → Semantic IR → Layout Spec → DOCX. Every visual rule is explicit
   in a design contract (`ref.docx` + `profile.json`), not magic.
2. **Contract, not guesswork** — The profile declares fonts, spacing, borders, headers, footers, captions.
   Agents can read it; humans can audit it. No hidden assumptions.
3. **Evidence, not hope** — One command validates everything: package integrity, image embedding, TOC fields,
   page numbering, blank pages, renderer acceptance, visual drift. Output: `report.json` + screenshots + a checksum
   manifest (see [Evidence](#validation-and-evidence-package)).

## 🎨 Design principles

Follow these when editing the template or hand-writing content:

1. Template-driven: visual rules live only in `assets/ref.docx`; the source text carries semantics.
2. The Chinese quartet: 宋体 body + 黑体 headings + `eastAsia` font attributes + 2-character first-line indent.
3. The table triplet: 100 % width + shaded bold centred header + repeating header row.
4. Captions: centred, one size smaller, grey, **not italic**.
5. CJK/Latin mixing: 宋体 for Chinese, Times New Roman for digits and Latin.
6. Before delivery: open in real Word and look at the rendered pages. Never trust "it read back fine".

## ⚠️ Known limitations

- The TOC is a Word field; if it is not refreshed on first open, select all and press F9 (the document sets
  `updateFields`, so it usually refreshes itself).
- Figure and table numbers are **hand-written**: after inserting or deleting a figure you must renumber
  manually (see [Contract](#contract-layout-only-never-content)).
- **Body and heading font/size live in the template**; change them with
  `python scripts/make_ref.py --body-font 楷体 --body-size 14`. The fonts in the `style` section cover tables and
  captions only.
- **Grid tables are whitespace-sensitive**: the pipe characters must line up exactly, or parsing goes wrong
  (we have hit a stray trailing `|`). Note that pandoc aligns columns by **display width** — a CJK
  character counts as two columns, so "looks aligned in a monospace editor" can still produce a broken
  (single-column) table. Verify by rendering, or align in one command:
  `python scripts/align_tables.py chapters/*.md --fix` (cell bytes are preserved; see
  [SCRIPT_HELP](docs/SCRIPT_HELP.md)).
- **Math**: inline `$...$` and display `$$…$$` survive the pipeline as native OMML (guarded by a test);
  equation numbering and math font management are out of scope.
- **Renderer-bound, not Word-bound**: see the Platform note at the top. Parsing and typesetting don't need
  any Office; the PDF export and half of the acceptance chain run through whichever renderer you pick
  (`--renderer word|libreoffice|wps`). `LibreOffice` is the portable option; `Word`/`WPS` are the
  Chinese-Office fidelity options.
- `--check` also flags pages that are legitimately sparse: a heading alone before a large table still
  needs `--max-empty N`. Signature / seal / "no further content" declaration pages are **intentionally
  sparse** and are exempted automatically.
- Snapshot baselines live in per-renderer directories (`baselines/word/` etc.) and depend on the local
  renderer version and fonts. **After switching machines or renderers, re-record with
  `snapshot.py --update --renderer <r>`**, or you will see drift everywhere. The threshold is 0.1 % (measured: exporting the
  same document twice gives 0.00 %, changing one header line gives 0.16 %).
- Quarto is not used: its 1.10.x docx output drops table bodies when captions are auto-numbered.

## 🧪 Development

```bash
pip install ruff pre-commit
pre-commit install                           # commit hook: ruff + the fast test subset
pre-commit install --hook-type pre-push      # push hook: the full suite (incl. real-Word acceptance, ~6 min)
pre-commit run --all-files                   # manual run: lint + format + the Word-free test subset
```

> **Accept on push**: the pre-push hook runs the full `python -m pytest -q` — CI has no Word, so the
> word-marked cases only ever run locally and this hook is the one automated Word gate (on Word-less
> machines the marked cases auto-skip and it costs ~2 extra minutes). A bare `pre-commit install`
> does NOT install it; you must add `--hook-type pre-push`.

> **Hosted CI runs the renderer-free half** ([ci.yml](.github/workflows/ci.yml)): ruff + the fast subset +
> the full suite (Word/WPS cases auto-skip; LibreOffice contracts run for real) + a render/validate smoke with an evidence artifact.
> The acceptance tests still drive a real Microsoft Word over COM, which no hosted runner provides —
> that part is gated locally by the pre-push hook above.

## 🗺️ Documentation map

Every piece of information lives in exactly **one** place; the other files link instead of duplicating
(the parts that can be machine-checked are enforced by `tests/test_docs_sync.py`):

| File | Owns |
|---|---|
| `README.md` (+ `.zh-CN` mirror) | The product page: what it is, quickstart, workflows, limitations — not a reference |
| `SKILL.md` | Agent entry: when to use / not, hard contract, acceptance gate, Patch schema, pitfalls |
| `BEST_PRACTICES.md` | Scenario experience: profile choice, styling recipes, debugging cases, FAQ |
| `docs/SCRIPT_HELP.md` | Per-script CLI reference (**the** single source for every option; guarded against the code by `tests/test_docs_sync.py`) |
| `docs/CONFIG.md` (+ `.zh-CN` mirror) | Every `config.json` field and every `style` key |
| `docs/TABLES.md` (+ `.zh-CN` mirror) | Table syntax, grid tables, visual control |
| `docs/VALIDATION.md` (+ `.zh-CN` mirror) | The 9 checks one by one, the manual gate, caveats |
| `docs/EDITING.md` (+ `.zh-CN` mirror) | Editing operations, Patch schema, re-typesetting |
| `docs/showcase.md` | End-to-end walkthrough of one tender: Markdown → compiled → rendered → verified evidence |

So: **this manual never lists a CLI flag table** — it shows the commands you'll actually run and points at
SCRIPT_HELP for the rest. `test_docs_sync.py` fails the commit if a script grows an option that isn't
documented there, or if SCRIPT_HELP invents one that doesn't exist.

**Repository layout**

| File | Role |
|---|---|
| `scripts/build.py` | One-command delivery: render → export PDF once → full 9-check validation → evidence (`--verify`, `--json`) |
| `scripts/render.py` | Entry point: merge md → pandoc → post.py → (optional) finalize / check |
| `scripts/renderers.py` | Renderer adapters (docx → PDF): Word / WPS via COM, LibreOffice via headless soffice — one contract, selectable per run |
| `scripts/post.py` | Post-processing: cover injection, TOC field, per-section page numbers, headers/footers, table rules, caption styling; hand-written OOXML inserted in ECMA-376 order |
| `scripts/filters/captions.lua` | pandoc Lua filter: marks table/figure captions as `TableCaption` / `FigureCaption` **at the AST level**, so `post.py` never has to guess with regexes |
| `scripts/finalize.py` | Word COM: open for acceptance (failure to open = structural error), refresh TOC field, export PDF, save back |
| `scripts/check_pdf.py` | PyMuPDF: blank-page detection (exits 1 over threshold) + renders page PNGs for review |
| `scripts/validate.py` | Unified validation entry — 9 automated checks, structured report, evidence package |
| `scripts/snapshot.py` | PDF layout snapshot regression: pixel comparison against `baselines/`, exits 1 on drift |
| `scripts/verify_evidence.py` | Re-verify an evidence package: recompute every sha256 in the `signature` manifest, exit 1 on mismatch |
| `scripts/make_previews.py` | Regenerate the examples gallery images (renders each example, picks a representative page) |
| `scripts/make_hero.py` | Compose the README hero image from committed assets (PyMuPDF only, no Word / pandoc) |
| `scripts/patch.py` | Agent-friendly Patch API — declarative operations, dry-run, hash precondition, assessment |
| `scripts/edit.py` | Edit an existing docx: replace / insert / delete / table cells / headers and footers |
| `scripts/distill.py` | Distill a template docx into a suggested `config.json` (page setup, fonts, headers, footers) |
| `scripts/make_ref.py` | Rebuild `assets/ref.docx` (use when changing fonts / sizes / spacing) |
| `scripts/align_tables.py` | Normalize Markdown source table alignment (pure text reflow, never changes cell content) |
| `scripts/policy.py` | Acceptance-policy model library (four severity levels + renderer matrix); wired into the validate exit code via `--acceptance-mode` (contract layer only — core checks stay hard gates) |
| `scripts/_shared.py` | Shared primitives: language word lists (fonts / captions / TOC wording), SHA256, display width, UTF-8 stdio |
| `scripts/_ooxml.py` | OOXML ordered-insertion primitives (ECMA-376 element order tables, single implementation) |
| `scripts/_docx_edit.py` | docx editing primitives + structured errors (shared by `edit.py` and `patch.py`) |
| `scripts/_version.py` | Single source of the tool version |
| `scripts/_verify.py` | verify capability pure-logic core (CheckResult + status constants, TOC field count, profile→assertion enforcement); re-exported by `validate.py` |
| `scripts/_visual_diff.py` | visual-diff pure-logic core (`diff_ratio`, page sampling, `compute_visual_diff`); shared by `validate.py` and `snapshot.py` (single implementation, no sys.path hack) |
| `scripts/_evidence.py` | Evidence/Manifest pure-logic core (report skeleton `_new_report` + pandoc provenance, `_tally`, `report.json`/signature writers, explicit `build_manifest`); re-exported by `validate.py` |
| `scripts/_compile.py` | compile capability pure-logic helpers (`_should_prompt`, `_outside_code_fences`, `_build_pandoc_cmd` — returns an assertable command list); re-exported by `render.py` |
| `scripts/_mutate.py` | mutate capability pure-logic core (declarative Patch engine: schema check, preconditions, 7 `op(doc, spec) -> MutationResult` primitives, assess/dry_run/apply/validate orchestration + shared edit helpers); `patch.py`/`edit.py` re-export and degrade `MutationResult` back to `tuple[bool, str]` |
| `profiles/*.json` | Design contracts: `formal-cn-v1` (general formal; also the tender layout — `tender-v1` was merged into it), `gongwen-v1`, `application-v1`, `neutral-en-v1` (English layout baseline) |
| `assets/ref.docx` | The Chinese typesetting template: 宋体 body, 黑体 heading ladder, table borders, caption styles, cover styles (CoverTop/…), callout styles (Lead/SmallNote) |
| `assets/sample.md` / `assets/sample_config.json` | Pinned regression fixture, not a showcase: four test files and `baselines/` all render this one document. Showcases and the out-of-box demo live in `examples/` |
| `examples/` | Runnable examples: tender, official document (gongwen), application form, meeting minutes, business analysis report, contract, table styling (see `examples/README.md`) |
| `docs/` | `SCRIPT_HELP.md` (CLI reference, **Chinese-only**), `CONFIG.md` (config fields), `TABLES.md` (tables), `VALIDATION.md` (9 checks), `EDITING.md` (editing + Patch) — the latter four each with a `.zh-CN` mirror |
| `baselines/` | Snapshot baselines (per-renderer dirs, e.g. baselines/word/) |
| `tests/` | Layered pytest suite (L1–L4): layout rules, caption recognition, table features, exit codes, snapshot logic, the layout-only contract, cross-run editing (`test_edit.py`), template reuse and distillation (`test_distill.py`), the 9-check validator (`test_validate.py`), the Patch API (`test_patch.py`), version consistency and page-number/baseline pure functions (`test_version.py` / `test_validate_units.py`), Renderer abstraction guard (`test_renderer.py`: adapter contract + PDF-derived checks are renderer-agnostic; `test_renderer_contract.py`: 抽象契约 + 超时/并发集成), Acceptance policy model (`test_policy.py`: 四级严重度语义 + 属性反查 + renderer 矩阵), dependency-boundary guard (`test_module_boundaries.py`: core `_*.py` must never import a CLI facade), docs-vs-code sync guard (`test_docs_sync.py`: CLI options ↔ SCRIPT_HELP both ways, single-source key tables, EN/ZH mirror structure, internal anchors, SKILL.md front-matter YAML) |
| `CHANGELOG.md` | Version history and the reasoning behind each fix |

## 📜 License

MIT — see [LICENSE](LICENSE).
