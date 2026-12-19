# pptx-cli

**Minimal, token-efficient CLI for AI agents to write and faithfully render PowerPoint (`.pptx`) files to PNG/HTML — without Microsoft Office or LibreOffice.**

[![CI](https://github.com/Hana1015/pptx-cli/actions/workflows/ci.yml/badge.svg)](https://github.com/Hana1015/pptx-cli/actions/workflows/ci.yml)
[![License: GPL-3.0](https://img.shields.io/badge/License-GPLv3-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: lxml only](https://img.shields.io/badge/runtime%20deps-1%20(lxml)-brightgreen.svg)](pyproject.toml)
[![No Office Required](https://img.shields.io/badge/Office%20%2F%20LibreOffice-not%20required-success.svg)](#rendering-architecture)

```bash
uvx --from git+https://github.com/Hana1015/pptx-cli.git pptx-cli render deck.pptx -s 1-4 -o renders/
```

Inspired by the minimalism of [Microsoft Freehand](https://www.microsoft.com/en-us/research/) and built to close the visual fidelity gaps of standalone CLI renderers such as [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI), `pptx-cli` intentionally keeps its interface tiny: **6 top-level commands**, a **~20-line `--help`**, **1 runtime dependency (`lxml`)**, and a deterministic cross-platform HTML/SVG/MathML/PNG renderer powered by any installed Chrome, Edge, or Chromium binary.

| Capability | `pptx-cli` | OfficeCLI (`--render html`) | `python-pptx` + LibreOffice |
| :--- | :---: | :---: | :---: |
| Office / LibreOffice required | **No** | No | Yes (LibreOffice) |
| Runtime dependencies | **1 (`lxml`)** | Single binary | Python + heavy suite |
| 187 ECMA-376 preset shapes (e.g., rotated `leftBracket`) | **Exact formula engine** | Partial (brackets close as boxes) | High |
| 4-level Master/Layout/Slide placeholder cascade (`sldNum`) | **Attribute-merged** | Partial (`idx` mismatch shifts) | High |
| Layout-level `<p:clrMapOvr>` dark-mode inversion | **Yes** | No | High |
| Inline OMML math equations | **Native HTML5 MathML** | Partial | Medium |
| Embedded `scatterChart` dots vs. lines | **Scatter dots** | Draws lines | High |
| Agent token overhead (`--help` / batch `patch`) | **Minimal (6 commands)** | Large surface area | Script-per-edit |

---

## Visual Comparison: OfficeCLI vs `pptx-cli` (5 Synthetic Benchmarks)

Both sides below were rendered **100% standalone (no Microsoft Office, no LibreOffice)** from the exact same domain-neutral synthetic `.pptx` decks in [`examples/decks/`](examples/decks/) (generated via `uv run python examples/generate_examples.py`):
- **Left:** `officecli v1.0.165` (`view <deck> screenshot --render html --page 1 --screenshot-width 1280 --screenshot-height 720`)
- **Right:** `pptx-cli` (`render <deck> -s 1 -w 1280`)

### 01. Rotated `leftBracket`, `srcRect` Crop, Built-in Table Grid & Inherited `sldNum`
Stresses open curved preset geometry (`leftBracket` rotated 270°), image `<a:srcRect>` cropping, built-in *Table Grid* style (`{5940675A-B579-460E-94D1-54222C63F5DA}`), rotated y-axis mask, and 3-level `sldNum` placeholder inheritance where `layout idx="12"` differs from `master idx="4"`.
- **OfficeCLI:** Draws all three `leftBracket` shapes as **closed rectangular boxes** and misaligns slide number `1` far to the left.
- **`pptx-cli`:** Draws crisp **open curved brackets**, exact cropped legend, clean 1 pt table grid, and right-aligned slide number `1` in the bottom-right corner.

| OfficeCLI v1.0.165 (`--render html`) | `pptx-cli` |
| :---: | :---: |
| ![01 OfficeCLI](docs/comparisons/01_officecli.png) | ![01 pptx-cli](docs/comparisons/01_pptx_cli.png) |

### 02. Table Style Cascade (Omitted `tableStyleId` vs Medium Style 2) & Merged Cells
Stresses `ppt/tableStyles.xml` `def` handling when `<a:tableStyleId>` is omitted alongside an explicit *Medium Style 2 – Accent 1* table using `gridSpan="2"` and `rowSpan="2"`.
- **OfficeCLI:** Misaligns the inherited slide number `1` to the left.
- **`pptx-cli`:** Preserves bold black headers on white fill when `tableStyleId` is omitted, renders the merged Accent 1 table cleanly, and aligns slide number `1` flush bottom-right.

| OfficeCLI v1.0.165 (`--render html`) | `pptx-cli` |
| :---: | :---: |
| ![02 OfficeCLI](docs/comparisons/02_officecli.png) | ![02 pptx-cli](docs/comparisons/02_pptx_cli.png) |

### 03. Flowchart, Flipped Zero-Width Connectors & Inline OMML Math
Stresses preset flowchart shapes (`roundRect`, `chevron`, `flowChartDecision`), `p:style/a:fontRef` white text on dark filled shapes, zero-width vertical (`flipV="1"`) and diagonal (`flipH="1" flipV="1"`) dashed connectors, `<a:highlight>` callout text, and inline OMML equations (`<a14:m><m:oMath>`) inside `<mc:AlternateContent>`.
- **OfficeCLI:** Diagonal dashed connector renders without correct flip/arrowhead orientation, chevron label wraps awkwardly, and slide number `1` is shifted left.
- **`pptx-cli`:** Renders sharp arrowheads in every direction, crisp highlighted header text, native HTML5 MathML equation (`S = (a₁ − b₁)/(a₁ + b₁), σ = √(x² + y²)`) with zero JS, and bottom-right slide number `1`.

| OfficeCLI v1.0.165 (`--render html`) | `pptx-cli` |
| :---: | :---: |
| ![03 OfficeCLI](docs/comparisons/03_officecli.png) | ![03 pptx-cli](docs/comparisons/03_pptx_cli.png) |

### 04. Native OOXML 4-Chart Dashboard
Stresses embedded `<c:chart>` XML parts (`pieChart` with custom `<c:dPt>` slice colors and percent labels, clustered `barChart`, multi-series `lineChart`, and `scatterChart`) on a single slide.
- **OfficeCLI:** Renders `scatterChart` as **connected lines instead of scatter points**, draws tiny pie labels, and misaligns slide number `1`.
- **`pptx-cli`:** Renders true scatter dots on numeric X/Y axes, legible pie slice percentages with legend, clean bars and lines with markers, and right-aligned slide number `1`.

| OfficeCLI v1.0.165 (`--render html`) | `pptx-cli` |
| :---: | :---: |
| ![04 OfficeCLI](docs/comparisons/04_officecli.png) | ![04 pptx-cli](docs/comparisons/04_pptx_cli.png) |

### 05. Dark Layout `clrMapOvr`, Scaled `<p:grpSp>`, `custGeom` & Preset-Clipped Images
Stresses layout-level `<p:clrMapOvr>` dark-mode inversion (`bg1=dk1`, `tx1=lt1`, `hlink=accent4`), linear gradient background, `star5` / `hexagon` preset-clipped images, `<a:custGeom>` shield shape, `1.32x` scaled `<p:grpSp>`, and nested `buAutoNum` lists with counter reset.
- **OfficeCLI:** **Ignores layout `<p:clrMapOvr>`**, leaving the title, numbered list, and slide number as **dark text on a dark navy background**, and renders the hyperlink in default blue instead of overridden amber.
- **`pptx-cli`:** Applies the full `master -> layout -> slide` color map cascade cleanly with crisp white text, amber overridden hyperlink, accurate nested list counters (`1.`, `a.`, `b.`, `2.`), clipped images, custom shield geometry, and scaled group transforms.

| OfficeCLI v1.0.165 (`--render html`) | `pptx-cli` |
| :---: | :---: |
| ![05 OfficeCLI](docs/comparisons/05_officecli.png) | ![05 pptx-cli](docs/comparisons/05_pptx_cli.png) |

> **Real-world verification:** Beyond these 5 synthetic benchmarks, `pptx-cli` has also been audited against 11 real-world decks (**345 slides total**) with **0 crashes and 0 missing text elements**.

---

## Rendering Architecture

Every slide is compiled to self-contained HTML5 + inline SVG at exact 96 DPI CSS coordinates (`1 pt = 1.3333 CSS px`) and captured via headless Chromium CDP (single browser launch for batch renders, with automatic `--screenshot` fallback):

- **Full ECMA-376 Geometry Engine** — bundles all **187 canonical preset shapes** (`presetShapeDefinitions.xml.gz`) and evaluates all 17 DrawingML guide formula operations (`*/`, `+-`, `+/`, `?:`, `abs`, `at2`, `cat2`, `cos`, `sin`, `tan`, `sat2`, `max`, `min`, `mod`, `pin`, `sqrt`, `val`), custom `<a:custGeom>` paths, exact radial-to-parametric elliptical `arcTo` conversion, path-level `fill`/`stroke` flags, dash patterns, and arrowheads. Zero-width/zero-height connectors are padded automatically so lines and arrows are never clipped.
- **4-Level OOXML Inheritance Cascade** — merges `xfrm`, `bodyPr`, `pPr`, and `rPr` **attribute-by-attribute** across `defaultTextStyle -> master txStyles -> p:style/a:fontRef -> table txStyle -> master/layout/slide lstStyle -> para defRPr -> run rPr`, matching typed master placeholders by `type` first so mismatched layout/master `idx` values still inherit alignment, vertical anchor, font size, and font family accurately.
- **DrawingML Color & Theme Engine** — resolves `srgbClr`, `schemeClr` (with 3-level `master -> layout -> slide` `clrMapOvr`), `prstClr`, `sysClr`, `scrgbClr`, `hslClr`, and color transforms (`tint`, `shade`, `lumMod`, `lumOff`, `satMod`, `satOff`, `hueMod`, `hueOff`, `alpha`, `alphaMod`, `alphaOff`, `comp`, `inv`, `gray`), plus theme font aliases (`+mj-*`, `+mn-*`) including CJK script mappings.
- **Table Styles & Built-in Catalog** — parses `ppt/tableStyles.xml` (`fillRef`, `lnRef`, `tcStyle`, `tcTxStyle`) and includes built-in PowerPoint style GUIDs (*No Style No Grid*, *No Style Table Grid*, Light 1–3, Medium 1–2, Dark 1–2). Omitted `<a:tableStyleId>` never inherits `<a:tblStyleLst def="...">`.
- **Media, Cropping, Vector Metafiles, and Groups** — base64-inlines PNG/JPEG/GIF/SVG/WebP images (preferring `<asvg:svgBlip>` when present), converts `.emf`/`.wmf` metafiles via built-in Windows GDI+ (or `magick`/`inkscape`/`convert` on macOS/Linux), applies exact `<a:srcRect>` cropping, arbitrary `<a:prstGeom>` clip paths, opacity, borders, and recursively transforms `<p:grpSp>` child coordinate spaces.
- **Charts & Math** — renders embedded OOXML charts (`barChart`, `pieChart`, `doughnutChart`, `lineChart`, `areaChart`, `scatterChart`) to inline SVG and converts OMML equations (`<a14:m>` / `<m:oMath>` / `<m:oMathPara>`) to native HTML5 MathML with zero JS dependencies.
- **Text Fidelity & Slide Ordering** — supports text highlights (`<a:highlight>`), text outlines (`<a:rPr><a:ln>`), hyperlinks (`<a:hlinkClick>`), `<a:noFill/>` runs, `<a:tab/>`, percentage paragraph spacing, `lnSpcReduction`, and nested `buAutoNum` resets. Follows `<p:sldIdLst>` order and resolves `<a:fld type="slidenum">` using `firstSlideNum + slide_index - 1`.

---

## Requirements

- **Python >= 3.11** (managed cleanly with [`uv`](https://docs.astral.sh/uv/))
- **Single runtime dependency:** `lxml`
- **For PNG output:** any Chromium-based browser (Google Chrome, Microsoft Edge, or Chromium). Pass `--browser PATH` or set `PPTX_CLI_BROWSER` if not in a standard location. `--html` output requires no browser.

---

## Installation

```bash
# Run directly with uv from GitHub
uvx --from git+https://github.com/Hana1015/pptx-cli.git pptx-cli --help

# Or install globally as a tool
uv tool install git+https://github.com/Hana1015/pptx-cli.git

# Or clone locally for development
git clone https://github.com/Hana1015/pptx-cli.git
cd pptx-cli
uv sync
uv run pytest
```

---

## CLI Reference

```text
pptx-cli — minimal PPTX writer and standalone near-faithful renderer

Usage:
  pptx-cli create  <file.pptx> [--ratio 16:9|4:3]
  pptx-cli inspect <file.pptx> [slide] [--json]
  pptx-cli render  <file.pptx> [-s SPEC] [-o PATH] [-w PX] [--grid [COLS]] [--html]
  pptx-cli slide   <file.pptx> <add|clone|delete|move> ...
  pptx-cli edit    <file.pptx> <add-text|add-shape|add-image|add-table|set-text|set-pos|delete|patch> ...
  pptx-cli xml     <file.pptx> <list|get|set|xpath> ...
```

### Common Examples

```bash
# Create a blank 16:9 deck
pptx-cli create deck.pptx --ratio 16:9

# Add text, a rotated bracket, a cropped image, and a table
pptx-cli edit deck.pptx add-text 1 --text "Results" --x 0.5in --y 0.3in --w 12in --h 0.8in --size 32 --bold --align ctr
pptx-cli edit deck.pptx add-shape 1 --preset leftBracket --x 1in --y 2in --w 0.35in --h 2.5in --rot 270
pptx-cli edit deck.pptx add-image 1 --src plot.png --x 0.5in --y 1.2in --w 6in --crop 0.05,0.05,0.05,0.05
pptx-cli edit deck.pptx add-table 1 --data '[["Region","Nodes"],["US-East","42"],["EU-West","38"]]' --x 7in --y 1.5in --w 5in --header-fill E8EEF5

# Inspect deck structure or a single slide (human table or JSON)
pptx-cli inspect deck.pptx
pptx-cli inspect deck.pptx 1 --json

# Apply multiple edits atomically in one open/save cycle
pptx-cli edit deck.pptx patch ops.json

# Direct, validated OOXML inspection and editing (shortcuts: slide3, layout2, master1, theme1, presentation)
pptx-cli xml deck.pptx list
pptx-cli xml deck.pptx xpath slide1 "//a:prstGeom[@prst='leftBracket']"
pptx-cli xml deck.pptx get slide1 > slide1.xml
pptx-cli xml deck.pptx set slide1 slide1.xml

# Manage slides (keeps presentation order and slidenum caches in sync)
pptx-cli slide deck.pptx clone 1 --after 1
pptx-cli slide deck.pptx move 2 1
pptx-cli slide deck.pptx delete 2

# Render slides to PNG (single file, directory, or contact sheet) or standalone HTML
pptx-cli render deck.pptx -s 1 -o slide1.png -w 1920
pptx-cli render deck.pptx -s 1-4 -o renders/ -w 1920
pptx-cli render deck.pptx -s 1-4 --grid 2 -o grid.png -w 1920
pptx-cli render deck.pptx -s 3 -o slide3.html --html

# Regenerate the 5 synthetic benchmark decks
uv run python examples/generate_examples.py
```

Lengths accept `in`, `pt`, `cm`, `mm`, `px`, `emu`, or `%` (bare numbers default to `in` for positions/sizes and `pt` for font/stroke sizes).

### Batch Patch Format (`edit <file> patch ops.json`)

```json
[
  { "op": "slide-clone", "slide": 1, "after": 1 },
  { "op": "set-text", "slide": 2, "target": "1", "text": "Updated Title" },
  { "op": "set-text", "slide": 2, "target": "4", "cell": [2, 2], "text": "99" },
  { "op": "set-pos", "slide": 2, "target": "1", "x": "1in", "y": "0.4in" }
]
```

Supported ops: `slide-add`, `slide-clone`, `slide-delete`, `slide-move`, `add-text`, `add-shape`, `add-image`, `add-table`, `set-text`, `set-pos`, `delete`.

---

## Project Layout

```text
examples/
├── generate_examples.py          # Reproducible generator for 5 domain-neutral benchmark decks
└── decks/                        # 01..05 benchmark .pptx files
docs/comparisons/                 # Side-by-side PNG outputs (OfficeCLI v1.0.165 vs pptx-cli)
src/pptx_cli/
├── cli.py                        # Minimal argparse CLI
├── package.py                    # Atomic ZIP/OOXML package handler
├── units.py                      # EMU conversion & slide range parser
├── writer.py                     # Authoring, inspection, patching, XML tools
├── data/
│   ├── blank_template.py         # Minimal valid 16:9 / 4:3 blank deck
│   └── presetShapeDefinitions.xml.gz  # 187 ECMA-376 preset shapes (Apache-2.0)
└── render/
    ├── colors.py                 # DrawingML color & 3-level clrMapOvr engine
    ├── inheritance.py            # 4-level Master/Layout/Slide cascade
    ├── geometry.py               # ECMA-376 formula & SVG path evaluator
    ├── table_styles.py           # tableStyles.xml + built-in Office GUIDs
    ├── charts.py                 # Embedded OOXML chart -> SVG renderer
    ├── omml.py                   # OMML math -> native HTML5 MathML converter
    ├── emf.py                    # EMF/WMF -> PNG converter (GDI+ / CLI fallback)
    ├── html_builder.py           # Slide -> HTML5 + inline SVG compiler
    └── browser.py                # Zero-dep Chromium CDP screenshot capture
```

---

## License & Acknowledgments

- **`pptx-cli`** is licensed under the **GNU General Public License v3.0 (GPL-3.0)** — see [LICENSE](LICENSE) and [NOTICE](NOTICE).
- Bundles `presetShapeDefinitions.xml` (gzipped) from [Apache POI](https://poi.apache.org/) (`REL_5_5_1`), licensed under the Apache License 2.0 (GPLv3-compatible).
- Informed by architectural lessons from [iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) and the minimalist agent-harness philosophy of Microsoft Freehand.
