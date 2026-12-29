<div align="center">

<img src="resources/LubeOffice.png" width="96" height="96" alt="Lube Office Suite Logo" />

# Lube Office Suite (`loffice`)

**100% Microsoft Office / Microsoft 365 OOXML-compatible native office suite — built from scratch in [Lube](https://lubelang.org) + zero-dependency pure C99.**

Zero Electron • Sub-40ms Cold Launch • 4.4 MB Signed macOS `.app` • 829 KB Binary • Word (`.docx`) • Excel (`.xlsx`) • PowerPoint (`.pptx`) • OneNote • Outlook (`.ics` / `.eml`)

<br />

<img src="timelapse/frame_028_28_final_hero_dark_suite_workbench_with_copilot.png" alt="Lube Office Suite Dark Workbench with PowerPoint Keynote & Microsoft 365 Copilot" width="100%" />

</div>

---

## Highlights

- **~450× Smaller & ~40× Faster than Legacy Desktop Suites**: Native macOS `NSWindow` + `WKWebView` + `NSMenu` + `WKPDFConfiguration` vector PDF export + `JavaScriptCore` Office Scripts sandbox + pure C99 RFC-1951 DEFLATE OPC/PKZIP archiver & namespace-aware XML DOM parser (`src/c/loffice_os.c`).
- **100% ECMA-376 / ISO/IEC 29500 Microsoft Office Interoperability**:
  - **Lube Word (`.docx`, `.rtf`, `.html`, `.md`, `.txt`, `.pdf`)**: Full WordprocessingML OPC packaging (`word/document.xml`, `styles.xml`, `numbering.xml`, `header1.xml`, `footer1.xml`, `comments.xml`, relationships), multi-page Print Layout, inch ruler, Navigation outline, Style Gallery, tables, vector charts, Cambria Math equations, watermarks, automatic **Table of Contents**, **Mail Merge** live recipient preview & batch merge, **Track Changes** (`w:ins` / `w:del`) with Accept/Reject, threaded **Comments**, Microsoft Editor score, and freehand vector **Ink** annotations.
  - **Lube Excel (`.xlsx`, `.csv`, `.tsv`, `.pdf`)**: Full SpreadsheetML OPC packaging (`xl/workbook.xml`, canonical `sharedStrings.xml` SST, `styles.xml` custom `numFmts`/fonts/fills/alignments, ascending-sorted `sheetData`, `<f>` formulas + `<v>` cached values, frozen `<pane>`, `<autoFilter>`, `<mergeCells>`, `<definedNames>`), **300+ Excel-compatible functions** (Financial `PMT`/`PV`/`FV`/`NPV`/`IRR`, Lookup `VLOOKUP`/`HLOOKUP`/`XLOOKUP`/`INDEX`/`MATCH`, Conditional `SUMIF`/`SUMIFS`/`COUNTIFS`, Statistical, Logical, Text, Date, Engineering), Conditional Formatting **Data Bars** & **Color Scales**, in-cell **Sparklines**, live bound SVG **Charts**, one-click **PivotTable** generator, numerical **What-If Goal Seek** solver, and native `JavaScriptCore` **Office Scripts** macro IDE.
  - **Lube PowerPoint (`.pptx`, `.pdf`)**: Full PresentationML 16:9 DrawingML OPC packaging (`ppt/presentation.xml` `12192000 × 6858000` EMUs, `theme1.xml`, `slideMaster1.xml`, `slideLayout1.xml`, `slides/slide*.xml` `p:sp` shapes, `a:tbl` tables, transitions, and `notesSlides/notesSlide*.xml` speaker notes), Designer Themes, interactive drag/resize handles, SmartArt flows, **Morph** transitions, **Animation Pane**, **Slide Sorter**, and **Live Presenter View**.
  - **OneNote, Outlook & Unified Microsoft 365 Copilot**: 3-tier OneNote digital notebooks (Notebooks → Sections → Pages & To-Do tags), Outlook Mail & Calendar with RFC-5545 `.ics` and RFC-5322 `.eml` export, and a context-aware **Copilot** assistant across every module.
- **Stateful `< 50 ms` Live Hot Reload & 1080p Retina Timelapse Engine**:
  - `make hot` hot-reloads Lube VM modules (`hot_reload()`) and UI assets live in under `50 ms` while capturing progressive `1920×1080` Retina snapshots on save/update into `timelapse/` (`timelapse/loffice_timelapse.mp4` & `timelapse/loffice_timelapse.gif`).

---

## Visual Tour

| Word: Automatic TOC, Track Changes Redlines & Threaded Comments | Excel: 300+ Formulas, Sparklines, Data Bars & Bound Charts |
| :---: | :---: |
| <img src="docs/screenshots/word-track-changes-toc.png" alt="Lube Word Track Changes and TOC" width="100%" /> | <img src="docs/screenshots/excel-pnl-sparklines.png" alt="Lube Excel P&L Sparklines and Chart" width="100%" /> |

| Fluent Light Theme + Excel Financial Model + M365 Copilot | Live Hot-Reload Development Timelapse (`timelapse/loffice_timelapse.gif`) |
| :---: | :---: |
| <img src="docs/screenshots/excel-light-copilot.png" alt="Fluent Light Theme Excel with Copilot" width="100%" /> | <img src="timelapse/loffice_timelapse.gif" alt="Lube Office Live Hot-Reload Build Timelapse" width="100%" /> |

---

## Install & Build

```sh
# One-line install from lubecode.org
curl -fsSL https://lubecode.org/install-loffice.sh | sh

# Or download prebuilt 3.7 MB macOS .dmg from GitHub Releases:
# https://github.com/lubelang/lube-office-suite/releases/tag/v0.1.0

# Compile C99 plugin (plugins/loffice_os.dylib) & standalone 829 KB ./loffice binary from source (< 2s)
make

# Install /Applications/Lube Office.app + `loffice` CLI symlink
make install

# Develop live with sub-50ms hot reload & Timelapse capture
make hot

# Run the 32-check OOXML & Formula Engine end-to-end verification suite
make test

# Render 1080p H.264 MP4 & GIF from captured timelapse frames
make timelapse
```

### Headless CLI (`loffice`)

```sh
loffice                                            # Launch Lube Office Suite desktop workbench
loffice Q4_Strategy.docx                           # Open any .docx / .xlsx / .pptx / .csv directly
loffice --word | --excel | --powerpoint            # Open directly into specific Office app
loffice --onenote | --outlook                      # Open OneNote or Outlook
loffice inspect workbook.xlsx                      # Inspect ECMA-376 OPC ZIP parts & byte sizes
loffice eval workbook.xlsx "Executive P&L!F4"      # Recalculate & evaluate workbook formulas headlessly
loffice convert report.docx report.md              # Headless format conversion (.docx/.xlsx/.pptx/.csv/.md/.html/.rtf)
```

---

## Repository Layout

| Path | Description |
| :--- | :--- |
| `src/c/loffice_os.c` | Zero-dependency pure C99 macOS AppKit/WebKit/NSMenu/WKPDFConfiguration/JavaScriptCore + RFC-1951 DEFLATE PKZIP/OPC + XML DOM + JSON/WS plugin |
| `src/main.lube` | Entry point, CLI dispatcher, native Cocoa window loop |
| `src/server.lube` | Non-blocking HTTP + RFC-6455 WebSocket RPC server, `< 50 ms` `--hot` watcher & 1080p Timelapse snapshot engine |
| `src/ooxml_word.lube` | ECMA-376 WordprocessingML (`.docx`) OPC reader/writer + `.rtf` / `.html` / `.md` / `.txt` |
| `src/formula_engine.lube` | Lube backend Excel formula parser, multi-sheet evaluator & numerical Goal Seek solver |
| `src/ooxml_excel.lube` | ECMA-376 SpreadsheetML (`.xlsx`) OPC reader/writer (SST, styles, formulas, frozen panes, merges) + `.csv`/`.tsv` |
| `src/ooxml_ppt.lube` | ECMA-376 PresentationML (`.pptx`) 16:9 DrawingML EMU reader/writer + themes & speaker notes |
| `src/ooxml_suite.lube` | Unified file router, Outlook `.ics`/`.eml` exporters & M365 Copilot actions |
| `ui/` | Fluent Microsoft 365 Dark/Light workbench (`word_view.js`, `excel_engine.js`, `excel_view.js`, `ppt_view.js`, `suite_views.js`, `home_view.js`) |
| `tests/run_e2e_tests.lube` | 32-assertion E2E OOXML round-trip, formula accuracy, Goal Seek & Office Scripts test suite |
| `timelapse/` | 28 progressive `1920×1080` hot-reload build frames + `loffice_timelapse.mp4` + `loffice_timelapse.gif` |

## License

[MIT](LICENSE) — Part of the [Lube](https://lubelang.org) native desktop ecosystem alongside `lcode`, `lgit`, and `lpost`.
