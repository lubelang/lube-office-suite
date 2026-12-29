# Lube Office Suite (`loffice`) — Architecture & ECMA-376 OOXML Design

## 1. System Architecture

`loffice` follows the zero-Electron native Lube desktop architecture used across `lcode`, `lgit`, and `lpost`:

1. **Lube Core Application (`src/*.lube`)**:
   - Single-process non-blocking TCP HTTP + RFC-6455 WebSocket RPC server (`src/server.lube`) paired with a 2–6 ms Cocoa run-loop pump (`src/main.lube`).
   - Deterministic single-owner value semantics (copy-on-write, zero GC pauses) across document trees, spreadsheet cells, and presentation slides.
   - Live self-modifying hot reload (`hot_reload()` + `ui/` millisecond `mtime_ms` polling) updating both backend `.lube` functions and frontend `.css`/`.js` views in `< 50 ms` while preserving active documents and recording `1920×1080` Retina Timelapse frames.

2. **Pure C99 Systems & Cocoa Plugin (`src/c/loffice_os.c`)**:
   - **OPC / PKZIP Reader & Writer (`zip_read`, `zip_write`, `zip_write_file`)**: Pure C99 local-header and central-directory parser/builder using system `zlib` raw DEFLATE (`-MAX_WBITS`) and `crc32`, preserving both UTF-8 XML parts (`textMap`) and binary media parts (`byteMap`).
   - **Namespace-Aware XML DOM (`xml_parse`, `xml_escape`)**: Sub-millisecond C99 recursive parser handling XML namespaces (`w:*`, `xl:*`, `a:*`, `p:*`, `r:*`), `xml:space="preserve"` whitespace retention, CDATA, and entity decoding.
   - **Office Scripts Sandbox (`script_run`)**: Executes `main(workbook)` automation scripts directly inside macOS `JavaScriptCore.framework` without Node.js.
   - **Native macOS Chrome, Snapshots & Vector PDF**: Borderless unified `NSWindow` + `WKWebView`, `NSMenu` accelerators, `NSOpenPanel`/`NSSavePanel`, `WKSnapshotConfiguration` `1920×1080` PNG Timelapse capture, and `WKPDFConfiguration` vector PDF export.

## 2. ECMA-376 Open XML Compliance Rules

- **WordprocessingML (`.docx`)**: Emits `[Content_Types].xml`, `_rels/.rels`, `docProps/core.xml`, `docProps/app.xml`, `word/document.xml`, `word/_rels/document.xml.rels`, `word/styles.xml`, `word/numbering.xml`, `word/settings.xml`, `word/header1.xml`, `word/footer1.xml`, and `word/comments.xml`. Runs preserve half-point sizes (`w:sz`), hex RGB colors, hyperlinks, and revisions (`w:ins` / `w:del`).
- **SpreadsheetML (`.xlsx`)**: Emits strictly ascending row (`<row r="...">`) and column (`<c r="A1">`) order inside `<sheetData>`, canonical `<sst>` Shared String Table indices (`t="s"`), stripped leading `=` inside `<f>` formula tags paired with pre-evaluated `<v>` values, and canonical child element ordering (`sheetViews` → `sheetFormatPr` → `cols` → `sheetData` → `autoFilter` → `mergeCells`).
- **PresentationML (`.pptx`)**: Maps `960×540` logical slide coordinates to exact DrawingML English Metric Units (`1 px = 12,700 EMU` → `12,192,000 × 6,858,000 EMU` 16:9 widescreen) across `ppt/slides/slide*.xml`, linked to `ppt/theme/theme1.xml`, `ppt/slideMasters/slideMaster1.xml`, `ppt/slideLayouts/slideLayout1.xml`, and `ppt/notesSlides/notesSlide*.xml`.
