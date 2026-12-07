[中文文档 (Chinese)](cross-platform.zh-CN.md)

# XML Backend: Cross-Platform Diagram Output Without Visio

`scripts/xml_backend/` generates Visio page XML directly and packages it as vsdx, with no need for Windows, Visio, or pywin32 — it runs on Linux, macOS, and Windows alike. The output is still natively editable Visio objects: connection points, endpoint gluing (`PAR(PNT())` formulas + `<Connects>`), and connector-owned text are all written per the Visio spec, so connector endpoints follow when you drag a shape.

## One authoring route, Visio as an optional finishing step
Since 2026-12 the XML backend is the **only** drawing DSL for new figures. Visio (COM) is no longer used to draw; on a Windows machine with Visio it is an optional finishing step via `visio_finish.py`:

| Step | Tool | Platform |
|---|---|---|
| Draw | `vlib.Fig` → `build_vsdx.py` / `build_docx.py` (editable vsdx + PNG, text-overflow self-check) | Any |
| Verify (optional) | `visio_finish.py --verify-only`: cached values, gluing, drag test | Windows + Visio |
| Finish (optional) | `visio_finish.py`: recalculate, export vector EMF, save from Visio, write back | Windows + Visio |
| Embed | `build_docx.py` (any platform), or `word_insert.py` / `replace_ole.py` with the EMF (Windows + Word) | — |

If the finishing step fails, delivery is unaffected: the PNG preview stays. The old COM drawing DSL (`VDraw` in `visio_lib.py`) is **deprecated**: it still works for existing scripts and emits a `DeprecationWarning`, but gets no new features. Keeping two DSLs in sync is how they drift apart.

| | Old COM DSL (`VDraw`, deprecated) | XML backend |
|---|---|---|
| Runtime environment | Windows + desktop Visio | Any platform, only Python 3.9+ and Pillow needed |
| Speed and determinism | Slower, affected by Visio version | Seconds, same input gives same output, diffable |
| Word preview | Vector EMF | High-DPI PNG; vector EMF after `visio_finish.py` |
| Formula cached values | Recalculated by Visio on the spot | Computed by the script; `visio_finish.py` recalculates |

## Usage
```bash
pip install pillow
# 1. Standalone vsdx + PNG preview
python scripts/xml_backend/build_vsdx.py assets/example_xml_flowchart.py out/

# 2. Redraw figures already embedded in a docx (source manuscript is read-only)
python scripts/xml_backend/inspect_visio_docx.py 方案.docx              # Diagnose the current state
python scripts/xml_backend/extract_vsdx.py 方案.docx work/templates     # Extract per-figure templates, printing "order → embedding suffix"
#    Write work/figspecs.py: FIGS = [(figure number, embedding suffix, generator function), ...]
python scripts/xml_backend/build_docx.py 方案.docx work/figspecs.py work/templates out.docx --preview work/png
python scripts/xml_backend/inspect_visio_docx.py out.docx               # Re-check

# 3. Tests (no Visio needed)
python -m unittest discover -s tests -v

# 4. Optional: Windows + Visio verification and finishing (requires pywin32)
python scripts/xml_backend/visio_finish.py out.docx --verify-only --report r.json
python scripts/xml_backend/visio_finish.py out.docx final.docx
#    Standalone figures from build_vsdx.py: writes out/<name>.emf next to each vsdx
python scripts/xml_backend/visio_finish.py out/
python scripts/word_insert.py 方案.docx --placeholder "{{FIG:demo-1}}" --image out/figdemo-1.emf
```

## Targeted figure replacement

Use this route when editing selected figures in an existing Word document and keeping their display frames and preview formats. It replaces selected **embedded drawings**, not selected shapes inside a VSDX. Do not run the batch Word write-back or save the delivery copy in Word for this route.

1. **Map targets from the current document.** Locate each caption and its object; resolve that object's OLE and preview relationship IDs to the actual package parts. Don't infer paths from figure numbers, numeric suffixes, or an old mapping. Check for both a reused relationship ID in its source XML and other package relationships pointing to the same part. If either part is shared, stop and use a relationship-aware replacement that isolates this object.
2. **Keep the frame.** Generate an editable VSDX and a matching preview in the original format and aspect ratio. Keep the original part names. An existing EMF target needs real EMF bytes, not a renamed PNG. If the frame or format must change, use the batch or relationship-aware route and verify pagination again. For an aligned pair of boxes, `f.conn(..., via=[])` draws one glued segment; endpoints must already share an x or y coordinate.
3. **Write a new copy.** Replace only the mapped embedding/preview pairs; copy all other ZIP member payloads unchanged, including document XML, relationships, content types, headers, footers, the TOC, and other figures. In Python, use `writestr(copy(info), payload)` when reusing entry metadata: `writestr` mutates its `ZipInfo`, which can break later CRC checks on the source archive.
4. **Verify three things independently.**
   - **Package:** Compare original and output ZIP member names and *uncompressed* bytes. The only differences allowed are the approved pairs; confirm every pair contains the intended new files. Check CRCs and validate OOXML relationships. If a validator reports an orphaned relationship, compare against the source to distinguish a pre-existing issue from a regression.
   - **Word:** Open read-only and inspect the target figures at their actual display size. Check that captions and page breaks stayed in place; when available, compare page count, figure pages, and body text from both Word-rendered PDFs. The standalone preview does not verify Word's display.
   - **Visio:** Check the shape text and endpoint glue; when desktop Visio is available, run `visio_finish.py out.docx --verify-only --report report.json` and inspect the report for glue and drag issues. Without Visio, state that drag behavior was not tested; passing a preview or XML check is not a substitute.

## Migrating from VDraw
| `VDraw` (deprecated) | XML backend (`Fig`) |
|---|---|
| `VDraw(w, h, theme=...)` | `Fig(W, H, theme=...)`; return it from a function listed in `FIGS` |
| `rect()` / `box(title, body)` / `step_box(title, body)` | `f.box(id, x, y, w, h, "title\nbody", style)`; styles `node` `key` `dark` `ext` `ok` `warn` `soft` |
| `text()` | `f.text(x, y, w, h, text, style)` |
| `lane(...)` | `f.container(id, x, y, w, h, title, dashed=True)` |
| `connect(a, cp, b, cp, via=[...])` | `f.conn(a, side, b, side, fa=, fb=, via=[...], label=...)`; sides `t` `b` `l` `r` |
| `line()` / `poly()` / `h_arrow()` / `v_arrow()` | `f.line([(x1, y1), (x2, y2), ...], arrow='end')` |
| `legend()` | `f.legend(x, y, [(label, dashed, color), ...])` |
| `check()` | `f.check()` (text overflow) + `f.glue_report()`; build scripts run `check()` for you |
| `export_all("out/Fig N1")` | `build_vsdx.py figspecs.py out/`, then `visio_finish.py out/` for EMF |
| `oval()` | `f.ellipse(id, x, y, w, h, text, style)`; also `f.diamond(...)` for decisions and `f.cylinder(...)` for databases / storage |
| `reroute()`, `merge_texts()` | No equivalent: `Fig` writes connector geometry and text in place, so neither step is needed |


## Themes
A theme changes only colors, never semantic roles, layout, font sizes, or connector rules; themes are defined in `XML_PALETTES` in `scripts/theme.py`, sharing a registry (`THEMES` in `theme.py`) with the COM themes, so the same name means the same thing on both routes. The default is `tech-cn`; omitting the theme leaves the appearance unchanged.

| Theme | Suited for | Primary color |
|---|---|---|
| `tech-cn` (default) | Chinese engineering documents | Dark blue #1F3864 |
| `mono` | Strict black-and-white printing | All grayscale; ok/warn distinguished only by fill darkness |

```python
f = Fig(150, 70, theme="mono")   # Single figure (black-and-white printing)
```
```bash
python scripts/xml_backend/build_docx.py 方案.docx work/figspecs.py work/templates out.docx --theme mono
VISIO_THEME=mono python scripts/xml_backend/build_vsdx.py assets/example_xml_flowchart.py out/   # Environment variable also works
```
Use only one theme per document (see `visio-style-rules.md` §6). ok/warn are semantic colors, identical across themes except mono; every theme's text/fill contrast is ≥ 4.5:1 (see the contrast tests in `tests/test_xml_backend.py`).

## Files
- `vlib.py`: drawing DSL (box / ellipse / diamond / cylinder / text / container / line / conn / legend), outputs Visio page XML and PNG previews; units mm, origin at top-left, Y downward.
- `vsdxpkg.py`: template directory + new page1.xml → vsdx, resizing the page to the figure dimensions.
- `extract_vsdx.py`: extracts all embedded vsdx files from a docx, preserving each figure's original stylesheets and window parts.
- `build_docx.py`: replaces embedded vsdx files and previews figure by figure, sets object sizes, and locks the aspect ratio.
- `build_vsdx.py`: produces a standalone vsdx directly, without going through a docx.
- `inspect_visio_docx.py`: read-only diagnostics (sizes, scaling, stretching, font sizes, unglued connectors, etc.).
- `visio_finish.py`: Windows + Visio checks of cached values, gluing, connector geometry first/last points, and automatic drag tests (checking both endpoints and geometry after dragging), plus recalculation, EMF export, save-as, and write-back.
- `assets/templates/blank_vsdx/`: blank template (single page, no shapes, author info and thumbnails removed); used automatically when the source manuscript has no corresponding embedding. Only single-page templates are supported; a multi-page template errors out directly.
- `tests/test_xml_backend.py`: smoke and regression tests (gluing, zero-width/zero-height connector geometry formulas, title bands excluded from gluing, alignment, error messages, synthetic docx round-trips, template directory cleanup).

## Fonts
The default font is chosen by operating system (`scripts/font_support.py`, shared by the COM and XML routes): Windows = Arial + Microsoft YaHei; macOS = Helvetica Neue + PingFang SC; Linux = system fonts detected via fontconfig (e.g. Noto Sans CJK). PNG previews use the same font; in Visio XML, `Font`/`AsianFont` carry the Latin/CJK font families respectively. Override with environment variables: `VISIO_FONT_LATIN` / `VISIO_FONT_CJK` (font families) and `VISIO_FONT_{LATIN,CJK}{,_BOLD}_FILE` (preview metric font files); the old variables `VISIO_KIT_FONT_R/B` (.ttc index `VISIO_KIT_FONT_INDEX`) remain compatible. If no font is found, it errors out rather than silently substituting an unrelated font.

## Known Limitations
- Ellipse and diamond have connection points only at the four side midpoints (`f=0.5`); a cylinder also accepts any `f` on its left / right side between the caps. Other values raise instead of gluing off the outline. Text space is the inscribed area (ellipse ≈ 71 %, diamond 50 %, cylinder below the cap), and `check()` measures against it.
- Whole-page redraws only; no local edits to an existing diagram, and no handling of master shapes, theme inheritance, or stencils.
- Connectors are 1-D shapes with explicit geometry rows, every geometry point written as a formula: when dragged, endpoints and the line body follow together, and middle bend points scale proportionally but do not re-route automatically (same as the COM backend's connect()).
- Cached values for complex formulas are computed by the script; when possible, verify them with `visio_finish.py --verify-only`.
- `visio_finish.py` has been regression-tested against real Visio (2026-11-19, Visio Pro + Win10): gluing checks / drag tests / cached values / EMF export / write-back all passed end to end; EMF export uses an "opaque white page frame underneath" so the figure extent equals the page (a transparent frame does not expand the export extent).

For the complete style rules and review checklist, see `visio-style-rules.md`.
