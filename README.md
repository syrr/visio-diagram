# visio-diagram

[中文文档 (Chinese)](README.zh-CN.md)

Draw editable Visio diagrams with code, and embed them in Word — instead of dragging shapes by hand.

Each figure comes out as `.vsdx` (natively editable in Visio) and `.png` (preview); on Windows with Visio you can also export `.emf` (vector, for Word / PowerPoint).

## Why use it

- **Diagrams stay editable:** connectors are glued to connection points, so endpoints follow when you move a box. No more redrawing arrows by hand.
- **It checks itself:** text-overflow self-check and arrow-alignment audit catch layout mistakes before export.
- **Word-ready:** embed by placeholder, or as a double-click-to-edit Visio OLE object.
- **No Visio needed to draw:** drawing goes through the XML backend on Linux / macOS / Windows with only Python and Pillow; Visio is used only to finish with vector EMF.

## Quick install

```bash
git clone https://github.com/syrr/visio-diagram.git
cd visio-diagram
pip install pillow           # all you need to draw (any platform)
pip install pywin32          # optional: vector EMF export and Word COM embedding on Windows + Visio
```

## Quick use

Following `assets/example_xml_flowchart.py`, write a function that returns a `Fig` and list it in `FIGS`:

```python
from vlib import Fig

def flow():
    f = Fig(150, 70)                              # canvas in mm, top-left origin
    f.box("read", 6, 8, 36, 10, "Read config")
    f.box("chk", 60, 8, 36, 10, "Validate", "key")
    f.conn("read", "r", "chk", "l", label="next")
    return f

FIGS = [("N1", "", flow)]
```

Build it (any platform; runs the text-overflow self-check):

```bash
python scripts/xml_backend/build_vsdx.py figs.py out/     # writes out/figN1.vsdx + .png
```

Optional, Windows + Visio: export vector EMF, then embed it in Word by placeholder:

```bash
python scripts/xml_backend/visio_finish.py out/
python scripts/word_insert.py proposal.docx --placeholder "{{FIG:N1}}" --image out/figN1.emf
```

The old COM drawing API `VDraw` (`scripts/visio_lib.py`) is deprecated and kept only for existing scripts; see the migration table in [cross-platform.md](references/cross-platform.md).

## Use it as an LLM agent skill

Clone it into your agent's skill directory and just ask for a diagram in plain language:

```bash
git clone https://github.com/syrr/visio-diagram.git ~/.claude/skills/visio-diagram
```

```
Use Visio to draw a three-swimlane system architecture diagram, sized 1:1 to the document column width, run the self-check, then embed it in the proposal docx
```

The agent handles the rest: environment check, column-width measurement, drawing, self-check, alignment audit, export, and Word embedding.

## Learn more

Full reference: [SKILL.md](SKILL.md) and [references/](references/) — including the cross-platform XML backend ([cross-platform.md](references/cross-platform.md)) and the pitfalls list ([pitfalls.md](references/pitfalls.md)).

Requirements: Python 3.9–3.13, `Pillow`, and a CJK font; EMF export also needs Windows + desktop Visio and `pywin32`.

## License

MIT — see [LICENSE](LICENSE).
