# openpyxl-drawings

[![CI](https://github.com/skrtk98/openpyxl-drawings/actions/workflows/ci.yml/badge.svg)](https://github.com/skrtk98/openpyxl-drawings/actions/workflows/ci.yml)
[![PyPI](https://img.shields.io/pypi/v/openpyxl-drawings.svg)](https://pypi.org/project/openpyxl-drawings/)
[English](README.md) | [日本語](README.ja.md)

Read shapes (auto shapes, text boxes, connectors and groups) and pictures on worksheets with openpyxl, without Pillow.

## Installation

```sh
pip install openpyxl-drawings
```

Requires Python 3.10+ and openpyxl 3.1.5 or later.

> [!NOTE]
> openpyxl-drawings relies on openpyxl internals and is tested against openpyxl 3.1.5. A future major release of openpyxl (such as 4.0) may change or remove those internals. If you need a guaranteed-compatible openpyxl, pin `openpyxl<4` in your project.

## Usage

Use `openpyxl_drawings.load_workbook` instead of `openpyxl.load_workbook`. Every worksheet then gains properties and methods for shapes and pictures, while cells keep the openpyxl API.

```python
from pathlib import Path

from openpyxl_drawings import load_workbook

wb = load_workbook("book.xlsx")
ws = wb["Sheet1"]

# Shapes
for shape in ws.iter_drawings():  # every shape including group members (depth first)
    print(shape.name, shape.kind, shape.anchor.start.coordinate, shape.text)

box = ws.get_drawing("TextBox 1")  # by name (raises KeyError if missing)
print(box.html)  # text with inline styles (HTML)

# Pictures
out = Path("images")
out.mkdir(exist_ok=True)
for i, image in enumerate(ws.images, start=1):
    if image.part is None:  # linked picture (image.link) or missing part
        continue
    image.save(out / f"image_{i}.{image.format}")
```

### Shapes

| API | Description |
|---|---|
| `ws.drawings` | Top-level shapes as a tuple (document order) |
| `ws.iter_drawings()` | Every shape, including those inside groups |
| `ws.get_drawing(name)` | First shape with this name |
| `DrawingShape.children` / `.walk()` | Group members / the shape and its descendants |

`DrawingShape` main attributes: `id`, `name`, `kind` (`shape` / `text_box` / `connector` / `group`), `text`, `html`, `anchor`, `transform`, `fill`, `line`, `geometry`, `hidden`, `description`.

`text` joins paragraphs with newlines, keeping line breaks (`a:br`) and the text of fields (`a:fld`) inside a paragraph. It is `None` when the shape has no text body (`txBody`).

`html` is the same text as an HTML fragment with inline styles. Paragraph alignment (`a:pPr/@algn`) becomes `<p style="text-align: ...">`, run properties (`a:rPr` and the paragraph default `a:pPr/a:defRPr`) become `<span style="...">`, and `a:br` becomes `<br>`. Text is HTML-escaped.

Supported styles: font size (`sz`), bold (`b`), italic (`i`), underline (`u`), strike (`strike`), superscript/subscript (`baseline`), font family (`a:latin` / `a:ea` / `a:cs`), and sRGB/system colors (`srgbClr` / `sysClr`). The `a:latin` / `a:ea` / `a:cs` fonts are listed in `font-family` in that order as candidates (an approximation: CSS cannot choose a font per script).

```html
<p style="text-align: center"><span style="font-size: 18pt; font-weight: bold; color: #FF0000">Hello</span><br>World</p>
```

A paragraph containing whitespace that HTML would collapse (repeated or leading/trailing spaces, or newlines inside `a:t`) gets `white-space: pre-wrap`; an empty paragraph becomes `<p><br></p>`.

Only properties set directly on the shape are read: theme colors (`schemeClr`), theme font references (such as `+mn-lt`), inherited list/placeholder styles and color modifiers such as alpha are not resolved. `html` is `None` when there is no text body.

### Pictures

| API | Description |
|---|---|
| `ws.images` | Every picture, including those inside groups, as a tuple (document order) |
| `ws.iter_images()` | Iterator over the same pictures |
| `ws.get_image(name)` | First picture with this name |
| `SheetImage.save(path)` | Writes the embedded image unchanged to a file |

`SheetImage` main attributes: `id`, `name`, `description` (alt text), `title`, `hidden`, `anchor`, `transform`, `crop`, `group` (nearest group name), `part`, `svg_part`, `link`, `data`, `format`.

`ImagePart` is an image file stored in the package (`path`, `content_type`, `data`, `filename`, `extension`, `format`). Pictures that show the same file share one `ImagePart`. For SVG images, `part` is the PNG fallback stored by Excel and `svg_part` is the SVG itself.

Compared with openpyxl's own `ws._images`, these pictures are also read:

- Pictures when Pillow is not installed (openpyxl drops all of them)
- WMF and formats Pillow cannot open (such as EMF)
- The second and later pictures in a group (openpyxl reads only one picture per group)
- Pictures in drawing parts that openpyxl fails to parse

### Common

All lengths are in EMU (914400 EMU = 1 inch), and `CellMarker.row` / `column` are 1-based like `Cell`. Shapes and pictures inside a group share the group's `anchor`. The package version is available as `openpyxl_drawings.__version__`.

## Limitations

- Read-only. openpyxl does not write shapes, so `wb.save()` drops them. Whether pictures survive a save follows openpyxl itself (Pillow availability, etc.).
- `read_only=True` is not supported. The argument is accepted for drop-in compatibility with `openpyxl.load_workbook`, but passing `True` raises `ValueError`.
- Charts are out of scope (read them with openpyxl's `ws._charts`).
- Shape `fill` / `line` contain only values set directly on the shape; theme styles (`xdr:style`) are not resolved. Likewise, `html` does not resolve theme colors (`schemeClr`), theme font references or color modifiers such as alpha.
- Pictures cover only `xdr:pic`. Shape fill images, in-cell images (`IMAGE` function or placed in a cell), background images, header/footer images and images on chart sheets are not included.
- Images are not converted (no format conversion or crop applied). `data` is the stored bytes unchanged.

## Development

Tests, lint and type checks run with [uv](https://docs.astral.sh/uv/):

```sh
uv sync
uv run pytest
uv run ruff check .
uv run ruff format --check .
uv run mypy
```

Releases are made with the [GitHub CLI](https://cli.github.com/). Commit messages follow [Conventional Commits](https://www.conventionalcommits.org/). To release version `X.Y.Z`:

```sh
uv version --bump minor   # or patch / major; updates pyproject.toml and uv.lock
git commit -am "chore: release vX.Y.Z"
git push
gh release create "vX.Y.Z" --title "vX.Y.Z" --generate-notes
```

Publishing the GitHub Release starts `publish.yml`, which checks that the tag matches `uv version --short`, runs tests and lint, builds the distributions and publishes them to PyPI through Trusted Publishing.

## License

MIT
