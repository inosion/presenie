---
name: presenie
description: Use when asked to fill, generate or mail-merge a PowerPoint (.pptx) deck from JSON, YAML or structured data, to produce one slide per record or a table row per item from a template, to find which {{ fields }} a .pptx template expects, or when a generated .pptx makes PowerPoint say it "found a problem with content" and wants to repair it.
---

# presenie: render PowerPoint templates with data

`presenie` is a single binary for Linux, macOS and Windows. It takes a `.pptx` template whose
slides contain `{{ $.json.path }}` fields plus repeat markers, and writes a new `.pptx`. Styles,
layouts, charts, notes and animations are kept, because it edits the slide XML directly instead
of rebuilding shapes. Use it instead of hand-writing python-pptx code.

## Install (once)

```bash
command -v presenie || curl -fsSL https://inosion.github.io/presenie/install.sh | sh
# Windows: irm https://inosion.github.io/presenie/install.ps1 | iex
presenie --version
```

The installer verifies the release sha256 and puts the binary in `~/.local/bin`, or
`%LOCALAPPDATA%\presenie` on Windows. Releases: https://github.com/inosion/presenie/releases

## Workflow

1. **Discover the template's fields.** Do not guess them.
   ```bash
   presenie inspect template.pptx --json
   ```
   Each slide lists `repeat` (the slide is repeated per item) and `shapes[].placeholders`
   (the fields). Groups and tables carry `repeat.path`. Pictures carry `image`.
2. **Build data that matches.** `$.x` is read from the root. `@.x` is read from the item of the
   nearest enclosing repeat. So for `repeat: "$.pets[*]"` with a field `@.name`, the data needs
   `{"pets": [{"name": "…"}]}`.
3. **Render strictly, with a machine-readable report:**
   ```bash
   presenie merge -t template.pptx -d data.json -o out.pptx --strict --report json
   ```
   `--strict` fails on any missing value or bad path rather than leaving blanks. The JSON
   report has `output_slides`, `replacements`, `warnings` and `check_issues`.
4. **Verify before handing the file over:** `presenie check out.pptx` exits 0 when the file is
   clean. Exit code 2 lists the problems that would make PowerPoint ask to repair the file.

The data can be `.json`, `.yaml` or `.yml`, or `-` for stdin with `--format json|yaml`.
Relative image paths resolve against the data file's directory (or `--assets DIR`).

## Template syntax (typed in PowerPoint)

| Where | Write | Effect |
|---|---|---|
| any text | `{{ $.title }}` | value from the data root (JSONPath, RFC 9535) |
| any text | `{{ @.name }}`, `{{ @ }}` | value from the current repeat item / the item itself |
| text box on a slide | `{context=$.items[*]}` | slide repeated per item, text box removed. An empty list removes the slide |
| first cell of a table row | `{context=@.rows[*]}` | the **next** row repeated per item. The table grows |
| text box inside a group | `{context=@.xs[*] dir=0 gap=6pt}` | whole group repeated: `dir` 0=right, 90=down (default), 180, 270. `gap` in pt, mm, cm, in, px or emu. `max=N` caps it |
| picture alt text (or a shape's) | `{{ @.photo }}` | image replaced by a file path, an http(s) URL or a `data:` URI (png, jpeg, gif, bmp, tiff, emf, wmf) |
| speaker notes | `{{ … }}` | filled with the slide's context |

Values: strings as is. A list of scalars becomes `a, b, c`. Several matches are joined with
`, `. `null` becomes empty. A `\n` in a value becomes a line break. Filters work:
`{{ $.pets[?(@.type=='dog')].name }}`. Curly quotes from autocorrect are fine.

## Other commands

- `presenie resize -i old.pptx -o new.pptx --size 16:9`: converts a 4:3 template to widescreen
  without distorting shapes.
- `presenie addin install`: installs the PowerPoint add-in (macOS desktop). On other platforms it
  prints the steps for Windows, the web and Microsoft 365.
- `presenie clone -t in.pptx -o out.pptx`: re-saves and drops orphaned parts.

## Common mistakes

| Symptom | Fix |
|---|---|
| warning `` `{{@.x}}` matched nothing `` | The path doesn't exist in that item. Re-run `inspect` and fix the data or the path. `@` means the nearest repeat item, not the root |
| repeated slide shows root values | The slide marker must use `$…` (`{context=$.items[*]}`), and fields inside use `@.` |
| table row not repeated | The marker goes in the **first cell of the row above** the template row (usually the header) |
| group not repeated | The marker text box must be a direct member of the group |
| `{{ title }}` left in the output | Fields must start with `$` or `@` |
| image not replaced | Put `{{ … }}` in the picture's **alt text** (Format Picture → Alt Text), not in a text box |

When editing a template, put each `{context=…}` marker in its own small text box. It is removed
from the output.

More examples: [references/examples.md](references/examples.md)
