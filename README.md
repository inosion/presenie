# presenie

Render PowerPoint templates with JSON or YAML data.

You design the deck in PowerPoint and type `{{ $.title }}`-style fields and repeat markers into
it. `presenie` produces the filled-in `.pptx`, repeating slides, table rows and shape groups for
every item in your data. Everything you styled survives (themes, layouts, fills, effects, charts,
notes, animations), because presenie edits the slide XML directly rather than rebuilding shapes.

![One template slide plus a JSON list of three pets becomes three filled-in slides](docs/images/how-it-works.png)

- **CLI**: a single static binary for Linux, macOS and Windows (x86_64 and arm64)
- **PowerPoint add-in**: PowerPoint for Windows, Mac and the web (Microsoft 365). It runs locally
  in WebAssembly, and nothing is uploaded.
- **Agent skill**: lets Claude Code and other agents drive presenie ([`skills/presenie`](skills/presenie/SKILL.md))

## Install

```bash
curl -fsSL https://inosion.github.io/presenie/install.sh | sh          # Linux / macOS
irm https://inosion.github.io/presenie/install.ps1 | iex               # Windows PowerShell
```

Or download an archive from [Releases](https://github.com/inosion/presenie/releases). Each one
ships a `.sha256`. Or build from source with `cargo install --path crates/presenie-cli`.

## Use

```bash
presenie inspect deck.pptx                    # which fields and repeats the template has (--json for scripts)
presenie merge -t deck.pptx -d data.yaml -o out.pptx --report text
presenie check out.pptx                       # validate: exit 2 lists anything PowerPoint would "repair"
presenie resize -i old-4x3.pptx -o wide.pptx --size 16:9
```

`merge` options: `--strict` (fail on any missing value), `--report json`, `-d -` (stdin),
`--format json|yaml`, `--assets DIR` (base for image paths), `--offline` (no image downloads).

## Template syntax

Type these into the slides in PowerPoint:

| Where | Write | Effect |
|---|---|---|
| any text, notes | `{{ $.company.name }}` | value from the data root ([JSONPath, RFC 9535](https://www.rfc-editor.org/rfc/rfc9535)) |
| any text, notes | `{{ @.name }}` / `{{ @ }}` | value from the current repeat item / the item itself |
| a text box on a slide | `{context=$.pets[*]}` | repeat **the slide** per item (the text box is removed). An empty list removes the slide |
| first cell of a table row | `{context=@.food[*]}` | repeat **the next row** per item. The table grows to fit |
| a text box inside a group | `{context=@.food[*] dir=90 gap=6pt}` | repeat **the group**. `dir`: 0 right, 90 down (default), 180 left, 270 up. `gap` in `pt`, `mm`, `cm`, `in`, `px`, `emu`. `max=N` caps it |
| a picture's alt text | `{{ @.photo }}` | replace the image with a file path, `http(s)` URL or `data:` URI. On a plain shape it becomes a picture fill |

- A field can appear several times in a paragraph and keeps the formatting of the run it starts
  in. It doesn't matter if PowerPoint split it across runs while you typed (spell-check and
  autocorrect do that).
- Values: a list of plain values renders as `a, b, c`, several matches are joined with `, `,
  `null` renders as empty, and `\n` becomes a line break. Filters such as
  `{{ $.pets[?(@.type=='dog')].name }}` work, and curly quotes are accepted.
- `$.a.0.b` is accepted as a shorthand for `$.a[0].b`.

### Example

![Close-up: {{ @.name }}, {{ @.type }} and a repeating group in the template; Big Bird, bird, seed and corn in the output](docs/images/fields.png)

On slide 2 of [`samples/sample_template1.pptx`](samples/sample_template1.pptx):
- the text box `{context=$.pets[*]}` makes one copy of the slide per pet, and is removed from
  the output;
- `{{ @.name }}` and `{{ @.type }}` take the values from the current pet;
- `{{ $.meta }}` reads from the top of the data;
- the group whose label holds `{context=@.food[*] dir=90 gap=2}` repeats downwards once per
  food, 2 pt apart;
- the table whose first cell holds `{context=@.food[*]}` gets one row per food.

```bash
presenie inspect samples/sample_template1.pptx        # lists those fields and repeats
presenie merge -t samples/sample_template1.pptx -d samples/data.json -o out/pets.pptx --strict
```

[`samples/`](samples) also has a second template and the same data as YAML (`data.yml`).

## PowerPoint add-in

The add-in is a task pane with **Home → Merge Data**. You pick this presentation (or a .pptx)
as the template, paste or choose JSON/YAML, and generate. The result opens as a new
presentation, is added to or replaces this deck's slides, or downloads.

- **Desktop, macOS**: `presenie addin install`, then restart PowerPoint.
- **PowerPoint on the web / Microsoft 365**: Home → Add-ins → More Add-ins → My Add-ins →
  *Upload My Add-in*, and choose [`manifest.xml`](https://inosion.github.io/presenie/addin/manifest.xml).
- **Whole organisation**: Microsoft 365 admin center → Settings → Integrated apps → *Upload
  custom apps* → the same manifest.
- **Windows desktop**: put the manifest in a shared-folder catalog (File → Options → Trust
  Center → Trusted Add-in Catalogs). `presenie addin install` prints the steps.

The hosted add-in is served from GitHub Pages. Office only loads add-ins over HTTPS. To host it
yourself (air-gapped or corporate), run `presenie addin serve`, which serves the bundled
add-in over HTTPS on localhost with its own certificate, and `presenie addin install --local`.
Use `presenie addin manifest --url https://your.host/presenie` to point at any other HTTPS host.

## For AI agents

`skills/presenie/SKILL.md` teaches an agent the inspect → merge `--strict --report json` →
`check` loop. In Claude Code:

```
/plugin marketplace add inosion/presenie
/plugin install presenie@presenie
```

Other agents: copy `skills/presenie` into the agent's skills folder. The file is also served at
https://inosion.github.io/presenie/SKILL.md.

## What it fixes compared with presenie 0.1 (Scala / POI)

These are the "PowerPoint found a problem with content" and lost-formatting bugs:
- Fields split across text runs were ignored, and only one field per shape was replaced.
- Cloned groups and table rows lost their styling, `dir=` was ignored, and every slide copy
  changed the shared layout.
- Duplicate shape ids, shared notes and chart parts, stale section lists and orphaned parts
  triggered PowerPoint's repair prompt. So did new parts without a content type in
  LibreOffice-made decks, and animations pointing at removed shapes.

`presenie check` tests for all of these.

## Architecture

![presenie architecture: one Rust core used by the CLI, the WebAssembly add-in and the agent skill; CI builds releases and the Pages site](docs/images/architecture.svg)

One engine, `presenie-core`, takes the template and data as bytes and returns bytes, with no
file or network access. The CLI, the add-in (through WebAssembly) and agents (through the CLI)
all use that same engine, so a template behaves the same everywhere.

## Development

```bash
cargo test                 # unit + integration tests (sample decks, rich synthetic deck, CLI)
cargo xtask wasm           # build the WebAssembly engine into addin/pkg
cargo xtask addin          # … and serve the add-in on https://localhost:3000
cargo xtask dist <target>  # release archive for a target triple
```

| crate | |
|---|---|
| `crates/presenie-core` | engine: XML DOM, OPC package, slide operations, templating, inspect, check, resize |
| `crates/presenie-cli` | the `presenie` binary (including the add-in HTTPS server) |
| `crates/presenie-wasm` | WebAssembly bindings used by the add-in |
| `xtask` | build and packaging automation |

Releases: push a `vX.Y.Z` tag. CI builds all six targets, the add-in and the skill bundle,
publishes a GitHub Release, and deploys the add-in to GitHub Pages.
