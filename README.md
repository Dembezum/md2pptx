# md2pptx

Convert Markdown into editable PowerPoint presentations. No mandatory YAML or
proprietary authoring software.

## Quick start

```sh
nix run . -- slides.md -o presentation.pptx
nix run . -- --theme technical slides/*.md -o presentation.pptx
```

For a fresh Git repository, run `git add .` before using the flake and `nix
flake lock` to pin dependencies.

Without Nix, install Pandoc separately, then run:

```sh
pip install .
md2pptx slides.md -o presentation.pptx
```

Mermaid additionally requires the `mmdc` executable and its working Chromium
installation.

## Markdown conventions

- H1 starts a title slide (or regular slide if it contains substantial content).
- H2 starts a content slide.
- H3 and deeper headings appear inside the current slide.
- Horizontal rules also start new slides. Put blank lines around them.
- Images use paths relative to the source Markdown file, and should occupy their own paragraph.
- Tables, lists, links, emphasis and highlighted code remain editable.
- Mermaid fenced blocks render as PNG images.
- Use a fenced notes div for speaker notes:

```markdown
::: notes
Explain the design decision here.
:::
```

## Options

| Option | Description |
| --- | --- |
| `--theme` | professional, technical, academic, minimal |
| `--ratio` | 16:9 (default) or 4:3 |
| `--template` | Empty PPTX used as the master/layout source; built-in theme styling still applies |
| `-o` | Output PPTX path |

Multiple inputs are processed in command-line order.

## Development

Based on the pythonflake template.

```sh
direnv allow
uv sync
just fmt
just check
just run slides.md -o slides.pptx
```

The Nix package is also available through `nix build` and `nix run`.

## Callouts

Use ordinary Markdown blockquotes to highlight a takeaway directly on the slide:

```markdown
> Ved en fejlet evaluering bevares den eksisterende konfiguration.

> [!IMPORTANT]
> Det er en teknisk POC – ikke en færdig platform.
```

NOTE, TIP, IMPORTANT, WARNING and CAUTION use semantic colors. A final callout
sits near the bottom when there is space; longer callouts paginate. Speaker
notes still use fenced notes divs and remain separate.

## Web editor

```sh
nix run .#web
# or in the development shell:
just web
```

Open http://127.0.0.1:8080. Edit or open Markdown, select a theme and slide
ratio, browse the live layout sketch and export a real editable PPTX using
the same conversion engine as the CLI. Save the Markdown separately.

The preview is approximate; Mermaid diagrams and final layout are rendered
on export. Image uploads and custom PPTX templates are currently CLI-only.
The server is local-only and intended for trusted Markdown, not public hosting.
Use `--port 8081` to change the port.
