# ppt-studio

<!-- techdou-show:begin -->

[简体中文](README.md)

![ppt-studio project illustration](.github/readme/techdou-show.webp)

<!-- techdou-show:end -->

Create, edit, and export presentations, course decks, and posters locally. The default PPTD workflow delivers an editable project directory and a PowerPoint file generated with python-pptx. Authoring, rendering, and review can run on the same machine.

## Features

- PPTD uses YAML to describe the theme, layout, elements, and positions. Each slide lives in a separate `.page` file for editing. [PPTD format](reference/pptd.md)
- The standard handoff includes a self-contained directory with the `.pptd`, `pages/`, `media/`, and referenced resources, plus a `.pptx`. Local export adds a fade transition to each slide by default.
- Start a new deck, edit an existing PPTX, rebuild slides from images, PDFs, or web references, or batch-convert handout and textbook Markdown.
- Export standalone LaTeX as editable Office math. Plotly and Kaleido render bar, line, area, pie, doughnut, scatter, radar, and bubble charts as images.
- Export slide images and an overview for visual review. The browser viewer supports slide navigation and small text edits.

## How it works

[SKILL.md](SKILL.md) is the agent entry point. The agent reviews the input, chooses a creation, editing, or reconstruction workflow, and organizes themes, slides, and media according to the [PPTD specification](reference/pptd.md). It then exports the deck and checks the result. Supplied design systems and templates guide the layout, and edits stay within the requested scope.

## Repository layout

- [reference/](reference/) contains the [PPTD format](reference/pptd.md), [fonts](reference/fonts.md), [typography](reference/typography.md), [shapes](reference/shapes.md), [poster guidance](reference/general-poster.md), and [design scenarios](reference/slides_categories.md).
- [scripts/](scripts/) contains the [PPTX exporter](scripts/export_pptx.py), [local engine](scripts/export_pptx_local.py), [image exporter](scripts/export_images.py), [handout converter](scripts/handout_to_pptx.py), [formula converter](scripts/latex_omml.py), and [page text tool](scripts/page_text_tool.py).
- [ui/server.mjs](ui/server.mjs) starts the viewer, and [ui/app/](ui/app/) contains the frontend.

## Installation

Clone the repository into a skill directory supported by your host. The example uses this repository's current GitHub address and a shared agent skill directory.

```bash
git clone https://github.com/techdou-cli/ppt-studio.git ~/.agents/skills/ppt-studio
pip install -r ~/.agents/skills/ppt-studio/scripts/requirements.txt
```

| Feature | Dependencies |
| --- | --- |
| PPTX export | python-pptx 1.0+, PyYAML |
| Editable equations | latex2mathml, lxml, and Office's `MML2OMML.XSL` |
| Charts | Plotly, Kaleido, matplotlib. Kaleido chart export requires local Chrome or Chromium |
| Slide rendering and overview | Desktop Microsoft PowerPoint COM on Windows and Pillow. LibreOffice with Poppler is an optional rendering fallback |
| Local viewer | Node.js 18+, with no npm packages to install |

## Usage

Run the scripts from the repository root and substitute your actual paths. An agent can follow the same workflow from [SKILL.md](SKILL.md).

### Export a PowerPoint file

```bash
python scripts/export_pptx.py "/abs/path/<项目名>/<项目名>.pptd" \
  --output "/abs/path/<项目名>/<项目名>.pptx" --force
```

`--force` overwrites an existing destination. Choose `--transition none` to disable the default fades. Check project resource paths, slide count, and expected transitions before handoff.

### Render slides for visual review

```bash
python scripts/export_images.py "/abs/path/<项目名>/<项目名>.pptd" \
  --output "/abs/path/<项目名>/.qa-images" --force
```

This writes `pages/1.png` and subsequent slide images, plus `overview.jpg`. `--force` allows regeneration of the `pages/` subdirectory in the specified output directory. COM closes the presentation opened by the script and leaves the PowerPoint application running.

Without PowerPoint, use LibreOffice and `pdftoppm` to render slides. Check for differences in font substitution, line breaks, and equation sizing. If rendering is unavailable, review the page structure and report that visual inspection is pending.

```bash
soffice --headless --convert-to pdf --outdir "/tmp/<项目名>-qa" "<项目名>.pptx"
pdftoppm -png -r 110 "/tmp/<项目名>-qa/<项目名>.pdf" "/tmp/<项目名>-qa/page"
```

### Convert handouts into a batch of decks

```bash
python scripts/handout_to_pptx.py --input "第1课讲义.md" --out "第01课-课名.pptx" \
  --label "小学 · 40 分钟" --author "课程名"

python scripts/handout_to_pptx.py --input-dir "<讲义根目录>" --out-dir "<输出根目录>" \
  --label "小学 · 40 分钟"
```

Use an H1 for the lesson name and H2 headings for lesson sections, with images next to the related text. Batch mode finds numbered child directories containing files that match `第*课讲义.md` and mirrors the layout under the output directory. Use the PPTD workflow for detailed slide-by-slide layout, chart, or animation changes.

### Local viewer

```bash
node ui/server.mjs --project "/abs/path/<项目名>" --port 55280
```

Open the [local viewer](http://127.0.0.1:55280/) for an overview, keyboard navigation, and slide previews. Saving in the sidebar writes text to the corresponding `.page` file. Refresh the export to see the change. Edit positions, colors, and font sizes in the `.page` files themselves.

## LaTeX equations

Put a formula delimited by `$$…$$` or `\(…\)` in its own text element or paragraph to export native Office Math Markup Language (OMML). The example sets the formula to 18 pt.

```yaml
- elementType: text
  elementId: formula-1
  bounds: [60, 130, 840, 90]
  content:
    text: '$$\hat{p}_k = \frac{1+s_k\mu_k}{2+s_k}$$'
    fontSize: 18
```

Mixed prose and LaTeX in one paragraph export as text. Conversion failures also produce text and a `WARN` message. Check the export warnings, then verify rendering and editability in PowerPoint. Use `omml-formula-skill` to inject formula placeholders into an existing DOCX or PPTX.

## Environment variables

| Variable | Purpose |
| --- | --- |
| `PPT_STUDIO_MML2OMML` | Override detection of Office's `MML2OMML.XSL` |
| `PPT_STUDIO_FA_SVGS` | Set the Font Awesome SVG directory. The default searches parent directories for `assets/fa/node_modules/@fortawesome/fontawesome-free/svgs` |

## Known limits

- Waterfall, heatmap, treemap, sunburst, and candlestick charts export as placeholders.
- Icons can use available Font Awesome assets. The built-in approximation covers about 60 icons and falls back to a star for unmapped icons.
- Bézier curves are rendered as polylines. Unavailable fonts such as MiSans fall back to local fonts.
- LibreOffice previews may use the default formula size of about 18 pt. Check glyphs and line breaks in the target rendering application.

## License

All rights reserved. The project does not specify an open-source license. Open a repository issue to request permission for use in your own project.

## Changelog

### v3.2.0 (2026-09-30)

- The local exporter writes equation font size to `a:rPr sz`. For example, 18 pt is written as `1800`. The release notes record validation of both delimiters at 28, 18, and 14 pt. LibreOffice previews may still use their default size.
- The skill documentation adds requirements for standalone OMML equations, layout space, glyph fallback, and export warnings. It also identifies the workflow for adding equations to finished Office files.
- Adds a visual review fallback using LibreOffice PDF export followed by `pdftoppm`.
