# power-docx site

The project website, built with [Astro](https://astro.build) and TypeScript and
published to GitHub Pages at <https://codehalwell.github.io/power-docx/>. The
Sphinx docs in `../docs` are built separately and copied under `/docs/` by
`.github/workflows/pages.yml`.

## Running it locally

Needs Node 22.12 or newer.

```bash
cd site
npm ci
npm run dev       # http://localhost:4321/power-docx/
npm run build     # astro check (strict TS) + static build into dist/
npm run preview   # serve dist/
```

Links into the docs (`/power-docx/docs/...`) only resolve in the combined
Pages build. To preview the whole thing:

```bash
uv run sphinx-build -b html docs docs/.build/html
cd site && npm run build && mkdir -p dist/docs && cp -R ../docs/.build/html/. dist/docs/
npm run preview
```

## Where things live

| Path | What |
| --- | --- |
| `src/pages/` | `index.astro` (landing), `examples.astro` (gallery), `404.astro` |
| `src/components/home/` | One component per landing-page section |
| `src/data/` | Copy and data: features, showcase entries, links, `gallery.json` |
| `src/snippets/` | The Python shown in the code tabs. These are real files, executed by `tests/test_site_snippets.py`, so they can't drift from the API |
| `src/assets/gallery/` | WebP thumbnails of `examples/real_world`, made by the script below |
| `scripts/render_gallery.py` | Builds the 30 example documents and renders a page of each |
| `src/styles/global.css` | Design tokens (light and dark via `light-dark()`), layout, buttons |

## Refreshing the gallery

After changing anything in `examples/real_world`, re-render the thumbnails
from the repository root. This needs LibreOffice and Poppler (or `pypdfium2`)
on the path:

```bash
uv run python site/scripts/render_gallery.py          # all 30
uv run python site/scripts/render_gallery.py 01 15    # just these prefixes
```

The script writes `src/assets/gallery/*.webp` and `src/data/gallery.json`.
Titles, summaries and categories are hand-written in
`src/data/showcase.ts`, and the build fails if the two fall out of step.
