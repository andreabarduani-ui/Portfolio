# Script showcase & CV (formerly Portfolio AI Assistant v0)

CodePen-embed-style showcase of the 13 automation tools: pick a tool tab and see
the **real code** (excerpt from `projects/<tool>/`), the **sample input** and the
**recorded console output** of an offline sandbox run — all on one page. Below
the showcase, the full **CV** (also as PDF at `files/cv-andrea-barduani.pdf`).

$0, no backend, no keys, no fetch: everything is inline (`showcase-data.js`,
generated from the real sources + `demo-data/*.json`) — the page even works
opened from disk (`file://`).

## What it is

- `index.html` — showcase page + CV section + verified sources + mailto contact panel.
- `showcase-data.js` — **generated** data (`window.__showcaseData`): per tool the
  code excerpt around `source_ref`, `cmd`, fixture lines, transcript lines, links.
  Regenerate with the project generator script; do not edit by hand.
- `showcase.js` — tab switching, tiny built-in Python/JS syntax highlighter (no
  library), console replay, local drag&drop file preview (never uploaded).
- `showcase.css` — CodePen-style layout (bar with dots, tool tabs, dark editor,
  Result pane with dark console).
- `demo-data/` — static pre-computed sample outputs (no live Python, no scraping),
  linked from the page as downloadable JSON.

## Run locally

Just open `index.html` in a browser — no build, no keys, no backend.

## Sources

- E-learning monitor: https://github.com/andreabarduani-ui/Portfolio/tree/main/projects/elearning-hours-monitor
- Funding scraper: https://github.com/andreabarduani-ui/Portfolio/tree/main/projects/funding-call-scraper
- Regulation search: https://github.com/andreabarduani-ui/Portfolio/tree/main/projects/regulation-search
