# pptx-to-web

Convert PowerPoint decks into static image-based web presentations that work offline.

Two cooperating apps:

- **[`converter/`](./converter/)** — Python + uv app. Renders each `.pptx` slide (and each click-step of its animations) to a Full-HD PNG, plus an `index.json` manifest. Uses Microsoft PowerPoint COM automation on Windows for highest-fidelity rendering.
- **[`viewer/`](./docs/)** — Single-page HTML/CSS/JS PWA. Loads `index.json` from a URL, pre-caches all slide images via a Service Worker (true offline), and presents them with PowerPoint-like keyboard shortcuts.
  - [Hosted viewer](https://jannemattila.github.io/pptx-to-web/)

## Quick start

```powershell
# 1. Convert a deck (Windows + PowerPoint required)
cd converter
uv run pptx2web ..\my-deck.pptx -o ..\out\my-deck

# 2. Serve viewer + output statically (any web server)
cd ..
python -m http.server 8000
# Open http://localhost:8000/docs/?src=../out/my-deck
```

See each app's README for details.

## Repo layout

```
pptx-to-web/
  converter/        # Python + uv converter app
  docs/             # static HTML/CSS/JS viewer PWA
  examples/         # (optional) sample outputs
```
