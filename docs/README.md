# pptx2web — Viewer

Single-page, offline-capable PWA that displays a static slide deck produced by
the [converter](../converter).

## Features

- Loads `index.json` from a directory (default `./`, override with `?src=`).
- Pre-caches all slide images via a Service Worker → works fully offline after
  the first visit, even across browser restarts.
- Restores the last viewed slide via `localStorage` (per-deck key).
- Letterboxed display: slide aspect ratio is preserved, black bars fill the rest.
- Click anywhere to toggle fullscreen.
- PowerPoint-like keyboard shortcuts.

## Quick start

1. Convert a deck:

   ```powershell
   cd ..\converter
   uv run pptx2web sample.pptx -o ..\viewer\slides
   ```

2. Serve the `viewer/` directory over HTTP (Service Workers don't run from
   `file://`). Any static server works:

   ```powershell
   cd ..\viewer
   python -m http.server 8000
   ```

3. Open <http://localhost:8000/?src=slides> in a browser.

The `?src=` parameter is the URL of the directory containing `index.json`. If
omitted, the viewer looks for `./index.json` next to `index.html`.

Add `?numbers=1` (or `&numbers=1` when combined with `src`) to show a brief
slide-number indicator in the bottom-right corner when navigating. It is hidden
by default.

## Keyboard shortcuts

| Key | Action |
| --- | --- |
| `→`, `↓`, `Space`, `PageDown`, `Enter` | Next slide |
| `←`, `↑`, `PageUp` | Previous slide |
| `Home` | First slide |
| `End` | Last slide |
| Digits `0`–`9`, then `Enter` | Jump to slide N |
| `Backspace` (during jump) | Delete last digit |
| `Esc` | Cancel pending jump (and exits fullscreen) |
| `F` | Toggle fullscreen |
| `Delete` / `Backspace` | Clear all caches (slides + app shell) and reload latest version |
| Click | Toggle fullscreen |

## Offline behaviour

- On first load, the page registers the Service Worker, fetches `index.json`,
  then asks the worker to pre-cache every slide image.
- Subsequent loads serve the app shell (HTML/JS/CSS) network-first with a
  cached fallback, and slide images cache-first.
- A small "Offline" badge appears in the bottom-left when the browser reports
  no network.
- The last viewed slide is stored in `localStorage` keyed by the absolute
  `src` URL, so multiple decks can coexist without conflict.

## Clearing the cache

To force a refresh after replacing slides:

- DevTools → Application → Storage → "Clear site data", **or**
- Bump the `VERSION` constant in `sw.js` (caches are versioned).

## Files

```
viewer/
  index.html
  styles.css
  app.js                # boot, navigation, keyboard
  sw.js                 # Service Worker (versioned cache)
  manifest.webmanifest  # PWA manifest (installable)
```

No build step, no dependencies.
