# AI PPT Studio

An **Anna App** that turns a topic (or a pile of pasted notes) into a real, editable PowerPoint deck — with AI drafting, in-place manual editing, WYSIWYG preview, and one-click `.pptx` export.

Built for the Anna staging platform (`https://staging.anna.partners`).

- **App name:** AI PPT Studio
- **Slug:** `deck-studio`
- **Category:** productivity

---

## What it does

| Step | How |
| --- | --- |
| **Draft** | Type a topic → `anna.llm.complete` returns a structured JSON deck (7–10 slides, titles, bullets, speaker notes, per-slide image prompt). |
| **Revise with language** | Chat in plain language — scoped to the *current slide* or the *whole deck* (e.g. “把第 3 页压成 3 条要点”, “换成更正式的口气”, “加一页讲定价”). The model returns the full document, untouched parts preserved. |
| **Edit by hand** | Every title / subtitle / bullet / quote / notes field on the 16:9 stage is editable inline. `Enter` inserts a bullet, `Backspace` on an empty bullet removes it. |
| **Illustrate** | `anna.image.generate` produces a picture for the selected slide and auto-switches it to an image layout. |
| **Preview** | Three-column workspace: thumbnails · WYSIWYG canvas (7 layouts × 4 themes) · AI chat. Font size scales with the container via a `ResizeObserver`. |
| **Export** | A vendored **PptxGenJS** renders a genuine `.pptx` (editable OOXML, `LAYOUT_WIDE`, images embedded as data URIs). Download locally, or `anna.upload.inline` it to get a shareable link. |
| **Persist** | The working draft auto-saves to `anna.storage` (700 ms debounce) and falls back to `runtimeState`. |

## Architecture — a pure UI bundle (no Executa)

This app is deliberately a **bundle-only** Anna App: `required_executas` and `optional_executas` are both empty, which the manifest schema allows for apps that rely solely on the Host API.

```
deck-studio/
├── manifest.json          # schema 4, empty executas, ui.bundle + csp_overrides
├── app.json               # listing metadata (slug / name / tagline / description)
├── bundle/
│   ├── index.html         # three-column shell — no inline script (CSP script-src 'self')
│   ├── style.css          # theme variables + layout, no web fonts
│   ├── app.js             # all app logic (~1400 lines, ES module)
│   └── vendor/
│       ├── pptxgen.bundle.js   # PptxGenJS 4.0.1 (MIT), self-contained UMD, vendored
│       └── pptxgen.LICENSE
└── fixtures/              # JSONL replay fixtures for offline `anna-app dev`
```

**Why bundle-only?**

- Opens instantly and works even when the user's Agent is offline — no `required_executas` means no install gate.
- The `.pptx` is produced entirely client-side, so no Python/Executa round-trip and no 4 MiB / 256 KB transfer ceilings.
- PptxGenJS is **vendored into the bundle** rather than loaded from a CDN, because `script-src 'self'` blocks third-party scripts.

### Host API surface used

| API | Purpose |
| --- | --- |
| `anna.llm.complete` | Draft a deck from a topic; revise a slide or the whole deck from an instruction. |
| `anna.image.generate` | Illustrate the selected slide. |
| `anna.upload.inline` | Upload the generated `.pptx`, get a download/shared link. |
| `anna.storage.get` / `.set` | Auto-save and restore the current draft (`key: "deck/current"`). |
| `anna.window.set_title` | Reflect the deck title in the window chrome. |
| `anna.on("entry_payload")` | Accept a topic pushed by another agent via `open_app_view`. |

### CSP overrides

`manifest.json` opens two directives the export path needs:

```json
"csp_overrides": {
  "img-src": ["https:"],                       // image.generate returns short-lived R2 presigned URLs
  "connect-src": ["'self'", "https:"]          // export fetches those image bytes to embed as base64
}
```

Images are fetched proactively at export time and inlined as data URIs, so an expired presigned URL degrades to “no image on that slide” instead of failing the whole export.

## Local development

Requires **Node 22+** and **`uv`** (the local runtime is launched via `uvx`).

```bash
# install uv once
curl -LsSf https://astral.sh/uv/install.sh | sh

# validate the manifest + bundle offline
anna-app validate

# run the local harness (no LLM calls → no quota spent)
anna-app dev --no-llm
```

`anna-app dev` serves the bundle in a host-like iframe so you can exercise the UI, the sample deck, manual editing and `.pptx` export without consuming any Anna quota. Replay scripted AI responses with `--mock-llm fixtures/<name>.jsonl`.

The app also boots standalone (outside Anna): if `AnnaAppRuntime.connect()` fails it degrades to “independent preview” mode where the **Sample** button loads a 5-slide Chinese demo deck and export still works.

## Publishing to Anna staging

```bash
anna-app login --host <nexus-host>     # device-code flow, approve in the browser
anna-app apps push                     # push the draft version + bundle
anna-app apps submit-review            # request review
anna-app apps release <version>        # release after approval
```

## License

App code: see repository. Vendored **PptxGenJS** is MIT — see [bundle/vendor/pptxgen.LICENSE](bundle/vendor/pptxgen.LICENSE).
