# Obsidian PowerPoint Viewer

A personal Obsidian plugin for viewing `.pptx` / `.ppt` files inside Obsidian. Converts each deck to PDF on first open (via LibreOffice), caches the result, and renders it with Chromium's native PDF viewer. Also supports inline embeds in markdown notes.

This is a personal fork of [emmanuek5/obsidian-powerpoint](https://github.com/emmanuek5/obsidian-powerpoint), rewritten to drop the custom canvas renderer in favour of native PDF rendering. **Not maintained as a community plugin** — see [SPEC.md](./SPEC.md) if you want to reimplement it yourself.

## Features

- **Open a `.pptx` in its own tab.** Click any `.pptx` / `.ppt` in the file explorer.
- **Markdown embeds.** `![[deck.pptx]]` renders a live inline PDF viewer inside a note. `![[deck.pptx#slide=3]]` opens at slide 3.
- **Plain links.** `[[deck.pptx]]` is a clickable text link.
- **Content-hash cache.** Converted PDFs are reused on subsequent opens; edits to the source `.pptx` invalidate the cache automatically.
- **Encrypted-file detection.** IRM / AIP / password-protected files are detected up front with an actionable error, rather than the opaque LibreOffice "source file could not be loaded".

## Requirements

- **Desktop Obsidian.** Mobile is not supported (needs filesystem + subprocess access).
- **LibreOffice.** Used headlessly to convert `.pptx` → PDF.
  - macOS: `brew install --cask libreoffice`
  - Linux: `sudo apt install libreoffice`
  - Windows: <https://www.libreoffice.org/>
- **Node 18+** for local development.

## Install

```bash
npm install
npm run build       # produces main.js at repo root
```

Then symlink the project folder into your vault's plugin directory:

```bash
ln -s "$(pwd)" "/path/to/your/vault/.obsidian/plugins/powerpoint-viewer"
```

Enable **PowerPoint Viewer** under *Settings → Community plugins*.

## Development

```bash
npm run dev         # esbuild watch mode
```

Reload Obsidian (`Cmd+R`) after rebuilding. Toggling the plugin off/on in Settings does **not** always force a fresh JS module load — `Cmd+R` is the reliable path.

The cache lives at `$TMPDIR/obsidian-pptx-cache/` (macOS/Linux) or `%TEMP%\obsidian-pptx-cache\` (Windows). The "Clear PowerPoint cache" command empties it.

## Limitations

- **No mobile support.** LibreOffice and Node filesystem APIs aren't available.
- **No editing.** Read-only viewer.
- **IRM / password-protected files cannot be rendered.** Only Microsoft Office signed in to the rights-issuing account can decrypt them. The plugin detects this and tells you to use PowerPoint.
- **First-open cost.** LibreOffice startup + conversion is 3–10s per deck. Subsequent opens use the cache.
- **Concurrent LO conversion.** soffice doesn't tolerate concurrent instances, so multiple cache misses on a single note are serialised internally. Live embeds on a freshly-opened note convert one deck at a time.

## Project layout

```
src/
├── main.ts          # Plugin entry point — registers view, extensions, embed processor
├── PptxView.ts      # FileView for .pptx — converts then renders as iframe
├── converter.ts     # LibreOffice driver, cache, encryption detection, queue
└── embed.ts         # MarkdownPostProcessor for ![[deck.pptx]] embeds
manifest.json
styles.css
esbuild.config.mjs
```

See [CLAUDE.md](./CLAUDE.md) for an agent-oriented guide to the codebase, and [SPEC.md](./SPEC.md) for the implementation-agnostic behavioural specification.

## License

MIT — see [LICENSE](./LICENSE).
