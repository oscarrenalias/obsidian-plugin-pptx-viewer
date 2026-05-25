# Obsidian PowerPoint Viewer

A personal Obsidian plugin for viewing `.pptx` / `.ppt` files inside Obsidian. Converts each deck to PDF on first open (via LibreOffice), caches the result, and renders it with Chromium's native PDF viewer. Also supports inline embeds in markdown notes.

This is a personal fork of [emmanuek5/obsidian-powerpoint](https://github.com/emmanuek5/obsidian-powerpoint), rewritten to drop the custom canvas renderer in favour of native rendering. 

The implementation is still based on conversion of PowerPoint files (ppt and pptx formats) to PDF with LibreOffice to Updates to code have been carried out with extensive help from Claude, and include a few new handy features (see next section), as well as some refactoring and code cleanup.

*⚠️ Please note that this plugin is not maintained as an Obsidian community plugin (not interested in the maintenance overhead), and it cannot be installed with the built-in community plugin support in the Obsidian client. See [Installation](#installation) for more details.*

## Screenshots

PowerPoint viewer:

![PowerPoint viewer](docs/images/pptx-viewer.png)

Deck embedding:

![Deck embed](docs/images/embed-full.png)

Slide embedding:

![Slide embedding](docs/images/embed-slide.png)

## Features

Key features/changes to the original implementation:

- New viewer based on the built-in Electron one (instead of the previous one based on JavaScript)
- Added support for embedded visualization inside notes
- Proper error messages when dealing with IRM/AIP and password-protected files

### PowerPoint file visualization

- **Open a PowerPoint file in its own tab.** Click any `.pptx` / `.ppt` in the file explorer.
- **PowerPoint files are converted to PDF with LibreOffice.** The plugin shells out to `soffice --headless --convert-to pdf` and produces one PDF page per slide. The slide's native dimensions (16:9, 4:3, etc.) are preserved, so landscape decks render landscape. The first open for a given file is the slow one (3–10 s while LibreOffice spins up); subsequent opens hit the cache.
- **Visualized through the built-in PDF viewer.** The converted PDF is wrapped in a Blob URL and dropped into an `<iframe>`. Electron's Chromium provides the actual viewer, which means you get page navigation, zoom, search, copy-text, and print out the box with minimal footprint   . The tab title shows the deck's basename, not the cached PDF's hashed filename.

### Embedding

- **Markdown embeds.** `![[deck.pptx]]` renders a live inline PDF viewer inside a note. `![[deck.pptx#slide=3]]` opens at slide 3. Each embed renders as a card with the live PDF on top and a caption row below containing the deck name, an optional "Slide N" pill, and an "↗ Open in tab" link for switching to the full view. The card uses Obsidian's CSS variables, so it matches your theme.
- **Plain links.** `[[deck.pptx]]` is a clickable text link. This works because the plugin registers `.pptx` / `.ppt` as known file extensions — Obsidian then treats them as openable like any other vault file, and clicking goes through the same view as the file explorer.
- **Reading mode only.** Embeds are rendered by a markdown post-processor, which only runs in reading view. In Live Preview / Edit mode, embeds show as the default Obsidian placeholder. Supporting live preview would need a separate CodeMirror extension and is currently not implemented.

### Caching

- **Content-hash cache.** Converted PDFs are reused on subsequent opens; edits to the source `.pptx` invalidate the cache automatically. The cache key is `<basename>_<md5-of-file-bytes>.pdf` — so when you save a new version of the deck, the hash changes, the lookup misses, and a fresh conversion runs. No timestamp comparisons that get fooled by file syncs touching mtime without changing content.
- **This is handled automatically by the code.** No user action needed: open a deck, get the cached PDF if it's there, otherwise convert-then-cache.
- **PDF files older than 7 days are automatically removed.** Sweep runs once at plugin startup so the cache doesn't grow unboundedly across years of use.
- **Cache lives outside the vault** (`$TMPDIR/obsidian-pptx-cache/` on macOS/Linux, `%TEMP%\obsidian-pptx-cache\` on Windows). Important if your vault is in OneDrive/iCloud/Dropbox — you don't want multi-MB cached PDFs syncing back up every time you open a deck.
- **Manual clear.** Run "Clear PowerPoint cache" from the command palette to wipe the cache immediately; the notice tells you how many files and MB were freed.

### Encrypted PowerPoint files

- **Encrypted-file detection.** IRM / AIP / password-protected files are detected up front with an actionable error, rather than the opaque LibreOffice "source file could not be loaded".
- **How detection works.** The plugin scans the first ~256 KB of the file (where the relevant structures live in PowerPoint's container format) for specific byte markers: `<XrML` and `Microsoft Rights Label` for IRM/AIP, and the UTF-16LE stream names `EncryptedPackage`, `EncryptionInfo`, `DataSpaces` for standard Office 2007+ encryption. Any match short-circuits the conversion and surfaces a clear "open this in Microsoft PowerPoint signed in to the issuing account" message.
- **Why not just let LibreOffice fail?** Because soffice returns the same `Error: source file could not be loaded` for *every* unreadable file — corrupt, locked, wrong format, encrypted, anything. Without this pre-check, the user has no way to tell whether the file is broken or just locked behind their corporate IRM policy. The pre-check turns one cryptic error into one of two clear cases.

## Requirements

- **Desktop Obsidian.** Mobile is not supported (needs filesystem + subprocess access).
- **LibreOffice.** Used headlessly to convert `.pptx` → PDF.
  - macOS: `brew install --cask libreoffice`
  - Linux: `sudo apt install libreoffice`
  - Windows: <https://www.libreoffice.org/>

## Installation

### From a release (recommended)

1. Go to [Releases](https://github.com/oscarrenalias/obsidian-plugin-pptx-viewer/releases) and grab the latest `powerpoint-viewer-<version>.zip`.
2. Extract it into your vault's plugins folder:
   ```bash
   unzip powerpoint-viewer-<version>.zip -d /path/to/your/vault/.obsidian/plugins/
   ```
   The zip contains a top-level `powerpoint-viewer/` directory with `main.js`, `manifest.json`, and `styles.css`.
3. In Obsidian: **Settings → Community plugins → Installed plugins → enable PowerPoint Viewer**. Toggle off Restricted Mode if it's on.

### From source (for development)

```bash
npm install
npm run build       # produces main.js at repo root
```

Then symlink the project folder into your vault's plugin directory:

```bash
ln -s "$(pwd)" "/path/to/your/vault/.obsidian/plugins/obsidian-plugin-pptx-viewer"
```

Enable **PowerPoint Viewer** under *Settings → Community plugins*.

## Functional Limitations

- **No mobile support.** LibreOffice and Node filesystem APIs aren't available.
- **No editing.** Read-only viewer.
- **IRM / password-protected files cannot be rendered.** Only Microsoft Office signed in to the rights-issuing account can decrypt them. The plugin detects this and tells you to use PowerPoint.
- **First-open cost.** LibreOffice startup + conversion is 3–10s per deck. Subsequent opens use the cache.
- **Concurrent LO conversion.** soffice doesn't tolerate concurrent instances, so multiple cache misses on a single note are serialised internally. Live embeds on a freshly-opened note convert one deck at a time.


## Development

### Pre-requisites

**Node 18+** is required for local development.

### Getting startd

```bash
npm run dev         # esbuild watch mode
```

Reload Obsidian (`Cmd+R`) after rebuilding. Toggling the plugin off/on in Settings does **not** always force a fresh JS module load — `Cmd+R` is the reliable path.

The cache lives at `$TMPDIR/obsidian-pptx-cache/` (macOS/Linux) or `%TEMP%\obsidian-pptx-cache\` (Windows). The "Clear PowerPoint cache" command empties it.

### Project layout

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
