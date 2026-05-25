# PowerPoint Viewer for Obsidian — Specification

This document describes **what** the plugin does and **why**, without prescribing a particular implementation. Use it to build a compatible alternative, or to evaluate whether the current implementation still does the right thing.

## 1. Problem statement

Knowledge workers in PowerPoint-heavy organisations often link to `.pptx` decks from notes in tools like Obsidian. The default behaviour — clicking the file opens the system handler (PowerPoint, Keynote, etc.) — breaks the user's reading flow: it switches applications, and there's no inline preview of the deck inside the note.

The goal of this plugin is to let a user:

1. Click a `.pptx` in Obsidian's file explorer and see the deck rendered inside Obsidian, in its own tab.
2. Embed a `.pptx` (or a specific slide of it) inline inside a markdown note, with a live interactive PDF viewer right next to the prose.
3. Do both above without their files leaving the machine and without manual conversion steps.

Editing PowerPoint files is **not** in scope — viewing only.

## 2. User-visible behaviour

### 2.1 Whole-deck view

When the user activates a `.pptx` / `.ppt` file (file-explorer click, command palette open, or a regular `[[deck.pptx]]` link in markdown), the plugin opens it in a new view bound to the file. The view shows:

- A "Converting presentation…" placeholder while the conversion is in progress.
- After conversion, the full deck rendered in a usable PDF viewer (page navigation, zoom, search). The exact UI of that viewer is whatever is natively available to the host application; the spec does not require a particular look-and-feel.
- A clear error message on failure (see [§4 Error contracts](#4-error-contracts)).

The tab title is the deck's basename (no `.pptx` suffix).

### 2.2 Inline markdown embed

When the user writes `![[deck.pptx]]` in a note (reading mode), the plugin replaces the embed with a **card** containing:

- A live interactive PDF viewer rendering the deck.
- A caption row below the viewer with: the deck basename, an optional "Slide N" pill (only when a specific slide is requested), and a clickable link or button that opens the deck in a full tab.

When the user writes `![[deck.pptx#slide=N]]` (where N is a positive integer), the inline viewer opens at slide N rather than slide 1. Equivalent forms accepted:
- `#slide=N`
- `#page=N`
- `#N` (bare number)

`[[deck.pptx]]` (no `!`) renders as a plain clickable text link that opens the deck in a full tab. This case requires no special handling beyond registering the file extension with the host application.

### 2.3 Open-at-slide

Clicking the "open in tab" link on an embed that targets slide N opens the deck in a full tab **already positioned at slide N** — the user does not see slide 1 flash first.

### 2.4 Caching

Successful conversions are cached. Subsequent activations of the same deck reuse the cached PDF and skip the conversion step. The cache invalidates automatically when the source deck changes (see [§3.2 Cache semantics](#32-cache-semantics)).

The user can manually clear the entire cache via a command palette entry ("Clear PowerPoint cache" or equivalent). The clear command reports how many files and how much disk space were freed.

The plugin sweeps cache entries older than 7 days at startup so the cache doesn't grow unboundedly across years of use.

## 3. Functional requirements

### 3.1 Conversion

- The plugin converts each `.pptx` / `.ppt` to a single PDF file. One PDF page per slide. The slide's native dimensions (16:9, 4:3, custom) must be preserved on the PDF page; landscape slides must not be rendered onto portrait paper.
- Any standard `.pptx`/`.ppt` that opens correctly in stock PowerPoint or LibreOffice must convert successfully. Visual fidelity is "good enough that a normal reader recognises the slides"; pixel-perfect fidelity is **not** required.
- Conversion happens on demand at file-activation time. Pre-conversion (batch-process the whole vault) is not required.

### 3.2 Cache semantics

- Cache key includes a content hash of the source `.pptx`. Mtime alone is **not sufficient** — users may revert files via sync tools and we should still re-convert if the bytes differ from what's in the cache.
- Two different source files that produce the same hash (collision) is an acceptable risk for MD5; the cache key may use stronger hashing if desired but no stronger guarantee is required.
- Cache writes are atomic from the user's perspective: a partial-write must not be served as a successful cache hit on a later activation. (In practice: write to a temp path, then rename.)
- Cache eviction: time-based (mtime > N days) is sufficient; no LRU required.

### 3.3 Concurrency

- The plugin must tolerate the user activating the same deck multiple times in quick succession (or a note containing multiple embeds of the same deck). It must not spawn more conversion jobs than necessary for a given input. **One conversion per `(file, content-hash)` tuple in flight at a time.**
- If the conversion backend cannot tolerate concurrent invocations (LibreOffice in particular does not — see [§5.1](#51-conversion-backend)), the plugin must serialise conversion calls globally. Different files convert sequentially, not in parallel.
- Cache hits must not be subject to the serialisation queue. A request for an already-cached deck must return immediately even if another deck is converting.

### 3.4 Open-at-slide

When opening a deck with a specific slide hint (from an embed click), the plugin must navigate to that slide **before the user sees the deck**, not after. A flash of slide 1 followed by a jump to slide N is a regression.

If the open-at-slide hint arrives after the viewer is already rendering (a race condition), the plugin must still navigate — i.e., the navigation request is durable, not a one-shot at render time.

### 3.5 Encryption / rights protection

PowerPoint files protected with one of the following cannot be auto-converted:
- Microsoft IRM / Azure Information Protection (XrML rights label).
- Standard Office 2007+ password / certificate encryption (`EncryptedPackage` CFB stream).

The plugin must detect these cases **before** invoking the conversion backend, and surface a clear error to the user telling them to open the file in Microsoft Office signed in to the rights-issuing account, or to ask the sender for an unprotected copy. The conversion backend's generic "source file could not be loaded" error is not acceptable user-facing output for these cases.

Detection heuristic: scan the first ~256 KB of the file for these byte sequences (the relevant structures live near the file start in the CFB container):

| Marker                  | Encoding |
|-------------------------|----------|
| `<XrML`                 | UTF-8 (ASCII subset) |
| `Microsoft Rights Label`| UTF-8 (ASCII subset) |
| `EncryptedPackage`      | UTF-16 LE |
| `EncryptionInfo`        | UTF-16 LE |
| `DataSpaces`            | UTF-16 LE |

Any one match counts as "rights-protected or encrypted".

## 4. Error contracts

The plugin distinguishes the following user-facing error categories. Each must surface in the same UI surface as a success would (the viewer area, the embed card) — not as a silent log message.

| Category                 | Cause                                                              | Suggested user action                                              |
|--------------------------|--------------------------------------------------------------------|--------------------------------------------------------------------|
| Backend missing          | Conversion tool not installed                                       | Install link/instructions per OS                                   |
| Encrypted/rights-protected | Detected by the heuristic in §3.5                                | Open in PowerPoint signed in to the issuing account                |
| Backend ran but no output | Conversion tool exited 0 (or non-0) but produced no PDF            | Surface the tool's stderr verbatim so the user can diagnose         |
| Backend failed           | Conversion tool exited non-0 with an error message                  | Surface the tool's stderr verbatim                                  |
| Desktop-only             | Plugin running on a host without filesystem/subprocess access       | "Desktop only" message                                              |
| Internal                 | Unexpected exception                                               | Generic "Conversion failed: <message>"; log full error to console   |

## 5. Architectural choices and rationale

The current implementation makes the following choices. Alternative implementations may diverge, but should consider why these were chosen.

### 5.1 Conversion backend: LibreOffice headless

**Choice**: invoke `soffice --headless --convert-to pdf` per file.

**Rationale**: it's the only free, cross-platform, format-stable converter that handles real-world `.pptx` files including those with embedded charts, SmartArt, and uncommon fonts. Alternatives evaluated and rejected:

- **PPTXjs / pure-JS converters**: cannot handle the full PowerPoint feature surface. Tested decks failed to render charts, custom fonts, and SmartArt.
- **MS Office automation**: requires a paid Office license and locks the plugin to Windows/macOS.
- **Online conversion services**: privacy-unfriendly for corporate files and requires the user to be online.

**Costs of this choice**:

- LibreOffice is a large dependency (~600 MB installed).
- soffice startup is slow (1–3 s) — first conversion of any deck is noticeably slow.
- soffice does **not** tolerate concurrent invocations (they fight over the user profile). The implementation must serialise calls globally.

**Conversion command requirements**:

- Use `--convert-to`, not `--print-to-file`. The latter forces output onto the system default paper size (usually A4 portrait), which rotates landscape slides 90°.
- Use the `impress_pdf_Export` filter with high-quality options to preserve embedded images and fonts.

### 5.2 Rendering: native PDF viewer in an iframe

**Choice**: read the cached PDF bytes, wrap in a `Blob`, set the resulting `Blob` URL as the `src` of an `<iframe>`. The host renderer (Electron's Chromium in the case of Obsidian) provides a built-in PDF viewer.

**Rationale**:

- Zero dependency cost (no pdf.js bundle, no canvas-rendering code to maintain).
- Built-in PDF viewer features (page nav, search, zoom, print, copy text) come for free.
- Themes, accessibility, and OS scrollbars match the user's environment.

**Alternatives evaluated and rejected**:

- **Hand off to the host's native PDF view** (e.g. Obsidian's built-in PDF view): requires the PDF to be a tracked file in the host's content tree. Out-of-tree paths (our cache lives in OS temp) are silently rejected — `setViewState` accepts the call without throwing but renders nothing.
- **Re-introduce pdf.js for custom thumbnails / sidebar / etc.**: adds ~1 MB to the bundle for UI that the native viewer already provides better.
- **`file://` URLs in `<img>` / `<iframe src>`**: blocked by Electron's renderer security policy. Use `Blob` URLs instead.

### 5.3 Cache layout

**Choice**: PDFs stored in the OS temp directory under a fixed subdirectory name. Filename pattern: `<basename>_<hash>.pdf`.

**Rationale**:

- Out-of-vault (so it doesn't pollute the user's file tree).
- Out-of-vault (so cloud sync — OneDrive, iCloud, Dropbox — doesn't upload multi-MB cached PDFs).
- Temp dir is the closest portable equivalent to "system-managed scratch space".

**Alternative**: store cache inside the host's plugin data folder (e.g. Obsidian's `.obsidian/plugins/<id>/cache/`). This was rejected because the host doesn't necessarily expose those files to its own viewers (Obsidian doesn't treat `.obsidian/` contents as `TFile`s), which prevented the original "use the host's native PDF view" approach. With the iframe-based render, this objection is moot, so a future implementation could legitimately move the cache there. Tradeoff: the host's plugin data folder may or may not be excluded from cloud sync depending on the host's recommendations.

### 5.4 Embed implementation: markdown post-processor

**Choice**: register a callback that fires after the host renders markdown, walks the rendered DOM for embed elements matching `.pptx`/`.ppt`, and replaces them with the card UI.

**Rationale**: it's the supported API in Obsidian. There is no markdown-level extension point for handling custom embed types directly.

**Limitation**: this fires only in reading mode. **Live-preview mode does not get the embed treatment** because that mode uses a different rendering pipeline (CodeMirror). Supporting live preview requires a separate CodeMirror state field/widget. Currently unimplemented; left as a known limitation.

## 6. Non-functional requirements

- **Privacy**: No file contents leave the user's machine. No telemetry, no analytics, no remote URLs fetched at runtime.
- **Offline**: Must work fully offline. No CDN dependencies; no network calls.
- **Bundle size**: under 50 KB minified for the plugin's own code (excluding the LibreOffice and host runtime, which are not bundled). The current implementation is ~20 KB.
- **First-open latency**: dominated by LibreOffice startup; budget 3–10 s for medium decks. Cache hits are sub-second.
- **Memory**: each open deck holds its PDF bytes in memory once (as a Blob). For multi-embed notes, this can add up; the implementation must revoke Blob URLs when the view unloads.

## 7. Out of scope

- Editing slides.
- Annotations or highlights.
- Slide thumbnails sidebar (the native PDF viewer's thumbnails are sufficient).
- Live-preview mode embeds.
- Mobile (Obsidian iOS / Android).
- Linking from third-party plugins (e.g. Excalidraw → slide).
- Exporting individual slides as images.
- Presenter mode / fullscreen presentation.
- Decks above ~500 MB. The cache implementation reads the whole file to hash it; very large decks will be slow.

## 8. Things you'll probably get bitten by

Documented because they wasted time during this implementation:

1. **macOS GUI apps don't inherit shell `$PATH`.** Subprocesses you spawn from the plugin see only the base system PATH, not Homebrew paths. Resolve every external binary to an absolute path before invoking.

2. **`console.debug` is filtered out of Chrome DevTools by default.** Use `console.log` for anything the user might want to see while debugging.

3. **soffice with the same user profile cannot run concurrently.** A second call fails with the totally opaque "source file could not be loaded" — which also happens to be the same error you get for encrypted files. Differentiate carefully.

4. **soffice's `--print-to-file` produces portrait A4 PDFs.** Use `--convert-to` instead.

5. **Browser/Electron `file://` URL restrictions.** Cannot be used in `<img src>` or `<iframe src>` in modern Electron renderers. Use `Blob` URLs.

6. **Obsidian's built-in PDF view rejects out-of-vault paths silently.** No exception is thrown; the view just doesn't render anything. Don't trust that "no error" means "it worked".

7. **Toggling a plugin off/on in Obsidian's Settings doesn't always force a fresh JS module load.** Full window reload (`Cmd+R`) is the only reliable way to pick up code changes during development.
