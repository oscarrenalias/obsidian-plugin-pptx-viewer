# Agent guide

This file primes Claude Code (and other agents that read agent-instruction files) on this repo. It captures the constraints and gotchas that aren't obvious from reading the source. **For user-facing docs see [README.md](./README.md); for the implementation-agnostic behavioural spec see [SPEC.md](./SPEC.md).**

## What this project is

A **personal** Obsidian plugin for viewing `.pptx` / `.ppt` files. Not maintained as a community plugin. The author won't accept feature requests upstream; treat the codebase as a stable artifact unless explicitly asked to extend it.

The plugin does one thing: when a `.pptx` is opened (either as a file in its own tab, or via a `![[deck.pptx]]` markdown embed), convert it to PDF with LibreOffice and render the PDF in an iframe using Chromium's built-in PDF viewer.

## Commands

```bash
npm install            # one-time
npm run build          # production build → main.js at repo root
npm run dev            # esbuild watch mode for iterative work
npx tsc --noEmit       # type-check only
```

There are no automated tests. Verification is manual: build, then reload Obsidian (`Cmd+R`) and open a `.pptx` in the test vault.

## Architecture in one paragraph

`main.ts` is the entry point. It registers a `FileView` for the `.pptx`/`.ppt` extensions (`PptxView.ts`), a markdown post-processor for `![[deck.pptx]]` embeds (`embed.ts`), and two commands (open active file, clear cache). Both render paths go through `converter.ts`, which runs LibreOffice headlessly, caches the resulting PDF by content hash, and serves it back as an absolute file path. The view and embed code then read that PDF off disk, wrap it in a `Blob` URL, and feed it to an `<iframe>` so Chromium renders it natively. There is **no pdf.js dependency, no custom PDF renderer, no thumbnail generation**.

```
.pptx click / ![[…]] embed → convertPptxToPdf() → soffice --convert-to pdf → cache → Blob URL → iframe
```

## File-level guide

- **`src/main.ts`** — `Plugin` subclass. Wires up everything. Short and dependency-free; touch only when adding new commands or post-processors.
- **`src/PptxView.ts`** — `FileView` for whole-deck viewing in a tab. Honours `setEphemeralState({ slide: N })` to jump to a specific page after open (used when an embed click opens the deck).
- **`src/converter.ts`** — the heavy lifting. Owns:
  - PDF cache (`$TMPDIR/obsidian-pptx-cache/`).
  - LibreOffice path resolution across macOS/Linux/Windows (module-level cache).
  - **Serialization queue** — all `soffice` calls go through `queueLibreOffice()` because soffice can't run concurrent instances.
  - **In-flight dedup** — multiple callers asking for the same `.pptx` share a single conversion Promise.
  - **Encrypted-file detection** — sniffs CFB stream names (UTF-16LE) and XrML markers (ASCII) to fail fast on IRM/password-protected decks.
- **`src/embed.ts`** — markdown post-processor for `![[deck.pptx]]` / `![[deck.pptx#slide=N]]`. Renders a card with the live PDF iframe + caption + "Open in tab" link.
- **`styles.css`** — uses Obsidian CSS variables (`--background-primary`, `--text-error`, etc.) so it matches user themes.
- **`esbuild.config.mjs`** — minimal CommonJS bundle to `main.js`. `obsidian`, `electron`, CodeMirror packages, and Node builtins are external.

## Gotchas (real ones, learned the hard way)

1. **macOS GUI apps don't inherit shell PATH.** Bare command names like `soffice` fail with `ENOENT` even when the user has the binary on their `$PATH`. Always resolve to absolute paths (see `resolveLibreOffice()`). If you add another external binary, mirror that pattern.

2. **soffice can't run concurrently.** Two simultaneous calls fight over the LibreOffice user profile and the second one fails with the opaque `Error: source file could not be loaded`. Every soffice invocation must go through `queueLibreOffice()`.

3. **Obsidian's renderer blocks `file://` in `<img src>` and `<iframe src>`.** Don't use file URLs for anything visible. Read bytes via Node `fs`, wrap in a `Blob`, use `URL.createObjectURL()`. Both `PptxView` and the embed renderer already do this.

4. **`setViewState({ type: 'pdf', state: { file } })` silently fails for out-of-vault paths.** Obsidian's built-in PDF view requires a vault `TFile`. Our cache is in `$TMPDIR/`, so we can't hand off. That's why we render via iframe ourselves. If you're tempted to "just use the built-in viewer", read the commit history first — that was tried and removed.

5. **LibreOffice `--print-to-file` produces portrait A4 PDFs.** It uses the system default paper size, so landscape slides come out sideways. Always use `--convert-to`, which respects the slide's own dimensions.

6. **`console.debug` is filtered out of Chrome DevTools by default.** Use `console.log` for anything you want a user to see when they hit "Why isn't this working". The repo consistently uses `console.log` already.

7. **The reading-mode embed processor (`MarkdownPostProcessor`) doesn't run in Edit/Live Preview mode.** Live-preview support requires a CodeMirror state field/widget which is currently not implemented. Don't promise it without writing it.

8. **`Cmd+R` is the reliable way to reload the plugin during development.** Toggling off/on in Settings sometimes keeps the previous JS module cached. If a code change "doesn't seem to take effect", suspect a stale module before suspecting the change.

## Conventions

- **TypeScript strict null checks.** No `any` unless absolutely necessary.
- **Public API at the top of a module, internals below**, separated by a `// ---------- Internals ----------` divider (see `converter.ts`).
- **Module-level state is allowed** for caches and queues (see `inFlightConversions`, `libreOfficeChain`). Keep it explicitly typed and commented.
- **No new dependencies** without a real reason. The plugin currently ships with zero runtime deps (everything in `package.json#dependencies` was removed during cleanup). Adding pdfjs-dist, adm-zip, etc. was tried earlier and removed — don't reintroduce without justification.
- **Comments**: only for why-it's-non-obvious. Don't restate what the code says.

## How to verify a change

1. `npm run build`
2. `Cmd+R` in Obsidian.
3. Open `Test note with links to powerpoint.md` in the test vault (reading mode).
4. Try opening one of the decks under `tests/` in its own tab.
5. Check DevTools console for any `[PPTX *]` errors.

The test vault lives at `~/Library/CloudStorage/OneDrive-Accenture/Documents/Notes/Test Vault/` on this machine. If you're working on this codebase on a different machine, that path won't exist — adjust the symlink target in the dev setup.
