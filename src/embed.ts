import { App, FileSystemAdapter, MarkdownPostProcessorContext, TFile } from 'obsidian';
import * as fs from 'fs';
import { convertPptxToPdf, getSlideThumbnail } from './converter';

interface EmbedParams {
  /** Render the interactive PDF viewer instead of a thumbnail. */
  live: boolean;
  /** Open at this slide number (1-indexed) if set. */
  slide: number | null;
}

/**
 * Markdown post-processor entry point. Finds `![[*.pptx]]` / `![[*.ppt]]`
 * embeds in rendered markdown (reading mode) and replaces their content with
 * either a thumbnail preview card (default) or a live PDF iframe (`#live`).
 *
 * Subpath syntax (after `#`, joined with `&`):
 *   - `slide=N` or `page=N` or bare `N` — open at slide N (1-indexed)
 *   - `live` — render the interactive PDF viewer instead of a thumbnail
 *
 * Examples: `![[deck.pptx]]`, `![[deck.pptx#slide=3]]`,
 *           `![[deck.pptx#live]]`, `![[deck.pptx#live&slide=3]]`.
 */
export function pptxEmbedPostProcessor(app: App) {
  return (element: HTMLElement, context: MarkdownPostProcessorContext) => {
    const embeds = element.querySelectorAll<HTMLElement>('.internal-embed[src]');
    embeds.forEach((embed) => {
      const src = embed.getAttribute('src') ?? '';
      const [linkPath, subpath = ''] = src.split('#', 2);
      if (!/\.(pptx|ppt)$/i.test(linkPath)) return;

      const params = parseEmbedSubpath(subpath);
      void renderEmbedCard(app, embed, linkPath, params, context.sourcePath);
    });
  };
}

function parseEmbedSubpath(subpath: string): EmbedParams {
  const params: EmbedParams = { live: false, slide: null };
  if (!subpath) return params;

  for (const part of subpath.split('&')) {
    const token = part.trim();
    if (!token) continue;
    if (token.toLowerCase() === 'live') {
      params.live = true;
      continue;
    }
    const match = token.match(/^(?:slide=|page=)?(\d+)$/i);
    if (match) {
      const n = parseInt(match[1], 10);
      if (Number.isFinite(n) && n >= 1) params.slide = n;
    }
  }

  return params;
}

async function renderEmbedCard(
  app: App,
  host: HTMLElement,
  linkPath: string,
  params: EmbedParams,
  sourcePath: string
): Promise<void> {
  host.empty();
  host.addClass('pptx-embed-card');

  const file = app.metadataCache.getFirstLinkpathDest(linkPath, sourcePath);
  if (!file) {
    host.createDiv({ cls: 'pptx-embed-error', text: `File not found: ${linkPath}` });
    return;
  }

  const adapter = app.vault.adapter;
  if (!(adapter instanceof FileSystemAdapter)) {
    host.createDiv({ cls: 'pptx-embed-error', text: 'Desktop only.' });
    return;
  }

  const absolutePath = `${adapter.getBasePath()}/${file.path}`;

  if (params.live) {
    await renderLiveCard(app, host, file, absolutePath, params.slide, sourcePath);
  } else {
    await renderThumbnailCard(app, host, file, absolutePath, params.slide, sourcePath);
  }
}

async function renderThumbnailCard(
  app: App,
  host: HTMLElement,
  file: TFile,
  absolutePath: string,
  slideNum: number | null,
  sourcePath: string
): Promise<void> {
  const status = host.createDiv({ cls: 'pptx-embed-status', text: 'Generating thumbnail…' });

  const targetSlide = slideNum ?? 1;
  const result = await getSlideThumbnail(absolutePath, targetSlide);

  status.remove();

  if (!result.success || !result.pngPath) {
    renderErrorCard(host, file, slideNum, result.error ?? 'Thumbnail generation failed.');
    attachClickHandler(host, app, file, slideNum, sourcePath);
    return;
  }

  // Obsidian's Electron renderer blocks file:// URLs in <img src>. Read the
  // PNG and serve it as a Blob URL instead — same trick we use for the PDF
  // iframe. The URL lives as long as the document, which is fine for small
  // thumbnails; Obsidian frees them when the markdown view re-renders.
  const imgWrapper = host.createDiv({ cls: 'pptx-embed-thumb' });
  const img = imgWrapper.createEl('img', { cls: 'pptx-embed-img' });
  try {
    const pngBytes = fs.readFileSync(result.pngPath);
    const blob = new Blob([pngBytes], { type: 'image/png' });
    img.src = URL.createObjectURL(blob);
    img.alt = `${file.basename} – slide ${targetSlide}`;
  } catch (e) {
    const msg = e instanceof Error ? e.message : String(e);
    imgWrapper.remove();
    renderErrorCard(host, file, slideNum, `Failed to load thumbnail: ${msg}`);
    attachClickHandler(host, app, file, slideNum, sourcePath);
    return;
  }

  appendCaption(host, file, slideNum, /* withOpenLink */ false, app, sourcePath);
  attachClickHandler(host, app, file, slideNum, sourcePath);
}

async function renderLiveCard(
  app: App,
  host: HTMLElement,
  file: TFile,
  absolutePath: string,
  slideNum: number | null,
  sourcePath: string
): Promise<void> {
  host.addClass('pptx-embed-card-live');
  const status = host.createDiv({ cls: 'pptx-embed-status', text: 'Loading PDF…' });

  const pdfResult = await convertPptxToPdf(absolutePath);

  status.remove();

  if (!pdfResult.success || !pdfResult.pdfPath) {
    renderErrorCard(host, file, slideNum, pdfResult.error ?? 'PDF conversion failed.');
    attachClickHandler(host, app, file, slideNum, sourcePath);
    return;
  }

  try {
    const pdfBytes = fs.readFileSync(pdfResult.pdfPath);
    const blob = new Blob([pdfBytes], { type: 'application/pdf' });
    const blobUrl = URL.createObjectURL(blob);

    // Chromium PDF viewer URL params:
    //   pagemode=none, navpanes=0 — hide the left thumbnails sidebar
    //   view=Fit                  — scale page to fit the iframe area
    //   page=N                    — open at slide N (1-indexed)
    const fragments: string[] = ['pagemode=none', 'navpanes=0', 'view=Fit'];
    if (slideNum !== null) fragments.unshift(`page=${slideNum}`);

    const iframe = host.createEl('iframe', { cls: 'pptx-embed-live-iframe' });
    iframe.src = `${blobUrl}#${fragments.join('&')}`;
  } catch (e) {
    const msg = e instanceof Error ? e.message : String(e);
    renderErrorCard(host, file, slideNum, `Failed to load PDF: ${msg}`);
    attachClickHandler(host, app, file, slideNum, sourcePath);
    return;
  }

  appendCaption(host, file, slideNum, /* withOpenLink */ true, app, sourcePath);
  // No whole-card click handler for live embeds — the iframe captures clicks
  // for PDF navigation. The "Open in tab" caption link is the way out.
}

function appendCaption(
  host: HTMLElement,
  file: TFile,
  slideNum: number | null,
  withOpenLink: boolean,
  app: App,
  sourcePath: string
): void {
  const caption = host.createDiv({ cls: 'pptx-embed-caption' });
  caption.createSpan({ cls: 'pptx-embed-title', text: file.basename });
  if (slideNum !== null) {
    caption.createSpan({ cls: 'pptx-embed-slide-pill', text: `Slide ${slideNum}` });
  }
  if (withOpenLink) {
    const openLink = caption.createEl('a', { cls: 'pptx-embed-open-link', text: '↗ Open in tab' });
    openLink.addEventListener('click', (evt) => {
      evt.preventDefault();
      evt.stopPropagation();
      openInNewTab(app, file, slideNum);
    });
  }
}

function renderErrorCard(
  host: HTMLElement,
  file: TFile,
  slideNum: number | null,
  message: string
): void {
  const errBlock = host.createDiv({ cls: 'pptx-embed-error' });
  errBlock.createDiv({ cls: 'pptx-embed-error-title', text: file.basename });
  errBlock.createDiv({ cls: 'pptx-embed-error-message', text: message });
  if (slideNum !== null) {
    errBlock.createDiv({ cls: 'pptx-embed-error-slide', text: `Requested slide: ${slideNum}` });
  }
}

function attachClickHandler(
  host: HTMLElement,
  app: App,
  file: TFile,
  slideNum: number | null,
  _sourcePath: string
): void {
  host.addClass('pptx-embed-clickable');
  host.addEventListener('click', async (evt) => {
    evt.preventDefault();
    evt.stopPropagation();
    await openInNewTab(app, file, slideNum);
  });
}

async function openInNewTab(app: App, file: TFile, slideNum: number | null): Promise<void> {
  const leaf = app.workspace.getLeaf('tab');
  const openOptions = slideNum !== null
    ? { eState: { slide: slideNum }, active: true }
    : { active: true };
  await leaf.openFile(file, openOptions);
}
