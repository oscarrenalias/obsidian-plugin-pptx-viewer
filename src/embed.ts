import { App, FileSystemAdapter, MarkdownPostProcessorContext, TFile } from 'obsidian';
import * as fs from 'fs';
import { convertPptxToPdf } from './converter';

/**
 * Markdown post-processor entry point. Finds `![[*.pptx]]` / `![[*.ppt]]`
 * embeds in rendered markdown (reading mode) and renders them as live
 * interactive PDF iframes via Chromium's PDF viewer.
 *
 * Subpath syntax (after `#`):
 *   - `slide=N` or `page=N` or bare `N` — open at slide N (1-indexed).
 */
export function pptxEmbedPostProcessor(app: App) {
  return (element: HTMLElement, context: MarkdownPostProcessorContext) => {
    const embeds = element.querySelectorAll<HTMLElement>('.internal-embed[src]');
    embeds.forEach((embed) => {
      const src = embed.getAttribute('src') ?? '';
      const [linkPath, subpath = ''] = src.split('#', 2);
      if (!/\.(pptx|ppt)$/i.test(linkPath)) return;
      const slideNum = parseSlide(subpath);
      void renderEmbedCard(app, embed, linkPath, slideNum, context.sourcePath);
    });
  };
}

function parseSlide(subpath: string): number | null {
  if (!subpath) return null;
  const match = subpath.match(/^(?:slide=|page=)?(\d+)$/i);
  if (!match) return null;
  const n = parseInt(match[1], 10);
  return Number.isFinite(n) && n >= 1 ? n : null;
}

async function renderEmbedCard(
  app: App,
  host: HTMLElement,
  linkPath: string,
  slideNum: number | null,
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
  const status = host.createDiv({ cls: 'pptx-embed-status', text: 'Loading PDF…' });
  const pdfResult = await convertPptxToPdf(absolutePath);
  status.remove();

  if (!pdfResult.success || !pdfResult.pdfPath) {
    renderErrorCard(host, file, slideNum, pdfResult.error ?? 'PDF conversion failed.');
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

    const iframe = host.createEl('iframe', { cls: 'pptx-embed-iframe' });
    iframe.src = `${blobUrl}#${fragments.join('&')}`;
  } catch (e) {
    const msg = e instanceof Error ? e.message : String(e);
    renderErrorCard(host, file, slideNum, `Failed to load PDF: ${msg}`);
    return;
  }

  appendCaption(app, host, file, slideNum);
}

function appendCaption(
  app: App,
  host: HTMLElement,
  file: TFile,
  slideNum: number | null
): void {
  const caption = host.createDiv({ cls: 'pptx-embed-caption' });
  caption.createSpan({ cls: 'pptx-embed-title', text: file.basename });
  if (slideNum !== null) {
    caption.createSpan({ cls: 'pptx-embed-slide-pill', text: `Slide ${slideNum}` });
  }
  const openLink = caption.createEl('a', { cls: 'pptx-embed-open-link', text: '↗ Open in tab' });
  openLink.addEventListener('click', async (evt) => {
    evt.preventDefault();
    evt.stopPropagation();
    const leaf = app.workspace.getLeaf('tab');
    const openOptions = slideNum !== null
      ? { eState: { slide: slideNum }, active: true }
      : { active: true };
    await leaf.openFile(file, openOptions);
  });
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
