import { App, FileSystemAdapter, MarkdownPostProcessorContext, TFile } from 'obsidian';
import * as fs from 'fs';
import { getSlideThumbnail } from './converter';

/**
 * Markdown post-processor entry point. Finds `![[*.pptx]]` / `![[*.ppt]]`
 * embeds in rendered markdown (reading mode) and replaces their content with
 * a clickable preview card.
 */
export function pptxEmbedPostProcessor(app: App) {
  return (element: HTMLElement, context: MarkdownPostProcessorContext) => {
    const embeds = element.querySelectorAll<HTMLElement>('.internal-embed[src]');
    embeds.forEach((embed) => {
      const src = embed.getAttribute('src') ?? '';
      const [linkPath, subpath = ''] = src.split('#', 2);
      if (!/\.(pptx|ppt)$/i.test(linkPath)) return;

      const slideNum = parseSlideFromSubpath(subpath);
      void renderEmbedCard(app, embed, linkPath, slideNum, context.sourcePath);
    });
  };
}

/** Parse `slide=N` (or bare `N`) out of an embed's `#fragment`. */
function parseSlideFromSubpath(subpath: string): number | null {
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

  const status = host.createDiv({ cls: 'pptx-embed-status', text: 'Generating thumbnail…' });

  const targetSlide = slideNum ?? 1;
  const absolutePath = `${adapter.getBasePath()}/${file.path}`;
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

  const caption = host.createDiv({ cls: 'pptx-embed-caption' });
  caption.createSpan({ cls: 'pptx-embed-title', text: file.basename });
  if (slideNum !== null) {
    caption.createSpan({ cls: 'pptx-embed-slide-pill', text: `Slide ${slideNum}` });
  }

  attachClickHandler(host, app, file, slideNum, sourcePath);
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

    // Always open in a new tab — preserves the current note. The slide
    // number rides along as ephemeral state so PptxView can jump to it
    // before the user sees slide 1 flash.
    const leaf = app.workspace.getLeaf('tab');
    const openOptions = slideNum !== null
      ? { eState: { slide: slideNum }, active: true }
      : { active: true };
    await leaf.openFile(file, openOptions);
  });
}
