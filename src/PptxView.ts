import { FileView, FileSystemAdapter, WorkspaceLeaf, TFile } from 'obsidian';
import * as fs from 'fs';
import { convertPptxToPdf } from './converter';

export const PPTX_VIEW_TYPE = 'pptx-view';

/**
 * Thin shim that converts a .pptx/.ppt to PDF on open and renders the result
 * in an <iframe> via a Blob URL. The iframe is rendered by Chromium's native
 * PDF viewer — we don't ship a PDF renderer ourselves.
 *
 * Why not hand off to Obsidian's built-in PDF view? It requires the PDF to be
 * a vault file (TFile); our cache lives in the OS temp directory so it isn't.
 * Putting the cache inside the vault would pollute the file tree and sync the
 * multi-MB cached PDFs back to OneDrive/iCloud/etc., which we don't want.
 */
interface PptxEphemeralState {
  slide?: number;
}

export class PptxView extends FileView {
  private currentBlobUrl: string | null = null;
  private iframeEl: HTMLIFrameElement | null = null;
  private pendingSlide: number | null = null;

  constructor(leaf: WorkspaceLeaf) {
    super(leaf);
  }

  canAcceptExtension(extension: string): boolean {
    return extension === 'pptx' || extension === 'ppt';
  }

  getViewType(): string {
    return PPTX_VIEW_TYPE;
  }

  getDisplayText(): string {
    return this.file?.basename || 'PowerPoint Viewer';
  }

  getIcon(): string {
    return 'presentation';
  }

  async onOpen(): Promise<void> {
    const root = this.containerEl.children[1] as HTMLElement;
    root.empty();
    root.addClass('pptx-view-container');
  }

  async onLoadFile(file: TFile): Promise<void> {
    console.log('[PPTX View] onLoadFile:', file.path);
    this.revokeBlobUrl();
    this.iframeEl = null;
    this.renderStatus('Converting presentation…');

    const adapter = this.app.vault.adapter;
    if (!(adapter instanceof FileSystemAdapter)) {
      this.renderError('PowerPoint viewer requires desktop Obsidian (filesystem access).');
      return;
    }

    const pptxPath = `${adapter.getBasePath()}/${file.path}`;
    console.log('[PPTX View] resolved absolute path:', pptxPath);

    const result = await convertPptxToPdf(pptxPath);
    console.log('[PPTX View] convertPptxToPdf result:', {
      success: result.success,
      pdfPath: result.pdfPath,
      fromCache: result.fromCache,
      error: result.error
    });

    if (!result.success || !result.pdfPath) {
      this.renderError(result.error ?? 'Conversion failed.');
      return;
    }

    this.renderPdf(result.pdfPath);
  }

  async onUnloadFile(_file: TFile): Promise<void> {
    this.revokeBlobUrl();
    const root = this.containerEl.children[1] as HTMLElement;
    root.empty();
  }

  async onClose(): Promise<void> {
    this.revokeBlobUrl();
  }

  private renderPdf(pdfPath: string): void {
    const root = this.containerEl.children[1] as HTMLElement;
    root.empty();
    root.addClass('pptx-iframe-container');

    try {
      const pdfBytes = fs.readFileSync(pdfPath);
      const blob = new Blob([pdfBytes], { type: 'application/pdf' });
      this.currentBlobUrl = URL.createObjectURL(blob);

      this.iframeEl = root.createEl('iframe', { cls: 'pptx-iframe' });
      // Pre-apply a pending slide if the leaf was opened with one, so the
      // PDF viewer goes straight to that page instead of flashing page 1.
      const initialSlide = this.pendingSlide;
      this.pendingSlide = null;
      this.iframeEl.src = initialSlide
        ? `${this.currentBlobUrl}#page=${initialSlide}`
        : this.currentBlobUrl;
      console.log('[PPTX View] rendered PDF via Blob URL', initialSlide ? `(slide ${initialSlide})` : '');
    } catch (e) {
      const message = e instanceof Error ? e.message : String(e);
      this.renderError(`Failed to load converted PDF: ${message}`);
    }
  }

  /**
   * Called by Obsidian after openLinkText / openFile with eState. Used here to
   * jump to a specific slide when the leaf was opened from an `![[deck.pptx#slide=N]]`
   * embed click.
   */
  setEphemeralState(state: PptxEphemeralState): void {
    if (!state || typeof state.slide !== 'number' || state.slide < 1) return;

    if (this.iframeEl && this.currentBlobUrl) {
      // Iframe already rendered — update its src to navigate.
      this.iframeEl.src = `${this.currentBlobUrl}#page=${state.slide}`;
      console.log('[PPTX View] setEphemeralState → navigate to slide', state.slide);
    } else {
      // Conversion still in flight; renderPdf will pick this up.
      this.pendingSlide = state.slide;
      console.log('[PPTX View] setEphemeralState → queued slide', state.slide);
    }
  }

  private revokeBlobUrl(): void {
    if (this.currentBlobUrl) {
      URL.revokeObjectURL(this.currentBlobUrl);
      this.currentBlobUrl = null;
    }
  }

  private renderStatus(text: string): void {
    const root = this.containerEl.children[1] as HTMLElement;
    root.empty();
    root.createDiv({ cls: 'pptx-status', text });
  }

  private renderError(message: string): void {
    const root = this.containerEl.children[1] as HTMLElement;
    root.empty();
    root.createDiv({ cls: 'pptx-error', text: message });
  }
}
