import { FileView, FileSystemAdapter, WorkspaceLeaf, TFile } from 'obsidian';
import { convertPptxToPdf } from './converter';

export const PPTX_VIEW_TYPE = 'pptx-view';

/**
 * Thin shim that converts a .pptx/.ppt to PDF on open and hands the result
 * off to Obsidian's built-in PDF viewer. No custom rendering — pdf.js, the
 * thumbnails sidebar, the toolbar, the keyboard handlers all live inside
 * Obsidian's PDF view now.
 */
export class PptxView extends FileView {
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
    this.renderStatus('Converting presentation…');

    const adapter = this.app.vault.adapter;
    if (!(adapter instanceof FileSystemAdapter)) {
      this.renderError('PowerPoint viewer requires desktop Obsidian (filesystem access).');
      return;
    }

    const pptxPath = `${adapter.getBasePath()}/${file.path}`;
    console.log('[PPTX View] resolved absolute path:', pptxPath);

    console.log('[PPTX View] calling convertPptxToPdf…');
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

    // Primary path: swap this leaf to Obsidian's built-in PDF view so the
    // user gets the same pdf.js-based UX (thumbnails, search, theming) as
    // any other PDF in the vault.
    try {
      console.log('[PPTX View] attempting setViewState → pdf for:', result.pdfPath);
      await this.leaf.setViewState({
        type: 'pdf',
        state: { file: result.pdfPath }
      });
      console.log('[PPTX View] setViewState → pdf succeeded');
      return;
    } catch (e) {
      console.warn('[PPTX View] setViewState → pdf rejected, using iframe fallback:', e);
    }

    // Fallback: render the PDF via an <iframe> using Chromium's native PDF
    // viewer. Used when Obsidian's PDF view won't accept the out-of-vault
    // absolute path of our cache.
    console.log('[PPTX View] rendering iframe fallback for:', result.pdfPath);
    this.renderIframe(result.pdfPath);
  }

  async onUnloadFile(_file: TFile): Promise<void> {
    const root = this.containerEl.children[1] as HTMLElement;
    root.empty();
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

  private renderIframe(pdfPath: string): void {
    const root = this.containerEl.children[1] as HTMLElement;
    root.empty();
    root.addClass('pptx-iframe-container');
    const iframe = root.createEl('iframe', { cls: 'pptx-iframe' });
    iframe.src = `file://${encodeURI(pdfPath)}`;
  }
}
