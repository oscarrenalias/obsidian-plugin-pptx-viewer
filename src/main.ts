import { Plugin, Notice } from 'obsidian';
import { PptxView, PPTX_VIEW_TYPE } from './PptxView';
import { cleanupOldCache, clearCache, getCacheStats } from './converter';
import { pptxEmbedPostProcessor } from './embed';

export default class PowerPointPlugin extends Plugin {
  onload() {
    console.log('[PPTX Plugin] Loading PowerPoint Viewer plugin');

    // Sweep cached PDFs older than 7 days.
    cleanupOldCache(7);

    this.registerView(PPTX_VIEW_TYPE, (leaf) => new PptxView(leaf));
    this.registerExtensions(['pptx', 'ppt'], PPTX_VIEW_TYPE);

    // Render `![[deck.pptx]]` and `![[deck.pptx#slide=N]]` embeds in reading mode.
    this.registerMarkdownPostProcessor(pptxEmbedPostProcessor(this.app));

    this.addCommand({
      id: 'open-pptx-file',
      name: 'Open PowerPoint file',
      callback: () => {
        const file = this.app.workspace.getActiveFile();
        if (file && (file.extension === 'pptx' || file.extension === 'ppt')) {
          void this.app.workspace.getLeaf('tab').openFile(file, { active: true });
        }
      }
    });

    this.addCommand({
      id: 'clear-pptx-cache',
      name: 'Clear PowerPoint cache',
      callback: () => {
        const stats = getCacheStats();
        const sizeMB = (stats.totalSize / (1024 * 1024)).toFixed(2);
        clearCache();
        new Notice(`Cleared PowerPoint cache: ${stats.count} files (${sizeMB} MB)`);
      }
    });
  }

  onunload() {
    console.log('[PPTX Plugin] Unloading');
  }
}
