import { exec } from 'child_process';
import { promisify } from 'util';
import * as path from 'path';
import * as fs from 'fs';
import * as os from 'os';
import * as crypto from 'crypto';

const execAsync = promisify(exec);

const CACHE_DIR = path.join(os.tmpdir(), 'obsidian-pptx-cache');

export interface ConversionResult {
  success: boolean;
  pdfPath?: string;
  error?: string;
  fromCache?: boolean;
}

// ---------- Public API ----------

/**
 * Convert a .pptx/.ppt to a cached PDF. Idempotent and safe to call
 * concurrently: duplicate calls for the same path share a single Promise,
 * and all LibreOffice invocations are serialized through a global queue
 * (soffice doesn't tolerate concurrent instances).
 */
export function convertPptxToPdf(pptxPath: string): Promise<ConversionResult> {
  const existing = inFlightConversions.get(pptxPath);
  if (existing) return existing;

  const promise = doConvertPptxToPdf(pptxPath);
  inFlightConversions.set(pptxPath, promise);
  void promise.finally(() => inFlightConversions.delete(pptxPath));
  return promise;
}

/** Remove cached PDFs older than `daysOld` (mtime-based). */
export function cleanupOldCache(daysOld: number = 7): void {
  try {
    if (!fs.existsSync(CACHE_DIR)) return;

    const cutoff = Date.now() - daysOld * 24 * 60 * 60 * 1000;
    let deleted = 0;

    for (const file of fs.readdirSync(CACHE_DIR)) {
      const fp = path.join(CACHE_DIR, file);
      if (fs.statSync(fp).mtimeMs < cutoff) {
        fs.unlinkSync(fp);
        deleted++;
      }
    }

    if (deleted > 0) {
      console.log(`[PPTX Converter] Cleaned up ${deleted} old cached PDF(s)`);
    }
  } catch (e) {
    console.error('[PPTX Converter] Error cleaning cache:', e);
  }
}

/** Remove every file under the cache directory. */
export function clearCache(): void {
  try {
    if (!fs.existsSync(CACHE_DIR)) return;
    for (const file of fs.readdirSync(CACHE_DIR)) {
      fs.unlinkSync(path.join(CACHE_DIR, file));
    }
    console.log('[PPTX Converter] Cache cleared');
  } catch (e) {
    console.error('[PPTX Converter] Error clearing cache:', e);
  }
}

/** Summary stats for the cache directory. */
export function getCacheStats(): { count: number; totalSize: number; path: string } {
  try {
    if (!fs.existsSync(CACHE_DIR)) {
      return { count: 0, totalSize: 0, path: CACHE_DIR };
    }
    const files = fs.readdirSync(CACHE_DIR);
    let totalSize = 0;
    for (const file of files) {
      totalSize += fs.statSync(path.join(CACHE_DIR, file)).size;
    }
    return { count: files.length, totalSize, path: CACHE_DIR };
  } catch {
    return { count: 0, totalSize: 0, path: CACHE_DIR };
  }
}

// ---------- Internals ----------

// Per-file in-flight dedup: multiple callers asking to convert the same .pptx
// concurrently share a single Promise. A markdown note with 5 embeds of one
// deck triggers exactly one conversion.
const inFlightConversions = new Map<string, Promise<ConversionResult>>();

// Global LibreOffice serialization. soffice doesn't tolerate concurrent
// invocations (the second one fails with "source file could not be loaded"
// because they fight over the user profile), so we funnel LO calls through a
// single FIFO chain.
let libreOfficeChain: Promise<unknown> = Promise.resolve();

function queueLibreOffice<T>(fn: () => Promise<T>): Promise<T> {
  const next = libreOfficeChain.then(fn, fn);
  // Swallow rejections on the chain itself so one failed call doesn't
  // permanently block subsequent ones. The caller still receives the original
  // error via `next`.
  libreOfficeChain = next.catch(() => undefined);
  return next;
}

async function doConvertPptxToPdf(pptxPath: string): Promise<ConversionResult> {
  try {
    const fileHash = getFileHash(pptxPath);

    const cachedPdf = getCachedPdf(pptxPath, fileHash);
    if (cachedPdf) {
      return { success: true, pdfPath: cachedPdf, fromCache: true };
    }

    if (isEncryptedOrRightsProtected(pptxPath)) {
      return {
        success: false,
        error: 'This file is encrypted or rights-protected (password, certificate, or ' +
          'Microsoft IRM / Azure Information Protection) and cannot be converted automatically. ' +
          'Open it in Microsoft PowerPoint to view, or ask the sender for an unprotected copy.'
      };
    }

    console.log('[PPTX Converter] No cache found, converting...');
    ensureCacheDir();

    const ext = path.extname(pptxPath);
    const baseName = path.basename(pptxPath, ext);
    const outputPdfPath = path.join(CACHE_DIR, `${baseName}_${fileHash}.pdf`);

    const loPath = await resolveLibreOffice();
    if (!loPath) {
      return {
        success: false,
        error: 'LibreOffice not found. Install it to enable PowerPoint conversion:\n' +
          '  macOS:   brew install --cask libreoffice\n' +
          '  Linux:   sudo apt install libreoffice\n' +
          '  Windows: https://www.libreoffice.org/'
      };
    }

    return await queueLibreOffice(() =>
      runLibreOfficeConvert(loPath, pptxPath, CACHE_DIR, baseName, outputPdfPath)
    );
  } catch (error: unknown) {
    const errorMessage = error instanceof Error ? error.message : 'Unknown error';
    console.error('[PPTX Converter] Error during conversion:', error);
    return { success: false, error: `Conversion failed: ${errorMessage}` };
  }
}

function ensureCacheDir(): void {
  if (!fs.existsSync(CACHE_DIR)) {
    fs.mkdirSync(CACHE_DIR, { recursive: true });
    console.log('[PPTX Converter] Created cache directory:', CACHE_DIR);
  }
}

function getFileHash(filePath: string): string {
  const hash = crypto.createHash('md5');
  hash.update(fs.readFileSync(filePath));
  return hash.digest('hex');
}

function getCachedPdf(pptxPath: string, fileHash: string): string | null {
  ensureCacheDir();
  const ext = path.extname(pptxPath);
  const baseName = path.basename(pptxPath, ext);
  const cachedPdfPath = path.join(CACHE_DIR, `${baseName}_${fileHash}.pdf`);
  if (fs.existsSync(cachedPdfPath)) {
    console.log('[PPTX Converter] Found cached PDF:', cachedPdfPath);
    return cachedPdfPath;
  }
  return null;
}

/**
 * Detect encrypted Office files that LibreOffice cannot open. Covers:
 *  - Microsoft IRM / Azure Information Protection (XrML license block, ASCII)
 *  - Standard Office 2007+ encryption (CFB streams named EncryptedPackage,
 *    EncryptionInfo, DataSpaces — stored as UTF-16LE inside the container)
 *
 * Both cases produce the same opaque "source file could not be loaded" error
 * from soffice, so we intercept them and surface an actionable message.
 */
function isEncryptedOrRightsProtected(filePath: string): boolean {
  try {
    // CFB stream directory and any XrML license block both live near the
    // start of the file; 256 KB is plenty.
    const buf = Buffer.alloc(256 * 1024);
    const fd = fs.openSync(filePath, 'r');
    try {
      const bytesRead = fs.readSync(fd, buf, 0, buf.length, 0);
      const chunk = buf.slice(0, bytesRead);

      // IRM / AIP markers live inside ASCII XML payloads.
      for (const m of ['<XrML', 'Microsoft Rights Label']) {
        if (chunk.indexOf(m, 0, 'utf8') !== -1) return true;
      }
      // Office-encryption CFB stream names — stored UTF-16LE.
      for (const m of ['EncryptedPackage', 'EncryptionInfo', 'DataSpaces']) {
        if (chunk.indexOf(m, 0, 'utf16le') !== -1) return true;
      }

      return false;
    } finally {
      fs.closeSync(fd);
    }
  } catch {
    return false;
  }
}

// Module-level cache for the discovered LibreOffice path.
// undefined = not yet probed; null = probed and confirmed unavailable.
let resolvedLoPath: string | null | undefined = undefined;

async function resolveLibreOffice(): Promise<string | null> {
  if (resolvedLoPath !== undefined) return resolvedLoPath;

  for (const candidate of getLibreOfficePaths()) {
    // Skip absolute paths that don't exist on disk to keep the logs clean.
    // Bare names (e.g. "soffice") fall through to PATH resolution by the shell.
    if (path.isAbsolute(candidate) && !fs.existsSync(candidate)) continue;

    try {
      await execAsync(`"${candidate}" --version`, { windowsHide: true, timeout: 10000 });
      console.log(`[PPTX Converter] Found LibreOffice at: ${candidate}`);
      resolvedLoPath = candidate;
      return candidate;
    } catch {
      // Bare name didn't resolve; try the next candidate quietly.
    }
  }

  resolvedLoPath = null;
  return null;
}

function getLibreOfficePaths(): string[] {
  const platform = process.platform;
  if (platform === 'darwin') {
    return [
      '/Applications/LibreOffice.app/Contents/MacOS/soffice',
      '/opt/homebrew/bin/soffice',  // Apple Silicon Homebrew
      '/usr/local/bin/soffice',     // Intel Homebrew
      'soffice'
    ];
  }
  if (platform === 'win32') {
    return [
      'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
      'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
      'soffice'
    ];
  }
  return [
    '/usr/bin/soffice',
    '/usr/bin/libreoffice',
    'soffice',
    'libreoffice'
  ];
}

async function runLibreOfficeConvert(
  loPath: string,
  pptxPath: string,
  cacheDir: string,
  baseName: string,
  outputPdfPath: string
): Promise<ConversionResult> {
  // Use --convert-to (not --print-to-file). The print path forces output onto
  // the system default paper size (A4 portrait), so landscape slides get
  // rendered sideways. --convert-to uses the slide's own dimensions, giving
  // a properly-oriented PDF page per slide.
  const filterData = [
    'ExportNotesPages=false',
    'Quality=100',
    'ReduceImageResolution=false',
    'MaxImageResolution=600',
    'EmbedStandardFonts=true',
    'UseLosslessCompression=true',
    'IsSkipEmptyPages=false',
    'ExportBookmarks=true',
    'OpenBookmarkLevels=-1',
    'ExportFormFields=true',
    'SelectPdfVersion=1'  // PDF 1.5 for compatibility
  ].join(':');
  const command = `"${loPath}" --headless --convert-to "pdf:impress_pdf_Export:${filterData}" --outdir "${cacheDir}" "${pptxPath}"`;
  console.log('[PPTX Converter] Running soffice convert-to…');

  try {
    const { stderr } = await execAsync(command, { windowsHide: true, timeout: 90000 });

    const generatedPdf = path.join(cacheDir, `${baseName}.pdf`);
    if (fs.existsSync(generatedPdf)) {
      fs.renameSync(generatedPdf, outputPdfPath);
      console.log('[PPTX Converter] Conversion successful, cached at:', outputPdfPath);
      return { success: true, pdfPath: outputPdfPath, fromCache: false };
    }

    const reason = (stderr || '').trim() || '(no stderr)';
    console.error('[PPTX Converter] convert-to produced no PDF. stderr:', reason);
    return {
      success: false,
      error: `LibreOffice ran but produced no PDF output.\n\nsoffice stderr:\n${reason}`
    };
  } catch (e) {
    const reason = describeExecError(e);
    console.error('[PPTX Converter] convert-to failed:', reason);
    return {
      success: false,
      error: `LibreOffice failed to convert this file.\n\n${reason}`
    };
  }
}

function describeExecError(e: unknown): string {
  if (typeof e === 'object' && e !== null) {
    const err = e as { stderr?: string; stdout?: string; message?: string };
    const stderr = (err.stderr || '').trim();
    if (stderr) return stderr;
    if (err.message) return err.message;
  }
  return String(e);
}
