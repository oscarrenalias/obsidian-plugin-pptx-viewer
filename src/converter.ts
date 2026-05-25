import { exec } from 'child_process';
import { promisify } from 'util';
import * as path from 'path';
import * as fs from 'fs';
import * as os from 'os';
import * as crypto from 'crypto';

const execAsync = promisify(exec);

export interface ConversionResult {
  success: boolean;
  pdfPath?: string;
  error?: string;
  fromCache?: boolean;
}

// Cache directory for converted PDFs
const CACHE_DIR = path.join(os.tmpdir(), 'obsidian-pptx-cache');

/**
 * Initialize cache directory
 */
function initCacheDir(): void {
  if (!fs.existsSync(CACHE_DIR)) {
    fs.mkdirSync(CACHE_DIR, { recursive: true });
    console.log('[PPTX Converter] Created cache directory:', CACHE_DIR);
  }
}

/**
 * Calculate MD5 hash of a file for cache key
 */
function getFileHash(filePath: string): string {
  const fileBuffer = fs.readFileSync(filePath);
  const hashSum = crypto.createHash('md5');
  hashSum.update(fileBuffer);
  return hashSum.digest('hex');
}

/**
 * Detect encrypted Office files that LibreOffice cannot open. Covers:
 *  - Microsoft IRM / Azure Information Protection (XrML license block, ASCII)
 *  - Standard Office 2007+ encryption (CFB streams named EncryptedPackage,
 *    EncryptionInfo, DataSpaces — stored as UTF-16LE inside the container)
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

      // IRM / AIP markers — these live inside ASCII XML payloads.
      const asciiMarkers = ['<XrML', 'Microsoft Rights Label'];
      for (const m of asciiMarkers) {
        if (chunk.indexOf(m, 0, 'utf8') !== -1) return true;
      }

      // Office-encryption CFB stream names — stored UTF-16LE.
      const cfbMarkers = ['EncryptedPackage', 'EncryptionInfo', 'DataSpaces'];
      for (const m of cfbMarkers) {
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

/**
 * Get cached PDF path if it exists and is valid
 */
function getCachedPdf(pptxPath: string, fileHash: string): string | null {
  initCacheDir();
  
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
 * Main conversion function with caching support
 */
// Per-file in-flight dedup: multiple callers asking to convert the same .pptx
// at the same time share a single Promise, so a markdown note with 5 embeds
// of one deck triggers exactly one conversion.
const inFlightConversions = new Map<string, Promise<ConversionResult>>();

// Global LibreOffice serialization. soffice doesn't tolerate concurrent
// invocations (the second one fails with "source file could not be loaded"
// because it's competing for the user profile), so we funnel all LO calls
// through a single FIFO chain.
let libreOfficeChain: Promise<unknown> = Promise.resolve();

function queueLibreOffice<T>(fn: () => Promise<T>): Promise<T> {
  const next = libreOfficeChain.then(fn, fn);
  // Swallow rejections on the chain itself so one failed call doesn't
  // permanently block subsequent ones. The caller still receives the
  // original error via `next`.
  libreOfficeChain = next.catch(() => undefined);
  return next;
}

export function convertPptxToPdf(pptxPath: string): Promise<ConversionResult> {
  const existing = inFlightConversions.get(pptxPath);
  if (existing) return existing;

  const promise = doConvertPptxToPdf(pptxPath);
  inFlightConversions.set(pptxPath, promise);
  void promise.finally(() => inFlightConversions.delete(pptxPath));
  return promise;
}

async function doConvertPptxToPdf(pptxPath: string): Promise<ConversionResult> {
  try {
    // Calculate file hash for cache key
    const fileHash = getFileHash(pptxPath);

    // Check if we have a cached version
    const cachedPdf = getCachedPdf(pptxPath, fileHash);
    if (cachedPdf) {
      return {
        success: true,
        pdfPath: cachedPdf,
        fromCache: true
      };
    }

    if (isEncryptedOrRightsProtected(pptxPath)) {
      return {
        success: false,
        error: 'This file is encrypted or rights-protected (password, certificate, or ' +
          'Microsoft IRM / Azure Information Protection) and cannot be converted automatically. ' +
          'Open it in Microsoft PowerPoint to view, or ask the sender for an unprotected copy.'
      };
    }

    // No cache, proceed with conversion
    console.log('[PPTX Converter] No cache found, converting...');
    initCacheDir();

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
      tryLibreOfficeConversion(loPath, pptxPath, CACHE_DIR, baseName, outputPdfPath)
    );
  } catch (error: unknown) {
    const errorMessage = error instanceof Error ? error.message : 'Unknown error';
    console.error('[PPTX Converter] Error during conversion:', error);
    return {
      success: false,
      error: `Conversion failed: ${errorMessage}`
    };
  }
}

export interface ThumbnailResult {
  success: boolean;
  pngPath?: string;
  error?: string;
}

// Per-(file, slide) thumbnail dedup. pdftoppm itself tolerates concurrent
// calls (unlike soffice), but if a note has duplicate embeds we still want
// to avoid spawning duplicate processes.
const inFlightThumbnails = new Map<string, Promise<ThumbnailResult>>();

/**
 * Render a single slide of the .pptx as a PNG thumbnail. Reuses the existing
 * PDF conversion + cache; the PNG sits next to the cached PDF and shares its
 * content-hash key, so source edits invalidate both atomically.
 *
 * Requires pdftoppm (poppler-utils): `brew install poppler` on macOS.
 */
export function getSlideThumbnail(
  pptxPath: string,
  slideNum: number
): Promise<ThumbnailResult> {
  const key = `${pptxPath}|p${slideNum}`;
  const existing = inFlightThumbnails.get(key);
  if (existing) return existing;

  const promise = doGetSlideThumbnail(pptxPath, slideNum);
  inFlightThumbnails.set(key, promise);
  void promise.finally(() => inFlightThumbnails.delete(key));
  return promise;
}

async function doGetSlideThumbnail(
  pptxPath: string,
  slideNum: number
): Promise<ThumbnailResult> {
  if (!Number.isInteger(slideNum) || slideNum < 1) {
    return { success: false, error: `Invalid slide number: ${slideNum}` };
  }

  const pdfResult = await convertPptxToPdf(pptxPath);
  if (!pdfResult.success || !pdfResult.pdfPath) {
    return { success: false, error: pdfResult.error ?? 'PDF conversion failed.' };
  }

  // Cache key mirrors the PDF cache key (same basename + hash) so we
  // invalidate the PNG whenever the PDF is invalidated.
  const pdfName = path.basename(pdfResult.pdfPath, '.pdf');
  const pngPath = path.join(CACHE_DIR, `${pdfName}_p${slideNum}.png`);

  if (fs.existsSync(pngPath)) {
    return { success: true, pngPath };
  }

  const pdftoppmPath = await resolvePdftoppm();
  if (!pdftoppmPath) {
    return {
      success: false,
      error: 'pdftoppm not found. Install poppler-utils to enable thumbnails ' +
        '(macOS: brew install poppler).'
    };
  }

  // pdftoppm writes <prefix>-<N>.png (zero-padded width depends on total page
  // count). Use a unique prefix in CACHE_DIR, then rename whatever it produced
  // to our canonical filename.
  const tmpPrefix = path.join(CACHE_DIR, `${pdfName}_thumb_${Date.now()}`);
  const command = `"${pdftoppmPath}" -png -r 100 -f ${slideNum} -l ${slideNum} "${pdfResult.pdfPath}" "${tmpPrefix}"`;
  console.log('[PPTX Converter] Generating thumbnail:', command);

  try {
    await execAsync(command, { windowsHide: true, timeout: 30000 });
  } catch (e) {
    const reason = describeExecError(e);
    return { success: false, error: `pdftoppm failed: ${reason}` };
  }

  // Find whichever filename pdftoppm actually wrote (zero-padding varies).
  const dir = path.dirname(tmpPrefix);
  const prefixName = path.basename(tmpPrefix);
  const produced = fs.readdirSync(dir).find(f => f.startsWith(prefixName) && f.endsWith('.png'));
  if (!produced) {
    return { success: false, error: `pdftoppm produced no output for slide ${slideNum}.` };
  }

  fs.renameSync(path.join(dir, produced), pngPath);
  return { success: true, pngPath };
}

// Module-level cache for the discovered LibreOffice path.
// undefined = not yet probed; null = probed and confirmed unavailable.
let resolvedLoPath: string | null | undefined = undefined;

async function resolveLibreOffice(): Promise<string | null> {
  if (resolvedLoPath !== undefined) return resolvedLoPath;

  for (const candidate of getLibreOfficePaths()) {
    // Skip absolute paths that don't exist on disk so we don't generate
    // noisy "Failed with ..." errors for paths that obviously aren't there.
    // Bare names (e.g. "soffice") are resolved via the shell's PATH.
    if (path.isAbsolute(candidate) && !fs.existsSync(candidate)) continue;

    try {
      await execAsync(`"${candidate}" --version`, { windowsHide: true, timeout: 10000 });
      console.log(`[PPTX Converter] Found LibreOffice at: ${candidate}`);
      resolvedLoPath = candidate;
      return candidate;
    } catch {
      // PATH-resolved name didn't resolve; try the next candidate quietly.
    }
  }

  resolvedLoPath = null;
  return null;
}

// Module-level cache for the discovered pdftoppm path. macOS GUI apps don't
// inherit the user's shell PATH, so bare "pdftoppm" misses Homebrew installs.
// We probe absolute paths first.
let resolvedPdftoppmPath: string | null | undefined = undefined;

async function resolvePdftoppm(): Promise<string | null> {
  if (resolvedPdftoppmPath !== undefined) return resolvedPdftoppmPath;

  const candidates = process.platform === 'win32'
    ? ['pdftoppm.exe', 'pdftoppm']
    : [
        '/opt/homebrew/bin/pdftoppm',  // Apple Silicon Homebrew
        '/usr/local/bin/pdftoppm',     // Intel Homebrew / common Linux
        '/usr/bin/pdftoppm',           // distro-packaged Linux
        'pdftoppm'                     // bare PATH fallback
      ];

  for (const candidate of candidates) {
    if (path.isAbsolute(candidate) && !fs.existsSync(candidate)) continue;
    try {
      await execAsync(`"${candidate}" -v`, { windowsHide: true, timeout: 5000 });
      console.log(`[PPTX Converter] Found pdftoppm at: ${candidate}`);
      resolvedPdftoppmPath = candidate;
      return candidate;
    } catch {
      // Try the next candidate quietly.
    }
  }

  resolvedPdftoppmPath = null;
  return null;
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

async function tryLibreOfficeConversion(
  loPath: string,
  pptxPath: string,
  cacheDir: string,
  baseName: string,
  outputPdfPath: string
): Promise<ConversionResult> {
  // Use --convert-to (not --print-to-file). The print path forces output onto
  // the system default paper size (A4 portrait), so landscape slides get
  // rendered sideways. --convert-to uses the slide's own dimensions, giving
  // us a properly-oriented PDF page per slide.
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
  console.log('[PPTX Converter] Trying convert-to method...');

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

function getLibreOfficePaths(): string[] {
  const platform = process.platform;

  if (platform === 'darwin') {
    return [
      '/Applications/LibreOffice.app/Contents/MacOS/soffice',
      '/opt/homebrew/bin/soffice',  // Apple Silicon Homebrew
      '/usr/local/bin/soffice',     // Intel Homebrew
      'soffice'
    ];
  } else if (platform === 'win32') {
    return [
      'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
      'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
      'soffice'
    ];
  } else {
    return [
      '/usr/bin/soffice',
      '/usr/bin/libreoffice',
      'soffice',
      'libreoffice'
    ];
  }
}

/**
 * Clean up old cached PDFs (older than specified days)
 */
export function cleanupOldCache(daysOld: number = 7): void {
  try {
    if (!fs.existsSync(CACHE_DIR)) {
      return;
    }
    
    const now = Date.now();
    const maxAge = daysOld * 24 * 60 * 60 * 1000; // Convert days to milliseconds
    
    const files = fs.readdirSync(CACHE_DIR);
    let deletedCount = 0;
    
    for (const file of files) {
      const filePath = path.join(CACHE_DIR, file);
      const stats = fs.statSync(filePath);
      
      if (now - stats.mtimeMs > maxAge) {
        fs.unlinkSync(filePath);
        deletedCount++;
      }
    }
    
    if (deletedCount > 0) {
      console.log(`[PPTX Converter] Cleaned up ${deletedCount} old cached PDF(s)`);
    }
  } catch (e) {
    console.error('[PPTX Converter] Error cleaning cache:', e);
  }
}

/**
 * Clear entire cache directory
 */
export function clearCache(): void {
  try {
    if (fs.existsSync(CACHE_DIR)) {
      const files = fs.readdirSync(CACHE_DIR);
      for (const file of files) {
        fs.unlinkSync(path.join(CACHE_DIR, file));
      }
      console.log('[PPTX Converter] Cache cleared');
    }
  } catch (e) {
    console.error('[PPTX Converter] Error clearing cache:', e);
  }
}

/**
 * Get cache statistics
 */
export function getCacheStats(): { count: number; totalSize: number; path: string } {
  try {
    if (!fs.existsSync(CACHE_DIR)) {
      return { count: 0, totalSize: 0, path: CACHE_DIR };
    }
    
    const files = fs.readdirSync(CACHE_DIR);
    let totalSize = 0;
    
    for (const file of files) {
      const stats = fs.statSync(path.join(CACHE_DIR, file));
      totalSize += stats.size;
    }
    
    return {
      count: files.length,
      totalSize,
      path: CACHE_DIR
    };
  } catch {
    return { count: 0, totalSize: 0, path: CACHE_DIR };
  }
}
