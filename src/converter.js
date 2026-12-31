import { execFile } from 'node:child_process';
import { promises as fs } from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { promisify } from 'node:util';
import { normalizePptxFileInPlace } from './pptxNormalizer.js';
import { normalizeOdpFileInPlace } from './odpNormalizer.js';

const execFileAsync = promisify(execFile);

const MAX_CONCURRENT = Math.max(1, Number.parseInt(process.env.MAX_CONCURRENT_JOBS || '2', 10) || 2);
const CONVERSION_TIMEOUT_MS = Math.max(
  15_000,
  Number.parseInt(process.env.CONVERSION_TIMEOUT_MS || '120000', 10) || 120_000
);

// Simple async semaphore so parallel LibreOffice jobs never starve RAM
class Semaphore {
  constructor(limit) {
    this.limit = limit;
    this.active = 0;
    this.queue = [];
  }

  async acquire() {
    if (this.active < this.limit) {
      this.active += 1;
      return;
    }
    await new Promise((resolve) => this.queue.push(resolve));
    this.active += 1;
  }

  release() {
    this.active = Math.max(0, this.active - 1);
    const next = this.queue.shift();
    if (next) next();
  }

  get stats() {
    return {
      active: this.active,
      queued: this.queue.length,
      limit: this.limit,
    };
  }
}

export const conversionQueue = new Semaphore(MAX_CONCURRENT);

const ZIP_MAGIC = Buffer.from([0x50, 0x4b, 0x03, 0x04]);
const OLE2_MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

/**
 * Inspects file header magic bytes to confirm genuine .pptx (OOXML ZIP) or .ppt (OLE2 binary).
 */
export async function detectPresentationFormat(filePath, originalName = '') {
  const handle = await fs.open(filePath, 'r');
  try {
    const header = Buffer.alloc(8);
    const { bytesRead } = await handle.read(header, 0, 8, 0);
    if (bytesRead < 4) return null;

    const ext = path.extname(originalName).toLowerCase();
    if (header.subarray(0, 4).equals(ZIP_MAGIC)) {
      // Allow .pptx, .ppsx, .potx (all OOXML presentation ZIP containers)
      if (['.pptx', '.ppsx', '.potx', ''].includes(ext)) return 'PPTX';
      return 'PPTX';
    }
    if (bytesRead >= 8 && header.subarray(0, 8).equals(OLE2_MAGIC)) {
      return 'PPT';
    }
    return null;
  } finally {
    await handle.close();
  }
}

/**
 * Resolves the LibreOffice binary on Linux/macOS/Windows.
 */
async function resolveSofficeBinary() {
  const candidates = [
    process.env.SOFFICE_PATH,
    'soffice',
    'libreoffice',
    '/usr/bin/soffice',
    '/usr/bin/libreoffice',
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
  ].filter(Boolean);

  for (const bin of candidates) {
    try {
      await execFileAsync(bin, ['--version'], { timeout: 5000 });
      return bin;
    } catch {
      // try next candidate
    }
  }
  return null;
}

let cachedSofficePath = null;
let cachedSofficeVersion = null;

export async function getEngineHealth() {
  if (!cachedSofficePath) {
    cachedSofficePath = await resolveSofficeBinary();
  }
  if (cachedSofficePath && !cachedSofficeVersion) {
    try {
      const { stdout } = await execFileAsync(cachedSofficePath, ['--version'], { timeout: 5000 });
      cachedSofficeVersion = stdout.trim();
    } catch {
      cachedSofficeVersion = null;
    }
  }

  let calibriMatch = null;
  try {
    const { stdout } = await execFileAsync('fc-match', ['Calibri'], { timeout: 3000 });
    calibriMatch = stdout.trim();
  } catch {
    calibriMatch = null;
  }

  return {
    ready: Boolean(cachedSofficePath),
    engine: cachedSofficeVersion || 'LibreOffice bulunamadı',
    calibriFont: calibriMatch,
    queue: conversionQueue.stats,
  };
}

/**
 * Builds the LibreOffice impress_pdf_Export filter argument preserving original slide fidelity.
 */
export function buildPdfFilterArg({ quality = 'lossless', includeNotes = false, pdfA = false } = {}) {
  const isLossless = quality !== 'balanced';

  const filterData = {
    UseLosslessCompression: { type: 'boolean', value: String(isLossless) },
    ReduceImageResolution: { type: 'boolean', value: String(!isLossless) },
    EmbedStandardFonts: { type: 'boolean', value: 'true' },
    ExportBookmarks: { type: 'boolean', value: 'true' },
    ExportNotesPages: { type: 'boolean', value: String(Boolean(includeNotes)) },
    ExportHiddenSlides: { type: 'boolean', value: 'false' },
    UseTaggedPDF: { type: 'boolean', value: 'true' },
    SelectPdfVersion: { type: 'long', value: pdfA ? '2' : '0' },
  };

  if (!isLossless) {
    filterData.Quality = { type: 'long', value: '92' };
    filterData.MaxImageResolution = { type: 'long', value: '300' };
  }

  return `pdf:impress_pdf_Export:${JSON.stringify(filterData)}`;
}

/**
 * Extracts exact page count and page dimensions from a generated PDF using pdfinfo (poppler-utils),
 * with a lightweight fallback parser if pdfinfo is absent.
 */
export async function inspectPdfMetadata(pdfPath) {
  try {
    const { stdout } = await execFileAsync('pdfinfo', [pdfPath], { timeout: 10_000 });
    const pagesMatch = stdout.match(/^Pages:\s+(\d+)/m);
    const sizeMatch = stdout.match(/^Page size:\s+(.+)$/m);
    return {
      pageCount: pagesMatch ? Number.parseInt(pagesMatch[1], 10) : null,
      pageSize: sizeMatch ? sizeMatch[1].trim() : null,
    };
  } catch {
    try {
      const buf = await fs.readFile(pdfPath);
      const text = buf.toString('latin1');
      const matches = text.match(/\/Type\s*\/Page\b/g);
      return {
        pageCount: matches ? matches.length : null,
        pageSize: null,
      };
    } catch {
      return { pageCount: null, pageSize: null };
    }
  }
}

/**
 * Converts a .ppt or .pptx file to an original-fidelity PDF using an isolated LibreOffice profile.
 */
export async function convertPresentationToPdf({
  inputPath,
  originalName,
  outputDir,
  quality = 'lossless',
  includeNotes = false,
  pdfA = false,
}) {
  const format = await detectPresentationFormat(inputPath, originalName);
  if (!format) {
    const err = new Error('Geçersiz dosya biçimi. Lütfen gerçek bir .ppt veya .pptx dosyası yükleyin.');
    err.statusCode = 400;
    throw err;
  }

  if (!cachedSofficePath) {
    cachedSofficePath = await resolveSofficeBinary();
  }
  if (!cachedSofficePath) {
    const err = new Error('LibreOffice dönüştürme motoru sunucuda kurulu değil.');
    err.statusCode = 503;
    throw err;
  }

  const jobId = crypto.randomUUID().slice(0, 12);
  const workDir = await fs.mkdtemp(path.join(os.tmpdir(), `slidenotes-job-${jobId}-`));
  const profileDir = path.join(workDir, 'lo-profile');
  const stageExt = format === 'PPT' ? '.ppt' : '.pptx';
  const stagedInput = path.join(workDir, `input${stageExt}`);
  const startedAt = Date.now();

  await conversionQueue.acquire();
  try {
    await fs.mkdir(profileDir, { recursive: true });
    await fs.copyFile(inputPath, stagedInput);

    const profileUrl = `file://${profileDir}`;
    const sofficeEnv = {
      ...process.env,
      HOME: workDir,
      SAL_USE_VCLPLUGIN: 'svp',
    };
    const baseSofficeFlags = [
      '--headless',
      '--invisible',
      '--nologo',
      '--nodefault',
      '--norestore',
      '--nolockcheck',
      `-env:UserInstallation=${profileUrl}`,
    ];

    let conversionSource = stagedInput;
    let normalizedParagraphs = 0;

    if (format === 'PPTX') {
      try {
        const res = await normalizePptxFileInPlace(stagedInput);
        normalizedParagraphs = res.fixedParagraphs;
      } catch {
        // Fallback safely to the untouched original PPTX if archive structure is unusual
        await fs.copyFile(inputPath, stagedInput);
      }
    } else if (format === 'PPT') {
      // Probe legacy .ppt via LibreOffice's native lossless .odp format to detect & fix
      // uniform-baseline overflow paragraphs without cross-format .pptx export regressions.
      try {
        const probeDir = path.join(workDir, 'ppt-probe');
        await fs.mkdir(probeDir, { recursive: true });
        await execFileAsync(
          cachedSofficePath,
          [...baseSofficeFlags, '--convert-to', 'odp', '--outdir', probeDir, stagedInput],
          {
            timeout: CONVERSION_TIMEOUT_MS,
            maxBuffer: 10 * 1024 * 1024,
            env: sofficeEnv,
          }
        );
        const probeOdp = path.join(probeDir, 'input.odp');
        const res = await normalizeOdpFileInPlace(probeOdp);
        if (res.fixedParagraphs > 0) {
          conversionSource = probeOdp;
          normalizedParagraphs = res.fixedParagraphs;
        }
      } catch {
        conversionSource = stagedInput;
      }
    }

    const filterArg = buildPdfFilterArg({ quality, includeNotes, pdfA });
    const args = [
      ...baseSofficeFlags,
      '--convert-to',
      filterArg,
      '--outdir',
      workDir,
      conversionSource,
    ];

    try {
      await execFileAsync(cachedSofficePath, args, {
        timeout: CONVERSION_TIMEOUT_MS,
        maxBuffer: 10 * 1024 * 1024,
        env: sofficeEnv,
      });
    } catch (execErr) {
      const stderr = execErr?.stderr ? String(execErr.stderr).trim() : '';
      const detail = execErr?.killed
        ? 'Dönüştürme zaman aşımına uğradı. Daha küçük bir dosya ile tekrar deneyin.'
        : stderr || execErr.message || 'LibreOffice dönüştürme hatası.';
      const err = new Error(`PDF dönüştürme başarısız: ${detail}`);
      err.statusCode = 500;
      throw err;
    }

    const generatedPdf = path.join(workDir, 'input.pdf');
    let pdfStat;
    try {
      pdfStat = await fs.stat(generatedPdf);
    } catch {
      const err = new Error('Sunum işlendi ancak PDF çıktısı oluşturulamadı. Dosya bozuk veya parola korumalı olabilir.');
      err.statusCode = 422;
      throw err;
    }

    if (pdfStat.size === 0) {
      const err = new Error('Oluşturulan PDF boş. Lütfen sunum dosyasını kontrol edin.');
      err.statusCode = 422;
      throw err;
    }

    await fs.mkdir(outputDir, { recursive: true });
    const finalPdfPath = path.join(outputDir, `${jobId}.pdf`);
    await fs.copyFile(generatedPdf, finalPdfPath);

    const meta = await inspectPdfMetadata(finalPdfPath);
    const inputStat = await fs.stat(inputPath);
    const durationMs = Date.now() - startedAt;

    return {
      id: jobId,
      format,
      pdfPath: finalPdfPath,
      originalSize: inputStat.size,
      pdfSize: pdfStat.size,
      pageCount: meta.pageCount,
      pageSize: meta.pageSize,
      durationMs,
      quality: quality === 'balanced' ? 'balanced' : 'lossless',
      includeNotes: Boolean(includeNotes),
      pdfA: Boolean(pdfA),
      normalizedParagraphs,
    };
  } finally {
    conversionQueue.release();
    await fs.rm(workDir, { recursive: true, force: true }).catch(() => {});
  }
}
