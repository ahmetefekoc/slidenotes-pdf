import express from 'express';
import helmet from 'helmet';
import multer from 'multer';
import archiver from 'archiver';
import { promises as fs } from 'node:fs';
import { createReadStream } from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath } from 'node:url';
import { convertPresentationToPdf, getEngineHealth } from './converter.js';
import { generateSamplePptx } from './sampleDeck.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, '..');
const PUBLIC_DIR = path.join(ROOT_DIR, 'public');

const PORT = Number.parseInt(process.env.PORT || '3000', 10) || 3000;
const MAX_FILE_SIZE_MB = Number.parseInt(process.env.MAX_FILE_SIZE_MB || '100', 10) || 100;
const FILE_TTL_MS = (Number.parseInt(process.env.FILE_TTL_MINUTES || '20', 10) || 20) * 60 * 1000;

const STORAGE_ROOT = path.join(os.tmpdir(), 'slidenotes-pdf');
const UPLOAD_DIR = path.join(STORAGE_ROOT, 'uploads');
const OUTPUT_DIR = path.join(STORAGE_ROOT, 'outputs');

await fs.mkdir(UPLOAD_DIR, { recursive: true });
await fs.mkdir(OUTPUT_DIR, { recursive: true });

// In-memory registry of converted PDFs with automatic TTL expiration
const fileRegistry = new Map();

function decodeUploadedFilename(rawName) {
  if (!rawName) return 'sunum.pptx';
  // Multer decodes multipart headers as latin1; recover UTF-8 for Turkish filenames
  try {
    const decoded = Buffer.from(rawName, 'latin1').toString('utf8');
    if (decoded.includes('\uFFFD')) return rawName;
    return decoded;
  } catch {
    return rawName;
  }
}

function buildPdfDownloadName(originalName) {
  const base = path.basename(originalName || 'sunum').replace(/\.(pptx|ppt|ppsx|potx)$/i, '').trim();
  const safe = (base || 'sunum').replace(/[\\/:*?"<>|\x00-\x1f]/g, '_');
  return `${safe}.pdf`;
}

function setContentDisposition(res, dispositionType, filename) {
  const asciiFallback = filename
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^\x20-\x7E]/g, '_')
    .replace(/["\\]/g, '_');
  const encodedUtf8 = encodeURIComponent(filename);
  res.setHeader(
    'Content-Disposition',
    `${dispositionType}; filename="${asciiFallback}"; filename*=UTF-8''${encodedUtf8}`
  );
}

const upload = multer({
  dest: UPLOAD_DIR,
  limits: {
    fileSize: MAX_FILE_SIZE_MB * 1024 * 1024,
    files: 1,
  },
});

const app = express();
app.disable('x-powered-by');

app.use(
  helmet({
    contentSecurityPolicy: {
      directives: {
        defaultSrc: ["'self'"],
        scriptSrc: ["'self'"],
        styleSrc: ["'self'", "'unsafe-inline'", 'https://fonts.googleapis.com'],
        fontSrc: ["'self'", 'https://fonts.gstatic.com'],
        imgSrc: ["'self'", 'data:', 'blob:'],
        frameSrc: ["'self'", 'blob:'],
        objectSrc: ["'self'", 'blob:'],
        connectSrc: ["'self'"],
        upgradeInsecureRequests: null,
      },
    },
    crossOriginEmbedderPolicy: false,
    hsts: process.env.NODE_ENV === 'production',
  })
);

app.use(express.json({ limit: '1mb' }));
app.use(express.static(PUBLIC_DIR));

app.get('/api/health', async (_req, res) => {
  const health = await getEngineHealth();
  res.status(health.ready ? 200 : 503).json({
    ...health,
    appVersion: '1.3.0',
    maxFileSizeMb: MAX_FILE_SIZE_MB,
    fileTtlMinutes: Math.round(FILE_TTL_MS / 60_000),
    activeFiles: fileRegistry.size,
  });
});

function parseBool(val) {
  return val === true || val === 'true' || val === '1' || val === 'on';
}

app.post('/api/convert', (req, res) => {
  upload.single('file')(req, res, async (uploadErr) => {
    if (uploadErr) {
      if (uploadErr.code === 'LIMIT_FILE_SIZE') {
        return res.status(413).json({
          error: `Dosya boyutu çok büyük. Maksimum izin verilen boyut ${MAX_FILE_SIZE_MB} MB.`,
        });
      }
      return res.status(400).json({ error: uploadErr.message || 'Dosya yüklenemedi.' });
    }

    if (!req.file) {
      return res.status(400).json({ error: 'Lütfen bir .ppt veya .pptx dosyası seçin.' });
    }

    const uploadedPath = req.file.path;
    const originalName = decodeUploadedFilename(req.file.originalname);
    const quality = req.body?.quality === 'balanced' ? 'balanced' : 'lossless';
    const includeNotes = parseBool(req.body?.includeNotes);
    const pdfA = parseBool(req.body?.pdfA);

    try {
      const result = await convertPresentationToPdf({
        inputPath: uploadedPath,
        originalName,
        outputDir: OUTPUT_DIR,
        quality,
        includeNotes,
        pdfA,
      });

      const pdfName = buildPdfDownloadName(originalName);
      const expiresAt = Date.now() + FILE_TTL_MS;

      fileRegistry.set(result.id, {
        id: result.id,
        pdfPath: result.pdfPath,
        pdfName,
        originalName,
        expiresAt,
      });

      res.json({
        id: result.id,
        originalName,
        pdfName,
        format: result.format,
        pageCount: result.pageCount,
        pageSize: result.pageSize,
        originalSize: result.originalSize,
        pdfSize: result.pdfSize,
        durationMs: result.durationMs,
        quality: result.quality,
        includeNotes: result.includeNotes,
        pdfA: result.pdfA,
        expiresAt,
        previewUrl: `/api/files/${result.id}/preview`,
        downloadUrl: `/api/files/${result.id}/download`,
      });
    } catch (err) {
      const status = err.statusCode || 500;
      res.status(status).json({ error: err.message || 'Dönüştürme sırasında beklenmeyen bir hata oluştu.' });
    } finally {
      await fs.rm(uploadedPath, { force: true }).catch(() => {});
    }
  });
});

app.post('/api/convert-sample', async (req, res) => {
  const quality = req.body?.quality === 'balanced' ? 'balanced' : 'lossless';
  const includeNotes = parseBool(req.body?.includeNotes);
  const pdfA = parseBool(req.body?.pdfA);
  const samplePath = path.join(UPLOAD_DIR, `sample-${Date.now()}.pptx`);
  const originalName = 'SlideNotes_Ornek_Sunum.pptx';

  try {
    await generateSamplePptx(samplePath);
    const result = await convertPresentationToPdf({
      inputPath: samplePath,
      originalName,
      outputDir: OUTPUT_DIR,
      quality,
      includeNotes,
      pdfA,
    });

    const pdfName = buildPdfDownloadName(originalName);
    const expiresAt = Date.now() + FILE_TTL_MS;

    fileRegistry.set(result.id, {
      id: result.id,
      pdfPath: result.pdfPath,
      pdfName,
      originalName,
      expiresAt,
    });

    res.json({
      id: result.id,
      originalName,
      pdfName,
      format: result.format,
      pageCount: result.pageCount,
      pageSize: result.pageSize,
      originalSize: result.originalSize,
      pdfSize: result.pdfSize,
      durationMs: result.durationMs,
      quality: result.quality,
      includeNotes: result.includeNotes,
      pdfA: result.pdfA,
      expiresAt,
      previewUrl: `/api/files/${result.id}/preview`,
      downloadUrl: `/api/files/${result.id}/download`,
    });
  } catch (err) {
    res.status(err.statusCode || 500).json({
      error: err.message || 'Örnek sunum dönüştürülemedi.',
    });
  } finally {
    await fs.rm(samplePath, { force: true }).catch(() => {});
  }
});

async function serveConvertedPdf(req, res, dispositionType) {
  const entry = fileRegistry.get(req.params.id);
  if (!entry || entry.expiresAt < Date.now()) {
    if (entry) {
      fileRegistry.delete(entry.id);
      await fs.rm(entry.pdfPath, { force: true }).catch(() => {});
    }
    return res.status(404).json({ error: 'PDF bulunamadı veya süresi doldu. Lütfen dosyayı tekrar dönüştürün.' });
  }

  try {
    await fs.access(entry.pdfPath);
  } catch {
    fileRegistry.delete(entry.id);
    return res.status(404).json({ error: 'PDF dosyası artık mevcut değil.' });
  }

  res.setHeader('Content-Type', 'application/pdf');
  res.setHeader('Cache-Control', 'private, max-age=300');
  setContentDisposition(res, dispositionType, entry.pdfName);
  createReadStream(entry.pdfPath).pipe(res);
}

app.get('/api/files/:id/preview', (req, res) => serveConvertedPdf(req, res, 'inline'));
app.get('/api/files/:id/download', (req, res) => serveConvertedPdf(req, res, 'attachment'));

app.post('/api/download-zip', async (req, res) => {
  const ids = Array.isArray(req.body?.ids) ? req.body.ids.filter((x) => typeof x === 'string') : [];
  const validEntries = [];
  const usedNames = new Map();

  for (const id of ids) {
    const entry = fileRegistry.get(id);
    if (!entry || entry.expiresAt < Date.now()) continue;
    try {
      await fs.access(entry.pdfPath);
      const count = usedNames.get(entry.pdfName) || 0;
      usedNames.set(entry.pdfName, count + 1);
      const uniqueName = count === 0
        ? entry.pdfName
        : entry.pdfName.replace(/\.pdf$/i, `_${count + 1}.pdf`);
      validEntries.push({ path: entry.pdfPath, name: uniqueName });
    } catch {
      fileRegistry.delete(id);
    }
  }

  if (validEntries.length === 0) {
    return res.status(404).json({ error: 'İndirilebilir PDF bulunamadı.' });
  }

  res.setHeader('Content-Type', 'application/zip');
  setContentDisposition(res, 'attachment', 'SlideNotes_PDF_Dosyalari.zip');

  const archive = archiver('zip', { zlib: { level: 5 } });
  archive.on('error', () => {
    if (!res.headersSent) {
      res.status(500).json({ error: 'ZIP arşivi oluşturulamadı.' });
    }
  });
  archive.pipe(res);
  for (const item of validEntries) {
    archive.file(item.path, { name: item.name });
  }
  await archive.finalize();
});

// Cleanup expired PDFs every 60 seconds
const cleanupTimer = setInterval(async () => {
  const now = Date.now();
  for (const [id, entry] of fileRegistry.entries()) {
    if (entry.expiresAt <= now) {
      fileRegistry.delete(id);
      await fs.rm(entry.pdfPath, { force: true }).catch(() => {});
    }
  }
}, 60_000);
cleanupTimer.unref();

const server = app.listen(PORT, '0.0.0.0', () => {
  console.log(`SlideNotes PDF Converter çalışıyor: http://localhost:${PORT}`);
});

async function shutdown() {
  clearInterval(cleanupTimer);
  server.close(async () => {
    await fs.rm(STORAGE_ROOT, { recursive: true, force: true }).catch(() => {});
    process.exit(0);
  });
}

process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);
