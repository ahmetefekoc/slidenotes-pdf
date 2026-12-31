#!/usr/bin/env node
import { promises as fs } from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { convertPresentationToPdf } from './converter.js';
import { generateSamplePptx } from './sampleDeck.js';

const SUPPORTED_EXTS = new Set(['.ppt', '.pptx', '.ppsx', '.potx']);

function parseArgs(argv) {
  const opts = {
    input: null,
    url: null,
    output: path.resolve(process.cwd(), 'converted-pdfs'),
    quality: 'lossless',
    includeNotes: false,
    pdfA: false,
    sample: false,
    summaryFile: process.env.GITHUB_STEP_SUMMARY || null,
  };

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--input' && argv[i + 1]) {
      opts.input = argv[++i];
    } else if (arg === '--url' && argv[i + 1]) {
      opts.url = argv[++i];
    } else if (arg === '--output' && argv[i + 1]) {
      opts.output = path.resolve(argv[++i]);
    } else if (arg === '--quality' && argv[i + 1]) {
      opts.quality = argv[++i] === 'balanced' ? 'balanced' : 'lossless';
    } else if (arg === '--notes') {
      opts.includeNotes = true;
    } else if (arg === '--pdfa') {
      opts.pdfA = true;
    } else if (arg === '--sample') {
      opts.sample = true;
    } else if (arg === '--summary' && argv[i + 1]) {
      opts.summaryFile = argv[++i];
    }
  }
  return opts;
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB'];
  const idx = Math.min(units.length - 1, Math.floor(Math.log(bytes) / Math.log(1024)));
  const val = bytes / 1024 ** idx;
  return `${val >= 100 ? Math.round(val) : val.toFixed(val >= 10 ? 1 : 2)} ${units[idx]}`;
}

function buildSafePdfName(originalName) {
  const base = path.basename(originalName || 'sunum').replace(/\.(pptx|ppt|ppsx|potx)$/i, '').trim();
  const safe = (base || 'sunum').replace(/[\\/:*?"<>|\x00-\x1f]/g, '_');
  return `${safe}.pdf`;
}

async function collectPresentations(targetPath) {
  const stat = await fs.stat(targetPath).catch(() => null);
  if (!stat) return [];
  if (stat.isFile()) {
    const ext = path.extname(targetPath).toLowerCase();
    return SUPPORTED_EXTS.has(ext) ? [targetPath] : [];
  }
  if (!stat.isDirectory()) return [];

  const found = [];
  const entries = await fs.readdir(targetPath, { withFileTypes: true });
  for (const entry of entries) {
    const full = path.join(targetPath, entry.name);
    if (entry.isDirectory()) {
      found.push(...(await collectPresentations(full)));
    } else if (entry.isFile() && SUPPORTED_EXTS.has(path.extname(entry.name).toLowerCase())) {
      found.push(full);
    }
  }
  return found.sort();
}

async function downloadFromUrl(sourceUrl, destDir) {
  let parsed;
  try {
    parsed = new URL(sourceUrl);
  } catch {
    throw new Error(`Geçersiz URL: ${sourceUrl}`);
  }
  if (!['http:', 'https:'].includes(parsed.protocol)) {
    throw new Error('Yalnızca http:// veya https:// bağlantıları desteklenir.');
  }

  const res = await fetch(sourceUrl, { redirect: 'follow' });
  if (!res.ok) {
    throw new Error(`Dosya indirilemedi (HTTP ${res.status}): ${sourceUrl}`);
  }

  // Try extracting filename from Content-Disposition or URL path
  let fileName = null;
  const cd = res.headers.get('content-disposition') || '';
  const utf8Match = cd.match(/filename\*=UTF-8''([^;\n]+)/i);
  const plainMatch = cd.match(/filename="?([^";\n]+)"?/i);
  if (utf8Match) {
    fileName = decodeURIComponent(utf8Match[1].trim());
  } else if (plainMatch) {
    fileName = plainMatch[1].trim();
  } else {
    const urlBase = decodeURIComponent(path.basename(parsed.pathname || ''));
    if (urlBase && urlBase !== '/') fileName = urlBase;
  }

  if (!fileName || !SUPPORTED_EXTS.has(path.extname(fileName).toLowerCase())) {
    const ct = (res.headers.get('content-type') || '').toLowerCase();
    const ext = ct.includes('ms-powerpoint') ? '.ppt' : '.pptx';
    const stem = (fileName || 'indirilen_sunum').replace(/\.[^.]+$/, '');
    fileName = `${stem}${ext}`;
  }

  const safeFileName = path.basename(fileName).replace(/[\\/:*?"<>|\x00-\x1f]/g, '_');
  const localPath = path.join(destDir, safeFileName);
  const arrayBuf = await res.arrayBuffer();
  await fs.writeFile(localPath, Buffer.from(arrayBuf));
  return localPath;
}

async function main() {
  const opts = parseArgs(process.argv.slice(2));
  await fs.mkdir(opts.output, { recursive: true });

  const tempWork = await fs.mkdtemp(path.join(os.tmpdir(), 'slidenotes-cli-'));
  const filesToConvert = [];

  try {
    if (opts.url) {
      console.log(`Dosya indiriliyor: ${opts.url}`);
      const downloaded = await downloadFromUrl(opts.url, tempWork);
      filesToConvert.push(downloaded);
    }

    if (opts.input) {
      const resolved = path.resolve(opts.input);
      const found = await collectPresentations(resolved);
      filesToConvert.push(...found);
    }

    if (opts.sample || filesToConvert.length === 0) {
      if (!opts.sample && (opts.url || opts.input)) {
        console.log('Belirtilen yolda .ppt/.pptx bulunamadı; örnek sunum oluşturulup dönüştürülüyor...');
      }
      const sampleFile = path.join(tempWork, 'SlideNotes_Ornek_Sunum.pptx');
      await generateSamplePptx(sampleFile);
      filesToConvert.push(sampleFile);
    }

    const usedNames = new Map();
    const results = [];

    for (const filePath of filesToConvert) {
      const originalName = path.basename(filePath);
      console.log(`Dönüştürülüyor: ${originalName} (${opts.quality})...`);

      const converted = await convertPresentationToPdf({
        inputPath: filePath,
        originalName,
        outputDir: tempWork,
        quality: opts.quality,
        includeNotes: opts.includeNotes,
        pdfA: opts.pdfA,
      });

      const basePdfName = buildSafePdfName(originalName);
      const count = usedNames.get(basePdfName) || 0;
      usedNames.set(basePdfName, count + 1);
      const finalName = count === 0
        ? basePdfName
        : basePdfName.replace(/\.pdf$/i, `_${count + 1}.pdf`);

      const destPdfPath = path.join(opts.output, finalName);
      await fs.copyFile(converted.pdfPath, destPdfPath);
      await fs.rm(converted.pdfPath, { force: true }).catch(() => {});

      const record = {
        originalName,
        pdfName: finalName,
        format: converted.format,
        pageCount: converted.pageCount,
        originalSize: converted.originalSize,
        pdfSize: converted.pdfSize,
        durationMs: converted.durationMs,
      };
      results.push(record);
      console.log(
        `  ✓ ${finalName} (${converted.pageCount ?? '?'} sayfa, ${formatBytes(converted.pdfSize)}, ${(converted.durationMs / 1000).toFixed(1)} sn)`
      );
    }

    if (opts.summaryFile) {
      const lines = [
        '## SlideNotes PDF Dönüştürme Özeti',
        '',
        `- **Kalite:** ${opts.quality === 'lossless' ? 'Orijinal (Kayıpsız)' : 'Dengeli (300 DPI)'}`,
        `- **Konuşmacı Notları:** ${opts.includeNotes ? 'Dahil' : 'Hariç'}`,
        `- **PDF/A-2b:** ${opts.pdfA ? 'Aktif' : 'Kapalı'}`,
        '',
        '| Kaynak Dosya | PDF Çıktısı | Biçim | Sayfa | Boyut | Süre |',
        '| --- | --- | --- | ---: | ---: | ---: |',
        ...results.map(
          (r) =>
            `| ${r.originalName} | ${r.pdfName} | ${r.format} | ${r.pageCount ?? '-'} | ${formatBytes(r.originalSize)} → ${formatBytes(r.pdfSize)} | ${(r.durationMs / 1000).toFixed(1)} sn |`
        ),
        '',
      ];
      await fs.appendFile(opts.summaryFile, `${lines.join('\n')}\n`, 'utf8');
    }

    console.log(`\nTamamlandı: ${results.length} dosya ${opts.output} klasörüne kaydedildi.`);
  } finally {
    await fs.rm(tempWork, { recursive: true, force: true }).catch(() => {});
  }
}

main().catch((err) => {
  console.error(`Hata: ${err.message || err}`);
  process.exit(1);
});
