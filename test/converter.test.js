import test from 'node:test';
import assert from 'node:assert/strict';
import { promises as fs } from 'node:fs';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import path from 'node:path';
import os from 'node:os';
import {
  buildPdfFilterArg,
  convertPresentationToPdf,
  detectPresentationFormat,
  getEngineHealth,
} from '../src/converter.js';
import { generateSamplePptx } from '../src/sampleDeck.js';

const execFileAsync = promisify(execFile);

test('buildPdfFilterArg configures lossless and balanced options accurately', () => {
  const lossless = buildPdfFilterArg({ quality: 'lossless', includeNotes: false, pdfA: false });
  assert.ok(lossless.startsWith('pdf:impress_pdf_Export:'));
  const parsedLossless = JSON.parse(lossless.replace('pdf:impress_pdf_Export:', ''));
  assert.equal(parsedLossless.UseLosslessCompression.value, 'true');
  assert.equal(parsedLossless.ReduceImageResolution.value, 'false');
  assert.equal(parsedLossless.EmbedStandardFonts.value, 'true');
  assert.equal(parsedLossless.ExportNotesPages.value, 'false');
  assert.equal(parsedLossless.SelectPdfVersion.value, '0');

  const balancedPdfA = buildPdfFilterArg({ quality: 'balanced', includeNotes: true, pdfA: true });
  const parsedBalanced = JSON.parse(balancedPdfA.replace('pdf:impress_pdf_Export:', ''));
  assert.equal(parsedBalanced.UseLosslessCompression.value, 'false');
  assert.equal(parsedBalanced.ReduceImageResolution.value, 'true');
  assert.equal(parsedBalanced.MaxImageResolution.value, '300');
  assert.equal(parsedBalanced.Quality.value, '92');
  assert.equal(parsedBalanced.ExportNotesPages.value, 'true');
  assert.equal(parsedBalanced.SelectPdfVersion.value, '2');
});

test('detectPresentationFormat rejects fake files renamed to .pptx', async () => {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'slidenotes-test-'));
  try {
    const fakeFile = path.join(tmpDir, 'fake.pptx');
    await fs.writeFile(fakeFile, 'not a real presentation', 'utf8');
    const format = await detectPresentationFormat(fakeFile, 'fake.pptx');
    assert.equal(format, null);
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});

test('LibreOffice converts real Turkish PPTX to lossless 2-page PDF preserving text and layout', async () => {
  const health = await getEngineHealth();
  assert.equal(health.ready, true, 'LibreOffice should be available for conversion tests');

  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'slidenotes-e2e-'));
  try {
    const samplePptx = path.join(tmpDir, 'Ornek_Sunum.pptx');
    await generateSamplePptx(samplePptx);

    const detected = await detectPresentationFormat(samplePptx, 'Ornek_Sunum.pptx');
    assert.equal(detected, 'PPTX');

    const result = await convertPresentationToPdf({
      inputPath: samplePptx,
      originalName: 'Ornek_Sunum.pptx',
      outputDir: tmpDir,
      quality: 'lossless',
      includeNotes: false,
      pdfA: false,
    });

    assert.equal(result.format, 'PPTX');
    assert.equal(result.pageCount, 2);
    assert.ok(result.pdfSize > 1000, 'Generated PDF should be non-trivial');

    // Confirm valid PDF header
    const headerBuf = Buffer.alloc(5);
    const fh = await fs.open(result.pdfPath, 'r');
    await fh.read(headerBuf, 0, 5, 0);
    await fh.close();
    assert.equal(headerBuf.toString('ascii'), '%PDF-');

    // Confirm Turkish text and table content survived intact
    const { stdout: extractedText } = await execFileAsync('pdftotext', [result.pdfPath, '-']);
    assert.ok(extractedText.includes('SlideNotes PDF'), 'Slide 1 title missing');
    assert.ok(extractedText.includes('Tablo ve Düzen Doğrulama Testi'), 'Slide 2 Turkish header missing');
    assert.ok(extractedText.includes('Kayıpsız'), 'Table content missing');

    // Also verify includeNotes mode adds speaker notes pages
    const withNotes = await convertPresentationToPdf({
      inputPath: samplePptx,
      originalName: 'Ornek_Sunum.pptx',
      outputDir: tmpDir,
      quality: 'balanced',
      includeNotes: true,
      pdfA: true,
    });
    assert.ok(withNotes.pageCount >= 4, `Expected >= 4 pages with speaker notes, got ${withNotes.pageCount}`);
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});

test('CLI converts sample presentation and writes GitHub Step Summary markdown', async () => {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), 'slidenotes-cli-test-'));
  const outDir = path.join(tmpDir, 'out');
  const summaryPath = path.join(tmpDir, 'summary.md');
  try {
    await execFileAsync(process.execPath, [
      path.resolve('src/cli.js'),
      '--sample',
      '--output',
      outDir,
      '--quality',
      'lossless',
      '--summary',
      summaryPath,
    ]);

    const outFiles = await fs.readdir(outDir);
    assert.ok(outFiles.includes('SlideNotes_Ornek_Sunum.pdf'), `Expected PDF in output dir, got: ${outFiles}`);

    const summary = await fs.readFile(summaryPath, 'utf8');
    assert.ok(summary.includes('SlideNotes PDF Dönüştürme Özeti'));
    assert.ok(summary.includes('SlideNotes_Ornek_Sunum.pdf'));
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});
