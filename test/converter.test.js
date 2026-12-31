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
import { normalizeSlideXml } from '../src/pptxNormalizer.js';
import { normalizeOdpContentXml } from '../src/odpNormalizer.js';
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

test('normalizeSlideXml fixes uniform-baseline paragraphs without touching scientific subscripts', () => {
  const sampleXml = `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:sp><p:txBody>
      <a:p>
        <a:r><a:rPr b="0" baseline="-25000" sz="3200"/><a:t>Sağlık hizmetlerindeki yapay zeka uygulamaları</a:t></a:r>
        <a:endParaRPr sz="1400"/>
      </a:p>
      <a:p>
        <a:r><a:t/></a:r>
        <a:endParaRPr baseline="-25000" sz="3200"/>
      </a:p>
    </p:txBody></p:sp>
    <p:sp><p:txBody>
      <a:p>
        <a:r><a:rPr sz="2400"/><a:t>Su formülü H</a:t></a:r>
        <a:r><a:rPr baseline="-25000" sz="2400"/><a:t>2</a:t></a:r>
        <a:r><a:rPr sz="2400"/><a:t>O şeklindedir.</a:t></a:r>
      </a:p>
    </p:txBody></p:sp>
  </p:spTree></p:cSld>
</p:sld>`;

  const { xml, modifiedCount } = normalizeSlideXml(sampleXml);
  assert.equal(modifiedCount, 2);
  // First textbox paragraph + empty spacer should have baseline stripped and sz scaled 3200 -> 2133
  assert.ok(xml.includes('<a:rPr b="0" sz="2133"/>'), `Expected scaled run rPr, got:\n${xml}`);
  assert.ok(xml.includes('<a:endParaRPr sz="2133"/>'), `Expected scaled spacer endParaRPr, got:\n${xml}`);
  // Second textbox (H2O scientific formula) must remain completely untouched
  assert.ok(xml.includes('<a:rPr baseline="-25000" sz="2400"/><a:t>2</a:t>'), 'Scientific subscript H2O must remain untouched');

  // Verify .ppt -> .pptx pattern: trailing space run + empty spacer paragraph without baseline attr
  const pptConvertedXml = `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
    <p:cSld><p:spTree><p:sp><p:txBody>
      <a:p>
        <a:r><a:rPr sz="3200" baseline="-25000"/><a:t>Bununla birlikte, tıp alanındaki yapay zeka</a:t></a:r>
        <a:r><a:rPr sz="3200"/><a:t> </a:t></a:r>
        <a:endParaRPr sz="3200"/>
      </a:p>
      <a:p><a:endParaRPr sz="3200"/></a:p>
    </p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
  const pptNorm = normalizeSlideXml(pptConvertedXml);
  assert.equal(pptNorm.modifiedCount, 2);
  assert.ok(!pptNorm.xml.includes('baseline="-25000"'));
  assert.ok(pptNorm.xml.includes('<a:p><a:endParaRPr sz="2133"/></a:p>'));
});

test('normalizeOdpContentXml fixes uniform text-position styles and preserves shared scientific subscripts', () => {
  const stylesXml = `<office:styles>
    <style:style style:name="Default-outline1" style:family="presentation">
      <style:text-properties fo:font-size="32pt"/>
    </style:style>
  </office:styles>`;
  const contentXml = `<office:document-content>
    <office:automatic-styles>
      <style:style style:name="T9" style:family="text">
        <style:text-properties fo:color="#ffffff" style:text-position="-25% 58%" fo:font-size="32pt" style:font-size-asian="32pt" style:font-size-complex="32pt"/>
      </style:style>
      <style:style style:name="T_NORMAL" style:family="text">
        <style:text-properties fo:color="#ffffff" style:text-position="0% 100%" fo:font-size="24pt"/>
      </style:style>
    </office:automatic-styles>
    <office:body><office:presentation>
      <draw:page draw:name="page3">
        <draw:custom-shape draw:style-name="gr1">
          <text:p text:style-name="P3"><text:span text:style-name="T9">Sağlık hizmetlerindeki yapay zeka uygulamaları</text:span></text:p>
          <text:p text:style-name="P3"><text:span text:style-name="T9"/></text:p>
        </draw:custom-shape>
        <draw:custom-shape draw:style-name="gr2">
          <text:p text:style-name="P3"><text:span text:style-name="T_NORMAL">Su formülü H</text:span><text:span text:style-name="T9">2</text:span><text:span text:style-name="T_NORMAL">O şeklindedir.</text:span></text:p>
        </draw:custom-shape>
      </draw:page>
    </office:presentation></office:body>
  </office:document-content>`;

  const { contentXml: out, modifiedCount } = normalizeOdpContentXml(contentXml, stylesXml);
  assert.equal(modifiedCount, 2);
  assert.ok(out.includes('style:name="SN_NORM_1"'));
  assert.ok(out.includes('style:text-position="0% 100%" fo:font-size="21.33pt"'));
  // Full paragraph and empty spacer switched to SN_NORM_1
  assert.ok(out.includes('<text:span text:style-name="SN_NORM_1">Sağlık hizmetlerindeki yapay zeka uygulamaları</text:span>'));
  assert.ok(out.includes('<text:p text:style-name="P3"><text:span text:style-name="SN_NORM_1"/></text:p>'));
  // Scientific H2O formula keeps original T9 subscript completely untouched!
  assert.ok(out.includes('<text:span text:style-name="T9">2</text:span>'));
});
