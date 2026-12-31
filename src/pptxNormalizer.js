import JSZip from 'jszip';
import { promises as fs } from 'node:fs';

/**
 * Microsoft PowerPoint renders subscript/superscript runs (`baseline != 0`) at 2/3 font size
 * and computes line height from the scaled glyph height when an entire paragraph has the same
 * non-zero baseline (commonly produced by Google Slides exports or pasted Word/web text).
 *
 * LibreOffice Impress instead reserves the full unscaled font height + baseline offset per line,
 * causing ~2x double-spaced lines that overflow and clip slides.
 *
 * This normalizer rewrites ONLY uniform-baseline multi-character paragraphs (and empty spacer
 * paragraphs in the same text body) to their visually equivalent unshifted font size (`sz * 2/3`),
 * leaving mixed-run scientific/math subscripts & superscripts (e.g. H₂O, CO₂, x²) 100% untouched.
 */

const POWERPOINT_SCRIPT_SCALE = 2 / 3;
const MIN_NORMALIZE_TEXT_LEN = 8;

function extractAttrInt(tag, attrName) {
  const match = tag.match(new RegExp(`\\b${attrName}="(-?\\d+)"`));
  return match ? Number.parseInt(match[1], 10) : null;
}

function stripBaselineAndScaleSize(rPrTag) {
  const sz = extractAttrInt(rPrTag, 'sz');
  const scaledSz = sz !== null ? Math.max(100, Math.round(sz * POWERPOINT_SCRIPT_SCALE)) : null;

  let updated = rPrTag.replace(/\s+\bbaseline="-?\d+"/, '');
  if (scaledSz !== null) {
    updated = updated.replace(/\bsz="\d+"/, `sz="${scaledSz}"`);
  }
  return updated;
}

function analyzeParagraph(pXml) {
  const runRegex = /<a:r\b[^>]*>[\s\S]*?<\/a:r>/g;
  const runs = pXml.match(runRegex) || [];
  const hasField = /<a:fld\b/.test(pXml);

  const nonEmptyRuns = [];
  let visibleText = '';

  for (const run of runs) {
    const textMatches = [...run.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g)];
    const runText = textMatches.map((m) => m[1]).join('');
    if (runText.length > 0) {
      const rPrMatch = run.match(/<a:rPr\b[^>]*>/);
      const rPrTag = rPrMatch ? rPrMatch[0] : null;
      const baseline = rPrTag ? (extractAttrInt(rPrTag, 'baseline') ?? 0) : 0;
      const sz = rPrTag ? extractAttrInt(rPrTag, 'sz') : null;
      nonEmptyRuns.push({ run, rPrTag, baseline, sz });
      visibleText += runText;
    }
  }

  const endParaMatch = pXml.match(/<a:endParaRPr\b[^>]*>/);
  const endParaTag = endParaMatch ? endParaMatch[0] : null;
  const endBaseline = endParaTag ? (extractAttrInt(endParaTag, 'baseline') ?? 0) : 0;
  const endSz = endParaTag ? extractAttrInt(endParaTag, 'sz') : null;

  const isUniformNonEmpty =
    !hasField &&
    nonEmptyRuns.length > 0 &&
    visibleText.trim().length >= MIN_NORMALIZE_TEXT_LEN &&
    nonEmptyRuns.every((r) => r.baseline !== 0 && r.sz !== null) &&
    new Set(nonEmptyRuns.map((r) => r.baseline)).size === 1;

  const isEmptySpacerWithBaseline =
    !hasField &&
    nonEmptyRuns.length === 0 &&
    endBaseline !== 0 &&
    endSz !== null;

  return {
    isUniformNonEmpty,
    isEmptySpacerWithBaseline,
    uniformBaseline: isUniformNonEmpty ? nonEmptyRuns[0].baseline : endBaseline,
  };
}

function rewriteParagraph(pXml) {
  let out = pXml.replace(/<a:rPr\b[^>]*>/g, (tag) => {
    const b = extractAttrInt(tag, 'baseline');
    const sz = extractAttrInt(tag, 'sz');
    if (b !== null && b !== 0 && sz !== null) {
      return stripBaselineAndScaleSize(tag);
    }
    return tag;
  });

  out = out.replace(/<a:endParaRPr\b[^>]*>/g, (tag) => {
    const b = extractAttrInt(tag, 'baseline');
    const sz = extractAttrInt(tag, 'sz');
    if (b !== null && b !== 0 && sz !== null) {
      return stripBaselineAndScaleSize(tag);
    }
    return tag;
  });

  return out;
}

/**
 * Normalizes a single slide XML string. Returns { xml, modifiedCount }.
 */
export function normalizeSlideXml(xml) {
  if (!xml || !xml.includes('baseline=')) {
    return { xml, modifiedCount: 0 };
  }

  let modifiedCount = 0;

  // Process per text body (<p:txBody> or <a:txBody>) so empty spacer paragraphs are only
  // normalized when they sit inside a text body that actually has uniform-baseline paragraphs.
  const txBodyRegex = /<(p|a):txBody\b[^>]*>[\s\S]*?<\/\1:txBody>/g;
  const updatedXml = xml.replace(txBodyRegex, (txBody) => {
    if (!txBody.includes('baseline=')) return txBody;

    const pRegex = /<a:p\b[^>]*>[\s\S]*?<\/a:p>/g;
    const paragraphs = [];
    let match;
    while ((match = pRegex.exec(txBody)) !== null) {
      paragraphs.push({
        xml: match[0],
        analysis: analyzeParagraph(match[0]),
      });
    }

    const activeUniformBaselines = new Set(
      paragraphs
        .filter((p) => p.analysis.isUniformNonEmpty)
        .map((p) => p.analysis.uniformBaseline)
    );

    if (activeUniformBaselines.size === 0) {
      return txBody;
    }

    let idx = 0;
    return txBody.replace(pRegex, (pXml) => {
      const info = paragraphs[idx++]?.analysis;
      if (!info) return pXml;

      const shouldFix =
        info.isUniformNonEmpty ||
        (info.isEmptySpacerWithBaseline && activeUniformBaselines.has(info.uniformBaseline));

      if (!shouldFix) return pXml;
      modifiedCount += 1;
      return rewriteParagraph(pXml);
    });
  });

  return { xml: updatedXml, modifiedCount };
}

/**
 * Normalizes a staged .pptx file in-place when uniform-baseline text paragraphs are detected.
 * Leaves the file untouched (byte-for-byte) if no fixes are needed.
 */
export async function normalizePptxFileInPlace(pptxPath) {
  const raw = await fs.readFile(pptxPath);
  const zip = await JSZip.loadAsync(raw);
  let totalFixedParagraphs = 0;

  const slideNames = Object.keys(zip.files).filter((name) =>
    /^ppt\/slides\/slide\d+\.xml$/i.test(name)
  );

  for (const name of slideNames) {
    const file = zip.file(name);
    if (!file) continue;
    const xml = await file.async('string');
    const { xml: normalized, modifiedCount } = normalizeSlideXml(xml);
    if (modifiedCount > 0) {
      zip.file(name, normalized);
      totalFixedParagraphs += modifiedCount;
    }
  }

  if (totalFixedParagraphs > 0) {
    const outBuffer = await zip.generateAsync({
      type: 'nodebuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 5 },
    });
    await fs.writeFile(pptxPath, outBuffer);
  }

  return { fixedParagraphs: totalFixedParagraphs };
}
