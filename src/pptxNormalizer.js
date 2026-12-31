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
 * This normalizer rewrites ONLY uniform-baseline multi-character paragraphs (and matching empty
 * spacer paragraphs in the same text body) to their visually equivalent unshifted font size
 * (`sz * 2/3`), leaving mixed-run scientific/math subscripts & superscripts (e.g. H₂O, CO₂, x²)
 * 100% untouched.
 */

const POWERPOINT_SCRIPT_SCALE = 2 / 3;
const MIN_NORMALIZE_TEXT_LEN = 8;
const MIN_MAJORITY_CHAR_RATIO = 0.85;

function extractAttrInt(tag, attrName) {
  const match = tag.match(new RegExp(`\\b${attrName}="(-?\\d+)"`));
  return match ? Number.parseInt(match[1], 10) : null;
}

function stripBaselineAndScaleSize(rPrTag, forceScaleWithoutBaseline = false) {
  const baseline = extractAttrInt(rPrTag, 'baseline');
  const sz = extractAttrInt(rPrTag, 'sz');
  if (sz === null) return rPrTag;
  if (!forceScaleWithoutBaseline && (baseline === null || baseline === 0)) {
    return rPrTag;
  }

  const scaledSz = Math.max(100, Math.round(sz * POWERPOINT_SCRIPT_SCALE));
  let updated = rPrTag.replace(/\s+\bbaseline="-?\d+"/, '');
  updated = updated.replace(/\bsz="\d+"/, `sz="${scaledSz}"`);
  return updated;
}

function analyzeParagraph(pXml) {
  const runRegex = /<a:r\b[^>]*>[\s\S]*?<\/a:r>/g;
  const runs = pXml.match(runRegex) || [];
  const hasField = /<a:fld\b/.test(pXml);

  const visibleRuns = [];
  let totalNonWsChars = 0;

  for (const run of runs) {
    const textMatches = [...run.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g)];
    const runText = textMatches.map((m) => m[1]).join('');
    const nonWsLen = runText.replace(/\s+/g, '').length;
    if (nonWsLen > 0) {
      const rPrMatch = run.match(/<a:rPr\b[^>]*>/);
      const rPrTag = rPrMatch ? rPrMatch[0] : null;
      const baseline = rPrTag ? (extractAttrInt(rPrTag, 'baseline') ?? 0) : 0;
      const sz = rPrTag ? extractAttrInt(rPrTag, 'sz') : null;
      visibleRuns.push({ baseline, sz, nonWsLen });
      totalNonWsChars += nonWsLen;
    }
  }

  const endParaMatch = pXml.match(/<a:endParaRPr\b[^>]*>/);
  const endParaTag = endParaMatch ? endParaMatch[0] : null;
  const endBaseline = endParaTag ? (extractAttrInt(endParaTag, 'baseline') ?? 0) : 0;
  const endSz = endParaTag ? extractAttrInt(endParaTag, 'sz') : null;

  // Find dominant non-zero baseline among visible runs with explicit sz
  let dominantBaseline = 0;
  let dominantChars = 0;
  const dominantSizes = new Set();

  if (!hasField && totalNonWsChars >= MIN_NORMALIZE_TEXT_LEN) {
    const charsByBaseline = new Map();
    for (const r of visibleRuns) {
      if (r.baseline !== 0 && r.sz !== null) {
        charsByBaseline.set(r.baseline, (charsByBaseline.get(r.baseline) || 0) + r.nonWsLen);
      }
    }
    for (const [b, count] of charsByBaseline.entries()) {
      if (count > dominantChars) {
        dominantBaseline = b;
        dominantChars = count;
      }
    }
    if (dominantBaseline !== 0) {
      for (const r of visibleRuns) {
        if (r.baseline === dominantBaseline && r.sz !== null) {
          dominantSizes.add(r.sz);
        }
      }
    }
  }

  const isUniformNonEmpty =
    dominantBaseline !== 0 &&
    totalNonWsChars >= MIN_NORMALIZE_TEXT_LEN &&
    dominantChars / totalNonWsChars >= MIN_MAJORITY_CHAR_RATIO;

  const isEmptySpacer = !hasField && visibleRuns.length === 0 && endSz !== null;

  return {
    isUniformNonEmpty,
    isEmptySpacer,
    dominantBaseline,
    dominantSizes,
    endBaseline,
    endSz,
  };
}

function rewriteNonEmptyParagraph(pXml, targetBaseline, normalizedSizes) {
  let out = pXml.replace(/<a:rPr\b[^>]*>/g, (tag) => {
    const b = extractAttrInt(tag, 'baseline');
    const sz = extractAttrInt(tag, 'sz');
    if (b === targetBaseline && sz !== null) {
      return stripBaselineAndScaleSize(tag, false);
    }
    return tag;
  });

  out = out.replace(/<a:endParaRPr\b[^>]*>/g, (tag) => {
    const b = extractAttrInt(tag, 'baseline');
    const sz = extractAttrInt(tag, 'sz');
    if (sz === null) return tag;
    if (b === targetBaseline) {
      return stripBaselineAndScaleSize(tag, false);
    }
    if ((b === null || b === 0) && normalizedSizes.has(sz)) {
      return stripBaselineAndScaleSize(tag, true);
    }
    return tag;
  });

  return out;
}

function rewriteEmptySpacerParagraph(pXml) {
  return pXml.replace(/<a:endParaRPr\b[^>]*>/g, (tag) => stripBaselineAndScaleSize(tag, true));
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

    const activeBaselines = new Set();
    const activeSizes = new Set();
    for (const p of paragraphs) {
      if (p.analysis.isUniformNonEmpty) {
        activeBaselines.add(p.analysis.dominantBaseline);
        for (const sz of p.analysis.dominantSizes) activeSizes.add(sz);
      }
    }

    if (activeBaselines.size === 0) {
      return txBody;
    }

    let idx = 0;
    return txBody.replace(pRegex, (pXml) => {
      const info = paragraphs[idx++]?.analysis;
      if (!info) return pXml;

      if (info.isUniformNonEmpty) {
        modifiedCount += 1;
        return rewriteNonEmptyParagraph(pXml, info.dominantBaseline, info.dominantSizes);
      }

      if (
        info.isEmptySpacer &&
        ((info.endBaseline !== 0 && activeBaselines.has(info.endBaseline)) ||
          (info.endBaseline === 0 && activeSizes.has(info.endSz)))
      ) {
        modifiedCount += 1;
        return rewriteEmptySpacerParagraph(pXml);
      }

      return pXml;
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
