import JSZip from 'jszip';
import { promises as fs } from 'node:fs';

/**
 * Lossless ODF Presentation (.odp) normalizer for legacy binary .ppt files converted via
 * LibreOffice's native `.ppt -> .odp` pipeline.
 *
 * Unlike `.ppt -> .pptx` (a lossy cross-format export that can drop `baseline` attributes or
 * slide footers on PowerPoint 97-2003 files), `.odp` is LibreOffice's exact native internal
 * model. This normalizer detects full-paragraph uniform subscript/superscript styles
 * (`style:text-position="-25% 58%"`, `sub`, `super`, etc.) and clones clean derived styles
 * with `style:text-position="0% 100%"` and PowerPoint-equivalent font size (`fontSize * 2/3`),
 * leaving mixed-run scientific formulas (H₂O, CO₂, x²) 100% untouched.
 */

const POWERPOINT_SCRIPT_SCALE = 2 / 3;
const MIN_NORMALIZE_TEXT_LEN = 8;
const MIN_MAJORITY_CHAR_RATIO = 0.85;

function getAttr(tag, attrName) {
  const m = tag.match(new RegExp(`\\b${attrName}="([^"]*)"`));
  return m ? m[1] : null;
}

function parseFontSizePt(raw) {
  if (!raw) return null;
  const m = raw.trim().match(/^(\d+(?:\.\d+)?)pt$/i);
  return m ? Number.parseFloat(m[1]) : null;
}

function parseTextPosition(raw) {
  if (!raw) return { isShifted: false, key: '0' };
  const firstToken = raw.trim().split(/\s+/)[0]?.toLowerCase() || '';
  if (!firstToken) return { isShifted: false, key: '0' };
  if (firstToken === 'sub' || firstToken === 'super') {
    return { isShifted: true, key: firstToken };
  }
  const pctMatch = firstToken.match(/^([+-]?\d+(?:\.\d+)?)%$/);
  if (pctMatch) {
    const val = Number.parseFloat(pctMatch[1]);
    if (Number.isFinite(val) && val !== 0) {
      return { isShifted: true, key: `${val}%` };
    }
  }
  return { isShifted: false, key: '0' };
}

function parseStylesMap(xml, targetMap) {
  if (!xml) return;
  const styleRegex = /<style:style\b([^>]*)>([\s\S]*?)<\/style:style>/g;
  let m;
  while ((m = styleRegex.exec(xml)) !== null) {
    const attrs = m[1];
    const body = m[2];
    const name = getAttr(attrs, 'style:name');
    if (!name) continue;
    const family = getAttr(attrs, 'style:family') || '';
    const parentStyleName = getAttr(attrs, 'style:parent-style-name') || null;
    const tpMatch = body.match(/<style:text-properties\b[^>]*>/);
    const tpTag = tpMatch ? tpMatch[0] : null;
    const textPositionRaw = tpTag ? getAttr(tpTag, 'style:text-position') : null;
    const fontSizePt = tpTag ? parseFontSizePt(getAttr(tpTag, 'fo:font-size')) : null;

    targetMap.set(name, {
      name,
      family,
      parentStyleName,
      rawXml: m[0],
      tpTag,
      textPositionRaw,
      textPosition: textPositionRaw !== null ? parseTextPosition(textPositionRaw) : null,
      fontSizePt,
    });
  }
}

function resolveEffectiveProps(styleNames, stylesMap) {
  let textPosition = null;
  let fontSizePt = null;
  const visited = new Set();

  for (const startName of styleNames) {
    let cur = startName;
    while (cur && !visited.has(cur)) {
      visited.add(cur);
      const st = stylesMap.get(cur);
      if (!st) break;
      if (textPosition === null && st.textPosition !== null) {
        textPosition = st.textPosition;
      }
      if (fontSizePt === null && st.fontSizePt !== null) {
        fontSizePt = st.fontSizePt;
      }
      if (textPosition !== null && fontSizePt !== null) break;
      cur = st.parentStyleName;
    }
    if (textPosition !== null && fontSizePt !== null) break;
  }

  return {
    textPosition: textPosition || { isShifted: false, key: '0' },
    fontSizePt,
  };
}

function buildNormalizedTextStyle(baseStyleName, targetFontSizePt, stylesMap, derivedCache, derivedXmlList) {
  const roundedPt = Math.max(4, Math.round(targetFontSizePt * 100) / 100);
  const ptStr = `${roundedPt}pt`;
  const cacheKey = `${baseStyleName || '__base__'}::${ptStr}`;
  if (derivedCache.has(cacheKey)) {
    return derivedCache.get(cacheKey);
  }

  const newName = `SN_NORM_${derivedXmlList.length + 1}`;
  const baseStyle = baseStyleName ? stylesMap.get(baseStyleName) : null;

  let newStyleXml;
  if (baseStyle && baseStyle.family === 'text' && baseStyle.tpTag) {
    let tp = baseStyle.tpTag;
    if (/\bstyle:text-position="[^"]*"/.test(tp)) {
      tp = tp.replace(/\bstyle:text-position="[^"]*"/, 'style:text-position="0% 100%"');
    } else {
      tp = tp.replace(/\s*\/?>$/, (end) => ` style:text-position="0% 100%"${end}`);
    }

    for (const attr of ['fo:font-size', 'style:font-size-asian', 'style:font-size-complex']) {
      const rx = new RegExp(`\\b${attr}="[^"]*"`);
      if (rx.test(tp)) {
        tp = tp.replace(rx, `${attr}="${ptStr}"`);
      } else {
        tp = tp.replace(/\s*\/?>$/, (end) => ` ${attr}="${ptStr}"${end}`);
      }
    }

    newStyleXml = baseStyle.rawXml
      .replace(/\bstyle:name="[^"]*"/, `style:name="${newName}"`)
      .replace(baseStyle.tpTag, tp);
  } else {
    const parentAttr = baseStyle && baseStyle.family === 'text'
      ? ` style:parent-style-name="${baseStyle.name}"`
      : '';
    newStyleXml = `<style:style style:name="${newName}" style:family="text"${parentAttr}><style:text-properties style:text-position="0% 100%" fo:font-size="${ptStr}" style:font-size-asian="${ptStr}" style:font-size-complex="${ptStr}"/></style:style>`;
  }

  derivedCache.set(cacheKey, newName);
  derivedXmlList.push(newStyleXml);
  return newName;
}

function stripXmlTags(str) {
  return str
    .replace(/<[^>]+>/g, '')
    .replace(/&lt;|&gt;|&amp;|&quot;|&apos;/g, 'x');
}

function analyzeOdpParagraph(pXml, fallbackStyles, stylesMap) {
  const openTagMatch = pXml.match(/^<text:p\b([^>]*?)\/?>/);
  const pStyleName = openTagMatch ? getAttr(openTagMatch[1], 'text:style-name') : null;
  const isSelfClosing = pXml.endsWith('/>');
  const pFallback = pStyleName ? [pStyleName, ...fallbackStyles] : fallbackStyles;

  if (isSelfClosing) {
    const eff = resolveEffectiveProps(pFallback, stylesMap);
    return {
      isUniformNonEmpty: false,
      isEmptySpacer: true,
      dominantKey: null,
      dominantSizes: new Set(),
      spacerStyleName: null,
      spacerProps: eff,
      pStyleName,
    };
  }

  const inner = pXml.slice(openTagMatch[0].length, -'</text:p>'.length);
  const spanRegex = /<text:span\b([^>]*?)(?:\/>|>([\s\S]*?)<\/text:span>)/g;
  const spans = [];
  let cursor = 0;
  let totalNonWs = 0;
  let m;

  while ((m = spanRegex.exec(inner)) !== null) {
    const before = inner.slice(cursor, m.index);
    const beforeNonWs = stripXmlTags(before).replace(/\s+/g, '').length;
    if (beforeNonWs > 0) {
      const eff = resolveEffectiveProps(pFallback, stylesMap);
      spans.push({ styleName: pStyleName, nonWs: beforeNonWs, eff, isDirect: true });
      totalNonWs += beforeNonWs;
    }

    const spanStyle = getAttr(m[1], 'text:style-name');
    const spanBody = m[2] ?? '';
    const nonWs = stripXmlTags(spanBody).replace(/\s+/g, '').length;
    const eff = resolveEffectiveProps(
      spanStyle ? [spanStyle, ...pFallback] : pFallback,
      stylesMap
    );
    spans.push({ styleName: spanStyle, nonWs, eff, isDirect: false });
    totalNonWs += nonWs;
    cursor = m.index + m[0].length;
  }

  const tail = inner.slice(cursor);
  const tailNonWs = stripXmlTags(tail).replace(/\s+/g, '').length;
  if (tailNonWs > 0) {
    const eff = resolveEffectiveProps(pFallback, stylesMap);
    spans.push({ styleName: pStyleName, nonWs: tailNonWs, eff, isDirect: true });
    totalNonWs += tailNonWs;
  }

  if (totalNonWs === 0) {
    // Empty spacer paragraph (either `<text:p><text:span .../></text:p>` or `<text:p/>`)
    const firstSpan = spans[0] || null;
    const spacerProps = firstSpan ? firstSpan.eff : resolveEffectiveProps(pFallback, stylesMap);
    return {
      isUniformNonEmpty: false,
      isEmptySpacer: true,
      dominantKey: null,
      dominantSizes: new Set(),
      spacerStyleName: firstSpan?.styleName || null,
      spacerProps,
      pStyleName,
    };
  }

  let dominantKey = null;
  let dominantChars = 0;
  const charsByKey = new Map();

  if (totalNonWs >= MIN_NORMALIZE_TEXT_LEN) {
    for (const sp of spans) {
      if (sp.nonWs > 0 && sp.eff.textPosition.isShifted && sp.eff.fontSizePt) {
        const k = sp.eff.textPosition.key;
        charsByKey.set(k, (charsByKey.get(k) || 0) + sp.nonWs);
      }
    }
    for (const [k, cnt] of charsByKey.entries()) {
      if (cnt > dominantChars) {
        dominantKey = k;
        dominantChars = cnt;
      }
    }
  }

  const isUniformNonEmpty =
    dominantKey !== null &&
    totalNonWs >= MIN_NORMALIZE_TEXT_LEN &&
    dominantChars / totalNonWs >= MIN_MAJORITY_CHAR_RATIO;

  const dominantSizes = new Set();
  if (isUniformNonEmpty) {
    for (const sp of spans) {
      if (sp.nonWs > 0 && sp.eff.textPosition.key === dominantKey && sp.eff.fontSizePt) {
        dominantSizes.add(sp.eff.fontSizePt);
      }
    }
  }

  return {
    isUniformNonEmpty,
    isEmptySpacer: false,
    dominantKey,
    dominantSizes,
    spacerStyleName: null,
    spacerProps: null,
    pStyleName,
  };
}

/**
 * Normalizes ODP `content.xml` (using style inheritance from `styles.xml`).
 * Returns `{ contentXml, modifiedCount }`.
 */
export function normalizeOdpContentXml(contentXml, stylesXml = '') {
  if (!contentXml) return { contentXml, modifiedCount: 0 };

  const stylesMap = new Map();
  // Parse styles.xml first, then content.xml automatic styles
  parseStylesMap(stylesXml, stylesMap);
  parseStylesMap(contentXml, stylesMap);

  // Quick bailout if no style anywhere defines a non-zero text-position
  let hasAnyShiftedStyle = false;
  for (const st of stylesMap.values()) {
    if (st.textPosition?.isShifted) {
      hasAnyShiftedStyle = true;
      break;
    }
  }
  if (!hasAnyShiftedStyle) {
    return { contentXml, modifiedCount: 0 };
  }

  const derivedCache = new Map();
  const derivedXmlList = [];
  let modifiedCount = 0;

  // Mask <presentation:notes> blocks so speaker notes are never touched
  const notesPlaceholders = [];
  let working = contentXml.replace(/<presentation:notes\b[^>]*>[\s\S]*?<\/presentation:notes>/g, (match) => {
    const token = `__SN_NOTES_PLACEHOLDER_${notesPlaceholders.length}__`;
    notesPlaceholders.push(match);
    return token;
  });

  // Process each text container inside slides (<draw:custom-shape>, <draw:frame>, <table:table-cell>)
  const containerRegex = /<(draw:custom-shape|draw:frame|table:table-cell)\b([^>]*)>([\s\S]*?)<\/\1>/g;
  working = working.replace(containerRegex, (fullBlock, tagName, attrs, innerXml) => {
    if (!innerXml.includes('<text:p')) return fullBlock;

    const fallbackStyles = [
      getAttr(attrs, 'draw:text-style-name'),
      getAttr(attrs, 'presentation:style-name'),
      getAttr(attrs, 'draw:style-name'),
      getAttr(attrs, 'table:style-name'),
    ].filter(Boolean);

    const pRegex = /<text:p\b[^>]*?(?:\/>|>[\s\S]*?<\/text:p>)/g;
    const paragraphs = [];
    let pm;
    while ((pm = pRegex.exec(innerXml)) !== null) {
      paragraphs.push({
        xml: pm[0],
        analysis: analyzeOdpParagraph(pm[0], fallbackStyles, stylesMap),
      });
    }

    const activeKeys = new Set();
    const activeSizes = new Set();
    for (const p of paragraphs) {
      if (p.analysis.isUniformNonEmpty) {
        activeKeys.add(p.analysis.dominantKey);
        for (const sz of p.analysis.dominantSizes) activeSizes.add(sz);
      }
    }

    if (activeKeys.size === 0) {
      return fullBlock;
    }

    let pIdx = 0;
    const updatedInner = innerXml.replace(pRegex, (pXml) => {
      const info = paragraphs[pIdx++]?.analysis;
      if (!info) return pXml;

      const pFallback = info.pStyleName ? [info.pStyleName, ...fallbackStyles] : fallbackStyles;

      if (info.isUniformNonEmpty) {
        modifiedCount += 1;
        if (!pXml.includes('<text:span')) {
          const eff = resolveEffectiveProps(pFallback, stylesMap);
          if (eff.textPosition.key === info.dominantKey && eff.fontSizePt) {
            const newStyle = buildNormalizedTextStyle(
              null,
              eff.fontSizePt * POWERPOINT_SCRIPT_SCALE,
              stylesMap,
              derivedCache,
              derivedXmlList
            );
            const openEnd = pXml.indexOf('>') + 1;
            const innerContent = pXml.slice(openEnd, -'</text:p>'.length);
            return `${pXml.slice(0, openEnd)}<text:span text:style-name="${newStyle}">${innerContent}</text:span></text:p>`;
          }
          return pXml;
        }
        return pXml.replace(/<text:span\b([^>]*?)(\/>|>)/g, (spanOpen, spanAttrs, closePart) => {
          const spanStyle = getAttr(spanAttrs, 'text:style-name');
          const eff = resolveEffectiveProps(
            spanStyle ? [spanStyle, ...pFallback] : pFallback,
            stylesMap
          );
          if (eff.textPosition.key === info.dominantKey && eff.fontSizePt) {
            const newStyle = buildNormalizedTextStyle(
              spanStyle,
              eff.fontSizePt * POWERPOINT_SCRIPT_SCALE,
              stylesMap,
              derivedCache,
              derivedXmlList
            );
            if (spanStyle) {
              return `<text:span${spanAttrs.replace(/\btext:style-name="[^"]*"/, `text:style-name="${newStyle}"`)}${closePart}`;
            }
            return `<text:span${spanAttrs} text:style-name="${newStyle}"${closePart}`;
          }
          return spanOpen;
        });
      }

      if (info.isEmptySpacer && info.spacerProps?.fontSizePt) {
        const shouldScaleSpacer =
          (info.spacerProps.textPosition.isShifted && activeKeys.has(info.spacerProps.textPosition.key)) ||
          (!info.spacerProps.textPosition.isShifted && activeSizes.has(info.spacerProps.fontSizePt));

        if (shouldScaleSpacer) {
          modifiedCount += 1;
          const newStyle = buildNormalizedTextStyle(
            info.spacerStyleName,
            info.spacerProps.fontSizePt * POWERPOINT_SCRIPT_SCALE,
            stylesMap,
            derivedCache,
            derivedXmlList
          );

          if (pXml.includes('<text:span')) {
            return pXml.replace(/<text:span\b([^>]*?)(\/>|>)/g, (_m, spanAttrs, closePart) => {
              if (/\btext:style-name="[^"]*"/.test(spanAttrs)) {
                return `<text:span${spanAttrs.replace(/\btext:style-name="[^"]*"/, `text:style-name="${newStyle}"`)}${closePart}`;
              }
              return `<text:span${spanAttrs} text:style-name="${newStyle}"${closePart}`;
            });
          }
          // Self-closing `<text:p .../>` -> wrap an empty normalized span so line height scales cleanly
          if (pXml.endsWith('/>')) {
            return `${pXml.slice(0, -2)}><text:span text:style-name="${newStyle}"/></text:p>`;
          }
          return pXml.replace('</text:p>', `<text:span text:style-name="${newStyle}"/></text:p>`);
        }
      }

      return pXml;
    });

    return `<${tagName}${attrs}>${updatedInner}</${tagName}>`;
  });

  // Restore masked <presentation:notes> blocks untouched
  for (let i = 0; i < notesPlaceholders.length; i += 1) {
    working = working.replace(`__SN_NOTES_PLACEHOLDER_${i}__`, () => notesPlaceholders[i]);
  }

  if (derivedXmlList.length > 0 && working.includes('</office:automatic-styles>')) {
    working = working.replace(
      '</office:automatic-styles>',
      `${derivedXmlList.join('')}</office:automatic-styles>`
    );
  }

  return { contentXml: working, modifiedCount };
}

/**
 * Normalizes a staged .odp file in-place when uniform-baseline paragraphs are detected.
 */
export async function normalizeOdpFileInPlace(odpPath) {
  const raw = await fs.readFile(odpPath);
  const zip = await JSZip.loadAsync(raw);

  const contentFile = zip.file('content.xml');
  if (!contentFile) return { fixedParagraphs: 0 };

  const contentXml = await contentFile.async('string');
  const stylesFile = zip.file('styles.xml');
  const stylesXml = stylesFile ? await stylesFile.async('string') : '';

  const { contentXml: normalized, modifiedCount } = normalizeOdpContentXml(contentXml, stylesXml);
  if (modifiedCount > 0) {
    zip.file('content.xml', normalized);
    const outBuffer = await zip.generateAsync({
      type: 'nodebuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 5 },
    });
    await fs.writeFile(odpPath, outBuffer);
  }

  return { fixedParagraphs: modifiedCount };
}
