import JSZip from 'jszip';

const EMU_PER_PT = 12700;

function qName(el, localName) {
  return Array.from(el.children || []).filter((c) => c.localName === localName);
}

function firstByLocal(el, localName) {
  if (!el) return null;
  for (const child of el.children || []) {
    if (child.localName === localName) return child;
  }
  return null;
}

function findDescendant(el, localName) {
  if (!el) return null;
  const list = el.getElementsByTagName('*');
  for (let i = 0; i < list.length; i += 1) {
    if (list[i].localName === localName) return list[i];
  }
  return null;
}

function findDescendants(el, localName) {
  if (!el) return [];
  const out = [];
  const list = el.getElementsByTagName('*');
  for (let i = 0; i < list.length; i += 1) {
    if (list[i].localName === localName) out.push(list[i]);
  }
  return out;
}

function parseXml(xmlText) {
  return new DOMParser().parseFromString(xmlText, 'application/xml');
}

function resolveRelPath(baseFile, target) {
  if (!target) return '';
  if (target.startsWith('/')) return target.slice(1);
  const parts = baseFile.split('/');
  parts.pop();
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

async function readRels(zip, partPath) {
  const idx = partPath.lastIndexOf('/');
  const dir = idx >= 0 ? partPath.slice(0, idx + 1) : '';
  const name = idx >= 0 ? partPath.slice(idx + 1) : partPath;
  const relPath = `${dir}_rels/${name}.rels`;
  const file = zip.file(relPath);
  const map = new Map();
  if (!file) return map;
  const doc = parseXml(await file.async('text'));
  for (const rel of findDescendants(doc.documentElement, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    const type = rel.getAttribute('Type') || '';
    if (id && target) {
      map.set(id, {
        target: resolveRelPath(partPath, target),
        type,
      });
    }
  }
  return map;
}

async function parseThemeColors(zip) {
  const themeMap = {
    dk1: '#111827',
    lt1: '#ffffff',
    dk2: '#1f2937',
    lt2: '#f3f4f6',
    accent1: '#2563eb',
    accent2: '#dc2626',
    accent3: '#16a34a',
    accent4: '#9333ea',
    accent5: '#0891b2',
    accent6: '#ea580c',
    tx1: '#111827',
    bg1: '#ffffff',
    tx2: '#374151',
    bg2: '#f3f4f6',
  };
  const themeFile = zip.file('ppt/theme/theme1.xml');
  if (!themeFile) return themeMap;
  const doc = parseXml(await themeFile.async('text'));
  const clrScheme = findDescendant(doc.documentElement, 'clrScheme');
  if (!clrScheme) return themeMap;
  for (const child of clrScheme.children) {
    const key = child.localName;
    const srgb = findDescendant(child, 'srgbClr');
    const sys = findDescendant(child, 'sysClr');
    const val = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
    if (val) themeMap[key] = `#${val}`;
  }
  themeMap.tx1 = themeMap.dk1;
  themeMap.bg1 = themeMap.lt1;
  themeMap.tx2 = themeMap.dk2;
  themeMap.bg2 = themeMap.lt2;
  return themeMap;
}

function extractColor(container, themeColors) {
  if (!container) return null;
  const srgb = findDescendant(container, 'srgbClr');
  if (srgb?.getAttribute('val')) return `#${srgb.getAttribute('val')}`;
  const scheme = findDescendant(container, 'schemeClr');
  if (scheme?.getAttribute('val')) {
    const key = scheme.getAttribute('val');
    return themeColors[key] || null;
  }
  return null;
}

function extractTransform(el) {
  const spPr = firstByLocal(el, 'spPr') || firstByLocal(el, 'grpSpPr') || firstByLocal(el, 'xfrm');
  const xfrm = spPr?.localName === 'xfrm' ? spPr : firstByLocal(spPr, 'xfrm') || firstByLocal(el, 'xfrm');
  if (!xfrm) return null;
  const off = firstByLocal(xfrm, 'off');
  const ext = firstByLocal(xfrm, 'ext');
  if (!off || !ext) return null;
  return {
    x: Number(off.getAttribute('x') || 0),
    y: Number(off.getAttribute('y') || 0),
    w: Number(ext.getAttribute('cx') || 0),
    h: Number(ext.getAttribute('cy') || 0),
  };
}

function parseParagraphs(txBody, themeColors) {
  if (!txBody) return [];
  const paragraphs = [];
  for (const p of qName(txBody, 'p')) {
    const pPr = firstByLocal(p, 'pPr');
    const algn = pPr?.getAttribute('algn') || 'l';
    const lvl = Number(pPr?.getAttribute('lvl') || 0);
    const buNone = Boolean(findDescendant(pPr, 'buNone'));
    const buCharEl = findDescendant(pPr, 'buChar');
    const buAuto = findDescendant(pPr, 'buAutoNum');
    const bullet = buNone
      ? ''
      : buCharEl?.getAttribute('char') || (buAuto ? '•' : '');

    const runs = [];
    for (const child of p.children) {
      if (child.localName === 'r' || child.localName === 'fld') {
        const rPr = firstByLocal(child, 'rPr');
        const t = firstByLocal(child, 't');
        const text = t ? t.textContent || '' : '';
        const szRaw = rPr?.getAttribute('sz');
        const fontSizePt = szRaw ? Number(szRaw) / 100 : null;
        const bold = rPr?.getAttribute('b') === '1';
        const italic = rPr?.getAttribute('i') === '1';
        const underline = rPr?.getAttribute('u') && rPr.getAttribute('u') !== 'none';
        const fill = firstByLocal(rPr, 'solidFill');
        const color = extractColor(fill, themeColors);
        runs.push({ text, fontSizePt, bold, italic, underline, color });
      } else if (child.localName === 'br') {
        runs.push({ text: '\n' });
      }
    }
    paragraphs.push({ algn, lvl, bullet, runs });
  }
  return paragraphs;
}

async function getMediaDataUrl(zip, mediaPath) {
  const file = zip.file(mediaPath);
  if (!file) return null;
  const ext = mediaPath.split('.').pop()?.toLowerCase() || 'png';
  const mimeMap = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    webp: 'image/webp',
    svg: 'image/svg+xml',
    bmp: 'image/bmp',
  };
  const mime = mimeMap[ext] || 'image/png';
  const b64 = await file.async('base64');
  return `data:${mime};base64,${b64}`;
}

export async function parsePptxBytes(uint8Array) {
  const zip = await JSZip.loadAsync(uint8Array);
  const themeColors = await parseThemeColors(zip);

  const presFile = zip.file('ppt/presentation.xml');
  if (!presFile) {
    throw new Error('Invalid PPTX: missing ppt/presentation.xml');
  }
  const presDoc = parseXml(await presFile.async('text'));
  const presRels = await readRels(zip, 'ppt/presentation.xml');

  const sldSz = findDescendant(presDoc.documentElement, 'sldSz');
  const slideW = Number(sldSz?.getAttribute('cx') || 12192000);
  const slideH = Number(sldSz?.getAttribute('cy') || 6858000);

  const slideIds = findDescendants(presDoc.documentElement, 'sldId');
  const slides = [];
  const mediaCache = new Map();

  async function resolveImage(rel) {
    if (!rel?.target) return null;
    if (mediaCache.has(rel.target)) return mediaCache.get(rel.target);
    const url = await getMediaDataUrl(zip, rel.target);
    mediaCache.set(rel.target, url);
    return url;
  }

  for (let i = 0; i < slideIds.length; i += 1) {
    const rId =
      slideIds[i].getAttribute('r:id') ||
      slideIds[i].getAttributeNS(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'id'
      );
    const rel = presRels.get(rId);
    if (!rel) continue;

    const slidePath = rel.target;
    const slideFile = zip.file(slidePath);
    if (!slideFile) continue;

    const slideDoc = parseXml(await slideFile.async('text'));
    const slideRels = await readRels(zip, slidePath);
    const cSld = findDescendant(slideDoc.documentElement, 'cSld');

    // Background
    let bgColor = '#ffffff';
    let bgImage = null;
    const bgEl = firstByLocal(cSld, 'bg');
    const bgPr = firstByLocal(bgEl, 'bgPr');
    if (bgPr) {
      const solidFill = firstByLocal(bgPr, 'solidFill');
      const extracted = extractColor(solidFill, themeColors);
      if (extracted) bgColor = extracted;
      const blipFill = firstByLocal(bgPr, 'blipFill');
      const blip = findDescendant(blipFill, 'blip');
      const embed =
        blip?.getAttribute('r:embed') ||
        blip?.getAttributeNS(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          'embed'
        );
      if (embed && slideRels.has(embed)) {
        bgImage = await resolveImage(slideRels.get(embed));
      }
    }

    const elements = [];
    const spTree = firstByLocal(cSld, 'spTree');

    async function walkTree(container, offsetX = 0, offsetY = 0) {
      if (!container) return;
      for (const child of container.children) {
        if (child.localName === 'sp') {
          const box = extractTransform(child);
          if (!box) continue;
          const spPr = firstByLocal(child, 'spPr');
          const fillColor = extractColor(firstByLocal(spPr, 'solidFill'), themeColors);
          const ln = firstByLocal(spPr, 'ln');
          const borderColor = extractColor(firstByLocal(ln, 'solidFill'), themeColors);
          const txBody = firstByLocal(child, 'txBody');
          const paragraphs = parseParagraphs(txBody, themeColors);
          elements.push({
            kind: 'shape',
            x: ((box.x + offsetX) / slideW) * 100,
            y: ((box.y + offsetY) / slideH) * 100,
            w: (box.w / slideW) * 100,
            h: (box.h / slideH) * 100,
            fillColor,
            borderColor,
            paragraphs,
          });
        } else if (child.localName === 'pic') {
          const box = extractTransform(child);
          const blipFill = firstByLocal(child, 'blipFill');
          const blip = findDescendant(blipFill, 'blip');
          const embed =
            blip?.getAttribute('r:embed') ||
            blip?.getAttributeNS(
              'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
              'embed'
            );
          const imgUrl = embed && slideRels.has(embed) ? await resolveImage(slideRels.get(embed)) : null;
          if (box && imgUrl) {
            elements.push({
              kind: 'image',
              x: ((box.x + offsetX) / slideW) * 100,
              y: ((box.y + offsetY) / slideH) * 100,
              w: (box.w / slideW) * 100,
              h: (box.h / slideH) * 100,
              src: imgUrl,
            });
          }
        } else if (child.localName === 'graphicFrame') {
          const box = extractTransform(child);
          const tbl = findDescendant(child, 'tbl');
          if (box && tbl) {
            const rows = qName(tbl, 'tr').map((tr) =>
              qName(tr, 'tc').map((tc) => {
                const txBody = firstByLocal(tc, 'txBody');
                const paras = parseParagraphs(txBody, themeColors);
                return paras.map((p) => p.runs.map((r) => r.text).join('')).join('\n');
              })
            );
            elements.push({
              kind: 'table',
              x: ((box.x + offsetX) / slideW) * 100,
              y: ((box.y + offsetY) / slideH) * 100,
              w: (box.w / slideW) * 100,
              h: (box.h / slideH) * 100,
              rows,
            });
          }
        } else if (child.localName === 'grpSp') {
          await walkTree(child, offsetX, offsetY);
        }
      }
    }

    await walkTree(spTree);

    // Speaker notes
    let notes = '';
    for (const [, r] of slideRels) {
      if (r.type.includes('notesSlide')) {
        const nf = zip.file(r.target);
        if (nf) {
          const nDoc = parseXml(await nf.async('text'));
          const texts = findDescendants(nDoc.documentElement, 't')
            .map((t) => t.textContent || '')
            .filter((s) => s.trim() && !/^\d+$/.test(s.trim()));
          notes = texts.join(' ').trim();
        }
      }
    }

    slides.push({
      index: slides.length + 1,
      bgColor,
      bgImage,
      elements,
      notes,
    });
  }

  return {
    slideWidthPt: slideW / EMU_PER_PT,
    slideHeightPt: slideH / EMU_PER_PT,
    aspectRatio: slideW / slideH,
    slides,
  };
}
