import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import type { PresentationData, SlideElement, SlideItem } from '../types/office';

const EMU_PER_PX = 9525;

function parseXml(xmlText: string): Document {
  return new DOMParser().parseFromString(xmlText, 'application/xml');
}

function getByLocalName(parent: Element | Document, name: string): Element[] {
  const out: Element[] = [];
  const all = parent.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    if (el.localName === name) out.push(el);
  }
  return out;
}

function firstByLocalName(parent: Element | Document, name: string): Element | null {
  const all = parent.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === name) return all[i];
  }
  return null;
}

function directChild(parent: Element, name: string): Element | null {
  for (let i = 0; i < parent.children.length; i++) {
    if (parent.children[i].localName === name) return parent.children[i];
  }
  return null;
}

function resolveColor(container: Element | null, themeColors: Record<string, string>): string | undefined {
  if (!container) return undefined;
  const srgb = firstByLocalName(container, 'srgbClr');
  if (srgb) {
    const val = srgb.getAttribute('val');
    if (val) return `#${val}`;
  }
  const scheme = firstByLocalName(container, 'schemeClr');
  if (scheme) {
    const key = scheme.getAttribute('val') || '';
    if (themeColors[key]) return themeColors[key];
    // sensible Office default fallbacks
    const defaults: Record<string, string> = {
      tx1: '#111827',
      dk1: '#111827',
      bg1: '#FFFFFF',
      lt1: '#FFFFFF',
      tx2: '#374151',
      dk2: '#1F2937',
      bg2: '#F3F4F6',
      lt2: '#E5E7EB',
      accent1: '#185ABD',
      accent2: '#C43E1C',
      accent3: '#107C41',
      accent4: '#D97706',
      accent5: '#2563EB',
      accent6: '#7C3AED',
    };
    return defaults[key];
  }
  return undefined;
}

function getMimeFromExt(path: string): string {
  const ext = path.split('.').pop()?.toLowerCase() || '';
  if (ext === 'png') return 'image/png';
  if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  if (ext === 'gif') return 'image/gif';
  if (ext === 'webp') return 'image/webp';
  if (ext === 'svg') return 'image/svg+xml';
  if (ext === 'bmp') return 'image/bmp';
  return 'image/png';
}

function resolveZipTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (baseDir + '/' + target).split('/');
  const resolved: string[] = [];
  for (const part of parts) {
    if (!part || part === '.') continue;
    if (part === '..') resolved.pop();
    else resolved.push(part);
  }
  return resolved.join('/');
}

async function readRels(zip: JSZip, relsPath: string): Promise<Record<string, string>> {
  const map: Record<string, string> = {};
  const file = zip.file(relsPath);
  if (!file) return map;
  const doc = parseXml(await file.async('text'));
  getByLocalName(doc, 'Relationship').forEach((rel) => {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) map[id] = target;
  });
  return map;
}

/**
 * Parses a real .pptx archive preserving exact slide size, backgrounds,
 * positioned shapes/textboxes, tables, fonts, colors, images, and speaker notes.
 */
export async function parsePptxBuffer(buffer: ArrayBuffer): Promise<PresentationData> {
  const zip = await JSZip.loadAsync(buffer);

  // 1. Theme colors
  const themeColors: Record<string, string> = {};
  const themeFile = zip.file('ppt/theme/theme1.xml');
  if (themeFile) {
    const themeDoc = parseXml(await themeFile.async('text'));
    const clrScheme = firstByLocalName(themeDoc, 'clrScheme');
    if (clrScheme) {
      Array.from(clrScheme.children).forEach((child) => {
        const srgb = firstByLocalName(child, 'srgbClr');
        const sys = firstByLocalName(child, 'sysClr');
        const val = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
        if (val) themeColors[child.localName] = `#${val}`;
      });
    }
  }

  // 2. Presentation dimensions & slide order
  let slideCx = 12192000; // default 16:9 widescreen
  let slideCy = 6858000;
  const presFile = zip.file('ppt/presentation.xml');
  const presRels = await readRels(zip, 'ppt/_rels/presentation.xml.rels');
  const slidePaths: string[] = [];

  if (presFile) {
    const presDoc = parseXml(await presFile.async('text'));
    const sldSz = firstByLocalName(presDoc, 'sldSz');
    if (sldSz) {
      slideCx = Number(sldSz.getAttribute('cx')) || slideCx;
      slideCy = Number(sldSz.getAttribute('cy')) || slideCy;
    }
    const sldIds = getByLocalName(presDoc, 'sldId');
    sldIds.forEach((s) => {
      const rId = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      if (rId && presRels[rId]) {
        slidePaths.push(resolveZipTarget('ppt', presRels[rId]));
      }
    });
  }

  // Fallback if sldId order wasn't resolved
  if (slidePaths.length === 0) {
    Object.keys(zip.files)
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
      .sort((a, b) => {
        const na = parseInt(a.match(/slide(\d+)/)?.[1] || '0', 10);
        const nb = parseInt(b.match(/slide(\d+)/)?.[1] || '0', 10);
        return na - nb;
      })
      .forEach((p) => slidePaths.push(p));
  }

  const widthPx = Math.round(slideCx / EMU_PER_PX);
  const heightPx = Math.round(slideCy / EMU_PER_PX);
  const slides: SlideItem[] = [];

  // Cache embedded media as base64 data URLs
  const mediaCache: Record<string, string> = {};
  const loadMedia = async (zipPath: string): Promise<string | undefined> => {
    if (mediaCache[zipPath]) return mediaCache[zipPath];
    const f = zip.file(zipPath);
    if (!f) return undefined;
    const b64 = await f.async('base64');
    const url = `data:${getMimeFromExt(zipPath)};base64,${b64}`;
    mediaCache[zipPath] = url;
    return url;
  };

  for (let idx = 0; idx < slidePaths.length; idx++) {
    const sPath = slidePaths[idx];
    const sFile = zip.file(sPath);
    if (!sFile) continue;

    const sDir = sPath.substring(0, sPath.lastIndexOf('/'));
    const sName = sPath.substring(sPath.lastIndexOf('/') + 1);
    const rels = await readRels(zip, `${sDir}/_rels/${sName}.rels`);
    const doc = parseXml(await sFile.async('text'));

    // Background
    let background = '#FFFFFF';
    let backgroundImage: string | undefined;
    const bgPr = firstByLocalName(doc, 'bgPr');
    if (bgPr) {
      const gradFill = directChild(bgPr, 'gradFill');
      const solidFill = directChild(bgPr, 'solidFill');
      const blipFill = directChild(bgPr, 'blipFill');
      if (blipFill) {
        const blip = firstByLocalName(blipFill, 'blip');
        const rEmbed =
          blip?.getAttribute('r:embed') ||
          blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
        if (rEmbed && rels[rEmbed]) {
          backgroundImage = await loadMedia(resolveZipTarget(sDir, rels[rEmbed]));
        }
      } else if (gradFill) {
        const stops = getByLocalName(gradFill, 'gs')
          .map((gs) => resolveColor(gs, themeColors))
          .filter(Boolean) as string[];
        if (stops.length >= 2) {
          background = `linear-gradient(135deg, ${stops[0]} 0%, ${stops[stops.length - 1]} 100%)`;
        }
      } else if (solidFill) {
        background = resolveColor(solidFill, themeColors) || '#FFFFFF';
      }
    }

    const elements: SlideElement[] = [];
    const spTree = firstByLocalName(doc, 'spTree');
    if (spTree) {
      for (let ci = 0; ci < spTree.children.length; ci++) {
        const node = spTree.children[ci];
        if (node.localName === 'sp') {
          const xfrm = firstByLocalName(node, 'xfrm');
          const off = xfrm ? firstByLocalName(xfrm, 'off') : null;
          const ext = xfrm ? firstByLocalName(xfrm, 'ext') : null;
          const x = off ? (Number(off.getAttribute('x')) / slideCx) * 100 : 6;
          const y = off ? (Number(off.getAttribute('y')) / slideCy) * 100 : 10;
          const w = ext ? (Number(ext.getAttribute('cx')) / slideCx) * 100 : 80;
          const h = ext ? (Number(ext.getAttribute('cy')) / slideCy) * 100 : 18;

          const spPr = directChild(node, 'spPr');
          const solidFill = spPr ? directChild(spPr, 'solidFill') : null;
          const bg = solidFill ? resolveColor(solidFill, themeColors) : undefined;
          const ln = spPr ? directChild(spPr, 'ln') : null;
          const lnFill = ln ? directChild(ln, 'solidFill') : null;
          const borderColor = lnFill ? resolveColor(lnFill, themeColors) : undefined;

          const prstGeom = spPr ? firstByLocalName(spPr, 'prstGeom') : null;
          const prst = prstGeom?.getAttribute('prst');

          const txBody = directChild(node, 'txBody');
          const paras: string[] = [];
          let fontSize: number | undefined;
          let color: string | undefined;
          let bold = false;
          let italic = false;
          let align: 'left' | 'center' | 'right' = 'left';

          if (txBody) {
            getByLocalName(txBody, 'p').forEach((p) => {
              const pPr = directChild(p, 'pPr');
              const algn = pPr?.getAttribute('algn');
              if (algn === 'ctr') align = 'center';
              else if (algn === 'r') align = 'right';
              const hasBullet = pPr && directChild(pPr, 'buChar');

              let line = '';
              getByLocalName(p, 'r').forEach((r) => {
                const rPr = directChild(r, 'rPr');
                if (rPr) {
                  const sz = rPr.getAttribute('sz');
                  if (sz && !fontSize) {
                    fontSize = Math.round((Number(sz) / 100) * (960 / Math.max(480, widthPx)) * 1.15);
                  }
                  if (rPr.getAttribute('b') === '1') bold = true;
                  if (rPr.getAttribute('i') === '1') italic = true;
                  const rf = directChild(rPr, 'solidFill');
                  if (rf && !color) color = resolveColor(rf, themeColors);
                }
                const tEl = firstByLocalName(r, 't');
                if (tEl?.textContent) line += tEl.textContent;
              });
              if (line.trim().length > 0) {
                paras.push(hasBullet ? `• ${line}` : line);
              }
            });
          }

          const text = paras.join('\n').trim();
          if (!text && !bg && !borderColor) continue;

          elements.push({
            id: `el-${idx}-${ci}`,
            kind: bg || borderColor || prst === 'ellipse' ? 'shape' : 'text',
            shapeType: prst === 'ellipse' ? 'ellipse' : prst === 'roundRect' ? 'roundRect' : 'rect',
            x: Math.max(0, Math.min(98, x)),
            y: Math.max(0, Math.min(98, y)),
            w: Math.max(2, Math.min(100, w)),
            h: Math.max(1, Math.min(100, h)),
            text: text || undefined,
            fontSize: fontSize ? Math.max(11, Math.min(64, fontSize)) : 20,
            color: color || (bg && isDarkColor(bg) ? '#FFFFFF' : '#111827'),
            bold,
            italic,
            align,
            bg,
            borderColor,
            borderRadius: prst === 'roundRect' ? 10 : 0,
          });
        } else if (node.localName === 'pic') {
          const xfrm = firstByLocalName(node, 'xfrm');
          const off = xfrm ? firstByLocalName(xfrm, 'off') : null;
          const ext = xfrm ? firstByLocalName(xfrm, 'ext') : null;
          const blip = firstByLocalName(node, 'blip');
          const rEmbed =
            blip?.getAttribute('r:embed') ||
            blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
          if (rEmbed && rels[rEmbed]) {
            const src = await loadMedia(resolveZipTarget(sDir, rels[rEmbed]));
            if (src) {
              elements.push({
                id: `img-${idx}-${ci}`,
                kind: 'image',
                x: off ? Math.max(0, (Number(off.getAttribute('x')) / slideCx) * 100) : 10,
                y: off ? Math.max(0, (Number(off.getAttribute('y')) / slideCy) * 100) : 10,
                w: ext ? Math.min(100, (Number(ext.getAttribute('cx')) / slideCx) * 100) : 40,
                h: ext ? Math.min(100, (Number(ext.getAttribute('cy')) / slideCy) * 100) : 40,
                src,
              });
            }
          }
        } else if (node.localName === 'graphicFrame') {
          const tbl = firstByLocalName(node, 'tbl');
          if (tbl) {
            const xfrm = firstByLocalName(node, 'xfrm');
            const off = xfrm ? firstByLocalName(xfrm, 'off') : null;
            const ext = xfrm ? firstByLocalName(xfrm, 'ext') : null;
            const tableRows: string[][] = getByLocalName(tbl, 'tr').map((tr) =>
              getByLocalName(tr, 'tc').map((tc) =>
                getByLocalName(tc, 't')
                  .map((t) => t.textContent || '')
                  .join('')
                  .trim()
              )
            );
            if (tableRows.length > 0) {
              elements.push({
                id: `tbl-${idx}-${ci}`,
                kind: 'table',
                x: off ? Math.max(0, (Number(off.getAttribute('x')) / slideCx) * 100) : 8,
                y: off ? Math.max(0, (Number(off.getAttribute('y')) / slideCy) * 100) : 20,
                w: ext ? Math.min(100, (Number(ext.getAttribute('cx')) / slideCx) * 100) : 84,
                h: ext ? Math.min(100, (Number(ext.getAttribute('cy')) / slideCy) * 100) : 40,
                tableRows,
              });
            }
          }
        }
      }
    }

    // Speaker notes
    let notes = '';
    const notesTarget = Object.values(rels).find((t) => t.includes('notesSlide'));
    if (notesTarget) {
      const notesFile = zip.file(resolveZipTarget(sDir, notesTarget));
      if (notesFile) {
        const notesDoc = parseXml(await notesFile.async('text'));
        notes = getByLocalName(notesDoc, 't')
          .map((t) => t.textContent || '')
          .filter((t) => t.trim() && !/^\d+$/.test(t.trim()))
          .join(' ')
          .trim();
      }
    }

    slides.push({
      id: `slide-${idx + 1}`,
      background,
      backgroundImage,
      elements,
      notes,
    });
  }

  return {
    widthPx: Math.max(640, Math.min(1440, widthPx || 960)),
    heightPx: Math.max(400, Math.min(900, heightPx || 540)),
    slides:
      slides.length > 0
        ? slides
        : [
            {
              id: 'slide-1',
              background: '#FFFFFF',
              elements: [
                {
                  id: 'e-empty',
                  kind: 'text',
                  x: 10,
                  y: 40,
                  w: 80,
                  h: 20,
                  text: 'ស្លាយទទេ',
                  fontSize: 32,
                  bold: true,
                  color: '#111827',
                  align: 'center',
                },
              ],
            },
          ],
  };
}

function isDarkColor(hex: string): boolean {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return (r * 299 + g * 587 + b * 114) / 1000 < 140;
}

/**
 * Exports our presentation deck back into a real .pptx file via pptxgenjs.
 */
export async function exportPresentationToPptx(pres: PresentationData, fileName: string): Promise<void> {
  const pptx = new PptxGenJS();
  const is4by3 = Math.abs(pres.widthPx / pres.heightPx - 4 / 3) < 0.1;
  pptx.layout = is4by3 ? 'LAYOUT_4x3' : 'LAYOUT_16x9';
  const slideW = is4by3 ? 10 : 10;
  const slideH = is4by3 ? 7.5 : 5.625;

  for (const s of pres.slides) {
    const slide = pptx.addSlide();
    if (s.backgroundImage && s.backgroundImage.startsWith('data:')) {
      slide.background = { data: s.backgroundImage };
    } else if (/^#[0-9a-fA-F]{6}$/.test(s.background)) {
      slide.background = { color: s.background.replace('#', '') };
    } else {
      const hexMatch = s.background.match(/#([0-9a-fA-F]{6})/);
      slide.background = { color: hexMatch ? hexMatch[1] : 'FFFFFF' };
    }

    if (s.notes) {
      slide.addNotes(s.notes);
    }

    for (const el of s.elements) {
      const x = (el.x / 100) * slideW;
      const y = (el.y / 100) * slideH;
      const w = (el.w / 100) * slideW;
      const h = (el.h / 100) * slideH;

      if (el.kind === 'image' && el.src && el.src.startsWith('data:')) {
        slide.addImage({ data: el.src, x, y, w, h });
      } else if (el.kind === 'table' && el.tableRows?.length) {
        const tblData = el.tableRows.map((row) =>
          row.map((cell) => ({ text: cell, options: { fontSize: 11, fontFace: 'Kantumruy Pro' } }))
        );
        slide.addTable(tblData, {
          x,
          y,
          w,
          h,
          border: { pt: 0.75, color: 'CBD5E1' },
        });
      } else if (el.kind === 'shape') {
        const shapeName = el.shapeType === 'ellipse' ? 'ellipse' : el.shapeType === 'roundRect' ? 'roundRect' : 'rect';
        slide.addShape(shapeName, {
          x,
          y,
          w,
          h,
          fill: el.bg && /^#[0-9a-fA-F]{6}$/.test(el.bg) ? { color: el.bg.replace('#', '') } : undefined,
          line: el.borderColor && /^#[0-9a-fA-F]{6}$/.test(el.borderColor)
            ? { color: el.borderColor.replace('#', ''), pt: 1 }
            : { type: 'none' },
          rectRadius: el.shapeType === 'roundRect' ? 0.1 : undefined,
        });
        if (el.text) {
          slide.addText(el.text, {
            x: x + 0.15,
            y: y + 0.1,
            w: Math.max(0.2, w - 0.3),
            h: Math.max(0.2, h - 0.2),
            fontSize: Math.round((el.fontSize || 18) * 0.75),
            color: (el.color || '#111827').replace('#', ''),
            bold: el.bold,
            italic: el.italic,
            align: el.align || 'left',
            valign: 'middle',
            fontFace: 'Kantumruy Pro',
          });
        }
      } else if (el.text) {
        slide.addText(el.text, {
          x,
          y,
          w,
          h,
          fontSize: Math.round((el.fontSize || 20) * 0.75),
          color: (el.color || '#111827').replace('#', ''),
          bold: el.bold,
          italic: el.italic,
          align: el.align || 'left',
          valign: 'top',
          fontFace: 'Kantumruy Pro',
        });
      }
    }
  }

  const safeName = fileName.replace(/\.pptx$/i, '') || 'presentation';
  await pptx.writeFile({ fileName: `${safeName}.pptx` });
}
