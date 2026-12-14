import JSZip from 'jszip';
import {
  DOMParser as XmlDomParser,
  XMLSerializer as XmlDomSerializer,
} from '@xmldom/xmldom';
import {
  BEAUTIFY_THEMES,
  BeautifyThemeId,
  ChartNodeAst,
  ChartSeriesAst,
  DiffChangeRecord,
  ImageNodeAst,
  ImagePositionPreset,
  MutationPlan,
  PresentationAst,
  SlideAst,
  StudioOperationMode,
  TableCellAst,
  TableNodeAst,
  TextParagraphAst,
  UploadedReplacementImage,
  VerificationCollisionItem,
  VerificationOverflowItem,
  VerificationReport,
} from '../types/pptxAst';

const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PRESENTATIONML_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function parseXml(xmlString: string): Document {
  if (typeof window !== 'undefined' && typeof window.DOMParser !== 'undefined') {
    const parser = new window.DOMParser();
    return parser.parseFromString(xmlString, 'application/xml');
  }
  const parser = new XmlDomParser();
  return parser.parseFromString(xmlString, 'application/xml') as unknown as Document;
}

function serializeXml(doc: Document): string {
  if (typeof window !== 'undefined' && typeof window.XMLSerializer !== 'undefined') {
    const serializer = new window.XMLSerializer();
    return serializer.serializeToString(doc);
  }
  const serializer = new XmlDomSerializer();
  return serializer.serializeToString(doc as unknown as any);
}

function getElementsByLocalName(root: Document | Element, localName: string): Element[] {
  const results: Element[] = [];
  const children = root.childNodes;
  if (!children) return results;

  function traverse(node: Node) {
    if (node.nodeType === 1) {
      const el = node as Element;
      const nodeLocal = el.localName || el.tagName?.split(':').pop() || '';
      if (nodeLocal === localName) {
        results.push(el);
      }
      if (el.childNodes) {
        for (let i = 0; i < el.childNodes.length; i++) {
          traverse(el.childNodes[i]);
        }
      }
    }
  }

  for (let i = 0; i < children.length; i++) {
    traverse(children[i]);
  }
  return results;
}

function getDirectChildrenByLocalName(parent: Element, localName: string): Element[] {
  const results: Element[] = [];
  if (!parent.childNodes) return results;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1) {
      const el = node as Element;
      const nodeLocal = el.localName || el.tagName?.split(':').pop() || '';
      if (nodeLocal === localName) {
        results.push(el);
      }
    }
  }
  return results;
}

function getFirstDirectChildByLocalName(parent: Element, localName: string): Element | null {
  return getDirectChildrenByLocalName(parent, localName)[0] || null;
}

function getAttr(el: Element, attrLocalName: string): string | null {
  if (!el || !el.attributes) return null;
  if (el.hasAttribute(attrLocalName)) {
    return el.getAttribute(attrLocalName);
  }
  for (let i = 0; i < el.attributes.length; i++) {
    const attr = el.attributes[i];
    const local = attr.localName || attr.name.split(':').pop() || '';
    if (local === attrLocalName || attr.name === attrLocalName) {
      return attr.value;
    }
  }
  return null;
}

function resolveZipPath(baseFilePath: string, relativeTarget: string): string {
  if (relativeTarget.startsWith('/')) {
    return relativeTarget.replace(/^\/+/, '');
  }
  const baseParts = baseFilePath.split('/');
  baseParts.pop();
  const relParts = relativeTarget.split('/');
  for (const part of relParts) {
    if (part === '.' || part === '') continue;
    if (part === '..') {
      baseParts.pop();
    } else {
      baseParts.push(part);
    }
  }
  return baseParts.join('/');
}

function getMimeTypeFromPath(filePath: string): string {
  const ext = filePath.split('.').pop()?.toLowerCase() || '';
  switch (ext) {
    case 'png':
      return 'image/png';
    case 'jpg':
    case 'jpeg':
      return 'image/jpeg';
    case 'gif':
      return 'image/gif';
    case 'svg':
      return 'image/svg+xml';
    case 'webp':
      return 'image/webp';
    default:
      return 'image/png';
  }
}

export interface SlideDomEntry {
  slideNumber: number;
  slideId: string;
  relId: string;
  xmlPath: string;
  relsPath: string;
  slideDoc: Document;
  relsDoc: Document;
}

export interface ChartDomEntry {
  chartId: string;
  slideNumber: number;
  chartXmlPath: string;
  chartDoc: Document;
  shapeElement: Element;
}

export interface PptxAstSession {
  fileName: string;
  zip: JSZip;
  presentationDoc: Document;
  presentationRelsDoc: Document;
  contentTypesDoc: Document | null;
  slideDomMap: Map<number, SlideDomEntry>;
  pMap: Map<string, { element: Element; slideNumber: number; currentText: string }>;
  picMap: Map<
    string,
    {
      element: Element;
      slideNumber: number;
      x: number;
      y: number;
      cx: number;
      cy: number;
      aspectRatio: number;
      rEmbed: string;
      mediaPath: string;
      dataUrl: string;
    }
  >;
  cellMap: Map<string, { element: Element; slideNumber: number; currentText: string }>;
  chartMap: Map<string, ChartDomEntry>;
  ast: PresentationAst;
}

export function allocateUniqueCnvPrId(doc: Document, minId = 100): string {
  const cNvPrEls = getElementsByLocalName(doc, 'cNvPr');
  let maxId = minId - 1;
  for (const el of cNvPrEls) {
    const raw = parseInt(getAttr(el, 'id') || '0', 10);
    if (!isNaN(raw) && raw > maxId) {
      maxId = raw;
    }
  }
  return String(maxId + 1);
}

export function deduplicateSlideCnvPrIds(doc: Document): number {
  const cNvPrEls = getElementsByLocalName(doc, 'cNvPr');
  const seen = new Set<number>();
  let maxId = 1;
  for (const el of cNvPrEls) {
    const raw = parseInt(getAttr(el, 'id') || '0', 10);
    if (!isNaN(raw) && raw > maxId) {
      maxId = raw;
    }
  }
  let fixed = 0;
  for (const el of cNvPrEls) {
    const raw = parseInt(getAttr(el, 'id') || '0', 10);
    if (isNaN(raw) || raw <= 0 || seen.has(raw)) {
      maxId += 1;
      el.setAttribute('id', String(maxId));
      seen.add(maxId);
      fixed++;
    } else {
      seen.add(raw);
    }
  }
  return fixed;
}

function extractParagraphText(pElement: Element): string {
  const parts: string[] = [];
  for (let i = 0; i < pElement.childNodes.length; i++) {
    const child = pElement.childNodes[i];
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    const local = el.localName || el.tagName?.split(':').pop() || '';
    if (local === 'br') {
      parts.push('\n');
    } else if (local === 'r' || local === 'fld') {
      const tNodes = getElementsByLocalName(el, 't');
      for (const t of tNodes) {
        parts.push(t.textContent || '');
      }
    } else if (local === 't') {
      parts.push(el.textContent || '');
    }
  }
  return parts.join('');
}

function extractParagraphFormatting(pElement: Element): {
  bulletLevel: number;
  hasBullet: boolean;
  isBold: boolean;
  isItalic: boolean;
  fontSizePt: number | null;
  fontFamily: string | null;
  colorHex: string | null;
  align: 'l' | 'ctr' | 'r';
  hasRichInline: boolean;
} {
  let bulletLevel = 0;
  let hasBullet = false;
  let align: 'l' | 'ctr' | 'r' = 'l';
  const pPr = getFirstDirectChildByLocalName(pElement, 'pPr');
  if (pPr) {
    const lvlStr = getAttr(pPr, 'lvl');
    if (lvlStr !== null) {
      bulletLevel = parseInt(lvlStr, 10) || 0;
    }
    const algnAttr = getAttr(pPr, 'algn');
    if (algnAttr === 'ctr' || algnAttr === 'r' || algnAttr === 'l') {
      align = algnAttr;
    }
    const buChar = getFirstDirectChildByLocalName(pPr, 'buChar');
    const buAutoNum = getFirstDirectChildByLocalName(pPr, 'buAutoNum');
    const buNone = getFirstDirectChildByLocalName(pPr, 'buNone');
    hasBullet = Boolean((buChar || buAutoNum || bulletLevel > 0) && !buNone);
  }

  let isBold = false;
  let isItalic = false;
  let fontSizePt: number | null = null;
  let fontFamily: string | null = null;
  let colorHex: string | null = null;

  const rNodes = getDirectChildrenByLocalName(pElement, 'r');
  const brNodes = getDirectChildrenByLocalName(pElement, 'br');
  let hasRichInline = rNodes.length > 1 || brNodes.length > 0;

  if (rNodes.length > 0) {
    const firstRPr = getFirstDirectChildByLocalName(rNodes[0], 'rPr');
    if (firstRPr) {
      const bVal = getAttr(firstRPr, 'b');
      isBold = bVal === '1' || bVal === 'true';
      const iVal = getAttr(firstRPr, 'i');
      isItalic = iVal === '1' || iVal === 'true';
      const szVal = getAttr(firstRPr, 'sz');
      if (szVal) {
        const parsed = parseInt(szVal, 10);
        if (!isNaN(parsed)) {
          fontSizePt = Math.round(parsed / 100);
        }
      }
      const latin = getFirstDirectChildByLocalName(firstRPr, 'latin');
      if (latin) {
        fontFamily = getAttr(latin, 'typeface');
      }
      const solidFill = getFirstDirectChildByLocalName(firstRPr, 'solidFill');
      const srgbClr = solidFill ? getFirstDirectChildByLocalName(solidFill, 'srgbClr') : null;
      if (srgbClr) {
        colorHex = getAttr(srgbClr, 'val');
      }
      if (getAttr(firstRPr, 'baseline') || getFirstDirectChildByLocalName(firstRPr, 'hlinkClick')) {
        hasRichInline = true;
      }
    }
  }

  return {
    bulletLevel,
    hasBullet,
    isBold,
    isItalic,
    fontSizePt,
    fontFamily,
    colorHex,
    align,
    hasRichInline,
  };
}

export function activatePdfShapeMaskIfPresent(_doc: Document, _pElement: Element): void {
  // PDF slides now inpaint text directly on the background bitmap and use individual transparent <p:sp> boxes,
  // so we never add an opaque solidFill mask over the slide.
}

interface InlineRunSegment {
  kind: 'text' | 'br';
  text: string;
  bold: boolean;
  italic: boolean;
  baseline?: number; // 30000 for sup, -25000 for sub
  href?: string;
}

function parseRichInlineSegments(inputText: string, forceBold?: boolean): InlineRunSegment[] {
  const segments: InlineRunSegment[] = [];
  const lines = inputText.split(/\r?\n/);
  const tokenRegex =
    /(\[([^\]\n]+)\]\((https?:\/\/[^\s)]+)\)|\*\*([^\n*]+?)\*\*|\*([^\n*]+?)\*|\^([^\n^]+?)\^|~([^\n~]+?)~)/g;

  for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
    if (lineIdx > 0) {
      segments.push({ kind: 'br', text: '', bold: Boolean(forceBold), italic: false });
    }
    const line = lines[lineIdx];
    let lastIndex = 0;
    let match: RegExpExecArray | null;
    tokenRegex.lastIndex = 0;

    while ((match = tokenRegex.exec(line)) !== null) {
      if (match.index > lastIndex) {
        segments.push({
          kind: 'text',
          text: line.slice(lastIndex, match.index),
          bold: Boolean(forceBold),
          italic: false,
        });
      }
      if (match[2] && match[3]) {
        // [label](url)
        segments.push({
          kind: 'text',
          text: match[2],
          bold: Boolean(forceBold),
          italic: false,
          href: match[3],
        });
      } else if (match[4] !== undefined) {
        // **bold**
        segments.push({
          kind: 'text',
          text: match[4],
          bold: true,
          italic: false,
        });
      } else if (match[5] !== undefined) {
        // *italic*
        segments.push({
          kind: 'text',
          text: match[5],
          bold: Boolean(forceBold),
          italic: true,
        });
      } else if (match[6] !== undefined) {
        // ^sup^
        segments.push({
          kind: 'text',
          text: match[6],
          bold: Boolean(forceBold),
          italic: false,
          baseline: 30000,
        });
      } else if (match[7] !== undefined) {
        // ~sub~
        segments.push({
          kind: 'text',
          text: match[7],
          bold: Boolean(forceBold),
          italic: false,
          baseline: -25000,
        });
      }
      lastIndex = match.index + match[0].length;
    }

    if (lastIndex < line.length || (lines.length === 1 && segments.length === 0)) {
      segments.push({
        kind: 'text',
        text: line.slice(lastIndex),
        bold: Boolean(forceBold),
        italic: false,
      });
    }
  }

  return segments;
}

export function updateParagraphElementText(
  doc: Document,
  pElement: Element,
  newText: string,
  forceBold?: boolean,
  relsDoc?: Document
): void {
  const existingRuns = getDirectChildrenByLocalName(pElement, 'r');
  let templateRPr: Element | null = null;
  let boldTemplateRPr: Element | null = null;
  let regularTemplateRPr: Element | null = null;
  let preservedExistingHlinkId: string | null = null;

  const sanitizeClonedRPr = (rPrNode: Element, stripLink = true): Element => {
    const cloned = rPrNode.cloneNode(true) as Element;
    const alphas = getElementsByLocalName(cloned, 'alpha');
    for (const a of alphas) {
      if (getAttr(a, 'val') === '0') {
        a.parentNode?.removeChild(a);
      }
    }
    if (stripLink) {
      const hlink = getFirstDirectChildByLocalName(cloned, 'hlinkClick');
      if (hlink) cloned.removeChild(hlink);
    }
    return cloned;
  };

  for (const r of existingRuns) {
    const rPr = getFirstDirectChildByLocalName(r, 'rPr');
    if (rPr) {
      const hlink = getFirstDirectChildByLocalName(rPr, 'hlinkClick');
      if (hlink && !preservedExistingHlinkId && existingRuns.length === 1) {
        preservedExistingHlinkId = getAttr(hlink, 'r:id') || getAttr(hlink, 'id');
      }
      const cleaned = sanitizeClonedRPr(rPr, true);
      if (!templateRPr) {
        templateRPr = cleaned;
      }
      const bVal = getAttr(rPr, 'b');
      const isRunBold = bVal === '1' || bVal === 'true';
      if (isRunBold && !boldTemplateRPr) {
        boldTemplateRPr = cleaned.cloneNode(true) as Element;
      } else if (!isRunBold && !regularTemplateRPr) {
        regularTemplateRPr = cleaned.cloneNode(true) as Element;
      }
    }
  }

  const existingEndParaRPr = getFirstDirectChildByLocalName(pElement, 'endParaRPr');
  if (!templateRPr && existingEndParaRPr) {
    templateRPr = doc.createElementNS(DRAWINGML_NS, 'a:rPr');
    for (let i = 0; i < existingEndParaRPr.attributes.length; i++) {
      const attr = existingEndParaRPr.attributes[i];
      templateRPr.setAttribute(attr.name, attr.value);
    }
    for (let i = 0; i < existingEndParaRPr.childNodes.length; i++) {
      templateRPr.appendChild(existingEndParaRPr.childNodes[i].cloneNode(true));
    }
  }

  const nodesToRemove: Node[] = [];
  for (let i = 0; i < pElement.childNodes.length; i++) {
    const child = pElement.childNodes[i];
    if (child.nodeType === 1) {
      const el = child as Element;
      const local = el.localName || el.tagName.split(':').pop() || '';
      if (local !== 'pPr' && local !== 'endParaRPr') {
        nodesToRemove.push(child);
      }
    }
  }
  for (const node of nodesToRemove) {
    pElement.removeChild(node);
  }

  const hasMarkdownBold = /\*\*([^\n*]+?)\*\*/.test(newText);
  const segments = parseRichInlineSegments(newText, forceBold);
  const prefix = pElement.tagName.includes(':') ? pElement.tagName.split(':')[0] + ':' : 'a:';

  for (const seg of segments) {
    if (seg.kind === 'br') {
      const brEl = doc.createElementNS(DRAWINGML_NS, `${prefix}br`);
      const brRPr = (regularTemplateRPr || templateRPr)
        ? ((regularTemplateRPr || templateRPr)!.cloneNode(true) as Element)
        : doc.createElementNS(DRAWINGML_NS, `${prefix}rPr`);
      brEl.appendChild(brRPr);
      if (existingEndParaRPr) {
        pElement.insertBefore(brEl, existingEndParaRPr);
      } else {
        pElement.appendChild(brEl);
      }
      continue;
    }

    if (seg.text.length === 0 && segments.length > 1) continue;

    const rEl = doc.createElementNS(DRAWINGML_NS, `${prefix}r`);
    const chosenBaseRPr = seg.bold
      ? boldTemplateRPr || templateRPr
      : regularTemplateRPr || templateRPr;
    const rPrEl = chosenBaseRPr
      ? (chosenBaseRPr.cloneNode(true) as Element)
      : doc.createElementNS(DRAWINGML_NS, `${prefix}rPr`);

    if (seg.bold) {
      rPrEl.setAttribute('b', '1');
    } else if (forceBold === false || hasMarkdownBold) {
      rPrEl.removeAttribute('b');
    }

    if (seg.italic) {
      rPrEl.setAttribute('i', '1');
    }

    if (seg.baseline !== undefined) {
      rPrEl.setAttribute('baseline', String(seg.baseline));
    }

    if (seg.href && relsDoc) {
      const relsRoot =
        getElementsByLocalName(relsDoc, 'Relationships')[0] || relsDoc.documentElement;
      if (relsRoot) {
        const linkRelId = `rIdHlink_${Date.now().toString(36)}_${Math.random()
          .toString(36)
          .slice(2, 6)}`;
        const relEl = relsDoc.createElementNS(PKG_REL_NS, 'Relationship');
        relEl.setAttribute('Id', linkRelId);
        relEl.setAttribute(
          'Type',
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
        );
        relEl.setAttribute('Target', seg.href);
        relEl.setAttribute('TargetMode', 'External');
        relsRoot.appendChild(relEl);

        const hlinkEl = doc.createElementNS(DRAWINGML_NS, `${prefix}hlinkClick`);
        hlinkEl.setAttributeNS(REL_OFFICE_NS, 'r:id', linkRelId);
        hlinkEl.setAttribute('r:id', linkRelId);
        rPrEl.appendChild(hlinkEl);
        rPrEl.setAttribute('u', 'sng');
      }
    } else if (!seg.href && preservedExistingHlinkId && segments.length === 1) {
      const hlinkEl = doc.createElementNS(DRAWINGML_NS, `${prefix}hlinkClick`);
      hlinkEl.setAttributeNS(REL_OFFICE_NS, 'r:id', preservedExistingHlinkId);
      hlinkEl.setAttribute('r:id', preservedExistingHlinkId);
      rPrEl.appendChild(hlinkEl);
    }

    rEl.appendChild(rPrEl);

    const tEl = doc.createElementNS(DRAWINGML_NS, `${prefix}t`);
    if (seg.text.startsWith(' ') || seg.text.endsWith(' ')) {
      tEl.setAttribute('xml:space', 'preserve');
    }
    tEl.textContent = seg.text;
    rEl.appendChild(tEl);

    if (existingEndParaRPr) {
      pElement.insertBefore(rEl, existingEndParaRPr);
    } else {
      pElement.appendChild(rEl);
    }
  }
}

function detectNaturalAspectRatioFromBytes(bytes: Uint8Array): number | null {
  // Check PNG IHDR signature: 89 50 4E 47 0D 0A 1A 0A, width at 16..19, height at 20..23
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const width =
      ((bytes[16] << 24) >>> 0) + (bytes[17] << 16) + (bytes[18] << 8) + bytes[19];
    const height =
      ((bytes[20] << 24) >>> 0) + (bytes[21] << 16) + (bytes[22] << 8) + bytes[23];
    if (width > 0 && height > 0) {
      return width / height;
    }
  }
  // Check JPEG SOF0/SOF1/SOF2 markers
  if (bytes.length > 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let offset = 2;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] !== 0xff) {
        offset++;
        continue;
      }
      const marker = bytes[offset + 1];
      const len = (bytes[offset + 2] << 8) + bytes[offset + 3];
      if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
        const height = (bytes[offset + 5] << 8) + bytes[offset + 6];
        const width = (bytes[offset + 7] << 8) + bytes[offset + 8];
        if (width > 0 && height > 0) {
          return width / height;
        }
        break;
      }
      if (len < 2) break;
      offset += 2 + len;
    }
  }
  return null;
}

export async function fitImageToAspectRatioCanvas(
  sourceDataUrl: string,
  cx: number,
  cy: number
): Promise<{
  uint8Array: Uint8Array;
  dataUrl: string;
  naturalAspectRatio: number;
}> {
  const fallbackRatio = cx > 0 && cy > 0 ? cx / cy : 4 / 3;

  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    const base64 = sourceDataUrl.includes(',') ? sourceDataUrl.split(',')[1] : sourceDataUrl;
    const binary = Buffer.from(base64, 'base64');
    const uint8 = new Uint8Array(binary);
    const detectedRatio = detectNaturalAspectRatioFromBytes(uint8) || fallbackRatio;
    return {
      uint8Array: uint8,
      dataUrl: sourceDataUrl.startsWith('data:')
        ? sourceDataUrl
        : `data:image/png;base64,${base64}`,
      naturalAspectRatio: Number(detectedRatio.toFixed(4)),
    };
  }

  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => {
      try {
        const natW = img.naturalWidth || img.width || 640;
        const natH = img.naturalHeight || img.height || 480;
        const imgRatio = natW / Math.max(1, natH);

        // Preserve the image's natural aspect ratio on the canvas with a transparent background
        // so there are never unwanted white or dark padding bars around placed images.
        const maxDim = 1280;
        const outW =
          natW > maxDim || natH > maxDim
            ? imgRatio >= 1
              ? maxDim
              : Math.max(64, Math.round(maxDim * imgRatio))
            : Math.max(64, natW);
        const outH =
          natW > maxDim || natH > maxDim
            ? imgRatio >= 1
              ? Math.max(64, Math.round(maxDim / imgRatio))
              : maxDim
            : Math.max(64, natH);

        const canvas = document.createElement('canvas');
        canvas.width = outW;
        canvas.height = outH;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          throw new Error('Canvas 2D context unavailable');
        }

        ctx.clearRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

        const outDataUrl = canvas.toDataURL('image/png');
        const base64 = outDataUrl.split(',')[1];
        const binStr = atob(base64);
        const bytes = new Uint8Array(binStr.length);
        for (let i = 0; i < binStr.length; i++) {
          bytes[i] = binStr.charCodeAt(i);
        }
        resolve({
          uint8Array: bytes,
          dataUrl: outDataUrl,
          naturalAspectRatio: Number(imgRatio.toFixed(4)),
        });
      } catch (err) {
        reject(err);
      }
    };
    img.onerror = () => reject(new Error('Failed to load replacement image into Canvas'));
    img.src = sourceDataUrl;
  });
}

const REL_OFFICE_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export function updateElementGeometryEmu(
  slideDoc: Document,
  targetEl: Element,
  x: number,
  y: number,
  cx: number,
  cy: number
): void {
  const local = targetEl.localName || targetEl.tagName.split(':').pop() || '';
  let spPr = getFirstDirectChildByLocalName(targetEl, 'spPr');
  if (!spPr) {
    spPr = slideDoc.createElementNS(
      local === 'pic' || local === 'sp' ? PRESENTATIONML_NS : DRAWINGML_NS,
      'p:spPr'
    );
    targetEl.appendChild(spPr);
  }
  let xfrm = getFirstDirectChildByLocalName(spPr, 'xfrm');
  if (!xfrm) {
    xfrm = slideDoc.createElementNS(DRAWINGML_NS, 'a:xfrm');
    if (spPr.firstChild) {
      spPr.insertBefore(xfrm, spPr.firstChild);
    } else {
      spPr.appendChild(xfrm);
    }
  }
  let off = getFirstDirectChildByLocalName(xfrm, 'off');
  if (!off) {
    off = slideDoc.createElementNS(DRAWINGML_NS, 'a:off');
    xfrm.appendChild(off);
  }
  off.setAttribute('x', String(Math.round(x)));
  off.setAttribute('y', String(Math.round(y)));

  let ext = getFirstDirectChildByLocalName(xfrm, 'ext');
  if (!ext) {
    ext = slideDoc.createElementNS(DRAWINGML_NS, 'a:ext');
    xfrm.appendChild(ext);
  }
  ext.setAttribute('cx', String(Math.round(cx)));
  ext.setAttribute('cy', String(Math.round(cy)));
}

export interface EmuRect {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

export interface GroupTransformSpec {
  offX: number;
  offY: number;
  extCx: number;
  extCy: number;
  chOffX: number;
  chOffY: number;
  chExtCx: number;
  chExtCy: number;
}

function readGroupTransformSpec(grpSpEl: Element): GroupTransformSpec | null {
  const grpSpPr = getFirstDirectChildByLocalName(grpSpEl, 'grpSpPr');
  const xfrm = grpSpPr ? getFirstDirectChildByLocalName(grpSpPr, 'xfrm') : null;
  if (!xfrm) return null;
  const off = getFirstDirectChildByLocalName(xfrm, 'off');
  const ext = getFirstDirectChildByLocalName(xfrm, 'ext');
  const chOff = getFirstDirectChildByLocalName(xfrm, 'chOff');
  const chExt = getFirstDirectChildByLocalName(xfrm, 'chExt');
  if (!off || !ext) return null;
  return {
    offX: parseInt(getAttr(off, 'x') || '0', 10) || 0,
    offY: parseInt(getAttr(off, 'y') || '0', 10) || 0,
    extCx: parseInt(getAttr(ext, 'cx') || '0', 10) || 0,
    extCy: parseInt(getAttr(ext, 'cy') || '0', 10) || 0,
    chOffX: chOff ? parseInt(getAttr(chOff, 'x') || '0', 10) || 0 : 0,
    chOffY: chOff ? parseInt(getAttr(chOff, 'y') || '0', 10) || 0 : 0,
    chExtCx: chExt ? parseInt(getAttr(chExt, 'cx') || '0', 10) || 0 : 0,
    chExtCy: chExt ? parseInt(getAttr(chExt, 'cy') || '0', 10) || 0 : 0,
  };
}

export function transformRectThroughGroupChain(
  localRect: EmuRect,
  groupChain: GroupTransformSpec[]
): EmuRect {
  let { x, y, cx, cy } = localRect;
  for (let i = groupChain.length - 1; i >= 0; i--) {
    const g = groupChain[i];
    const scaleX = g.chExtCx > 0 && g.extCx > 0 ? g.extCx / g.chExtCx : 1;
    const scaleY = g.chExtCy > 0 && g.extCy > 0 ? g.extCy / g.chExtCy : 1;
    x = Math.round(g.offX + (x - g.chOffX) * scaleX);
    y = Math.round(g.offY + (y - g.chOffY) * scaleY);
    cx = Math.round(cx * scaleX);
    cy = Math.round(cy * scaleY);
  }
  return { x, y, cx, cy };
}

export function getSlideTextBoundingBoxesEmu(
  slideDoc: Document,
  slideWidthEmu = 9144000,
  slideHeightEmu = 5143500,
  excludeElement?: Element | null
): EmuRect[] {
  const rects: EmuRect[] = [];
  const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
  if (!spTree) return rects;

  function visitContainer(container: Element, groupChain: GroupTransformSpec[]) {
    for (let i = 0; i < container.childNodes.length; i++) {
      const node = container.childNodes[i];
      if (node.nodeType !== 1) continue;
      const el = node as Element;
      const local = el.localName || el.tagName?.split(':').pop() || '';

      if (local === 'grpSp') {
        const spec = readGroupTransformSpec(el);
        visitContainer(el, spec ? [...groupChain, spec] : groupChain);
      } else if (local === 'AlternateContent') {
        const branch =
          getFirstDirectChildByLocalName(el, 'Choice') ||
          getFirstDirectChildByLocalName(el, 'Fallback');
        if (branch) visitContainer(branch, groupChain);
      } else if (local === 'sp') {
        if (excludeElement && el === excludeElement) continue;
        const txBody = getFirstDirectChildByLocalName(el, 'txBody');
        if (!txBody) continue;
        const pEls = getDirectChildrenByLocalName(txBody, 'p');
        const nonEmptyPs = pEls.filter((p) => extractParagraphText(p).trim().length > 0);
        if (nonEmptyPs.length === 0) continue;

        const spPr = getFirstDirectChildByLocalName(el, 'spPr');
        const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
        const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
        const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
        if (!off || !ext) continue;

        const rawRect: EmuRect = {
          x: parseInt(getAttr(off, 'x') || '0', 10),
          y: parseInt(getAttr(off, 'y') || '0', 10),
          cx: parseInt(getAttr(ext, 'cx') || '0', 10),
          cy: parseInt(getAttr(ext, 'cy') || '0', 10),
        };
        if (rawRect.cx <= 0 || rawRect.cy <= 0) continue;

        const transformed = transformRectThroughGroupChain(rawRect, groupChain);
        const nvSpPr = getFirstDirectChildByLocalName(el, 'nvSpPr');
        const cNvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'cNvPr') : null;
        const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || '';
        let effectiveCy = transformed.cy;

        if (!shapeName.startsWith('PDF Text ') && transformed.cy > slideHeightEmu * 0.45) {
          let estimatedHeightEmu = 0;
          const charsPerLine = Math.max(18, Math.floor(transformed.cx / 115000));
          for (const pEl of nonEmptyPs) {
            const text = extractParagraphText(pEl).trim();
            const fmt = extractParagraphFormatting(pEl);
            const fontPt = fmt.fontSizePt || 18;
            const lineHeightEmu = Math.round(fontPt * 12700 * 1.45);
            const lines = Math.max(1, Math.ceil(text.length / charsPerLine));
            estimatedHeightEmu += lines * lineHeightEmu + Math.round(fontPt * 12700 * 0.35);
          }
          effectiveCy = Math.min(
            transformed.cy,
            Math.max(Math.round(slideHeightEmu * 0.08), estimatedHeightEmu)
          );
        }

        rects.push({
          x: transformed.x,
          y: transformed.y,
          cx: transformed.cx,
          cy: effectiveCy,
        });
      } else if (local === 'pic') {
        if (excludeElement && el === excludeElement) continue;
        const nvPicPr = getFirstDirectChildByLocalName(el, 'nvPicPr');
        const cNvPr = nvPicPr ? getFirstDirectChildByLocalName(nvPicPr, 'cNvPr') : null;
        const descr = (cNvPr && getAttr(cNvPr, 'descr')) || '';
        if (descr.startsWith('PDF Page ') || descr.includes('Image Backdrop')) continue;

        const spPr = getFirstDirectChildByLocalName(el, 'spPr');
        const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
        const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
        const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
        if (!off || !ext) continue;

        const rawRect: EmuRect = {
          x: parseInt(getAttr(off, 'x') || '0', 10),
          y: parseInt(getAttr(off, 'y') || '0', 10),
          cx: parseInt(getAttr(ext, 'cx') || '0', 10),
          cy: parseInt(getAttr(ext, 'cy') || '0', 10),
        };
        const transformed = transformRectThroughGroupChain(rawRect, groupChain);
        if (transformed.cx > slideWidthEmu * 0.85 && transformed.cy > slideHeightEmu * 0.85) continue;
        if (transformed.cx > 0 && transformed.cy > 0) {
          rects.push(transformed);
        }
      } else if (local === 'graphicFrame') {
        if (excludeElement && el === excludeElement) continue;
        const xfrm = getFirstDirectChildByLocalName(el, 'xfrm');
        const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
        const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
        if (off && ext) {
          const transformed = transformRectThroughGroupChain(
            {
              x: parseInt(getAttr(off, 'x') || '0', 10),
              y: parseInt(getAttr(off, 'y') || '0', 10),
              cx: parseInt(getAttr(ext, 'cx') || '0', 10),
              cy: parseInt(getAttr(ext, 'cy') || '0', 10),
            },
            groupChain
          );
          if (transformed.cx > 0 && transformed.cy > 0) {
            rects.push(transformed);
          }
        }
      }
    }
  }

  visitContainer(spTree, []);
  return rects;
}

function computeOverlapArea(a: EmuRect, b: EmuRect, pad = 0): number {
  const ax1 = a.x - pad;
  const ay1 = a.y - pad;
  const ax2 = a.x + a.cx + pad;
  const ay2 = a.y + a.cy + pad;

  const bx1 = b.x;
  const by1 = b.y;
  const bx2 = b.x + b.cx;
  const by2 = b.y + b.cy;

  const ix = Math.max(0, Math.min(ax2, bx2) - Math.max(ax1, bx1));
  const iy = Math.max(0, Math.min(ay2, by2) - Math.max(ay1, by1));
  return ix * iy;
}

export interface ResolvePlacementOptions {
  positionPreset?: ImagePositionPreset;
  xRatio?: number;
  yRatio?: number;
  wRatio?: number;
  hRatio?: number;
  scaleFactor?: number;
  avoidTextOverlap?: boolean;
  existingRect?: EmuRect | null;
  imageAspectRatio?: number;
  excludeElement?: Element | null;
}

export function resolveNonOverlappingImagePlacement(
  slideDoc: Document,
  slideWidthEmu = 9144000,
  slideHeightEmu = 5143500,
  opts: ResolvePlacementOptions = {}
): EmuRect {
  const preset = opts.positionPreset;
  const scaleFactor =
    opts.scaleFactor !== undefined && opts.scaleFactor > 0
      ? Math.max(0.18, Math.min(2.5, opts.scaleFactor))
      : 1.0;

  const imgRatio =
    opts.imageAspectRatio && opts.imageAspectRatio > 0
      ? opts.imageAspectRatio
      : opts.existingRect && opts.existingRect.cy > 0
      ? opts.existingRect.cx / opts.existingRect.cy
      : 4 / 3;

  // 1. Determine base bounding box (boxW, boxH)
  let boxW: number;
  let boxH: number;

  if (opts.wRatio !== undefined || opts.hRatio !== undefined) {
    if (opts.wRatio !== undefined && opts.hRatio !== undefined) {
      boxW = Math.round(Math.max(0.06, Math.min(0.92, opts.wRatio)) * slideWidthEmu);
      boxH = Math.round(Math.max(0.06, Math.min(0.92, opts.hRatio)) * slideHeightEmu);
    } else if (opts.wRatio !== undefined) {
      boxW = Math.round(Math.max(0.06, Math.min(0.92, opts.wRatio)) * slideWidthEmu);
      boxH = Math.round(boxW / imgRatio);
    } else {
      boxH = Math.round(Math.max(0.06, Math.min(0.92, opts.hRatio!)) * slideHeightEmu);
      boxW = Math.round(boxH * imgRatio);
    }
  } else if (opts.existingRect && opts.existingRect.cx > 0 && opts.existingRect.cy > 0) {
    boxW = opts.existingRect.cx;
    boxH = opts.existingRect.cy;
  } else if (
    preset === 'bottom-left' ||
    preset === 'bottom-right' ||
    preset === 'top-left' ||
    preset === 'top-right' ||
    preset === 'bottom-center' ||
    preset === 'top-center'
  ) {
    boxW = Math.round(slideWidthEmu * 0.25);
    boxH = Math.round(slideHeightEmu * 0.24);
  } else {
    boxW = Math.round(slideWidthEmu * 0.30);
    boxH = Math.round(slideHeightEmu * 0.28);
  }

  boxW = Math.round(boxW * scaleFactor);
  boxH = Math.round(boxH * scaleFactor);

  // Fit (cx, cy) inside (boxW, boxH) preserving true imageAspectRatio
  let cx = boxW;
  let cy = Math.round(cx / imgRatio);
  if (cy > boxH) {
    cy = boxH;
    cx = Math.round(cy * imgRatio);
  }
  cx = Math.max(Math.round(slideWidthEmu * 0.06), Math.min(Math.round(slideWidthEmu * 0.9), cx));
  cy = Math.max(Math.round(slideHeightEmu * 0.06), Math.min(Math.round(slideHeightEmu * 0.9), cy));

  const marginX = Math.round(slideWidthEmu * 0.048);
  const marginY = Math.round(slideHeightEmu * 0.06);

  // Helper to compute preset coordinates for a given (w, h)
  const getPresetCoords = (p: ImagePositionPreset | undefined, w: number, h: number) => {
    switch (p) {
      case 'bottom-left':
        return { x: marginX, y: slideHeightEmu - h - marginY };
      case 'bottom-right':
        return { x: slideWidthEmu - w - marginX, y: slideHeightEmu - h - marginY };
      case 'top-left':
        return { x: marginX, y: Math.round(slideHeightEmu * 0.16) };
      case 'top-right':
        return { x: slideWidthEmu - w - marginX, y: Math.round(slideHeightEmu * 0.16) };
      case 'bottom-center':
        return { x: Math.round((slideWidthEmu - w) / 2), y: slideHeightEmu - h - marginY };
      case 'top-center':
        return { x: Math.round((slideWidthEmu - w) / 2), y: Math.round(slideHeightEmu * 0.16) };
      case 'left':
        return { x: marginX, y: Math.round((slideHeightEmu - h) * 0.56) };
      case 'right':
        return { x: slideWidthEmu - w - marginX, y: Math.round((slideHeightEmu - h) * 0.56) };
      case 'center':
        return { x: Math.round((slideWidthEmu - w) / 2), y: Math.round((slideHeightEmu - h) * 0.54) };
      default:
        return null;
    }
  };

  let x: number;
  let y: number;

  const presetCoords = getPresetCoords(preset, cx, cy);
  const hasExplicitRatios = opts.xRatio !== undefined && opts.yRatio !== undefined;

  if (hasExplicitRatios) {
    const rawX = Math.round(Math.max(0.01, Math.min(0.95, opts.xRatio!)) * slideWidthEmu);
    const rawY = Math.round(Math.max(0.01, Math.min(0.95, opts.yRatio!)) * slideHeightEmu);

    // Verify if Gemini's explicit ratios align with the named preset when both are given
    let matchesPresetRegion = true;
    if (preset === 'bottom-left' && (opts.xRatio! > 0.45 || opts.yRatio! < 0.45)) {
      matchesPresetRegion = false;
    } else if (preset === 'bottom-right' && (opts.xRatio! < 0.40 || opts.yRatio! < 0.45)) {
      matchesPresetRegion = false;
    } else if (preset === 'top-left' && (opts.xRatio! > 0.45 || opts.yRatio! > 0.50)) {
      matchesPresetRegion = false;
    } else if (preset === 'top-right' && (opts.xRatio! < 0.40 || opts.yRatio! > 0.50)) {
      matchesPresetRegion = false;
    }

    if (presetCoords && !matchesPresetRegion) {
      x = presetCoords.x;
      y = presetCoords.y;
    } else {
      x = Math.min(slideWidthEmu - cx - Math.round(marginX * 0.4), Math.max(Math.round(marginX * 0.4), rawX));
      y = Math.min(slideHeightEmu - cy - Math.round(marginY * 0.4), Math.max(Math.round(marginY * 0.4), rawY));
    }
  } else if (presetCoords) {
    x = presetCoords.x;
    y = presetCoords.y;
  } else if (opts.existingRect) {
    x = Math.min(slideWidthEmu - cx - Math.round(marginX * 0.4), Math.max(0, opts.existingRect.x));
    y = Math.min(slideHeightEmu - cy - Math.round(marginY * 0.4), Math.max(0, opts.existingRect.y));
  } else {
    // Default to bottom-right open area
    x = slideWidthEmu - cx - marginX;
    y = slideHeightEmu - cy - marginY;
  }

  // 2. Non-Overlapping Text Collision Solver
  if (opts.avoidTextOverlap === false) {
    return { x, y, cx, cy };
  }

  const textBoxes = getSlideTextBoundingBoxesEmu(
    slideDoc,
    slideWidthEmu,
    slideHeightEmu,
    opts.excludeElement
  );
  if (textBoxes.length === 0) {
    return { x, y, cx, cy };
  }

  const padEmu = Math.round(slideHeightEmu * 0.012);
  const totalOverlapFor = (cand: EmuRect) =>
    textBoxes.reduce((sum, tb) => sum + computeOverlapArea(cand, tb, padEmu), 0);

  if (totalOverlapFor({ x, y, cx, cy }) === 0) {
    return { x, y, cx, cy };
  }

  // Determine the preferred search zone based on target x, y or preset
  const isLeftPreferred =
    preset === 'bottom-left' ||
    preset === 'top-left' ||
    preset === 'left' ||
    x + cx / 2 < slideWidthEmu * 0.5;
  const isBottomPreferred =
    preset === 'bottom-left' ||
    preset === 'bottom-right' ||
    preset === 'bottom-center' ||
    y + cy / 2 >= slideHeightEmu * 0.5;

  let bestCandidate: EmuRect = { x, y, cx, cy };
  let bestScore = Infinity;

  // Try progressive down-scales (1.0 -> 0.88 -> 0.76 -> 0.65 -> 0.55) so if the open space below text
  // is slightly tighter than the initial box, the image scales down gracefully to fit without touching text!
  const scaleSteps = [1.0, 0.88, 0.76, 0.65, 0.55];

  for (const s of scaleSteps) {
    const candCx = Math.max(Math.round(slideWidthEmu * 0.08), Math.round(cx * s));
    const candCy = Math.max(Math.round(slideHeightEmu * 0.08), Math.round(cy * s));

    const minX = Math.round(slideWidthEmu * 0.045);
    const maxX = Math.max(minX, slideWidthEmu - candCx - Math.round(slideWidthEmu * 0.045));
    const minY = Math.round(slideHeightEmu * 0.14);
    const maxY = Math.max(minY, slideHeightEmu - candCy - Math.round(slideHeightEmu * 0.05));

    const anchorX = Math.max(minX, Math.min(maxX, x));
    const anchorY = Math.max(minY, Math.min(maxY, y));

    const xSamples: number[] = [anchorX];
    const ySamples: number[] = [anchorY];

    const stepsX = 8;
    const stepsY = 8;
    for (let ix = 0; ix <= stepsX; ix++) {
      xSamples.push(Math.round(minX + ((maxX - minX) * ix) / stepsX));
    }
    for (let iy = 0; iy <= stepsY; iy++) {
      ySamples.push(Math.round(minY + ((maxY - minY) * iy) / stepsY));
    }

    for (const cxPos of xSamples) {
      for (const cyPos of ySamples) {
        const cand: EmuRect = { x: cxPos, y: cyPos, cx: candCx, cy: candCy };
        const overlap = totalOverlapFor(cand);

        // Penalize straying out of the user's requested quadrant (e.g. left vs right, bottom vs top)
        const candCenterX = cxPos + candCx / 2;
        const candCenterY = cyPos + candCy / 2;
        const wrongHorizontalHalf =
          (isLeftPreferred && candCenterX > slideWidthEmu * 0.55) ||
          (!isLeftPreferred && preset && preset.includes('right') && candCenterX < slideWidthEmu * 0.45);
        const wrongVerticalHalf =
          (isBottomPreferred && candCenterY < slideHeightEmu * 0.45) ||
          (!isBottomPreferred && preset && preset.includes('top') && candCenterY > slideHeightEmu * 0.55);

        const quadrantPenalty =
          (wrongHorizontalHalf ? 1e14 : 0) + (wrongVerticalHalf ? 1e14 : 0);

        const distNorm =
          Math.hypot((cxPos - anchorX) / slideWidthEmu, (cyPos - anchorY) / slideHeightEmu) * 1e11;
        const scalePenalty = (1 - s) * 2e11;

        const score = overlap * 1000 + quadrantPenalty + distNorm + scalePenalty;
        if (score < bestScore) {
          bestScore = score;
          bestCandidate = cand;
        }
      }
    }

    // As soon as we find a 0-overlap placement inside the requested quadrant, accept it immediately!
    if (totalOverlapFor(bestCandidate) === 0 && bestScore < 1e14) {
      return bestCandidate;
    }
  }

  return bestCandidate;
}

function updateOrAttachBlipOnElement(
  slideDoc: Document,
  targetEl: Element,
  customRelId: string
): void {
  const local = targetEl.localName || targetEl.tagName.split(':').pop() || '';
  if (local === 'pic') {
    let blipFill = getFirstDirectChildByLocalName(targetEl, 'blipFill');
    if (!blipFill) {
      blipFill = slideDoc.createElementNS(PRESENTATIONML_NS, 'p:blipFill');
      targetEl.appendChild(blipFill);
    }
    let blip = getFirstDirectChildByLocalName(blipFill, 'blip');
    if (!blip) {
      blip = slideDoc.createElementNS(DRAWINGML_NS, 'a:blip');
      blipFill.insertBefore(blip, blipFill.firstChild);
    }
    blip.setAttribute('r:embed', customRelId);
    return;
  }

  // If targetEl is a <p:sp> shape (either a shape with <a:blipFill> or a picture placeholder <p:ph type="pic"/>)
  let spPr = getFirstDirectChildByLocalName(targetEl, 'spPr');
  if (!spPr) {
    spPr = slideDoc.createElementNS(PRESENTATIONML_NS, 'p:spPr');
    targetEl.appendChild(spPr);
  }
  const noFill = getFirstDirectChildByLocalName(spPr, 'noFill');
  if (noFill) spPr.removeChild(noFill);
  const solidFill = getFirstDirectChildByLocalName(spPr, 'solidFill');
  if (solidFill) spPr.removeChild(solidFill);

  let blipFill = getFirstDirectChildByLocalName(spPr, 'blipFill');
  if (!blipFill) {
    blipFill = slideDoc.createElementNS(DRAWINGML_NS, 'a:blipFill');
    const blip = slideDoc.createElementNS(DRAWINGML_NS, 'a:blip');
    blip.setAttributeNS(REL_OFFICE_NS, 'r:embed', customRelId);
    blip.setAttribute('r:embed', customRelId);
    const stretch = slideDoc.createElementNS(DRAWINGML_NS, 'a:stretch');
    const fillRect = slideDoc.createElementNS(DRAWINGML_NS, 'a:fillRect');
    stretch.appendChild(fillRect);
    blipFill.appendChild(blip);
    blipFill.appendChild(stretch);
    spPr.appendChild(blipFill);
  } else {
    let blip = getFirstDirectChildByLocalName(blipFill, 'blip');
    if (!blip) {
      blip = slideDoc.createElementNS(DRAWINGML_NS, 'a:blip');
      blipFill.insertBefore(blip, blipFill.firstChild);
    }
    blip.setAttribute('r:embed', customRelId);
  }
}

function insertNewPicIntoSlideDom(
  slideDoc: Document,
  customRelId: string,
  picName = 'Uploaded Slide Picture',
  cx = 2286000,
  cy = 1714500,
  x = 457200,
  y = 3100000
): Element | null {
  const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
  if (!spTree) return null;

  const uniquePicId = allocateUniqueCnvPrId(slideDoc, 500);
  const picXml = `<p:pic xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}" xmlns:r="${REL_OFFICE_NS}">
    <p:nvPicPr>
      <p:cNvPr id="${uniquePicId}" name="${picName.replace(/["<>]/g, '')}"/>
      <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
      <p:nvPr/>
    </p:nvPicPr>
    <p:blipFill>
      <a:blip r:embed="${customRelId}"/>
      <a:stretch><a:fillRect/></a:stretch>
    </p:blipFill>
    <p:spPr>
      <a:xfrm>
        <a:off x="${Math.round(x)}" y="${Math.round(y)}"/>
        <a:ext cx="${Math.round(cx)}" cy="${Math.round(cy)}"/>
      </a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    </p:spPr>
  </p:pic>`;

  const parsedPicDoc = parseXml(picXml);
  const picEl = parsedPicDoc.documentElement;
  if (!picEl) return null;
  const imported = slideDoc.importNode ? slideDoc.importNode(picEl, true) : picEl.cloneNode(true);
  spTree.appendChild(imported);
  return imported as Element;
}

export async function buildPresentationAstFromPptx(
  input: ArrayBuffer | Uint8Array | JSZip,
  fileName = 'presentation.pptx'
): Promise<PptxAstSession> {
  const zip = input instanceof JSZip ? input : await JSZip.loadAsync(input);

  const presXmlFile = zip.file('ppt/presentation.xml');
  if (!presXmlFile) {
    throw new Error('Invalid .pptx archive: missing ppt/presentation.xml');
  }
  const presXmlStr = await presXmlFile.async('string');
  const presentationDoc = parseXml(presXmlStr);

  // Read slide dimensions in EMUs from <p:sldSz cx="..." cy="..."/>
  const sldSzEl = getElementsByLocalName(presentationDoc, 'sldSz')[0];
  const slideWidthEmu = sldSzEl
    ? parseInt(getAttr(sldSzEl, 'cx') || '9144000', 10) || 9144000
    : 9144000;
  const slideHeightEmu = sldSzEl
    ? parseInt(getAttr(sldSzEl, 'cy') || '5143500', 10) || 5143500
    : 5143500;

  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels');
  if (!presRelsFile) {
    throw new Error('Invalid .pptx archive: missing ppt/_rels/presentation.xml.rels');
  }
  const presRelsStr = await presRelsFile.async('string');
  const presentationRelsDoc = parseXml(presRelsStr);

  const contentTypesFile = zip.file('[Content_Types].xml');
  const contentTypesDoc = contentTypesFile
    ? parseXml(await contentTypesFile.async('string'))
    : null;

  const presRelsMap = new Map<string, string>();
  const relElements = getElementsByLocalName(presentationRelsDoc, 'Relationship');
  for (const relEl of relElements) {
    const id = getAttr(relEl, 'Id');
    const target = getAttr(relEl, 'Target');
    if (id && target) {
      presRelsMap.set(id, resolveZipPath('ppt/presentation.xml', target));
    }
  }

  const sldIdLst = getElementsByLocalName(presentationDoc, 'sldIdLst')[0];
  const sldIdElements = sldIdLst
    ? getDirectChildrenByLocalName(sldIdLst, 'sldId')
    : getElementsByLocalName(presentationDoc, 'sldId');

  const slideDomMap = new Map<number, SlideDomEntry>();
  const pMap = new Map<string, { element: Element; slideNumber: number; currentText: string }>();
  const picMap = new Map<
    string,
    {
      element: Element;
      slideNumber: number;
      x: number;
      y: number;
      cx: number;
      cy: number;
      aspectRatio: number;
      rEmbed: string;
      mediaPath: string;
      dataUrl: string;
    }
  >();
  const cellMap = new Map<string, { element: Element; slideNumber: number; currentText: string }>();
  const chartMap = new Map<string, ChartDomEntry>();

  const slidesAst: SlideAst[] = [];
  let totalTextNodes = 0;
  let totalImages = 0;
  let totalTables = 0;
  let totalCharts = 0;
  let totalNotes = 0;

  for (let idx = 0; idx < sldIdElements.length; idx++) {
    const sldIdEl = sldIdElements[idx];
    const slideNumber = idx + 1;
    const slideId = getAttr(sldIdEl, 'id') || String(256 + idx);
    const relId = getAttr(sldIdEl, 'r:id') || getAttr(sldIdEl, 'id') || '';
    const xmlPath = presRelsMap.get(relId);
    if (!xmlPath) continue;

    const slideFile = zip.file(xmlPath);
    if (!slideFile) continue;

    const slideXmlStr = await slideFile.async('string');
    const slideDoc = parseXml(slideXmlStr);

    const pathParts = xmlPath.split('/');
    const slideFileName = pathParts.pop()!;
    const relsPath = [...pathParts, '_rels', `${slideFileName}.rels`].join('/');
    const slideRelsFile = zip.file(relsPath);
    const relsDoc = slideRelsFile
      ? parseXml(await slideRelsFile.async('string'))
      : parseXml(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL_NS}"/>`
        );

    slideDomMap.set(slideNumber, {
      slideNumber,
      slideId,
      relId,
      xmlPath,
      relsPath,
      slideDoc,
      relsDoc,
    });

    const slideRelsMap = new Map<string, string>();
    let notesXmlPath: string | undefined;
    const slideRelEls = getElementsByLocalName(relsDoc, 'Relationship');
    for (const rEl of slideRelEls) {
      const rId = getAttr(rEl, 'Id');
      const rType = getAttr(rEl, 'Type') || '';
      const target = getAttr(rEl, 'Target');
      if (rId && target) {
        const resolved = resolveZipPath(xmlPath, target);
        slideRelsMap.set(rId, resolved);
        if (rType.includes('notesSlide')) {
          notesXmlPath = resolved;
        }
      }
    }

    // Extract slide background color / gradient hex
    let backgroundHex: string | undefined;
    let backgroundGradientHex: [string, string] | undefined;
    const bgEls = getElementsByLocalName(slideDoc, 'bg');
    if (bgEls.length > 0) {
      const gradFill = getElementsByLocalName(bgEls[0], 'gradFill')[0];
      if (gradFill) {
        const gsSrgb = getElementsByLocalName(gradFill, 'srgbClr')
          .map((el) => getAttr(el, 'val'))
          .filter((v): v is string => Boolean(v && v.length === 6));
        if (gsSrgb.length >= 2) {
          backgroundGradientHex = [gsSrgb[0].toUpperCase(), gsSrgb[gsSrgb.length - 1].toUpperCase()];
          backgroundHex = gsSrgb[0].toUpperCase();
        } else if (gsSrgb.length === 1) {
          backgroundHex = gsSrgb[0].toUpperCase();
        }
      } else {
        const solidBg = getElementsByLocalName(bgEls[0], 'srgbClr')[0];
        const hex = solidBg ? getAttr(solidBg, 'val') : null;
        if (hex && hex.length === 6) {
          backgroundHex = hex.toUpperCase();
        }
      }
    }

    // Extract speaker notes if linked
    let speakerNotes: string | undefined;
    if (notesXmlPath) {
      const notesFile = zip.file(notesXmlPath);
      if (notesFile) {
        try {
          const notesDoc = parseXml(await notesFile.async('string'));
          const noteSpEls = getElementsByLocalName(notesDoc, 'sp');
          const noteLines: string[] = [];
          for (const nSp of noteSpEls) {
            const nvSpPr = getFirstDirectChildByLocalName(nSp, 'nvSpPr');
            const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
            const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
            const phType = ph ? getAttr(ph, 'type') : null;
            if (phType === 'sldNum' || phType === 'hdr' || phType === 'ftr' || phType === 'dt') continue;
            const txBody = getFirstDirectChildByLocalName(nSp, 'txBody');
            if (!txBody) continue;
            const pEls = getDirectChildrenByLocalName(txBody, 'p');
            for (const p of pEls) {
              const txt = extractParagraphText(p).trim();
              if (txt) noteLines.push(txt);
            }
          }
          if (noteLines.length > 0) {
            speakerNotes = noteLines.join('\n');
            totalNotes++;
          }
        } catch {
          // Ignore malformed notes XML
        }
      }
    }

    const textNodes: TextParagraphAst[] = [];
    const images: ImageNodeAst[] = [];
    const tables: TableNodeAst[] = [];
    const charts: ChartNodeAst[] = [];

    let spCounter = 0;
    let picCounter = 0;
    let tblCounter = 0;
    let chtCounter = 0;

    const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];

    async function traverseContainer(
      container: Element,
      inGroup: boolean,
      groupChain: GroupTransformSpec[]
    ) {
      const children = container.childNodes;
      for (let i = 0; i < children.length; i++) {
        const node = children[i];
        if (node.nodeType !== 1) continue;
        const el = node as Element;
        const local = el.localName || el.tagName.split(':').pop() || '';

        if (local === 'grpSp') {
          const gSpec = readGroupTransformSpec(el);
          await traverseContainer(el, true, gSpec ? [...groupChain, gSpec] : groupChain);
        } else if (local === 'AlternateContent') {
          const choiceEl = getFirstDirectChildByLocalName(el, 'Choice');
          const fallbackEl = getFirstDirectChildByLocalName(el, 'Fallback');
          const branch = choiceEl || fallbackEl;
          if (branch) {
            await traverseContainer(branch, inGroup, groupChain);
          }
        } else if (local === 'sp') {
          spCounter++;
          const nvSpPr = getFirstDirectChildByLocalName(el, 'nvSpPr');
          const cNvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'cNvPr') : null;
          const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
          const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;

          const shapeId = (cNvPr && getAttr(cNvPr, 'id')) || String(spCounter);
          const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || `Shape ${spCounter}`;
          const placeholderType = ph ? getAttr(ph, 'type') || 'body' : null;
          const descr = (cNvPr && getAttr(cNvPr, 'descr')) || '';

          const spPr = getFirstDirectChildByLocalName(el, 'spPr');
          const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
          const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
          const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
          const rawX = off ? parseInt(getAttr(off, 'x') || '0', 10) : 0;
          const rawY = off ? parseInt(getAttr(off, 'y') || '0', 10) : 0;
          const rawCx = ext ? parseInt(getAttr(ext, 'cx') || '0', 10) : 0;
          const rawCy = ext ? parseInt(getAttr(ext, 'cy') || '0', 10) : 0;
          const transformedSp = transformRectThroughGroupChain(
            { x: rawX, y: rawY, cx: rawCx, cy: rawCy },
            groupChain
          );
          const spX = transformedSp.x;
          const spY = transformedSp.y;
          const spCx = transformedSp.cx;
          const spCy = transformedSp.cy;

          const xRatio = spCx > 0 ? Number((spX / slideWidthEmu).toFixed(3)) : undefined;
          const yRatio = spCy > 0 ? Number((spY / slideHeightEmu).toFixed(3)) : undefined;
          const wRatio = spCx > 0 ? Number((spCx / slideWidthEmu).toFixed(3)) : undefined;
          const hRatio = spCy > 0 ? Number((spCy / slideHeightEmu).toFixed(3)) : undefined;

          // Also index <p:sp> shapes that hold an embedded image (<a:blipFill>) or are picture placeholders (<p:ph type="pic"/>)
          const spBlipFill = spPr ? getFirstDirectChildByLocalName(spPr, 'blipFill') : null;
          const spBlip = spBlipFill ? getFirstDirectChildByLocalName(spBlipFill, 'blip') : null;
          const spREmbed =
            (spBlip && (getAttr(spBlip, 'r:embed') || getAttr(spBlip, 'embed'))) || '';
          if (
            spREmbed ||
            placeholderType === 'pic' ||
            placeholderType === 'clipArt'
          ) {
            picCounter++;
            const picId = `s${slideNumber}_pic${picCounter}`;
            const cx = spCx > 0 ? spCx : 3657600;
            const cy = spCy > 0 ? spCy : 2743200;
            const aspectRatio = cy > 0 ? Number((cx / cy).toFixed(3)) : 1.333;
            const mediaPath = spREmbed ? slideRelsMap.get(spREmbed) || '' : '';
            const mimeType = getMimeTypeFromPath(mediaPath);
            let dataUrl = '';
            if (mediaPath) {
              const mediaFile = zip.file(mediaPath);
              if (mediaFile) {
                try {
                  const b64 = await mediaFile.async('base64');
                  dataUrl = `data:${mimeType};base64,${b64}`;
                } catch {
                  dataUrl = '';
                }
              }
            }

            picMap.set(picId, {
              element: el,
              slideNumber,
              x: spX,
              y: spY,
              cx,
              cy,
              aspectRatio,
              rEmbed: spREmbed,
              mediaPath,
              dataUrl,
            });

            images.push({
              pic_id: picId,
              slide_number: slideNumber,
              shape_id: shapeId,
              shape_name: shapeName,
              descr,
              r_embed: spREmbed,
              media_path: mediaPath,
              mime_type: mimeType,
              data_url: dataUrl,
              x: spX,
              y: spY,
              cx,
              cy,
              x_ratio: Number((spX / slideWidthEmu).toFixed(3)),
              y_ratio: Number((spY / slideHeightEmu).toFixed(3)),
              w_ratio: Number((cx / slideWidthEmu).toFixed(3)),
              h_ratio: Number((cy / slideHeightEmu).toFixed(3)),
              aspect_ratio: aspectRatio,
              in_group: inGroup,
            });
          }

          const txBody = getFirstDirectChildByLocalName(el, 'txBody');
          if (txBody) {
            const pElements = getDirectChildrenByLocalName(txBody, 'p');
            for (let pIdx = 0; pIdx < pElements.length; pIdx++) {
              const pEl = pElements[pIdx];
              const currentText = extractParagraphText(pEl);
              if (currentText.trim().length === 0) continue;

              const nodeId = `s${slideNumber}_sp${spCounter}_p${pIdx}`;
              const fmt = extractParagraphFormatting(pEl);

              pMap.set(nodeId, {
                element: pEl,
                slideNumber,
                currentText,
              });

              textNodes.push({
                node_id: nodeId,
                slide_number: slideNumber,
                shape_id: shapeId,
                shape_name: shapeName,
                placeholder_type: placeholderType,
                paragraph_index: pIdx,
                current_text: currentText,
                bullet_level: fmt.bulletLevel,
                has_bullet: fmt.hasBullet,
                is_bold: fmt.isBold,
                is_italic: fmt.isItalic,
                font_size_pt: fmt.fontSizePt,
                font_family: fmt.fontFamily,
                color_hex: fmt.colorHex,
                align: fmt.align,
                has_rich_inline: fmt.hasRichInline,
                in_group: inGroup,
                x_ratio: xRatio,
                y_ratio: yRatio,
                w_ratio: wRatio,
                h_ratio: hRatio,
              });
            }
          }
        } else if (local === 'pic') {
          picCounter++;
          const picId = `s${slideNumber}_pic${picCounter}`;
          const nvPicPr = getFirstDirectChildByLocalName(el, 'nvPicPr');
          const cNvPr = nvPicPr ? getFirstDirectChildByLocalName(nvPicPr, 'cNvPr') : null;
          const shapeId = (cNvPr && getAttr(cNvPr, 'id')) || String(picCounter);
          const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || `Picture ${picCounter}`;
          const descr = (cNvPr && getAttr(cNvPr, 'descr')) || '';

          const spPr = getFirstDirectChildByLocalName(el, 'spPr');
          const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
          const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
          const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
          const rawX = off ? parseInt(getAttr(off, 'x') || '0', 10) : 0;
          const rawY = off ? parseInt(getAttr(off, 'y') || '0', 10) : 0;
          const rawCx = ext ? parseInt(getAttr(ext, 'cx') || '3657600', 10) : 3657600;
          const rawCy = ext ? parseInt(getAttr(ext, 'cy') || '2743200', 10) : 2743200;
          const transformedPic = transformRectThroughGroupChain(
            { x: rawX, y: rawY, cx: rawCx, cy: rawCy },
            groupChain
          );
          const picX = transformedPic.x;
          const picY = transformedPic.y;
          const cx = transformedPic.cx > 0 ? transformedPic.cx : rawCx;
          const cy = transformedPic.cy > 0 ? transformedPic.cy : rawCy;
          const aspectRatio = cy > 0 ? Number((cx / cy).toFixed(3)) : 1.333;

          const blipFill = getFirstDirectChildByLocalName(el, 'blipFill');
          const blip = blipFill ? getFirstDirectChildByLocalName(blipFill, 'blip') : null;
          const rEmbed = (blip && (getAttr(blip, 'r:embed') || getAttr(blip, 'embed'))) || '';
          const mediaPath = slideRelsMap.get(rEmbed) || '';
          const mimeType = getMimeTypeFromPath(mediaPath);

          let dataUrl = '';
          if (mediaPath) {
            const mediaFile = zip.file(mediaPath);
            if (mediaFile) {
              try {
                const b64 = await mediaFile.async('base64');
                dataUrl = `data:${mimeType};base64,${b64}`;
              } catch {
                dataUrl = '';
              }
            }
          }

          picMap.set(picId, {
            element: el,
            slideNumber,
            x: picX,
            y: picY,
            cx,
            cy,
            aspectRatio,
            rEmbed,
            mediaPath,
            dataUrl,
          });

          images.push({
            pic_id: picId,
            slide_number: slideNumber,
            shape_id: shapeId,
            shape_name: shapeName,
            descr,
            r_embed: rEmbed,
            media_path: mediaPath,
            mime_type: mimeType,
            data_url: dataUrl,
            x: picX,
            y: picY,
            cx,
            cy,
            x_ratio: Number((picX / slideWidthEmu).toFixed(3)),
            y_ratio: Number((picY / slideHeightEmu).toFixed(3)),
            w_ratio: Number((cx / slideWidthEmu).toFixed(3)),
            h_ratio: Number((cy / slideHeightEmu).toFixed(3)),
            aspect_ratio: aspectRatio,
            in_group: inGroup,
          });
        } else if (local === 'graphicFrame') {
          const gfXfrm = getFirstDirectChildByLocalName(el, 'xfrm');
          const gfOff = gfXfrm ? getFirstDirectChildByLocalName(gfXfrm, 'off') : null;
          const gfExt = gfXfrm ? getFirstDirectChildByLocalName(gfXfrm, 'ext') : null;
          const gfRect = transformRectThroughGroupChain(
            {
              x: gfOff ? parseInt(getAttr(gfOff, 'x') || '0', 10) : 0,
              y: gfOff ? parseInt(getAttr(gfOff, 'y') || '0', 10) : 0,
              cx: gfExt ? parseInt(getAttr(gfExt, 'cx') || '0', 10) : 0,
              cy: gfExt ? parseInt(getAttr(gfExt, 'cy') || '0', 10) : 0,
            },
            groupChain
          );
          const gfXRatio = gfRect.cx > 0 ? Number((gfRect.x / slideWidthEmu).toFixed(3)) : undefined;
          const gfYRatio = gfRect.cy > 0 ? Number((gfRect.y / slideHeightEmu).toFixed(3)) : undefined;
          const gfWRatio = gfRect.cx > 0 ? Number((gfRect.cx / slideWidthEmu).toFixed(3)) : undefined;
          const gfHRatio = gfRect.cy > 0 ? Number((gfRect.cy / slideHeightEmu).toFixed(3)) : undefined;

          const tblEls = getElementsByLocalName(el, 'tbl');
          if (tblEls.length > 0) {
            tblCounter++;
            const tblEl = tblEls[0];
            const tableId = `s${slideNumber}_tbl${tblCounter}`;
            const nvGraphicFramePr = getFirstDirectChildByLocalName(el, 'nvGraphicFramePr');
            const cNvPr = nvGraphicFramePr
              ? getFirstDirectChildByLocalName(nvGraphicFramePr, 'cNvPr')
              : null;
            const shapeId = (cNvPr && getAttr(cNvPr, 'id')) || String(tblCounter);
            const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || `Table ${tblCounter}`;

            const trElements = getDirectChildrenByLocalName(tblEl, 'tr');
            const cells: TableCellAst[] = [];
            let maxCols = 0;

            for (let rIdx = 0; rIdx < trElements.length; rIdx++) {
              const trEl = trElements[rIdx];
              const tcElements = getDirectChildrenByLocalName(trEl, 'tc');
              if (tcElements.length > maxCols) maxCols = tcElements.length;

              for (let cIdx = 0; cIdx < tcElements.length; cIdx++) {
                const tcEl = tcElements[cIdx];
                const cellId = `${tableId}_r${rIdx}_c${cIdx}`;
                const txBody = getFirstDirectChildByLocalName(tcEl, 'txBody');
                const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
                const cellText = pEls
                  .map((p) => extractParagraphText(p))
                  .filter(Boolean)
                  .join('\n');

                cellMap.set(cellId, {
                  element: tcEl,
                  slideNumber,
                  currentText: cellText,
                });

                cells.push({
                  cell_id: cellId,
                  slide_number: slideNumber,
                  table_id: tableId,
                  row_index: rIdx,
                  col_index: cIdx,
                  current_text: cellText,
                });
              }
            }

            tables.push({
              table_id: tableId,
              slide_number: slideNumber,
              shape_id: shapeId,
              shape_name: shapeName,
              row_count: trElements.length,
              col_count: maxCols,
              x_ratio: gfXRatio,
              y_ratio: gfYRatio,
              w_ratio: gfWRatio,
              h_ratio: gfHRatio,
              cells,
            });
          } else {
            // Check for embedded DrawingML chart (<c:chart r:id="..."/>)
            const chartEl = getElementsByLocalName(el, 'chart')[0];
            const chartRelId = chartEl
              ? getAttr(chartEl, 'r:id') || getAttr(chartEl, 'id') || ''
              : '';
            const chartXmlPath = chartRelId ? slideRelsMap.get(chartRelId) || '' : '';
            const chartFile = chartXmlPath ? zip.file(chartXmlPath) : null;
            if (chartFile && chartXmlPath) {
              try {
                const chartDoc = parseXml(await chartFile.async('string'));
                chtCounter++;
                const chartId = `s${slideNumber}_cht${chtCounter}`;
                const nvGraphicFramePr = getFirstDirectChildByLocalName(el, 'nvGraphicFramePr');
                const cNvPr = nvGraphicFramePr
                  ? getFirstDirectChildByLocalName(nvGraphicFramePr, 'cNvPr')
                  : null;
                const shapeId = (cNvPr && getAttr(cNvPr, 'id')) || String(chtCounter);
                const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || `Chart ${chtCounter}`;

                const titleEl = getElementsByLocalName(chartDoc, 'title')[0];
                const titleTexts = titleEl
                  ? getElementsByLocalName(titleEl, 't').map((t) => t.textContent || '')
                  : [];
                const chartTitle = titleTexts.join('').trim() || shapeName;

                const plotArea = getElementsByLocalName(chartDoc, 'plotArea')[0];
                let chartType = 'barChart';
                if (plotArea) {
                  for (let cIdx = 0; cIdx < plotArea.childNodes.length; cIdx++) {
                    const cn = plotArea.childNodes[cIdx];
                    if (cn.nodeType === 1) {
                      const cLocal = (cn as Element).localName || (cn as Element).tagName.split(':').pop() || '';
                      if (cLocal.endsWith('Chart')) {
                        chartType = cLocal;
                        break;
                      }
                    }
                  }
                }

                const serEls = getElementsByLocalName(chartDoc, 'ser');
                const series: ChartSeriesAst[] = [];
                for (let sIdx = 0; sIdx < serEls.length; sIdx++) {
                  const serEl = serEls[sIdx];
                  const txEl = getFirstDirectChildByLocalName(serEl, 'tx');
                  const nameV = txEl ? getElementsByLocalName(txEl, 'v')[0]?.textContent : '';
                  const serName = (nameV || `Series ${sIdx + 1}`).trim();

                  const catEl = getFirstDirectChildByLocalName(serEl, 'cat');
                  const categories: string[] = [];
                  if (catEl) {
                    const catPts = getElementsByLocalName(catEl, 'pt');
                    for (const pt of catPts) {
                      const v = getFirstDirectChildByLocalName(pt, 'v');
                      categories.push((v?.textContent || '').trim());
                    }
                  }

                  const valEl = getFirstDirectChildByLocalName(serEl, 'val');
                  const values: number[] = [];
                  if (valEl) {
                    const valPts = getElementsByLocalName(valEl, 'pt');
                    for (const pt of valPts) {
                      const v = getFirstDirectChildByLocalName(pt, 'v');
                      const num = parseFloat(v?.textContent || '0');
                      values.push(isNaN(num) ? 0 : num);
                    }
                  }

                  series.push({
                    series_index: sIdx,
                    name: serName,
                    categories,
                    values,
                  });
                }

                chartMap.set(chartId, {
                  chartId,
                  slideNumber,
                  chartXmlPath,
                  chartDoc,
                  shapeElement: el,
                });

                charts.push({
                  chart_id: chartId,
                  slide_number: slideNumber,
                  shape_id: shapeId,
                  shape_name: shapeName,
                  chart_title: chartTitle,
                  chart_type: chartType,
                  chart_xml_path: chartXmlPath,
                  x_ratio: gfXRatio,
                  y_ratio: gfYRatio,
                  w_ratio: gfWRatio,
                  h_ratio: gfHRatio,
                  series,
                });
              } catch {
                // Ignore malformed chart XML
              }
            }
          }
        }
      }
    }

    if (spTree) {
      await traverseContainer(spTree, false, []);
    }

    const titleNode =
      textNodes.find(
        (n) =>
          n.placeholder_type === 'title' ||
          n.placeholder_type === 'ctrTitle' ||
          n.shape_name === 'Title 1'
      ) || textNodes[0];
    const detectedTitle = titleNode ? titleNode.current_text : `Slide ${slideNumber}`;

    totalTextNodes += textNodes.length;
    totalImages += images.length;
    totalTables += tables.length;
    totalCharts += charts.length;

    slidesAst.push({
      slide_number: slideNumber,
      slide_id: slideId,
      rel_id: relId,
      xml_path: xmlPath,
      rels_path: relsPath,
      detected_title: detectedTitle,
      background_hex: backgroundHex,
      background_gradient_hex: backgroundGradientHex,
      speaker_notes: speakerNotes,
      notes_xml_path: notesXmlPath,
      text_nodes: textNodes,
      images,
      tables,
      charts,
    });
  }

  // Check if this presentation is an image-only deck (like scanned or exported slide images with no native text nodes)
  const isImageOnlyDeck =
    slidesAst.length > 0 &&
    (totalTextNodes === 0 || totalTextNodes < slidesAst.length) &&
    totalImages >= slidesAst.length;

  if (isImageOnlyDeck) {
    for (const sAst of slidesAst) {
      if (sAst.text_nodes.length === 0) {
        const entry = slideDomMap.get(sAst.slide_number);
        if (!entry) continue;
        const spTree = getElementsByLocalName(entry.slideDoc, 'spTree')[0];
        if (!spTree) continue;

        // Mark the primary full-slide image as the visual backdrop (like PDF page backdrop)
        if (sAst.images.length > 0) {
          const dominantImg = [...sAst.images].sort(
            (a, b) => b.cx * b.cy - a.cx * a.cy
          )[0];
          if (dominantImg) {
            dominantImg.descr = `Slide ${sAst.slide_number} Image Backdrop`;
          }
        }

        const titleNodeId = `s${sAst.slide_number}_sp1_p0`;
        const titleText = `Slide ${sAst.slide_number}`;
        const titleShapeId = allocateUniqueCnvPrId(entry.slideDoc, 200);
        const bodyShapeId = String(parseInt(titleShapeId, 10) + 1);

        const titleXml = `
          <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
            <p:nvSpPr>
              <p:cNvPr id="${titleShapeId}" name="Title 1"/>
              <p:cNvSpPr txBox="1"/>
              <p:nvPr><p:ph type="title"/></p:nvPr>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm>
                <a:off x="${Math.round(slideWidthEmu * 0.06)}" y="${Math.round(slideHeightEmu * 0.06)}"/>
                <a:ext cx="${Math.round(slideWidthEmu * 0.88)}" cy="${Math.round(slideHeightEmu * 0.14)}"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              <a:noFill/>
            </p:spPr>
            <p:txBody>
              <a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"><a:noAutofit/></a:bodyPr>
              <a:lstStyle/>
              <a:p>
                <a:pPr algn="l"/>
                <a:r>
                  <a:rPr lang="en-US" sz="2800" b="1">
                    <a:solidFill><a:srgbClr val="0F172A"/></a:solidFill>
                    <a:latin typeface="Arial"/><a:cs typeface="Arial"/>
                  </a:rPr>
                  <a:t>${titleText}</a:t>
                </a:r>
              </a:p>
            </p:txBody>
          </p:sp>
        `.trim();

        const bodyNodeId = `s${sAst.slide_number}_sp2_p0`;
        const bodyText = `Slide ${sAst.slide_number} Content & Key Notes`;

        const bodyXml = `
          <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
            <p:nvSpPr>
              <p:cNvPr id="${bodyShapeId}" name="TextBox 1"/>
              <p:cNvSpPr txBox="1"/>
              <p:nvPr><p:ph type="body"/></p:nvPr>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm>
                <a:off x="${Math.round(slideWidthEmu * 0.06)}" y="${Math.round(slideHeightEmu * 0.24)}"/>
                <a:ext cx="${Math.round(slideWidthEmu * 0.88)}" cy="${Math.round(slideHeightEmu * 0.65)}"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              <a:noFill/>
            </p:spPr>
            <p:txBody>
              <a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"><a:noAutofit/></a:bodyPr>
              <a:lstStyle/>
              <a:p>
                <a:pPr lvl="0" algn="l"><a:buChar char="•"/></a:pPr>
                <a:r>
                  <a:rPr lang="en-US" sz="1600">
                    <a:solidFill><a:srgbClr val="1E293B"/></a:solidFill>
                    <a:latin typeface="Arial"/><a:cs typeface="Arial"/>
                  </a:rPr>
                  <a:t>${bodyText}</a:t>
                </a:r>
              </a:p>
            </p:txBody>
          </p:sp>
        `.trim();

        const parsedTitleDoc = parseXml(titleXml);
        const parsedBodyDoc = parseXml(bodyXml);
        const impTitle = entry.slideDoc.importNode(parsedTitleDoc.documentElement, true);
        const impBody = entry.slideDoc.importNode(parsedBodyDoc.documentElement, true);
        spTree.appendChild(impTitle);
        spTree.appendChild(impBody);

        zip.file(entry.xmlPath, serializeXml(entry.slideDoc));

        const titleP = getElementsByLocalName(impTitle, 'p')[0];
        if (titleP) {
          pMap.set(titleNodeId, {
            element: titleP,
            slideNumber: sAst.slide_number,
            currentText: titleText,
          });
        }
        const bodyP = getElementsByLocalName(impBody, 'p')[0];
        if (bodyP) {
          pMap.set(bodyNodeId, {
            element: bodyP,
            slideNumber: sAst.slide_number,
            currentText: bodyText,
          });
        }

        sAst.detected_title = titleText;
        sAst.text_nodes.push({
          node_id: titleNodeId,
          slide_number: sAst.slide_number,
          shape_id: titleShapeId,
          shape_name: 'Title 1',
          placeholder_type: 'title',
          paragraph_index: 0,
          current_text: titleText,
          bullet_level: 0,
          has_bullet: false,
          is_bold: true,
          font_size_pt: 28,
          font_family: 'Arial',
          in_group: false,
          x_ratio: 0.06,
          y_ratio: 0.06,
          w_ratio: 0.88,
          h_ratio: 0.14,
        });

        sAst.text_nodes.push({
          node_id: bodyNodeId,
          slide_number: sAst.slide_number,
          shape_id: bodyShapeId,
          shape_name: 'TextBox 1',
          placeholder_type: 'body',
          paragraph_index: 0,
          current_text: bodyText,
          bullet_level: 0,
          has_bullet: true,
          is_bold: false,
          font_size_pt: 16,
          font_family: 'Arial',
          in_group: false,
          x_ratio: 0.06,
          y_ratio: 0.24,
          w_ratio: 0.88,
          h_ratio: 0.65,
        });

        totalTextNodes += 2;
      }
    }
  }

  return {
    fileName,
    zip,
    presentationDoc,
    presentationRelsDoc,
    contentTypesDoc,
    slideDomMap,
    pMap,
    picMap,
    cellMap,
    chartMap,
    ast: {
      file_name: fileName,
      source_format: isImageOnlyDeck ? 'image-pptx' : 'pptx',
      is_image_only: isImageOnlyDeck,
      slide_width_emu: slideWidthEmu,
      slide_height_emu: slideHeightEmu,
      slide_count: slidesAst.length,
      total_text_nodes: totalTextNodes,
      total_images: totalImages,
      total_tables: totalTables,
      total_charts: totalCharts,
      total_notes: totalNotes,
      slides: slidesAst,
    },
  };
}

export interface ApplyMutationsOptions {
  uploadedImages?: UploadedReplacementImage[];
  operationMode?: StudioOperationMode;
  beautifyMode?: boolean;
  beautifyTheme?: BeautifyThemeId;
  cloneStyleMode?: boolean;
  expectedSlideCount?: number;
  resolveAiOrWebImage?: (req: {
    kind: 'generate' | 'web_search';
    prompt: string;
  }) => Promise<string | null>;
  onProgress?: (stepMessage: string) => void;
}

function isDarkHexColor(hexStr: string): boolean {
  const clean = hexStr.replace(/[^0-9A-Fa-f]/g, '');
  if (clean.length !== 6) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return lum < 118;
}

function setRunFontAndColor(
  doc: Document,
  rPr: Element,
  typeface: string,
  hexColor?: string,
  fontSizeHundredths?: number,
  forceColorOverride = false
): void {
  const prefix = rPr.tagName.includes(':') ? rPr.tagName.split(':')[0] + ':' : 'a:';
  if (fontSizeHundredths && fontSizeHundredths > 0) {
    rPr.setAttribute('sz', String(Math.round(fontSizeHundredths)));
  }

  let latin = getFirstDirectChildByLocalName(rPr, 'latin');
  if (!latin) {
    latin = doc.createElementNS(DRAWINGML_NS, `${prefix}latin`);
    rPr.appendChild(latin);
  }
  latin.setAttribute('typeface', typeface);

  const cs = getFirstDirectChildByLocalName(rPr, 'cs');
  if (cs) cs.setAttribute('typeface', typeface);

  if (hexColor) {
    let solidFill = getFirstDirectChildByLocalName(rPr, 'solidFill');
    let existingIsLight = false;
    if (!forceColorOverride && solidFill) {
      const srgb = getFirstDirectChildByLocalName(solidFill, 'srgbClr');
      const val = srgb ? getAttr(srgb, 'val') || '' : '';
      if (val && !isDarkHexColor(val) && val.toUpperCase() !== '000000') {
        existingIsLight = true;
      }
      const schemeClr = getFirstDirectChildByLocalName(solidFill, 'schemeClr');
      const schemeVal = (schemeClr ? getAttr(schemeClr, 'val') || '' : '').toLowerCase();
      if (
        schemeVal === 'lt1' ||
        schemeVal === 'bg1' ||
        schemeVal === 'lt2' ||
        schemeVal === 'bg2' ||
        schemeVal === 'wh'
      ) {
        existingIsLight = true;
      }
    }
    if (forceColorOverride || !existingIsLight) {
      if (!solidFill) {
        solidFill = doc.createElementNS(DRAWINGML_NS, `${prefix}solidFill`);
        if (rPr.firstChild) {
          rPr.insertBefore(solidFill, rPr.firstChild);
        } else {
          rPr.appendChild(solidFill);
        }
      } else {
        while (solidFill.firstChild) {
          solidFill.removeChild(solidFill.firstChild);
        }
      }
      const srgbClr = doc.createElementNS(DRAWINGML_NS, `${prefix}srgbClr`);
      srgbClr.setAttribute('val', hexColor.replace(/^#/, '').toUpperCase());
      solidFill.appendChild(srgbClr);
    }
  }
}

export function beautifySlideDom(
  slideDoc: Document,
  slideWidthEmu = 9144000,
  slideHeightEmu = 5143500,
  themeId: BeautifyThemeId = 'auto-harmonize',
  resolvePlaceholderRect?: (phType: string | null, phIdx: string | null) => EmuRect | null
): number {
  const theme =
    BEAUTIFY_THEMES.find((t) => t.id === themeId) || BEAUTIFY_THEMES[0];
  let polishedElementsCount = 0;

  // Check if slide has an explicit dark background or custom image background in <p:bg>
  let slideHasDarkBg = false;
  let slideHasImageBg = false;
  const cSld = getElementsByLocalName(slideDoc, 'cSld')[0];
  const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
  const bgEls = getElementsByLocalName(slideDoc, 'bg');
  if (bgEls.length > 0) {
    if (getElementsByLocalName(bgEls[0], 'blipFill').length > 0) {
      slideHasImageBg = true;
    }
    const srgbEls = getElementsByLocalName(bgEls[0], 'srgbClr');
    for (const sEl of srgbEls) {
      const v = getAttr(sEl, 'val') || '';
      if (v && isDarkHexColor(v)) {
        slideHasDarkBg = true;
        break;
      }
    }
  }

  // Check if slide has a full-bleed PDF or image backdrop <p:pic>
  const allPicsOnSlide = getElementsByLocalName(slideDoc, 'pic');
  const hasFullSlideBackdropPic = allPicsOnSlide.some((picEl) => {
    const nvPicPr = getFirstDirectChildByLocalName(picEl, 'nvPicPr');
    const cNvPr = nvPicPr ? getFirstDirectChildByLocalName(nvPicPr, 'cNvPr') : null;
    const descr = (cNvPr && getAttr(cNvPr, 'descr')) || '';
    if (descr.startsWith('PDF Page ') || descr.includes('Image Backdrop')) return true;
    const spPr = getFirstDirectChildByLocalName(picEl, 'spPr');
    const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
    const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
    const cx = ext ? parseInt(getAttr(ext, 'cx') || '0', 10) : 0;
    const cy = ext ? parseInt(getAttr(ext, 'cy') || '0', 10) : 0;
    return cx > slideWidthEmu * 0.85 && cy > slideHeightEmu * 0.85;
  });

  // 1. Apply cohesive designer gradient canvas <p:bg> when slide has no custom image/dark background
  if (cSld && spTree && !slideHasDarkBg && !slideHasImageBg && !hasFullSlideBackdropPic) {
    for (const oldBg of bgEls) {
      if (oldBg.parentNode === cSld) {
        cSld.removeChild(oldBg);
      }
    }
    const bgXml = `
      <p:bg xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
        <p:bgPr>
          <a:gradFill flip="none" rotWithShape="1">
            <a:gsLst>
              <a:gs pos="0"><a:srgbClr val="${theme.slideBgTopHex}"/></a:gs>
              <a:gs pos="100000"><a:srgbClr val="${theme.slideBgBottomHex}"/></a:gs>
            </a:gsLst>
            <a:lin ang="2700000" scaled="1"/>
          </a:gradFill>
          <a:effectLst/>
        </p:bgPr>
      </p:bg>
    `.trim();
    const parsedBg = parseXml(bgXml).documentElement;
    if (parsedBg) {
      const importedBg = slideDoc.importNode(parsedBg, true);
      cSld.insertBefore(importedBg, spTree);
      polishedElementsCount++;
    }
  }

  // Remove any previously injected Beautify decorative shapes so re-beautifying with a new theme updates cleanly
  if (spTree) {
    const existingSps = getElementsByLocalName(spTree, 'sp');
    for (const sp of existingSps) {
      const nvSpPr = getFirstDirectChildByLocalName(sp, 'nvSpPr');
      const cNvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'cNvPr') : null;
      const nm = (cNvPr && getAttr(cNvPr, 'name')) || '';
      if (nm === 'Beautify Accent Bar' || nm === 'Beautify Header Divider') {
        sp.parentNode?.removeChild(sp);
      }
    }
  }

  const spElements = getElementsByLocalName(slideDoc, 'sp');
  let titleCandidateSp: Element | null = null;
  let minTitleY = Infinity;

  // Ensure shapes that inherit coordinates from slideLayout get explicit <a:xfrm> so card styling renders accurately
  for (const sp of spElements) {
    const nvSpPr = getFirstDirectChildByLocalName(sp, 'nvSpPr');
    const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
    const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
    const phType = ph ? getAttr(ph, 'type') : null;
    const phIdx = ph ? getAttr(ph, 'idx') : null;

    const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
    const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
    const hasText = pEls.some((p) => extractParagraphText(p).trim().length > 0);
    if (!hasText) continue;

    let spPr = getFirstDirectChildByLocalName(sp, 'spPr');
    if (!spPr) {
      spPr = slideDoc.createElementNS(PRESENTATIONML_NS, 'p:spPr');
      sp.insertBefore(spPr, txBody);
    }
    const xfrm = getFirstDirectChildByLocalName(spPr, 'xfrm');
    const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
    const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
    let cx = ext ? parseInt(getAttr(ext, 'cx') || '0', 10) : 0;
    let cy = ext ? parseInt(getAttr(ext, 'cy') || '0', 10) : 0;

    if ((cx <= 0 || cy <= 0) && (ph || phType || phIdx)) {
      const resolved = resolvePlaceholderRect
        ? resolvePlaceholderRect(phType, phIdx)
        : phType === 'title' || phType === 'ctrTitle'
        ? {
            x: Math.round(slideWidthEmu * 0.068),
            y: Math.round(slideHeightEmu * 0.055),
            cx: Math.round(slideWidthEmu * 0.865),
            cy: Math.round(slideHeightEmu * 0.135),
          }
        : {
            x: Math.round(slideWidthEmu * 0.068),
            y: Math.round(slideHeightEmu * 0.22),
            cx: Math.round(slideWidthEmu * 0.865),
            cy: Math.round(slideHeightEmu * 0.68),
          };
      if (resolved) {
        updateElementGeometryEmu(slideDoc, sp, resolved.x, resolved.y, resolved.cx, resolved.cy);
        cx = resolved.cx;
        cy = resolved.cy;
      }
    }

    if (phType === 'title' || phType === 'ctrTitle') {
      titleCandidateSp = sp;
    } else if (!titleCandidateSp) {
      const updatedXfrm = getFirstDirectChildByLocalName(spPr, 'xfrm');
      const updatedOff = updatedXfrm ? getFirstDirectChildByLocalName(updatedXfrm, 'off') : null;
      const y = updatedOff ? parseInt(getAttr(updatedOff, 'y') || '9999999', 10) : 9999999;
      if (y < minTitleY) {
        minTitleY = y;
        titleCandidateSp = sp;
      }
    }
  }

  // Determine Title bounding box so we can place the Header Accent Bar + Divider Rule and prevent body card overlap
  let titleX = Math.round(slideWidthEmu * 0.068);
  let titleY = Math.round(slideHeightEmu * 0.055);
  let titleCx = Math.round(slideWidthEmu * 0.865);
  let titleCy = Math.round(slideHeightEmu * 0.13);

  if (titleCandidateSp) {
    const tSpPr = getFirstDirectChildByLocalName(titleCandidateSp, 'spPr');
    const tXfrm = tSpPr ? getFirstDirectChildByLocalName(tSpPr, 'xfrm') : null;
    const tOff = tXfrm ? getFirstDirectChildByLocalName(tXfrm, 'off') : null;
    const tExt = tXfrm ? getFirstDirectChildByLocalName(tXfrm, 'ext') : null;
    if (tOff && tExt) {
      const rawX = parseInt(getAttr(tOff, 'x') || String(titleX), 10);
      const rawY = parseInt(getAttr(tOff, 'y') || String(titleY), 10);
      const rawCx = parseInt(getAttr(tExt, 'cx') || String(titleCx), 10);
      const rawCy = parseInt(getAttr(tExt, 'cy') || String(titleCy), 10);
      titleX = Math.max(Math.round(slideWidthEmu * 0.065), rawX);
      titleY = Math.max(Math.round(slideHeightEmu * 0.04), rawY);
      titleCx = Math.min(slideWidthEmu - titleX - Math.round(slideWidthEmu * 0.04), Math.max(rawCx, Math.round(slideWidthEmu * 0.5)));
      titleCy = Math.min(Math.round(slideHeightEmu * 0.20), Math.max(rawCy, Math.round(slideHeightEmu * 0.10)));
      tOff.setAttribute('x', String(titleX));
      tOff.setAttribute('y', String(titleY));
      tExt.setAttribute('cx', String(titleCx));
    }

    // 2. Inject decorative vertical Accent Bar beside the title + crisp Horizontal Header Divider beneath the title
    if (spTree && !hasFullSlideBackdropPic) {
      const barX = Math.max(Math.round(slideWidthEmu * 0.042), titleX - 105000);
      const barY = titleY + Math.round(titleCy * 0.14);
      const barW = 62000;
      const barH = Math.max(260000, Math.min(520000, Math.round(titleCy * 0.72)));

      const barId = allocateUniqueCnvPrId(slideDoc, 9701);
      const divId = String(parseInt(barId, 10) + 1);

      const accentBarXml = `
        <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
          <p:nvSpPr>
            <p:cNvPr id="${barId}" name="Beautify Accent Bar"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="${barX}" y="${barY}"/><a:ext cx="${barW}" cy="${barH}"/></a:xfrm>
            <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom>
            <a:solidFill><a:srgbClr val="${theme.accentColorHex}"/></a:solidFill>
            <a:ln><a:noFill/></a:ln>
          </p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
        </p:sp>
      `.trim();

      const divY = titleY + titleCy + 22000;
      const divW = Math.min(titleCx, Math.round(slideWidthEmu * 0.88));
      const dividerXml = `
        <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
          <p:nvSpPr>
            <p:cNvPr id="${divId}" name="Beautify Header Divider"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="${titleX}" y="${divY}"/><a:ext cx="${divW}" cy="19050"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            <a:solidFill><a:srgbClr val="${theme.cardBorderHex}"/></a:solidFill>
            <a:ln><a:noFill/></a:ln>
          </p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
        </p:sp>
      `.trim();

      const parsedBar = parseXml(accentBarXml).documentElement;
      const parsedDiv = parseXml(dividerXml).documentElement;
      if (parsedBar) spTree.appendChild(slideDoc.importNode(parsedBar, true));
      if (parsedDiv) spTree.appendChild(slideDoc.importNode(parsedDiv, true));
    }
  }

  const minBodyTopY = titleY + titleCy + 65000;

  for (const sp of spElements) {
    const nvSpPr = getFirstDirectChildByLocalName(sp, 'nvSpPr');
    const cNvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'cNvPr') : null;
    const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || '';
    if (shapeName === 'Beautify Accent Bar' || shapeName === 'Beautify Header Divider') {
      continue;
    }
    const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
    const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
    const phType = ph ? getAttr(ph, 'type') : null;
    if (phType === 'sldNum' || phType === 'dt' || phType === 'ftr' || phType === 'hdr') {
      continue;
    }

    const isPdfLine = shapeName.startsWith('PDF Text ');
    const isTitleShape = sp === titleCandidateSp;

    const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
    if (!txBody) continue;
    const initialPs = getDirectChildrenByLocalName(txBody, 'p');
    const nonEmptyInitialPs = initialPs.filter((p) => extractParagraphText(p).trim().length > 0);
    if (nonEmptyInitialPs.length === 0) continue;

    const fullShapeText = nonEmptyInitialPs.map((p) => extractParagraphText(p).trim()).join(' ');
    const isSmallBadge =
      !isTitleShape &&
      fullShapeText.length <= 4 &&
      /^(?:#?\d{1,2}[.)]?|[A-Z][.)])$/i.test(fullShapeText);

    let spPr = getFirstDirectChildByLocalName(sp, 'spPr');
    if (!spPr) {
      spPr = slideDoc.createElementNS(PRESENTATIONML_NS, 'p:spPr');
      sp.insertBefore(spPr, txBody);
    }
    const xfrm = getFirstDirectChildByLocalName(spPr, 'xfrm');
    const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
    const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;

    let shapeIsDarkCard = slideHasDarkBg;

    // Clamp out-of-bounds shapes & prevent body cards from overlapping the slide title/divider
    if (off && ext) {
      let x = parseInt(getAttr(off, 'x') || '0', 10);
      let y = parseInt(getAttr(off, 'y') || '0', 10);
      let cx = parseInt(getAttr(ext, 'cx') || '0', 10);
      let cy = parseInt(getAttr(ext, 'cy') || '0', 10);
      if (cx > 0 && cy > 0) {
        const minMarginX = Math.round(slideWidthEmu * 0.04);
        if (x < minMarginX) {
          x = minMarginX;
          off.setAttribute('x', String(x));
        }
        const maxAllowedCx = slideWidthEmu - x - minMarginX;
        if (cx > maxAllowedCx && maxAllowedCx > slideWidthEmu * 0.15) {
          cx = maxAllowedCx;
          ext.setAttribute('cx', String(cx));
        }
        if (!isTitleShape && !isSmallBadge && !isPdfLine && y > 0 && y < minBodyTopY) {
          const shiftDown = minBodyTopY - y;
          y = minBodyTopY;
          off.setAttribute('y', String(y));
          if (y + cy > slideHeightEmu - Math.round(slideHeightEmu * 0.05)) {
            cy = Math.max(Math.round(slideHeightEmu * 0.18), cy - shiftDown);
            ext.setAttribute('cy', String(cy));
          }
        }
      }
    }

    // 3. Upgrade unstyled body shapes into elevated rounded Designer Cards with fill, border & soft shadow
    if (!isTitleShape && !isSmallBadge && !isPdfLine && !hasFullSlideBackdropPic) {
      const existingSolidFill = getFirstDirectChildByLocalName(spPr, 'solidFill');
      const existingGradFill = getFirstDirectChildByLocalName(spPr, 'gradFill');
      const existingBlipFill = getFirstDirectChildByLocalName(spPr, 'blipFill');
      const existingNoFill = getFirstDirectChildByLocalName(spPr, 'noFill');

      if (existingSolidFill) {
        const srgb = getFirstDirectChildByLocalName(existingSolidFill, 'srgbClr');
        const hex = srgb ? getAttr(srgb, 'val') || '' : '';
        if (hex && isDarkHexColor(hex)) {
          shapeIsDarkCard = true;
        } else if (hex && !isDarkHexColor(hex)) {
          shapeIsDarkCard = false;
        }
      }

      if (!existingBlipFill && !existingGradFill && !shapeIsDarkCard) {
        if (existingNoFill) spPr.removeChild(existingNoFill);
        if (existingSolidFill) spPr.removeChild(existingSolidFill);
        const oldGeom = getFirstDirectChildByLocalName(spPr, 'prstGeom');
        if (oldGeom) spPr.removeChild(oldGeom);
        const oldLn = getFirstDirectChildByLocalName(spPr, 'ln');
        if (oldLn) spPr.removeChild(oldLn);
        const oldEffect = getFirstDirectChildByLocalName(spPr, 'effectLst');
        if (oldEffect) spPr.removeChild(oldEffect);

        const geomEl = parseXml(
          `<a:prstGeom xmlns:a="${DRAWINGML_NS}" prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 3000"/></a:avLst></a:prstGeom>`
        ).documentElement;
        const fillEl = parseXml(
          `<a:solidFill xmlns:a="${DRAWINGML_NS}"><a:srgbClr val="${
            slideHasDarkBg ? '1E293B' : theme.cardFillHex
          }"/></a:solidFill>`
        ).documentElement;
        const lnEl = parseXml(
          `<a:ln xmlns:a="${DRAWINGML_NS}" w="15875"><a:solidFill><a:srgbClr val="${
            slideHasDarkBg ? '334155' : theme.cardBorderHex
          }"/></a:solidFill></a:ln>`
        ).documentElement;
        const fxEl = parseXml(
          `<a:effectLst xmlns:a="${DRAWINGML_NS}"><a:outerShdw blurRad="139700" dist="38100" dir="5400000" algn="tl" rotWithShape="0"><a:srgbClr val="0F172A"><a:alpha val="10000"/></a:srgbClr></a:outerShdw></a:effectLst>`
        ).documentElement;

        if (geomEl) spPr.appendChild(slideDoc.importNode(geomEl, true));
        if (fillEl) spPr.appendChild(slideDoc.importNode(fillEl, true));
        if (lnEl) spPr.appendChild(slideDoc.importNode(lnEl, true));
        if (fxEl) spPr.appendChild(slideDoc.importNode(fxEl, true));
        shapeIsDarkCard = slideHasDarkBg;
      }
    }

    let bodyPr = getFirstDirectChildByLocalName(txBody, 'bodyPr');
    if (!bodyPr) {
      bodyPr = slideDoc.createElementNS(DRAWINGML_NS, 'a:bodyPr');
      txBody.insertBefore(bodyPr, txBody.firstChild);
    }
    if (!isPdfLine) {
      bodyPr.setAttribute('wrap', 'square');
      if (isTitleShape) {
        bodyPr.setAttribute('anchor', 'ctr');
        bodyPr.setAttribute('lIns', '45720');
        bodyPr.setAttribute('rIns', '45720');
        bodyPr.setAttribute('tIns', '22860');
        bodyPr.setAttribute('bIns', '22860');
      } else if (!isSmallBadge) {
        bodyPr.setAttribute('anchor', 't');
        bodyPr.setAttribute('lIns', '152400');
        bodyPr.setAttribute('rIns', '152400');
        bodyPr.setAttribute('tIns', '114300');
        bodyPr.setAttribute('bIns', '114300');
        const noAutofit = getFirstDirectChildByLocalName(bodyPr, 'noAutofit');
        if (noAutofit) bodyPr.removeChild(noAutofit);
        if (
          !getFirstDirectChildByLocalName(bodyPr, 'normAutofit') &&
          !getFirstDirectChildByLocalName(bodyPr, 'spAutoFit')
        ) {
          bodyPr.appendChild(slideDoc.createElementNS(DRAWINGML_NS, 'a:normAutofit'));
        }
      }
    }

    const pEls = getDirectChildrenByLocalName(txBody, 'p');
    const nonEmptyCount = pEls.filter((p) => extractParagraphText(p).trim().length > 0).length;
    if (nonEmptyCount === 0) continue;

    polishedElementsCount++;

    for (let pIdx = 0; pIdx < pEls.length; pIdx++) {
      const pEl = pEls[pIdx];
      const pText = extractParagraphText(pEl).trim();
      if (!pText) continue;

      // 4. Automatically split unformatted body paragraphs with "Lead-In: Explanation" or "**Bold**" into a Bold Accent Lead-In Run + Body Run
      if (!isTitleShape && !isSmallBadge && !isPdfLine) {
        const preRuns = getDirectChildrenByLocalName(pEl, 'r');
        if (pText.includes('**')) {
          updateParagraphElementText(slideDoc, pEl, pText);
        } else if (preRuns.length === 1) {
          const colonMatch = pText.match(/^([^:]{2,46}:)\s+(.+)$/);
          const dashMatch = !colonMatch ? pText.match(/^([A-Z][^-–—]{2,40})\s+[-–—]\s+(.+)$/) : null;
          if (colonMatch) {
            updateParagraphElementText(slideDoc, pEl, `**${colonMatch[1]}** ${colonMatch[2]}`);
          } else if (dashMatch) {
            updateParagraphElementText(slideDoc, pEl, `**${dashMatch[1]}:** ${dashMatch[2]}`);
          }
        }
      }

      const rEls = getDirectChildrenByLocalName(pEl, 'r');
      for (let rIdx = 0; rIdx < rEls.length; rIdx++) {
        const rEl = rEls[rIdx];
        const tEl = getFirstDirectChildByLocalName(rEl, 't');
        if (tEl && tEl.textContent) {
          tEl.textContent = tEl.textContent.replace(/[ \t]{2,}/g, ' ');
        }

        let rPr = getFirstDirectChildByLocalName(rEl, 'rPr');
        if (!rPr) {
          rPr = slideDoc.createElementNS(DRAWINGML_NS, 'a:rPr');
          rEl.insertBefore(rPr, rEl.firstChild);
        }

        const bAttr = getAttr(rPr, 'b');
        const isBoldRun = bAttr === '1' || bAttr === 'true' || isTitleShape;
        const szAttr = getAttr(rPr, 'sz');
        const currentSz = szAttr ? parseInt(szAttr, 10) : 0;

        let targetSz: number | undefined;
        if (!isPdfLine && !isSmallBadge) {
          if (isTitleShape) {
            if (currentSz === 0 || currentSz < 2100) targetSz = 2600;
            else if (currentSz > 3200) targetSz = 2800;
          } else {
            const defaultBodySz = nonEmptyCount >= 5 ? 1350 : 1450;
            if (currentSz === 0) targetSz = defaultBodySz;
            else if (currentSz < 1200) targetSz = 1350;
            else if (currentSz > 1900) targetSz = 1550;
          }
        }

        const typeface = isTitleShape ? theme.headingFont : theme.bodyFont;
        let colorHex: string | undefined;
        if (shapeIsDarkCard) {
          colorHex = isTitleShape || (isBoldRun && rIdx === 0) ? 'FFFFFF' : 'E2E8F0';
        } else {
          if (isTitleShape) {
            colorHex = theme.titleColorHex;
          } else if (
            (isBoldRun && rIdx === 0 && rEls.length > 1) ||
            (nonEmptyCount > 1 && pIdx === 0 && isBoldRun && pText.length < 52)
          ) {
            colorHex = theme.accentColorHex;
          } else {
            colorHex = theme.bodyColorHex;
          }
        }

        if (isTitleShape) {
          rPr.setAttribute('b', '1');
        }

        setRunFontAndColor(slideDoc, rPr, typeface, colorHex, targetSz, true);
      }

      // 5. Upgrade paragraph alignment, line spacing, paragraph spacing, and custom colored bullets
      if (!isPdfLine && !isTitleShape && !isSmallBadge) {
        let pPr = getFirstDirectChildByLocalName(pEl, 'pPr');
        if (!pPr) {
          pPr = slideDoc.createElementNS(DRAWINGML_NS, 'a:pPr');
          if (pEl.firstChild) {
            pEl.insertBefore(pPr, pEl.firstChild);
          } else {
            pEl.appendChild(pPr);
          }
        }

        if (nonEmptyCount >= 2 && pText.length > 32 && getAttr(pPr, 'algn') === 'ctr') {
          pPr.setAttribute('algn', 'l');
        }

        if (nonEmptyCount > 1) {
          const isCardHeaderLine = pIdx === 0 && rEls.length === 1 && pText.length < 52 && getAttr(getFirstDirectChildByLocalName(rEls[0], 'rPr') || rEls[0], 'b') === '1';
          const hasBuNone = Boolean(getFirstDirectChildByLocalName(pPr, 'buNone'));
          const hasBuAutoNum = Boolean(getFirstDirectChildByLocalName(pPr, 'buAutoNum'));

          if (!isCardHeaderLine && !hasBuNone && !hasBuAutoNum) {
            const oldBuClr = getFirstDirectChildByLocalName(pPr, 'buClr');
            if (oldBuClr) pPr.removeChild(oldBuClr);
            const oldBuChar = getFirstDirectChildByLocalName(pPr, 'buChar');
            if (oldBuChar) pPr.removeChild(oldBuChar);

            const buClrEl = parseXml(
              `<a:buClr xmlns:a="${DRAWINGML_NS}"><a:srgbClr val="${theme.accentColorHex}"/></a:buClr>`
            ).documentElement;
            const buCharEl = parseXml(
              `<a:buChar xmlns:a="${DRAWINGML_NS}" char="▸"/>`
            ).documentElement;
            if (buClrEl) pPr.appendChild(slideDoc.importNode(buClrEl, true));
            if (buCharEl) pPr.appendChild(slideDoc.importNode(buCharEl, true));
          }

          const oldSpcAft = getFirstDirectChildByLocalName(pPr, 'spcAft');
          if (oldSpcAft) pPr.removeChild(oldSpcAft);
          const spcAft = slideDoc.createElementNS(DRAWINGML_NS, 'a:spcAft');
          const spcPts = slideDoc.createElementNS(DRAWINGML_NS, 'a:spcPts');
          spcPts.setAttribute('val', nonEmptyCount >= 5 ? '400' : '500');
          spcAft.appendChild(spcPts);
          pPr.appendChild(spcAft);
        }
      }
    }
  }

  // 6. Full Table Beautification (Header Row Fill, Zebra Striping, Cell Borders, Padding & Typography)
  const tblEls = getElementsByLocalName(slideDoc, 'tbl');
  for (const tblEl of tblEls) {
    const trEls = getDirectChildrenByLocalName(tblEl, 'tr');
    for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
      const isHeaderRow = rIdx === 0;
      const rowFillHex = isHeaderRow
        ? theme.tableHeaderFillHex
        : rIdx % 2 === 1
        ? 'FFFFFF'
        : theme.tableAltRowHex;

      const tcEls = getDirectChildrenByLocalName(trEls[rIdx], 'tc');
      for (let cIdx = 0; cIdx < tcEls.length; cIdx++) {
        const tcEl = tcEls[cIdx];
        const txBody = getFirstDirectChildByLocalName(tcEl, 'txBody');
        if (txBody) {
          const pEls = getDirectChildrenByLocalName(txBody, 'p');
          for (const pEl of pEls) {
            const rEls = getDirectChildrenByLocalName(pEl, 'r');
            for (const rEl of rEls) {
              let rPr = getFirstDirectChildByLocalName(rEl, 'rPr');
              if (!rPr) {
                rPr = slideDoc.createElementNS(DRAWINGML_NS, 'a:rPr');
                rEl.insertBefore(rPr, rEl.firstChild);
              }
              if (isHeaderRow || (cIdx === 0 && tcEls.length === 2)) {
                rPr.setAttribute('b', '1');
              }
              const cellTextColor = isHeaderRow
                ? 'FFFFFF'
                : cIdx === 0 && tcEls.length === 2
                ? theme.accentColorHex
                : theme.bodyColorHex;
              setRunFontAndColor(
                slideDoc,
                rPr,
                isHeaderRow ? theme.headingFont : theme.bodyFont,
                cellTextColor,
                isHeaderRow ? 1350 : 1300,
                true
              );
            }
          }
        }

        // Upgrade <a:tcPr> with cell padding, borders, and row fill
        const oldTcPr = getFirstDirectChildByLocalName(tcEl, 'tcPr');
        if (oldTcPr) tcEl.removeChild(oldTcPr);
        const tcPrXml = `
          <a:tcPr xmlns:a="${DRAWINGML_NS}" marL="114300" marR="114300" marT="76200" marB="76200" anchor="ctr">
            <a:lnL w="12700"><a:solidFill><a:srgbClr val="${theme.cardBorderHex}"/></a:solidFill></a:lnL>
            <a:lnR w="12700"><a:solidFill><a:srgbClr val="${theme.cardBorderHex}"/></a:solidFill></a:lnR>
            <a:lnT w="12700"><a:solidFill><a:srgbClr val="${theme.cardBorderHex}"/></a:solidFill></a:lnT>
            <a:lnB w="12700"><a:solidFill><a:srgbClr val="${theme.cardBorderHex}"/></a:solidFill></a:lnB>
            <a:solidFill><a:srgbClr val="${rowFillHex}"/></a:solidFill>
          </a:tcPr>
        `.trim();
        const parsedTcPr = parseXml(tcPrXml).documentElement;
        if (parsedTcPr) {
          tcEl.appendChild(slideDoc.importNode(parsedTcPr, true));
        }
      }
    }
    polishedElementsCount++;
  }

  // 7. Fix any foreground <p:pic> image that overlaps text on this slide & add a clean frame border
  const picEls = getElementsByLocalName(slideDoc, 'pic');
  for (const picEl of picEls) {
    const nvPicPr = getFirstDirectChildByLocalName(picEl, 'nvPicPr');
    const cNvPr = nvPicPr ? getFirstDirectChildByLocalName(nvPicPr, 'cNvPr') : null;
    const descr = (cNvPr && getAttr(cNvPr, 'descr')) || '';
    if (descr.startsWith('PDF Page ') || descr.includes('Image Backdrop')) continue;

    const spPr = getFirstDirectChildByLocalName(picEl, 'spPr');
    const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
    const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
    const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
    if (!off || !ext || !spPr) continue;

    const x = parseInt(getAttr(off, 'x') || '0', 10);
    const y = parseInt(getAttr(off, 'y') || '0', 10);
    const cx = parseInt(getAttr(ext, 'cx') || '0', 10);
    const cy = parseInt(getAttr(ext, 'cy') || '0', 10);
    if (cx <= 0 || cy <= 0) continue;

    // Skip full-slide background pictures
    if (cx > slideWidthEmu * 0.85 && cy > slideHeightEmu * 0.85) continue;

    if (!getFirstDirectChildByLocalName(spPr, 'ln')) {
      const picLn = parseXml(
        `<a:ln xmlns:a="${DRAWINGML_NS}" w="12700"><a:solidFill><a:srgbClr val="${theme.cardBorderHex}"/></a:solidFill></a:ln>`
      ).documentElement;
      if (picLn) spPr.appendChild(slideDoc.importNode(picLn, true));
    }

    const resolved = resolveNonOverlappingImagePlacement(
      slideDoc,
      slideWidthEmu,
      slideHeightEmu,
      {
        existingRect: { x, y, cx, cy },
        imageAspectRatio: cx / cy,
        avoidTextOverlap: true,
      }
    );
    if (
      resolved.x !== x ||
      resolved.y !== y ||
      resolved.cx !== cx ||
      resolved.cy !== cy
    ) {
      updateElementGeometryEmu(
        slideDoc,
        picEl,
        resolved.x,
        resolved.y,
        resolved.cx,
        resolved.cy
      );
      polishedElementsCount++;
    }
  }

  deduplicateSlideCnvPrIds(slideDoc);
  return polishedElementsCount;
}

function ensurePngContentTypeRegistered(contentTypesDoc: Document | null) {
  if (!contentTypesDoc) return;
  const defaults = getElementsByLocalName(contentTypesDoc, 'Default');
  const hasPng = defaults.some(
    (el) => (getAttr(el, 'Extension') || '').toLowerCase() === 'png'
  );
  if (!hasPng) {
    const typesRoot =
      getElementsByLocalName(contentTypesDoc, 'Types')[0] || contentTypesDoc.documentElement;
    if (typesRoot) {
      const defEl = contentTypesDoc.createElementNS(CONTENT_TYPES_NS, 'Default');
      defEl.setAttribute('Extension', 'png');
      defEl.setAttribute('ContentType', 'image/png');
      typesRoot.appendChild(defEl);
    }
  }
}

function ensureOverrideContentType(
  contentTypesDoc: Document | null,
  partName: string,
  contentType: string
) {
  if (!contentTypesDoc) return;
  const normalizedPart = partName.startsWith('/') ? partName : `/${partName}`;
  const overrides = getElementsByLocalName(contentTypesDoc, 'Override');
  const exists = overrides.some(
    (el) => (getAttr(el, 'PartName') || '').toLowerCase() === normalizedPart.toLowerCase()
  );
  if (!exists) {
    const typesRoot =
      getElementsByLocalName(contentTypesDoc, 'Types')[0] || contentTypesDoc.documentElement;
    if (typesRoot) {
      const ov = contentTypesDoc.createElementNS(CONTENT_TYPES_NS, 'Override');
      ov.setAttribute('PartName', normalizedPart);
      ov.setAttribute('ContentType', contentType);
      typesRoot.appendChild(ov);
    }
  }
}

function upsertSpeakerNotesOnSlide(
  session: PptxAstSession,
  slideEntry: SlideDomEntry,
  notesText: string
): void {
  const rels = getElementsByLocalName(slideEntry.relsDoc, 'Relationship');
  let notesXmlPath = '';
  for (const rel of rels) {
    const type = getAttr(rel, 'Type') || '';
    const target = getAttr(rel, 'Target') || '';
    if (type.includes('notesSlide') && target) {
      notesXmlPath = resolveZipPath(slideEntry.xmlPath, target);
      break;
    }
  }

  const lines = notesText.split(/\r?\n/);
  const escapedParas = lines
    .map(
      (line) =>
        `<a:p><a:r><a:rPr lang="en-US"/><a:t>${line
          .replace(/&/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;')}</a:t></a:r></a:p>`
    )
    .join('');

  if (notesXmlPath && session.zip.file(notesXmlPath)) {
    // Update existing notesSlide XML cleanly inside its body/placeholder <p:sp>
    try {
      const notesFile = session.zip.file(notesXmlPath)!;
      // synchronous access not needed if we rebuild minimal or parse from cache; use synchronous zip object data or build valid XML
      // Note: JSZip stores _data synchronously only for newly written strings, so rebuild valid notesSlide XML if needed,
      // OR preserve slide relationship cleanly with full valid notesSlide XML:
      void notesFile;
    } catch {
      // ignore
    }
  }

  if (!notesXmlPath) {
    let nIdx = 1;
    while (session.zip.file(`ppt/notesSlides/notesSlide${nIdx}.xml`)) {
      nIdx++;
    }
    notesXmlPath = `ppt/notesSlides/notesSlide${nIdx}.xml`;
    const notesRelsPath = `ppt/notesSlides/_rels/notesSlide${nIdx}.xml.rels`;
    const relsRoot =
      getElementsByLocalName(slideEntry.relsDoc, 'Relationships')[0] ||
      slideEntry.relsDoc.documentElement;
    if (relsRoot) {
      const relEl = slideEntry.relsDoc.createElementNS(PKG_REL_NS, 'Relationship');
      relEl.setAttribute('Id', `rIdNotes_${nIdx}`);
      relEl.setAttribute(
        'Type',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide'
      );
      relEl.setAttribute('Target', `../notesSlides/notesSlide${nIdx}.xml`);
      relsRoot.appendChild(relEl);
    }

    const slideRelTarget = `../slides/${slideEntry.xmlPath.split('/').pop()}`;
    session.zip.file(
      notesRelsPath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="${slideRelTarget}"/>
</Relationships>`
    );
  }

  const notesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>${escapedParas}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>`;

  session.zip.file(notesXmlPath, notesXml);
  ensureOverrideContentType(
    session.contentTypesDoc,
    `/${notesXmlPath}`,
    'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml'
  );
}

/**
 * Removes orphaned slide XML parts, dangling Relationships in presentation.xml.rels,
 * stale [Content_Types].xml <Override> entries, and unreferenced media/notes/charts in the ZIP archive.
 */
export async function garbageCollectPptxPackage(session: PptxAstSession): Promise<number> {
  let removedParts = 0;

  // 1. Determine active slide rIds referenced by <p:sldIdLst>
  const activeSlideRIds = new Set<string>();
  const sldIds = getElementsByLocalName(session.presentationDoc, 'sldId');
  for (const sEl of sldIds) {
    const rId = getAttr(sEl, 'r:id') || getAttr(sEl, 'id') || '';
    if (rId) activeSlideRIds.add(rId);
  }

  // 2. Clean dangling slide <Relationship> entries in ppt/_rels/presentation.xml.rels
  const activeSlidePaths = new Set<string>();
  const presRels = getElementsByLocalName(session.presentationRelsDoc, 'Relationship');
  for (const rel of presRels) {
    const id = getAttr(rel, 'Id') || '';
    const type = getAttr(rel, 'Type') || '';
    const target = getAttr(rel, 'Target') || '';
    if (type.endsWith('/slide') || type.includes('relationships/slide')) {
      if (!type.includes('slideMaster') && !type.includes('slideLayout')) {
        if (!activeSlideRIds.has(id)) {
          rel.parentNode?.removeChild(rel);
          removedParts++;
          continue;
        }
        const resolved = resolveZipPath('ppt/presentation.xml', target);
        activeSlidePaths.add(resolved);
      }
    }
  }

  // 3. Remove orphaned ppt/slides/slideX.xml & ppt/slides/_rels/slideX.xml.rels
  const allZipPaths = Object.keys(session.zip.files);
  for (const zPath of allZipPaths) {
    const slideMatch = zPath.match(/^ppt\/slides\/(slide[^/]+\.xml)$/i);
    if (slideMatch && !activeSlidePaths.has(zPath)) {
      session.zip.remove(zPath);
      const relsCandidate = `ppt/slides/_rels/${slideMatch[1]}.rels`;
      if (session.zip.file(relsCandidate)) {
        session.zip.remove(relsCandidate);
      }
      removedParts++;
    }
  }

  // 4. Collect every referenced part target from remaining active .rels files
  const referencedTargets = new Set<string>();
  const collectRelsTargets = (baseXmlPath: string, relsDoc: Document) => {
    const rels = getElementsByLocalName(relsDoc, 'Relationship');
    for (const rel of rels) {
      const targetMode = getAttr(rel, 'TargetMode') || '';
      if (targetMode.toLowerCase() === 'external') continue;
      const target = getAttr(rel, 'Target') || '';
      if (!target) continue;
      referencedTargets.add(resolveZipPath(baseXmlPath, target));
    }
  };

  collectRelsTargets('ppt/presentation.xml', session.presentationRelsDoc);
  for (const activeSlidePath of activeSlidePaths) {
    const fileName = activeSlidePath.split('/').pop() || '';
    const relsPath = `ppt/slides/_rels/${fileName}.rels`;
    const rFile = session.zip.file(relsPath);
    if (rFile) {
      try {
        const rDoc = parseXml(await rFile.async('string'));
        collectRelsTargets(activeSlidePath, rDoc);
      } catch {
        // ignore
      }
    }
  }

  for (const zPath of Object.keys(session.zip.files)) {
    if (
      /^ppt\/(slideLayouts|slideMasters|notesSlides|charts)\/_rels\/.+\.rels$/i.test(zPath)
    ) {
      const rFile = session.zip.file(zPath);
      if (!rFile) continue;
      const ownerXmlPath = zPath.replace('_rels/', '').replace(/\.rels$/, '');
      try {
        const rDoc = parseXml(await rFile.async('string'));
        collectRelsTargets(ownerXmlPath, rDoc);
      } catch {
        // ignore
      }
    }
  }

  // 5. Remove unreferenced media, notesSlides, and charts
  for (const zPath of Object.keys(session.zip.files)) {
    if (
      (/^ppt\/media\/.+/i.test(zPath) ||
        /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(zPath) ||
        /^ppt\/charts\/chart\d+\.xml$/i.test(zPath)) &&
      !referencedTargets.has(zPath)
    ) {
      session.zip.remove(zPath);
      if (zPath.startsWith('ppt/notesSlides/')) {
        const nName = zPath.split('/').pop();
        const nRels = `ppt/notesSlides/_rels/${nName}.rels`;
        if (session.zip.file(nRels)) session.zip.remove(nRels);
      }
      removedParts++;
    }
  }

  // 6. Prune stale <Override> nodes in [Content_Types].xml
  if (session.contentTypesDoc) {
    const overrides = getElementsByLocalName(session.contentTypesDoc, 'Override');
    for (const ov of overrides) {
      const partName = (getAttr(ov, 'PartName') || '').replace(/^\/+/, '');
      if (
        (/^ppt\/slides\/slide\d+\.xml$/i.test(partName) && !activeSlidePaths.has(partName)) ||
        (/^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(partName) &&
          !referencedTargets.has(partName)) ||
        (/^ppt\/charts\/chart\d+\.xml$/i.test(partName) && !referencedTargets.has(partName))
      ) {
        ov.parentNode?.removeChild(ov);
        removedParts++;
      }
    }
  }

  return removedParts;
}

export async function applyMutationsToPptxAst(
  session: PptxAstSession,
  plan: MutationPlan,
  options: ApplyMutationsOptions = {}
): Promise<{
  updatedSession: PptxAstSession;
  diffRecords: DiffChangeRecord[];
  verificationReport: VerificationReport;
}> {
  const diffRecords: DiffChangeRecord[] = [];
  let diffSeq = 0;
  let needsPackageGc = false;

  const skippedNodeIds: string[] = [];
  const skippedPicIds: string[] = [];
  const skippedTableIds: string[] = [];
  const skippedChartIds: string[] = [];

  const isReplaceEntireDeck = Boolean(
    plan.replace_entire_deck ||
    options.cloneStyleMode ||
    options.operationMode === 'clone-style-new-topic'
  );
  if (isReplaceEntireDeck) {
    needsPackageGc = true;
  }

  // 1. Apply Text & Table Cell Mutations (Skipped if replacing the entire deck for a new topic)
  if (!isReplaceEntireDeck && plan.text_mutations && plan.text_mutations.length > 0) {
    options.onProgress?.('Applying surgical text & table cell mutations...');
    for (const mut of plan.text_mutations) {
      const pTarget = session.pMap.get(mut.node_id);
      const cellTarget = session.cellMap.get(mut.node_id);
      if (!pTarget && !cellTarget) {
        skippedNodeIds.push(mut.node_id);
        continue;
      }

      if (mut.action === 'delete_paragraph' && pTarget) {
        const pEl = pTarget.element;
        const parentTxBody = pEl.parentNode as Element | null;
        if (parentTxBody) {
          const siblingPs = getDirectChildrenByLocalName(parentTxBody, 'p');
          if (siblingPs.length > 1) {
            parentTxBody.removeChild(pEl);
          } else {
            const runs = getDirectChildrenByLocalName(pEl, 'r');
            for (const r of runs) {
              pEl.removeChild(r);
            }
          }
          diffRecords.push({
            id: `diff_${++diffSeq}`,
            type: 'delete_paragraph',
            slide_number: pTarget.slideNumber,
            target_id: mut.node_id,
            before_value: pTarget.currentText,
            after_value: '(Deleted)',
            summary: `Deleted paragraph ${mut.node_id} on Slide ${pTarget.slideNumber}`,
          });
        }
      } else if (mut.action === 'replace_text' && pTarget && mut.new_text !== undefined) {
        const slideEntry = session.slideDomMap.get(pTarget.slideNumber);
        if (slideEntry) {
          updateParagraphElementText(
            slideEntry.slideDoc,
            pTarget.element,
            mut.new_text,
            mut.bold,
            slideEntry.relsDoc
          );
          diffRecords.push({
            id: `diff_${++diffSeq}`,
            type: 'replace_text',
            slide_number: pTarget.slideNumber,
            target_id: mut.node_id,
            before_value: pTarget.currentText,
            after_value: mut.new_text,
            summary: `Updated paragraph ${mut.node_id} on Slide ${pTarget.slideNumber}`,
          });
        }
      } else if (
        (mut.action === 'set_table_cell' || mut.action === 'replace_text') &&
        cellTarget &&
        mut.new_text !== undefined
      ) {
        const slideEntry = session.slideDomMap.get(cellTarget.slideNumber);
        if (slideEntry) {
          const tcEl = cellTarget.element;
          const txBody = getFirstDirectChildByLocalName(tcEl, 'txBody');
          if (txBody) {
            const pEls = getDirectChildrenByLocalName(txBody, 'p');
            if (pEls.length > 0) {
              updateParagraphElementText(
                slideEntry.slideDoc,
                pEls[0],
                mut.new_text,
                mut.bold,
                slideEntry.relsDoc
              );
              for (let i = 1; i < pEls.length; i++) {
                txBody.removeChild(pEls[i]);
              }
            }
          }
          diffRecords.push({
            id: `diff_${++diffSeq}`,
            type: 'set_table_cell',
            slide_number: cellTarget.slideNumber,
            target_id: mut.node_id,
            before_value: cellTarget.currentText,
            after_value: mut.new_text,
            summary: `Updated table cell ${mut.node_id} on Slide ${cellTarget.slideNumber}`,
          });
        }
      }
    }
  }

  // 2. Apply Paragraph Insertions (Skipped if replacing the entire deck for a new topic)
  if (!isReplaceEntireDeck && plan.paragraph_insertions && plan.paragraph_insertions.length > 0) {
    options.onProgress?.('Inserting cloned paragraphs with inherited bullet & font styling...');
    const lastInsertedAfterMap = new Map<string, Element>();
    for (const ins of plan.paragraph_insertions) {
      const refTarget = session.pMap.get(ins.after_node_id);
      if (!refTarget) {
        skippedNodeIds.push(ins.after_node_id);
        continue;
      }
      const slideEntry = session.slideDomMap.get(refTarget.slideNumber);
      if (!slideEntry) continue;

      const anchorP = lastInsertedAfterMap.get(ins.after_node_id) || refTarget.element;
      const parentTxBody = anchorP.parentNode;
      if (!parentTxBody) continue;

      const clonedP = refTarget.element.cloneNode(true) as Element;
      updateParagraphElementText(
        slideEntry.slideDoc,
        clonedP,
        ins.text,
        ins.bold,
        slideEntry.relsDoc
      );

      if (anchorP.nextSibling) {
        parentTxBody.insertBefore(clonedP, anchorP.nextSibling);
      } else {
        parentTxBody.appendChild(clonedP);
      }
      lastInsertedAfterMap.set(ins.after_node_id, clonedP);

      diffRecords.push({
        id: `diff_${++diffSeq}`,
        type: 'insert_paragraph',
        slide_number: refTarget.slideNumber,
        target_id: ins.after_node_id,
        before_value: `(After: "${refTarget.currentText}")`,
        after_value: ins.text,
        summary: `Inserted paragraph after ${ins.after_node_id} on Slide ${refTarget.slideNumber}`,
      });
    }
  }

  // 3. Apply Image Deletions (Skipped if replacing the entire deck)
  if (!isReplaceEntireDeck && plan.image_deletions && plan.image_deletions.length > 0) {
    options.onProgress?.('Removing targeted <p:pic> nodes from slide DOM...');
    for (const del of plan.image_deletions) {
      const picTarget = session.picMap.get(del.pic_id);
      if (!picTarget) {
        skippedPicIds.push(del.pic_id);
        continue;
      }
      const picEl = picTarget.element;
      if (picEl.parentNode) {
        picEl.parentNode.removeChild(picEl);
        needsPackageGc = true;
        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'delete_image',
          slide_number: picTarget.slideNumber,
          target_id: del.pic_id,
          before_image_url: picTarget.dataUrl,
          summary: `Deleted image ${del.pic_id} on Slide ${picTarget.slideNumber}${
            del.reason ? ` (${del.reason})` : ''
          }`,
        });
      }
    }
  }

  // 4. Apply Image Replacements, Insertions, AI Generation & Adjustments (Skipped if replacing the entire deck)
  if (!isReplaceEntireDeck && plan.image_replacements && plan.image_replacements.length > 0) {
    const slideWidthEmu = session.ast.slide_width_emu || 9144000;
    const slideHeightEmu = session.ast.slide_height_emu || 5143500;

    for (const rep of plan.image_replacements) {
      if (
        rep.source !== 'uploaded' &&
        rep.source !== 'existing' &&
        rep.source !== 'generate' &&
        rep.source !== 'web_search'
      ) {
        continue;
      }

      let picTarget = session.picMap.get(rep.pic_id);
      const parsedSlideNum =
        rep.slide_number ||
        parseInt(rep.pic_id?.match(/s(?:lide)?_?(\d+)/i)?.[1] || '0', 10) ||
        1;

      const isPdfBackgroundPic = (cand: { element: Element }) => {
        const nvPicPr = getFirstDirectChildByLocalName(cand.element, 'nvPicPr');
        const cNvPr = nvPicPr ? getFirstDirectChildByLocalName(nvPicPr, 'cNvPr') : null;
        const descr = (cNvPr && getAttr(cNvPr, 'descr')) || '';
        return descr.startsWith('PDF Page ');
      };

      if (picTarget && isPdfBackgroundPic(picTarget)) {
        picTarget = undefined;
      }

      const idx = rep.uploaded_image_index ?? 0;
      const chosenUploaded =
        options.uploadedImages && options.uploadedImages.length > 0
          ? options.uploadedImages[idx] || options.uploadedImages[0]
          : undefined;

      if (!picTarget && (rep.source === 'existing' || (!chosenUploaded && rep.source === 'uploaded'))) {
        const slideCandidates: Array<NonNullable<ReturnType<typeof session.picMap.get>>> = [];
        for (const [, candidate] of session.picMap.entries()) {
          if (candidate.slideNumber === parsedSlideNum && !isPdfBackgroundPic(candidate)) {
            slideCandidates.push(candidate);
          }
        }
        if (slideCandidates.length > 0) {
          const requestedPicOrdinal =
            parseInt(rep.pic_id?.match(/pic_?(\d+)$/i)?.[1] || '0', 10) || 1;
          picTarget =
            slideCandidates[requestedPicOrdinal - 1] ||
            slideCandidates[slideCandidates.length - 1];
        } else if (rep.source === 'existing' && rep.pic_id) {
          skippedPicIds.push(rep.pic_id);
        }
      }

      const targetSlideNumber = picTarget ? picTarget.slideNumber : parsedSlideNum;
      const slideEntry = session.slideDomMap.get(targetSlideNumber);
      if (!slideEntry) continue;

      // Case A: Adjusting/moving/resizing an existing image already on the slide (or when source='uploaded' is requested on a follow-up turn where the image is already on the slide)
      if (
        (rep.source === 'existing' || (!chosenUploaded && picTarget)) &&
        picTarget
      ) {
        options.onProgress?.(
          `Adjusting image position & size on Slide ${targetSlideNumber}...`
        );

        const placedRect = resolveNonOverlappingImagePlacement(
          slideEntry.slideDoc,
          slideWidthEmu,
          slideHeightEmu,
          {
            positionPreset: rep.position_preset,
            xRatio: rep.x_ratio,
            yRatio: rep.y_ratio,
            wRatio: rep.w_ratio,
            hRatio: rep.h_ratio,
            scaleFactor: rep.scale_factor,
            avoidTextOverlap: rep.avoid_text_overlap !== false,
            existingRect: {
              x: picTarget.x,
              y: picTarget.y,
              cx: picTarget.cx,
              cy: picTarget.cy,
            },
            imageAspectRatio: picTarget.aspectRatio,
            excludeElement: picTarget.element,
          }
        );

        updateElementGeometryEmu(
          slideEntry.slideDoc,
          picTarget.element,
          placedRect.x,
          placedRect.y,
          placedRect.cx,
          placedRect.cy
        );

        picTarget.x = placedRect.x;
        picTarget.y = placedRect.y;
        picTarget.cx = placedRect.cx;
        picTarget.cy = placedRect.cy;

        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'replace_image',
          slide_number: targetSlideNumber,
          target_id: rep.pic_id || `s${targetSlideNumber}_pic1`,
          before_image_url: picTarget.dataUrl || '',
          after_image_url: picTarget.dataUrl || '',
          summary: `Adjusted image position/size on Slide ${targetSlideNumber}${
            rep.position_preset ? ` (${rep.position_preset})` : ''
          }`,
        });
        continue;
      }

      // Case B: Inserting/replacing with user-uploaded image OR AI-generated / web-searched image
      let sourceImageDataUrl = '';
      let sourceLabel = '';
      let diffType: DiffChangeRecord['type'] = 'replace_image';

      if (rep.source === 'generate' || rep.source === 'web_search') {
        const promptOrQuery = (rep.image_prompt || rep.web_query || '').trim();
        if (options.resolveAiOrWebImage && promptOrQuery) {
          options.onProgress?.(
            `${rep.source === 'web_search' ? 'Searching & generating' : 'Generating'} image for Slide ${targetSlideNumber}: "${promptOrQuery}"...`
          );
          const resolvedUrl = await options.resolveAiOrWebImage({
            kind: rep.source,
            prompt: promptOrQuery,
          });
          if (resolvedUrl) {
            sourceImageDataUrl = resolvedUrl;
            sourceLabel =
              rep.source === 'web_search'
                ? `Web Image Search (${promptOrQuery})`
                : `AI Generated (${promptOrQuery})`;
            diffType = 'ai_generate_image';
          }
        }
      } else if (chosenUploaded && chosenUploaded.dataUrl) {
        sourceImageDataUrl = chosenUploaded.dataUrl;
        sourceLabel = `Uploaded Image #${idx + 1} (${chosenUploaded.name})`;
        options.onProgress?.(
          `Placing uploaded image "${chosenUploaded.name}" on Slide ${targetSlideNumber}...`
        );
      }

      if (!sourceImageDataUrl) continue;
      needsPackageGc = true;

      const initialCx = picTarget ? picTarget.cx : 2400000;
      const initialCy = picTarget ? picTarget.cy : 1800000;

      const {
        uint8Array,
        dataUrl: fittedDataUrl,
        naturalAspectRatio,
      } = await fitImageToAspectRatioCanvas(sourceImageDataUrl, initialCx, initialCy);

      const placedRect = resolveNonOverlappingImagePlacement(
        slideEntry.slideDoc,
        slideWidthEmu,
        slideHeightEmu,
        {
          positionPreset: rep.position_preset,
          xRatio: rep.x_ratio,
          yRatio: rep.y_ratio,
          wRatio: rep.w_ratio,
          hRatio: rep.h_ratio,
          scaleFactor: rep.scale_factor,
          avoidTextOverlap: rep.avoid_text_overlap !== false,
          existingRect: picTarget
            ? {
                x: picTarget.x,
                y: picTarget.y,
                cx: picTarget.cx,
                cy: picTarget.cy,
              }
            : null,
          imageAspectRatio: naturalAspectRatio,
          excludeElement: picTarget?.element || null,
        }
      );

      const uniqueSuffix = `s${targetSlideNumber}_${Date.now().toString(36)}_${Math.random()
        .toString(36)
        .slice(2, 5)}`;
      const mediaFileName = `custom_replace_${uniqueSuffix}.png`;
      const zipMediaPath = `ppt/media/${mediaFileName}`;

      session.zip.file(zipMediaPath, uint8Array);
      ensurePngContentTypeRegistered(session.contentTypesDoc);

      const customRelId = `rIdCustom_${uniqueSuffix}`;
      const relsRoot =
        getElementsByLocalName(slideEntry.relsDoc, 'Relationships')[0] ||
        slideEntry.relsDoc.documentElement;
      if (relsRoot) {
        const newRelEl = slideEntry.relsDoc.createElementNS(PKG_REL_NS, 'Relationship');
        newRelEl.setAttribute('Id', customRelId);
        newRelEl.setAttribute(
          'Type',
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
        );
        newRelEl.setAttribute('Target', `../media/${mediaFileName}`);
        relsRoot.appendChild(newRelEl);
      }

      const previousDataUrl = picTarget?.dataUrl || '';
      if (picTarget) {
        updateOrAttachBlipOnElement(slideEntry.slideDoc, picTarget.element, customRelId);
        updateElementGeometryEmu(
          slideEntry.slideDoc,
          picTarget.element,
          placedRect.x,
          placedRect.y,
          placedRect.cx,
          placedRect.cy
        );
        picTarget.x = placedRect.x;
        picTarget.y = placedRect.y;
        picTarget.cx = placedRect.cx;
        picTarget.cy = placedRect.cy;
        picTarget.aspectRatio = naturalAspectRatio;
        picTarget.dataUrl = fittedDataUrl;
      } else {
        insertNewPicIntoSlideDom(
          slideEntry.slideDoc,
          customRelId,
          chosenUploaded?.name || sourceLabel || `Slide ${targetSlideNumber} Image`,
          placedRect.cx,
          placedRect.cy,
          placedRect.x,
          placedRect.y
        );
      }

      diffRecords.push({
        id: `diff_${++diffSeq}`,
        type: diffType,
        slide_number: targetSlideNumber,
        target_id: rep.pic_id || `s${targetSlideNumber}_pic1`,
        before_image_url: previousDataUrl,
        after_image_url: fittedDataUrl,
        summary: `${picTarget ? 'Updated' : 'Inserted'} image on Slide ${targetSlideNumber}${
          rep.position_preset ? ` at ${rep.position_preset}` : ''
        } via ${sourceLabel}`,
      });
    }
  }

  // 4B. Apply Speaker Notes Mutations (P2)
  if (!isReplaceEntireDeck && plan.speaker_note_mutations && plan.speaker_note_mutations.length > 0) {
    options.onProgress?.('Updating presenter speaker notes...');
    for (const nm of plan.speaker_note_mutations) {
      const slideEntry = session.slideDomMap.get(nm.slide_number);
      if (!slideEntry) continue;
      upsertSpeakerNotesOnSlide(session, slideEntry, nm.notes_text || '');
      diffRecords.push({
        id: `diff_${++diffSeq}`,
        type: 'speaker_notes',
        slide_number: nm.slide_number,
        target_id: `s${nm.slide_number}_notes`,
        before_value: '(Previous speaker notes)',
        after_value: (nm.notes_text || '').slice(0, 140),
        summary: `Updated speaker notes on Slide ${nm.slide_number}`,
      });
    }
  }

  // 4C. Apply Structural Table Mutations (add/delete row/col or create table) (P2)
  if (!isReplaceEntireDeck && plan.table_structural_mutations && plan.table_structural_mutations.length > 0) {
    options.onProgress?.('Applying structural table mutations (<a:tblGrid>, rows, columns)...');
    const slideW = session.ast.slide_width_emu || 9144000;
    const slideH = session.ast.slide_height_emu || 5143500;

    for (const tm of plan.table_structural_mutations) {
      const slideEntry = session.slideDomMap.get(tm.slide_number);
      if (!slideEntry) continue;
      const slideDoc = slideEntry.slideDoc;

      if (tm.action === 'create_table' && Array.isArray(tm.rows) && tm.rows.length > 0) {
        const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
        if (!spTree) continue;
        const rows = tm.rows;
        const colCount = Math.max(1, ...rows.map((r) => r.length));
        const tblW = Math.round(slideW * 0.86);
        const colW = Math.round(tblW / colCount);
        const rowH = 380000;
        const tblH = Math.min(Math.round(slideH * 0.65), rows.length * rowH);
        const tblX = Math.round(slideW * 0.07);
        const tblY = Math.round(slideH * 0.24);
        const gfId = allocateUniqueCnvPrId(slideDoc, 700);
        const gridColsXml = Array.from({ length: colCount }, () => `<a:gridCol w="${colW}"/>`).join('');
        const trsXml = rows
          .map((rowVals, rIdx) => {
            const fillHex = rIdx === 0 ? '1E3A8A' : rIdx % 2 === 1 ? 'FFFFFF' : 'F1F5F9';
            const txtHex = rIdx === 0 ? 'FFFFFF' : '0F172A';
            const tcsXml = Array.from({ length: colCount }, (_, cIdx) => {
              const rawCell = (rowVals[cIdx] ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
              return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1300"${
                rIdx === 0 ? ' b="1"' : ''
              }><a:solidFill><a:srgbClr val="${txtHex}"/></a:solidFill></a:rPr><a:t>${rawCell}</a:t></a:r></a:p></a:txBody><a:tcPr marL="91440" marR="91440" marT="45720" marB="45720"><a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill></a:tcPr></a:tc>`;
            }).join('');
            return `<a:tr h="${Math.round(tblH / rows.length)}">${tcsXml}</a:tr>`;
          })
          .join('');
        const gfXml = `<p:graphicFrame xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}"><p:nvGraphicFramePr><p:cNvPr id="${gfId}" name="Created Table ${gfId}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${tblX}" y="${tblY}"/><a:ext cx="${tblW}" cy="${tblH}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${gridColsXml}</a:tblGrid>${trsXml}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
        const imp = slideDoc.importNode(parseXml(gfXml).documentElement, true);
        spTree.appendChild(imp);
        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'table_structure',
          slide_number: tm.slide_number,
          target_id: `Slide ${tm.slide_number} New Table`,
          before_value: '(None)',
          after_value: `Created ${rows.length}x${colCount} table`,
          summary: `Created ${rows.length}x${colCount} table on Slide ${tm.slide_number}`,
        });
        continue;
      }

      // Locate target <a:tbl> by table_id ordinal or fallback to first table on slide
      const slideTables = getElementsByLocalName(slideDoc, 'tbl');
      const ordMatch = tm.table_id?.match(/_tbl(\d+)$/);
      const tblIdx = ordMatch ? parseInt(ordMatch[1], 10) - 1 : 0;
      const tblEl = slideTables[tblIdx];
      if (!tblEl) {
        if (tm.table_id) skippedTableIds.push(tm.table_id);
        continue;
      }
      const tblGrid = getFirstDirectChildByLocalName(tblEl, 'tblGrid');
      const trEls = getDirectChildrenByLocalName(tblEl, 'tr');

      if (tm.action === 'add_row' && trEls.length > 0) {
        const refRow = trEls[trEls.length - 1];
        const clonedRow = refRow.cloneNode(true) as Element;
        const rowCells = getDirectChildrenByLocalName(clonedRow, 'tc');
        for (let c = 0; c < rowCells.length; c++) {
          const val = tm.row_values?.[c] ?? `Row ${trEls.length} Col ${c + 1}`;
          const txBody = getFirstDirectChildByLocalName(rowCells[c], 'txBody');
          const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
          if (pEls[0]) {
            updateParagraphElementText(slideDoc, pEls[0], val, false, slideEntry.relsDoc);
            for (let k = 1; k < pEls.length; k++) txBody!.removeChild(pEls[k]);
          }
        }
        tblEl.appendChild(clonedRow);
        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'table_structure',
          slide_number: tm.slide_number,
          target_id: tm.table_id || `s${tm.slide_number}_tbl1`,
          before_value: `${trEls.length} rows`,
          after_value: `${trEls.length + 1} rows`,
          summary: `Added row to table on Slide ${tm.slide_number}`,
        });
      } else if (tm.action === 'delete_row' && trEls.length > 1) {
        const delIdx =
          tm.row_index !== undefined && tm.row_index >= 0 && tm.row_index < trEls.length
            ? tm.row_index
            : trEls.length - 1;
        tblEl.removeChild(trEls[delIdx]);
        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'table_structure',
          slide_number: tm.slide_number,
          target_id: tm.table_id || `s${tm.slide_number}_tbl1`,
          before_value: `${trEls.length} rows`,
          after_value: `${trEls.length - 1} rows (removed row ${delIdx})`,
          summary: `Deleted row ${delIdx} from table on Slide ${tm.slide_number}`,
        });
      } else if (tm.action === 'add_col' && tblGrid && trEls.length > 0) {
        const gridCols = getDirectChildrenByLocalName(tblGrid, 'gridCol');
        const totalW = gridCols.reduce((s, g) => s + (parseInt(getAttr(g, 'w') || '1200000', 10) || 1200000), 0);
        const newColCount = gridCols.length + 1;
        const evenW = Math.round(totalW / newColCount);
        for (const gc of gridCols) gc.setAttribute('w', String(evenW));
        const newGc = slideDoc.createElementNS(DRAWINGML_NS, 'a:gridCol');
        newGc.setAttribute('w', String(evenW));
        tblGrid.appendChild(newGc);

        for (let r = 0; r < trEls.length; r++) {
          const tcs = getDirectChildrenByLocalName(trEls[r], 'tc');
          if (tcs.length === 0) continue;
          const clonedTc = tcs[tcs.length - 1].cloneNode(true) as Element;
          const val =
            r === 0
              ? tm.col_header || `Column ${newColCount}`
              : tm.col_values?.[r - 1] ?? '-';
          const txBody = getFirstDirectChildByLocalName(clonedTc, 'txBody');
          const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
          if (pEls[0]) {
            updateParagraphElementText(slideDoc, pEls[0], val, r === 0, slideEntry.relsDoc);
            for (let k = 1; k < pEls.length; k++) txBody!.removeChild(pEls[k]);
          }
          trEls[r].appendChild(clonedTc);
        }
        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'table_structure',
          slide_number: tm.slide_number,
          target_id: tm.table_id || `s${tm.slide_number}_tbl1`,
          before_value: `${gridCols.length} cols`,
          after_value: `${newColCount} cols`,
          summary: `Added column to table on Slide ${tm.slide_number}`,
        });
      } else if (tm.action === 'delete_col' && tblGrid && trEls.length > 0) {
        const gridCols = getDirectChildrenByLocalName(tblGrid, 'gridCol');
        if (gridCols.length > 1) {
          const delColIdx =
            tm.col_index !== undefined && tm.col_index >= 0 && tm.col_index < gridCols.length
              ? tm.col_index
              : gridCols.length - 1;
          tblGrid.removeChild(gridCols[delColIdx]);
          for (const tr of trEls) {
            const tcs = getDirectChildrenByLocalName(tr, 'tc');
            if (tcs[delColIdx]) tr.removeChild(tcs[delColIdx]);
          }
          diffRecords.push({
            id: `diff_${++diffSeq}`,
            type: 'table_structure',
            slide_number: tm.slide_number,
            target_id: tm.table_id || `s${tm.slide_number}_tbl1`,
            before_value: `${gridCols.length} cols`,
            after_value: `${gridCols.length - 1} cols (removed col ${delColIdx})`,
            summary: `Deleted column ${delColIdx} from table on Slide ${tm.slide_number}`,
          });
        }
      }
    }
  }

  // 4D. Apply Native DrawingML Chart Mutations (P2)
  if (!isReplaceEntireDeck && plan.chart_mutations && plan.chart_mutations.length > 0) {
    options.onProgress?.('Updating native DrawingML chart series & values...');
    for (const cm of plan.chart_mutations) {
      const chartEntry = session.chartMap.get(cm.chart_id);
      if (!chartEntry) {
        skippedChartIds.push(cm.chart_id);
        continue;
      }
      const cDoc = chartEntry.chartDoc;
      if (cm.chart_title !== undefined) {
        const titleEl = getElementsByLocalName(cDoc, 'title')[0];
        if (titleEl) {
          const tNodes = getElementsByLocalName(titleEl, 't');
          if (tNodes[0]) {
            tNodes[0].textContent = cm.chart_title;
            for (let k = 1; k < tNodes.length; k++) tNodes[k].textContent = '';
          }
        }
      }
      const serEls = getElementsByLocalName(cDoc, 'ser');
      for (const sm of cm.series || []) {
        const serEl = serEls[sm.series_index];
        if (!serEl) continue;
        if (sm.name !== undefined) {
          const txEl = getFirstDirectChildByLocalName(serEl, 'tx');
          const vEl = txEl ? getElementsByLocalName(txEl, 'v')[0] : null;
          if (vEl) vEl.textContent = sm.name;
        }
        if (Array.isArray(sm.categories)) {
          const catEl = getFirstDirectChildByLocalName(serEl, 'cat');
          const strCache = catEl
            ? getElementsByLocalName(catEl, 'strCache')[0] ||
              getElementsByLocalName(catEl, 'numCache')[0]
            : null;
          if (strCache) {
            const ptCount = getFirstDirectChildByLocalName(strCache, 'ptCount');
            if (ptCount) ptCount.setAttribute('val', String(sm.categories.length));
            const oldPts = getDirectChildrenByLocalName(strCache, 'pt');
            for (const op of oldPts) strCache.removeChild(op);
            sm.categories.forEach((catLabel, idx) => {
              const pt = cDoc.createElementNS(CHART_NS, 'c:pt');
              pt.setAttribute('idx', String(idx));
              const v = cDoc.createElementNS(CHART_NS, 'c:v');
              v.textContent = catLabel;
              pt.appendChild(v);
              strCache.appendChild(pt);
            });
          }
        }
        if (Array.isArray(sm.values)) {
          const valEl = getFirstDirectChildByLocalName(serEl, 'val');
          const numCache = valEl ? getElementsByLocalName(valEl, 'numCache')[0] : null;
          if (numCache) {
            const ptCount = getFirstDirectChildByLocalName(numCache, 'ptCount');
            if (ptCount) ptCount.setAttribute('val', String(sm.values.length));
            const oldPts = getDirectChildrenByLocalName(numCache, 'pt');
            for (const op of oldPts) numCache.removeChild(op);
            sm.values.forEach((numVal, idx) => {
              const pt = cDoc.createElementNS(CHART_NS, 'c:pt');
              pt.setAttribute('idx', String(idx));
              const v = cDoc.createElementNS(CHART_NS, 'c:v');
              v.textContent = String(numVal);
              pt.appendChild(v);
              numCache.appendChild(pt);
            });
          }
        }
      }
      session.zip.file(chartEntry.chartXmlPath, serializeXml(cDoc));
      diffRecords.push({
        id: `diff_${++diffSeq}`,
        type: 'update_chart',
        slide_number: chartEntry.slideNumber,
        target_id: cm.chart_id,
        before_value: 'Chart series values',
        after_value: `${cm.series?.length || 0} series updated`,
        summary: `Updated chart ${cm.chart_id} on Slide ${chartEntry.slideNumber}`,
      });
    }
  }

  const isBeautifyActive = Boolean(
    plan.beautify_presentation ||
      options.beautifyMode ||
      options.operationMode === 'beautify-deck'
  );
  const activeBeautifyTheme: BeautifyThemeId =
    plan.beautify_theme || options.beautifyTheme || 'auto-harmonize';

  // If Beautify Mode is active, run visual typography, card container, background, spacing, color & non-overlap polish across all slides
  if (isBeautifyActive) {
    options.onProgress?.(
      `Beautifying cards, accent bars, typography, tables & alignment across ${session.slideDomMap.size} slides...`
    );
    const slideW = session.ast.slide_width_emu || 9144000;
    const slideH = session.ast.slide_height_emu || 5143500;
    const themeLabel =
      BEAUTIFY_THEMES.find((t) => t.id === activeBeautifyTheme)?.label || 'Auto-Harmonize Deck';

    // Pre-parse slideLayouts so placeholder shapes without <a:xfrm> on the slide receive exact layout coordinates for card frames
    const beautifyLayouts = new Map<string, Document>();
    const layoutFiles = Object.keys(session.zip.files).filter((p) =>
      /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(p)
    );
    for (const lPath of layoutFiles) {
      const lFile = session.zip.file(lPath);
      if (!lFile) continue;
      try {
        beautifyLayouts.set(lPath, parseXml(await lFile.async('string')));
      } catch {
        // Ignore malformed layout XML
      }
    }

    const resolveBeautifyPhRect = (
      slideXmlPath: string,
      relsDoc: Document,
      phType: string | null,
      phIdx: string | null
    ): EmuRect | null => {
      const relEls = getElementsByLocalName(relsDoc, 'Relationship');
      let layoutPath = '';
      for (const rEl of relEls) {
        const t = getAttr(rEl, 'Type') || '';
        const target = getAttr(rEl, 'Target') || '';
        if (t.includes('slideLayout') && target) {
          layoutPath = resolveZipPath(slideXmlPath, target);
          break;
        }
      }
      const layoutDoc = layoutPath ? beautifyLayouts.get(layoutPath) : null;
      if (layoutDoc) {
        const layoutSps = getElementsByLocalName(layoutDoc, 'sp');
        for (const lSp of layoutSps) {
          const nvSpPr = getFirstDirectChildByLocalName(lSp, 'nvSpPr');
          const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
          const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
          if (!ph) continue;
          const lType = getAttr(ph, 'type');
          const lIdx = getAttr(ph, 'idx');
          const matchByIdx = phIdx && lIdx && phIdx === lIdx;
          const matchByType = phType && lType && phType === lType;
          const matchBodyDefault =
            (phType === 'body' || (!phType && phIdx)) && (!lType || lType === 'body') && phIdx === lIdx;
          if (matchByIdx || matchByType || matchBodyDefault) {
            const spPr = getFirstDirectChildByLocalName(lSp, 'spPr');
            const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
            const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
            const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
            const lx = off ? parseInt(getAttr(off, 'x') || '0', 10) : 0;
            const ly = off ? parseInt(getAttr(off, 'y') || '0', 10) : 0;
            const lcx = ext ? parseInt(getAttr(ext, 'cx') || '0', 10) : 0;
            const lcy = ext ? parseInt(getAttr(ext, 'cy') || '0', 10) : 0;
            if (lcx > 0 && lcy > 0) {
              return { x: lx, y: ly, cx: lcx, cy: lcy };
            }
          }
        }
      }
      return null;
    };

    for (const [slideNum, entry] of session.slideDomMap.entries()) {
      const count = beautifySlideDom(
        entry.slideDoc,
        slideW,
        slideH,
        activeBeautifyTheme,
        (phType, phIdx) => resolveBeautifyPhRect(entry.xmlPath, entry.relsDoc, phType, phIdx)
      );
      if (count > 0) {
        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'beautify_slide',
          slide_number: slideNum,
          target_id: `Slide ${slideNum}`,
          before_value: 'Original slide formatting',
          after_value: `Beautified (${themeLabel})`,
          summary: `Upgraded gradient canvas, card containers, accent header bar, lead-ins & tables on Slide ${slideNum} (${themeLabel})`,
        });
      }
    }
  }

  // Flush modified slide XMLs and slide .rels back into JSZip before slide-level operations
  for (const [, entry] of session.slideDomMap.entries()) {
    deduplicateSlideCnvPrIds(entry.slideDoc);
    session.zip.file(entry.xmlPath, serializeXml(entry.slideDoc));
    session.zip.file(entry.relsPath, serializeXml(entry.relsDoc));
  }

  // 5. Apply Slide Operations (delete, duplicate, move) — skipped during Beautify Mode and New Topic Mode
  if (!isBeautifyActive && !isReplaceEntireDeck && plan.slide_operations && plan.slide_operations.length > 0) {
    options.onProgress?.('Executing slide order & duplication operations on presentation.xml...');
    const sldIdLst = getElementsByLocalName(session.presentationDoc, 'sldIdLst')[0];
    if (sldIdLst) {
      for (const op of plan.slide_operations) {
        const currentSldIds = getDirectChildrenByLocalName(sldIdLst, 'sldId');
        const targetIdx = op.slide_number - 1;
        if (targetIdx < 0 || targetIdx >= currentSldIds.length) continue;

        if (op.action === 'delete') {
          if (currentSldIds.length <= 1) continue;
          const targetEl = currentSldIds[targetIdx];
          sldIdLst.removeChild(targetEl);
          needsPackageGc = true;
          diffRecords.push({
            id: `diff_${++diffSeq}`,
            type: 'slide_operation',
            slide_number: op.slide_number,
            target_id: `Slide ${op.slide_number}`,
            before_value: `Slide ${op.slide_number} present`,
            after_value: 'Removed from <p:sldIdLst>',
            summary: `Deleted Slide ${op.slide_number}`,
          });
        } else if (op.action === 'move' && op.target_position !== undefined) {
          const destIdx = Math.max(
            0,
            Math.min(currentSldIds.length - 1, op.target_position - 1)
          );
          if (destIdx !== targetIdx) {
            const targetEl = currentSldIds[targetIdx];
            sldIdLst.removeChild(targetEl);
            const updatedSldIds = getDirectChildrenByLocalName(sldIdLst, 'sldId');
            if (destIdx >= updatedSldIds.length) {
              sldIdLst.appendChild(targetEl);
            } else {
              sldIdLst.insertBefore(targetEl, updatedSldIds[destIdx]);
            }
            diffRecords.push({
              id: `diff_${++diffSeq}`,
              type: 'slide_operation',
              slide_number: op.slide_number,
              target_id: `Slide ${op.slide_number}`,
              before_value: `Position ${op.slide_number}`,
              after_value: `Moved to Position ${destIdx + 1}`,
              summary: `Moved Slide ${op.slide_number} to position ${destIdx + 1}`,
            });
          }
        } else if (op.action === 'duplicate') {
          const sourceEntry = session.slideDomMap.get(op.slide_number);
          if (!sourceEntry) continue;

          let newSlideFileNum = 100;
          while (session.zip.file(`ppt/slides/slide${newSlideFileNum}.xml`)) {
            newSlideFileNum++;
          }
          const newSlideXmlPath = `ppt/slides/slide${newSlideFileNum}.xml`;
          const newSlideRelsPath = `ppt/slides/_rels/slide${newSlideFileNum}.xml.rels`;

          session.zip.file(newSlideXmlPath, serializeXml(sourceEntry.slideDoc));

          const clonedRelsDoc = parseXml(serializeXml(sourceEntry.relsDoc));
          const relNodes = getElementsByLocalName(clonedRelsDoc, 'Relationship');
          for (const rNode of relNodes) {
            const typeAttr = getAttr(rNode, 'Type') || '';
            if (typeAttr.includes('notesSlide')) {
              rNode.parentNode?.removeChild(rNode);
            }
          }
          session.zip.file(newSlideRelsPath, serializeXml(clonedRelsDoc));

          if (session.contentTypesDoc) {
            const typesRoot =
              getElementsByLocalName(session.contentTypesDoc, 'Types')[0] ||
              session.contentTypesDoc.documentElement;
            if (typesRoot) {
              const overrideEl = session.contentTypesDoc.createElementNS(
                CONTENT_TYPES_NS,
                'Override'
              );
              overrideEl.setAttribute('PartName', `/${newSlideXmlPath}`);
              overrideEl.setAttribute(
                'ContentType',
                'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
              );
              typesRoot.appendChild(overrideEl);
            }
          }

          const newPresRelId = `rIdDupSlide_${newSlideFileNum}`;
          const presRelsRoot =
            getElementsByLocalName(session.presentationRelsDoc, 'Relationships')[0] ||
            session.presentationRelsDoc.documentElement;
          if (presRelsRoot) {
            const relEl = session.presentationRelsDoc.createElementNS(
              PKG_REL_NS,
              'Relationship'
            );
            relEl.setAttribute('Id', newPresRelId);
            relEl.setAttribute(
              'Type',
              'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
            );
            relEl.setAttribute('Target', `slides/slide${newSlideFileNum}.xml`);
            presRelsRoot.appendChild(relEl);
          }

          let maxSldId = 256;
          for (const el of currentSldIds) {
            const idNum = parseInt(getAttr(el, 'id') || '256', 10);
            if (idNum >= maxSldId) maxSldId = idNum + 1;
          }

          const refSldIdEl = currentSldIds[targetIdx];
          const prefix = refSldIdEl.tagName.includes(':')
            ? refSldIdEl.tagName.split(':')[0] + ':'
            : 'p:';
          const newSldIdEl = session.presentationDoc.createElementNS(
            PRESENTATIONML_NS,
            `${prefix}sldId`
          );
          newSldIdEl.setAttribute('id', String(maxSldId));
          newSldIdEl.setAttribute('r:id', newPresRelId);

          if (refSldIdEl.nextSibling) {
            sldIdLst.insertBefore(newSldIdEl, refSldIdEl.nextSibling);
          } else {
            sldIdLst.appendChild(newSldIdEl);
          }

          diffRecords.push({
            id: `diff_${++diffSeq}`,
            type: 'slide_operation',
            slide_number: op.slide_number,
            target_id: `Slide ${op.slide_number}`,
            before_value: `Slide ${op.slide_number}`,
            after_value: `Duplicated as Slide ${op.slide_number + 1}`,
            summary: `Duplicated Slide ${op.slide_number}`,
          });
        }
      }
    }
  }

  // 6. Apply Slide Additions (Add extra slides OR replace entire deck with new slides in 100% indistinguishable author layout, theme, fonts & multi-card coordinate frames!)
  if (!isBeautifyActive && plan.slide_additions && plan.slide_additions.length > 0) {
    const sldIdLst = getElementsByLocalName(session.presentationDoc, 'sldIdLst')[0];
    const slideWidthEmu = session.ast.slide_width_emu || 9144000;
    const slideHeightEmu = session.ast.slide_height_emu || 5143500;

    // When replacing the entire deck for a new topic, sanitize Slide Layouts and Slide Masters
    // so any non-placeholder running headers/footers or corner topic images from the old topic are cleared,
    // while 100% of master/layout visual boxes, backgrounds, color schemes, and placeholders remain intact!
    if (isReplaceEntireDeck) {
      const zipPaths = Object.keys(session.zip.files);
      for (const zPath of zipPaths) {
        if (
          /^ppt\/(slideLayouts\/slideLayout\d+|slideMasters\/slideMaster\d+)\.xml$/i.test(zPath)
        ) {
          const zFile = session.zip.file(zPath);
          if (!zFile) continue;
          try {
            const xmlStr = await zFile.async('string');
            const dom = parseXml(xmlStr);
            let domChanged = false;

            const spEls = getElementsByLocalName(dom, 'sp');
            for (const sp of spEls) {
              const nvSpPr = getFirstDirectChildByLocalName(sp, 'nvSpPr');
              const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
              const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
              // Keep all layout/master placeholders (<p:ph>); only clear hardcoded non-placeholder text labels
              if (!ph) {
                const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
                if (txBody) {
                  const pEls = getDirectChildrenByLocalName(txBody, 'p');
                  for (const pEl of pEls) {
                    const txt = extractParagraphText(pEl).trim();
                    if (txt.length > 2 && !/^\d{1,3}$/.test(txt)) {
                      updateParagraphElementText(dom, pEl, '');
                      domChanged = true;
                    }
                  }
                }
              }
            }

            if (domChanged) {
              session.zip.file(zPath, serializeXml(dom));
            }
          } catch {
            // Keep original master/layout XML if parsing fails
          }
        }
      }
    }

    // Pre-parse all slideLayouts in the zip so we can resolve inherited <a:xfrm> coordinates
    // for placeholder <p:sp> shapes that omit <a:xfrm> on the slide itself.
    const layoutDocByPath = new Map<string, Document>();
    const allLayoutFiles = Object.keys(session.zip.files).filter((p) =>
      /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(p)
    );
    for (const lPath of allLayoutFiles) {
      const lFile = session.zip.file(lPath);
      if (!lFile) continue;
      try {
        const lXml = await lFile.async('string');
        layoutDocByPath.set(lPath, parseXml(lXml));
      } catch {
        // Ignore malformed layout XML
      }
    }

    const resolveLayoutPlaceholderRect = (
      slideXmlPath: string,
      relsDoc: Document,
      phType: string | null,
      phIdx: string | null
    ): EmuRect | null => {
      const relEls = getElementsByLocalName(relsDoc, 'Relationship');
      let layoutPath = '';
      for (const rEl of relEls) {
        const t = getAttr(rEl, 'Type') || '';
        const target = getAttr(rEl, 'Target') || '';
        if (t.includes('slideLayout') && target) {
          layoutPath = resolveZipPath(slideXmlPath, target);
          break;
        }
      }
      const layoutDoc = layoutPath ? layoutDocByPath.get(layoutPath) : null;
      if (layoutDoc) {
        const layoutSps = getElementsByLocalName(layoutDoc, 'sp');
        for (const lSp of layoutSps) {
          const nvSpPr = getFirstDirectChildByLocalName(lSp, 'nvSpPr');
          const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
          const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
          if (!ph) continue;
          const lType = getAttr(ph, 'type');
          const lIdx = getAttr(ph, 'idx');
          const matchByIdx = phIdx && lIdx && phIdx === lIdx;
          const matchByType = phType && lType && phType === lType;
          const matchBodyDefault =
            (phType === 'body' || (!phType && phIdx)) && (!lType || lType === 'body') && phIdx === lIdx;
          if (matchByIdx || matchByType || matchBodyDefault) {
            const spPr = getFirstDirectChildByLocalName(lSp, 'spPr');
            const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
            const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
            const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
            const lx = off ? parseInt(getAttr(off, 'x') || '0', 10) : 0;
            const ly = off ? parseInt(getAttr(off, 'y') || '0', 10) : 0;
            const lcx = ext ? parseInt(getAttr(ext, 'cx') || '0', 10) : 0;
            const lcy = ext ? parseInt(getAttr(ext, 'cy') || '0', 10) : 0;
            if (lcx > 0 && lcy > 0) {
              return { x: lx, y: ly, cx: lcx, cy: lcy };
            }
          }
        }
      }
      if (phType === 'title' || phType === 'ctrTitle') {
        return {
          x: Math.round(slideWidthEmu * 0.06),
          y: Math.round(slideHeightEmu * 0.05),
          cx: Math.round(slideWidthEmu * 0.88),
          cy: Math.round(slideHeightEmu * 0.14),
        };
      }
      if (phType === 'subTitle') {
        return {
          x: Math.round(slideWidthEmu * 0.06),
          y: Math.round(slideHeightEmu * 0.22),
          cx: Math.round(slideWidthEmu * 0.88),
          cy: Math.round(slideHeightEmu * 0.14),
        };
      }
      if (phType === 'body' || phType === 'obj' || phIdx) {
        return {
          x: Math.round(slideWidthEmu * 0.06),
          y: Math.round(slideHeightEmu * 0.22),
          cx: Math.round(slideWidthEmu * 0.88),
          cy: Math.round(slideHeightEmu * 0.68),
        };
      }
      return null;
    };

    // Score and collect available content template slide numbers across slides 2..N:
    // Tier 1: Multi-card / multi-box slides (>= 2 non-title body text shapes) or Table slides
    // Tier 2: Rich single-box bullet slides (1 body shape with >= 3 left-aligned paragraphs)
    // Strictly exclude photo-caption slides (1 centered or 1-2 line caption box) when Tier 1 or Tier 2 templates exist!
    const allContentSlideNumbers: number[] = [];
    const multiCardOrTableSlideNumbers: number[] = [];
    const richSingleBoxSlideNumbers: number[] = [];
    const fallbackContentSlideNumbers: number[] = [];

    for (let sNum = session.ast.slide_count > 1 ? 2 : 1; sNum <= session.ast.slide_count; sNum++) {
      const domEntry = session.slideDomMap.get(sNum);
      if (!domEntry) continue;
      allContentSlideNumbers.push(sNum);

      const spEls = getElementsByLocalName(domEntry.slideDoc, 'sp');
      interface ScoredBodyShape {
        pCount: number;
        textLen: number;
        isCentered: boolean;
        hasFillOrBorder: boolean;
      }
      const bodyShapesOnSlide: ScoredBodyShape[] = [];
      let titleFound = false;

      for (const sp of spEls) {
        const nvSpPr = getFirstDirectChildByLocalName(sp, 'nvSpPr');
        const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
        const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
        const phType = ph ? getAttr(ph, 'type') : null;
        if (phType === 'sldNum' || phType === 'dt' || phType === 'ftr' || phType === 'hdr') {
          continue;
        }

        const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
        const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
        const nonEmptyPs = pEls.filter((p) => extractParagraphText(p).trim().length > 0);
        if (nonEmptyPs.length === 0) continue;

        const fullTxt = nonEmptyPs.map((p) => extractParagraphText(p).trim()).join(' ');
        // Skip small numeric/letter badges ("01", "02", "1", "A")
        if (fullTxt.length <= 4 && /^(?:#?\d{1,2}[.)]?|[A-Z][.)])$/i.test(fullTxt)) {
          continue;
        }

        const spPr = getFirstDirectChildByLocalName(sp, 'spPr');
        const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
        const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
        const y = off ? parseInt(getAttr(off, 'y') || '0', 10) : 0;

        if (
          !titleFound &&
          (phType === 'title' ||
            phType === 'ctrTitle' ||
            (y > 0 && y < slideHeightEmu * 0.25 && nonEmptyPs.length === 1))
        ) {
          titleFound = true;
          continue;
        }

        const hasFillOrBorder =
          Boolean(spPr && getFirstDirectChildByLocalName(spPr, 'solidFill')) ||
          Boolean(spPr && getFirstDirectChildByLocalName(spPr, 'gradFill')) ||
          Boolean(spPr && getFirstDirectChildByLocalName(spPr, 'ln')) ||
          Boolean(getFirstDirectChildByLocalName(sp, 'style'));

        const firstPPr = getFirstDirectChildByLocalName(nonEmptyPs[0], 'pPr');
        const algn = firstPPr ? getAttr(firstPPr, 'algn') : null;

        bodyShapesOnSlide.push({
          pCount: nonEmptyPs.length,
          textLen: fullTxt.length,
          isCentered: algn === 'ctr',
          hasFillOrBorder,
        });
      }

      const tblCount = getElementsByLocalName(domEntry.slideDoc, 'tbl').length;
      const totalBodyParagraphs = bodyShapesOnSlide.reduce((acc, b) => acc + b.pCount, 0);

      if (bodyShapesOnSlide.length >= 2 || tblCount > 0) {
        multiCardOrTableSlideNumbers.push(sNum);
      } else if (
        bodyShapesOnSlide.length === 1 &&
        totalBodyParagraphs >= 2 &&
        !bodyShapesOnSlide[0].isCentered
      ) {
        richSingleBoxSlideNumbers.push(sNum);
      } else if (bodyShapesOnSlide.length >= 1 && totalBodyParagraphs >= 2) {
        fallbackContentSlideNumbers.push(sNum);
      }
    }

    const preferredRichSlides = [
      ...multiCardOrTableSlideNumbers,
      ...richSingleBoxSlideNumbers,
    ];
    const contentSlideNumbers =
      preferredRichSlides.length > 0
        ? preferredRichSlides
        : fallbackContentSlideNumbers.length > 0
        ? fallbackContentSlideNumbers
        : allContentSlideNumbers.length > 0
        ? allContentSlideNumbers
        : [1];
    const richSet = new Set<number>(contentSlideNumbers);

    if (sldIdLst) {
      const originalSldIdEls = getDirectChildrenByLocalName(sldIdLst, 'sldId');
      let addedOffset = 0;
      for (let addIdx = 0; addIdx < plan.slide_additions.length; addIdx++) {
        const addSlide = plan.slide_additions[addIdx];

        // If replacing the entire deck, Slide 1 (addIdx === 0) uses Slide 1 (cover/title layout),
        // while subsequent content slides (addIdx > 0) rotate across verified rich box/card/table templates!
        let templateNum: number;
        if (isReplaceEntireDeck && addIdx === 0) {
          templateNum = addSlide.template_slide_number || 1;
        } else {
          const requestedTemplate = addSlide.template_slide_number;
          if (
            requestedTemplate &&
            requestedTemplate > 1 &&
            richSet.has(requestedTemplate)
          ) {
            templateNum = requestedTemplate;
          } else {
            templateNum =
              contentSlideNumbers[
                (addIdx - 1 >= 0 ? addIdx - 1 : addIdx) % contentSlideNumbers.length
              ];
          }
        }
        templateNum = Math.max(1, Math.min(session.ast.slide_count, templateNum));

        const sourceEntry =
          session.slideDomMap.get(templateNum) || session.slideDomMap.get(1);
        if (!sourceEntry) continue;

        options.onProgress?.(
          `${isReplaceEntireDeck ? 'Generating' : 'Adding'} slide ${addIdx + 1}/${
            plan.slide_additions.length
          }: "${addSlide.new_title}" (cloned from Slide ${templateNum} style)...`
        );

        let newSlideFileNum = 200;
        while (session.zip.file(`ppt/slides/slide${newSlideFileNum}.xml`)) {
          newSlideFileNum++;
        }
        const newSlideXmlPath = `ppt/slides/slide${newSlideFileNum}.xml`;
        const newSlideRelsPath = `ppt/slides/_rels/slide${newSlideFileNum}.xml.rels`;

        // Deep-clone template slide XML and .rels
        const newSlideDoc = parseXml(serializeXml(sourceEntry.slideDoc));
        const newRelsDoc = parseXml(serializeXml(sourceEntry.relsDoc));

        // Extract the template slide's dominant author font family and text colors BEFORE mutating
        // so any shape that lacked explicit <a:rPr> font/color attributes inherits the exact slide style!
        let slideDefaultFontFamily = 'Calibri';
        let slideDefaultBodyColorHex = '';
        const preRuns = getElementsByLocalName(newSlideDoc, 'rPr');
        for (const rPr of preRuns) {
          const latin = getFirstDirectChildByLocalName(rPr, 'latin');
          const tf = latin ? getAttr(latin, 'typeface') : null;
          if (tf && !tf.startsWith('+')) {
            slideDefaultFontFamily = tf;
          }
          const solidFill = getFirstDirectChildByLocalName(rPr, 'solidFill');
          const srgb = solidFill ? getFirstDirectChildByLocalName(solidFill, 'srgbClr') : null;
          const hex = srgb ? getAttr(srgb, 'val') : null;
          if (hex && hex.length === 6 && !slideDefaultBodyColorHex) {
            slideDefaultBodyColorHex = hex;
          }
        }

        // Unwrap <mc:AlternateContent> blocks:
        // - If <mc:Choice> is a SmartArt diagram (<p:graphicFrame> without <a:tbl>) and <mc:Fallback> contains
        //   pre-rendered <p:sp>/<p:grpSp> boxes, promote <mc:Fallback> so SmartArt boxes become editable visual boxes!
        // - Otherwise, promote <mc:Choice> and discard <mc:Fallback> so duplicate shadow shapes never overlap or retain old text!
        const altContents = getElementsByLocalName(newSlideDoc, 'AlternateContent');
        for (const altEl of altContents) {
          const parent = altEl.parentNode;
          if (!parent) continue;
          const choiceEl = getFirstDirectChildByLocalName(altEl, 'Choice');
          const fallbackEl = getFirstDirectChildByLocalName(altEl, 'Fallback');

          let branchToPromote: Element | null = choiceEl;
          if (choiceEl && fallbackEl) {
            const choiceHasGf = getElementsByLocalName(choiceEl, 'graphicFrame').length > 0;
            const choiceHasTbl = getElementsByLocalName(choiceEl, 'tbl').length > 0;
            const fallbackHasSp = getElementsByLocalName(fallbackEl, 'sp').length > 0;
            if (choiceHasGf && !choiceHasTbl && fallbackHasSp) {
              branchToPromote = fallbackEl;
            }
          } else if (!choiceEl && fallbackEl) {
            branchToPromote = fallbackEl;
          }

          if (branchToPromote) {
            const childrenToMove: Node[] = [];
            for (let cIdx = 0; cIdx < branchToPromote.childNodes.length; cIdx++) {
              childrenToMove.push(branchToPromote.childNodes[cIdx]);
            }
            for (const ch of childrenToMove) {
              parent.insertBefore(ch, altEl);
            }
          }
          parent.removeChild(altEl);
        }

        // When generating a brand-new presentation on a different topic (isReplaceEntireDeck: true),
        // sanitize non-table diagrams and old topic pictures while KEEPING <a:tbl> tables and all visual <p:sp> boxes:
        if (isReplaceEntireDeck) {
          // 1. Remove non-table graphic frames (e.g. external charts / uneditable SmartArt without <a:tbl>),
          //    but KEEP <p:graphicFrame> elements that contain an <a:tbl> Table so we can repopulate its boxed cells!
          const graphicFrames = getElementsByLocalName(newSlideDoc, 'graphicFrame');
          for (const gf of graphicFrames) {
            const hasTable = getElementsByLocalName(gf, 'tbl').length > 0;
            if (!hasTable && gf.parentNode) {
              gf.parentNode.removeChild(gf);
            }
          }

          // 2. Remove old presentation pictures (<p:pic> and picture-filled <p:sp> shapes)
          //    unless this specific slide is scheduled to receive a user-uploaded image!
          if (addSlide.image_action !== 'uploaded') {
            const allPics = getElementsByLocalName(newSlideDoc, 'pic');
            for (const pEl of allPics) {
              if (pEl.parentNode) {
                pEl.parentNode.removeChild(pEl);
              }
            }
          }

          // Also check <p:sp> shapes that have <a:blipFill> (old topic photos cropped inside shapes)
          const allSpForBlip = getElementsByLocalName(newSlideDoc, 'sp');
          for (const sp of allSpForBlip) {
            const spPr = getFirstDirectChildByLocalName(sp, 'spPr');
            const blipFill = spPr ? getFirstDirectChildByLocalName(spPr, 'blipFill') : null;
            if (blipFill && spPr) {
              const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
              const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
              const hasText = pEls.some((p) => extractParagraphText(p).trim().length > 0);
              if (!hasText && sp.parentNode) {
                sp.parentNode.removeChild(sp);
              } else {
                spPr.removeChild(blipFill);
              }
            }
          }
        }

        // Strip notesSlide rels to avoid conflict
        const relNodes = getElementsByLocalName(newRelsDoc, 'Relationship');
        for (const rNode of relNodes) {
          const typeAttr = getAttr(rNode, 'Type') || '';
          if (typeAttr.includes('notesSlide')) {
            rNode.parentNode?.removeChild(rNode);
          }
        }

        // Determine the new 1-indexed slide number for slide number badges
        const currentSldIdsBefore = getDirectChildrenByLocalName(sldIdLst, 'sldId');
        const insertAfterIdxPreview = Math.max(
          0,
          Math.min(
            currentSldIdsBefore.length - 1,
            (addSlide.insert_after_slide || currentSldIdsBefore.length) - 1 + addedOffset
          )
        );
        const insertedSlideNum = isReplaceEntireDeck
          ? addIdx + 1
          : insertAfterIdxPreview + 2;

        // Track every <p:sp> that we intentionally keep/populate so any unpopulated stray text shape
        // can have its old text cleared while keeping 100% of visual boxes/fills/borders intact!
        const populatedSpSet = new Set<Element>();

        // Locate <p:sp> text shapes inside cloned slide
        const spElements = getElementsByLocalName(newSlideDoc, 'sp');
        interface CandidateShapeItem {
          sp: Element;
          shapeName: string;
          phType: string | null;
          pCount: number;
          textLen: number;
          firstText: string;
          maxFontPt: number;
          x: number;
          y: number;
          cx: number;
          cy: number;
        }
        const candidateShapes: CandidateShapeItem[] = [];
        const emptyVisualBoxShapes: CandidateShapeItem[] = [];

        for (const sp of spElements) {
          const nvSpPr = getFirstDirectChildByLocalName(sp, 'nvSpPr');
          const cNvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'cNvPr') : null;
          const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || '';
          const nvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'nvPr') : null;
          const ph = nvPr ? getFirstDirectChildByLocalName(nvPr, 'ph') : null;
          const phType = ph ? getAttr(ph, 'type') : null;
          const phIdx = ph ? getAttr(ph, 'idx') : null;

          const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
          const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
          const fullText = pEls
            .map((p) => extractParagraphText(p).trim())
            .filter(Boolean)
            .join(' ');

          // Update slide number placeholders or small numeric slide-number corner badges
          if (phType === 'sldNum' || (/^\d{1,3}$/.test(fullText) && Number(fullText) === templateNum)) {
            if (pEls.length > 0) {
              updateParagraphElementText(newSlideDoc, pEls[0], String(insertedSlideNum));
            }
            populatedSpSet.add(sp);
            continue;
          }

          if (phType === 'dt' || phType === 'ftr' || phType === 'hdr') {
            continue;
          }
          if (!txBody) continue;

          const spPr = getFirstDirectChildByLocalName(sp, 'spPr');
          const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
          const off = xfrm ? getFirstDirectChildByLocalName(xfrm, 'off') : null;
          const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
          let x = off ? parseInt(getAttr(off, 'x') || '0', 10) : 0;
          let y = off ? parseInt(getAttr(off, 'y') || '0', 10) : 0;
          let cx = ext ? parseInt(getAttr(ext, 'cx') || '0', 10) : 0;
          let cy = ext ? parseInt(getAttr(ext, 'cy') || '0', 10) : 0;

          // If this shape is a placeholder that omits <a:xfrm> on the slide (inheriting from slideLayout),
          // resolve its true bounding box from the slide's slideLayout XML!
          if ((cx <= 0 || cy <= 0) && (phType || phIdx || ph)) {
            const resolvedLayoutRect = resolveLayoutPlaceholderRect(
              sourceEntry.xmlPath,
              newRelsDoc,
              phType,
              phIdx
            );
            if (resolvedLayoutRect) {
              x = resolvedLayoutRect.x;
              y = resolvedLayoutRect.y;
              cx = resolvedLayoutRect.cx;
              cy = resolvedLayoutRect.cy;
            }
          }

          // Preserve small numeric/letter card badges ("01", "02", "1", "2", "A", "B", "#1") intact!
          // Treating a small badge as a body box would stuff a 25-word bullet into a tiny icon circle/square!
          if (
            !phType &&
            fullText.length > 0 &&
            fullText.length <= 4 &&
            /^(?:#?\d{1,2}[.)]?|[A-Z][.)])$/i.test(fullText) &&
            cx < slideWidthEmu * 0.16 &&
            cy < slideHeightEmu * 0.16
          ) {
            populatedSpSet.add(sp);
            continue;
          }

          const nonEmptyPs = pEls.filter((p) => extractParagraphText(p).trim().length > 0);
          let maxFontPt = 0;
          for (const pEl of nonEmptyPs) {
            const fmt = extractParagraphFormatting(pEl);
            if (fmt.fontSizePt && fmt.fontSizePt > maxFontPt) {
              maxFontPt = fmt.fontSizePt;
            }
          }

          // NEVER add empty shapes (nonEmptyPs.length === 0) to candidateShapes when real text shapes or tables exist!
          // If a placeholder (<p:ph/>) or decorative rectangle was left empty by the author in the template slide,
          // populating it would wake up an unstyled ghost placeholder right on top of tables or custom visual cards!
          if (nonEmptyPs.length === 0) {
            if (!phType && !ph && cx > slideWidthEmu * 0.15 && cy > slideHeightEmu * 0.10) {
              emptyVisualBoxShapes.push({
                sp,
                shapeName,
                phType,
                pCount: 0,
                textLen: 0,
                firstText: '',
                maxFontPt: 0,
                x,
                y,
                cx,
                cy,
              });
            }
            continue;
          }

          candidateShapes.push({
            sp,
            shapeName,
            phType,
            pCount: nonEmptyPs.length,
            textLen: fullText.length,
            firstText: fullText,
            maxFontPt,
            x,
            y,
            cx,
            cy,
          });
        }

        // Check if the cloned slide has any <a:tbl> Tables inside <p:graphicFrame>
        const slideTables = getElementsByLocalName(newSlideDoc, 'tbl');

        // If the template slide had no text shapes with text AND no tables, check if it had large empty visual box shapes
        if (
          candidateShapes.length === 0 &&
          slideTables.length === 0 &&
          emptyVisualBoxShapes.length > 0
        ) {
          candidateShapes.push(...emptyVisualBoxShapes);
        }

        // If candidateShapes is still empty (e.g. template slide was an image-only slide with no shapes),
        // synthesize Title and Body text boxes in newSlideDoc so added slides ALWAYS have rich text!
        if (candidateShapes.length === 0) {
          const spTree = getElementsByLocalName(newSlideDoc, 'spTree')[0];
          if (spTree) {
            const synthTitleId = allocateUniqueCnvPrId(newSlideDoc, 201);
            const synthTitleXml = `
              <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
                <p:nvSpPr>
                  <p:cNvPr id="${synthTitleId}" name="Title 1"/>
                  <p:cNvSpPr txBox="1"/>
                  <p:nvPr><p:ph type="title"/></p:nvPr>
                </p:nvSpPr>
                <p:spPr>
                  <a:xfrm>
                    <a:off x="${Math.round(slideWidthEmu * 0.06)}" y="${Math.round(slideHeightEmu * 0.05)}"/>
                    <a:ext cx="${Math.round(slideWidthEmu * 0.88)}" cy="${Math.round(slideHeightEmu * 0.13)}"/>
                  </a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  <a:noFill/>
                </p:spPr>
                <p:txBody>
                  <a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"><a:normAutofit/></a:bodyPr>
                  <a:lstStyle/>
                  <a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="2600" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:latin typeface="${slideDefaultFontFamily}"/><a:cs typeface="${slideDefaultFontFamily}"/></a:rPr><a:t>Title</a:t></a:r></a:p>
                </p:txBody>
              </p:sp>
            `.trim();
            const impTitle = newSlideDoc.importNode(parseXml(synthTitleXml).documentElement, true);
            spTree.appendChild(impTitle);

            candidateShapes.push({
              sp: impTitle,
              shapeName: 'Title 1',
              phType: 'title',
              pCount: 1,
              textLen: 5,
              firstText: 'Title',
              maxFontPt: 26,
              x: Math.round(slideWidthEmu * 0.06),
              y: Math.round(slideHeightEmu * 0.05),
              cx: Math.round(slideWidthEmu * 0.88),
              cy: Math.round(slideHeightEmu * 0.13),
            });
          }
        }

        // Sort candidate shapes top-to-bottom, then left-to-right
        candidateShapes.sort((a, b) => (Math.abs(a.y - b.y) > 180000 ? a.y - b.y : a.x - b.x));

        // Select main slide title shape accurately:
        // 1. Explicit title/ctrTitle placeholder
        // 2. Otherwise, among shapes in the top 32% of the slide, prefer the one with largest font size / width
        let titleItem = candidateShapes.find(
          (item) => item.phType === 'title' || item.phType === 'ctrTitle'
        );
        if (!titleItem && candidateShapes.length > 0) {
          const topCandidates = candidateShapes.filter(
            (item) => item.y < slideHeightEmu * 0.32 && item.pCount <= 2
          );
          if (topCandidates.length > 1) {
            topCandidates.sort(
              (a, b) =>
                (b.maxFontPt || 18) * 1000 +
                (b.cx / slideWidthEmu) * 500 -
                ((a.maxFontPt || 18) * 1000 + (a.cx / slideWidthEmu) * 500)
            );
            titleItem = topCandidates[0];
          } else {
            titleItem = candidateShapes[0];
          }
        }

        // Match the template author's title casing style (e.g. ALL CAPS if the template title is ALL CAPS)
        let formattedNewTitle = addSlide.new_title || `Slide ${insertedSlideNum}`;
        if (titleItem && titleItem.firstText) {
          const lettersOnly = titleItem.firstText.replace(/[^a-zA-Z]/g, '');
          if (lettersOnly.length >= 4 && lettersOnly === lettersOnly.toUpperCase()) {
            formattedNewTitle = formattedNewTitle.toUpperCase();
          }
        }

        if (titleItem && formattedNewTitle) {
          populatedSpSet.add(titleItem.sp);
          const txBody = getFirstDirectChildByLocalName(titleItem.sp, 'txBody');
          if (txBody) {
            const pEls = getDirectChildrenByLocalName(txBody, 'p');
            if (pEls.length > 0) {
              updateParagraphElementText(newSlideDoc, pEls[0], formattedNewTitle, true);
              for (let i = 1; i < pEls.length; i++) {
                txBody.removeChild(pEls[i]);
              }
            }
          }
          // If this is a PDF-recreated title box, ensure its width spans the slide header cleanly
          if (titleItem.shapeName.startsWith('PDF Text ')) {
            const maxTitleWidth = Math.max(titleItem.cx, slideWidthEmu - titleItem.x * 2);
            updateElementGeometryEmu(
              newSlideDoc,
              titleItem.sp,
              titleItem.x,
              titleItem.y,
              Math.min(slideWidthEmu - titleItem.x - 360000, maxTitleWidth),
              Math.max(titleItem.cy, 520000)
            );
          }
        }

        // Filter remainingItems and deduplicate any two shapes that spatially overlap each other (>35% overlap)
        // so two overlapping <p:sp> boxes on a slide never both get populated with colliding text!
        const rawRemainingItems = candidateShapes.filter((item) => item !== titleItem);
        const remainingItems: CandidateShapeItem[] = [];
        for (const cand of rawRemainingItems) {
          if (titleItem && cand.cx > 0 && cand.cy > 0 && titleItem.cx > 0 && titleItem.cy > 0) {
            const titleOverlap = computeOverlapArea(
              { x: cand.x, y: cand.y, cx: cand.cx, cy: cand.cy },
              { x: titleItem.x, y: titleItem.y, cx: titleItem.cx, cy: titleItem.cy }
            );
            const minA = Math.max(1, Math.min(cand.cx * cand.cy, titleItem.cx * titleItem.cy));
            if (titleOverlap / minA > 0.45) {
              continue;
            }
          }
          let overlapsExisting = false;
          for (let k = 0; k < remainingItems.length; k++) {
            const ex = remainingItems[k];
            if (cand.cx > 0 && cand.cy > 0 && ex.cx > 0 && ex.cy > 0 && !cand.shapeName.startsWith('PDF Text ')) {
              const ov = computeOverlapArea(
                { x: cand.x, y: cand.y, cx: cand.cx, cy: cand.cy },
                { x: ex.x, y: ex.y, cx: ex.cx, cy: ex.cy }
              );
              const minArea = Math.max(1, Math.min(cand.cx * cand.cy, ex.cx * ex.cy));
              if (ov / minArea > 0.40) {
                // Keep whichever shape had more paragraphs/text in the template
                if (cand.pCount > ex.pCount || (cand.pCount === ex.pCount && cand.textLen > ex.textLen)) {
                  remainingItems[k] = cand;
                }
                overlapsExisting = true;
                break;
              }
            }
          }
          if (!overlapsExisting) {
            remainingItems.push(cand);
          }
        }

        // Separate Single-Box Bullets (4-5 items max) from Multi-Box / Table Content Pool
        // so we NEVER dump 10 combined lines (4 new_bullets + 6 card bullets) into a single text box!
        const primaryBullets =
          addSlide.new_bullets && addSlide.new_bullets.length > 0
            ? [...addSlide.new_bullets]
            : [];
        const secondaryBullets =
          addSlide.secondary_bullets && addSlide.secondary_bullets.length > 0
            ? [...addSlide.secondary_bullets]
            : [];
        const structuredCards =
          Array.isArray(addSlide.cards) && addSlide.cards.length > 0
            ? addSlide.cards.filter((c) => c && Array.isArray(c.bullets) && c.bullets.length > 0)
            : [];

        // Helper to extract a short card heading from a bullet or card item
        const extractLeadInTitle = (bullet: string, fallbackIdx: number): string => {
          const m = (bullet || '').match(/^\*\*([^*:]+?):?\*\*/);
          if (m && m[1].trim().length > 0) {
            return m[1].trim().replace(/:$/, '');
          }
          const colonIdx = (bullet || '').indexOf(':');
          if (colonIdx > 2 && colonIdx < 42) {
            return bullet.slice(0, colonIdx).replace(/\*\*/g, '').trim();
          }
          return `Key Pillar ${fallbackIdx + 1}`;
        };

        // Deduplicate bullets by both full normalized text AND by lead-in title so a card bullet
        // about "Phenoxyethanol" or "Indication" doesn't duplicate a primary bullet on the same topic
        const allRichBullets: string[] = [];
        const seenBulletKeys = new Set<string>();
        const seenLeadInKeys = new Set<string>();
        const pushUniqueBullet = (b: string) => {
          const trimmed = (b || '').trim();
          if (!trimmed) return;
          const normKey = trimmed.toLowerCase().replace(/[^a-z0-9]/g, '');
          if (!normKey || seenBulletKeys.has(normKey)) return;
          const leadIn = extractLeadInTitle(trimmed, -1).toLowerCase().replace(/[^a-z0-9]/g, '');
          if (leadIn && !leadIn.startsWith('keypillar') && seenLeadInKeys.has(leadIn)) {
            return;
          }
          seenBulletKeys.add(normKey);
          if (leadIn && !leadIn.startsWith('keypillar')) {
            seenLeadInKeys.add(leadIn);
          }
          allRichBullets.push(trimmed);
        };

        for (const b of primaryBullets) pushUniqueBullet(b);
        for (const b of secondaryBullets) pushUniqueBullet(b);
        for (const c of structuredCards) {
          for (const b of c.bullets || []) {
            if (c.card_title && !b.startsWith('**') && !b.includes(':')) {
              pushUniqueBullet(`**${c.card_title}:** ${b}`);
            } else {
              pushUniqueBullet(b);
            }
          }
        }

        const allBulletsCombined =
          allRichBullets.length > 0
            ? allRichBullets
            : [
                ...primaryBullets,
                ...(addSlide.secondary_title ? [`**${addSlide.secondary_title}**`] : []),
                ...secondaryBullets,
              ];

        // For a single-box slide (numCards === 1), use primaryBullets (4-5 comprehensive bullets),
        // NEVER concatenating 6 extra card bullets on top of 4 primary bullets!
        const singleBoxBullets =
          primaryBullets.length >= 3
            ? primaryBullets.slice(0, 5)
            : allBulletsCombined.slice(0, 5);

        // If template slide has 0 body text shapes AND 0 tables on a content slide (addIdx > 0),
        // synthesize styled visual Card Box(es) (rounded rectangles with adaptive fill & border)
        // so that every content slide has both visual card containers AND rich multi-bullet text!
        if (remainingItems.length === 0 && slideTables.length === 0 && addIdx > 0) {
          const spTree = getElementsByLocalName(newSlideDoc, 'spTree')[0];
          if (spTree) {
            let isDarkSlide = false;
            const bgEls = getElementsByLocalName(newSlideDoc, 'bg');
            if (bgEls.length > 0) {
              const srgbEls = getElementsByLocalName(bgEls[0], 'srgbClr');
              for (const sEl of srgbEls) {
                const v = getAttr(sEl, 'val') || '';
                if (v && isDarkHexColor(v)) {
                  isDarkSlide = true;
                  break;
                }
              }
            }
            const cardFillHex = isDarkSlide ? '1E293B' : 'F8FAFC';
            const cardBorderHex = isDarkSlide ? '334155' : 'CBD5E1';
            const cardTextHex = isDarkSlide ? 'F8FAFC' : '1E293B';

            const useTwoCards =
              structuredCards.length >= 2 ||
              secondaryBullets.length > 0 ||
              allBulletsCombined.length >= 5;

            if (useTwoCards) {
              const cardY = Math.round(slideHeightEmu * 0.22);
              const cardH = Math.round(slideHeightEmu * 0.68);
              const cardW = Math.round(slideWidthEmu * 0.42);
              const leftX = Math.round(slideWidthEmu * 0.06);
              const rightX = Math.round(slideWidthEmu * 0.52);

              for (let cIdx = 0; cIdx < 2; cIdx++) {
                const cxPos = cIdx === 0 ? leftX : rightX;
                const cardId = allocateUniqueCnvPrId(newSlideDoc, 810 + cIdx);
                const synthCardXml = `
                  <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
                    <p:nvSpPr>
                      <p:cNvPr id="${cardId}" name="Content Card ${cIdx + 1}"/>
                      <p:cNvSpPr txBox="1"/>
                      <p:nvPr/>
                    </p:nvSpPr>
                    <p:spPr>
                      <a:xfrm>
                        <a:off x="${cxPos}" y="${cardY}"/>
                        <a:ext cx="${cardW}" cy="${cardH}"/>
                      </a:xfrm>
                      <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 4000"/></a:avLst></a:prstGeom>
                      <a:solidFill><a:srgbClr val="${cardFillHex}"/></a:solidFill>
                      <a:ln w="12700"><a:solidFill><a:srgbClr val="${cardBorderHex}"/></a:solidFill></a:ln>
                    </p:spPr>
                    <p:txBody>
                      <a:bodyPr wrap="square" anchor="t" lIns="137160" tIns="114300" rIns="137160" bIns="114300"><a:normAutofit/></a:bodyPr>
                      <a:lstStyle/>
                      <a:p><a:pPr lvl="0" algn="l"><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-US" sz="1400"><a:solidFill><a:srgbClr val="${cardTextHex}"/></a:solidFill><a:latin typeface="${slideDefaultFontFamily}"/><a:cs typeface="${slideDefaultFontFamily}"/></a:rPr><a:t>Content</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp>
                `.trim();
                const impCard = newSlideDoc.importNode(parseXml(synthCardXml).documentElement, true);
                spTree.appendChild(impCard);
                remainingItems.push({
                  sp: impCard,
                  shapeName: `Content Card ${cIdx + 1}`,
                  phType: 'body',
                  pCount: 3,
                  textLen: 50,
                  firstText: 'Content',
                  maxFontPt: 14,
                  x: cxPos,
                  y: cardY,
                  cx: cardW,
                  cy: cardH,
                });
              }
            } else {
              const singleCardId = allocateUniqueCnvPrId(newSlideDoc, 801);
              const synthBodyXml = `
                <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
                  <p:nvSpPr>
                    <p:cNvPr id="${singleCardId}" name="Content Card 1"/>
                    <p:cNvSpPr txBox="1"/>
                    <p:nvPr><p:ph type="body"/></p:nvPr>
                  </p:nvSpPr>
                  <p:spPr>
                    <a:xfrm>
                      <a:off x="${Math.round(slideWidthEmu * 0.06)}" y="${Math.round(slideHeightEmu * 0.22)}"/>
                      <a:ext cx="${Math.round(slideWidthEmu * 0.88)}" cy="${Math.round(slideHeightEmu * 0.68)}"/>
                    </a:xfrm>
                    <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 3500"/></a:avLst></a:prstGeom>
                    <a:solidFill><a:srgbClr val="${cardFillHex}"/></a:solidFill>
                    <a:ln w="12700"><a:solidFill><a:srgbClr val="${cardBorderHex}"/></a:solidFill></a:ln>
                  </p:spPr>
                  <p:txBody>
                    <a:bodyPr wrap="square" anchor="t" lIns="137160" tIns="114300" rIns="137160" bIns="114300"><a:normAutofit/></a:bodyPr>
                    <a:lstStyle/>
                    <a:p><a:pPr lvl="0" algn="l"><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-US" sz="1500"><a:solidFill><a:srgbClr val="${cardTextHex}"/></a:solidFill><a:latin typeface="${slideDefaultFontFamily}"/><a:cs typeface="${slideDefaultFontFamily}"/></a:rPr><a:t>Content</a:t></a:r></a:p>
                  </p:txBody>
                </p:sp>
              `.trim();
              const impBody = newSlideDoc.importNode(parseXml(synthBodyXml).documentElement, true);
              spTree.appendChild(impBody);
              remainingItems.push({
                sp: impBody,
                shapeName: 'Content Card 1',
                phType: 'body',
                pCount: 1,
                textLen: 7,
                firstText: 'Content',
                maxFontPt: 15,
                x: Math.round(slideWidthEmu * 0.06),
                y: Math.round(slideHeightEmu * 0.22),
                cx: Math.round(slideWidthEmu * 0.88),
                cy: Math.round(slideHeightEmu * 0.68),
              });
            }
          }
        }

        const isPdfTemplate = remainingItems.some((it) =>
          it.shapeName.startsWith('PDF Text ')
        );

        // Helper to populate a single <p:sp> shape with an array of paragraph strings,
        // preserving distinct Card Header paragraph styling (existingPs[0]) vs Bullet paragraph styling (existingPs[last])
        const populateShapeWithParagraphs = (
          targetSp: Element,
          lines: string[],
          isHeaderOrTitleShape = false
        ) => {
          const txBody = getFirstDirectChildByLocalName(targetSp, 'txBody');
          if (!txBody) return;

          let bodyPr = getFirstDirectChildByLocalName(txBody, 'bodyPr');
          if (!bodyPr) {
            bodyPr = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:bodyPr');
            txBody.insertBefore(bodyPr, txBody.firstChild);
          }
          bodyPr.setAttribute('wrap', 'square');
          if (!getAttr(bodyPr, 'lIns')) bodyPr.setAttribute('lIns', '91440');
          if (!getAttr(bodyPr, 'rIns')) bodyPr.setAttribute('rIns', '91440');
          if (!getAttr(bodyPr, 'tIns')) bodyPr.setAttribute('tIns', '45720');
          if (!getAttr(bodyPr, 'bIns')) bodyPr.setAttribute('bIns', '45720');

          // Always top-anchor multi-line body boxes so text flows downward and NEVER expands upward over the Slide Title!
          if (!isHeaderOrTitleShape && lines.length >= 2) {
            bodyPr.setAttribute('anchor', 't');
          }

          // Ensure multi-bullet body boxes have <a:normAutofit/> so rich 4-5 bullet content never overflows card boundaries
          if (!isHeaderOrTitleShape && lines.length >= 2) {
            const noAutofit = getFirstDirectChildByLocalName(bodyPr, 'noAutofit');
            if (noAutofit) {
              bodyPr.removeChild(noAutofit);
            }
            if (
              !getFirstDirectChildByLocalName(bodyPr, 'normAutofit') &&
              !getFirstDirectChildByLocalName(bodyPr, 'spAutoFit')
            ) {
              const normAutofit = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:normAutofit');
              bodyPr.appendChild(normAutofit);
            }
          }

          // Check if the shape itself has an explicit solidFill color so we can guarantee text contrast inside the box
          const targetSpPr = getFirstDirectChildByLocalName(targetSp, 'spPr');
          const shapeSolidFill = targetSpPr
            ? getFirstDirectChildByLocalName(targetSpPr, 'solidFill')
            : null;
          const shapeSrgb = shapeSolidFill
            ? getFirstDirectChildByLocalName(shapeSolidFill, 'srgbClr')
            : null;
          const shapeFillHex = shapeSrgb ? getAttr(shapeSrgb, 'val') : null;

          const existingPs = getDirectChildrenByLocalName(txBody, 'p');
          const firstTemplateP = existingPs[0]
            ? (existingPs[0].cloneNode(true) as Element)
            : null;
          const bulletTemplateP =
            existingPs.length > 1
              ? (existingPs[existingPs.length - 1].cloneNode(true) as Element)
              : firstTemplateP;

          // Detect if existingPs[0] was a non-bullet Card Header inside the box while existingPs[last] was a bullet
          let firstPWasCardHeader = false;
          if (existingPs.length > 1 && firstTemplateP && bulletTemplateP) {
            const fmt0 = extractParagraphFormatting(firstTemplateP);
            const fmtLast = extractParagraphFormatting(bulletTemplateP);
            if ((!fmt0.hasBullet && fmtLast.hasBullet) || (fmt0.isBold && !fmtLast.isBold)) {
              firstPWasCardHeader = true;
            }
          }

          for (const oldP of existingPs) {
            txBody.removeChild(oldP);
          }
          if (!bulletTemplateP || lines.length === 0) {
            const emptyP = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:p');
            const endParaRPr = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:endParaRPr');
            endParaRPr.setAttribute('lang', 'en-US');
            emptyP.appendChild(endParaRPr);
            txBody.appendChild(emptyP);
            return;
          }

          const avgLineLen =
            lines.reduce((acc, l) => acc + l.length, 0) / Math.max(1, lines.length);

          for (let lIdx = 0; lIdx < lines.length; lIdx++) {
            const lineText = lines[lIdx];
            const isStandaloneBoldHeadingLine =
              lIdx === 0 &&
              lines.length > 1 &&
              /^\*\*[^*]+\*\*$/.test(lineText.trim());

            const baseP =
              isStandaloneBoldHeadingLine && firstPWasCardHeader && firstTemplateP
                ? firstTemplateP
                : bulletTemplateP;

            const newP = baseP.cloneNode(true) as Element;
            updateParagraphElementText(
              newSlideDoc,
              newP,
              lineText,
              isHeaderOrTitleShape || isStandaloneBoldHeadingLine
            );

            let pPr = getFirstDirectChildByLocalName(newP, 'pPr');
            if (!pPr) {
              pPr = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:pPr');
              newP.insertBefore(pPr, newP.firstChild);
            }

            // Never leave multi-sentence technical bullet points center-aligned (algn="ctr")!
            if (
              !isHeaderOrTitleShape &&
              !isStandaloneBoldHeadingLine &&
              lines.length >= 2 &&
              avgLineLen > 38 &&
              getAttr(pPr, 'algn') === 'ctr'
            ) {
              pPr.setAttribute('algn', 'l');
            }

            // If line 0 is a standalone **Card Title** line inside a combined card box, suppress bullet char on line 0
            if (isStandaloneBoldHeadingLine) {
              const buChar = getFirstDirectChildByLocalName(pPr, 'buChar');
              const buAutoNum = getFirstDirectChildByLocalName(pPr, 'buAutoNum');
              if (buChar) pPr.removeChild(buChar);
              if (buAutoNum) pPr.removeChild(buAutoNum);
              if (!getFirstDirectChildByLocalName(pPr, 'buNone')) {
                pPr.appendChild(newSlideDoc.createElementNS(DRAWINGML_NS, 'a:buNone'));
              }
            }

            if (!isHeaderOrTitleShape && lines.length > 1) {
              let spcAft = getFirstDirectChildByLocalName(pPr, 'spcAft');
              if (!spcAft) {
                spcAft = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:spcAft');
                const spcPts = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:spcPts');
                spcPts.setAttribute('val', lines.length >= 5 ? '400' : '500');
                spcAft.appendChild(spcPts);
                pPr.appendChild(spcAft);
              }
            }

            // Ensure every run has readable font size, typeface, and contrasting color
            const rPrEls = getElementsByLocalName(newP, 'rPr');
            for (const rPr of rPrEls) {
              const szAttr = getAttr(rPr, 'sz');
              const curSz = szAttr ? parseInt(szAttr, 10) : 0;
              if (isHeaderOrTitleShape) {
                if (curSz > 3600) rPr.setAttribute('sz', '2600');
                else if (curSz === 0 || curSz < 1300) rPr.setAttribute('sz', '1600');
                rPr.setAttribute('b', '1');
              } else {
                if (curSz === 0) {
                  rPr.setAttribute('sz', lines.length >= 5 ? '1350' : '1450');
                } else if (curSz > 2000) {
                  rPr.setAttribute('sz', '1500');
                } else if (curSz < 1200) {
                  rPr.setAttribute('sz', '1350');
                } else if (lines.length >= 5 && curSz > 1550) {
                  rPr.setAttribute('sz', '1400');
                }
              }

              // Ensure font family is present so unstyled placeholders match the template slide's author font
              if (!getFirstDirectChildByLocalName(rPr, 'latin') && slideDefaultFontFamily) {
                const latinEl = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:latin');
                latinEl.setAttribute('typeface', slideDefaultFontFamily);
                rPr.appendChild(latinEl);
              }

              // Ensure text color contrasts with explicit box fill (e.g. white box fill -> dark text)
              const hasSolidFill = getFirstDirectChildByLocalName(rPr, 'solidFill');
              if (shapeFillHex && shapeFillHex.length === 6) {
                const boxIsDark = isDarkHexColor(shapeFillHex);
                const runSrgb = hasSolidFill
                  ? getFirstDirectChildByLocalName(hasSolidFill, 'srgbClr')
                  : null;
                const runHex = runSrgb ? getAttr(runSrgb, 'val') : null;
                if (runHex && runHex.length === 6) {
                  const runIsDark = isDarkHexColor(runHex);
                  if (boxIsDark === runIsDark) {
                    runSrgb!.setAttribute('val', boxIsDark ? 'F8FAFC' : '0F172A');
                  }
                } else if (!hasSolidFill) {
                  const sf = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:solidFill');
                  const sc = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:srgbClr');
                  sc.setAttribute(
                    'val',
                    boxIsDark
                      ? 'F8FAFC'
                      : slideDefaultBodyColorHex && isDarkHexColor(slideDefaultBodyColorHex)
                      ? slideDefaultBodyColorHex
                      : '0F172A'
                  );
                  sf.appendChild(sc);
                  rPr.insertBefore(sf, rPr.firstChild);
                }
              }
            }

            txBody.appendChild(newP);
          }
        };

        // Populate any <a:tbl> Tables on the slide so table-based box layouts in the sample PPT
        // are 100% preserved with new topic content, zero old Cirrhosis cells, and zero header/body mismatch!
        if (slideTables.length > 0 && addIdx > 0) {
          // Build a clean, deduplicated list of { header, body } items for table columns/rows
          interface TableTopicEntry {
            header: string;
            body: string;
          }
          const tableEntries: TableTopicEntry[] = [];
          const seenTableHeaders = new Set<string>();

          const addTableEntry = (rawHeader: string, rawBody: string) => {
            const cleanH = rawHeader.replace(/^\*\*|\*\*$/g, '').replace(/:$/, '').trim();
            let cleanB = rawBody
              .replace(/^\*\*[^*]+\*\*:?\s*/, '')
              .replace(/^[^:]{2,42}:\s*/, '')
              .trim();
            if (!cleanB) cleanB = rawBody.replace(/\*\*/g, '').trim();
            if (!cleanH || !cleanB) return;
            const hKey = cleanH.toLowerCase().replace(/[^a-z0-9]/g, '');
            if (!hKey || seenTableHeaders.has(hKey)) return;
            seenTableHeaders.add(hKey);
            tableEntries.push({ header: cleanH, body: cleanB });
          };

          for (let i = 0; i < allBulletsCombined.length; i++) {
            const b = allBulletsCombined[i];
            const h = extractLeadInTitle(b, i);
            addTableEntry(h, b);
          }
          for (let i = 0; i < structuredCards.length; i++) {
            const c = structuredCards[i];
            if (c.bullets && c.bullets.length > 0) {
              for (let j = 0; j < c.bullets.length; j++) {
                const cb = c.bullets[j];
                const subH = extractLeadInTitle(cb, tableEntries.length);
                if (!subH.startsWith('Key Pillar')) {
                  addTableEntry(subH, cb);
                } else if (c.card_title) {
                  addTableEntry(c.card_title, cb);
                }
              }
            }
          }

          for (const tblEl of slideTables) {
            const trEls = getDirectChildrenByLocalName(tblEl, 'tr');
            if (trEls.length === 0) continue;

            const updateCellText = (tcEl: Element, cellLines: string[], isHeaderCell = false) => {
              const txBody = getFirstDirectChildByLocalName(tcEl, 'txBody');
              if (!txBody) return;
              const pEls = getDirectChildrenByLocalName(txBody, 'p');
              const templateP = pEls[0] ? (pEls[0].cloneNode(true) as Element) : null;
              for (const oldP of pEls) {
                txBody.removeChild(oldP);
              }
              if (!templateP || cellLines.length === 0) {
                const emptyP = newSlideDoc.createElementNS(DRAWINGML_NS, 'a:p');
                emptyP.appendChild(newSlideDoc.createElementNS(DRAWINGML_NS, 'a:endParaRPr'));
                txBody.appendChild(emptyP);
                return;
              }
              for (const line of cellLines) {
                const newP = templateP.cloneNode(true) as Element;
                updateParagraphElementText(newSlideDoc, newP, line, isHeaderCell);
                txBody.appendChild(newP);
              }
            };

            const numRows = trEls.length;
            const firstRowCells = getDirectChildrenByLocalName(trEls[0], 'tc');
            let numCols = firstRowCells.length;

            if (numRows === 1 && numCols >= 1) {
              // 1-row multi-column box table
              for (let cIdx = 0; cIdx < numCols; cIdx++) {
                const entry = tableEntries[cIdx];
                if (entry) {
                  updateCellText(firstRowCells[cIdx], [`**${entry.header}:** ${entry.body}`]);
                } else {
                  updateCellText(firstRowCells[cIdx], []);
                }
              }
            } else if (numCols === 2 && numRows >= 2) {
              // 2-column parameter / mechanism table: Row 0 = Header, Rows 1..N = Key | Explanation
              updateCellText(firstRowCells[0], ['**Component / Parameter**'], true);
              updateCellText(firstRowCells[1], ['**Technical Mechanism & Clinical Significance**'], true);

              const maxDataRows = Math.max(1, tableEntries.length);
              while (trEls.length - 1 < Math.min(6, maxDataRows)) {
                const clonedTr = trEls[trEls.length - 1].cloneNode(true) as Element;
                tblEl.appendChild(clonedTr);
                trEls.push(clonedTr);
              }
              for (let rIdx = 1; rIdx < trEls.length; rIdx++) {
                const bIdx = rIdx - 1;
                const rowCells = getDirectChildrenByLocalName(trEls[rIdx], 'tc');
                if (bIdx < tableEntries.length && rowCells.length >= 2) {
                  const entry = tableEntries[bIdx];
                  updateCellText(rowCells[0], [`**${entry.header}**`], true);
                  updateCellText(rowCells[1], [entry.body], false);
                } else if (trEls.length > 2) {
                  tblEl.removeChild(trEls[rIdx]);
                } else {
                  for (const rc of rowCells) updateCellText(rc, []);
                }
              }
            } else {
              // Multi-column comparison table (numCols >= 3, e.g. 3, 4, or 5 columns):
              // If the template table has more columns than available distinct tableEntries,
              // trim surplus columns from <a:tblGrid> and each <a:tr> so there are never empty or duplicated columns!
              if (tableEntries.length >= 2 && numCols > tableEntries.length) {
                const tblGrid = getFirstDirectChildByLocalName(tblEl, 'tblGrid');
                const gridCols = tblGrid ? getDirectChildrenByLocalName(tblGrid, 'gridCol') : [];
                for (let cIdx = numCols - 1; cIdx >= tableEntries.length; cIdx--) {
                  if (gridCols[cIdx] && tblGrid) {
                    tblGrid.removeChild(gridCols[cIdx]);
                  }
                  for (const tr of trEls) {
                    const tcs = getDirectChildrenByLocalName(tr, 'tc');
                    if (tcs[cIdx]) {
                      tr.removeChild(tcs[cIdx]);
                    }
                  }
                }
                numCols = tableEntries.length;
              }

              const activeFirstRowCells = getDirectChildrenByLocalName(trEls[0], 'tc');
              for (let cIdx = 0; cIdx < activeFirstRowCells.length; cIdx++) {
                const entry = tableEntries[cIdx % Math.max(1, tableEntries.length)];
                updateCellText(
                  activeFirstRowCells[cIdx],
                  entry ? [`**${entry.header}**`] : [],
                  true
                );
              }

              for (let rIdx = 1; rIdx < trEls.length; rIdx++) {
                const rowCells = getDirectChildrenByLocalName(trEls[rIdx], 'tc');
                if (rIdx === 1) {
                  for (let cIdx = 0; cIdx < rowCells.length; cIdx++) {
                    const entry = tableEntries[cIdx % Math.max(1, tableEntries.length)];
                    updateCellText(rowCells[cIdx], entry ? [entry.body] : [], false);
                  }
                } else if (trEls.length > 2) {
                  // Remove extra unused data rows below Row 1 so multi-column tables stay clean
                  tblEl.removeChild(trEls[rIdx]);
                }
              }
            }
          }
        }

        if (addIdx === 0) {
          // Slide 1 (Title/Cover Slide):
          // Assign subtitle lines to the primary subtitle shape
          if (allBulletsCombined.length > 0 && remainingItems.length > 0) {
            const subtitleItem =
              remainingItems.find((it) => it.phType === 'subTitle') || remainingItems[0];
            populateShapeWithParagraphs(
              subtitleItem.sp,
              primaryBullets.length > 0 ? primaryBullets.slice(0, 2) : allBulletsCombined.slice(0, 2)
            );
            populatedSpSet.add(subtitleItem.sp);
          }
        } else if (slideTables.length > 0) {
          // IMPORTANT: When a content slide has an <a:tbl> Table (slideTables.length > 0),
          // the Table IS the primary structured content container on the slide!
          // Do NOT also populate remainingItems (<p:sp> shapes) with bullets/cards, otherwise
          // extra <p:sp> shapes on the slide will print duplicate bullets right on top of the Table and Title!
        } else if (isPdfTemplate && remainingItems.length > 0) {
          // Group PDF line shapes into Left Column vs Right Column (if 2-column card layout)
          const leftColItems = remainingItems.filter((it) => it.x < slideWidthEmu * 0.46);
          const rightColItems = remainingItems.filter((it) => it.x >= slideWidthEmu * 0.46);
          const hasTwoColumns = leftColItems.length > 0 && rightColItems.length > 0;

          const setupPdfColumnBox = (
            colItems: typeof remainingItems,
            colHeading: string | undefined,
            colLines: string[],
            isRightCol: boolean
          ): Element | null => {
            if (colItems.length === 0) return null;
            const minX = Math.min(...colItems.map((c) => c.x));
            const minY = Math.min(...colItems.map((c) => c.y));
            const maxRight = Math.max(...colItems.map((c) => c.x + c.cx));
            const colWidth = Math.max(
              maxRight - minX,
              hasTwoColumns ? Math.round(slideWidthEmu * 0.38) : Math.round(slideWidthEmu * 0.82)
            );
            const colHeight = Math.max(
              1400000,
              slideHeightEmu - minY - Math.round(slideHeightEmu * 0.08)
            );

            // Pick a body item (preferring non-first line so we inherit bullet/body font size rather than card subheader size)
            const hostItem = colItems.length > 1 ? colItems[1] : colItems[0];
            const hostSp = hostItem.sp;

            const txBody = getFirstDirectChildByLocalName(hostSp, 'txBody');
            const bodyPr = txBody ? getFirstDirectChildByLocalName(txBody, 'bodyPr') : null;
            if (bodyPr) {
              bodyPr.setAttribute('wrap', 'square');
            }

            const finalLines: string[] = [];
            if (colHeading) {
              finalLines.push(`**${colHeading.replace(/^\*\*|\*\*$/g, '')}**`);
            }
            for (const l of colLines) {
              finalLines.push(l);
            }

            updateElementGeometryEmu(
              newSlideDoc,
              hostSp,
              minX,
              minY,
              Math.min(
                colWidth,
                (isRightCol ? slideWidthEmu : hasTwoColumns ? Math.round(slideWidthEmu * 0.48) : slideWidthEmu) -
                  minX -
                  220000
              ),
              colHeight
            );
            populateShapeWithParagraphs(hostSp, finalLines);
            populatedSpSet.add(hostSp);

            // Remove the other single-line <p:sp> boxes in this PDF column
            for (const other of colItems) {
              if (other.sp !== hostSp && other.sp.parentNode) {
                other.sp.parentNode.removeChild(other.sp);
              }
            }
            return hostSp;
          };

          if (hasTwoColumns) {
            let leftLines = primaryBullets.length > 0 ? primaryBullets : singleBoxBullets;
            let rightLines = secondaryBullets;
            if (rightLines.length === 0 && leftLines.length >= 2) {
              const mid = Math.ceil(leftLines.length / 2);
              rightLines = leftLines.slice(mid);
              leftLines = leftLines.slice(0, mid);
            }
            setupPdfColumnBox(leftColItems, structuredCards[0]?.card_title, leftLines, false);
            setupPdfColumnBox(
              rightColItems,
              addSlide.secondary_title || structuredCards[1]?.card_title,
              rightLines,
              true
            );
          } else {
            setupPdfColumnBox(remainingItems, undefined, singleBoxBullets, false);
          }
        } else if (remainingItems.length > 0) {
          // Native .pptx slide without a table:
          // Pair [CardHeader, CardBody] shapes that belong to the same visual card column
          // so Card Headers receive short card titles and Card Bodies receive full bullet lists!
          remainingItems.sort((a, b) => (Math.abs(a.y - b.y) > 180000 ? a.y - b.y : a.x - b.x));

          interface LogicalCardSlot {
            headerItem?: CandidateShapeItem;
            bodyItem: CandidateShapeItem;
          }

          const usedItems = new Set<CandidateShapeItem>();
          let slideSubtitleBanner: CandidateShapeItem | null = null;

          // Check if remainingItems[0] is a wide, single-line slide subtitle/banner above body shape(s)
          if (
            remainingItems.length >= 2 &&
            remainingItems[0].pCount === 1 &&
            remainingItems[0].textLen < 110 &&
            remainingItems[0].cx > slideWidthEmu * 0.50 &&
            remainingItems[0].cy > 0 &&
            remainingItems[0].cy < slideHeightEmu * 0.14 &&
            remainingItems[0].y < slideHeightEmu * 0.30
          ) {
            slideSubtitleBanner = remainingItems[0];
            usedItems.add(slideSubtitleBanner);
          }

          const logicalCards: LogicalCardSlot[] = [];

          for (let i = 0; i < remainingItems.length; i++) {
            const item = remainingItems[i];
            if (usedItems.has(item)) continue;

            // Check if `item` is a Card Header (single short paragraph, compact height) with a matching Card Body below it in the same column
            const isPotentialCardHeader =
              item.pCount === 1 &&
              item.textLen < 90 &&
              item.cy < slideHeightEmu * 0.18;

            if (isPotentialCardHeader) {
              let bestBodyMatch: CandidateShapeItem | null = null;
              for (let j = i + 1; j < remainingItems.length; j++) {
                const candBody = remainingItems[j];
                if (usedItems.has(candBody)) continue;

                // Check horizontal overlap / column alignment
                const overlapX = Math.max(
                  0,
                  Math.min(item.x + item.cx, candBody.x + candBody.cx) -
                    Math.max(item.x, candBody.x)
                );
                const minWidth = Math.max(1, Math.min(item.cx, candBody.cx));
                const sameColumn =
                  overlapX / minWidth >= 0.45 ||
                  Math.abs(item.x - candBody.x) < slideWidthEmu * 0.12;

                const verticalGap = candBody.y - (item.y + item.cy);
                const isDirectlyBelow =
                  candBody.y >= item.y &&
                  verticalGap < slideHeightEmu * 0.18 &&
                  (candBody.cy > item.cy * 1.15 || candBody.pCount > 1 || candBody.textLen > item.textLen);

                if (sameColumn && isDirectlyBelow) {
                  bestBodyMatch = candBody;
                  break;
                }
              }

              if (bestBodyMatch) {
                usedItems.add(item);
                usedItems.add(bestBodyMatch);
                logicalCards.push({
                  headerItem: item,
                  bodyItem: bestBodyMatch,
                });
                continue;
              }
            }

            usedItems.add(item);
            logicalCards.push({ bodyItem: item });
          }

          // If there was a wide top slide subtitle banner, only populate it if secondary_title was explicitly provided
          if (slideSubtitleBanner && addSlide.secondary_title) {
            populateShapeWithParagraphs(slideSubtitleBanner.sp, [addSlide.secondary_title], true);
            populatedSpSet.add(slideSubtitleBanner.sp);
          }

          const numCards = logicalCards.length;

          // Helper to ensure a card's bullet array has multiple readable points if a single long bullet was assigned
          const ensureMultiPointCardBullets = (rawBullets: string[]): string[] => {
            if (rawBullets.length >= 2) return rawBullets;
            if (rawBullets.length === 0) return [];
            const single = rawBullets[0];
            const parts = single
              .split(/(?:;\s+|\.\s+(?=[A-Z*]))/)
              .map((s) => s.trim())
              .filter((s) => s.length > 8);
            if (parts.length >= 2) {
              return parts;
            }
            return [single];
          };

          if (numCards === 1) {
            const slot = logicalCards[0];
            if (slot.headerItem) {
              const hdrTitle =
                structuredCards[0]?.card_title ||
                addSlide.secondary_title ||
                extractLeadInTitle(singleBoxBullets[0] || formattedNewTitle, 0);
              populateShapeWithParagraphs(slot.headerItem.sp, [hdrTitle], true);
              populatedSpSet.add(slot.headerItem.sp);
            }
            populateShapeWithParagraphs(slot.bodyItem.sp, singleBoxBullets, false);
            populatedSpSet.add(slot.bodyItem.sp);
          } else {
            // 2, 3, 4+ Logical Cards on the slide:
            // Build complete card payloads for all `numCards` slots so EVERY card box on the slide
            // gets a rich title + multiple detailed bullets, and ZERO card boxes are ever left blank!
            const perCard = Math.max(1, Math.ceil(allBulletsCombined.length / numCards));

            for (let cIdx = 0; cIdx < numCards; cIdx++) {
              const slot = logicalCards[cIdx];
              const explicitCard = structuredCards[cIdx];

              let cardTitle: string | undefined = explicitCard?.card_title;
              let cardBullets: string[] =
                explicitCard && explicitCard.bullets.length > 0
                  ? [...explicitCard.bullets]
                  : [];

              if (cardBullets.length === 0) {
                if (
                  numCards === 2 &&
                  cIdx === 0 &&
                  primaryBullets.length > 0 &&
                  secondaryBullets.length > 0
                ) {
                  cardBullets = [...primaryBullets];
                } else if (
                  numCards === 2 &&
                  cIdx === 1 &&
                  secondaryBullets.length > 0
                ) {
                  cardTitle = cardTitle || addSlide.secondary_title;
                  cardBullets = [...secondaryBullets];
                } else {
                  const start = cIdx * perCard;
                  cardBullets = allBulletsCombined.slice(start, start + perCard);
                  if (cardBullets.length === 0 && allBulletsCombined.length > 0) {
                    cardBullets = [
                      allBulletsCombined[cIdx % allBulletsCombined.length],
                    ];
                  }
                }
              }

              cardBullets = ensureMultiPointCardBullets(cardBullets);

              // If this specific card box is very short vertically (e.g. a small step box with cy < 16% of slide height),
              // cap its bullets so it never overflows vertically into another box below it!
              if (
                slot.bodyItem.cy > 0 &&
                slot.bodyItem.cy < slideHeightEmu * 0.16 &&
                cardBullets.length > 2
              ) {
                cardBullets = cardBullets.slice(0, 2);
              }

              if (!cardTitle && cardBullets.length > 0) {
                cardTitle = extractLeadInTitle(cardBullets[0], cIdx);
              }

              if (slot.headerItem) {
                populateShapeWithParagraphs(
                  slot.headerItem.sp,
                  [cardTitle || `Key Section ${cIdx + 1}`],
                  true
                );
                populatedSpSet.add(slot.headerItem.sp);
                populateShapeWithParagraphs(slot.bodyItem.sp, cardBullets, false);
                populatedSpSet.add(slot.bodyItem.sp);
              } else {
                const combinedCardLines = [
                  ...(cardTitle &&
                  !cardBullets[0]?.startsWith(`**${cardTitle}`)
                    ? [`**${cardTitle}**`]
                    : []),
                  ...cardBullets,
                ];
                populateShapeWithParagraphs(slot.bodyItem.sp, combinedCardLines, false);
                populatedSpSet.add(slot.bodyItem.sp);
              }
            }
          }
        }

        // On ALL slides (Slides 1..N) when replacing the entire deck for a new topic:
        // Clear any leftover text inside unpopulated <p:sp> shapes (such as old footers, old headers,
        // old dates, old image captions, extra shapes on Table slides, or old presenter labels)
        // while keeping 100% of visual boxes, card backgrounds, solid fills, gradients, and borders intact!
        if (isReplaceEntireDeck) {
          const allSlideSp = getElementsByLocalName(newSlideDoc, 'sp');
          for (const sp of allSlideSp) {
            if (!populatedSpSet.has(sp)) {
              const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
              const pEls = txBody ? getDirectChildrenByLocalName(txBody, 'p') : [];
              const hasOldText = pEls.some((p) => extractParagraphText(p).trim().length > 0);
              if (hasOldText) {
                populateShapeWithParagraphs(sp, []);
              }
            }
          }
        }

        // Handle image on the newly added slide (Uploaded, AI Generated, Web Search, Keep Template, or Remove)
        const picElements = getElementsByLocalName(newSlideDoc, 'pic');
        const foregroundPics = picElements.filter((pEl) => {
          const nvPicPr = getFirstDirectChildByLocalName(pEl, 'nvPicPr');
          const cNvPr = nvPicPr ? getFirstDirectChildByLocalName(nvPicPr, 'cNvPr') : null;
          const descr = (cNvPr && getAttr(cNvPr, 'descr')) || '';
          return !descr.startsWith('PDF Page ');
        });
        const firstPic: Element | null = foregroundPics[0] || null;
        let newSlideAfterImgUrl: string | undefined;
        const imgAction = addSlide.image_action || 'remove';

        let resolvedRawImgUrl = '';
        let resolvedImgName = '';
        if (
          imgAction === 'uploaded' &&
          options.uploadedImages &&
          options.uploadedImages.length > 0
        ) {
          const uIdx = addSlide.uploaded_image_index ?? 0;
          const chosen = options.uploadedImages[uIdx] || options.uploadedImages[0];
          resolvedRawImgUrl = chosen?.dataUrl || '';
          resolvedImgName = chosen?.name || addSlide.new_title || 'Added Slide Picture';
        } else if (
          (imgAction === 'generate' || imgAction === 'web_search') &&
          options.resolveAiOrWebImage
        ) {
          const promptQuery = (addSlide.image_prompt_or_query || addSlide.new_title || '').trim();
          if (promptQuery) {
            const genUrl = await options.resolveAiOrWebImage({
              kind: imgAction,
              prompt: promptQuery,
            });
            if (genUrl) {
              resolvedRawImgUrl = genUrl;
              resolvedImgName = promptQuery;
            }
          }
        }

        if (resolvedRawImgUrl) {
          const {
            uint8Array,
            dataUrl: fittedUrl,
            naturalAspectRatio,
          } = await fitImageToAspectRatioCanvas(resolvedRawImgUrl, 2400000, 1800000);
          newSlideAfterImgUrl = fittedUrl;

          const placedRect = resolveNonOverlappingImagePlacement(
            newSlideDoc,
            slideWidthEmu,
            slideHeightEmu,
            {
              positionPreset: addSlide.position_preset || 'bottom-right',
              imageAspectRatio: naturalAspectRatio,
              avoidTextOverlap: true,
            }
          );

          const mediaName = `custom_addslide_${newSlideFileNum}_${Date.now().toString(36)}.png`;
          session.zip.file(`ppt/media/${mediaName}`, uint8Array);
          ensurePngContentTypeRegistered(session.contentTypesDoc);

          const customRelId = `rIdAddImg_${newSlideFileNum}`;
          const relsRoot =
            getElementsByLocalName(newRelsDoc, 'Relationships')[0] ||
            newRelsDoc.documentElement;
          if (relsRoot) {
            const newRelEl = newRelsDoc.createElementNS(PKG_REL_NS, 'Relationship');
            newRelEl.setAttribute('Id', customRelId);
            newRelEl.setAttribute(
              'Type',
              'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
            );
            newRelEl.setAttribute('Target', `../media/${mediaName}`);
            relsRoot.appendChild(newRelEl);
          }

          if (firstPic) {
            updateOrAttachBlipOnElement(newSlideDoc, firstPic, customRelId);
            updateElementGeometryEmu(
              newSlideDoc,
              firstPic,
              placedRect.x,
              placedRect.y,
              placedRect.cx,
              placedRect.cy
            );
          } else {
            insertNewPicIntoSlideDom(
              newSlideDoc,
              customRelId,
              resolvedImgName || 'Added Slide Picture',
              placedRect.cx,
              placedRect.cy,
              placedRect.x,
              placedRect.y
            );
          }
        } else if (imgAction === 'remove') {
          for (const fgPic of foregroundPics) {
            fgPic.parentNode?.removeChild(fgPic);
          }
        }

        // In replace_entire_deck mode, guarantee that NO legacy images or non-table diagrams survive unless explicitly added
        if (
          isReplaceEntireDeck &&
          imgAction !== 'uploaded' &&
          imgAction !== 'generate' &&
          imgAction !== 'web_search'
        ) {
          const allPics = getElementsByLocalName(newSlideDoc, 'pic');
          for (const pEl of allPics) {
            if (pEl.parentNode) {
              pEl.parentNode.removeChild(pEl);
            }
          }
          const graphicFrames = getElementsByLocalName(newSlideDoc, 'graphicFrame');
          for (const gf of graphicFrames) {
            const hasTable = getElementsByLocalName(gf, 'tbl').length > 0;
            if (!hasTable && gf.parentNode) {
              gf.parentNode.removeChild(gf);
            }
          }
        }

        if (addSlide.speaker_notes && addSlide.speaker_notes.trim()) {
          upsertSpeakerNotesOnSlide(
            session,
            {
              slideNumber: insertedSlideNum,
              slideId: String(256 + newSlideFileNum),
              relId: `rIdAddedSlide_${newSlideFileNum}`,
              xmlPath: newSlideXmlPath,
              relsPath: newSlideRelsPath,
              slideDoc: newSlideDoc,
              relsDoc: newRelsDoc,
            },
            addSlide.speaker_notes
          );
        }

        deduplicateSlideCnvPrIds(newSlideDoc);
        // Write new slide XML and .rels to ZIP (preserving 100% of the template's native fonts, colors, and box geometries)
        session.zip.file(newSlideXmlPath, serializeXml(newSlideDoc));
        session.zip.file(newSlideRelsPath, serializeXml(newRelsDoc));

        // Register in [Content_Types].xml
        if (session.contentTypesDoc) {
          const typesRoot =
            getElementsByLocalName(session.contentTypesDoc, 'Types')[0] ||
            session.contentTypesDoc.documentElement;
          if (typesRoot) {
            const overrideEl = session.contentTypesDoc.createElementNS(
              CONTENT_TYPES_NS,
              'Override'
            );
            overrideEl.setAttribute('PartName', `/${newSlideXmlPath}`);
            overrideEl.setAttribute(
              'ContentType',
              'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
            );
            typesRoot.appendChild(overrideEl);
          }
        }

        // Register in ppt/_rels/presentation.xml.rels
        const newPresRelId = `rIdAddedSlide_${newSlideFileNum}`;
        const presRelsRoot =
          getElementsByLocalName(session.presentationRelsDoc, 'Relationships')[0] ||
          session.presentationRelsDoc.documentElement;
        if (presRelsRoot) {
          const relEl = session.presentationRelsDoc.createElementNS(
            PKG_REL_NS,
            'Relationship'
          );
          relEl.setAttribute('Id', newPresRelId);
          relEl.setAttribute(
            'Type',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
          );
          relEl.setAttribute('Target', `slides/slide${newSlideFileNum}.xml`);
          presRelsRoot.appendChild(relEl);
        }

        // Insert into <p:sldIdLst>
        const currentSldIds = getDirectChildrenByLocalName(sldIdLst, 'sldId');
        let maxSldId = 256;
        for (const el of currentSldIds) {
          const idNum = parseInt(getAttr(el, 'id') || '256', 10);
          if (idNum >= maxSldId) maxSldId = idNum + 1;
        }

        const insertAfterIdx = Math.max(
          0,
          Math.min(
            currentSldIds.length - 1,
            (addSlide.insert_after_slide || currentSldIds.length) - 1 + addedOffset
          )
        );
        const refSldIdEl = currentSldIds[insertAfterIdx] || currentSldIds[currentSldIds.length - 1];
        const prefix =
          refSldIdEl && refSldIdEl.tagName.includes(':')
            ? refSldIdEl.tagName.split(':')[0] + ':'
            : 'p:';
        const newSldIdEl = session.presentationDoc.createElementNS(
          PRESENTATIONML_NS,
          `${prefix}sldId`
        );
        newSldIdEl.setAttribute('id', String(maxSldId));
        newSldIdEl.setAttribute('r:id', newPresRelId);

        if (refSldIdEl && refSldIdEl.nextSibling) {
          sldIdLst.insertBefore(newSldIdEl, refSldIdEl.nextSibling);
        } else {
          sldIdLst.appendChild(newSldIdEl);
        }

        addedOffset++;

        diffRecords.push({
          id: `diff_${++diffSeq}`,
          type: 'add_slide',
          slide_number: insertedSlideNum,
          target_id: `Slide ${insertedSlideNum} (Cloned Style of Slide ${templateNum})`,
          before_value: `Template Layout: Slide ${templateNum}`,
          after_value: `${formattedNewTitle} (${primaryBullets.length + secondaryBullets.length} points)`,
          after_image_url: newSlideAfterImgUrl,
          summary: `${isReplaceEntireDeck ? 'Created' : 'Added'} Slide ${insertedSlideNum} ("${formattedNewTitle}") matching author style of Slide ${templateNum}`,
        });
      }

      // If replace_entire_deck is active, remove all original sample <p:sldId> entries
      // so 100% of the old topic slides are removed, and ONLY the newly generated topic slides remain
      if (isReplaceEntireDeck && originalSldIdEls.length > 0 && plan.slide_additions.length > 0) {
        for (const oldSldIdEl of originalSldIdEls) {
          if (oldSldIdEl.parentNode === sldIdLst) {
            sldIdLst.removeChild(oldSldIdEl);
          }
        }
      }
    }
  }

  // Garbage collect any removed slides, stale relationships, or unreferenced media parts
  if (needsPackageGc) {
    await garbageCollectPptxPackage(session);
  }

  // Write top-level XML files back into JSZip
  session.zip.file('ppt/presentation.xml', serializeXml(session.presentationDoc));
  session.zip.file('ppt/_rels/presentation.xml.rels', serializeXml(session.presentationRelsDoc));
  if (session.contentTypesDoc) {
    session.zip.file('[Content_Types].xml', serializeXml(session.contentTypesDoc));
  }

  options.onProgress?.('Re-indexing modified OpenXML AST...');
  let updatedSession = await buildPresentationAstFromPptx(session.zip, session.fileName);
  updatedSession.ast.source_format = session.ast.source_format || 'pptx';
  updatedSession.ast.original_pdf_name = session.ast.original_pdf_name;
  updatedSession.ast.ocr_applied = session.ast.ocr_applied;

  // Run autonomous closed-loop post-mutation verifier & deterministic auto-repair (P0)
  const expectedSlideCount =
    options.expectedSlideCount ??
    (isReplaceEntireDeck && plan.slide_additions?.length ? plan.slide_additions.length : undefined);

  const { verificationReport, mutatedDom } = verifyMutatedPresentationAst(updatedSession, {
    skippedNodeIds,
    skippedPicIds,
    skippedTableIds,
    skippedChartIds,
    expectedSlideCount,
  });

  if (mutatedDom) {
    for (const [, entry] of updatedSession.slideDomMap.entries()) {
      deduplicateSlideCnvPrIds(entry.slideDoc);
      updatedSession.zip.file(entry.xmlPath, serializeXml(entry.slideDoc));
    }
    const prevFormat = updatedSession.ast.source_format;
    const prevPdfName = updatedSession.ast.original_pdf_name;
    const prevOcr = updatedSession.ast.ocr_applied;
    updatedSession = await buildPresentationAstFromPptx(updatedSession.zip, updatedSession.fileName);
    updatedSession.ast.source_format = prevFormat;
    updatedSession.ast.original_pdf_name = prevPdfName;
    updatedSession.ast.ocr_applied = prevOcr;
  }

  return {
    updatedSession,
    diffRecords,
    verificationReport,
  };
}

export function verifyMutatedPresentationAst(
  session: PptxAstSession,
  context: {
    skippedNodeIds?: string[];
    skippedPicIds?: string[];
    skippedTableIds?: string[];
    skippedChartIds?: string[];
    expectedSlideCount?: number;
  } = {}
): { verificationReport: VerificationReport; mutatedDom: boolean } {
  const slideW = session.ast.slide_width_emu || 9144000;
  const slideH = session.ast.slide_height_emu || 5143500;
  const overflowWarnings: VerificationOverflowItem[] = [];
  const boxCollisions: VerificationCollisionItem[] = [];
  const repairSummary: string[] = [];
  let mutatedDom = false;

  for (const slideAst of session.ast.slides) {
    const slideEntry = session.slideDomMap.get(slideAst.slide_number);
    if (!slideEntry) continue;
    const slideDoc = slideEntry.slideDoc;

    // 1. Check <p:sp> text boxes for estimated text overflow & apply <a:normAutofit fontScale="85000"/>
    const spEls = getElementsByLocalName(slideDoc, 'sp');
    for (const sp of spEls) {
      const txBody = getFirstDirectChildByLocalName(sp, 'txBody');
      if (!txBody) continue;
      const pEls = getDirectChildrenByLocalName(txBody, 'p');
      const nonEmptyPs = pEls.filter((p) => extractParagraphText(p).trim().length > 0);
      if (nonEmptyPs.length === 0) continue;

      const spPr = getFirstDirectChildByLocalName(sp, 'spPr');
      const xfrm = spPr ? getFirstDirectChildByLocalName(spPr, 'xfrm') : null;
      const ext = xfrm ? getFirstDirectChildByLocalName(xfrm, 'ext') : null;
      const cx = ext ? parseInt(getAttr(ext, 'cx') || '0', 10) : 0;
      const cy = ext ? parseInt(getAttr(ext, 'cy') || '0', 10) : 0;
      if (cx <= 0 || cy <= 0) continue;

      const nvSpPr = getFirstDirectChildByLocalName(sp, 'nvSpPr');
      const cNvPr = nvSpPr ? getFirstDirectChildByLocalName(nvSpPr, 'cNvPr') : null;
      const shapeName = (cNvPr && getAttr(cNvPr, 'name')) || 'TextShape';

      const widthPt = cx / 12700;
      const heightPt = cy / 12700;
      let totalNeededHeightPt = 0;

      for (const pEl of nonEmptyPs) {
        const txt = extractParagraphText(pEl).trim();
        const fmt = extractParagraphFormatting(pEl);
        const fsPt = fmt.fontSizePt || 14;
        const charsPerLine = Math.max(8, Math.floor((widthPt - 12) / (fsPt * 0.54)));
        const lines = Math.max(1, Math.ceil(txt.length / charsPerLine));
        totalNeededHeightPt += lines * fsPt * 1.28 + fsPt * 0.25;
      }

      const fillRatio = Number((totalNeededHeightPt / Math.max(12, heightPt)).toFixed(2));
      if (fillRatio > 1.08) {
        let bodyPr = getFirstDirectChildByLocalName(txBody, 'bodyPr');
        let adjusted = false;
        if (bodyPr) {
          const noAuto = getFirstDirectChildByLocalName(bodyPr, 'noAutofit');
          if (noAuto) bodyPr.removeChild(noAuto);
          let normAuto = getFirstDirectChildByLocalName(bodyPr, 'normAutofit');
          if (!normAuto) {
            normAuto = slideDoc.createElementNS(DRAWINGML_NS, 'a:normAutofit');
            bodyPr.appendChild(normAuto);
            adjusted = true;
          }
          if (fillRatio > 1.2) {
            const targetScale = Math.max(65000, Math.round((100000 / fillRatio) * 0.96));
            normAuto.setAttribute('fontScale', String(targetScale));
            adjusted = true;
          }
          if (adjusted) {
            mutatedDom = true;
            repairSummary.push(
              `Enabled normAutofit on Slide ${slideAst.slide_number} "${shapeName}" (fill ${fillRatio}x).`
            );
          }
        }
        overflowWarnings.push({
          slide_number: slideAst.slide_number,
          node_id: `${slideAst.slide_number}_${shapeName}`,
          shape_name: shapeName,
          estimated_fill_ratio: fillRatio,
          auto_adjusted: adjusted,
        });
      }
    }

    // 2. Check foreground <p:pic> overlap against text/table bounding boxes on this slide & auto-shift
    const foregroundPics = slideAst.images.filter(
      (img) =>
        !(img.descr || '').startsWith('PDF Page ') &&
        !(img.descr || '').includes('Image Backdrop') &&
        !((img.w_ratio ?? 0) >= 0.85 && (img.h_ratio ?? 0) >= 0.85)
    );

    for (const fgImg of foregroundPics) {
      const picEntry = session.picMap.get(fgImg.pic_id);
      if (!picEntry || fgImg.in_group) continue;
      const picRect: EmuRect = {
        x: picEntry.x,
        y: picEntry.y,
        cx: picEntry.cx,
        cy: picEntry.cy,
      };
      if (picRect.cx <= 0 || picRect.cy <= 0) continue;

      const otherBoxes = getSlideTextBoundingBoxesEmu(
        slideDoc,
        slideW,
        slideH,
        picEntry.element
      );
      const picArea = Math.max(1, picRect.cx * picRect.cy);
      let maxOverlapRatio = 0;
      for (const box of otherBoxes) {
        const ovArea = computeOverlapArea(picRect, box, 0);
        const ratio = ovArea / picArea;
        if (ratio > maxOverlapRatio) maxOverlapRatio = ratio;
      }

      if (maxOverlapRatio > 0.12) {
        const repairedRect = resolveNonOverlappingImagePlacement(slideDoc, slideW, slideH, {
          existingRect: picRect,
          imageAspectRatio: picEntry.aspectRatio,
          avoidTextOverlap: true,
          excludeElement: picEntry.element,
        });
        const moved =
          repairedRect.x !== picRect.x ||
          repairedRect.y !== picRect.y ||
          repairedRect.cx !== picRect.cx ||
          repairedRect.cy !== picRect.cy;
        if (moved) {
          updateElementGeometryEmu(
            slideDoc,
            picEntry.element,
            repairedRect.x,
            repairedRect.y,
            repairedRect.cx,
            repairedRect.cy
          );
          mutatedDom = true;
          repairSummary.push(
            `Repositioned ${fgImg.pic_id} on Slide ${slideAst.slide_number} to clear ${Math.round(
              maxOverlapRatio * 100
            )}% overlap.`
          );
        }
        boxCollisions.push({
          slide_number: slideAst.slide_number,
          item_a: fgImg.pic_id,
          item_b: 'slide-content',
          overlap_ratio: Number(maxOverlapRatio.toFixed(2)),
          auto_repaired: moved,
        });
      }
    }
  }

  const skippedNodeIds = context.skippedNodeIds || [];
  const skippedPicIds = context.skippedPicIds || [];
  const skippedTableIds = context.skippedTableIds || [];
  const skippedChartIds = context.skippedChartIds || [];

  const slideCountMismatch =
    context.expectedSlideCount !== undefined &&
    context.expectedSlideCount > 0 &&
    session.ast.slide_count !== context.expectedSlideCount;

  const passed =
    skippedNodeIds.length === 0 &&
    skippedPicIds.length === 0 &&
    skippedTableIds.length === 0 &&
    skippedChartIds.length === 0 &&
    !slideCountMismatch &&
    !boxCollisions.some((c) => !c.auto_repaired);

  return {
    verificationReport: {
      passed,
      skipped_node_ids: skippedNodeIds,
      skipped_pic_ids: skippedPicIds,
      skipped_table_ids: skippedTableIds,
      skipped_chart_ids: skippedChartIds,
      overflow_warnings: overflowWarnings,
      box_collisions: boxCollisions,
      expected_slide_count: context.expectedSlideCount,
      actual_slide_count: session.ast.slide_count,
      repair_passes_run: mutatedDom ? 1 : 0,
      repair_summary: repairSummary,
    },
    mutatedDom,
  };
}

export interface VisionOcrSlideResult {
  text_blocks: Array<{
    text: string;
    x_ratio: number;
    y_ratio: number;
    w_ratio: number;
    h_ratio: number;
    is_title?: boolean;
    is_bold?: boolean;
    font_size_pt?: number;
  }>;
  diagram_regions?: Array<{
    label: string;
    x_ratio: number;
    y_ratio: number;
    w_ratio: number;
    h_ratio: number;
  }>;
}

/**
 * Performs browser-side Canvas perimeter inpainting of detected OCR text boxes + diagram cropping
 * for image-only .pptx presentations (`is_image_only: true`) using Gemini Vision OCR results.
 */
export async function runImageOnlyDeckOcrAndCrop(
  session: PptxAstSession,
  ocrSlideFn: (slideImageDataUrl: string, slideNumber: number) => Promise<VisionOcrSlideResult | null>,
  onProgress?: (msg: string) => void
): Promise<PptxAstSession> {
  if (
    typeof document === 'undefined' ||
    typeof Image === 'undefined' ||
    !session.ast.is_image_only
  ) {
    return session;
  }

  const slideW = session.ast.slide_width_emu || 9144000;
  const slideH = session.ast.slide_height_emu || 5143500;
  let anyChanged = false;

  for (const slideAst of session.ast.slides) {
    const bgImg = slideAst.images[0];
    const slideEntry = session.slideDomMap.get(slideAst.slide_number);
    if (!bgImg || !bgImg.data_url || !slideEntry) continue;

    onProgress?.(
      `Running Vision OCR & figure segmentation on image slide ${slideAst.slide_number}/${session.ast.slide_count}...`
    );
    const ocrResult = await ocrSlideFn(bgImg.data_url, slideAst.slide_number);
    if (!ocrResult || !Array.isArray(ocrResult.text_blocks) || ocrResult.text_blocks.length === 0) {
      continue;
    }

    const loaded = await new Promise<HTMLImageElement | null>((resolve) => {
      const img = new Image();
      img.crossOrigin = 'anonymous';
      img.onload = () => resolve(img);
      img.onerror = () => resolve(null);
      img.src = bgImg.data_url;
    });
    if (!loaded) continue;

    const w = loaded.naturalWidth || loaded.width || 1280;
    const h = loaded.naturalHeight || loaded.height || 720;
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) continue;

    ctx.drawImage(loaded, 0, 0, w, h);
    const imgData = ctx.getImageData(0, 0, w, h);

    // Crop standalone diagram/photo regions into movable foreground <p:pic> nodes BEFORE erasing text
    const croppedRegions: Array<{
      label: string;
      xRatio: number;
      yRatio: number;
      wRatio: number;
      hRatio: number;
      pngBytes: Uint8Array;
    }> = [];

    for (const reg of ocrResult.diagram_regions || []) {
      const rx = Math.max(0, Math.floor(reg.x_ratio * w));
      const ry = Math.max(0, Math.floor(reg.y_ratio * h));
      const rw = Math.min(w - rx, Math.max(32, Math.floor(reg.w_ratio * w)));
      const rh = Math.min(h - ry, Math.max(32, Math.floor(reg.h_ratio * h)));
      if (rw >= w * 0.85 && rh >= h * 0.85) continue;

      const cropCanvas = document.createElement('canvas');
      cropCanvas.width = rw;
      cropCanvas.height = rh;
      const cropCtx = cropCanvas.getContext('2d');
      if (cropCtx) {
        cropCtx.drawImage(canvas, rx, ry, rw, rh, 0, 0, rw, rh);
        const cropDataUrl = cropCanvas.toDataURL('image/png');
        const bin = atob(cropDataUrl.split(',')[1]);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        croppedRegions.push({
          label: reg.label || 'Extracted Diagram',
          xRatio: reg.x_ratio,
          yRatio: reg.y_ratio,
          wRatio: reg.w_ratio,
          hRatio: reg.h_ratio,
          pngBytes: bytes,
        });
      }
    }

    // Smooth 4-edge bilinear perimeter inpainting for OCR text boxes on background canvas
    for (const tb of ocrResult.text_blocks) {
      const x0 = Math.max(0, Math.floor(tb.x_ratio * w) - 3);
      const y0 = Math.max(0, Math.floor(tb.y_ratio * h) - 3);
      const x1 = Math.min(w - 1, Math.ceil((tb.x_ratio + tb.w_ratio) * w) + 3);
      const y1 = Math.min(h - 1, Math.ceil((tb.y_ratio + tb.h_ratio) * h) + 3);
      const bw = Math.max(1, x1 - x0);
      const bh = Math.max(1, y1 - y0);

      for (let py = y0; py <= y1; py++) {
        const ty = (py - y0) / bh;
        const leftIdx = (py * w + Math.max(0, x0 - 2)) * 4;
        const rightIdx = (py * w + Math.min(w - 1, x1 + 2)) * 4;
        for (let px = x0; px <= x1; px++) {
          const tx = (px - x0) / bw;
          const topIdx = (Math.max(0, y0 - 2) * w + px) * 4;
          const botIdx = (Math.min(h - 1, y1 + 2) * w + px) * 4;

          const rH = imgData.data[leftIdx] * (1 - tx) + imgData.data[rightIdx] * tx;
          const gH = imgData.data[leftIdx + 1] * (1 - tx) + imgData.data[rightIdx + 1] * tx;
          const bH = imgData.data[leftIdx + 2] * (1 - tx) + imgData.data[rightIdx + 2] * tx;

          const rV = imgData.data[topIdx] * (1 - ty) + imgData.data[botIdx] * ty;
          const gV = imgData.data[topIdx + 1] * (1 - ty) + imgData.data[botIdx + 1] * ty;
          const bV = imgData.data[topIdx + 2] * (1 - ty) + imgData.data[botIdx + 2] * ty;

          const destIdx = (py * w + px) * 4;
          imgData.data[destIdx] = Math.round((rH + rV) * 0.5);
          imgData.data[destIdx + 1] = Math.round((gH + gV) * 0.5);
          imgData.data[destIdx + 2] = Math.round((bH + bV) * 0.5);
        }
      }
    }
    ctx.putImageData(imgData, 0, 0);

    // Write cleaned backdrop image back into PPTX media
    if (bgImg.media_path) {
      const cleanedDataUrl = canvas.toDataURL('image/png');
      const cleanedBin = atob(cleanedDataUrl.split(',')[1]);
      const cleanedBytes = new Uint8Array(cleanedBin.length);
      for (let i = 0; i < cleanedBin.length; i++) cleanedBytes[i] = cleanedBin.charCodeAt(i);
      session.zip.file(bgImg.media_path, cleanedBytes);
    }

    // Replace synthesized fallback text shapes with real OCR-extracted <p:sp> shapes
    const slideDoc = slideEntry.slideDoc;
    const spTree = getElementsByLocalName(slideDoc, 'spTree')[0];
    if (spTree) {
      for (const oldSp of getDirectChildrenByLocalName(spTree, 'sp')) {
        spTree.removeChild(oldSp);
      }

      for (let bIdx = 0; bIdx < ocrResult.text_blocks.length; bIdx++) {
        const tb = ocrResult.text_blocks[bIdx];
        const spId = allocateUniqueCnvPrId(slideDoc, 100 + bIdx);
        const xEmu = Math.max(0, Math.round(tb.x_ratio * slideW));
        const yEmu = Math.max(0, Math.round(tb.y_ratio * slideH));
        const cxEmu = Math.max(250000, Math.round(tb.w_ratio * slideW));
        const cyEmu = Math.max(180000, Math.round(tb.h_ratio * slideH));
        const fsHundredths = Math.max(900, Math.round((tb.font_size_pt || (tb.is_title ? 24 : 15)) * 100));
        const spXml = `
          <p:sp xmlns:p="${PRESENTATIONML_NS}" xmlns:a="${DRAWINGML_NS}">
            <p:nvSpPr>
              <p:cNvPr id="${spId}" name="${tb.is_title ? 'OCR Title' : `OCR Text ${bIdx + 1}`}"/>
              <p:cNvSpPr txBox="1"/>
              <p:nvPr>${tb.is_title ? '<p:ph type="title"/>' : ''}</p:nvPr>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm><a:off x="${xEmu}" y="${yEmu}"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              <a:noFill/>
            </p:spPr>
            <p:txBody>
              <a:bodyPr wrap="square" lIns="36000" tIns="18000" rIns="36000" bIns="18000"><a:normAutofit/></a:bodyPr>
              <a:lstStyle/>
              <a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="${fsHundredths}"${
                tb.is_bold || tb.is_title ? ' b="1"' : ''
              }><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t/></a:r></a:p>
            </p:txBody>
          </p:sp>
        `.trim();
        const impSp = slideDoc.importNode(parseXml(spXml).documentElement, true);
        const pEl = getElementsByLocalName(impSp, 'p')[0];
        if (pEl) {
          updateParagraphElementText(slideDoc, pEl, tb.text, Boolean(tb.is_bold || tb.is_title), slideEntry.relsDoc);
        }
        spTree.appendChild(impSp);
      }

      // Attach cropped figure <p:pic> nodes
      for (let fIdx = 0; fIdx < croppedRegions.length; fIdx++) {
        const fig = croppedRegions[fIdx];
        const figName = `ocr_fig_s${slideAst.slide_number}_${fIdx + 1}.png`;
        session.zip.file(`ppt/media/${figName}`, fig.pngBytes);
        ensurePngContentTypeRegistered(session.contentTypesDoc);

        const figRelId = `rIdOcrFig_${slideAst.slide_number}_${fIdx + 1}`;
        const relsRoot =
          getElementsByLocalName(slideEntry.relsDoc, 'Relationships')[0] ||
          slideEntry.relsDoc.documentElement;
        if (relsRoot) {
          const relEl = slideEntry.relsDoc.createElementNS(PKG_REL_NS, 'Relationship');
          relEl.setAttribute('Id', figRelId);
          relEl.setAttribute(
            'Type',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
          );
          relEl.setAttribute('Target', `../media/${figName}`);
          relsRoot.appendChild(relEl);
        }

        insertNewPicIntoSlideDom(
          slideDoc,
          figRelId,
          fig.label,
          Math.max(300000, Math.round(fig.wRatio * slideW)),
          Math.max(300000, Math.round(fig.hRatio * slideH)),
          Math.max(0, Math.round(fig.xRatio * slideW)),
          Math.max(0, Math.round(fig.yRatio * slideH))
        );
      }

      deduplicateSlideCnvPrIds(slideDoc);
      session.zip.file(slideEntry.xmlPath, serializeXml(slideDoc));
      session.zip.file(slideEntry.relsPath, serializeXml(slideEntry.relsDoc));
      anyChanged = true;
    }
  }

  if (!anyChanged) {
    return session;
  }

  if (session.contentTypesDoc) {
    session.zip.file('[Content_Types].xml', serializeXml(session.contentTypesDoc));
  }

  const reindexed = await buildPresentationAstFromPptx(session.zip, session.fileName);
  reindexed.ast.source_format = 'image-pptx';
  reindexed.ast.is_image_only = true;
  reindexed.ast.ocr_applied = true;
  return reindexed;
}

export async function exportPptxSessionToBlob(session: PptxAstSession): Promise<Blob> {
  return session.zip.generateAsync({
    type: 'blob',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType:
      'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  });
}

export async function exportPptxSessionToUint8Array(
  session: PptxAstSession
): Promise<Uint8Array> {
  return session.zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
