import JSZip from 'jszip';
import { DOMParser as XmlDomParser } from '@xmldom/xmldom';
import { ReferenceDocumentItem } from '../types/pptxAst';

const MAX_EXTRACTED_CHARS = 18000;

function parseXmlDoc(xmlStr: string): Document {
  if (typeof window !== 'undefined' && typeof window.DOMParser !== 'undefined') {
    return new window.DOMParser().parseFromString(xmlStr, 'application/xml');
  }
  return new XmlDomParser().parseFromString(xmlStr, 'application/xml') as unknown as Document;
}

function getElementsByLocal(root: Document | Element, localName: string): Element[] {
  const results: Element[] = [];
  const walk = (node: Node) => {
    if (node.nodeType === 1) {
      const el = node as Element;
      const local = el.localName || el.tagName?.split(':').pop() || '';
      if (local === localName) results.push(el);
      if (el.childNodes) {
        for (let i = 0; i < el.childNodes.length; i++) walk(el.childNodes[i]);
      }
    }
  };
  if (root.childNodes) {
    for (let i = 0; i < root.childNodes.length; i++) walk(root.childNodes[i]);
  }
  return results;
}

function truncateCleanly(text: string, limit = MAX_EXTRACTED_CHARS): string {
  const normalized = text.replace(/\r\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
  if (normalized.length <= limit) return normalized;
  return `${normalized.slice(0, limit)}\n...[truncated ${normalized.length - limit} chars]`;
}

async function parseDocxBytes(buffer: ArrayBuffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const docFile = zip.file('word/document.xml');
  if (!docFile) throw new Error('Invalid .docx file: missing word/document.xml');
  const xmlStr = await docFile.async('string');
  const doc = parseXmlDoc(xmlStr);

  const lines: string[] = [];
  const bodyEls = getElementsByLocal(doc, 'body');
  const root = bodyEls[0] || doc.documentElement;
  if (!root) return '';

  for (let i = 0; i < root.childNodes.length; i++) {
    const child = root.childNodes[i];
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    const local = el.localName || el.tagName?.split(':').pop() || '';
    if (local === 'p') {
      const text = getElementsByLocal(el, 't')
        .map((t) => t.textContent || '')
        .join('')
        .trim();
      if (text) lines.push(text);
    } else if (local === 'tbl') {
      const rows = getElementsByLocal(el, 'tr');
      for (const row of rows) {
        const cells = getElementsByLocal(row, 'tc').map((tc) =>
          getElementsByLocal(tc, 't')
            .map((t) => t.textContent || '')
            .join('')
            .replace(/\s+/g, ' ')
            .trim()
        );
        if (cells.some(Boolean)) {
          lines.push(`| ${cells.join(' | ')} |`);
        }
      }
    }
  }
  return lines.join('\n');
}

function columnLettersToIndex(colRef: string): number {
  const letters = colRef.replace(/[^A-Z]/gi, '').toUpperCase();
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return Math.max(0, idx - 1);
}

async function parseXlsxBytes(buffer: ArrayBuffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const sharedStrings: string[] = [];
  const ssFile = zip.file('xl/sharedStrings.xml');
  if (ssFile) {
    const ssDoc = parseXmlDoc(await ssFile.async('string'));
    const siEls = getElementsByLocal(ssDoc, 'si');
    for (const si of siEls) {
      const text = getElementsByLocal(si, 't')
        .map((t) => t.textContent || '')
        .join('');
      sharedStrings.push(text);
    }
  }

  const sheetPaths = Object.keys(zip.files)
    .filter((p) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(p))
    .sort()
    .slice(0, 4);

  const output: string[] = [];
  for (const sPath of sheetPaths) {
    const sFile = zip.file(sPath);
    if (!sFile) continue;
    const sDoc = parseXmlDoc(await sFile.async('string'));
    const rowEls = getElementsByLocal(sDoc, 'row').slice(0, 60);
    output.push(`### ${sPath.replace('xl/worksheets/', '')}`);
    for (const rEl of rowEls) {
      const cells = getElementsByLocal(rEl, 'c');
      const rowValues: string[] = [];
      for (const cEl of cells) {
        const ref = cEl.getAttribute('r') || '';
        const colIdx = ref ? columnLettersToIndex(ref) : rowValues.length;
        const cellType = cEl.getAttribute('t') || '';
        const vEl = getElementsByLocal(cEl, 'v')[0];
        const isEl = getElementsByLocal(cEl, 'is')[0];
        let val = '';
        if (cellType === 's' && vEl?.textContent) {
          val = sharedStrings[parseInt(vEl.textContent, 10)] ?? '';
        } else if (cellType === 'inlineStr' && isEl) {
          val = getElementsByLocal(isEl, 't')
            .map((t) => t.textContent || '')
            .join('');
        } else if (vEl?.textContent) {
          val = vEl.textContent;
        }
        while (rowValues.length < colIdx) rowValues.push('');
        rowValues[colIdx] = val.replace(/\s+/g, ' ').trim();
      }
      if (rowValues.some(Boolean)) {
        output.push(`| ${rowValues.join(' | ')} |`);
      }
    }
  }
  return output.join('\n');
}

function parseCsvText(csvRaw: string): string {
  const lines = csvRaw
    .replace(/\r\n/g, '\n')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean)
    .slice(0, 80);
  return lines.map((line) => `| ${line.split(',').map((c) => c.trim()).join(' | ')} |`).join('\n');
}

async function parsePdfTextBytes(buffer: ArrayBuffer): Promise<string> {
  const pdfjsLib: any = await import('pdfjs-dist');
  try {
    const workerMod: any = await import('pdfjs-dist/build/pdf.worker.min.mjs?url');
    if (pdfjsLib.GlobalWorkerOptions && workerMod?.default) {
      pdfjsLib.GlobalWorkerOptions.workerSrc = workerMod.default;
    }
  } catch {
    // Worker optional fallback
  }
  const task = pdfjsLib.getDocument({
    data: new Uint8Array(buffer.slice(0)),
    useSystemFonts: true,
    isEvalSupported: false,
  });
  const pdfDoc = await task.promise;
  const pageTexts: string[] = [];
  const maxPages = Math.min(pdfDoc.numPages, 30);
  for (let i = 1; i <= maxPages; i++) {
    const page = await pdfDoc.getPage(i);
    const tc = await page.getTextContent();
    const str = (tc.items || [])
      .map((item: any) => String(item.str || '').trim())
      .filter(Boolean)
      .join(' ');
    if (str) pageTexts.push(`[Page ${i}] ${str}`);
  }
  return pageTexts.join('\n\n');
}

export async function parseReferenceDocumentFile(file: File): Promise<ReferenceDocumentItem> {
  const lower = file.name.toLowerCase();
  let type: ReferenceDocumentItem['type'] = 'text';
  let rawText = '';

  if (lower.endsWith('.docx')) {
    type = 'docx';
    rawText = await parseDocxBytes(await file.arrayBuffer());
  } else if (lower.endsWith('.xlsx')) {
    type = 'xlsx';
    rawText = await parseXlsxBytes(await file.arrayBuffer());
  } else if (lower.endsWith('.csv')) {
    type = 'csv';
    rawText = parseCsvText(await file.text());
  } else if (lower.endsWith('.pdf') || file.type === 'application/pdf') {
    type = 'pdf';
    rawText = await parsePdfTextBytes(await file.arrayBuffer());
  } else {
    type = 'text';
    rawText = await file.text();
  }

  const summaryText = truncateCleanly(rawText);
  return {
    id: `refdoc_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    name: file.name,
    type,
    summaryText,
    charCount: summaryText.length,
  };
}
