import { PDFDocument, PDFFont, PDFPage, rgb } from 'pdf-lib';
import {
  BLOCK_PITCH, BLOCK_ROWS, MARGIN_LEFT_IN, MARGIN_TOP_IN, PAGE_H, PAGE_W, TAG_COLS, TAG_STEP, TEMPLATE_SCALE,
  blocksPerPage, formatValue, valuesFor,
  type TagItem, type TagKind, type TplBlock, type TplCell,
} from './tagTemplate';

export type PdfFonts = { regular: PDFFont; bold: PDFFont };

const S = TEMPLATE_SCALE;
const toRgb = (h: string | null, fallback = '#000000') => {
  const s = (h ?? fallback).replace('#', '');
  return rgb(parseInt(s.slice(0, 2), 16) / 255, parseInt(s.slice(2, 4), 16) / 255, parseInt(s.slice(4, 6), 16) / 255);
};

function wrapLines(text: string, font: PDFFont, size: number, maxW: number): string[] {
  const out: string[] = [];
  for (const para of text.split('\n')) {
    let line = '';
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const test = line ? `${line} ${word}` : word;
      if (line && font.widthOfTextAtSize(test, size) > maxW) {
        out.push(line);
        line = word;
      } else line = test;
    }
    out.push(line);
  }
  return out;
}

/** Dodaje do dokumentu strony z cenówkami jednego rodzaju. */
function drawKind(pdf: PDFDocument, fonts: PdfFonts, tpl: TplBlock, kind: TagKind, items: TagItem[]) {
  const tags = items.flatMap((it) => Array.from({ length: Math.max(1, it.copies) }, () => it.product));
  if (!tags.length) return;

  const colX = [0];
  tpl.colW.forEach((w) => colX.push(colX[colX.length - 1] + w));
  const rowY = [0];
  tpl.rowH.forEach((h) => rowY.push(rowY[rowY.length - 1] + h));
  const pitch = rowY[BLOCK_PITCH];
  const L = MARGIN_LEFT_IN * 72;
  const T = MARGIN_TOP_IN * 72;
  const perPage = blocksPerPage(tpl) * 2;

  const mergeAt = (r: number, c: number) => tpl.merges.find((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
  const cellAt = (r: number, c: number) => tpl.cells.find((x) => x.r === r && x.c === c)!;

  let page: PDFPage | null = null;
  tags.forEach((p, i) => {
    const j = i % perPage;
    if (j === 0) page = pdf.addPage([PAGE_W, PAGE_H]);
    const pg = page!;
    const side = (j % 2) as 0 | 1;
    const block = Math.floor(j / 2);
    const c0 = 1 + side * TAG_STEP;
    const c1 = c0 + TAG_COLS - 1;
    const values = valuesFor(kind, p, side);

    // współrzędne (od lewego górnego rogu strony, w pt)
    const X = (c: number) => L + colX[c - 1] * S;
    const Y = (r: number) => T + block * pitch * S + rowY[r - 1] * S;
    const rect = (r1: number, cA: number, r2: number, cB: number) => ({ x: X(cA), yTop: Y(r1), w: X(cB + 1) - X(cA), h: Y(r2 + 1) - Y(r1) });
    const line = (x1: number, y1: number, x2: number, y2: number, wPt: number) =>
      pg.drawLine({ start: { x: x1, y: PAGE_H - y1 }, end: { x: x2, y: PAGE_H - y2 }, thickness: Math.max(0.3, wPt * S), color: rgb(0, 0, 0) });

    // 1) wypełnienia (na poziomie scalonych obszarów)
    for (let r = 1; r <= BLOCK_ROWS; r++) {
      for (let c = c0; c <= c1; c++) {
        const m = mergeAt(r, c);
        if (m && (m.r1 !== r || m.c1 !== c)) continue;
        const cell = cellAt(r, c);
        if (!cell.fill) continue;
        const b = m ? rect(m.r1, m.c1, m.r2, m.c2) : rect(r, c, r, c);
        pg.drawRectangle({ x: b.x, y: PAGE_H - b.yTop - b.h, width: b.w, height: b.h, color: toRgb(cell.fill) });
      }
    }
    // 2) obramowania (tylko zewnętrzne krawędzie scalonych obszarów)
    for (let r = 1; r <= BLOCK_ROWS; r++) {
      for (let c = c0; c <= c1; c++) {
        const cell = cellAt(r, c);
        const m = mergeAt(r, c);
        const b = rect(r, c, r, c);
        if (cell.bL && (!m || c === m.c1)) line(b.x, b.yTop, b.x, b.yTop + b.h, cell.bL);
        if (cell.bR && (!m || c === m.c2)) line(b.x + b.w, b.yTop, b.x + b.w, b.yTop + b.h, cell.bR);
        if (cell.bT && (!m || r === m.r1)) line(b.x, b.yTop, b.x + b.w, b.yTop, cell.bT);
        if (cell.bB && (!m || r === m.r2)) line(b.x, b.yTop + b.h, b.x + b.w, b.yTop + b.h, cell.bB);
      }
    }
    // 3) teksty
    for (let r = 1; r <= BLOCK_ROWS; r++) {
      for (let c = c0; c <= c1; c++) {
        const m = mergeAt(r, c);
        if (m && (m.r1 !== r || m.c1 !== c)) continue;
        const cell: TplCell = cellAt(r, c);
        const raw = values.get(`${r}:${c}`) ?? cell.text;
        if (raw === null || raw === undefined || raw === '') continue;
        const isNum = typeof raw === 'number';
        const text = formatValue(raw, cell.numFmt).trim();
        if (!text) continue;
        const b = m ? rect(m.r1, m.c1, m.r2, m.c2) : rect(r, c, r, c);
        drawText(pg, fonts, cell, text, isNum, b);
      }
    }
  });
}

function drawText(pg: PDFPage, fonts: PdfFonts, cell: TplCell, text: string, isNum: boolean, b: { x: number; yTop: number; w: number; h: number }) {
  const font = cell.bold ? fonts.bold : fonts.regular;
  const pad = 1.2;
  const maxW = Math.max(1, b.w - pad * 2);
  let size = cell.size * S;
  const minSize = size * 0.5;
  let lines: string[] = [];
  for (let guard = 0; guard < 20; guard++) {
    lines = cell.wrap || text.includes('\n') ? wrapLines(text, font, size, maxW) : [text];
    const widest = Math.max(...lines.map((l) => font.widthOfTextAtSize(l, size)));
    const tall = lines.length * size * 1.15 > b.h + 0.5;
    if ((widest <= maxW && !tall) || size <= minSize) break;
    size *= 0.92;
  }
  const lineH = size * 1.15;
  const total = lines.length * lineH;
  const top =
    cell.v === 'top' ? b.yTop + pad : cell.v === 'center' || cell.v === 'middle' ? b.yTop + (b.h - total) / 2 : b.yTop + b.h - total - pad;
  const color = toRgb(cell.color);
  const h = cell.h === 'general' ? (isNum ? 'right' : 'left') : cell.h;
  lines.forEach((ln, i) => {
    const w = font.widthOfTextAtSize(ln, size);
    const x = h === 'center' ? b.x + (b.w - w) / 2 : h === 'right' ? b.x + b.w - w - pad : b.x + pad;
    const baseline = top + i * lineH + size * 0.92;
    pg.drawText(ln, { x, y: PAGE_H - baseline, size, font, color });
  });
}

export function renderTagsPdf(pdf: PDFDocument, fonts: PdfFonts, tpls: Partial<Record<TagKind, TplBlock>>, items: TagItem[]) {
  (['std', 'promo'] as TagKind[]).forEach((kind) => {
    const tpl = tpls[kind];
    const subset = items.filter((i) => i.kind === kind);
    if (tpl && subset.length) drawKind(pdf, fonts, tpl, kind, subset);
  });
}
