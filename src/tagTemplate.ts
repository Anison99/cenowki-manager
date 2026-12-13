import type ExcelJS from 'exceljs';

/**
 * Szablony cenówek pochodzą z samego skoroszytu Excel:
 *  - standardowa  → pierwszy blok (wiersze 1–11) arkusza OSHEE
 *  - promocyjna   → pierwszy blok (wiersze 1–11) arkusza PROMO
 * Jeśli zmienisz wygląd bloku w Excelu, zmieni się też wygenerowany plik.
 */
export type TagKind = 'std' | 'promo';

export type TagProduct = {
  indeks: string;
  nazwa: string;
  detal: number | string;
  pierwotna: number | string;
  pojemnosc: number | string;
  jednostka: string;
  skonto?: string;
};
export type TagItem = { product: TagProduct; kind: TagKind; copies: number };

export const KIND_LABEL: Record<TagKind, string> = { std: 'Standardowa', promo: 'Promocyjna' };
export const TEMPLATE_SHEET: Record<TagKind, string> = { std: 'OSHEE', promo: 'PROMO' };
export const OUTPUT_SHEET: Record<TagKind, string> = { std: 'Cenówki', promo: 'Promocje' };

export const BLOCK_ROWS = 11; // wysokość jednej cenówki (wiersze)
export const BLOCK_PITCH = 13; // odstęp między blokami (wiersze)
export const TAG_COLS = 5; // szerokość cenówki (kolumny A–E)
export const TAG_STEP = 6; // przesunięcie prawej cenówki (G–K)
export const TEMPLATE_SCALE = 0.6; // skala wydruku z szablonu (60%)
export const PAGE_W = 595.28; // A4, pt
export const PAGE_H = 841.89;
export const MARGIN_LEFT_IN = 0.7083;
export const MARGIN_TOP_IN = 0.5;

const DEFAULT_COL_W = 8.71;
const DEFAULT_ROW_H = 12.75;

/** Położenie pól [wiersz, kolumna] w lewej cenówce (dla prawej kolumna + TAG_STEP). */
type Pos = [number, number];
export const FIELDS: Record<TagKind, Record<string, Pos>> = {
  std: { ref: [1, 3], price: [4, 2], name: [7, 1], unit: [10, 3], unitTxt: [10, 4] },
  promo: { ref: [1, 3], old: [3, 2], price: [5, 2], name: [8, 1], unit: [10, 4], unitTxt: [10, 5], low: [11, 4] },
};

export type Merge = { r1: number; c1: number; r2: number; c2: number };
export type TplCell = {
  r: number;
  c: number;
  text: string | null;
  numFmt: string;
  size: number;
  bold: boolean;
  color: string | null; // #rrggbb
  h: string;
  v: string;
  wrap: boolean;
  fill: string | null; // #rrggbb
  bT: number; // szerokość linii w pt (0 = brak)
  bB: number;
  bL: number;
  bR: number;
};
export type TplBlock = {
  kind: TagKind;
  colW: number[]; // 11 szerokości kolumn, pt
  rowH: number[]; // 13 wysokości wierszy, pt
  cells: TplCell[];
  merges: Merge[];
};

const num = (v: number | string): number | null => {
  if (v === '' || v === null || v === undefined) return null;
  const n = typeof v === 'number' ? v : Number(String(v).replace(',', '.'));
  return Number.isFinite(n) ? n : null;
};

/** Domyślny rodzaj cenówki: promocyjna, gdy w kolumnie „skonto” jest „promo”. */
export function defaultKind(p: TagProduct): TagKind {
  if (p.skonto !== undefined && p.skonto.trim() !== '') return /promo/i.test(p.skonto) ? 'promo' : 'std';
  const d = num(p.detal);
  const o = num(p.pierwotna);
  return d !== null && o !== null && o > d ? 'promo' : 'std';
}

export function fieldValues(kind: TagKind, p: TagProduct): Record<string, string | number | null> {
  const detal = num(p.detal);
  const pier = num(p.pierwotna) ?? detal;
  const poj = num(p.pojemnosc);
  const unit = detal !== null && poj !== null && poj !== 0 ? detal / poj : null;
  const base = { ref: p.indeks, price: detal, name: p.nazwa, unit, unitTxt: p.jednostka.trim() };
  return kind === 'promo' ? { ...base, old: pier, low: pier } : base;
}

/** Wartości do wstawienia w cenówce: klucz „wiersz:kolumna” (kolumna bezwzględna 1–11). */
export function valuesFor(kind: TagKind, p: TagProduct, side: 0 | 1): Map<string, string | number> {
  const out = new Map<string, string | number>();
  const vals = fieldValues(kind, p);
  for (const [key, [r, c]] of Object.entries(FIELDS[kind])) {
    const v = vals[key];
    if (v === null || v === undefined || v === '') continue;
    out.set(`${r}:${c + side * TAG_STEP}`, v);
  }
  return out;
}

export function formatValue(v: string | number, numFmt: string): string {
  if (typeof v !== 'number') return v;
  const m = /0\.(0+)/.exec(numFmt);
  const dec = m ? m[1].length : 2;
  return v.toFixed(dec).replace('.', ',');
}

export const blockPitchPt = (t: TplBlock) => t.rowH.reduce((a, b) => a + b, 0);
export const tagHeightPt = (t: TplBlock) => t.rowH.slice(0, BLOCK_ROWS).reduce((a, b) => a + b, 0);

/** Ile bloków (po 2 cenówki) mieści się na stronie A4 przy skali szablonu. */
export function blocksPerPage(t: TplBlock): number {
  const S = TEMPLATE_SCALE;
  const usable = PAGE_H - MARGIN_TOP_IN * 72 * 2;
  const gap = blockPitchPt(t) - tagHeightPt(t);
  return Math.max(1, Math.floor((usable + gap * S) / (blockPitchPt(t) * S)));
}

/* ------------------------------ odczyt z Excela ------------------------------ */

const colPx = (w: number) => Math.trunc(w * 7 + 5);
const BORDER_W: Record<string, number> = { hair: 0.4, thin: 0.75, dotted: 0.75, dashed: 0.75, medium: 1.5, thick: 2.25, double: 2.25 };

function colNum(s: string): number {
  let n = 0;
  for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}
function parseRange(a: string): Merge | null {
  const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(a);
  return m ? { c1: colNum(m[1]), r1: +m[2], c2: colNum(m[3]), r2: +m[4] } : null;
}
function cellText(v: ExcelJS.CellValue): string | null {
  if (v === null || v === undefined) return null;
  if (typeof v === 'string') return v;
  if (typeof v === 'number' || typeof v === 'boolean') return String(v);
  if (typeof v === 'object') {
    const o = v as unknown as Record<string, unknown>;
    if (Array.isArray(o.richText)) return (o.richText as { text: string }[]).map((t) => t.text).join('');
    if ('formula' in o || 'sharedFormula' in o) return null; // wynik formuły podstawiamy własnymi danymi
    if (typeof o.text === 'string') return o.text;
  }
  return null;
}
const hex = (argb?: string) => (argb && argb.length >= 6 ? '#' + argb.slice(-6) : null);

export function readTemplate(book: ExcelJS.Workbook, kind: TagKind): TplBlock {
  const ws = book.getWorksheet(TEMPLATE_SHEET[kind]);
  if (!ws) throw new Error(`W pliku nie znaleziono arkusza szablonu „${TEMPLATE_SHEET[kind]}”.`);
  const colW = Array.from({ length: 11 }, (_, i) => colPx(ws.getColumn(i + 1).width ?? DEFAULT_COL_W) * 0.75);
  const rowH = Array.from({ length: BLOCK_PITCH }, (_, i) => ws.getRow(i + 1).height ?? DEFAULT_ROW_H);
  const rawMerges = ((ws.model as unknown as { merges?: string[] }).merges ?? [])
    .map(parseRange)
    .filter((m): m is Merge => !!m && m.r1 <= BLOCK_ROWS && m.c1 <= 11);
  const cells: TplCell[] = [];
  for (let r = 1; r <= BLOCK_ROWS; r++) {
    for (let c = 1; c <= 11; c++) {
      const cell = ws.getCell(r, c);
      const b = cell.border ?? {};
      const fill = cell.fill as ExcelJS.FillPattern | undefined;
      cells.push({
        r,
        c,
        text: cellText(cell.value),
        numFmt: cell.numFmt ?? 'General',
        size: cell.font?.size ?? 11,
        bold: !!cell.font?.bold,
        color: hex(cell.font?.color?.argb),
        h: cell.alignment?.horizontal ?? 'general',
        v: cell.alignment?.vertical ?? 'bottom',
        wrap: !!cell.alignment?.wrapText,
        fill: fill && fill.type === 'pattern' && fill.pattern === 'solid' ? hex((fill.fgColor as { argb?: string } | undefined)?.argb) : null,
        bT: b.top?.style ? BORDER_W[b.top.style] ?? 0.75 : 0,
        bB: b.bottom?.style ? BORDER_W[b.bottom.style] ?? 0.75 : 0,
        bL: b.left?.style ? BORDER_W[b.left.style] ?? 0.75 : 0,
        bR: b.right?.style ? BORDER_W[b.right.style] ?? 0.75 : 0,
      });
    }
  }
  return { kind, colW, rowH, cells, merges: rawMerges };
}
