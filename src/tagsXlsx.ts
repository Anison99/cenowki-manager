import ExcelJS from 'exceljs';
import {
  BLOCK_PITCH, BLOCK_ROWS, MARGIN_LEFT_IN, MARGIN_TOP_IN, OUTPUT_SHEET, TAG_COLS, TAG_STEP, TEMPLATE_SCALE, TEMPLATE_SHEET,
  blocksPerPage, readTemplate, valuesFor,
  type TagItem, type TagKind,
} from './tagTemplate';

/**
 * Tworzy NOWY skoroszyt z cenówkami (baza danych nie jest ruszana).
 * Wygląd bloku (szerokości kolumn, wysokości wierszy, scalenia, czcionki, ramki)
 * jest kopiowany 1:1 z arkusza szablonu we wczytanym pliku Excel.
 */
export async function buildTagsWorkbook(book: ExcelJS.Workbook, items: TagItem[]): Promise<ArrayBuffer> {
  const out = new ExcelJS.Workbook();
  out.creator = 'Cenówki Manager';
  out.created = new Date();

  (['std', 'promo'] as TagKind[]).forEach((kind) => {
    const subset = items.filter((i) => i.kind === kind);
    if (!subset.length) return;
    const src = book.getWorksheet(TEMPLATE_SHEET[kind]);
    if (!src) throw new Error(`W pliku nie znaleziono arkusza szablonu „${TEMPLATE_SHEET[kind]}”.`);
    const tpl = readTemplate(book, kind);
    const tags = subset.flatMap((it) => Array.from({ length: Math.max(1, it.copies) }, () => it.product));

    const ws = out.addWorksheet(OUTPUT_SHEET[kind], {
      pageSetup: {
        paperSize: 9,
        orientation: 'portrait',
        scale: Math.round(TEMPLATE_SCALE * 100),
        margins: { left: MARGIN_LEFT_IN, right: MARGIN_LEFT_IN, top: MARGIN_TOP_IN, bottom: MARGIN_TOP_IN, header: 0.3, footer: 0.3 },
      },
      views: [{ showGridLines: false }],
    });

    // szerokości kolumn jak w szablonie
    for (let c = 1; c <= 11; c++) {
      const w = src.getColumn(c).width;
      if (w) ws.getColumn(c).width = w;
    }

    const blocks = Math.ceil(tags.length / 2);
    const perPage = blocksPerPage(tpl);
    for (let b = 0; b < blocks; b++) {
      const off = b * BLOCK_PITCH;
      // wysokości wierszy
      for (let r = 1; r <= BLOCK_PITCH; r++) {
        const h = src.getRow(r).height;
        if (h) ws.getRow(off + r).height = h;
      }
      // przerwa strony po pełnej stronie
      if ((b + 1) % perPage === 0 && b + 1 < blocks) (ws.getRow(off + BLOCK_PITCH) as unknown as { addPageBreak: () => void }).addPageBreak();

      for (const side of [0, 1] as const) {
        const p = tags[b * 2 + side];
        if (!p) continue;
        const cOff = side * TAG_STEP;
        // 1) scalenia
        tpl.merges
          .filter((m) => m.c1 >= 1 + cOff && m.c2 <= TAG_COLS + cOff)
          .forEach((m) => ws.mergeCells(off + m.r1, m.c1, off + m.r2, m.c2));
        // 2) style (po scaleniu, żeby ramki komórek podrzędnych nie zostały nadpisane)
        const values = valuesFor(kind, p, side);
        for (let r = 1; r <= BLOCK_ROWS; r++) {
          for (let c = 1 + cOff; c <= TAG_COLS + cOff; c++) {
            const s = src.getCell(r, c);
            const d = ws.getCell(off + r, c);
            d.style = JSON.parse(JSON.stringify(s.style ?? {}));
            const tc = tpl.cells.find((x) => x.r === r && x.c === c)!;
            const v = values.get(`${r}:${c}`) ?? tc.text;
            const isSlave = tpl.merges.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2 && !(r === m.r1 && c === m.c1));
            if (!isSlave && v !== null && v !== undefined && v !== '') d.value = v;
          }
        }
      }
    }
  });

  if (!out.worksheets.length) throw new Error('Brak cenówek do zapisania.');
  return (await out.xlsx.writeBuffer()) as ArrayBuffer;
}
