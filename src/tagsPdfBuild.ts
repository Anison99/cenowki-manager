import { PDFDocument } from 'pdf-lib';
import fontkit from '@pdf-lib/fontkit';
import type ExcelJS from 'exceljs';
import regularUrl from './assets/fonts/LiberationSans-Regular.ttf?url';
import boldUrl from './assets/fonts/LiberationSans-Bold.ttf?url';
import { readTemplate, type TagItem, type TagKind, type TplBlock } from './tagTemplate';
import { renderTagsPdf } from './tagsPdf';

/** Buduje PDF z cenówkami. Czcionka Liberation Sans (zamiennik Arial, licencja SIL OFL) obsługuje polskie znaki. */
export async function buildTagsPdf(book: ExcelJS.Workbook, items: TagItem[]): Promise<Uint8Array> {
  const pdf = await PDFDocument.create();
  pdf.registerFontkit(fontkit);
  pdf.setTitle('Cenówki');
  pdf.setCreator('Cenówki Manager');
  const [reg, bold] = await Promise.all([regularUrl, boldUrl].map((u) => fetch(u).then((r) => r.arrayBuffer())));
  const fonts = { regular: await pdf.embedFont(reg, { subset: true }), bold: await pdf.embedFont(bold, { subset: true }) };
  const tpls: Partial<Record<TagKind, TplBlock>> = {};
  (['std', 'promo'] as TagKind[]).forEach((k) => {
    if (items.some((i) => i.kind === k)) tpls[k] = readTemplate(book, k);
  });
  renderTagsPdf(pdf, fonts, tpls, items);
  if (!pdf.getPageCount()) throw new Error('Brak cenówek do zapisania.');
  return pdf.save();
}
