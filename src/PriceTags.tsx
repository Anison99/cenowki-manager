import { useMemo, useState } from 'react';
import type ExcelJS from 'exceljs';
import { Archive, Download, FileSpreadsheet, FileText, Trash2 } from 'lucide-react';
import { KIND_LABEL, defaultKind, type TagItem, type TagKind, type TagProduct } from './tagTemplate';
import { buildTagsWorkbook } from './tagsXlsx';
import { buildTagsPdf } from './tagsPdfBuild';
import './tags.css';

type Props = {
  products: (TagProduct & { typ: string })[];
  selected: number[];
  book: ExcelJS.Workbook | null;
  notice: string;
  setNotice: (s: string) => void;
  onBack: () => void;
};

const money = (v: number | string) => {
  const n = typeof v === 'number' ? v : Number(String(v).replace(',', '.'));
  return v === '' || !Number.isFinite(n) ? '—' : n.toFixed(2).replace('.', ',') + ' zł';
};
function download(data: BlobPart, name: string, type: string) {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.click();
  URL.revokeObjectURL(url);
}

export default function PriceTags({ products, selected, book, notice, setNotice, onBack }: Props) {
  const [kinds, setKinds] = useState<Record<number, TagKind>>({});
  const [copies, setCopies] = useState<Record<number, number>>({});
  const [excluded, setExcluded] = useState<number[]>([]);
  const [busy, setBusy] = useState(false);

  const rows = useMemo(() => selected.filter((i) => products[i] && !excluded.includes(i)).map((i) => ({ i, p: products[i] })), [selected, products, excluded]);
  const items: TagItem[] = rows.map(({ i, p }) => ({ product: p, kind: kinds[i] ?? defaultKind(p), copies: copies[i] ?? 1 }));
  const total = items.reduce((s, x) => s + x.copies, 0);
  const pages = (['std', 'promo'] as TagKind[]).reduce((s, k) => s + Math.ceil(items.filter((x) => x.kind === k).reduce((a, x) => a + x.copies, 0) / 12), 0);
  const stamp = new Date().toISOString().slice(0, 10);

  async function run(xlsx: boolean, pdf: boolean) {
    if (!book) { setNotice('Najpierw wczytaj plik XLSX z szablonami cenówek.'); return; }
    if (!items.length) { setNotice('Zaznacz produkty w bazie, aby wygenerować cenówki.'); return; }
    setBusy(true);
    try {
      const done: string[] = [];
      if (xlsx) {
        download(await buildTagsWorkbook(book, items), `Cenowki_${stamp}.xlsx`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        done.push('XLSX');
      }
      if (pdf) {
        download(await buildTagsPdf(book, items), `Cenowki_${stamp}.pdf`, 'application/pdf');
        done.push('PDF');
      }
      setNotice(`Zapisano cenówki (${done.join(' + ')}): ${total} szt. Baza produktów nie została zmieniona.`);
    } catch (e) {
      setNotice(e instanceof Error ? e.message : 'Nie udało się wygenerować cenówek.');
    } finally {
      setBusy(false);
    }
  }

  return (
    <>
      <header className="topbar">
        <div>
          <div className="eyebrow">CENÓWKI</div>
          <h1>Generator cenówek</h1>
          <p>Szablony standardowy i promocyjny pochodzą z Twojego pliku Excel (arkusze OSHEE i PROMO).</p>
        </div>
        <div className="top-actions">
          <button className="btn secondary" onClick={onBack}>Wróć do bazy</button>
        </div>
      </header>
      <div className="notice"><Archive size={17} /><span>{notice}</span>{busy && <b className="busy">Przetwarzanie…</b>}</div>
      <section className="panel">
        <div className="panel-heading">
          <div><h2>Cenówki do wydruku</h2><p>{total} cenówek · ok. {pages} {pages === 1 ? 'strona' : 'str.'} A4</p></div>
          <div className="top-actions">
            <button className="btn secondary" disabled={!book || busy || !items.length} onClick={() => void run(true, false)}><FileSpreadsheet size={17} />Zapisz XLSX</button>
            <button className="btn secondary" disabled={!book || busy || !items.length} onClick={() => void run(false, true)}><FileText size={17} />Zapisz PDF</button>
            <button className="btn primary" disabled={!book || busy || !items.length} onClick={() => void run(true, true)}><Download size={17} />Zapisz oba</button>
          </div>
        </div>
        <div className="table-wrap">
          <table>
            <thead><tr><th></th><th>INDEKS</th><th>NAZWA PRODUKTU</th><th>CENA DETAL.</th><th>CENA PIERWOTNA</th><th>RODZAJ CENÓWKI</th><th>ILOŚĆ</th><th></th></tr></thead>
            <tbody>
              {rows.map(({ i, p }) => (
                <tr key={i}>
                  <td></td>
                  <td className="mono">{p.indeks}</td>
                  <td><b>{p.nazwa}</b><span className="subline">{p.typ || '—'}</span></td>
                  <td className="price">{money(p.detal)}</td>
                  <td>{money(p.pierwotna)}</td>
                  <td>
                    <select className="tag-select" value={kinds[i] ?? defaultKind(p)} onChange={(e) => setKinds((k) => ({ ...k, [i]: e.target.value as TagKind }))}>
                      {(Object.keys(KIND_LABEL) as TagKind[]).map((k) => <option key={k} value={k}>{KIND_LABEL[k]}</option>)}
                    </select>
                  </td>
                  <td><input className="tag-qty" type="number" min={1} max={99} value={copies[i] ?? 1} onChange={(e) => setCopies((c) => ({ ...c, [i]: Math.min(99, Math.max(1, Math.floor(Number(e.target.value)) || 1)) }))} /></td>
                  <td><div className="row-actions"><button title="Usuń z listy cenówek" onClick={() => setExcluded((x) => [...x, i])}><Trash2 size={16} /></button></div></td>
                </tr>
              ))}
              {rows.length === 0 && (
                <tr><td colSpan={8} className="empty">
                  <FileSpreadsheet size={30} /><b>Brak produktów do wydruku</b>
                  <span>Wróć do bazy produktów i zaznacz pola wyboru przy produktach.</span>
                  <button className="btn secondary" onClick={onBack}>Przejdź do bazy produktów</button>
                </td></tr>
              )}
            </tbody>
          </table>
        </div>
        <div className="panel-footer"><span>Rodzaj domyślny: promocyjna, gdy skonto = promo.</span><span>Zapis nie zmienia pliku z bazą.</span></div>
      </section>
    </>
  );
}
