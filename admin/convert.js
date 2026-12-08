/* MRB price conversion in the browser - the same rules as app/converter.py and app/render.py.
   Needs SheetJS (xlsx.full.min.js). Works in the browser (window.DRB) and in Node (module.exports). */
(function (root) {
  'use strict';
  const NUM_RE = /^[0-9]+(\.[0-9]+)?$/;
  const SPLIT_RE = /([,/]|\s+)/;
  const DATE_RE = /(\d)\s*(\d)\s*[-/.]\s*(\d)\s*(\d)\s*[-/.]\s*(\d)\s*(\d)\s*(\d)\s*(\d)/;

  /* >50: +5 | 40-50: +4 | 30-39: +3 | 20-29: +2 | below 20: x1.12, then round UP to the next 0.5.
     Exact decimal maths with BigInt (no floating point rounding errors). */
  function bump(t) {
    const [ip, fp = ''] = t.split('.');
    const d = fp.length, S = 10n ** BigInt(d);
    let N = BigInt(ip + fp), den = S;            // value = N / den
    if (N > 50n * S) N += 5n * S;
    else if (N >= 40n * S) N += 4n * S;
    else if (N >= 30n * S) N += 3n * S;
    else if (N >= 20n * S) N += 2n * S;
    else { N *= 112n; den = S * 100n; }
    const num = 2n * N;                           // halves = ceil(2 * value)
    const halves = num / den + (num % den ? 1n : 0n);
    return halves % 2n ? `${halves / 2n}.5` : `${halves / 2n}`;
  }

  const s_ = v => (v === null || v === undefined) ? '' : String(v).trim();
  const clean = v => (v === null || v === undefined) ? '' : String(v).replace(/[ \t\r\n]+/g, ' ').trim();
  const isWholesale = h => h.includes('హోల్సేల్') || h.toLowerCase().includes('wholesale');
  const isMrb = h => h.toLowerCase().includes('mrb') || h.trim().toLowerCase() === 'prices';
  const isPrice = h => (h.startsWith('ధర') || h.includes('ఒక్కింటికి')) && !isWholesale(h) && !isMrb(h);
  const hasSerial = a => typeof a === 'number' || /^\p{Nd}+$/u.test(clean(a));

  function applyFormula(v) {
    if (v === null || v === undefined || v === '') return ['', false];
    if (v instanceof Date) return ['', true];
    const review = typeof v === 'number' && v >= 1000;
    const parts = String(v).split(SPLIT_RE).filter(p => p !== '');
    return [parts.map(p => NUM_RE.test(p) ? bump(p) : p).join(''), review];
  }

  function priceText(v) {
    const nums = clean(v).match(/[0-9]+(?:\.[0-9]+)?/g);
    if (!nums || nums.every(n => parseFloat(n) === 0)) return null;
    return nums.map(n => '₹' + n).join(' · ');
  }

  /* raw .xlsx bytes -> result. Rows/columns are 1-based like Excel. Throws Error with a readable message. */
  function convert(XLSX, bytes) {
    let wb;
    try { wb = XLSX.read(bytes, { type: 'array', cellDates: true }); }
    catch (e) { throw new Error('Could not read this Excel file. Please upload a valid .xlsx file.'); }
    const active = (wb.Workbook && wb.Workbook.WBView && wb.Workbook.WBView[0] && wb.Workbook.WBView[0].activeTab) || 0;
    const ws = wb.Sheets[wb.SheetNames[active] || wb.SheetNames[0]];
    if (!ws || !ws['!ref']) throw new Error('This Excel file is empty.');
    const range = XLSX.utils.decode_range(ws['!ref']);
    const maxRow = range.e.r + 1, maxCol = range.e.c + 1;
    const val = (r, c) => {
      const cell = ws[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })];
      if (!cell || cell.t === 'z' || cell.t === 'e') return null;
      return cell.v === undefined ? null : cell.v;
    };

    // header row and columns, found by their header text
    let lay = null;
    for (let r = 1; r <= 6 && !lay; r++) {
      const heads = [];
      for (let c = 1; c <= Math.min(maxCol, 15); c++) heads.push([c, s_(val(r, c))]);
      const find = f => { const x = heads.find(([, h]) => f(h)); return x ? x[0] : null; };
      const price = find(isPrice), mrb = find(isMrb);
      if (price || mrb) lay = { hr: r, price, mrb, wholesale: find(isWholesale) };
    }
    if (!lay) lay = { hr: 2, price: 3, mrb: null, wholesale: null };
    const target = lay.price || lay.mrb, alreadyMrb = !!lay.mrb;

    // date from the title ("తేదీ 03-12-2026 న ...")
    let sheetDate = null;
    for (let r = 1; r <= 3; r++) {
      const m = DATE_RE.exec(s_(val(r, 1)));
      if (m) {
        const g = m.slice(1).join(''), y = +g.slice(4, 8), mo = +g.slice(2, 4), d = +g.slice(0, 2);
        const dt = new Date(Date.UTC(y, mo - 1, d));
        if (dt.getUTCFullYear() === y && dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d)
          sheetDate = `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        break;
      }
    }

    // merged cells end at the price column (title / section rows); cells covered by a merge are empty
    const merges = (ws['!merges'] || []).map(m => ({ r1: m.s.r + 1, r2: m.e.r + 1, c1: m.s.c + 1, c2: m.e.c + 1 }))
      .map(m => m.c2 > target ? (m.c1 < target ? { ...m, c2: target } : null) : m).filter(Boolean);
    const covered = (r, c) => merges.some(m => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2 && !(r === m.r1 && c === m.c1));

    // MRB prices
    const prices = {}, reviewRows = [];
    let converted = 0;
    for (let r = lay.hr + 1; r <= maxRow; r++) {
      if (covered(r, target)) continue;
      const [v, review] = alreadyMrb ? [val(r, target), false] : applyFormula(val(r, target));
      prices[r] = v;
      if (v !== null && v !== '') converted++;
      if (review) reviewRows.push(r);
    }

    // what customers see: sections with item names and rates (items without a rate are left out)
    const sections = [];
    let pending = null;
    for (let r = lay.hr + 1; r <= maxRow; r++) {
      const a = covered(r, 1) ? null : val(r, 1), b = covered(r, 2) ? null : val(r, 2);
      const c = r in prices ? prices[r] : null, name = clean(b);
      if (hasSerial(a) && name) {
        if (pending !== null || !sections.length) { sections.push({ name: pending || '', items: [] }); pending = null; }
        sections[sections.length - 1].items.push({ n: name, p: priceText(c) });
      } else if (!hasSerial(a) && !clean(c)) {
        const text = clean(a) || name;
        if (text) pending = text;
      }
    }
    const all = sections.filter(s => s.items.length);
    const shown = all.map(s => ({ name: s.name, items: s.items.filter(i => i.p) })).filter(s => s.items.length);

    // plain converted Excel for the admin: serial no., item name and one "Prices" column
    function excel() {
      const out = {};
      for (let r = 1; r <= maxRow; r++) for (let c = 1; c <= target; c++) {
        const addr = XLSX.utils.encode_cell({ r: r - 1, c: c - 1 });
        let v = covered(r, c) ? null : val(r, c);
        if (r === lay.hr && c === target) v = 'Prices';
        else if (r > lay.hr && c === target) v = r in prices ? prices[r] : null;
        if (v !== null && v !== '') out[addr] = v instanceof Date ? { t: 'd', v } : { t: typeof v === 'number' ? 'n' : 's', v };
      }
      out['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRow - 1, c: target - 1 } });
      out['!merges'] = merges.map(m => ({ s: { r: m.r1 - 1, c: m.c1 - 1 }, e: { r: m.r2 - 1, c: m.c2 - 1 } }));
      out['!cols'] = Array.from({ length: target }, (_, i) => ({ wch: i === 1 ? 32 : i === target - 1 ? 22 : 8 }));
      const book = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(book, out, 'Prices');
      return XLSX.write(book, { type: 'array', bookType: 'xlsx' });
    }

    return { sheetDate, alreadyMrb, converted, reviewRows, wholesaleIgnored: !!lay.wholesale,
             sections: shown, allSections: all, excel };
  }

  const api = { bump, convert, priceText };
  if (typeof module === 'object' && module.exports) module.exports = api; else root.DRB = api;
})(typeof window !== 'undefined' ? window : this);
