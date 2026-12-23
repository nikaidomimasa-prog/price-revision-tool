/* 単品とセットの見積り。上半分は計算(node でもテスト可)、下半分は画面 */
(function (root) {
  'use strict';
  const L = root.Logic || require('./logic.js');

  /* 1明細の原価と単価。type は 'item'(単品) か 'set'(セット) */
  function quoteLine(data, type, code, settings, currentPrice = null) {
    const { margin, decimals } = settings;
    const revised = new Map();
    for (const r of data.results) {
      const cur = revised.get(r.code) || { name: r.name, cost: null };
      if (r.new1 !== null) cur.cost = cur.cost === null ? r.new1 : Math.max(cur.cost, r.new1);
      revised.set(r.code, cur);
    }
    const master = data.master;
    const notes = [];
    let name = '', cost = null, parts = [], diff = null, current = null, price = null;

    if (type === 'set') {
      parts = (data.bom || []).filter(b => b.parent === code);
      if (!parts.length) return null;
      name = parts[0].parentName;
      /* 新セット単価 = 台帳のセット単価 + Σ(員数 × (部品の新売単価 − 台帳の部品単価))。基礎原価は使わない */
      const ledger = data.ledger;
      /* 同じ品番が複数あれば、ロット数が最も小さい行を使う */
      const find = c => ledger && ledger.rows.filter(x => x.code === c && x.price > 0).sort((a, b) => a.lot - b.lot)[0];
      const own = find(code);
      current = currentPrice !== null ? currentPrice : own ? own.price : null;
      diff = 0;
      const noLedger = [], undecided = [], stopped = [], perLot = [];
      for (const b of parts) {
        if (master && master.stopped.has(b.part)) stopped.push(b.part);
        const hit = revised.get(b.part);
        if (!hit) continue;
        if (hit.cost === null) { undecided.push(b.part); continue; }
        const old = find(b.part);
        if (!old) { noLedger.push(b.part); continue; }
        if (old.lotUnit === '1') perLot.push(b.part);
        diff += (L.sellPrice(hit.cost, margin, decimals) - old.price) * b.qty;
      }
      diff = +diff.toFixed(6);
      if (current === null) notes.push('台帳にセット単価がありません。現行セット単価を入力してください');
      else {
        const scale = Math.pow(10, decimals);
        price = Math.ceil(+((current + diff) * scale).toFixed(6)) / scale;
        if (currentPrice === null) notes.push('現行単価は台帳(' + own.customer + ')');
      }
      const list = a => [...new Set(a)].join('、');
      if (!ledger) notes.push('得意先単価台帳が読み込まれていません');
      else if (ledger.placeholder) notes.push('台帳の単価は仮(連番)です');
      if (price !== null && price <= 0) notes.push('新単価が0以下です。台帳の単価を確認してください');
      if (noLedger.length) notes.push('台帳に単価がなく差額に含まない: ' + list(noLedger));
      if (undecided.length) notes.push('改定価格が未定で差額に含まない: ' + list(undecided));
      if (perLot.length) notes.push('ロット単位がLOTの部品: ' + list(perLot));
      if (stopped.length) notes.push('中止品を含む: ' + list(stopped));
    } else {
      const hit = revised.get(code);
      const m = master && master.items && master.items.get(code);
      if (!hit && !m) return null;
      name = hit ? hit.name : m.name;
      if (hit && hit.cost !== null) cost = hit.cost;
      else if (hit) notes.push('改定価格が未定。単価を入力してください');
      else if (m.cost > 0) { cost = m.cost; notes.push('改定対象外。台帳の仕入標準単価から計算'); }
      else notes.push('原価がありません。単価を入力してください');
      if (master && master.stopped.has(code)) notes.push('中止品');
      price = L.sellPrice(cost, margin, decimals);
    }
    return { type, code, name, cost, diff, current, price, notes, parts: parts.length };
  }

  /* 金額は円未満切り捨て */
  const floorYen = v => Math.floor(+v.toFixed(6));
  function totals(lines, taxRate) {
    const subtotal = lines.reduce((s, l) => s + (l.amount || 0), 0);
    const tax = floorYen(subtotal * taxRate);
    return { subtotal, tax, total: subtotal + tax };
  }

  root.Quote = { quoteLine, totals, floorYen };
  if (typeof module !== 'undefined') module.exports = root.Quote;
  if (typeof document === 'undefined') return;

  /* ---- 画面 ---- */
  const $ = id => document.getElementById(id);
  const TAX = 0.1;
  const entries = [];
  let data = null, settings = null;

  function el(tag, textValue, className) {
    const e = document.createElement(tag);
    if (textValue !== undefined) e.textContent = textValue;
    if (className) e.className = className;
    return e;
  }
  const yen = (v, digits = 0) => v === null || v === undefined ? '' :
    v.toLocaleString('ja-JP', { minimumFractionDigits: digits, maximumFractionDigits: 4 });
  const today = () => new Date().toLocaleDateString('sv-SE');
  const jpDate = s => { if (!s) return ''; const [y, m, d] = s.split('-').map(Number); return `${y}年${m}月${d}日`; };

  function current() {
    return entries.map(e => {
      const base = quoteLine(data, e.type, e.code, settings, e.current);
      if (!base) return null;
      const price = e.manual !== null ? e.manual : base.price;
      return Object.assign(base, { entry: e, qty: e.qty, price, amount: price === null ? null : floorYen(price * e.qty) });
    }).filter(Boolean);
  }

  function fillCodes() {
    const type = $('qtype').value, list = new Map();
    if (data) {
      if (type === 'set') (data.bom || []).forEach(b => list.set(b.parent, b.parentName));
      else {
        data.results.forEach(r => list.set(r.code, r.name));
        if (data.master && data.master.items) data.master.items.forEach((v, k) => { if (!list.has(k)) list.set(k, v.name); });
      }
    }
    $('qcodes').replaceChildren(...[...list].map(([code, name]) => { const o = el('option', name); o.value = code; return o; }));
    $('qhint').textContent = type === 'set' && !list.size ? 'セットの見積りには「セット逆展開表(CSV)」の読み込みが必要です。' : '';
  }

  function render() {
    $('letter').hidden = true;
    const lines = data ? current() : [];
    const head = el('thead'), body = el('tbody'), hr = el('tr');
    ['区分', '品番', '品名', '数量', '現行セット単価', '部品の差額', '単価', '金額', '原価(社内用)', '粗利率(社内用)', '社内メモ', ''].forEach(t => hr.appendChild(el('th', t)));
    head.appendChild(hr);
    lines.forEach(l => {
      const tr = el('tr');
      const input = (value, onChange) => {
        const i = el('input');
        i.type = 'number'; i.min = '0'; i.step = 'any'; i.value = value === null ? '' : value;
        i.onchange = () => { onChange(i.value === '' ? null : Math.max(0, Number(i.value))); render(); };
        const td = el('td'); td.appendChild(i); return td;
      };
      const remove = el('button', '削除');
      remove.type = 'button';
      remove.onclick = () => { entries.splice(entries.indexOf(l.entry), 1); render(); };
      const td = el('td'); td.appendChild(remove);
      const rate = l.cost !== null && l.price > 0 ? ((1 - l.cost / l.price) * 100).toFixed(1) + '%' : '';
      tr.append(el('td', l.type === 'set' ? 'セット' : '単品'), el('td', l.code), el('td', l.name),
        input(l.qty, v => { l.entry.qty = v || 0; }),
        l.type === 'set' ? input(l.current, v => { l.entry.current = v; l.entry.manual = null; }) : el('td'),
        el('td', yen(l.diff), 'num'), input(l.price, v => { l.entry.manual = v; }),
        el('td', yen(l.amount), 'num'), el('td', yen(l.cost), 'num'), el('td', rate, 'num'), el('td', l.notes.join(' / ')), td);
      body.appendChild(tr);
    });
    $('qtable').replaceChildren(head, body);
    const t = totals(lines, TAX);
    $('qtotal').textContent = lines.length ? `小計 ${yen(t.subtotal)}円 + 消費税 ${yen(t.tax)}円 = 合計 ${yen(t.total)}円` : '';
  }

  function add() {
    const code = $('qcode').value.trim(), type = $('qtype').value, qty = Number($('qqty').value);
    if (!data || !code) return;
    if (!(qty > 0)) { $('qhint').textContent = '数量は0より大きい数にしてください。'; return; }
    if (!quoteLine(data, type, code, settings)) { $('qhint').textContent = `${code} は見つかりません。`; return; }
    entries.push({ type, code, qty, manual: null, current: null });
    $('qcode').value = '';
    $('qhint').textContent = '';
    render();
  }

  function header() {
    return {
      to: $('qto').value.trim(), from: $('qfrom').value.trim(), subject: $('qsubject').value.trim(), no: $('qno').value.trim(),
      date: $('qdate').value || today(), valid: $('qvalid').value.trim(), delivery: $('qdelivery').value.trim(), memo: $('qmemo').value.trim()
    };
  }

  function ready() {
    const lines = data ? current() : [], h = header();
    const problems = [];
    if (lines.some(l => l.price !== null && l.price <= 0)) problems.push('単価が0以下の明細があります。');
    if (!lines.length) problems.push('明細がありません。');
    if (lines.some(l => l.price === null)) problems.push('単価が空の明細があります(セットは現行セット単価を入力してください)。');
    if (!h.to) problems.push('宛先を入力してください。');
    $('qwarnings').replaceChildren(...problems.map(p => el('li', p)));
    return problems.length ? null : { lines, h, t: totals(lines, TAX) };
  }

  const conditions = h => [['件名', h.subject], ['納期', h.delivery], ['有効期限', h.valid]].filter(x => x[1]);

  function makeDocument() {
    const q = ready(), doc = $('letter');
    if (!q) return false;
    const { h, t } = q;
    doc.replaceChildren(el('h2', '御見積書'),
      el('p', `${h.no ? '見積番号 ' + h.no + '　' : ''}${jpDate(h.date)}`, 'right'),
      el('p', h.to + ' 御中'), el('p', h.from, 'right'),
      el('p', '下記のとおりお見積り申し上げます。'),
      el('p', `御見積金額　${yen(t.total)}円（税込）`, 'total'));
    conditions(h).forEach(([k, v]) => doc.appendChild(el('p', `${k}：${v}`)));
    const table = el('table'), thead = el('thead'), tbody = el('tbody'), tr = el('tr');
    ['品番', '品名', '数量', '単価（円）', '金額（円）'].forEach(x => tr.appendChild(el('th', x)));
    thead.appendChild(tr);
    q.lines.forEach(l => {
      const row = el('tr');
      row.append(el('td', l.code), el('td', l.type === 'set' ? l.name + '（一式）' : l.name), el('td', yen(l.qty), 'num'),
        el('td', yen(l.price, settings.decimals), 'num'), el('td', yen(l.amount), 'num'));
      tbody.appendChild(row);
    });
    [['小計', t.subtotal], ['消費税（10%）', t.tax], ['合計', t.total]].forEach(([k, v]) => {
      const row = el('tr'), label = el('td', k, 'num');
      label.colSpan = 4;
      row.append(label, el('td', yen(v), 'num'));
      tbody.appendChild(row);
    });
    table.append(thead, tbody);
    doc.appendChild(table);
    if (h.memo) doc.appendChild(el('p', '備考：' + h.memo, 'memo'));
    doc.hidden = false;
    return true;
  }

  async function excel() {
    const q = ready();
    if (!q) return;
    const { h, t } = q;
    const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('御見積書', { views: [{ showGridLines: false }] });
    [13, 44, 9, 13, 14].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    const line = (value, o = {}) => {
      const r = ws.addRow([value]);
      ws.mergeCells(r.number, 1, r.number, 5);
      r.getCell(1).alignment = { horizontal: o.align || 'left', wrapText: true, vertical: 'middle' };
      if (o.size) r.getCell(1).font = { size: o.size, bold: true };
      if (o.height) r.height = o.height;
    };
    line('御見積書', { align: 'center', size: 18, height: 32 });
    line(`${h.no ? '見積番号 ' + h.no + '　' : ''}${jpDate(h.date)}`, { align: 'right' });
    line(h.to + ' 御中', { size: 13 });
    line(h.from, { align: 'right' });
    line('下記のとおりお見積り申し上げます。');
    line(`御見積金額　${yen(t.total)}円（税込）`, { size: 14, height: 24 });
    conditions(h).forEach(([k, v]) => line(`${k}：${v}`));
    const thin = { style: 'thin' }, box = { top: thin, left: thin, bottom: thin, right: thin };
    const bordered = values => {
      const r = ws.addRow(values);
      for (let i = 1; i <= 5; i++) { r.getCell(i).border = box; r.getCell(i).alignment = { wrapText: true, vertical: 'middle' }; }
      return r;
    };
    const top = bordered(['品番', '品名', '数量', '単価（円）', '金額（円）']);
    top.font = { bold: true };
    const first = top.number + 1;
    q.lines.forEach(l => {
      const r = bordered([l.code, l.type === 'set' ? l.name + '（一式）' : l.name, l.qty, l.price]);
      r.getCell(5).value = { formula: `ROUNDDOWN(C${r.number}*D${r.number},0)`, result: l.amount };
      r.getCell(3).numFmt = '#,##0.##';
      r.getCell(4).numFmt = '#,##0.00';
      r.getCell(5).numFmt = '#,##0';
    });
    const last = first + q.lines.length - 1;
    const sum = (label, formula, result) => {
      const r = bordered([label]);
      ws.mergeCells(r.number, 1, r.number, 4);
      r.getCell(1).alignment = { horizontal: 'right' };
      r.getCell(5).value = { formula, result };
      r.getCell(5).numFmt = '#,##0';
      return r.number;
    };
    const s = sum('小計', `SUM(E${first}:E${last})`, t.subtotal);
    const x = sum('消費税（10%）', `ROUNDDOWN(E${s}*${TAX},0)`, t.tax);
    sum('合計', `E${s}+E${x}`, t.total);
    if (h.memo) line('備考：' + h.memo, { height: 36 });
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: `${top.number}:${top.number}` };
    const blob = new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = el('a');
    a.href = URL.createObjectURL(blob);
    a.download = `御見積書_${h.to.replace(/[\\/:*?"<>|]/g, '')}_${h.date.replace(/-/g, '')}.xlsx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  /* app.js が再計算のたびに呼ぶ */
  root.Quote.update = (nextData, nextSettings) => {
    data = nextData;
    settings = nextSettings;
    $('quote').hidden = !data;
    fillCodes();
    render();
  };

  $('qtype').onchange = () => { $('qcode').value = ''; fillCodes(); };
  $('qadd').onclick = add;
  $('qcode').onkeydown = e => { if (e.key === 'Enter') add(); };
  $('qmake').onclick = makeDocument;
  $('qprint').onclick = () => { if (makeDocument()) window.print(); };
  $('qexcel').onclick = () => excel().catch(e => { $('qhint').textContent = 'Excelを作れませんでした: ' + e.message; });
  $('qdate').value = today();
})(typeof window !== 'undefined' ? window : globalThis);
