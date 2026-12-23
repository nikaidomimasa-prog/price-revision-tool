/* 画面の操作。データは送信せず、保存する場合もこのブラウザ内(IndexedDB)だけ */
(function () {
  'use strict';
  const L = window.Logic, $ = id => document.getElementById(id);
  const KINDS = ['results', 'master', 'bom', 'ledger'];
  const data = {}, files = {};
  let result = null, tab = 'rows', page = 0;

  /* ---- 保存 ---- */
  const db = () => new Promise((ok, ng) => {
    const q = indexedDB.open('price-revision', 1);
    q.onupgradeneeded = () => q.result.createObjectStore('files');
    q.onsuccess = () => ok(q.result);
    q.onerror = () => ng(q.error);
  });
  async function store(mode, work) {
    const d = await db();
    return new Promise((ok, ng) => {
      const t = d.transaction('files', mode);
      const req = work(t.objectStore('files'));
      t.oncomplete = () => { d.close(); ok(req && req.result); };
      t.onerror = () => { d.close(); ng(t.error); };
    });
  }
  const saveSettings = () => localStorage.setItem('price-revision', JSON.stringify({
    margin: $('margin').value, decimals: $('decimals').value, from: $('from').value, remember: $('remember').checked
  }));

  /* ---- 読み込み ---- */
  async function readResults(buffer) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer);
    const header = ws => {
      const h = [];
      ws.getRow(1).eachCell({ includeEmpty: true }, (c, i) => { h[i - 1] = String(L.plain(c.value)); });
      return Array.from(h, v => v || '');
    };
    const ws = wb.getWorksheet('価格改定対象品') ||
      wb.worksheets.find(s => { const h = header(s); return h.includes('商品CD') && h.includes('改定価格') && h.includes('得意先'); });
    if (!ws) throw new Error('「価格改定対象品」シートが見つかりません');
    const width = header(ws).length, table = [header(ws)];
    ws.eachRow((row, n) => {
      if (n === 1) return;
      const r = [];
      for (let i = 0; i < width; i++) r.push(L.plain(row.getCell(i + 1).value));
      table.push(r);
    });
    return L.parseResults(table);
  }

  const PARSERS = {
    results: readResults,
    master: async b => L.parseMaster(L.parseCsv(L.decodeCsv(b))),
    bom: async b => L.parseBom(L.parseCsv(L.decodeCsv(b))),
    ledger: async b => L.parseLedger(L.parseCsv(L.decodeCsv(b)))
  };

  function status(kind, textValue, ok) {
    const el = $('st-' + kind);
    el.textContent = textValue;
    el.className = ok ? 'ok' : '';
  }

  async function load(kind, name, buffer) {
    status(kind, '読み込み中…');
    try {
      data[kind] = await PARSERS[kind](buffer);
      files[kind] = { name, buffer };
      const extra = kind === 'ledger' && data.ledger.placeholder ? '(単価が連番のため「仮」扱い)' : '';
      status(kind, name + ' を読み込みました' + extra, true);
      $('message').textContent = '';
      if ($('remember').checked) await store('readwrite', s => s.put(files[kind], kind));
    } catch (e) {
      delete data[kind];
      delete files[kind];
      status(kind, '読み込めませんでした');
      $('message').textContent = name + ': ' + e.message;
    }
    recalc();
  }

  /* ---- 表示 ---- */
  const money = v => v === null || v === undefined ? '' : v.toLocaleString('ja-JP', { maximumFractionDigits: 4 });
  const percent = v => v === null || v === undefined ? '' : (v * 100).toFixed(1) + '%';
  const col = (key, title, type) => ({ key, title, type });
  const VIEWS = {
    rows: {
      label: '改定一覧', sheet: '改定一覧',
      columns: [col('code', '商品CD'), col('name', '商品名'), col('customer', '得意先'), col('saleDate', '最終売上日'),
        col('sell', '現売単価', 'num'), col('supplier', '仕入先'), col('cost', '現仕入単価', 'num'), col('moq1', 'MOQ①', 'num'),
        col('new1Text', '改定仕入①', 'num'), col('calc1', '新売単価①', 'price'), col('moq2', 'MOQ②', 'num'), col('new2', '改定仕入②', 'num'),
        col('calc2', '新売単価②', 'price'), col('proposal', '採用売単価案', 'price'), col('applies', '適用時期'), col('note', '注意')]
    },
    sets: {
      label: 'セットへの影響', sheet: 'セットへの影響',
      columns: [col('parent', '親CD'), col('name', '親商品名'), col('parts', '改定部品数', 'num'), col('unknown', 'うち価格未定', 'num'),
        col('increase', '1セットの原価増加額', 'num')]
    },
    setLines: {
      label: 'セット明細', sheet: 'セット明細',
      columns: [col('parent', '親CD'), col('parentName', '親商品名'), col('part', '子CD'), col('partName', '子商品名'), col('qty', '員数', 'num'),
        col('base', '現原価', 'num'), col('newCost', '改定仕入', 'num'), col('increase', '増加額', 'num')]
    },
    ledger: {
      label: '単価台帳との照合', sheet: '単価台帳との照合',
      columns: [col('customer', '得意先'), col('code', '商品CD'), col('name', '商品名'), col('price', '台帳単価', 'num'),
        col('newPrice', '新売単価', 'price'), col('rate', '台帳単価の粗利率', 'rate'), col('judge', '判定'), col('memo', '記事'),
        col('updated', '更新日'), col('note', '注意')]
    }
  };

  function display(v, type) {
    if (type === 'rate') return percent(v);
    if (typeof v === 'number') return money(v);
    return v === null || v === undefined ? '' : String(v);
  }

  function filtered() {
    const words = $('search').value.toLowerCase().split(/\s+/).filter(Boolean);
    const cols = VIEWS[tab].columns;
    return result[tab].filter(r => {
      const s = cols.map(c => r[c.key]).join(' ').toLowerCase();
      return words.every(w => s.includes(w));
    });
  }

  function el(tag, textValue, className) {
    const e = document.createElement(tag);
    if (textValue !== undefined) e.textContent = textValue;
    if (className) e.className = className;
    return e;
  }

  function renderTable() {
    const view = VIEWS[tab], list = filtered(), size = 200;
    page = Math.min(page, Math.max(0, Math.ceil(list.length / size) - 1));
    const head = el('thead'), body = el('tbody'), tr = el('tr');
    view.columns.forEach(c => tr.appendChild(el('th', c.title)));
    head.appendChild(tr);
    list.slice(page * size, (page + 1) * size).forEach(r => {
      const row = el('tr');
      view.columns.forEach(c => {
        const cls = c.type === 'price' ? 'num strong' : c.type ? 'num' : '';
        const value = c.type === 'price' && r[c.key] === null ? '未定' : display(r[c.key], c.type);
        row.appendChild(el('td', value, cls));
      });
      body.appendChild(row);
    });
    $('table').replaceChildren(head, body);
    $('count').textContent = list.length ? `${list.length}件中 ${page * size + 1}〜${Math.min(list.length, (page + 1) * size)}件` : '0件';
    $('prev').disabled = page === 0;
    $('next').disabled = (page + 1) * size >= list.length;
    [...$('tabs').children].forEach(b => b.classList.toggle('on', b.dataset.tab === tab));
  }

  function recalc() {
    result = null;
    if (data.results) {
      try {
        result = L.compute(data, { margin: Number($('margin').value) / 100, decimals: Number($('decimals').value) });
        $('message').textContent = '';
      } catch (e) {
        $('message').textContent = e.message;
      }
    }
    $('result').hidden = $('notice').hidden = !result;
    $('letter').hidden = true;
    $('letter').replaceChildren();
    $('summary').replaceChildren();
    window.Quote.update(result ? data : null, { margin: Number($('margin').value) / 100, decimals: Number($('decimals').value) });
    if (!result) return;
    const s = result.summary;
    [['対象の行', s.rows], ['品番', s.codes], ['改定価格が未定の行', s.undecided], ['売単価0円の行', s.zeroSell],
      ['仕入先で価格が違う品番', s.supplierDiffers], ['現売単価のほうが高い行', s.keep], ['台帳にある品番', s.ledgerItems]].forEach(([t, v]) => {
      const card = el('div', t);
      card.appendChild(el('b', v.toLocaleString('ja-JP')));
      $('summary').appendChild(card);
    });
    const selected = $('source').value;
    const names = [...result.customers.keys()].sort((a, b) => a.localeCompare(b, 'ja'));
    $('source').replaceChildren(new Option('(取り込まない)', ''), ...names.map(n => new Option(`${n}(${result.customers.get(n).size}品番)`, n)));
    $('source').value = names.includes(selected) ? selected : '';
    renderTable();
  }

  /* ---- Excel出力 ---- */
  async function exportExcel() {
    const wb = new ExcelJS.Workbook();
    const info = wb.addWorksheet('条件');
    info.addRows([['粗利率', Number($('margin').value) / 100], ['売単価の小数桁', Number($('decimals').value)],
      ['出力日', new Date().toLocaleDateString('ja-JP')],
      ...KINDS.filter(k => files[k]).map(k => ['読み込んだファイル', files[k].name])]);
    info.getCell('B1').numFmt = '0.0%';
    info.getColumn(1).width = 20;
    info.getColumn(2).width = 40;
    for (const key of Object.keys(VIEWS)) {
      const view = VIEWS[key];
      if (!result[key].length) continue;
      const ws = wb.addWorksheet(view.sheet, { views: [{ state: 'frozen', ySplit: 1 }] });
      ws.addRow(view.columns.map(c => c.title));
      for (const r of result[key]) {
        ws.addRow(view.columns.map(c => {
          let v = r[c.key];
          if (c.key === 'new1Text' && r.new1 !== null) v = r.new1;
          if (c.type === 'price' && v === null) return '未定';
          return v === undefined ? null : v;
        }));
      }
      view.columns.forEach((c, i) => {
        const column = ws.getColumn(i + 1);
        column.width = /name|customer|supplier|note/i.test(c.key) ? 34 : 14;
        if (c.type === 'rate') column.numFmt = '0.0%';
        else if (c.type) column.numFmt = '#,##0.##';
      });
      ws.getRow(1).font = { bold: true };
      ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: view.columns.length } };
    }
    const blob = new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = el('a');
    a.href = URL.createObjectURL(blob);
    a.download = '価格改定_' + new Date().toLocaleDateString('sv-SE').replace(/-/g, '') + '.xlsx';
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  }

  /* ---- 案内文 ---- */
  function makeLetter() {
    const warnings = [];
    const to = $('to').value.trim(), from = $('from').value.trim(), apply = $('apply').value, source = $('source').value;
    const items = new Map(source ? result.customers.get(source) : []);
    const byCode = new Map(result.rows.map(r => [r.code, r]));
    const unknown = [];
    $('codes').value.split(/[\s,、]+/).filter(Boolean).forEach(code => {
      const r = byCode.get(code);
      if (!r) { unknown.push(code); return; }
      if (items.has(code)) return;
      const costs = result.rows.filter(x => x.code === code).map(x => x.new1).filter(v => v !== null);
      items.set(code, { code, name: r.name, current: null, newPrice: costs.length ? result.sellPrice(Math.max(...costs)) : null, stopped: r.note.includes('中止品') });
    });
    const list = [...items.values()].sort((a, b) => a.code.localeCompare(b.code));
    const priced = list.filter(i => i.newPrice !== null);

    if (!to) warnings.push('宛先の会社名が空です。');
    if (!from) warnings.push('差出人が空です。');
    if (!apply) warnings.push('適用日が空です。');
    if (!priced.length) warnings.push('商品がありません。得意先を選ぶか、品番を入力してください。');
    if (source && to && source.replace(/[\s　.◆＃＋]/g, '') !== to.replace(/[\s　]/g, '')) {
      warnings.push(`品目は「${source}」の実績・台帳から取り込んでいます。宛先が別の会社なら、他社の取扱品が伝わります。`);
    }
    if (unknown.length) warnings.push('改定対象にない品番: ' + unknown.join('、'));
    if (list.length !== priced.length) warnings.push('改定価格が未定のため載せていない品番: ' + list.filter(i => i.newPrice === null).map(i => i.code).join('、'));
    const stopped = priced.filter(i => i.stopped);
    if (stopped.length) warnings.push('中止品が含まれます: ' + stopped.map(i => i.code).join('、'));
    const showCurrent = $('showCurrent').checked;
    if (showCurrent && priced.some(i => i.current === null)) warnings.push('現行単価がない品は空欄です(台帳に単価がある品だけ表示します)。');
    const down = priced.filter(i => i.current !== null && i.newPrice < i.current);
    if (down.length) warnings.push('値下げになる品があります: ' + down.map(i => i.code).join('、'));
    $('warnings').replaceChildren(...warnings.map(w => el('li', w)));

    const [y, m, d] = apply.split('-').map(Number);
    const when = apply ? `${y}年${m}月${d}日` : '　　年　月　日';
    const letter = $('letter');
    letter.replaceChildren(
      el('p', new Date().toLocaleDateString('ja-JP', { year: 'numeric', month: 'long', day: 'numeric' }), 'right'),
      el('p', (to || '〇〇') + ' 御中'),
      el('p', from, 'right'),
      el('h2', '価格改定のお願い'),
      el('p', '拝啓　時下ますますご清栄のこととお慶び申し上げます。平素は格別のお引き立てを賜り、厚く御礼申し上げます。'),
      el('p', 'さて、このたび仕入先の価格改定に伴い、現行価格でのご提供が難しい状況となりました。つきましては、誠に不本意ながら、下記のとおり価格を改定させていただきたく存じます。何卒ご理解を賜りますようお願い申し上げます。'),
      el('p', '敬具', 'right'),
      el('p', '記', 'center'),
      el('p', `適用開始：${when}${$('basis').value}より`)
    );
    const table = el('table'), thead = el('thead'), tbody = el('tbody'), head = el('tr');
    ['品番', '品名', ...(showCurrent ? ['現行単価（円）'] : []), '改定単価（円）'].forEach(t => head.appendChild(el('th', t)));
    thead.appendChild(head);
    const yen = v => v === null ? '' : v.toLocaleString('ja-JP', { minimumFractionDigits: Number($('decimals').value), maximumFractionDigits: 4 });
    priced.forEach(i => {
      const tr = el('tr');
      tr.append(el('td', i.code), el('td', i.name));
      if (showCurrent) tr.appendChild(el('td', yen(i.current), 'num'));
      tr.appendChild(el('td', yen(i.newPrice), 'num'));
      tbody.appendChild(tr);
    });
    table.append(thead, tbody);
    letter.append(table, el('p', 'ご不明な点がございましたら、弊社担当者までお問い合わせください。'), el('p', '以上', 'right'));
    letter.hidden = false;
  }

  /* ---- 操作 ---- */
  Object.keys(VIEWS).forEach(key => {
    const b = el('button', VIEWS[key].label);
    b.type = 'button';
    b.dataset.tab = key;
    b.onclick = () => { tab = key; page = 0; renderTable(); };
    $('tabs').appendChild(b);
  });
  document.querySelectorAll('input[type="file"]').forEach(input => {
    input.onchange = async () => {
      const f = input.files[0];
      if (f) await load(input.dataset.kind, f.name, await f.arrayBuffer());
    };
  });
  $('margin').onchange = $('decimals').onchange = () => { saveSettings(); recalc(); };
  $('from').onchange = saveSettings;
  $('remember').onchange = async () => {
    saveSettings();
    try {
      await store('readwrite', s => {
        s.clear();
        if ($('remember').checked) Object.keys(files).forEach(k => s.put(files[k], k));
      });
    } catch (e) { $('message').textContent = 'このブラウザには保存できません: ' + e.message; }
  };
  $('clear').onclick = async () => {
    KINDS.forEach(k => { delete data[k]; delete files[k]; status(k, '未読み込み'); });
    document.querySelectorAll('input[type="file"]').forEach(i => { i.value = ''; });
    $('message').textContent = '';
    try { await store('readwrite', s => s.clear()); } catch (e) { $('message').textContent = e.message; }
    recalc();
  };
  $('search').oninput = () => { page = 0; renderTable(); };
  $('prev').onclick = () => { page--; renderTable(); };
  $('next').onclick = () => { page++; renderTable(); };
  $('export').onclick = () => exportExcel().catch(e => { $('message').textContent = 'Excelを作れませんでした: ' + e.message; });
  $('make').onclick = makeLetter;
  $('print').onclick = () => { makeLetter(); window.print(); };

  (async function start() {
    try {
      const s = JSON.parse(localStorage.getItem('price-revision') || '{}');
      if (s.margin) $('margin').value = s.margin;
      if (s.decimals) $('decimals').value = s.decimals;
      if (s.from) $('from').value = s.from;
      $('remember').checked = !!s.remember;
      if (!s.remember) return;
      for (const k of KINDS) {
        const f = await store('readonly', st => st.get(k));
        if (f) await load(k, f.name, f.buffer);
      }
    } catch (e) { $('message').textContent = '保存したデータを読めませんでした: ' + e.message; }
  })();
})();
