/* 価格改定の読み取りと計算。画面に依存しないので node でもテストできる */
(function (root) {
  'use strict';

  function parseCsv(text) {
    const rows = [];
    let row = [], cell = '', quoted = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (quoted) {
        if (ch !== '"') cell += ch;
        else if (text[i + 1] === '"') { cell += '"'; i++; }
        else quoted = false;
      } else if (ch === '"' && cell === '') quoted = true;
      else if (ch === ',') { row.push(cell); cell = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(cell); cell = '';
        if (row.length > 1 || row[0] !== '') rows.push(row);
        row = [];
      } else cell += ch;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }

  function decodeCsv(buffer) {
    const bytes = new Uint8Array(buffer);
    try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
    catch (e) { return new TextDecoder('shift_jis').decode(bytes); }
  }

  /* exceljs のセル値を素の値にする */
  function plain(v) {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return v;
    if (typeof v !== 'object') return v;
    if ('error' in v) return v.error;
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    if ('formula' in v || 'sharedFormula' in v) return plain(v.result);
    if ('text' in v) return plain(v.text);
    return '';
  }

  const toNumber = v => {
    if (typeof v === 'number') return +v.toPrecision(12);
    const s = String(v).replace(/,/g, '').trim();
    return s !== '' && isFinite(s) ? +s : null;
  };
  const text = v => (v instanceof Date ? formatDate(v) : String(v)).trim();

  function formatDate(v) {
    if (v === '' || v === null || v === undefined) return '';
    let d = v;
    if (typeof v === 'number') d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
    if (!(d instanceof Date)) return String(v);
    return d.toISOString().slice(0, 10).replace(/-/g, '/');
  }

  /* 見出し名から列番号を引く。同じ見出しが2回出る列は nth で指定 */
  function columns(header) {
    const map = {};
    header.forEach((h, i) => {
      const key = String(h).replace(/\s/g, '');
      (map[key] = map[key] || []).push(i);
    });
    return (name, nth = 0) => (map[name] && map[name][nth] !== undefined ? map[name][nth] : -1);
  }

  function requireColumns(col, names, label) {
    const missing = names.filter(n => col(n) < 0);
    if (missing.length) throw new Error(label + 'に列がありません: ' + missing.join('、'));
  }

  /* 実績表: table は [見出し行, ...データ行] */
  function parseResults(table) {
    const col = columns(table[0]);
    requireColumns(col, ['商品CD', '改定価格', '単価', '得意先', '仕入先'], '「価格改定対象品」シート');
    const get = (r, name, nth) => { const i = col(name, nth); return i < 0 || r[i] === undefined ? '' : r[i]; };
    return table.slice(1).filter(r => text(get(r, '改定価格')) !== '' && text(get(r, '商品CD')) !== '').map(r => ({
      no: text(get(r, 'NO')), code: text(get(r, '商品CD')), name: text(get(r, '商品名')),
      saleDate: formatDate(get(r, '売上日')), saleQty: toNumber(get(r, '数量', 0)), sell: toNumber(get(r, '単価', 0)),
      customerCode: text(get(r, '得意先CD')), customer: text(get(r, '得意先')), orderNo: text(get(r, '客先注番')),
      clerk: text(get(r, '業務担当')), sales: text(get(r, '営業担当')),
      buyDate: formatDate(get(r, '仕入日')), buyQty: toNumber(get(r, '数量', 1)), cost: toNumber(get(r, '単価', 1)),
      supplierCode: text(get(r, '仕入先CD')), supplier: text(get(r, '仕入先')),
      moq1: toNumber(get(r, 'MOQ', 0)), new1: toNumber(get(r, '改定価格', 0)), new1Text: text(get(r, '改定価格', 0)),
      moq2: toNumber(get(r, 'MOQ', 1)), new2: toNumber(get(r, '改定価格', 1)),
      leadTime: text(get(r, 'L/T')), applies: text(get(r, '適用時期'))
    }));
  }

  function parseMaster(table) {
    const col = columns(table[0]);
    requireColumns(col, ['商品コード', '中止品(中止品でない：0、中止品：1)'], '商品台帳');
    const c = col('商品コード'), stop = col('中止品(中止品でない：0、中止品：1)');
    const nameAt = col('商品名'), costAt = col('仕入標準単価');
    const items = new Map(table.slice(1).map(r => [r[c], { name: r[nameAt] || '', cost: toNumber(r[costAt] || '') || 0 }]));
    return { items, codes: new Set(table.slice(1).map(r => r[c])), stopped: new Set(table.slice(1).filter(r => r[stop] === '1').map(r => r[c])) };
  }

  function parseBom(table) {
    const col = columns(table[0]);
    requireColumns(col, ['子CD', '親CD', '親商品名', '員数', '基礎原価'], '逆展開表');
    return table.slice(1).map(r => ({
      part: r[col('子CD')], partName: r[col('子商品名')] || '', parent: r[col('親CD')], parentName: r[col('親商品名')],
      qty: toNumber(r[col('員数')]) || 0, base: toNumber(r[col('基礎原価')]) || 0
    }));
  }

  function parseLedger(table) {
    const col = columns(table[0]);
    requireColumns(col, ['得意先名', '商品コード', '単価'], '得意先単価台帳');
    const get = (r, name) => { const i = col(name); return i < 0 ? '' : r[i] || ''; };
    const rows = table.slice(1).map(r => ({
      customer: get(r, '得意先名').trim(), code: get(r, '商品コード').trim(), name: get(r, '商品名'),
      price: toNumber(get(r, '単価')), lot: toNumber(get(r, 'ロット数')) || 0, lotUnit: get(r, 'ロット単位(0:～、1:LOT)'), memo: get(r, '記事'), updated: get(r, '更新日')
    }));
    /* 単価が行番号そのままの台帳は仮データとみなす */
    const placeholder = rows.length > 10 && rows.every((r, i) => r.price === i + 1);
    return { rows, placeholder };
  }

  /* 改定仕入 ÷ (1-粗利率) を指定の小数桁で切り上げ */
  function sellPrice(cost, margin, decimals) {
    if (cost === null) return null;
    const scale = Math.pow(10, decimals);
    const raw = +(cost / (1 - margin) * scale).toFixed(6);
    return Math.ceil(raw) / scale;
  }

  function compute(data, settings) {
    const { margin, decimals } = settings;
    if (!(margin >= 0 && margin < 1)) throw new Error('粗利率は0%以上100%未満にしてください');
    const price = c => sellPrice(c, margin, decimals);
    const byCode = new Map();
    for (const r of data.results) {
      if (!byCode.has(r.code)) byCode.set(r.code, []);
      byCode.get(r.code).push(r);
    }
    const info = new Map();
    for (const [code, list] of byCode) {
      const costs = list.map(r => r.new1).filter(v => v !== null);
      info.set(code, {
        code, name: list[0].name,
        maxCost: costs.length ? Math.max(...costs) : null,
        differs: new Set(costs).size > 1,
        stopped: !!(data.master && data.master.stopped.has(code))
      });
    }
    const rows = data.results.map(r => {
      const i = info.get(r.code);
      const calc1 = price(r.new1), top = price(i.maxCost);
      const keep = top !== null && r.sell !== null && r.sell > top;
      const notes = [];
      if (r.new1 === null) notes.push('改定価格が未定');
      if (r.sell === 0) notes.push('売単価0円');
      if (i.differs) notes.push('仕入先により改定価格が違う');
      if (r.new1 !== null && r.cost !== null && r.new1 < r.cost) notes.push('改定後のほうが安い');
      if (i.stopped) notes.push('中止品');
      if (keep) notes.push('現売単価のほうが高い');
      return Object.assign({}, r, {
        calc1, calc2: price(r.new2),
        proposal: top === null ? null : (keep ? r.sell : top),
        note: notes.join('、')
      });
    });

    const setLines = (data.bom || []).filter(b => info.has(b.part)).map(b => {
      const max = info.get(b.part).maxCost;
      return Object.assign({}, b, { newCost: max, increase: max === null ? null : (max - b.base) * b.qty });
    });
    const sets = new Map();
    for (const l of setLines) {
      if (!sets.has(l.parent)) sets.set(l.parent, { parent: l.parent, name: l.parentName, parts: 0, unknown: 0, increase: 0 });
      const s = sets.get(l.parent);
      s.parts++;
      if (l.increase === null) s.unknown++; else s.increase += l.increase;
    }

    const ledger = !data.ledger ? [] : data.ledger.rows.filter(e => info.has(e.code)).map(e => {
      const i = info.get(e.code);
      let judge, rate = null;
      if (i.maxCost === null) judge = '改定価格が未定';
      else if (data.ledger.placeholder) judge = '単価が仮';
      else if (!(e.price > 0)) judge = '単価0か空欄';
      else {
        rate = 1 - i.maxCost / e.price;
        judge = +rate.toFixed(6) >= margin ? '足りている' : '値上げ必要';
      }
      return {
        customer: e.customer, code: e.code, name: i.name,
        price: data.ledger.placeholder ? null : e.price,
        newPrice: price(i.maxCost), rate, judge, memo: e.memo, updated: e.updated,
        note: [e.lotUnit === '1' ? 'ロット単位がLOT' : '', i.stopped ? '中止品' : ''].filter(Boolean).join('、')
      };
    });

    /* 案内文の宛先候補ごとの品目 */
    const customers = new Map();
    const add = (customer, code, current) => {
      if (!customer) return;
      if (!customers.has(customer)) customers.set(customer, new Map());
      const m = customers.get(customer), i = info.get(code);
      if (!m.has(code) || current !== null) {
        m.set(code, { code, name: i.name, current, newPrice: price(i.maxCost), stopped: i.stopped });
      }
    };
    for (const r of data.results) add(r.customer, r.code, null);
    if (data.ledger) for (const e of data.ledger.rows) if (info.has(e.code)) add(e.customer, e.code, data.ledger.placeholder ? null : e.price);

    const summary = {
      rows: rows.length,
      codes: info.size,
      undecided: rows.filter(r => r.calc1 === null).length,
      zeroSell: rows.filter(r => r.sell === 0).length,
      supplierDiffers: [...info.values()].filter(i => i.differs).length,
      keep: rows.filter(r => r.note.includes('現売単価のほうが高い')).length,
      ledgerItems: new Set(ledger.map(l => l.code)).size
    };
    return { rows, setLines, sets: [...sets.values()], ledger, customers, summary, sellPrice: price };
  }

  root.Logic = { parseCsv, decodeCsv, plain, formatDate, parseResults, parseMaster, parseBom, parseLedger, sellPrice, compute };
  if (typeof module !== 'undefined') module.exports = root.Logic;
})(typeof window !== 'undefined' ? window : globalThis);
