/* Statement parsers. Each returns a plain description of what the file contains:
   { kind, label, period, assets: [...], txns: [...], schedule: [...] }
   Assets are matched to existing ones by ISIN (or name for funds) when importing. */
(function (root) {
  const MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11 };
  const pad = n => String(n).padStart(2, '0');
  const isoOf = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());

  function toIso(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return isoOf(v);
    if (typeof v === 'number') { // Excel serial date
      const d = new Date(Math.round((v - 25569) * 864e5));
      return isoOf(new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
    }
    const s = String(v).trim();
    let m = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/.exec(s);          // 24-09-2025 or 24/09/2025
    if (m) return `${m[3]}-${pad(+m[2])}-${pad(+m[1])}`;
    m = /^(\d{1,2})[ -]([A-Za-z]{3,4})[ -](\d{4})$/.exec(s);          // 06 Nov 2026
    if (m && MON[m[2].toLowerCase()] != null) return `${m[3]}-${pad(MON[m[2].toLowerCase()] + 1)}-${pad(+m[1])}`;
    m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
    if (m) return `${m[1]}-${m[2]}-${m[3]}`;
    return null;
  }
  const num = v => typeof v === 'number' ? v : (parseFloat(String(v == null ? '' : v).replace(/[^0-9.\-]/g, '')) || 0);
  const r2 = v => Math.round(v * 100) / 100;
  const r4 = v => Math.round(v * 1e4) / 1e4;
  const clean = s => String(s == null ? '' : s).trim();

  function rows(ws, XLSX) { return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true }); }
  function findRow(rs, pred, from = 0) { for (let i = from; i < rs.length; i++) if (rs[i] && pred(rs[i].map(clean))) return i; return -1; }
  function colIndex(header, name) { return header.findIndex(h => clean(h).toLowerCase() === name.toLowerCase()); }
  function colLike(header, part) { return header.findIndex(h => clean(h).toLowerCase().includes(part.toLowerCase())); }

  /* ---------- Groww stocks P&L ---------- */
  function growwStocks(wb, XLSX) {
    const ws = wb.Sheets['Trade Level']; if (!ws) return null;
    const rs = rows(ws, XLSX);
    const title = rs.map(r => clean(r && r[0])).find(t => /P&L Statement for stocks from/i.test(t)) || '';
    const pm = /from\s+(\S+)\s+TO\s+(\S+)/i.exec(title);
    if (!pm) return null;
    const period = { from: toIso(pm[1]), to: toIso(pm[2]) };
    const totalRow = rs.find(r => r && clean(r[0]) === 'Total' && typeof r[1] === 'number');
    const charges = totalRow ? r2(totalRow[1]) : 0;

    const assets = {}, buys = {}, sells = {};
    const addAsset = (name, isin, close) => {
      const a = assets[isin] || (assets[isin] = { key: isin, isin, name, type: /^INF/.test(isin) || /ETF|BEES/i.test(name) ? 'ETF' : 'Stock', source: 'NSE', price: null });
      if (close != null) { a.price = close; a.priceDate = period.to; }
    };
    const add = (map, isin, date, price, qty, value, note) => {
      const k = isin + '|' + date + '|' + price;
      const t = map[k] || (map[k] = { isin, date, price, units: 0, amount: 0, notes: new Set() });
      t.units += qty; t.amount += value; if (note) t.notes.add(note);
    };
    let realised = 0, intraday = 0;
    const parseSection = (startLabel, isRealised) => {
      const l = findRow(rs, r => r[0] === startLabel); if (l < 0) return;
      const s = findRow(rs, r => r[0] === 'Stock name', l) - 1; if (s < l - 1) return;
      const h = rs[s + 1].map(clean);
      const c = { name: colIndex(h, 'Stock name'), isin: colIndex(h, 'ISIN'), qty: colIndex(h, 'Quantity'), bd: colIndex(h, 'Buy date'),
        bp: colIndex(h, 'Buy price'), bv: colIndex(h, 'Buy value'), sd: colLike(h, isRealised ? 'Sell date' : 'Closing date'),
        sp: colLike(h, isRealised ? 'Sell price' : 'Closing price'), sv: colLike(h, isRealised ? 'Sell value' : 'Closing value'), rm: colIndex(h, 'Remark') };
      for (let i = s + 2; i < rs.length; i++) {
        const r = rs[i]; if (!r || !clean(r[c.isin]) || !/^IN[A-Z0-9]{10}$/.test(clean(r[c.isin]))) break;
        const isin = clean(r[c.isin]), name = clean(r[c.name]), qty = num(r[c.qty]);
        const bd = toIso(r[c.bd]), remark = clean(r[c.rm]);
        addAsset(name, isin, isRealised ? null : num(r[c.sp]));
        if (bd) add(buys, isin, bd, num(r[c.bp]), qty, num(r[c.bv]), remark);
        if (isRealised) {
          realised++; if (/intraday/i.test(remark)) intraday++;
          add(sells, isin, toIso(r[c.sd]), num(r[c.sp]), qty, num(r[c.sv]), /intraday/i.test(remark) ? 'Intraday trade' : '');
        }
      }
    };
    parseSection('Realised trades', true);
    parseSection('Unrealised trades', false);
    const txns = [];
    Object.values(buys).forEach(t => txns.push({ asset: t.isin, type: 'Buy', date: t.date, units: r4(t.units), amount: r2(t.amount),
      key: `g:${t.isin}:B:${t.date}:${t.price}`, notes: [...t.notes].filter(Boolean).join(', '), topup: true }));
    Object.values(sells).forEach(t => txns.push({ asset: t.isin, type: 'Sell', date: t.date, units: r4(t.units), amount: r2(t.amount),
      key: `g:${t.isin}:S:${t.date}:${t.price}`, notes: [...t.notes].filter(Boolean).join(', '), topup: true }));
    if (charges) txns.push({ asset: '__CHARGES__', type: 'Charges', date: period.to, units: '', amount: charges,
      key: `g:charges:${period.from}:${period.to}`, notes: `Groww charges ${period.from} to ${period.to}` });
    return { kind: 'groww-stocks', label: 'Groww stocks P&L', period, assets: Object.values(assets), txns, schedule: [],
      stats: { lots: realised, intraday, open: Object.values(assets).filter(a => a.price != null).length, charges } };
  }

  /* ---------- Groww mutual fund order history ---------- */
  function growwFunds(wb, XLSX) {
    const ws = wb.Sheets['Transactions']; if (!ws) return null;
    const rs = rows(ws, XLSX);
    const hi = findRow(rs, r => r[0] === 'Scheme Name' && r.some(x => x === 'Transaction Type')); if (hi < 0) return null;
    const title = rs.map(r => clean(r && r[0])).find(t => /^TRANSACTIONS FROM/i.test(t)) || '';
    const pm = /FROM\s+(.+?)\s+TO\s+(.+)$/i.exec(title);
    const period = pm ? { from: toIso(pm[1].replace(/^(\w{3}) (\d{1,2}) (\d{4})$/, '$2 $1 $3')), to: toIso(pm[2].replace(/^(\w{3}) (\d{1,2}) (\d{4})$/, '$2 $1 $3')) } : {};
    const h = rs[hi].map(clean);
    const c = { name: colIndex(h, 'Scheme Name'), type: colIndex(h, 'Transaction Type'), units: colIndex(h, 'Units'), nav: colIndex(h, 'NAV'), amt: colIndex(h, 'Amount'), date: colIndex(h, 'Date') };
    const assets = {}, txns = [];
    for (let i = hi + 1; i < rs.length; i++) {
      const r = rs[i]; if (!r || !clean(r[c.name])) continue;
      const name = clean(r[c.name]), raw = clean(r[c.type]).toUpperCase(), date = toIso(r[c.date]);
      if (!date) continue;
      const type = /REDEEM|SWITCH[ _-]?OUT|SELL/.test(raw) ? 'Sell' : /DIVIDEND|IDCW/.test(raw) && !/REINVEST/.test(raw) ? 'Dividend' : 'Buy';
      assets[name] = assets[name] || { key: name, isin: '', name, type: 'Mutual fund', source: 'AMFI', price: null };
      const units = r4(num(r[c.units])), amount = r2(num(r[c.amt]));
      txns.push({ asset: name, type, date, units: type === 'Dividend' ? '' : units, amount,
        key: `m:${name.toLowerCase().replace(/[^a-z0-9]+/g, '')}:${type[0]}:${date}:${units}:${amount}`, notes: raw === 'PURCHASE' || raw === 'REDEEM' ? '' : raw });
    }
    return { kind: 'groww-funds', label: 'Groww mutual fund orders', period, assets: Object.values(assets), txns, schedule: [],
      stats: { orders: txns.length, funds: Object.keys(assets).length } };
  }

  /* ---------- Wint Wealth master report ---------- */
  function wint(wb, XLSX) {
    const inv = wb.Sheets['Investment Summary Report'], rep = wb.Sheets['Repayment Summary Report'];
    if (!inv) return null;
    const assets = {}, txns = [], schedule = [];
    const asset = (name, isin) => assets[isin] || (assets[isin] = { key: isin, isin, name, type: 'Bond', source: 'Manual', price: null });

    // Purchases (one table per financial year)
    const ri = rows(inv, XLSX);
    for (let i = 0; i < ri.length; i++) {
      const h = (ri[i] || []).map(clean);
      if (h[0] !== 'Bond Name' || colIndex(h, 'ISIN') < 0) continue;
      const c = { name: 0, isin: colIndex(h, 'ISIN'), units: colLike(h, 'Units'), inv: colIndex(h, 'Invested Amount'), face: colIndex(h, 'Face Value'),
        date: colIndex(h, 'Date of Investment'), mat: colIndex(h, 'Maturity Date'), xirr: colIndex(h, 'XIRR'), fi: colLike(h, 'Interest Payment'), fp: colLike(h, 'Principal Repayment') };
      for (let j = i + 1; j < ri.length; j++) {
        const r = ri[j]; if (!r || !/^IN[A-Z0-9]{10}$/.test(clean(r[c.isin]))) break;
        const isin = clean(r[c.isin]), units = num(r[c.units]), date = toIso(r[c.date]);
        const a = asset(clean(r[c.name]), isin);
        a.price = units ? r2(num(r[c.face]) / units) : null; a.priceDate = date;
        a.maturity = toIso(r[c.mat]); a.coupon = num(r[c.xirr]) > 1 ? num(r[c.xirr]) / 100 : num(r[c.xirr]);
        a.frequency = clean(r[c.fi]); a.notes = 'Principal repaid: ' + clean(r[c.fp]);
        txns.push({ asset: isin, type: 'Buy', date, units, amount: r2(num(r[c.inv])), key: `w:${isin}:B:${date}`, notes: 'Wint Wealth' });
      }
    }
    // Payouts received
    if (rep) {
      const rr = rows(rep, XLSX);
      for (let i = 0; i < rr.length; i++) {
        const h = (rr[i] || []).map(clean);
        if (h[0] !== 'Date' || colLike(h, 'Principal Repaid') < 0) continue;
        const c = { date: 0, name: colLike(h, 'Name Of Bond'), isin: colIndex(h, 'ISIN'), prin: colLike(h, 'Principal Repaid'),
          gross: colLike(h, 'Before TDS'), tds: colLike(h, 'TDS Deducted') };
        for (let j = i + 1; j < rr.length; j++) {
          const r = rr[j]; if (!r || !/^IN[A-Z0-9]{10}$/.test(clean(r[c.isin]))) break;
          const isin = clean(r[c.isin]), date = toIso(r[c.date]);
          asset(clean(r[c.name]), isin);
          const prin = r2(num(r[c.prin])), gross = r2(num(r[c.gross])), tds = r2(num(r[c.tds]));
          if (gross) txns.push({ asset: isin, type: 'Interest', date, units: '', amount: gross, key: `w:${isin}:I:${date}`, notes: tds ? `TDS ₹${tds}` : '' });
          if (prin) txns.push({ asset: isin, type: 'Principal', date, units: '', amount: prin, key: `w:${isin}:P:${date}`, notes: '' });
        }
      }
    }
    // Upcoming payouts
    const up = wb.Sheets['Upcoming Cashflow Statement'];
    if (up) {
      const ru = rows(up, XLSX);
      const hi = findRow(ru, r => r[0] === 'Name Of Bond' && r.includes('ISIN'));
      if (hi >= 0) {
        const h = ru[hi].map(clean);
        const c = { isin: colIndex(h, 'ISIN'), date: colIndex(h, 'Date'), prin: colLike(h, 'Principal Repaid'), gross: colLike(h, 'Before TDS') };
        for (let j = hi + 1; j < ru.length; j++) {
          const r = ru[j]; if (!r || !/^IN[A-Z0-9]{10}$/.test(clean(r[c.isin]))) continue;
          const isin = clean(r[c.isin]), date = toIso(r[c.date]);
          if (!date) continue;
          schedule.push({ asset: isin, date, principal: r2(num(r[c.prin])), interest: r2(num(r[c.gross])), key: `w:${isin}:U:${date}` });
        }
      }
    }
    const today = isoOf(new Date());
    return { kind: 'wint', label: 'Wint Wealth report', period: {}, assets: Object.values(assets), txns, schedule,
      stats: { bonds: Object.keys(assets).length, payouts: txns.filter(t => t.type !== 'Buy').length, upcoming: schedule.filter(s => s.date >= today).length } };
  }

  function detect(wb, XLSX) {
    if (wb.Sheets['Trade Level']) return growwStocks(wb, XLSX);
    if (wb.Sheets['Investment Summary Report']) return wint(wb, XLSX);
    if (wb.Sheets['Transactions']) return growwFunds(wb, XLSX);
    return null;
  }

  root.Importers = { detect, toIso };
})(typeof window !== 'undefined' ? window : globalThis);
