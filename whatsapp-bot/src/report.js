/* Excel reports built on the server (same sheets and styling as the app's export page) */
'use strict';
const ExcelJS = require('exceljs');
const E = require('./engine');

const HEAD = 'FF26323E', NAV = 'FF1D2731';
const ST_FILL = { 1: 'FFFBE7E6', 2: 'FFE4EEFB', 3: 'FFFFF4D6', 4: 'FFE7ECEA', 5: 'FFE3F5E6' };
const ST_FONT = { 1: 'FFC9302C', 2: 'FF1F67C2', 3: 'FF9A6A00', 4: 'FF4C5866', 5: 'FF0A8F1F' };
const GS_MAP = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 5 };
const VERDICT_ST = v => v.startsWith('Equivalent') ? 5 : v === 'Very close' ? 2 : v === 'Close' ? 4 : v === 'Different' ? 1 : 3;
const pct = v => (v == null || isNaN(v)) ? '' : (v * 100).toFixed(1) + '%';
function colLetter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function now() { const d = new Date(); const p = n => String(n).padStart(2, '0'); return p(d.getDate()) + '/' + p(d.getMonth() + 1) + '/' + d.getFullYear() + ' ' + p(d.getHours()) + ':' + p(d.getMinutes()); }

function sheet(wb, name, cols, rows, opt) {
  opt = opt || {};
  const ws = wb.addWorksheet(name.slice(0, 31), { views: [{ state: 'frozen', ySplit: (opt.top || 0) + 1, xSplit: opt.xSplit || 0 }] });
  if (opt.title) { ws.mergeCells(1, 1, 1, Math.max(4, cols.length)); const c = ws.getCell(1, 1); c.value = opt.title; c.font = { bold: true, size: 13 }; ws.getRow(1).height = 22; }
  const hr = (opt.top || 0) + 1; const head = ws.getRow(hr);
  cols.forEach((c, i) => {
    const cell = head.getCell(i + 1); cell.value = c[0];
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 }; cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEAD } };
    cell.alignment = { vertical: 'middle', wrapText: true }; cell.border = { bottom: { style: 'thin', color: { argb: NAV } } };
    ws.getColumn(i + 1).width = c[1] || 14;
    if (c[2] === 'pct') ws.getColumn(i + 1).numFmt = '0.0%';
  });
  head.height = 30;
  rows.forEach(r => ws.addRow(r));
  if (rows.length) ws.autoFilter = { from: { row: hr, column: 1 }, to: { row: hr + rows.length, column: cols.length } };
  cols.forEach((c, i) => {
    if (c[2] === 'pct' && rows.length) {
      const L = colLetter(i + 1);
      ws.addConditionalFormatting({ ref: L + (hr + 1) + ':' + L + (hr + rows.length), rules: [{ type: 'dataBar', priority: 1, minLength: 0, maxLength: 100, cfvo: [{ type: 'num', value: 0 }, { type: 'num', value: 1 }], color: { argb: c[3] || 'FF84B9F3' } }] });
    }
  });
  return ws;
}
function statusCells(ws, col, firstRow, rows, stOf) {
  rows.forEach((r, i) => { const st = stOf(r); if (!st) return; const c = ws.getCell(firstRow + i, col); c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ST_FILL[st] } }; c.font = { bold: true, color: { argb: ST_FONT[st] }, size: 10 }; });
}
function targetsOf(results) { return [...new Set(results.map(r => r.tRef))]; }
function heatOrder(results, mode) {
  const ts = targetsOf(results); const ss = [...new Set(results.map(r => r.sRef))];
  const m = new Map(); results.forEach(r => m.set(r.tRef + '|' + r.sRef, r));
  const avg = s => { const v = ts.map(t => m.get(t + '|' + s)).filter(Boolean).map(r => r[mode]); return v.reduce((a, b) => a + b, 0) / (v.length || 1); };
  ss.sort((a, b) => avg(b) - avg(a) || (a < b ? -1 : 1));
  return { ts, ss, m };
}

function resultsSheet(wb, results) {
  const cols = [['Ref', 14], ['Ref level', 12], ['Stock ref', 14], ['Stock level', 12], ['Rank', 7], ['Wires ref', 9], ['Wires stock', 9], ['Matched', 9], ['Identical', 9], ['Level/PN/length only', 11], ['Design change', 9],
    ['Only in ref', 9], ['Only in stock ref', 9], ['Wire similarity', 12, 'pct'], ['Same-design similarity', 12, 'pct', 'FF6FD3A0'], ['Splice groups', 9], ['Splice groups OK', 9], ['Splice groups impacted', 10], ['Splice groups only in stock', 10], ['Splice-group similarity', 12, 'pct', 'FFF9B48A'], ['Verdict', 22]];
  const ws = sheet(wb, 'Results', cols, results.map(r => [r.tRef, r.tLevel, r.sRef, r.sLevel, r.rank, r.nT, r.nS, r.matched, r.ident, r.level, r.design, r.onlyT, r.onlyS, r.sim, r.sd, r.nG, r.gOK, r.gImp, r.nSO, r.gsim, r.verdict]), { xSplit: 3 });
  statusCells(ws, 21, 2, results, r => VERDICT_ST(r.verdict));
}
function rankingSheet(wb, results) {
  const ts = targetsOf(results); const rs = results.slice().sort((a, b) => ts.indexOf(a.tRef) - ts.indexOf(b.tRef) || a.rank - b.rank);
  const ws = sheet(wb, 'Ranking', [['Ref', 14], ['Rank', 7], ['Stock ref', 14], ['Stock level', 12], ['Wire similarity', 13, 'pct'], ['Splice-group similarity', 13, 'pct', 'FFF9B48A'], ['Wires to add or change', 12], ['Wires only in stock', 12], ['Splice groups to rebuild', 12], ['Verdict', 22]],
    rs.map(r => [r.tRef, r.rank, r.sRef, r.sLevel, r.sim, r.gsim, r.onlyT + r.design, r.onlyS, r.gImp + r.nSO, r.verdict]), { xSplit: 1 });
  rs.forEach((r, i) => { if (r.rank === 1) ws.getRow(i + 2).font = { bold: true }; });
  statusCells(ws, 10, 2, rs, r => VERDICT_ST(r.verdict));
}
function heatSheet(wb, results, mode, name) {
  const { ts, ss, m } = heatOrder(results, mode);
  const rows = ss.map(s => { const v = ts.map(t => { const r = m.get(t + '|' + s); return r ? r[mode] : null; }); const ok = v.filter(x => x != null); return [s].concat(v).concat([ok.reduce((a, b) => a + b, 0) / (ok.length || 1)]); });
  const ws = sheet(wb, name, [['Stock ref \\ ref', 16]].concat(ts.map(t => [t, 12])).concat([['Average', 10]]), rows, { xSplit: 1 });
  for (let c = 2; c <= ts.length + 2; c++) ws.getColumn(c).numFmt = '0.0%';
  if (rows.length) ws.addConditionalFormatting({ ref: 'B2:' + colLetter(ts.length + 1) + (rows.length + 1), rules: [{ type: 'colorScale', priority: 1, cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }], color: [{ argb: 'FFF4F8FD' }, { argb: 'FFB9D7F8' }, { argb: 'FF4F97E8' }] }] });
}
function spliceSheet(wb, prs, name) {
  const rr = []; prs.forEach(r => r.splices.forEach(g => rr.push({ r, g })));
  const ws = sheet(wb, name, [['Ref', 14], ['Stock ref', 14], ['Pair rank', 7], ['Splice (ref)', 16], ['Splice (stock)', 16], ['Circuit', 14], ['Wires ref', 8], ['Wires stock', 8], ['Identical', 8], ['Level/PN only', 9], ['Design change', 9], ['Removed', 8], ['Added', 8], ['Moved', 8], ['Group status', 26], ['Wires concerned', 70]],
    rr.map(({ r, g }) => [r.tRef, r.sRef, r.rank, g.spliceT, g.spliceS, g.circuit, g.nT, g.nS, g.ident, g.level, g.design, g.removed, g.added, g.moved, g.status, g.list]), { xSplit: 2 });
  statusCells(ws, 15, 2, rr, x => GS_MAP[x.g.stat]);
}
function wireSheet(wb, prs, name) {
  const rr = []; prs.forEach(r => r.wires.forEach(w => rr.push({ r, w })));
  const ws = sheet(wb, name, [['Ref', 14], ['Stock ref', 14], ['Pair rank', 7], ['Status', 18], ['Wire ID ref', 16], ['Wire ID stock', 16], ['Splice group(s) ref', 16], ['Splice group(s) stock', 16], ['Splice group status', 22], ['Colour', 8], ['Section', 8], ['Wire type ref', 12], ['Wire type stock', 12],
    ['From', 16], ['Cav', 6], ['To', 16], ['Cav', 6], ['Length ref', 9], ['Length stock', 9], ['Delta length', 9], ['Terminal A', 14], ['Seal A', 12], ['Terminal B', 14], ['Seal B', 12], ['Design differences', 40], ['Level / PN / length differences', 40]],
    rr.map(({ r, w }) => [r.tRef, r.sRef, r.rank, w.status, w.idT, w.idS, w.grpT, w.grpS, w.grpStatus, w.col, w.sec, w.matT, w.matS, w.from, w.cavA, w.to, w.cavB, w.lenT, w.lenS, w.dLen, w.TA, w.SA, w.TB, w.SB, w.dsg, w.lvl]), { xSplit: 2 });
  statusCells(ws, 4, 2, rr, x => x.w.st);
}
function gapSheets(wb, g) {
  if (!g) return;
  sheet(wb, 'Gap feeding plan', [['Ref to launch', 14], ['Level', 12], ['Fed from stock ref', 16], ['Stock level', 12], ['Wire similarity', 13, 'pct'], ['Splice groups to rebuild', 12], ['Wires to cut', 10], ['Choice', 26]],
    g.plan.map(p => [p.tRef, p.tLevel, p.sRef, p.sLevel, p.sim, p.nGroups, p.nWires, p.mode]), { title: 'Cutting gap computed ' + (g.at || now()) + ', tolerance ' + g.req.tol + ' mm', top: 1 });
  const ws = sheet(wb, 'Gap splices to rebuild', [['Ref', 14], ['Stock ref', 14], ['Splice (ref)', 16], ['Splice (stock)', 16], ['Circuit', 14], ['Status', 24], ['Wires in group', 9], ['Removed', 8], ['Added', 8], ['Moved', 8], ['Changed', 8], ['Wires concerned', 70]],
    g.groups.map(x => [x.tRef, x.sRef, x.spliceT, x.spliceS, x.circuit, x.status, x.nT, x.removed, x.added, x.moved, x.design, x.list]));
  statusCells(ws, 6, 2, g.groups, x => GS_MAP[x.stat]);
  const ws2 = sheet(wb, 'Gap wires to cut', [['Category', 24], ['End A', 18], ['End B', 18], ['Wire', 12], ['Section', 8], ['Colour', 8], ['Cut length (mm)', 10], ['Terminal A', 14], ['Seal A', 12], ['Terminal B', 14], ['Seal B', 12], ['Qty', 6], ['For ref(s)', 30], ['Splice group', 16], ['Gap', 50]],
    g.leads.map(L => [E.CAT_TITLE[L.cat], L.ea, L.eb, L.wire, L.sec, L.col, L.len, L.TA, L.SA, L.TB, L.SB, L.qty, L.refs.join(', '), L.group, L.gap]));
  statusCells(ws2, 1, 2, g.leads, L => ({ 1: 1, 2: 3, 4: 2 })[L.cat]);
}
function summarySheet(wb, sess) {
  const ws = wb.addWorksheet('Summary');
  ws.getColumn(1).width = 26; ws.getColumn(2).width = 18; [3, 4, 5, 6, 7, 8].forEach(c => ws.getColumn(c).width = 16);
  ws.getCell('A1').value = 'Harness wire comparison'; ws.getCell('A1').font = { bold: true, size: 16 };
  ws.getCell('A2').value = 'Sent by the WhatsApp assistant on ' + now(); ws.getCell('A2').font = { color: { argb: 'FF4C5866' } };
  const lr = sess.lastRun, g = sess.gap;
  const kv = [['Last run', lr ? lr.at : 'not run'], ['Refs analysed', lr ? lr.targets.join(', ') : ''], ['Stock refs compared', lr ? lr.stocks.length : ''], ['Comparisons', sess.results.length], ['Length tolerance (mm)', sess.settings.lenTol],
    ['Cutting gap', g ? g.plan.length + ' ref(s): ' + g.groups.length + ' splice groups to rebuild, ' + g.leads.length + ' leads to cut (' + g.nWires + ' wires)' : 'not computed']];
  kv.forEach((x, i) => { ws.getCell(4 + i, 1).value = x[0]; ws.getCell(4 + i, 1).font = { bold: true }; ws.getCell(4 + i, 2).value = x[1]; });
  let r = 5 + kv.length;
  ws.getCell(r, 1).value = 'Best stock ref for each ref'; ws.getCell(r, 1).font = { bold: true, size: 12 }; r++;
  ['Ref', 'Best stock ref', 'Wire similarity', 'Splice-group similarity', 'Wires to add or change', 'Splice groups to rebuild', 'Second best', 'Verdict'].forEach((h, i) => { const c = ws.getCell(r, i + 1); c.value = h; c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HEAD } }; c.alignment = { wrapText: true, vertical: 'middle' }; });
  ws.getRow(r).height = 30; r++;
  targetsOf(sess.results).forEach(t => {
    const rs = sess.results.filter(x => x.tRef === t); const b = rs[0]; if (!b) return;
    [t, b.sRef, b.sim, b.gsim, b.onlyT + b.design, b.gImp + b.nSO, rs[1] ? rs[1].sRef + ' (' + pct(rs[1].sim) + ')' : '', b.verdict].forEach((x, i) => { const c = ws.getCell(r, i + 1); c.value = x; if (i === 2 || i === 3) c.numFmt = '0.0%'; });
    const c = ws.getCell(r, 8); const st = VERDICT_ST(b.verdict); c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ST_FILL[st] } }; c.font = { bold: true, color: { argb: ST_FONT[st] } };
    r++;
  });
}

async function fullReport(sess) {
  const wb = new ExcelJS.Workbook(); wb.creator = 'Harness Wire Comparison';
  summarySheet(wb, sess);
  sheet(wb, 'Ref index', [['Ref', 14], ['Level', 12], ['Role', 12], ['Wires', 8], ['Source file', 50]], sess.P.refs.map(r => [r.ref, r.level, r.role, r.wires, r.file]));
  if (sess.results.length) {
    resultsSheet(wb, sess.results); rankingSheet(wb, sess.results);
    heatSheet(wb, sess.results, 'sim', 'Heatmap wires'); heatSheet(wb, sess.results, 'gsim', 'Heatmap splice groups');
    spliceSheet(wb, sess.results, 'Splice groups'); wireSheet(wb, sess.results, 'Wire diff');
  }
  gapSheets(wb, sess.gap);
  return Buffer.from(await wb.xlsx.writeBuffer());
}
async function gapReport(sess) {
  const wb = new ExcelJS.Workbook(); wb.creator = 'Harness Wire Comparison'; gapSheets(wb, sess.gap);
  return Buffer.from(await wb.xlsx.writeBuffer());
}
async function pairReport(r, tol) {
  const wb = new ExcelJS.Workbook(); wb.creator = 'Harness Wire Comparison';
  const ws = wb.addWorksheet('Summary'); ws.getColumn(1).width = 30; ws.getColumn(2).width = 22;
  ws.getCell('A1').value = r.tRef + ' against stock ref ' + r.sRef; ws.getCell('A1').font = { bold: true, size: 15 };
  ws.getCell('A2').value = 'Sent by the WhatsApp assistant on ' + now() + ', length tolerance ' + tol + ' mm';
  [['Ref level', r.tLevel], ['Stock level', r.sLevel], ['Rank', r.rank], ['Wire similarity', r.sim], ['Same-design similarity', r.sd], ['Wires ref / stock', r.nT + ' / ' + r.nS], ['Matched', r.matched], ['Identical', r.ident], ['Level / PN / length only', r.level], ['Design change', r.design], ['Only in ref (to add)', r.onlyT], ['Only in stock ref (to remove)', r.onlyS],
    ['Splice groups', r.nG], ['Splice groups OK', r.gOK], ['Splice groups impacted', r.gImp], ['Splice groups only in stock', r.nSO], ['Splice-group similarity', r.gsim], ['Verdict', r.verdict]]
    .forEach((x, i) => { ws.getCell(4 + i, 1).value = x[0]; ws.getCell(4 + i, 1).font = { bold: true }; const c = ws.getCell(4 + i, 2); c.value = x[1]; if (/similarity/.test(x[0])) c.numFmt = '0.0%'; });
  spliceSheet(wb, [r], 'Splice groups'); wireSheet(wb, [r], 'Wire diff');
  return Buffer.from(await wb.xlsx.writeBuffer());
}
module.exports = { fullReport, gapReport, pairReport, pct, now };
