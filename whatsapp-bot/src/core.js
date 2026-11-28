/* One workspace per WhatsApp number: wire lists, last analysis, cutting gap. Saved to DATA_DIR. */
'use strict';
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const E = require('./engine');
const { pct, now } = require('./report');

const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, '..', 'data');
try { fs.mkdirSync(DATA_DIR, { recursive: true }); } catch (e) { /* read-only disk: memory only */ }

/* ---------- reading wire-list files (same rules as the app) ---------- */
function decodeText(buf) {
  let t = buf.toString('utf8');
  if (t.indexOf('�') >= 0) t = buf.toString('latin1');
  return t;
}
function readWireFile(buf) {
  const head = buf.slice(0, 2048).toString('latin1').trim().toLowerCase();
  if (head.startsWith('<') || head.indexOf('<table') >= 0 || head.indexOf('<html') >= 0) return E.parseHtmlTable(decodeText(buf));
  const wb = XLSX.read(buf, { type: 'buffer' });
  for (const n of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: false, defval: '' }).map(r => r.map(c => String(c)));
    if (E.normalizeTable(rows)) return rows;
  }
  throw new Error('no sheet with an "End A" column: is this a wire list export?');
}
function roleFromCaption(caption) {
  const c = (caption || '').toLowerCase();
  if (/stock|matri|مخزون|ستوك/.test(c)) return 'Stock';
  if (/analy|launch|lanc|target|cible|nouveau|new|تحليل/.test(c)) return 'To analyse';
  return null;
}

class Session {
  constructor(id) {
    this.id = id; this.P = new E.Project(); this.settings = { lenTol: 0 };
    this.results = []; this.lastRun = null; this.gap = null; this.history = [];
  }
  file() { return path.join(DATA_DIR, this.id.replace(/\D/g, '') + '.json'); }
  save() {
    try {
      fs.writeFileSync(this.file(), JSON.stringify({ tables: this.P.tables, refs: this.P.refs, settings: this.settings, lastRun: this.lastRun, gapReq: this.gap ? this.gap.req : null, history: this.history.slice(-16) }));
    } catch (e) { /* memory only */ }
  }
  static load(id) {
    const s = new Session(id);
    try {
      const o = JSON.parse(fs.readFileSync(s.file(), 'utf8'));
      s.P.tables = o.tables || {}; s.P.refs = o.refs || []; s.settings = Object.assign(s.settings, o.settings || {}); s.history = o.history || [];
      if (o.lastRun) s.run(o.lastRun.targets, o.lastRun.stocks);
      if (o.gapReq) s.cuttingGap(o.gapReq.targets, o.gapReq.stocks, o.gapReq.fixedS);
    } catch (e) { /* new user */ }
    return s;
  }
  stockRefs() { return this.P.refs.filter(r => r.role === 'Stock').map(r => r.ref); }
  targetRefs() { return this.P.refs.filter(r => r.role !== 'Stock').map(r => r.ref); }
  /* "067R" or "240131067" finds 240131067R when it is the only match */
  resolve(list, pool) {
    pool = pool || this.P.refs.map(r => r.ref);
    const out = [], unknown = [];
    (list || []).forEach(q => {
      const Q = String(q).toUpperCase().trim(); if (!Q) return;
      if (pool.includes(Q)) { out.push(Q); return; }
      const m = pool.filter(r => r.indexOf(Q) >= 0);
      if (m.length === 1) out.push(m[0]); else unknown.push(q + (m.length > 1 ? ' (matches ' + m.slice(0, 4).join(', ') + (m.length > 4 ? '...' : '') + ')' : ''));
    });
    return { refs: [...new Set(out)], unknown };
  }
  /* ---------- actions ---------- */
  addFile(name, buf, caption) {
    const rows = readWireFile(buf);
    const n = E.normalizeTable(rows); const cols = n ? E.refColumns(n).length : 0;
    let role = roleFromCaption(caption);
    if (!role) role = cols >= 3 ? 'Stock' : 'To analyse';
    const added = this.P.addTable(name, rows, role);
    this.results = []; this.gap = null; this.lastRun = null;
    this.save();
    return { file: name, role, refs: added.map(a => a.ref), stockTotal: this.stockRefs().length, toAnalyseTotal: this.targetRefs().length };
  }
  listRefs() {
    return { stock: this.P.refs.filter(r => r.role === 'Stock').map(r => r.ref + ' ' + r.level + ' (' + r.wires + ' wires)'), toAnalyse: this.P.refs.filter(r => r.role !== 'Stock').map(r => r.ref + ' ' + r.level + ' (' + r.wires + ' wires)'), lengthToleranceMm: this.settings.lenTol };
  }
  setRole(refs, role) {
    const { refs: rs, unknown } = this.resolve(refs);
    rs.forEach(r => { this.P.ref(r).role = role === 'Stock' ? 'Stock' : 'To analyse'; });
    this.results = []; this.gap = null; this.lastRun = null; this.save();
    return { changed: rs, role, unknown };
  }
  remove(refs) {
    if (refs === 'all' || (Array.isArray(refs) && refs[0] === 'all')) { this.P = new E.Project(); this.results = []; this.gap = null; this.lastRun = null; this.save(); return { removed: 'all' }; }
    const { refs: rs, unknown } = this.resolve(refs);
    this.P.refs = this.P.refs.filter(r => !rs.includes(r.ref)); rs.forEach(r => this.P._cache.delete(r));
    this.results = []; this.gap = null; this.lastRun = null; this.save();
    return { removed: rs, unknown };
  }
  setTolerance(mm) { this.settings.lenTol = Math.max(0, Number(mm) || 0); this.results = []; this.gap = null; this.save(); return { lengthToleranceMm: this.settings.lenTol }; }
  run(targets, stocks) {
    const T = targets && targets.length ? this.resolve(targets) : { refs: this.targetRefs(), unknown: [] };
    const Sx = stocks && stocks.length ? this.resolve(stocks) : { refs: this.stockRefs(), unknown: [] };
    if (!T.refs.length) return { error: 'No ref to analyse. Send the wire list of the ref(s) to launch, or name them.' };
    if (!Sx.refs.length) return { error: 'No stock ref. Send the stock matrix export first.' };
    this.results = this.P.run(T.refs, Sx.refs, this.settings.lenTol);
    this.lastRun = { targets: T.refs, stocks: Sx.refs, at: now() };
    this.save();
    return this.runSummary(T.unknown.concat(Sx.unknown));
  }
  runSummary(unknown) {
    const lr = this.lastRun; if (!lr) return { error: 'No analysis yet.' };
    return {
      comparedWithStockRefs: lr.stocks.length, lengthToleranceMm: this.settings.lenTol, unknownRefs: unknown && unknown.length ? unknown : undefined,
      refs: lr.targets.map(t => {
        const rs = this.results.filter(r => r.tRef === t);
        return { ref: t, level: rs[0] ? rs[0].tLevel : '', top: rs.slice(0, 5).map(r => ({ rank: r.rank, stockRef: r.sRef, wireSimilarity: pct(r.sim), spliceGroupSimilarity: pct(r.gsim), wiresToAddOrChange: r.onlyT + r.design, wiresOnlyInStock: r.onlyS, spliceGroupsToRebuild: r.gImp + r.nSO, verdict: r.verdict })) };
      }),
    };
  }
  pair(t, s) {
    const T = this.resolve([t]).refs[0], Sr = this.resolve([s]).refs[0];
    if (!T || !Sr) return { error: 'Unknown ref: ' + (!T ? t : s) };
    let r = this.results.find(x => x.tRef === T && x.sRef === Sr);
    if (!r) { r = this.P.pair(T, Sr, this.settings.lenTol); if (r) r.rank = '-'; }
    if (!r) return { error: 'These refs cannot be compared.' };
    const imp = r.splices.filter(g => g.stat === 1 || g.stat === 2);
    const diff = r.wires.filter(w => w.st !== 5 && w.st !== 4);
    return {
      _pair: r,
      ref: T, stockRef: Sr, rank: r.rank, wireSimilarity: pct(r.sim), wires: { ref: r.nT, stock: r.nS, identical: r.ident, levelPnLengthOnly: r.level, designChange: r.design, onlyInRef: r.onlyT, onlyInStock: r.onlyS },
      spliceGroups: { total: r.nG, ok: r.gOK, impacted: r.gImp, onlyInStock: r.nSO, similarity: pct(r.gsim) }, verdict: r.verdict,
      spliceGroupsToRebuild: imp.slice(0, 12).map(g => g.spliceT + ' (' + g.status + '): ' + g.list), moreSpliceGroups: Math.max(0, imp.length - 12),
      wireDifferences: diff.slice(0, 12).map(w => (w.idT || w.idS) + ' ' + w.status + (w.dsg ? ': ' + w.dsg : '')), moreWireDifferences: Math.max(0, diff.length - 12),
    };
  }
  cuttingGap(targets, stocks, feedFrom) {
    const T = targets && targets.length ? this.resolve(targets).refs : (this.lastRun ? this.lastRun.targets : this.targetRefs());
    const Sx = stocks && stocks.length ? this.resolve(stocks).refs : (this.lastRun ? this.lastRun.stocks : this.stockRefs());
    const fixedS = feedFrom ? (this.resolve([feedFrom]).refs[0] || '') : '';
    if (!T.length) return { error: 'No ref to launch.' };
    if (!fixedS && !Sx.length) return { error: 'No stock ref to feed from.' };
    const g = this.P.cuttingGap(T, Sx, fixedS, this.settings.lenTol, false);
    g.req = { targets: T, stocks: Sx, fixedS, tol: this.settings.lenTol }; g.at = now();
    this.gap = g; this.save();
    return this.gapSummary();
  }
  gapSummary() {
    const g = this.gap; if (!g) return { error: 'No cutting gap yet.' };
    const byCat = {}; g.leads.forEach(L => { const k = E.CAT_TITLE[L.cat]; byCat[k] = (byCat[k] || 0) + L.qty; });
    return {
      refs: g.plan.length, spliceGroupsToRebuild: g.groups.length, leadsToCut: g.leads.length, wiresToCut: g.nWires, wiresByType: byCat,
      feedingPlan: g.plan.map(p => ({ ref: p.tRef, fedFrom: p.sRef, wireSimilarity: pct(p.sim), spliceGroupsToRebuild: p.nGroups, wiresToCut: p.nWires })),
      firstLeads: g.leads.slice(0, 10).map(L => L.ea + ' > ' + L.eb + ' ' + L.wire + ' ' + L.sec + ' ' + L.col + ' ' + (L.len == null ? '' : L.len + 'mm') + ' x' + L.qty),
    };
  }
}

const sessions = new Map();
function getSession(id) { if (!sessions.has(id)) sessions.set(id, Session.load(id)); return sessions.get(id); }
module.exports = { Session, getSession, readWireFile };
