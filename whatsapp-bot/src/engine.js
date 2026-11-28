/* Harness wire comparison engine - JavaScript port of the Excel/VBA tool (modEngine + modMail).
   Works in the browser and in Node (module.exports). */
(function (root) {
  'use strict';
  const ARW = '→';
  const ST = { ONLY_T: 1, ONLY_S: 2, DESIGN: 3, LEVEL: 4, IDENT: 5 };
  const ST_NAME = { 1: 'Only in target', 2: 'Only in stock ref', 3: 'Design change', 4: 'Level/PN/length only', 5: 'Identical' };
  const GS = { IMPACT: 1, NOTFOUND: 2, ONLYS: 3, LEVEL: 4, IDENT: 5 };
  const GS_NAME = { 1: 'IMPACTED', 2: 'NOT FOUND in stock ref', 3: 'Only in stock ref', 4: 'Same wires - level/PN changes', 5: 'Identical' };
  const CAT = { NEW: 1, LEAD: 2, ASM: 4 };
  const CAT_TITLE = { 1: 'New wires - not in the stock ref', 2: 'Lead changed - wire type / section / colour / length / terminal / seal', 4: 'Assembly-only change (connector / cavity / splice end)' };
  const FIELDS = ['End A', 'End B', 'Splice', 'Wire', 'Colour', 'Cut Length (mm)', 'Twist Pitch', 'Terminal A', 'Seal A',
    'Conn Ref A', 'Conn No A', 'Conn Name A', 'Cavity A', 'Terminal B', 'Seal B', 'Conn Ref B', 'Conn No B', 'Conn Name B', 'Cavity B'];
  const KEYS = ['EA', 'EB', 'SPL', 'WIRE', 'COL', 'LEN', 'TP', 'TA', 'SA', 'CRA', 'CNA', 'NMA', 'CVA', 'TB', 'SB', 'CRB', 'CNB', 'NMB', 'CVB'];

  /* ---------------- text helpers ---------------- */
  function txt(v) {
    if (v === null || v === undefined) return '';
    return String(v).replace(/ /g, ' ').replace(/\t/g, ' ').trim();
  }
  function squeeze(s) { return txt(s).replace(/\s+/g, ' '); }
  function U(s) { return String(s).toUpperCase(); }
  function val(s) { const m = /^\s*[-+]?(\d+\.?\d*|\.\d+)/.exec(String(s || '')); return m ? parseFloat(m[0]) : 0; }
  function addTxt(s, t) { return s ? s + '; ' + t : t; }
  function inList(lst, item) { if (!item || !lst) return false; return ('|' + U(lst) + '|').indexOf('|' + U(item) + '|') >= 0; }
  function nz(s) { return s === '' ? '-' : s; }
  function padNum(s, w) { return /^\d+$/.test(s) && s.length < w ? '0'.repeat(w - s.length) + s : s; }
  function fmtNum(n) { return Number.isInteger(n) ? String(n) : String(Math.round(n * 1000) / 1000); }

  /* ---------------- table parsing (HTML .xls exports) ---------------- */
  function decodeEntities(s) {
    return s.replace(/&nbsp;/gi, ' ').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>').replace(/&quot;/gi, '"')
      .replace(/&#39;|&apos;/gi, "'").replace(/&#x([0-9a-f]+);/gi, (m, h) => String.fromCharCode(parseInt(h, 16)))
      .replace(/&#(\d+);/g, (m, d) => String.fromCharCode(+d)).replace(/&amp;/gi, '&');
  }
  function parseHtmlTable(html) {
    const rows = [];
    const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
    const tdRe = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi;
    let m;
    while ((m = trRe.exec(html))) {
      const cells = [];
      let c;
      tdRe.lastIndex = 0;
      while ((c = tdRe.exec(m[1]))) {
        cells.push(decodeEntities(c[1].replace(/<[^>]*>/g, '')).replace(/[\s ]+/g, ' ').trim());
      }
      if (cells.length) rows.push(cells);
    }
    const w = rows.reduce((a, r) => Math.max(a, r.length), 0);
    rows.forEach(r => { while (r.length < w) r.push(''); });
    return rows;
  }
  /* finds the header row (cell "End A") and returns rows starting at it */
  function normalizeTable(rows) {
    for (let r = 0; r < Math.min(rows.length, 30); r++) {
      if (rows[r].some(c => squeeze(c) === 'End A')) {
        return rows.slice(r).map(row => row.map(c => squeeze(c)));
      }
    }
    return null;
  }
  /* list of ref columns: after "Cavity B" */
  function refColumns(table) {
    const hdr = table[0];
    const cb = hdr.findIndex(h => U(squeeze(h)) === 'CAVITY B');
    const out = [];
    if (cb < 0) return out;
    for (let c = cb + 1; c < hdr.length; c++) {
      const h = squeeze(hdr[c]);
      if (!h) continue;
      const p = h.indexOf(' ');
      out.push({ col: c, ref: p > 0 ? h.slice(0, p) : h, level: p > 0 ? h.slice(p + 1) : '' });
    }
    return out;
  }

  /* ---------------- wire loading ---------------- */
  function nCore(code) {
    const c = U(String(code).replace(/ /g, ''));
    if (c.length >= 8 && c[0] === 'T' && c.substr(6, 2) === 'SH' && /\d/.test(c[5])) return parseInt(c[5], 10) + 1;
    return 2;
  }
  function canonSplice(sp) {
    if (sp.length < 3) return sp;
    const l = U(sp.slice(-1));
    if ((l === 'M' || l === 'D') && sp.indexOf('.') >= 0 && /\d/.test(sp.substr(sp.length - 2, 1))) return 'Joint ' + sp.slice(0, -1);
    return sp;
  }
  function findCol(table, name) {
    const hdr = table[0];
    for (let c = 0; c < hdr.length; c++) if (U(squeeze(hdr[c])) === U(name)) return c;
    return -1;
  }
  function loadRef(table, col) {
    const cols = FIELDS.map(f => findCol(table, f));
    const sel = [];
    for (let r = 1; r < table.length; r++) {
      const v = txt(table[r][col]);
      if (v !== '' && v !== '0') sel.push(r);
    }
    const usw = new Set();
    sel.forEach(r => { const sp = txt(table[r][cols[2]]); if (U(sp.slice(0, 4)) === 'USW ') usw.add(U(sp.slice(4))); });
    const nodeName = cr => (usw.has(U(cr)) ? 'USW ' : 'Node ') + cr;
    const W = [];
    const fill = (r, grp) => {
      const w = {};
      KEYS.forEach((k, f) => { w[k] = cols[f] >= 0 ? txt(table[r][cols[f]]) : ''; });
      w.TWG = grp;
      let nA = '', nB = '';
      if (w.CRA && !w.CNA && !w.NMA) nA = nodeName(w.CRA);
      if (!nA && !w.CRA && !w.CVA && w.SPL) nA = canonSplice(w.SPL);
      if (w.CRB && !w.CNB && !w.NMB) nB = nodeName(w.CRB);
      let nodes = nA;
      if (nB && !inList(nodes, nB)) nodes = nodes ? nodes + '|' + nB : nB;
      if (w.SPL) { const cs = canonSplice(w.SPL); if (!inList(nodes, cs)) nodes = nodes ? nodes + '|' + cs : cs; }
      w.NODEA = nA; w.NODEB = nB; w.NODES = nodes;
      const eA = nA ? 'SPLICE' : (!w.CRA && !w.CVA ? 'OPEN' : w.CRA + '/' + w.CVA);
      const eB = nB ? 'SPLICE' : (!w.CRB && !w.CVB ? 'OPEN' : w.CRB + '/' + w.CVB);
      w.EPA = eA; w.EPB = eB;
      const wr = squeeze(w.WIRE); const p = wr.lastIndexOf(' ');
      if (p > 0) { w.MAT = wr.slice(0, p); w.SEC = wr.slice(p + 1); } else { w.MAT = ''; w.SEC = wr; }
      w.ID = w.EA + '|' + w.EB;
      w.RK = (eA <= eB ? eA + '~' + eB : eB + '~' + eA) + '|' + w.COL + '|' + w.SEC;
      W.push(w);
    };
    let i = 0;
    while (i < sel.length) {
      const r = sel[i];
      const ea = txt(table[r][cols[0]]);
      if (ea.charAt(0) === '*') {
        const grp = txt(table[r][cols[3]]);
        const kids = nCore(grp);
        for (let q = 1; q <= kids; q++) { if (i + q >= sel.length) break; fill(sel[i + q], grp); }
        i += 1 + kids;
      } else { fill(r, ''); i += 1; }
    }
    return W;
  }

  /* ---------------- pair comparison ---------------- */
  function compareEnd(side, tNode, tCR, tCV, sNode, sCR, sCV, mapT, o) {
    if (tNode && sNode) {
      if ((mapT.get(U(tNode)) || '') === sNode) {
        if (tNode !== sNode) o.lvl = addTxt(o.lvl, 'Splice ' + side + ' renumbered ' + tNode + ARW + sNode);
      } else o.dsg = addTxt(o.dsg, 'Splice ' + side + ' ' + tNode + ARW + sNode);
    } else if (!tNode && !sNode) {
      if (tCR !== sCR || tCV !== sCV) o.dsg = addTxt(o.dsg, 'End ' + side + ' ' + tCR + '/' + tCV + ARW + sCR + '/' + sCV);
    } else {
      o.dsg = addTxt(o.dsg, 'End ' + side + ' ' + (tNode || tCR + '/' + tCV) + ARW + (sNode || sCR + '/' + sCV));
    }
  }
  function compareEnds(t, s, swp, mapT) {
    const o = { dsg: '', lvl: '' };
    if (swp) {
      compareEnd('A', t.NODEA, t.CRA, t.CVA, s.NODEB, s.CRB, s.CVB, mapT, o);
      compareEnd('B', t.NODEB, t.CRB, t.CVB, s.NODEA, s.CRA, s.CVA, mapT, o);
    } else {
      compareEnd('A', t.NODEA, t.CRA, t.CVA, s.NODEA, s.CRA, s.CVA, mapT, o);
      compareEnd('B', t.NODEB, t.CRB, t.CVB, s.NODEB, s.CRB, s.CVB, mapT, o);
    }
    return o;
  }
  function classifyPair(t, s, how, mapT, lenTol) {
    let o = compareEnds(t, s, false, mapT);
    let swp = false;
    if (o.dsg) {
      const o2 = compareEnds(t, s, true, mapT);
      if (!o2.dsg) { swp = true; o = o2; o.lvl = addTxt(o.lvl, 'Ends A/B swapped'); }
    }
    let dsg = o.dsg, lvl = o.lvl;
    if (t.COL !== s.COL) dsg = addTxt(dsg, 'Colour ' + t.COL + ARW + s.COL);
    if (t.SEC !== s.SEC) dsg = addTxt(dsg, 'Section ' + t.SEC + ARW + s.SEC);
    if (!!t.TWG !== !!s.TWG) dsg = addTxt(dsg, 'Twist ' + (t.TWG ? 'yes' : 'no') + ARW + (s.TWG ? 'yes' : 'no'));
    if (t.MAT !== s.MAT) lvl = addTxt(lvl, 'Wire ' + t.MAT + ARW + s.MAT);
    const a = swp ? ['CNB', 'TB', 'SB'] : ['CNA', 'TA', 'SA'];
    const b = swp ? ['CNA', 'TA', 'SA'] : ['CNB', 'TB', 'SB'];
    if (t.CNA !== s[a[0]]) lvl = addTxt(lvl, 'Conn P/N A ' + nz(t.CNA) + ARW + nz(s[a[0]]));
    if (t.TA !== s[a[1]]) lvl = addTxt(lvl, 'Terminal A ' + nz(t.TA) + ARW + nz(s[a[1]]));
    if (t.SA !== s[a[2]]) lvl = addTxt(lvl, 'Seal A ' + nz(t.SA) + ARW + nz(s[a[2]]));
    if (t.CNB !== s[b[0]]) lvl = addTxt(lvl, 'Conn P/N B ' + nz(t.CNB) + ARW + nz(s[b[0]]));
    if (t.TB !== s[b[1]]) lvl = addTxt(lvl, 'Terminal B ' + nz(t.TB) + ARW + nz(s[b[1]]));
    if (t.SB !== s[b[2]]) lvl = addTxt(lvl, 'Seal B ' + nz(t.SB) + ARW + nz(s[b[2]]));
    if (how === 2) lvl = addTxt(lvl, 'Wire ID ' + t.EA + '/' + t.EB + ARW + s.EA + '/' + s.EB);
    const dl = val(s.LEN) - val(t.LEN);
    if (Math.abs(dl) > lenTol) lvl = addTxt(lvl, 'Length ' + (dl > 0 ? '+' : '') + fmtNum(dl));
    return { st: dsg ? ST.DESIGN : (lvl ? ST.LEVEL : ST.IDENT), dsg, lvl, swp };
  }
  function endName(w, side) {
    if (side === 'A') return w.NODEA || w.NMA || w.CRA;
    return w.NODEB || w.NMB || w.CRB;
  }
  function verdict(oT, oS, ds, gi, sim) {
    if (oT === 0 && oS === 0 && ds === 0 && gi === 0) return 'Equivalent (level/PN only)';
    if (sim >= 0.95) return 'Very close';
    if (sim >= 0.85) return 'Close';
    if (sim >= 0.7) return 'Partial';
    return 'Different';
  }

  function comparePair(tRef, sRef, T, S, lenTol) {
    const nT = T.length, nS = S.length;
    const pT = new Array(nT).fill(-1), pS = new Array(nS).fill(-1), how = new Array(nT).fill(0);
    const idS = new Map();
    S.forEach((w, j) => { const k = U(w.ID); if (!idS.has(k)) idS.set(k, j); });
    T.forEach((w, i) => {
      const j = idS.has(U(w.ID)) ? idS.get(U(w.ID)) : -1;
      if (j >= 0 && pS[j] < 0) { pT[i] = j; pS[j] = i; how[i] = 1; }
    });
    const headS = new Map(), nxt = new Array(nS).fill(-1);
    for (let j = nS - 1; j >= 0; j--) {
      if (pS[j] < 0) { const rk = U(S[j].RK); nxt[j] = headS.has(rk) ? headS.get(rk) : -1; headS.set(rk, j); }
    }
    T.forEach((w, i) => {
      if (pT[i] >= 0) return;
      let j = headS.has(U(w.RK)) ? headS.get(U(w.RK)) : -1;
      while (j >= 0 && pS[j] >= 0) j = nxt[j];
      if (j >= 0) { pT[i] = j; pS[j] = i; how[i] = 2; }
    });
    // splice mapping by votes
    const votes = []; const vIdx = new Map();
    T.forEach((w, i) => {
      const j = pT[i];
      if (j < 0 || !w.NODES || !S[j].NODES) return;
      w.NODES.split('|').forEach(tn => S[j].NODES.split('|').forEach(sn => {
        const key = U(tn + '~>' + sn);
        let vi = vIdx.get(key);
        if (vi === undefined) { vi = votes.length; votes.push({ t: tn, s: sn, c: 0 }); vIdx.set(key, vi); }
        votes[vi].c++;
      }));
    });
    const bestT = new Map();
    votes.forEach((v, vi) => {
      const k = U(v.t);
      if (!bestT.has(k)) bestT.set(k, vi);
      else { const b = votes[bestT.get(k)]; if (v.c > b.c || (v.c === b.c && v.s === v.t)) bestT.set(k, vi); }
    });
    const tGroups = new Map(), tgName = [];
    T.forEach(w => { if (w.NODES) w.NODES.split('|').forEach(tn => { if (!tGroups.has(U(tn))) { tGroups.set(U(tn), tgName.length); tgName.push(tn); } }); });
    const mapT = new Map(), mapS = new Map(), mapSc = new Map();
    tgName.forEach(g => {
      if (!bestT.has(U(g))) return;
      const v = votes[bestT.get(U(g))];
      mapT.set(U(g), v.s);
      const ks = U(v.s);
      if (!mapS.has(ks)) { mapS.set(ks, g); mapSc.set(ks, v.c); }
      else if (v.c > mapSc.get(ks)) { mapS.set(ks, g); mapSc.set(ks, v.c); }
    });
    // classify
    const cls = new Array(nT);
    const c = { ident: 0, level: 0, design: 0, onlyT: 0, onlyS: 0 };
    T.forEach((w, i) => {
      const j = pT[i];
      if (j < 0) { cls[i] = { st: ST.ONLY_T, dsg: '', lvl: '' }; c.onlyT++; }
      else {
        cls[i] = classifyPair(w, S[j], how[i], mapT, lenTol);
        if (cls[i].st === ST.IDENT) c.ident++; else if (cls[i].st === ST.LEVEL) c.level++; else c.design++;
      }
    });
    S.forEach((w, j) => { if (pS[j] < 0) c.onlyS++; });
    // splice groups
    const nG = tgName.length;
    const G = tgName.map(n => ({ name: n, nT: 0, nS: 0, id: 0, lv: 0, ds: 0, rm: 0, ad: 0, mv: 0, list: '', circ: '', stat: 0, members: [], stockMembers: [] }));
    T.forEach((w, i) => {
      if (!w.NODES) return;
      w.NODES.split('|').forEach(tn => {
        const g = G[tGroups.get(U(tn))];
        g.nT++; g.members.push(i);
        if (!g.circ && w.EA !== w.EB && w.EA.charAt(0) !== '*') g.circ = w.EA;
        const H = mapT.get(U(tn)) || '';
        const tid = w.EA + '/' + w.EB;
        const j = pT[i];
        if (j < 0) { g.rm++; g.list = addTxt(g.list, '-' + tid); }
        else if (H && inList(S[j].NODES, H)) {
          if (cls[i].st === ST.IDENT) g.id++; else if (cls[i].st === ST.LEVEL) g.lv++; else { g.ds++; g.list = addTxt(g.list, '~' + tid); }
        } else { g.mv++; g.list = addTxt(g.list, '>' + tid); }
      });
    });
    const sOnly = new Map(), SO = [];
    S.forEach((w, j) => {
      if (!w.NODES) return;
      w.NODES.split('|').forEach(sn => {
        const tnm = mapS.get(U(sn)) || '';
        if (tnm) {
          const g = G[tGroups.get(U(tnm))];
          g.nS++; g.stockMembers.push(j);
          const i2 = pS[j];
          if (i2 < 0 || !inList(T[i2].NODES, tnm)) { g.ad++; g.list = addTxt(g.list, '+' + w.EA + '/' + w.EB); }
        } else {
          let so = sOnly.get(U(sn));
          if (so === undefined) { so = SO.length; SO.push({ name: sn, cnt: 0, list: '', members: [] }); sOnly.set(U(sn), so); }
          SO[so].cnt++; SO[so].members.push(j); SO[so].list = addTxt(SO[so].list, '+' + w.EA + '/' + w.EB);
        }
      });
    });
    let gOK = 0, gImp = 0;
    G.forEach(g => {
      const H = mapT.get(U(g.name)) || '';
      g.stock = H;
      if (!H) g.stat = GS.NOTFOUND;
      else if (g.rm + g.ad + g.mv + g.ds > 0) g.stat = GS.IMPACT;
      else if (g.lv > 0 || H !== g.name) g.stat = GS.LEVEL;
      else g.stat = GS.IDENT;
      if (g.stat === GS.IDENT || g.stat === GS.LEVEL) gOK++; else gImp++;
    });
    const matched = c.ident + c.level + c.design;
    const denom = matched + c.onlyT + c.onlyS;
    const sim = denom > 0 ? matched / denom : 0;
    const sd = denom > 0 ? (c.ident + c.level) / denom : 0;
    const res = {
      tRef, sRef, nT, nS, matched, ident: c.ident, level: c.level, design: c.design, onlyT: c.onlyT, onlyS: c.onlyS,
      sim, sd, nG, gOK, gImp, nSO: SO.length, gsim: nG + SO.length > 0 ? gOK / (nG + SO.length) : 1,
    };
    res.verdict = verdict(c.onlyT, c.onlyS, c.design, gImp + SO.length, sim);
    // wire rows
    const gStatText = nodes => nodes ? nodes.split('|').map(tn => tn + ': ' + GS_NAME[G[tGroups.get(U(tn))].stat]).join('; ') : '';
    const wires = [];
    const mk = (st, A, B, gTxt, dsg, lvl, isS) => {
      const r = {
        tRef, sRef, status: ST_NAME[st], st,
        idT: isS ? '' : A.EA + ' / ' + A.EB,
        idS: isS ? A.EA + ' / ' + A.EB : (B ? B.EA + ' / ' + B.EB : ''),
        grpT: isS ? '' : A.NODES.replace(/\|/g, ', '),
        grpS: isS ? A.NODES.replace(/\|/g, ', ') : (B ? B.NODES.replace(/\|/g, ', ') : ''),
        grpStatus: gTxt, col: A.COL, sec: A.SEC,
        matT: isS ? '' : A.MAT, matS: isS ? A.MAT : (B ? B.MAT : ''),
        from: endName(A, 'A'), cavA: A.CVA, to: endName(A, 'B'), cavB: A.CVB,
        lenT: isS ? null : val(A.LEN), lenS: isS ? val(A.LEN) : (B ? val(B.LEN) : null),
        dLen: (!isS && B) ? val(B.LEN) - val(A.LEN) : null,
        dsg, lvl, twist: A.TWG, TA: A.TA, SA: A.SA, TB: A.TB, SB: A.SB, w: A, partner: B || null,
      };
      r.sortKey = st + '|' + U(r.from) + '|' + padNum(r.cavA, 4) + '|' + U(r.idT + r.idS);
      wires.push(r);
    };
    T.forEach((w, i) => {
      const j = pT[i];
      mk(cls[i].st, w, j >= 0 ? S[j] : null, gStatText(w.NODES), cls[i].dsg, cls[i].lvl, false);
    });
    S.forEach((w, j) => {
      if (pS[j] >= 0) return;
      let s = '';
      if (w.NODES) w.NODES.split('|').forEach(sn => {
        const tnm = mapS.get(U(sn)) || '';
        s = addTxt(s, tnm ? tnm + ': ' + GS_NAME[G[tGroups.get(U(tnm))].stat] : sn + ': ' + GS_NAME[GS.ONLYS]);
      });
      mk(ST.ONLY_S, w, null, s, '', '', true);
    });
    wires.sort((a, b) => (a.sortKey < b.sortKey ? -1 : a.sortKey > b.sortKey ? 1 : 0));
    const splices = G.map(g => ({
      tRef, sRef, spliceT: g.name, spliceS: g.stock, circuit: g.circ, nT: g.nT, nS: g.nS, ident: g.id, level: g.lv, design: g.ds,
      removed: g.rm, added: g.ad, moved: g.mv, status: GS_NAME[g.stat], stat: g.stat, list: g.list,
      members: g.members.map(i => T[i]), stockMembers: g.stockMembers.map(j => S[j]),
    })).concat(SO.map(o => ({
      tRef, sRef, spliceT: '', spliceS: o.name, circuit: '', nT: 0, nS: o.cnt, ident: 0, level: 0, design: 0, removed: 0, added: o.cnt,
      moved: 0, status: GS_NAME[GS.ONLYS], stat: GS.ONLYS, list: o.list, members: [], stockMembers: o.members.map(j => S[j]),
    })));
    splices.sort((a, b) => { const ka = a.stat + '|' + U(a.spliceT || a.spliceS), kb = b.stat + '|' + U(b.spliceT || b.spliceS); return ka < kb ? -1 : ka > kb ? 1 : 0; });
    res.wires = wires; res.splices = splices;
    return res;
  }

  /* ---------------- project: data + runs ---------------- */
  function Project() {
    this.tables = {};   // id -> {id, name, rows}
    this.refs = [];     // {ref, level, role, table, col, wires, file}
    this._cache = new Map();
  }
  Project.prototype.addTable = function (name, rows, role) {
    const table = normalizeTable(rows);
    if (!table) throw new Error('No "End A" header found in ' + name);
    let id = 1; while (this.tables['T' + id]) id++;
    const tid = 'T' + id;
    this.tables[tid] = { id: tid, name, rows: table };
    const added = [];
    refColumns(table).forEach(rc => {
      const n = loadRef(table, rc.col).length;
      const e = { ref: rc.ref, level: rc.level, role, table: tid, col: rc.col, wires: n, file: name, imported: new Date().toISOString() };
      const k = this.refs.findIndex(x => x.ref === rc.ref);
      if (k >= 0) this.refs[k] = e; else this.refs.push(e);
      this._cache.delete(rc.ref);
      added.push(e);
    });
    // drop tables no longer used
    const used = new Set(this.refs.map(r => r.table));
    Object.keys(this.tables).forEach(k => { if (!used.has(k)) delete this.tables[k]; });
    return added;
  };
  Project.prototype.ref = function (ref) { return this.refs.find(r => r.ref === ref); };
  Project.prototype.wiresOf = function (ref) {
    if (this._cache.has(ref)) return this._cache.get(ref);
    const e = this.ref(ref); if (!e) return null;
    const W = loadRef(this.tables[e.table].rows, e.col);
    this._cache.set(ref, W);
    return W;
  };
  Project.prototype.pair = function (t, s, lenTol) {
    const T = this.wiresOf(t), S = this.wiresOf(s);
    if (!T || !S || !T.length || !S.length) return null;
    const r = comparePair(t, s, T, S, lenTol || 0);
    r.tLevel = this.ref(t).level; r.sLevel = this.ref(s).level;
    return r;
  };
  /* runs all targets x stock; returns {results (ranked), byKey} */
  Project.prototype.run = function (targets, stock, lenTol, onProgress) {
    const results = [];
    let done = 0; const total = targets.length * stock.length;
    targets.forEach((t, ti) => {
      stock.forEach(s => {
        done++;
        if (s === t) return;
        const r = this.pair(t, s, lenTol);
        if (r) { r.tOrder = ti; results.push(r); }
        if (onProgress) onProgress(done, total);
      });
    });
    return rankResults(results);
  };
  function rankResults(results) {
    const k = r => [r.tOrder, Math.round((1 - r.sim) * 1e6), Math.round((1 - r.sd) * 1e6), r.sRef];
    results.sort((a, b) => { const x = k(a), y = k(b); for (let i = 0; i < 4; i++) { if (x[i] < y[i]) return -1; if (x[i] > y[i]) return 1; } return 0; });
    let last = null, rk = 0;
    results.forEach(r => { if (r.tRef !== last) { rk = 0; last = r.tRef; } r.rank = ++rk; });
    return results;
  }

  /* ---------------- cutting gap (modMail) ---------------- */
  function splitDiffs(dsg, lvl) {
    let all = dsg; if (lvl) all = all ? all + '; ' + lvl : lvl;
    let cut = '', asm = '';
    if (!all) return { cut, asm };
    all.split('; ').forEach(it => {
      const s = it.trim();
      if (!s || s.startsWith('Wire ID') || s.indexOf('renumbered') >= 0 || s.startsWith('Ends ')) return;
      if (s.startsWith('Colour') || s.startsWith('Section') || s.startsWith('Twist') || s.startsWith('Wire ') ||
          s.startsWith('Terminal') || s.startsWith('Seal') || s.startsWith('Length')) cut = cut ? cut + '; ' + s : s;
      else asm = asm ? asm + '; ' + s : s;
    });
    return { cut, asm };
  }
  function classifyWires(pair, inclAsm) {
    return pair.wires.map(r => {
      if (r.st === ST.ONLY_T) return { cat: CAT.NEW, reason: 'New wire - not in stock ref' };
      if (r.st === ST.ONLY_S || r.st === ST.IDENT) return { cat: 0, reason: '' };
      const d = splitDiffs(r.dsg, r.lvl);
      if (d.cut) return { cat: CAT.LEAD, reason: d.cut };
      if (d.asm && inclAsm) return { cat: CAT.ASM, reason: d.asm };
      return { cat: 0, reason: '' };
    });
  }
  function isRebuild(st) { return st === GS.IMPACT || st === GS.NOTFOUND; }
  /* targets: [ref], stocks: [ref], fixedS: '' or ref */
  Project.prototype.cuttingGap = function (targets, stocks, fixedS, lenTol, inclAsm, onProgress) {
    const plan = [], leads = [], leadIdx = new Map(), groups = [];
    targets.forEach((t, ti) => {
      let best = null, mode;
      if (fixedS) {
        if (fixedS !== t) best = this.pair(t, fixedS, lenTol);
        mode = "Stock ref chosen in 'Cut list vs'";
      } else {
        let bestS = '', bestSim = -1;
        stocks.forEach(s => {
          if (s === t) return;
          if (onProgress) onProgress(t, s);
          const r = this.pair(t, s, lenTol);
          if (r && r.sim > bestSim) { bestSim = r.sim; bestS = s; best = r; }
        });
        mode = stocks.length === 1 ? 'Selected stock ref' : 'Best match of ' + stocks.length + ' selected stock refs';
      }
      if (!best) return;
      const p = { idx: plan.length, tRef: t, tLevel: best.tLevel, sRef: best.sRef, sLevel: best.sLevel, sim: best.sim, nGroups: 0, nWires: 0, mode, pair: best };
      plan.push(p);
      const cl = classifyWires(best, inclAsm);
      best.wires.forEach((r, k) => {
        if (!cl[k].cat) return;
        p.nWires++;
        const key = [r.idT, r.matT, r.sec, r.col, fmtNum(r.lenT), r.TA, r.SA, r.TB, r.SB].join('|');
        let L = leadIdx.get(key);
        if (L === undefined) {
          const parts = r.idT.split(' / ');
          L = { id: r.idT, ea: parts[0], eb: parts.length > 1 ? parts.slice(1).join(' / ') : '', wire: r.matT, sec: r.sec, col: r.col, len: r.lenT,
            TA: r.TA, SA: r.SA, TB: r.TB, SB: r.SB, qty: 0, refs: [], group: r.grpT, gap: cl[k].reason, cat: cl[k].cat, rows: [] };
          leadIdx.set(key, L); leads.push(L);
        }
        L.qty++; L.refs.push(t); L.rows.push(r);
        if (cl[k].cat < L.cat) L.cat = cl[k].cat;
      });
      best.splices.forEach(g => {
        if (g.spliceT && isRebuild(g.stat)) { p.nGroups++; groups.push(Object.assign({ planIdx: p.idx }, g)); }
      });
    });
    const cmp = (x, y) => (x < y ? -1 : x > y ? 1 : 0);
    leads.sort((a, b) => cmp(a.cat + '|' + U(a.group) + '|' + U(a.id), b.cat + '|' + U(b.group) + '|' + U(b.id)));
    groups.sort((a, b) => cmp(String(a.planIdx).padStart(4, '0') + '|' + (a.stat === GS.IMPACT ? 1 : 2) + '|' + U(a.spliceT),
      String(b.planIdx).padStart(4, '0') + '|' + (b.stat === GS.IMPACT ? 1 : 2) + '|' + U(b.spliceT)));
    const nWires = leads.reduce((a, l) => a + l.qty, 0);
    return { plan, leads, groups, nWires };
  };

  const api = { ST, ST_NAME, GS, GS_NAME, CAT, CAT_TITLE, parseHtmlTable, normalizeTable, refColumns, loadRef, comparePair, Project,
    splitDiffs, classifyWires, rankResults, txt, squeeze, U, padNum };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.HarnessEngine = api;
})(typeof window !== 'undefined' ? window : globalThis);
