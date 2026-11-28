/* The assistant: Claude with tools when ANTHROPIC_API_KEY is set, simple commands otherwise */
'use strict';
const report = require('./report');
const { pct } = report;

const MODEL = process.env.CLAUDE_MODEL || 'claude-sonnet-5-5';
let client = null;
function claude() {
  if (!process.env.ANTHROPIC_API_KEY) return null;
  if (!client) { const Anthropic = require('@anthropic-ai/sdk'); client = new (Anthropic.default || Anthropic)({ apiKey: process.env.ANTHROPIC_API_KEY, baseURL: process.env.ANTHROPIC_BASE_URL || undefined }); }
  return client;
}

const SYSTEM = `You are the Harness Wire Comparison assistant on WhatsApp, used by wire-harness engineers at an automotive plant.
People send you wire-list exports (Excel / .xls / .htm) of harness refs: a stock matrix (many refs already built, in stock) and the refs to launch. You compare them with your tools and answer their questions.

What the numbers mean:
- Wire similarity = matched wires / all wires of both refs (identical or level/PN/length-only changes count as matched).
- Splice group = all wires on one splice (USW, node or joint). If one wire of the group is removed, added, moved or changed in design, the whole group is IMPACTED and must be rebuilt.
- Only in ref = wires to add when feeding from that stock ref; only in stock = wires to remove.
- Cutting gap = what the cutting area must produce to feed the refs from stock: splice groups to rebuild and leads (wires) to cut. Identical leads needed by several refs are merged with a quantity.

Rules:
- Every number you give comes from a tool result. Never estimate or invent refs, counts or percentages.
- Reply in the language of the user's last message (French, Arabic or Moroccan Darija, English).
- WhatsApp formatting only: *bold* with single asterisks, short lines, simple dashes for lists. No tables, no # headings, no markdown links.
- Keep replies short (under about 900 characters). Give the key result first, then offer the Excel file or the next step.
- When the user wants files, details or "everything", call send_excel; the file is sent right after your text.
- Ref names can be shortened by the user (for example "067R"); pass them as written, the tools resolve them.
- If something is missing (no stock matrix, no ref to analyse), say exactly which file to send.`;

const TOOLS = [
  { name: 'list_refs', description: 'List the refs loaded for this user: stock refs and refs to analyse, with level and wire count.', input_schema: { type: 'object', properties: {} } },
  { name: 'run_analysis', description: 'Compare refs to analyse with stock refs, wire by wire and splice group by splice group. Defaults: all refs to analyse against all stock refs. Returns the top 5 stock refs for each ref.', input_schema: { type: 'object', properties: { refs: { type: 'array', items: { type: 'string' }, description: 'Refs to analyse (optional)' }, stock_refs: { type: 'array', items: { type: 'string' }, description: 'Stock refs to compare with (optional)' } } } },
  { name: 'pair_details', description: 'Details of one ref against one stock ref: counts, splice groups to rebuild, wire differences.', input_schema: { type: 'object', properties: { ref: { type: 'string' }, stock_ref: { type: 'string' } }, required: ['ref', 'stock_ref'] } },
  { name: 'cutting_gap', description: 'Cutting gap to feed refs from stock: each ref from its best stock ref (or from one fixed stock ref). Defaults to the refs and stock refs of the last analysis.', input_schema: { type: 'object', properties: { refs: { type: 'array', items: { type: 'string' } }, stock_refs: { type: 'array', items: { type: 'string' } }, feed_from: { type: 'string', description: 'One stock ref to feed every ref from (optional)' } } } },
  { name: 'send_excel', description: 'Send an Excel file in the chat. kind=full: summary, results, ranking, heatmaps, all splice groups and wire differences, and the cutting gap if computed. kind=gap: cutting gap only. kind=pair: one ref against one stock ref.', input_schema: { type: 'object', properties: { kind: { type: 'string', enum: ['full', 'gap', 'pair'] }, ref: { type: 'string' }, stock_ref: { type: 'string' } }, required: ['kind'] } },
  { name: 'set_role', description: 'Mark refs as stock refs or as refs to analyse.', input_schema: { type: 'object', properties: { refs: { type: 'array', items: { type: 'string' } }, role: { type: 'string', enum: ['Stock', 'To analyse'] } }, required: ['refs', 'role'] } },
  { name: 'remove_refs', description: 'Remove refs, or everything with ["all"].', input_schema: { type: 'object', properties: { refs: { type: 'array', items: { type: 'string' } } }, required: ['refs'] } },
  { name: 'set_length_tolerance', description: 'Cut-length tolerance in mm used by the comparison (default 0).', input_schema: { type: 'object', properties: { mm: { type: 'number' } }, required: ['mm'] } },
];

async function excel(sess, kind, ref, stockRef) {
  const stamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, '');
  if (kind === 'gap') {
    if (!sess.gap) { const g = sess.cuttingGap(); if (g.error) return { error: g.error }; }
    return { buffer: await report.gapReport(sess), filename: 'Cutting_gap_' + stamp + '.xlsx', caption: 'Cutting gap: ' + sess.gap.groups.length + ' splice groups to rebuild, ' + sess.gap.leads.length + ' leads to cut' };
  }
  if (kind === 'pair') {
    const p = sess.pair(ref, stockRef); if (p.error) return { error: p.error };
    return { buffer: await report.pairReport(p._pair, sess.settings.lenTol), filename: 'Pair_' + p.ref + '_vs_' + p.stockRef + '_' + stamp + '.xlsx', caption: p.ref + ' against ' + p.stockRef + ': ' + p.wireSimilarity + ' wire similarity' };
  }
  if (!sess.results.length) { const r = sess.run(); if (r.error) return { error: r.error }; }
  return { buffer: await report.fullReport(sess), filename: 'Harness_comparison_' + stamp + '.xlsx', caption: 'Full comparison report: ' + sess.results.length + ' comparisons' };
}

async function runTool(sess, name, input, out) {
  switch (name) {
    case 'list_refs': return sess.listRefs();
    case 'run_analysis': return sess.run(input.refs, input.stock_refs);
    case 'pair_details': { const p = sess.pair(input.ref, input.stock_ref); delete p._pair; return p; }
    case 'cutting_gap': return sess.cuttingGap(input.refs, input.stock_refs, input.feed_from);
    case 'send_excel': { const f = await excel(sess, input.kind, input.ref, input.stock_ref); if (f.error) return f; out.files.push(f); return { queued: f.filename }; }
    case 'set_role': return sess.setRole(input.refs, input.role);
    case 'remove_refs': return sess.remove(input.refs);
    case 'set_length_tolerance': return sess.setTolerance(input.mm);
    default: return { error: 'unknown tool' };
  }
}

/* one user turn through Claude, with tool calls */
async function chatClaude(sess, userText, out) {
  const c = claude();
  const msgs = sess.history.slice(-14).concat([{ role: 'user', content: userText }]);
  for (let i = 0; i < 8; i++) {
    const r = await c.messages.create({ model: MODEL, max_tokens: 1200, system: SYSTEM, tools: TOOLS, messages: msgs });
    msgs.push({ role: 'assistant', content: r.content });
    const calls = r.content.filter(b => b.type === 'tool_use');
    if (r.stop_reason !== 'tool_use' || !calls.length) {
      const text = r.content.filter(b => b.type === 'text').map(b => b.text).join('\n').trim();
      if (text) out.texts.push(text);
      sess.history.push({ role: 'user', content: userText }, { role: 'assistant', content: text || '(sent files)' });
      sess.history = sess.history.slice(-16); sess.save();
      return;
    }
    const results = [];
    for (const b of calls) {
      let res; try { res = await runTool(sess, b.name, b.input || {}, out); } catch (e) { res = { error: e.message }; }
      results.push({ type: 'tool_result', tool_use_id: b.id, content: JSON.stringify(res).slice(0, 12000) });
    }
    msgs.push({ role: 'user', content: results });
  }
  out.texts.push('Sorry, that took too many steps. Please ask again more simply.');
}

/* ---------- without an AI key: short commands ---------- */
function fmtRun(s) {
  if (s.error) return s.error;
  return s.refs.map(x => '*' + x.ref + '* ' + x.level + '\n' + x.top.slice(0, 3).map(t => t.rank + '. ' + t.stockRef + ': ' + t.wireSimilarity + ' wires, ' + t.spliceGroupSimilarity + ' splice groups, ' + t.wiresToAddOrChange + ' wires to add/change, ' + t.spliceGroupsToRebuild + ' groups to rebuild (' + t.verdict + ')').join('\n')).join('\n\n') +
    '\n\nCompared with ' + s.comparedWithStockRefs + ' stock refs.' + (s.unknownRefs ? '\nNot found: ' + s.unknownRefs.join(', ') : '');
}
function fmtGap(g) {
  if (g.error) return g.error;
  return '*Cutting gap*: ' + g.refs + ' ref(s) fed from stock need *' + g.spliceGroupsToRebuild + ' splice groups rebuilt* and *' + g.leadsToCut + ' leads cut* (' + g.wiresToCut + ' wires).\n' +
    g.feedingPlan.map(p => '- ' + p.ref + ' from ' + p.fedFrom + ' (' + p.wireSimilarity + '): ' + p.spliceGroupsToRebuild + ' groups, ' + p.wiresToCut + ' wires').join('\n');
}
function fmtPair(p) {
  if (p.error) return p.error;
  return '*' + p.ref + '* against *' + p.stockRef + '*: ' + p.wireSimilarity + ' wire similarity, ' + p.verdict + '\nWires: ' + p.wires.identical + ' identical, ' + p.wires.levelPnLengthOnly + ' level/PN/length only, ' + p.wires.designChange + ' design changes, ' + p.wires.onlyInRef + ' only in ref, ' + p.wires.onlyInStock + ' only in stock\nSplice groups: ' + p.spliceGroups.impacted + ' impacted of ' + p.spliceGroups.total + '\n' + p.spliceGroupsToRebuild.slice(0, 8).map(x => '- ' + x).join('\n');
}
const HELP = '*Harness Wire Comparison*\nSend the stock matrix export, then the wire list of the ref(s) to launch (write "stock" or "analyse" as the file caption if needed). I compare them and send the Excel report.\n\nCommands:\n- *refs*: what is loaded\n- *run*: compare again\n- *gap* (or *gap 240132633S*): cutting gap\n- *pair 067R 2633S*: one comparison in detail\n- *excel* / *excel gap*: send the Excel file\n- *tol 2*: length tolerance in mm\n- *reset*: remove everything';
async function chatSimple(sess, text, out) {
  const [cmd, ...args] = text.trim().split(/\s+/); const c = (cmd || '').toLowerCase();
  if (/^(refs|list|liste)$/.test(c)) { const l = sess.listRefs(); out.texts.push('*Stock refs* (' + l.stock.length + '): ' + l.stock.map(x => x.split(' ')[0]).join(', ').slice(0, 1500) + '\n*To analyse* (' + l.toAnalyse.length + '): ' + l.toAnalyse.join(', ')); return; }
  if (/^(run|analyse|analyze|compare)$/.test(c)) { out.texts.push(fmtRun(sess.run(args))); return; }
  if (/^(gap|ecart|écart|coupe)$/.test(c)) { out.texts.push(fmtGap(sess.cuttingGap(null, null, args[0]))); const f = await excel(sess, 'gap'); if (!f.error) out.files.push(f); return; }
  if (c === 'pair' && args.length >= 2) { out.texts.push(fmtPair(sess.pair(args[0], args[1]))); return; }
  if (/^(excel|xlsx|report|rapport)$/.test(c)) { const k = args[0] === 'gap' ? 'gap' : args.length >= 2 ? 'pair' : 'full'; const f = await excel(sess, k, args[0], args[1]); if (f.error) out.texts.push(f.error); else out.files.push(f); return; }
  if (c === 'tol') { out.texts.push('Length tolerance: ' + sess.setTolerance(args[0]).lengthToleranceMm + ' mm'); return; }
  if (c === 'reset') { sess.remove('all'); sess.history = []; sess.save(); out.texts.push('Everything is removed. Send the stock matrix to start again.'); return; }
  out.texts.push(HELP);
}

async function onText(sess, text) {
  const out = { texts: [], files: [] };
  if (claude()) await chatClaude(sess, text, out); else await chatSimple(sess, text, out);
  return out;
}
/* after a file is added: run automatically when both stock and refs to analyse are there */
async function onFile(sess, info) {
  const out = { texts: [], files: [] };
  const ready = info.stockTotal > 0 && info.toAnalyseTotal > 0;
  if (claude()) {
    const note = '[The user sent the file "' + info.file + '". Added ' + info.refs.length + ' ref(s) as ' + (info.role === 'Stock' ? 'stock refs' : 'refs to analyse') + ': ' + info.refs.slice(0, 12).join(', ') + (info.refs.length > 12 ? '...' : '') +
      '. Now loaded: ' + info.stockTotal + ' stock refs, ' + info.toAnalyseTotal + ' refs to analyse. Caption: "' + (info.caption || '') + '". ' +
      (ready ? 'Run the analysis, tell the user the closest stock refs, and send the full Excel report.' : 'Confirm briefly and say which file is still needed.') + ' Answer in the language of the caption or of the earlier conversation; default French.]';
    await chatClaude(sess, note, out);
    return out;
  }
  out.texts.push('Added ' + info.refs.length + ' ref(s) as ' + (info.role === 'Stock' ? '*stock refs*' : '*refs to analyse*') + ' from ' + info.file + '. Loaded: ' + info.stockTotal + ' stock refs, ' + info.toAnalyseTotal + ' to analyse.');
  if (ready) { out.texts.push(fmtRun(sess.run())); const f = await excel(sess, 'full'); if (!f.error) out.files.push(f); }
  else out.texts.push(info.stockTotal ? 'Now send the wire list of the ref(s) to launch.' : 'Now send the stock matrix export (caption "stock").');
  return out;
}
module.exports = { onText, onFile, HELP, TOOLS, SYSTEM, usesAI: () => !!claude() };
