/* End-to-end test against a fake WhatsApp API (and a fake Claude API with --ai). Usage: node test/run-test.js <matrix.xls> <single.xls> [--ai] */
'use strict';
const http = require('http'); const fs = require('fs'); const path = require('path'); const crypto = require('crypto'); const os = require('os');
const [matrix, single] = process.argv.slice(2, 4); const AI = process.argv.includes('--ai');
const OUT = path.join(__dirname, 'out'); fs.mkdirSync(OUT, { recursive: true });
const ME = '212600000001', STRANGER = '212699999999';
const files = { m1: matrix, m2: single };
const sent = []; let upN = 0;

const graph = http.createServer((req, res) => {
  const parts = []; req.on('data', c => parts.push(c)); req.on('end', () => {
    const body = Buffer.concat(parts); const u = req.url;
    if (req.headers.authorization !== 'Bearer TEST_TOKEN') { res.writeHead(401); return res.end('{"error":{"message":"bad token"}}'); }
    let m;
    if (req.method === 'GET' && (m = /^\/v22\.0\/(m\d)$/.exec(u))) { res.end(JSON.stringify({ url: 'http://localhost:4010/dl/' + m[1], mime_type: 'application/vnd.ms-excel', file_size: fs.statSync(files[m[1]]).size })); return; }
    if (req.method === 'GET' && (m = /^\/dl\/(m\d)$/.exec(u))) { res.end(fs.readFileSync(files[m[1]])); return; }
    if (req.method === 'POST' && u === '/v22.0/PHONE1/media') {
      const b = '--' + /boundary=(.+)$/.exec(req.headers['content-type'])[1];
      const segs = body.toString('latin1').split(b).filter(s => s.indexOf('name="file"') >= 0);
      const seg = segs[0]; const fn = /filename="([^"]+)"/.exec(seg)[1]; const data = Buffer.from(seg.slice(seg.indexOf('\r\n\r\n') + 4, -2), 'latin1');
      const id = 'up' + (++upN); fs.writeFileSync(path.join(OUT, fn), data); sent.push({ upload: fn, bytes: data.length });
      res.end(JSON.stringify({ id })); return;
    }
    if (req.method === 'POST' && u === '/v22.0/PHONE1/messages') { const j = JSON.parse(body); if (!j.status) sent.push(j); res.end('{"messages":[{"id":"x"}]}'); return; }
    res.writeHead(404); res.end('{}');
  });
}).listen(4010);

/* fake Claude: run_analysis -> cutting_gap -> send_excel(full) -> text, checking the tool loop */
let aiStep = 0; const aiSeen = [];
const fakeAI = http.createServer((req, res) => {
  const parts = []; req.on('data', c => parts.push(c)); req.on('end', () => {
    const j = JSON.parse(Buffer.concat(parts)); aiSeen.push(j);
    const last = j.messages[j.messages.length - 1];
    const toolResult = Array.isArray(last.content) && last.content[0].type === 'tool_result';
    let content, stop = 'tool_use';
    if (!toolResult && aiStep === 0) { content = [{ type: 'tool_use', id: 't1', name: 'list_refs', input: {} }]; }
    else if (!toolResult) { content = [{ type: 'tool_use', id: 't2', name: 'run_analysis', input: {} }]; }
    else {
      const id = last.content[0].tool_use_id;
      if (id === 't2') content = [{ type: 'tool_use', id: 't3', name: 'cutting_gap', input: { refs: ['067R'] } }];
      else if (id === 't3') content = [{ type: 'tool_use', id: 't4', name: 'send_excel', input: { kind: 'full' } }];
      else { content = [{ type: 'text', text: 'Fake AI reply. Tool said: ' + last.content[0].content.slice(0, 120) }]; stop = 'end_turn'; }
    }
    aiStep++;
    res.setHeader('content-type', 'application/json');
    res.end(JSON.stringify({ id: 'msg_' + aiStep, type: 'message', role: 'assistant', model: j.model, content, stop_reason: stop, stop_sequence: null, usage: { input_tokens: 1, output_tokens: 1 } }));
  });
}).listen(4020);

Object.assign(process.env, { PORT: '4000', GRAPH_BASE: 'http://localhost:4010', GRAPH_VERSION: 'v22.0', WHATSAPP_TOKEN: 'TEST_TOKEN', PHONE_NUMBER_ID: 'PHONE1', VERIFY_TOKEN: 'verify-me', APP_SECRET: 'secret1', ALLOWED_NUMBERS: '+212 600000001', DATA_DIR: fs.mkdtempSync(path.join(os.tmpdir(), 'hwc-')) });
if (AI) Object.assign(process.env, { ANTHROPIC_API_KEY: 'sk-test', ANTHROPIC_BASE_URL: 'http://localhost:4020' });
require('../src/server');

let mid = 0;
async function post(msg, from) {
  const body = JSON.stringify({ object: 'whatsapp_business_account', entry: [{ changes: [{ field: 'messages', value: { messages: [Object.assign({ id: 'wamid.' + (++mid), from: from || ME, timestamp: '1' }, msg)] } }] }] });
  const sig = 'sha256=' + crypto.createHmac('sha256', 'secret1').update(body).digest('hex');
  const r = await fetch('http://localhost:4000/webhook', { method: 'POST', headers: { 'content-type': 'application/json', 'x-hub-signature-256': sig }, body });
  return r.status;
}
const wait = ms => new Promise(r => setTimeout(r, ms));
async function settle() { let n = -1; while (n !== sent.length) { n = sent.length; await wait(6000); } }
function show(label) { console.log('\n=== ' + label); sent.splice(0).forEach(s => console.log(s.upload ? '[uploaded ' + s.upload + ', ' + s.bytes + ' bytes]' : s.type === 'document' ? '[document message: ' + s.document.filename + ' | ' + s.document.caption + ']' : 'to ' + s.to + ': ' + s.text.body)); }

(async () => {
  await wait(400);
  const v = await fetch('http://localhost:4000/webhook?hub.mode=subscribe&hub.verify_token=verify-me&hub.challenge=12345'); console.log('verify:', v.status, await v.text());
  const bad = await fetch('http://localhost:4000/webhook', { method: 'POST', body: '{}', headers: { 'x-hub-signature-256': 'sha256=00' } }); console.log('bad signature ->', bad.status);
  await post({ type: 'text', text: { body: 'hello' } }, STRANGER); await settle(); show('stranger');
  if (!AI) {
    await post({ type: 'document', document: { id: 'm1', filename: path.basename(matrix), caption: 'stock' } }); await settle(); show('matrix sent');
    await post({ type: 'document', document: { id: 'm2', filename: path.basename(single) } }); await settle(); show('single ref sent (auto run + report)');
    await post({ type: 'text', text: { body: 'pair 067R 2633S' } }); await settle(); show('pair');
    await post({ type: 'text', text: { body: 'gap' } }); await settle(); show('gap');
    await post({ type: 'text', text: { body: 'excel 067R 2633S' } }); await settle(); show('excel pair');
  } else {
    await post({ type: 'document', document: { id: 'm1', filename: path.basename(matrix), caption: 'stock' } }); await settle(); show('matrix sent (AI)');
    await post({ type: 'document', document: { id: 'm2', filename: path.basename(single) } }); await settle(); show('single sent (AI)');
    await post({ type: 'text', text: { body: 'compare 067R and send me the gap' } }); await settle(); show('AI turn');
    console.log('AI calls:', aiSeen.length, '| model', aiSeen[0].model, '| tools', aiSeen[0].tools.length, '| messages in last call', aiSeen[aiSeen.length - 1].messages.length);
  }
  console.log('\nfiles in', OUT, fs.readdirSync(OUT));
  process.exit(0);
})();
