/* WhatsApp webhook server for Harness Wire Comparison */
'use strict';
const http = require('http');
const crypto = require('crypto');
const { getSession } = require('./core');
const agent = require('./agent');
const wa = require('./whatsapp');

const PORT = process.env.PORT || 3000;
const VERIFY_TOKEN = process.env.VERIFY_TOKEN || '';
const APP_SECRET = process.env.APP_SECRET || '';
const ALLOWED = (process.env.ALLOWED_NUMBERS || '').split(/[,;\n]+/).map(x => x.replace(/\D/g, '')).filter(Boolean);
const MAX_FILE = 25 * 1024 * 1024;

const seen = new Set();                 // WhatsApp may deliver a message twice
const queues = new Map();               // one message at a time per user
function enqueue(user, job) {
  const prev = queues.get(user) || Promise.resolve();
  const next = prev.then(job).catch(e => console.error('job failed', e));
  queues.set(user, next);
  return next;
}
function log(...a) { console.log(new Date().toISOString(), ...a); }

async function deliver(to, out) {
  for (const t of out.texts) await wa.sendText(to, t);
  for (const f of out.files) await wa.sendDocument(to, f.buffer, f.filename, f.caption);
}

async function handleMessage(m) {
  const from = m.from;
  if (!ALLOWED.includes(from)) {
    log('refused number', from, '(add it to ALLOWED_NUMBERS to give access)');
    await wa.sendText(from, 'This assistant is private. Ask the administrator to add your number ' + from + ' to the allowed list.');
    return;
  }
  wa.markRead(m.id);
  const sess = getSession(from);
  try {
    if (m.type === 'text') {
      log('text from', from, JSON.stringify(m.text.body).slice(0, 120));
      await deliver(from, await agent.onText(sess, m.text.body));
    } else if (m.type === 'document') {
      const d = m.document; const name = d.filename || 'wire_list.xls';
      log('file from', from, name);
      if (!/\.(xls|xlsx|xlsm|htm|html)$/i.test(name)) { await wa.sendText(from, 'Send the wire list as .xls, .xlsx or .htm (the export from the system). "' + name + '" is not a wire list.'); return; }
      const f = await wa.downloadMedia(d.id);
      if (f.buffer.length > MAX_FILE) { await wa.sendText(from, 'This file is too big (' + Math.round(f.buffer.length / 1e6) + ' MB).'); return; }
      let info;
      try { info = sess.addFile(name, f.buffer, d.caption); } catch (e) { await wa.sendText(from, 'I could not read "' + name + '": ' + e.message); return; }
      info.caption = d.caption || '';
      await deliver(from, await agent.onFile(sess, info));
    } else if (m.type === 'image' || m.type === 'audio' || m.type === 'video' || m.type === 'sticker') {
      await wa.sendText(from, 'Send me wire-list files (.xls / .xlsx / .htm) or a question in text. Drawings are read in the app, not here.');
    }
  } catch (e) {
    log('error', e.stack || e.message);
    try { await wa.sendText(from, 'Something went wrong: ' + e.message.slice(0, 200)); } catch (e2) { /* ignore */ }
  }
}

function validSignature(raw, header) {
  if (!APP_SECRET) return true;
  if (!header || !header.startsWith('sha256=')) return false;
  const want = crypto.createHmac('sha256', APP_SECRET).update(raw).digest('hex');
  const got = header.slice(7);
  return want.length === got.length && crypto.timingSafeEqual(Buffer.from(want), Buffer.from(got));
}

const server = http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  if (req.method === 'GET' && url.pathname === '/webhook') {
    if (url.searchParams.get('hub.mode') === 'subscribe' && VERIFY_TOKEN && url.searchParams.get('hub.verify_token') === VERIFY_TOKEN) { res.writeHead(200); res.end(url.searchParams.get('hub.challenge')); log('webhook verified by Meta'); }
    else { res.writeHead(403); res.end('forbidden'); }
    return;
  }
  if (req.method === 'POST' && url.pathname === '/webhook') {
    const parts = []; req.on('data', c => parts.push(c));
    req.on('end', () => {
      const raw = Buffer.concat(parts);
      if (!validSignature(raw, req.headers['x-hub-signature-256'])) { res.writeHead(401); res.end(); log('bad signature'); return; }
      res.writeHead(200); res.end('ok');               // answer Meta at once, work afterwards
      let body; try { body = JSON.parse(raw.toString('utf8')); } catch (e) { return; }
      (body.entry || []).forEach(en => (en.changes || []).forEach(ch => ((ch.value || {}).messages || []).forEach(m => {
        if (seen.has(m.id)) return; seen.add(m.id); if (seen.size > 5000) seen.clear();
        enqueue(m.from, () => handleMessage(m));
      })));
    });
    return;
  }
  if (req.method === 'GET' && (url.pathname === '/' || url.pathname === '/health')) {
    res.writeHead(200, { 'Content-Type': 'text/plain' });
    res.end('Harness Wire Comparison WhatsApp assistant is running. AI: ' + (agent.usesAI() ? 'on' : 'off (simple commands)') + '. Allowed numbers: ' + ALLOWED.length + '.');
    return;
  }
  res.writeHead(404); res.end();
});
server.listen(PORT, () => log('listening on', PORT, '| AI', agent.usesAI() ? 'on' : 'off', '| allowed numbers', ALLOWED.length));
module.exports = server;
