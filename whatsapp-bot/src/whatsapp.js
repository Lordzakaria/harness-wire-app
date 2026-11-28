/* WhatsApp Business Cloud API (Meta Graph API) */
'use strict';
const GRAPH = (process.env.GRAPH_BASE || 'https://graph.facebook.com') + '/' + (process.env.GRAPH_VERSION || 'v22.0');
const TOKEN = () => process.env.WHATSAPP_TOKEN;
const PHONE_ID = () => process.env.PHONE_NUMBER_ID;

async function api(pathname, opts) {
  const r = await fetch(GRAPH + pathname, Object.assign({}, opts, { headers: Object.assign({ Authorization: 'Bearer ' + TOKEN() }, (opts && opts.headers) || {}) }));
  const txt = await r.text(); let j; try { j = JSON.parse(txt); } catch (e) { j = { raw: txt }; }
  if (!r.ok) throw new Error('WhatsApp API ' + r.status + ': ' + (j.error ? j.error.message : txt).slice(0, 300));
  return j;
}
/* WhatsApp text messages are limited to 4096 characters: split on line breaks */
function chunks(text, max) {
  max = max || 3900; const out = []; let cur = '';
  String(text).split('\n').forEach(line => {
    while (line.length > max) { if (cur) { out.push(cur); cur = ''; } out.push(line.slice(0, max)); line = line.slice(max); }
    if ((cur + '\n' + line).length > max) { out.push(cur); cur = line; } else cur = cur ? cur + '\n' + line : line;
  });
  if (cur) out.push(cur);
  return out;
}
async function sendText(to, body) {
  for (const part of chunks(body)) {
    await api('/' + PHONE_ID() + '/messages', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ messaging_product: 'whatsapp', recipient_type: 'individual', to, type: 'text', text: { preview_url: false, body: part } }) });
  }
}
async function sendDocument(to, buffer, filename, caption) {
  const fd = new FormData();
  fd.append('messaging_product', 'whatsapp');
  fd.append('type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  fd.append('file', new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), filename);
  const up = await api('/' + PHONE_ID() + '/media', { method: 'POST', body: fd });
  await api('/' + PHONE_ID() + '/messages', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ messaging_product: 'whatsapp', to, type: 'document', document: { id: up.id, filename, caption: caption || '' } }) });
}
/* incoming files: media id -> temporary url -> bytes */
async function downloadMedia(mediaId) {
  const meta = await api('/' + mediaId, { method: 'GET' });
  const r = await fetch(meta.url, { headers: { Authorization: 'Bearer ' + TOKEN() } });
  if (!r.ok) throw new Error('could not download the file (' + r.status + ')');
  return { buffer: Buffer.from(await r.arrayBuffer()), mime: meta.mime_type, size: meta.file_size };
}
async function markRead(messageId) {
  try { await api('/' + PHONE_ID() + '/messages', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ messaging_product: 'whatsapp', status: 'read', message_id: messageId }) }); } catch (e) { /* not important */ }
}
module.exports = { sendText, sendDocument, downloadMedia, markRead, chunks };
