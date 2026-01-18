// Outlook (Microsoft Graph) mail sender
// API:
// - send({ to, subject, html, text, attachments?, userId?, saveToSentItems?, auth?, debug? })
//   attachments: [{ name, path? | dataBase64? | contentBytesBase64?, contentType? }]
// Notes:
// - If userId provided, POST /users/{userId}/sendMail, else /me/sendMail (delegated).

(function(){
  const graph = require('graph@latest');
  const b64 = require('b64@latest');
  const j = require('json@latest');
  const log = require('log@latest').create('outlook');

  async function readBase64(path, opts){
    const storage = sys.storage.get('outlook', opts);
    const r = await storage.read({ path }).catch(() => null);
    return r && r.dataBase64 || '';
  }

  function normalizeRecipients(to){
    if (Array.isArray(to)) return to.filter(Boolean).map(x => (''+x)).map(address => ({ emailAddress: { address } }));
    if (typeof to === 'string' && to) return [{ emailAddress: { address: to } }];
    return [];
  }

  async function buildAttachments(list, opts){
    const out = [];
    const arr = Array.isArray(list) ? list : [];
    for (const a of arr){
      const name = a && a.name ? String(a.name) : 'file';
      const contentType = a && a.contentType ? String(a.contentType) : 'application/octet-stream';
      let contentBytes = a && (a.contentBytesBase64 || a.dataBase64) || '';
      if (!contentBytes && a && a.path){ contentBytes = await readBase64(a.path, opts).catch(()=> ''); }
      if (!contentBytes) continue;
      out.push({ '@odata.type': '#microsoft.graph.fileAttachment', name, contentType, contentBytes });
    }
    return out;
  }

  async function send({ to, subject, html, text, attachments, userId, saveToSentItems, auth, debug, workflow } = {}){
    try {
      const recipients = normalizeRecipients(to);
      if (!recipients.length) return { ok:false, error:'outlook.send: missing to' };
      const contentType = (typeof html === 'string' && html.length) ? 'HTML' : 'Text';
      const content = (contentType === 'HTML') ? html : ('' + (text || ''));
      const atts = await buildAttachments(attachments, { workflow });
      const message = {
        subject: '' + (subject || ''),
        body: { contentType, content },
        toRecipients: recipients
      };
      if (atts.length) message.attachments = atts;
      const bodyObj = { message, saveToSentItems: (saveToSentItems==null ? true : !!saveToSentItems) };
      const path = userId ? `/users/${encodeURIComponent(userId)}/sendMail` : '/me/sendMail';
      const res = await graph.json({ path, method:'POST', bodyObj, debug: !!debug, auth });
      return res && res.ok ? { ok:true, data: res.data, status: res.status } : { ok:false, error: (res && res.error) || 'graph error', status: res && res.status };
    } catch (e){
      log.error('send:error', (e && (e.message||e)) || 'unknown');
      return { ok:false, error: (e && (e.message||String(e))) || 'unknown' };
    }
  }

  module.exports = { send };
})();
