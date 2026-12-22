/**
 * MAILING GMAIL — Google Apps Script V8
 * Servizio avanzato richiesto: Gmail API (identificatore Gmail).
 * Foglio Mailing: A Gruppo | B Indirizzi CCN | C Stato | D Data/ora | E (facoltativa).
 * Non invia nulla all'apertura del foglio. Gli invii usano esclusivamente CCN.
 */
const CFG = Object.freeze({
  MAILING: 'Mailing', SETTINGS: 'Impostazioni', LOG: 'Registro invii',
  TZ: 'Europe/Rome', DATE: 'dd/MM/yyyy HH:mm', DATE_CELL: 'dd/mm/yyyy hh:mm:ss',
  MAX_GROUP: 25, MAX_RUNTIME: 270000, JOB: 'MAILING_JOB_V2',
  HANDLER: 'inviaTuttiIGruppiAutomatico',
  SENT: 'INVIATA', SENDING: 'IN CORSO', CHECK: 'DA VERIFICARE',
  DEFAULTS: [
    ['Oggetto bozza Gmail', ''],
    ['Firma Google Drive', ''],
    ['Nome mittente', 'Asi Campania'],
    ['Pausa tra gruppi (ms)', 1500]
  ]
});

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📧 Mailing Gmail')
    .addItem('⚙️ Apri Impostazioni', 'apriImpostazioni')
    .addItem('🧪 Invia test', 'inviaTest')
    .addSeparator()
    .addItem('📤 Invia prossimo gruppo', 'inviaProssimoGruppo')
    .addItem('🚀 Invia tutti i gruppi', 'inviaTuttiIGruppi')
    .addItem('▶️ Riprendi dal gruppo…', 'riprendiDalGruppo')
    .addSeparator()
    .addItem('📅 Programma invio…', 'programmaInvio')
    .addItem('🕒 Mostra invio programmato', 'mostraInvioProgrammato')
    .addItem('❌ Annulla invio programmato', 'annullaInvioProgrammato')
    .addSeparator()
    .addItem('🔍 Controlla indirizzi', 'controllaIndirizzi')
    .addItem('🎨 Sistema colori/stato', 'sistemaColoriStato')
    .addItem('📋 Apri Registro invii', 'apriRegistroInvii')
    .addItem('🔄 Azzera stati per nuova campagna', 'azzeraStatoInvii')
    .addToUi();
}

// ---- Interfaccia e fogli ---------------------------------------------------

function manuale_(fn) {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = fn(SpreadsheetApp.getActiveSpreadsheet(), ui);
    if (result !== undefined && result !== null) ui.alert(String(result));
  } catch (e) {
    ui.alert('Operazione interrotta', errore_(e), ui.ButtonSet.OK);
  }
}

function blocco_(fn, attesa = 5000) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(attesa)) throw new Error('Un altro invio è in corso. Riprova più tardi.');
  try { return fn(); }
  finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}

function conferma_(ui, testo) {
  return ui.alert('Conferma', testo, ui.ButtonSet.YES_NO) === ui.Button.YES;
}

function errore_(e) { return String(e && e.message || e); }
function testo_(v) { return String(v == null ? '' : v).trim(); }
function hash_(s) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
  ).replace(/=+$/, '');
}

function foglioMailing_(ss) {
  const sh = ss.getSheetByName(CFG.MAILING);
  if (!sh) throw new Error('Foglio "Mailing" non trovato.');
  return sh;
}

function impostazioni_(ss) {
  let sh = ss.getSheetByName(CFG.SETTINGS);
  if (!sh) {
    sh = ss.insertSheet(CFG.SETTINGS);
    sh.getRange(1, 1, 5, 2).setValues([['Impostazione', 'Valore'], ...CFG.DEFAULTS]);
    sh.getRange('A1:B1').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 240);
    sh.setColumnWidth(2, 450);
  }
  return sh;
}

function registro_(ss) {
  if (ss.getSpreadsheetTimeZone() !== CFG.TZ) ss.setSpreadsheetTimeZone(CFG.TZ);
  let sh = ss.getSheetByName(CFG.LOG);
  if (!sh) {
    sh = ss.insertSheet(CFG.LOG);
    sh.getRange(1, 1, 1, 6).setValues([[
      'Data e ora', 'Tipo', 'Gruppo', 'Destinatari', 'Esito', 'Dettaglio'
    ]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat(CFG.DATE_CELL);
  }
  if (sh.getRange('A2').getNumberFormat() !== CFG.DATE_CELL) {
    sh.getRange('A:A').setNumberFormat(CFG.DATE_CELL);
  }
  return sh;
}

function log_(sh, tipo, gruppo, numero, esito, dettaglio) {
  // Evita che valori provenienti dalla bozza vengano interpretati come formule.
  const safe = v => typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v;
  sh.appendRow([new Date(), tipo, safe(gruppo), numero, esito, safe(dettaglio || '')]);
}

function logSicuro_(sh, tipo, gruppo, numero, esito, dettaglio) {
  try { log_(sh, tipo, gruppo, numero, esito, dettaglio); }
  catch (e) { console.error(errore_(e)); }
}

function preparaFoglio_(ss) {
  const sh = foglioMailing_(ss);
  if (ss.getSpreadsheetTimeZone() !== CFG.TZ) ss.setSpreadsheetTimeZone(CFG.TZ);
  const c = sh.getRange(2, 3, Math.max(1, sh.getMaxRows() - 1), 1);
  const formule = [
    ['=$C2="INVIATA"', '#b7e1cd', '#174e2d'],
    ['=$C2="IN CORSO"', '#fce8b2', '#7a4900'],
    ['=$C2="DA VERIFICARE"', '#f4c7c3', '#8a1c16']
  ];
  const vecchie = sh.getConditionalFormatRules();
  const gestite = new Set(formule.map(f => f[0]));
  const riconosci = r => {
    const b = r.getBooleanCondition();
    return b && b.getCriteriaType() === SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA &&
      gestite.has(String(b.getCriteriaValues()[0]));
  };
  if (vecchie.filter(riconosci).length !== formule.length) {
    const nuove = formule.map(([f, bg, fg]) => SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(f).setBackground(bg).setFontColor(fg).setRanges([c]).build());
    sh.setConditionalFormatRules([...nuove, ...vecchie.filter(r => !riconosci(r))]);
  }
  const validation = c.getCell(1, 1).getDataValidation();
  const tipi = SpreadsheetApp.DataValidationCriteria;
  const list = validation && validation.getCriteriaType() === tipi.VALUE_IN_LIST
    ? validation.getCriteriaValues()[0].map(String) : [];
  if (![CFG.SENT, CFG.SENDING, CFG.CHECK].every(s => list.includes(s))) {
    c.setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList([CFG.SENT, CFG.SENDING, CFG.CHECK], true)
      .setAllowInvalid(true).build());
  }
  const d = sh.getRange(2, 4, Math.max(1, sh.getMaxRows() - 1), 1);
  if (d.getCell(1, 1).getNumberFormat() !== CFG.DATE_CELL) d.setNumberFormat(CFG.DATE_CELL);
  return sh;
}

function apriImpostazioni() {
  manuale_((ss) => blocco_(() => { ss.setActiveSheet(impostazioni_(ss)); }));
}

function apriRegistroInvii() {
  manuale_((ss) => blocco_(() => { ss.setActiveSheet(registro_(ss)); }));
}

function sistemaColoriStato() {
  manuale_(ss => blocco_(() => { preparaFoglio_(ss); return 'Colori e formato data/ora aggiornati.'; }));
}

function leggiConfig_(ss) {
  const sh = impostazioni_(ss);
  const values = sh.getDataRange().getValues();
  const m = new Map(values.map(r => [testo_(r[0]).toLowerCase(), testo_(r[1])]));
  const get = (...names) => names.map(n => m.get(n.toLowerCase())).find(v => v !== undefined) || '';
  const subject = get('Oggetto bozza Gmail', 'Oggetto mail', 'Oggetto');
  const signature = get('Firma Google Drive', 'ID immagine firma', 'ID_IMMAGINE_FIRMA');
  const name = get('Nome mittente', 'NOME_MITTENTE');
  const pause = get('Pausa tra gruppi (ms)', 'Pausa tra gruppi');
  const test = get('Email test', 'EMAIL_TEST');
  if (!subject) throw new Error('Inserisci l’oggetto esatto della bozza in Impostazioni.');
  if (/[\r\n]/.test(name + subject)) throw new Error('Oggetto e nome mittente devono stare su una riga.');
  // 0 è consentito; l'impostazione è in millisecondi.
  const ms = pause === '' ? 1500 : Number(pause.replace(/\s/g, '').replace(',', '.'));
  if (!Number.isInteger(ms) || ms < 0 || ms > 30000) {
    throw new Error('Pausa non valida: inserisci un numero da 0 a 30000 ms.');
  }
  return {subject, signature, name, ms, test};
}

// ---- Destinatari ----------------------------------------------------------

function emailValida_(s) {
  if (s.length > 254) return false;
  const at = s.lastIndexOf('@');
  if (at < 1 || at > 64 || s.indexOf('@') !== at) return false;
  const local = s.slice(0, at), domain = s.slice(at + 1);
  return /^[A-Za-z0-9!#$%&'*+\-/=?^_`{|}~]+(?:\.[A-Za-z0-9!#$%&'*+\-/=?^_`{|}~]+)*$/.test(local) &&
    domain.length <= 253 && domain.includes('.') &&
    domain.split('.').every(p => /^[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?$/.test(p));
}

function pec_(s) {
  const domain = s.split('@').pop().toLowerCase();
  return /(^|[.\-])(pec|postecert|legalmail|certificata|certmail|pecmail)([.\-]|$)/.test(domain) ||
    /^(?:pec\.|postacert\.|postecert\.)/.test(domain) ||
    /^(?:arubapec|registerpec|legalpec|pecmail)\./.test(domain);
}

function leggiGruppi_(sh, mittente) {
  if (sh.getLastRow() < 2) throw new Error('Nessun gruppo nel foglio Mailing.');
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  const groups = [], problemi = [], bloccanti = [];
  const groupIds = new Set(), seen = new Map();
  // Se un indirizzo compare anche in un gruppo già inviato, questo ha precedenza.
  const sentAddresses = new Map();
  rows.forEach(v => {
    if (testo_(v[2]).toUpperCase() !== CFG.SENT) return;
    testo_(v[1]).split(/[,;\s]+/).filter(Boolean).forEach(a => {
      if (emailValida_(a)) sentAddresses.set(a.toLowerCase(), testo_(v[0]));
    });
  });
  rows.forEach((v, i) => {
    const id = testo_(v[0]), raw = testo_(v[1]), status = testo_(v[2]).toUpperCase();
    if (!id && !raw && !status) return;
    if (!id || !raw) { bloccanti.push('Riga ' + (i + 2) + ': gruppo o indirizzi mancanti.'); return; }
    if (groupIds.has(id)) bloccanti.push('Gruppo ripetuto: ' + id);
    groupIds.add(id);
    const emails = [], scarti = [];
    raw.split(/[,;\s]+/).filter(Boolean).forEach(item => {
      const address = item.trim(), key = address.toLowerCase();
      let reason = '';
      if (!emailValida_(address)) reason = 'indirizzo non valido';
      else if (pec_(address)) reason = 'PEC riconoscibile';
      else if (key === mittente.toLowerCase()) reason = 'indirizzo del mittente';
      else if (status !== CFG.SENT && sentAddresses.has(key)) reason = 'già presente nel gruppo inviato ' + sentAddresses.get(key);
      else if (seen.has(key)) reason = 'duplicato del gruppo ' + seen.get(key);
      if (reason) { scarti.push(address + ' (' + reason + ')'); return; }
      seen.set(key, id);
      emails.push(address);
    });
    if (scarti.length) problemi.push('Gruppo ' + id + ': ' + scarti.join('; '));
    if (emails.length > CFG.MAX_GROUP) bloccanti.push('Gruppo ' + id + ': oltre ' + CFG.MAX_GROUP + ' indirizzi validi.');
    if (!emails.length && status !== CFG.SENT) bloccanti.push('Gruppo ' + id + ': nessun indirizzo valido.');
    if (status && ![CFG.SENT, CFG.SENDING, CFG.CHECK].includes(status)) {
      bloccanti.push('Gruppo ' + id + ': stato non riconosciuto "' + status + '".');
    }
    groups.push({row: i + 2, id, raw, status, emails, scarti});
  });
  return {groups, problemi, bloccanti};
}

function controllaPiano_(data) {
  const incerti = data.groups.filter(g => [CFG.SENDING, CFG.CHECK].includes(g.status));
  if (incerti.length) throw new Error('Verifica prima in Gmail i gruppi ' +
    incerti.map(g => g.id).join(', ') +
    '. Se risultano inviati, imposta INVIATA; altrimenti cancella lo stato solo dopo avere verificato.');
  if (data.bloccanti.length) throw new Error(data.bloccanti.join('\n'));
}

function mittente_() {
  const email = testo_(Gmail.Users.getProfile('me').emailAddress);
  if (!emailValida_(email)) throw new Error('Impossibile identificare l’account Gmail mittente.');
  return email;
}

function controllaIndirizzi() {
  manuale_(ss => blocco_(() => {
    const data = leggiGruppi_(foglioMailing_(ss), mittente_());
    const reg = registro_(ss);
    data.problemi.forEach(p => log_(reg, 'CONTROLLO', '', '', 'SCARTO', p));
    data.bloccanti.forEach(p => log_(reg, 'CONTROLLO', '', '', 'ERRORE', p));
    return data.groups.length + ' gruppi, ' +
      data.groups.reduce((n, g) => n + g.emails.length, 0) + ' indirizzi utilizzabili.\n' +
      (data.bloccanti.length || data.problemi.length
        ? [...data.bloccanti, ...data.problemi].slice(0, 15).join('\n') + '\nDettagli nel Registro invii.'
        : 'Nessuna anomalia rilevata.');
  }));
}

// ---- Bozza e MIME: preparazione UNA volta per esecuzione --------------------

function headerUtf8_(s) {
  if (/[\r\n]/.test(s)) throw new Error('Testo non valido in un’intestazione MIME.');
  // Blocchi RFC 2047, senza spezzare caratteri Unicode.
  const out = [];
  let chunk = '', bytes = 0;
  for (const ch of s) {
    const cp = ch.codePointAt(0), n = cp < 128 ? 1 : cp < 2048 ? 2 : cp < 65536 ? 3 : 4;
    if (chunk && bytes + n > 42) {
      out.push('=?UTF-8?B?' + Utilities.base64Encode(chunk, Utilities.Charset.UTF_8) + '?=');
      chunk = '';
      bytes = 0;
    }
    chunk += ch;
    bytes += n;
  }
  if (chunk) out.push('=?UTF-8?B?' + Utilities.base64Encode(chunk, Utilities.Charset.UTF_8) + '?=');
  return out.join('\r\n ');
}

function base64Righe_(base64) {
  return base64.replace(/.{1,76}/g, '$&\r\n').replace(/\r\n$/, '');
}

function parteTesto_(type, value) {
  return 'Content-Type: ' + type + '; charset=UTF-8\r\n' +
    'Content-Transfer-Encoding: base64\r\n\r\n' +
    base64Righe_(Utilities.base64Encode(value, Utilities.Charset.UTF_8));
}

function multipart_(type, boundary, parts) {
  return 'Content-Type: multipart/' + type + '; boundary="' + boundary + '"\r\n\r\n' +
    parts.map(p => '--' + boundary + '\r\n' + p + '\r\n').join('') +
    '--' + boundary + '--';
}

function mimeType_(s) {
  return /^[\w.+-]+\/[\w.+-]+$/.test(s) ? s : 'application/octet-stream';
}

function nomeMime_(name) {
  return encodeURIComponent(name || 'allegato').replace(/[!'()*]/g, c =>
    '%' + c.charCodeAt(0).toString(16).toUpperCase());
}

function parteFile_(file) {
  if (file.cid && !/^[^<>\s\r\n]+$/.test(file.cid)) throw new Error('Content-ID immagine non valido.');
  const disposition = file.cid ? 'inline' : 'attachment';
  return 'Content-Type: ' + mimeType_(file.type) + '\r\n' +
    'Content-Transfer-Encoding: base64\r\n' +
    'Content-Disposition: ' + disposition + ";\r\n filename*=UTF-8''" + nomeMime_(file.name) + '\r\n' +
    (file.cid ? 'Content-ID: <' + file.cid + '>\r\n' : '') + '\r\n' +
    base64Righe_(file.data);
}

function fileBlob_(b, cid) {
  return {name: b.getName() || 'allegato', type: b.getContentType() || 'application/octet-stream',
    data: Utilities.base64Encode(b.getBytes()), cid: cid || ''};
}

function idFirma_(s) {
  if (!s) return '';
  const match = s.match(/\/d\/([\w-]{10,})/) || s.match(/[?&]id=([\w-]{10,})/) ||
    s.match(/^([\w-]{10,})$/);
  if (!match) throw new Error('Firma Google Drive: inserisci l’ID del file o il link completo al singolo file.');
  return match[1];
}

function inlineBozza_(draft, html) {
  // Solo se la bozza contiene immagini incorporate: mantieni i loro Content-ID originali.
  const refs = new Set(Array.from(html.matchAll(/\bcid:([^"'<>\s]+)/gi),
    m => { try { return decodeURIComponent(m[1]); } catch (_) { return m[1]; } }));
  if (!refs.size) return [];
  const msg = Gmail.Users.Drafts.get('me', draft.getId(), {format: 'full'}).message;
  const out = [];
  function visita(p) {
    (p.parts || []).forEach(visita);
    const h = (p.headers || []).find(x => x.name.toLowerCase() === 'content-id');
    const cid = h ? h.value.trim().replace(/^<|>$/g, '') : '';
    if (!refs.has(cid)) return;
    const body = p.body || {};
    const data = body.attachmentId
      ? Gmail.Users.Messages.Attachments.get('me', msg.id, body.attachmentId).data
      : body.data;
    if (!data) throw new Error('Immagine incorporata della bozza illeggibile: ' + cid);
    let b64 = data.replace(/-/g, '+').replace(/_/g, '/');
    b64 += '='.repeat((4 - b64.length % 4) % 4);
    out.push({name: p.filename || 'immagine', type: p.mimeType, data: b64, cid});
    refs.delete(cid);
  }
  visita(msg.payload);
  if (refs.size) throw new Error('Immagini incorporate non recuperabili: ' + [...refs].join(', '));
  return out;
}

function preparaMessaggio_(config, sender) {
  const candidates = GmailApp.getDrafts().map(d => ({draft: d, message: d.getMessage()}))
    .filter(x => x.message.getSubject() === config.subject);
  if (candidates.length !== 1) throw new Error(candidates.length
    ? 'Esistono più bozze con lo stesso oggetto. Rendilo univoco.'
    : 'Nessuna bozza con l’oggetto esatto: ' + config.subject);
  const {draft, message} = candidates[0];
  let html = message.getBody();
  let plain = message.getPlainBody();
  const inline = inlineBozza_(draft, html);
  const attachments = message.getAttachments({includeInlineImages: false, includeAttachments: true})
    .map(b => fileBlob_(b));
  const tag = '{{FIRMA_IMG}}';
  if (config.signature) {
    const id = idFirma_(config.signature);
    const f = DriveApp.getFileById(id);
    const blob = f.getBlob();
    if (!/^image\//i.test(blob.getContentType() || '')) throw new Error('Il file della firma non è un’immagine.');
    const cid = 'firma-' + hash_(id).slice(0, 20) + '@mailing';
    inline.push(fileBlob_(blob, cid));
    const img = '<img src="cid:' + cid + '" alt="Firma" style="max-width:100%;height:auto;">';
    if (html.includes(tag)) html = html.split(tag).join(img);
    else if (/<\/body\s*>/i.test(html)) html = html.replace(/<\/body\s*>/i, '<br>' + img + '</body>');
    else html += '<br>' + img;
    plain = plain.split(tag).join('');
  } else if (html.includes(tag) || plain.includes(tag)) {
    throw new Error('La bozza contiene {{FIRMA_IMG}}, ma in Impostazioni manca l’ID della firma.');
  }
  // Nessun destinatario della bozza viene conservato.
  const suffix = hash_(draft.getId()).replace(/[^a-zA-Z0-9]/g, '').slice(0, 24);
  let htmlPart = parteTesto_('text/html', html);
  if (inline.length) htmlPart = multipart_('related', 'rel_' + suffix,
    [htmlPart, ...inline.map(parteFile_)]);
  let mime = multipart_('alternative', 'alt_' + suffix,
    [parteTesto_('text/plain', plain), htmlPart]);
  if (attachments.length) mime = multipart_('mixed', 'mix_' + suffix,
    [mime, ...attachments.map(parteFile_)]);
  const from = config.name ? headerUtf8_(config.name) + ' <' + sender + '>' : sender;
  const headers = 'From: ' + from + '\r\nSubject: ' + headerUtf8_(config.subject) +
    '\r\nMIME-Version: 1.0\r\n';
  return {headers, mime, fingerprint: hash_(draft.getId() + '\n' + headers + mime)};
}

function inviaMime_(mail, bcc) {
  if (!bcc.length || bcc.length > CFG.MAX_GROUP || !bcc.every(emailValida_)) {
    throw new Error('Elenco CCN non valido.');
  }
  // Folding RFC: massimo una riga per indirizzo, nessun To/Cc e nessuna copia a sé.
  const raw = 'Bcc: ' + bcc.join(',\r\n ') + '\r\n' + mail.headers + mail.mime;
  const result = Gmail.Users.Messages.send({
    raw: Utilities.base64EncodeWebSafe(raw, Utilities.Charset.UTF_8)
  }, 'me');
  if (!result || !result.id) throw new Error('Gmail non ha restituito un ID del messaggio.');
  return result.id;
}

// ---- Invii: un solo flusso per manuale e automatico -------------------------

function preparaPiano_(ss) {
  const sh = preparaFoglio_(ss), reg = registro_(ss);
  const config = leggiConfig_(ss), sender = mittente_();
  const data = leggiGruppi_(sh, sender);
  controllaPiano_(data);
  return {sh, reg, config, sender, data};
}

function firmaPiano_(p, mail) {
  // Include lo stato: una modifica manuale dopo la programmazione invalida il piano.
  return hash_(JSON.stringify([p.config, p.sender, mail.fingerprint,
    p.data.groups.map(g => [g.row, g.id, g.raw, g.status])]));
}

function eseguiPiano_(p, mail, tipo, limite, started) {
  const pending = p.data.groups.filter(g => g.status !== CFG.SENT);
  const targets = pending.slice(0, limite);
  let sent = 0;
  if (!targets.length) return 'Tutti i gruppi risultano già inviati.';
  for (const g of targets) {
    if (Date.now() - started > CFG.MAX_RUNTIME) break;
    const state = p.sh.getRange(g.row, 3, 1, 2);
    // Persistenza prima della chiamata a Gmail: in caso di esito incerto niente reinvio automatico.
    state.setValues([[CFG.SENDING, '']]);
    SpreadsheetApp.flush();
    let id;
    try {
      id = inviaMime_(mail, g.emails);
    } catch (e) {
      try { state.setValues([[CFG.CHECK, '']]); SpreadsheetApp.flush(); }
      catch (writeErr) { console.error(errore_(writeErr)); }
      logSicuro_(p.reg, tipo, g.id, g.emails.length, CFG.CHECK, errore_(e));
      throw new Error('Gruppo ' + g.id + ': controlla Posta inviata prima di un nuovo tentativo. ' + errore_(e));
    }
    try {
      state.setValues([[CFG.SENT, new Date()]]);
      SpreadsheetApp.flush();
    } catch (e) {
      logSicuro_(p.reg, tipo, g.id, g.emails.length, CFG.CHECK, 'Gmail ID: ' + id + '; errore aggiornando il foglio: ' + errore_(e));
      throw new Error('Gmail ha accettato il gruppo ' + g.id + ', ma il foglio non è stato aggiornato. ID: ' + id);
    }
    sent++;
    log_(p.reg, tipo, g.id, g.emails.length, CFG.SENT,
      'Gmail ID: ' + id + ' | ' + p.config.subject +
      (g.scarti.length ? ' | Esclusi: ' + g.scarti.join('; ') : ''));
    // La pausa è applicata solo tra due gruppi effettivamente da spedire.
    if (sent < targets.length && p.config.ms &&
      Date.now() - started + p.config.ms < CFG.MAX_RUNTIME) Utilities.sleep(p.config.ms);
  }
  const msg = sent + ' gruppi inviati; ' + (pending.length - sent) + ' ancora da inviare.';
  if (sent < targets.length) {
    log_(p.reg, tipo, '', 0, 'PARZIALE', 'Limite di esecuzione prudenziale. ' + msg);
  }
  return msg;
}

function invioManuale_(limite) {
  manuale_((ss, ui) => {
    if (!conferma_(ui, (limite === 1 ? 'Inviare il prossimo gruppo non inviato' :
      'Inviare tutti i gruppi non inviati') + ' usando la bozza indicata in Impostazioni?')) return;
    return blocco_(() => {
      vietaSeProgrammato_();
      const started = Date.now(), p = preparaPiano_(ss);
      if (!p.data.groups.some(g => g.status !== CFG.SENT)) return 'Tutti i gruppi sono già inviati.';
      return eseguiPiano_(p, preparaMessaggio_(p.config, p.sender), 'MANUALE', limite, started);
    });
  });
}

function inviaProssimoGruppo() { invioManuale_(1); }
function inviaTuttiIGruppi() { invioManuale_(Infinity); }

function inviaTest() {
  manuale_((ss, ui) => {
    if (!conferma_(ui, 'Inviare una sola email di prova all’indirizzo test (o al tuo account Gmail)?')) return;
    return blocco_(() => {
      if (ss.getSpreadsheetTimeZone() !== CFG.TZ) ss.setSpreadsheetTimeZone(CFG.TZ);
      const config = leggiConfig_(ss), sender = mittente_(), target = config.test || sender;
      if (!emailValida_(target)) throw new Error('Indirizzo test non valido.');
      const id = inviaMime_(preparaMessaggio_(config, sender), [target]);
      log_(registro_(ss), 'TEST', '', 1, CFG.SENT, 'Gmail ID: ' + id + ' | ' + config.subject);
      return 'Test inviato a ' + target + '. Nessun gruppo è stato segnato come inviato.';
    });
  });
}

// ---- Programmazione one-shot, ora italiana --------------------------------

function props_() { return PropertiesService.getScriptProperties(); }

function job_() {
  const s = props_().getProperty(CFG.JOB);
  return s ? JSON.parse(s) : null;
}

function rimuoviTrigger_(uid) {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === CFG.HANDLER && (!uid || t.getUniqueId() === uid))
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function vietaSeProgrammato_() {
  if (job_()) throw new Error('È presente un invio programmato. Annullalo prima di procedere manualmente o modificare gli stati.');
}

function dataItaliana_(s) {
  if (!/^\d{2}\/\d{2}\/\d{4} \d{2}:\d{2}$/.test(s)) {
    throw new Error('Formato richiesto: GG/MM/AAAA HH:MM, ad esempio 25/12/2026 09:00.');
  }
  const d = Utilities.parseDate(s, CFG.TZ, CFG.DATE);
  if (Utilities.formatDate(d, CFG.TZ, CFG.DATE) !== s) throw new Error('Data o ora italiana non valida.');
  // Nella notte del ritorno all'ora solare, l'ora ripetuta è ambigua.
  if ([-3600000, 3600000].some(offset =>
    Utilities.formatDate(new Date(d.getTime() + offset), CFG.TZ, CFG.DATE) === s)) {
    throw new Error('Ora ambigua per il cambio dell’ora legale. Scegli un altro orario.');
  }
  if (d.getTime() <= Date.now()) throw new Error('La data deve essere futura.');
  return d;
}

function programmaInvio() {
  manuale_((ss, ui) => {
    const response = ui.prompt('Programma invio', 'Inserisci data e ora italiana (GG/MM/AAAA HH:MM).',
      ui.ButtonSet.OK_CANCEL);
    if (response.getSelectedButton() !== ui.Button.OK) return;
    const date = dataItaliana_(response.getResponseText().trim());
    if (!conferma_(ui, 'Programmare tutti i gruppi non inviati per il ' +
      Utilities.formatDate(date, CFG.TZ, CFG.DATE) + '?')) return;
    return blocco_(() => {
      vietaSeProgrammato_();
      const p = preparaPiano_(ss);
      if (!p.data.groups.some(g => g.status !== CFG.SENT)) return 'Nessun gruppo da programmare.';
      const fingerprint = firmaPiano_(p, preparaMessaggio_(p.config, p.sender));
      if (date.getTime() <= Date.now()) throw new Error('L’orario è già trascorso. Riprogramma.');
      // Elimina solo i vecchi trigger di invio di questo script e di questo account.
      rimuoviTrigger_();
      const trigger = ScriptApp.newTrigger(CFG.HANDLER).timeBased().at(date).create();
      const job = {uid: trigger.getUniqueId(), spreadsheetId: ss.getId(),
        time: date.getTime(), fingerprint, sender: p.sender};
      try { props_().setProperty(CFG.JOB, JSON.stringify(job)); }
      catch (e) { rimuoviTrigger_(job.uid); throw e; }
      logSicuro_(p.reg, 'PROGRAMMAZIONE', '', 0, 'PROGRAMMATO',
        Utilities.formatDate(date, CFG.TZ, CFG.DATE) + ' | ' + p.config.subject);
      return 'Invio programmato per il ' + Utilities.formatDate(date, CFG.TZ, CFG.DATE) +
        ' (ora italiana). Google potrebbe avviarlo con un ritardo.';
    });
  });
}

function mostraInvioProgrammato() {
  manuale_(() => {
    const j = job_();
    if (!j) return 'Nessun invio programmato.';
    const hasTrigger = ScriptApp.getProjectTriggers().some(t => t.getUniqueId() === j.uid);
    return 'Invio: ' + Utilities.formatDate(new Date(j.time), CFG.TZ, CFG.DATE) +
      ' — ora italiana.\nAccount: ' + j.sender +
      (!hasTrigger ? '\nTrigger non visibile a questo account: verifica o annulla la programmazione.' :
        j.time < Date.now() ? '\nOrario trascorso: controlla il Registro invii.' : '');
  });
}

function annullaInvioProgrammato() {
  manuale_((ss, ui) => {
    if (!conferma_(ui, 'Annullare l’invio programmato e i relativi trigger?')) return;
    return blocco_(() => {
      const j = job_();
      if (j && j.sender !== mittente_()) throw new Error('Annulla la programmazione dall’account che l’ha creata.');
      // Include eventuali trigger rimasti dalla versione precedente.
      rimuoviTrigger_();
      props_().deleteProperty(CFG.JOB);
      logSicuro_(registro_(ss), 'PROGRAMMAZIONE', '', 0, 'ANNULLATO', '');
      return 'Programmazione annullata. Gli invii già effettuati non vengono modificati.';
    });
  });
}

function inviaTuttiIGruppiAutomatico(e) {
  // Non si può invocare accidentalmente dall'editor senza un vero evento trigger.
  if (!e || !e.triggerUid) return;
  const started = Date.now();
  blocco_(() => {
    const j = job_();
    if (!j || String(e.triggerUid) !== j.uid) return;
    let reg;
    try {
      const ss = SpreadsheetApp.openById(j.spreadsheetId);
      reg = registro_(ss);
      const p = preparaPiano_(ss);
      if (j.sender !== p.sender) throw new Error('Account Gmail diverso da quello programmato.');
      if (!p.data.groups.some(g => g.status !== CFG.SENT)) {
        log_(reg, 'AUTOMATICO', '', 0, 'COMPLETATO', 'Nessun gruppo ancora da inviare.');
        return;
      }
      const mail = preparaMessaggio_(p.config, p.sender);
      if (firmaPiano_(p, mail) !== j.fingerprint) {
        throw new Error('Bozza, firma, impostazioni, destinatari o stati cambiati dopo la programmazione. Nessun invio; riprogramma.');
      }
      const result = eseguiPiano_(p, mail, 'AUTOMATICO', Infinity, started);
      // Il dettaglio di eventuali invii parziali è scritto da eseguiPiano_.
      log_(reg, 'AUTOMATICO', '', '', 'FINE', result);
    } catch (err) {
      if (reg) logSicuro_(reg, 'AUTOMATICO', '', 0, 'INTERROTTO', errore_(err));
      throw err;
    } finally {
      // Trigger one-shot: non riparte automaticamente neppure dopo un errore.
      props_().deleteProperty(CFG.JOB);
      rimuoviTrigger_(j.uid);
    }
  }, 30000);
}

// ---- Ripresa e reset per nuova campagna ------------------------------------

function riprendiDalGruppo() {
  manuale_((ss, ui) => {
    const r = ui.prompt('Riprendi dal gruppo', 'Inserisci il numero/identificativo esatto del gruppo.',
      ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    const target = r.getResponseText().trim();
    if (!target || !conferma_(ui, 'Confermi che tutti i gruppi precedenti a ' + target +
      ' sono stati già inviati? Saranno marcati INVIATA senza inventare date. Il gruppo scelto non viene reinviato se è già INVIATA.')) return;
    const result = blocco_(() => {
      vietaSeProgrammato_();
      const sh = preparaFoglio_(ss), data = leggiGruppi_(sh, mittente_());
      controllaPiano_(data);
      const idx = data.groups.findIndex(g => g.id === target || g.id.toLowerCase() === 'gruppo ' + target.toLowerCase());
      if (idx < 0) throw new Error('Gruppo ' + target + ' non trovato.');
      if (data.groups[idx].status === CFG.SENT) throw new Error('Il gruppo scelto risulta già INVIATA. Non sarà reinviato.');
      const before = data.groups.slice(0, idx).filter(g => !g.status);
      if (before.length) sh.getRangeList(before.map(g => 'C' + g.row)).setValue(CFG.SENT);
      log_(registro_(ss), 'RIPRESA', target, 0, 'PRONTO', before.length + ' gruppi anteriori marcati come già inviati su conferma.');
      return 'Ripresa predisposta dal gruppo ' + target + '. Ora usa Invia prossimo gruppo o Invia tutti i gruppi.';
    });
    return result;
  });
}

function azzeraStatoInvii() {
  manuale_((ss, ui) => {
    if (!conferma_(ui, 'Usa questa funzione SOLO per una nuova campagna. Cancella gli stati e le date di tutti i gruppi, consentendo un nuovo invio. Il Registro invii resta intatto. Continuare?')) return;
    return blocco_(() => {
      vietaSeProgrammato_();
      const sh = preparaFoglio_(ss);
      if (sh.getLastRow() < 2) return 'Nessun gruppo.';
      const r = sh.getRange(2, 3, sh.getLastRow() - 1, 2);
      if (r.getValues().some(v => [CFG.SENDING, CFG.CHECK].includes(testo_(v[0]).toUpperCase()))) {
        throw new Error('Esistono gruppi con esito incerto. Verifica prima in Gmail e risolvi gli stati.');
      }
      r.clearContent();
      log_(registro_(ss), 'RESET', '', 0, 'AZZERATO', 'Nuova campagna; conservato il registro storico.');
      return 'Stati e date azzerati. Il Registro invii è stato conservato.';
    });
  });
}
