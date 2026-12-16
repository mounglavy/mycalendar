/** Team Calendar – Google Apps Script backend. Data is stored in a Google Sheet. */
const TZ = Session.getScriptTimeZone();

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('Calendar')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------- storage (Google Sheet "Team Calendar Data") ----------
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function ss_() {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const s = SpreadsheetApp.create('Team Calendar Data');
  p.setProperty('SS_ID', s.getId()); s.getSheets()[0].setName('State'); return s;
}
function sheet_(n) { const s = ss_(); return s.getSheetByName(n) || s.insertSheet(n); }
function readState_() {
  const sh = sheet_('State'), n = sh.getLastRow(); if (!n) return null;
  try { return JSON.parse(sh.getRange(1, 1, n, 1).getValues().map(r => r[0]).join('')); } catch (e) { return null; }
}
function writeState_(st) {
  const sh = sheet_('State'), t = JSON.stringify(st), parts = [];
  for (let i = 0; i < t.length; i += 40000) parts.push([t.slice(i, i + 40000)]);
  sh.clear(); sh.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts);
  mirror_(st);
}
function put_(name, rows) { // human-readable copy
  const sh = sheet_(name); sh.clear();
  sh.getRange(1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
}
function mirror_(st) {
  const cn = id => { const c = (st.cals || []).find(x => x.id == id) || (st.cals || [])[0]; return c ? c.name : ''; };
  put_('Events', [['Calendar', 'Title', 'Date', 'Start', 'End', 'Reminder (min)', 'Note', 'Notified']]
    .concat((st.events || []).map(e => [cn(e.cal), e.title, e.date, e.start, e.end || '', String(e.remind || 0), e.note || '', e.fired ? 'yes' : 'no'])));
  put_('Notes', [['Calendar', 'Date', 'Note']].concat((st.notes || []).map(n => [cn(n.cal), n.date, n.text])));
}
function loadState() { return readState_(); }
function saveState(json) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const inc = JSON.parse(json), cur = readState_() || {}, old = {};
    (cur.events || []).forEach(e => old[e.id] = e);
    (inc.events || []).forEach(e => { const o = old[e.id];
      if (o && o.fired && o.date === e.date && o.start === e.start && o.remind === e.remind) e.fired = true; });
    inc.log = cur.log || [];           // the log is owned by the server
    writeState_(inc); return true;
  } finally { lock.releaseLock(); }
}
function clearLog() {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const st = readState_(); if (st) { st.log = []; writeState_(st); } } finally { lock.releaseLock(); }
}

// ---------- sending ----------
function tg_(chat, text) {
  const t = prop_('TELEGRAM_BOT_TOKEN'); if (!t) return 'no bot token'; if (!chat) return 'no chat ID';
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/sendMessage', { method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chat, text: text }), muteHttpExceptions: true });
  return r.getResponseCode() == 200 ? 'sent' : 'failed: ' + r.getContentText().slice(0, 120);
}
function sms_(to, text) {
  const sid = prop_('TWILIO_SID'), tok = prop_('TWILIO_TOKEN'), from = prop_('TWILIO_FROM');
  if (!sid || !tok || !from) return 'Twilio not configured';
  const r = UrlFetchApp.fetch('https://api.twilio.com/2010-04-01/Accounts/' + sid + '/Messages.json', { method: 'post',
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(sid + ':' + tok) }, payload: { To: to, From: from, Body: text }, muteHttpExceptions: true });
  return r.getResponseCode() < 300 ? 'sent' : 'failed: ' + r.getContentText().slice(0, 120);
}
function deliver_(ev, st) {
  const text = '📅 ' + ev.title + '\n' + ev.date + ' ' + ev.start + (ev.end ? '–' + ev.end : '') + (ev.note ? '\n📝 ' + ev.note : '');
  const find = id => (st.contacts || []).find(x => x.id == id), direct = {}, all = {}, groups = [];
  (ev.rcpt || []).forEach(r => { const p = r.split(':');
    if (p[0] == 'c') { const c = find(p[1]); if (c) { direct[c.id] = c; all[c.id] = c; } }
    else { const g = (st.groups || []).find(x => x.id == p[1]);
      if (g) { groups.push(g); (g.members || []).forEach(m => { const c = find(m); if (c) all[c.id] = c; }); } } });
  const out = [], ch = ev.ch || {};
  const add = (to, c, s) => out.push({ id: Utilities.getUuid().slice(0, 8), t: Date.now(), title: ev.title, to: to, ch: c, text: text, sent: s == 'sent', status: s });
  if (ch.tg) {
    groups.forEach(g => add('👥 ' + g.name, 'tg', tg_(g.chatId, text)));       // one message to the Telegram group
    Object.keys(direct).forEach(k => add(direct[k].name, 'tg', tg_(direct[k].chatId, text)));
  }
  if (ch.sms) Object.keys(all).forEach(k => { if (all[k].phone) add(all[k].name, 'sms', sms_(all[k].phone, text)); });
  return out;
}
function notifyNow(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const st = readState_(); const e = st && (st.events || []).find(x => x.id == id); if (!e) return 'Event not found';
    const l = deliver_(e, st); e.fired = true; st.log = l.concat(st.log || []).slice(0, 200); writeState_(st);
    const ok = l.filter(x => x.sent).length; return ok + ' of ' + l.length + ' messages sent (see Outbox)';
  } finally { lock.releaseLock(); }
}
/** Runs every minute via the trigger below. */
function checkReminders() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(10000)) return;
  try {
    const st = readState_(); if (!st) return; let changed = false; const now = Date.now();
    (st.events || []).forEach(e => { if (e.fired) return;
      const s = Utilities.parseDate(e.date + ' ' + e.start, st.tz || TZ, 'yyyy-MM-dd HH:mm').getTime();
      if (now >= s - (e.remind || 0) * 60000 && now < s + 3600000) {
        st.log = deliver_(e, st).concat(st.log || []).slice(0, 200); e.fired = true; changed = true; } });
    if (changed) writeState_(st);
  } finally { lock.releaseLock(); }
}
/** Run ONCE from the editor to start automatic reminders. */
function installTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() == 'checkReminders').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('checkReminders').timeBased().everyMinutes(1).create();
}

// ---------- export to a new Google Sheet ----------
function exportSheet(r) {
  const s = SpreadsheetApp.create('Calendar export ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'));
  const put = (sh, h, rows) => { const v = [h].concat((rows || []).map(o => h.map(k => String(o[k] == null ? '' : o[k]))));
    sh.getRange(1, 1, v.length, h.length).setNumberFormat('@').setValues(v); sh.setFrozenRows(1); sh.getRange(1, 1, 1, h.length).setFontWeight('bold'); };
  const e = s.getSheets()[0]; e.setName('Events');
  put(e, ['Calendar', 'Title', 'Date', 'Start', 'End', 'Reminder', 'Note', 'Notify', 'Via'], r.ev);
  put(s.insertSheet('Notes'), ['Calendar', 'Date', 'Note'], r.nt);
  return s.getUrl();
}

// ---------- guided setup (called from the Setup tab) ----------
function tgApi_(method, payload) {
  const t = prop_('TELEGRAM_BOT_TOKEN'); if (!t) throw new Error('Save your bot token first (step 1)');
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/' + method, { method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload || {}), muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText()); if (!j.ok) throw new Error(j.description || 'Telegram error'); return j.result;
}
function getSettings() {
  const p = PropertiesService.getScriptProperties();
  return { token: !!p.getProperty('TELEGRAM_BOT_TOKEN'), bot: p.getProperty('BOT_NAME') || '',
    twilio: !!(p.getProperty('TWILIO_SID') && p.getProperty('TWILIO_TOKEN') && p.getProperty('TWILIO_FROM')),
    running: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() == 'checkReminders') };
}
function saveBotToken(token) {
  token = String(token || '').trim();
  if (!/^\d+:[\w-]{20,}$/.test(token)) throw new Error('That does not look like a bot token. It looks like 123456789:AAH…');
  const p = PropertiesService.getScriptProperties(); p.setProperty('TELEGRAM_BOT_TOKEN', token);
  try { const me = tgApi_('getMe'); p.setProperty('BOT_NAME', me.username); return me.username; }
  catch (e) { p.deleteProperty('TELEGRAM_BOT_TOKEN'); throw new Error('Telegram rejected this token. Copy it again from @BotFather.'); }
}
function saveTwilio(o) {
  const p = PropertiesService.getScriptProperties();
  [['TWILIO_SID', o.sid], ['TWILIO_TOKEN', o.token], ['TWILIO_FROM', o.from]].forEach(a => {
    const v = String(a[1] || '').trim(); if (v) p.setProperty(a[0], v); else p.deleteProperty(a[0]); });
  return true;
}
function findChats() {
  const seen = {}, out = [];
  tgApi_('getUpdates', { limit: 100 }).forEach(u => {
    const m = u.message || u.edited_message || u.channel_post || (u.my_chat_member ? { chat: u.my_chat_member.chat } : null);
    if (!m || !m.chat || seen[m.chat.id]) return; seen[m.chat.id] = 1; const c = m.chat;
    out.push({ id: String(c.id), type: c.type, name: c.title || [c.first_name, c.last_name].filter(Boolean).join(' ') || c.username || String(c.id) });
  });
  return out;
}
function sendTest(chat) {
  if (!chat) throw new Error('Enter a chat ID'); const r = tg_(chat, '✅ Test message from your Team Calendar');
  if (r !== 'sent') throw new Error(r); return 'Test message sent';
}
function startReminders() { installTrigger(); return true; }
function stopReminders() { ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() == 'checkReminders').forEach(t => ScriptApp.deleteTrigger(t)); return true; }
