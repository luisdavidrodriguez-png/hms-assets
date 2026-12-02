/**
 * Oficina HMS como app web de Google Apps Script.
 * - Sirve la oficina 3D (la página vive en tu Drive).
 * - Lee en vivo las hojas de los agentes con tu cuenta de Google.
 * - Busca contactos en Gmail, horarios libres y crea reuniones de Meet (solo cuando pulsas "Agendar en Meet").
 * - El chat de los agentes llama a la API de Anthropic. La clave se guarda en
 *   Propiedades del script (ANTHROPIC_API_KEY); nunca va en la página ni en este código.
 */

var API_URL = 'https://api.anthropic.com/v1/messages';
var MODEL = 'claude-opus-5-5';
var TZ = 'America/Costa_Rica';

// Solo estas hojas se pueden leer desde la página.
var HOJAS_PERMITIDAS = [
  '1XfGCRN1upZsfr0ZAN2Lp-w_dHbUpBMMfcPjOKhY7ysU', // Lilliana - Lista maestra de pendientes
  '1UsshQVTwSX_14XJ59JhlfzKI_jAceGGakVTEvMI4j9I', // Ezequiel - Control de diferencias de inventario
  '1wS4PLJvqa1mB88KMMH7nCuV-gvzciZxKNz63mma4ML8', // Jeniffer - Control de no conformidades
  '1OFJdMYm4IqBn4-LFqtU7Du5l9NCjDiqUMVQBUUifrQE', // Alejandro - Revisión de AppSheets
  '1bKR69pBASaKb_uuYsScHAsd6RsV-1w4pnsm3cte5G4w', // Fabiola - Control de dashboards
  '12iGuR50ZkpP_5z6r3SGvvY_mdszMIOgQLZdHIN7dvRo'  // Enrique - Tablero del equipo
];

// La página de la oficina vive en tu Drive: "Oficina HMS - pagina (no borrar).html".
// Así Claude puede mejorarla sin que tengas que volver a pegar código aquí.
var PAGINA_ID = '1yhwWiJHCvcMk4FjZUp5Rox2yZeuT7ij4';

function doGet() {
  var html = DriveApp.getFileById(PAGINA_ID).getBlob().getDataAsString('UTF-8');
  return HtmlService.createHtmlOutput(html)
    .setTitle('Oficina HMS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------------- Google Sheets ---------------- */
function getValues(spreadsheetId, range) {
  if (HOJAS_PERMITIDAS.indexOf(spreadsheetId) < 0) throw new Error('Hoja no permitida');
  return SpreadsheetApp.openById(spreadsheetId).getRange(range).getDisplayValues();
}

/* ---------------- Gmail (solo lectura, para encontrar correos de contactos) ---------------- */
function searchThreads(query, pageSize) {
  var n = Math.max(1, Math.min(50, Number(pageSize) || 25));
  var threads = GmailApp.search(String(query || ''), 0, n);
  return {
    threads: threads.map(function (t) {
      return {
        messages: t.getMessages().slice(0, 5).map(function (m) {
          var all = [m.getFrom()].concat(splitAddr(m.getTo()), splitAddr(m.getCc()));
          return {
            addressDisplayNames: all.map(parseAddr).filter(function (x) { return x.emailAddress; }),
            sender: parseAddr(m.getFrom()).emailAddress,
            toRecipients: splitAddr(m.getTo()).map(function (a) { return parseAddr(a).emailAddress; }),
            ccRecipients: splitAddr(m.getCc()).map(function (a) { return parseAddr(a).emailAddress; })
          };
        })
      };
    })
  };
}
function splitAddr(s) { return String(s || '').split(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/).map(function (x) { return x.trim(); }).filter(String); }
function parseAddr(s) {
  var m = String(s || '').match(/^\s*"?([^"<]*?)"?\s*<([^>]+)>\s*$/);
  if (m) return { displayName: m[1].trim(), emailAddress: m[2].trim().toLowerCase() };
  return { displayName: '', emailAddress: String(s || '').trim().toLowerCase() };
}

/* ---------------- Google Calendar ---------------- */
// Espacios libres en común (usa el servicio avanzado "Calendar").
function suggestTime(json) {
  var p = JSON.parse(json);
  var emails = (p.attendeeEmails || []).slice(0, 20);
  var dur = Math.max(15, Math.min(480, Number(p.durationMinutes) || 60));
  var pref = p.preferences || {};
  var h1 = toMin(pref.startHour || '07:00'), h2 = toMin(pref.endHour || '17:00');
  var start = new Date(p.startTime.slice(0, 10) + 'T00:00:00-06:00');
  var end = new Date(p.endTime.slice(0, 10) + 'T23:59:00-06:00');
  var fb = Calendar.Freebusy.query({
    timeMin: start.toISOString(), timeMax: end.toISOString(), timeZone: TZ,
    items: emails.map(function (e) { return { id: e }; })
  });
  var busy = [];
  Object.keys(fb.calendars || {}).forEach(function (k) {
    (fb.calendars[k].busy || []).forEach(function (b) { busy.push([new Date(b.start).getTime(), new Date(b.end).getTime()]); });
  });
  var slots = [], max = Math.max(1, Math.min(20, Number(pref.pageSize) || 10));
  for (var d = new Date(start); d <= end && slots.length < max; d = new Date(d.getTime() + 86400000)) {
    var ymd = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    var dow = Number(Utilities.formatDate(d, TZ, 'u')); // 1=lunes ... 7=domingo
    if (pref.excludeWeekends !== false && dow >= 6) continue;
    for (var m = h1; m + dur <= h2 && slots.length < max; m += 30) {
      var s = new Date(ymd + 'T' + pad(Math.floor(m / 60)) + ':' + pad(m % 60) + ':00-06:00').getTime();
      var e = s + dur * 60000;
      if (s < Date.now()) continue;
      var libre = busy.every(function (b) { return e <= b[0] || s >= b[1]; });
      if (libre) slots.push({ startTime: iso(s), endTime: iso(e), durationMinutes: dur });
    }
  }
  return { timeSlots: slots };
}
// Crea la reunión con Meet y envía invitaciones. Solo se llama cuando pulsas "Agendar en Meet".
function createEvent(json) {
  var p = JSON.parse(json);
  var ev = Calendar.Events.insert({
    summary: String(p.summary || 'Reunión').slice(0, 150),
    description: String(p.description || '').slice(0, 2000),
    start: { dateTime: p.startTime, timeZone: TZ },
    end: { dateTime: p.endTime, timeZone: TZ },
    attendees: (p.attendees || []).map(function (a) { return { email: a.email }; }),
    conferenceData: { createRequest: { requestId: Utilities.getUuid(), conferenceSolutionKey: { type: 'hangoutsMeet' } } }
  }, 'primary', { conferenceDataVersion: 1, sendUpdates: 'all' });
  return { htmlLink: ev.htmlLink, hangoutLink: ev.hangoutLink, conferenceData: ev.conferenceData };
}
function toMin(h) { var m = String(h).match(/^(\d{1,2}):(\d{2})/); return m ? Number(m[1]) * 60 + Number(m[2]) : 0; }
function pad(n) { return (n < 10 ? '0' : '') + n; }
function iso(ms) { return Utilities.formatDate(new Date(ms), TZ, "yyyy-MM-dd'T'HH:mm:ss") + '-06:00'; }

/* ---------------- Chat: API de Anthropic ---------------- */
function claudeMessages(json) {
  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) return { error: 'Falta la clave ANTHROPIC_API_KEY en Propiedades del script.', code: 'no_key' };
  var p = JSON.parse(json);
  var body = {
    model: MODEL,
    max_tokens: 16000,
    output_config: { effort: 'low' },
    fallbacks: 'default',
    messages: p.messages
  };
  if (p.system) body.system = p.system;
  if (p.tools && p.tools.length) body.tools = p.tools;
  var res = UrlFetchApp.fetch(API_URL, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': key,
      'anthropic-version': '2026-10-21',
      'anthropic-beta': 'server-side-fallback-2026-07-01'
    },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  var status = res.getResponseCode();
  var data;
  try { data = JSON.parse(res.getContentText()); } catch (e) { data = {}; }
  if (status === 200) return { content: data.content || [], stop_reason: data.stop_reason };
  var msg = (data.error && data.error.message) || ('Error ' + status);
  var code = status === 429 ? 'rate_limited' : status === 401 ? 'bad_key' : status === 400 ? 'bad_request' : 'upstream_error';
  return { error: msg, code: code };
}

// Prueba rápida desde el editor: Ejecutar > probarClave
function probarClave() {
  var r = claudeMessages(JSON.stringify({ messages: [{ role: 'user', content: 'Responde solo: listo' }] }));
  Logger.log(r.error ? 'ERROR: ' + r.error : 'OK: ' + JSON.stringify(r.content));
}
