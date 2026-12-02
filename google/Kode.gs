/**
 * Husk Mig – server i din egen Google-konto (Google Apps Script).
 * Ingen AI. Data ligger i et Google Sheet, som kun du har adgang til.
 *
 *  - Webapp til iPhone og pc  (doGet)
 *  - API til pc-appen og iPhone-genveje  (doPost)
 *  - Henter mails sendt til  dit-navn+husk@gmail.com  (tjekMails, hvert 5. minut)
 *  - Lægger påmindelser i kalenderen "Husk Mig", så telefonen giver en notifikation
 *
 * Første gang: vælg funktionen  opsaet  i menuen øverst og tryk  Kør.  Se OPSÆTNING.md.
 * Version 2.0 – 2026-11-29
 */

// ------------------------------------------------------------------
//  Indstillinger – ret gerne her
// ------------------------------------------------------------------
var INDST = {
  morgen: '08:00',              // "i morgen", "fredag", "15/12" uden klokkeslæt
  formiddag: '10:00',
  eftermiddag: '13:00',
  aften: '19:00',
  kalenderPaamindelser: true,   // læg påmindelser i kalenderen "Husk Mig" (notifikation på telefonen)
  kalenderNavn: 'Husk Mig',
  kalenderFarve: '#0aa5c0',
  arkiverMails: true,           // flyt importerede +husk-mails ud af indbakken
  mailEndelse: '+husk',         // mails til  navn+husk@gmail.com  bliver til påmindelser
  navn: 'Halil',                // til hilsenen i webappen
  beholdUdfoerteDage: 90,
  beholdSlettedeDage: 30
};

var FELTER = ['id', 'type', 'titel', 'note', 'fra', 'tidspunkt', 'vigtig', 'entryId', 'storeId', 'aftaleStart', 'link',
              'kilde', 'oprettet', 'udfoert', 'udfoertTid', 'slettet', 'opdateret', 'aendret', 'kalEventId'];
var BOOL_FELTER = { vigtig: 1, udfoert: 1, slettet: 1 };
var PROPS = PropertiesService.getScriptProperties();
var TZ = Session.getScriptTimeZone() || 'Europe/Copenhagen';

// ------------------------------------------------------------------
//  Opsætning (køres én gang)
// ------------------------------------------------------------------
function opsaet() {
  var ss = hentArk_(true);
  if (!PROPS.getProperty('NOEGLE')) PROPS.setProperty('NOEGLE', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').substring(0, 8));
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'tjekMails') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tjekMails').timeBased().everyMinutes(5).create();
  if (INDST.kalenderPaamindelser) huskKalender_();
  GmailApp.getUserLabelByName('HuskMig') || GmailApp.createLabel('HuskMig');
  Logger.log('✅ Opsætning færdig.');
  Logger.log('Data-ark: ' + ss.getUrl());
  Logger.log('Send mails til: ' + plusAdresse_());
  Logger.log('Næste trin: Udrul > Ny udrulning > Webapp (se OPSÆTNING.md), og kør derefter  visMitLink.');
}

/** Viser dit personlige link og din nøgle (kør efter udrulning) */
function visMitLink() {
  var url = ScriptApp.getService().getUrl();
  var k = PROPS.getProperty('NOEGLE');
  Logger.log('Webadresse (til pc-appen):   ' + url);
  Logger.log('Nøgle (til pc-appen og iPhone-genveje):   ' + k);
  Logger.log('Dit personlige link (gem som bogmærke / på hjemmeskærmen):');
  Logger.log(url + '?k=' + k);
  Logger.log('Mails til påmindelser:   ' + plusAdresse_());
}

/** Laver en ny nøgle (hvis linket er kommet ud). Husk at rette pc-app og genveje bagefter. */
function nyNoegle() {
  PROPS.deleteProperty('NOEGLE');
  PROPS.setProperty('NOEGLE', Utilities.getUuid().replace(/-/g, ''));
  visMitLink();
}

// ------------------------------------------------------------------
//  Webappen og API
// ------------------------------------------------------------------
function doGet(e) {
  var k = (e && e.parameter && e.parameter.k) || '';
  if (!noegleOk_(k)) {
    return HtmlService.createHtmlOutput('<div style="font-family:sans-serif;background:#0b0f17;color:#e6edf3;padding:40px;min-height:100vh">' +
      '<h2>🔒 Husk Mig</h2><p>Linket mangler din nøgle. Brug dit personlige link (kør <b>visMitLink</b> i Apps Script).</p></div>')
      .setTitle('Husk Mig').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  // simpel GET til iPhone-genveje:  ...?k=NØGLE&ny=Ring til Jens i morgen kl 10
  if (e.parameter.ny) return json_(nyFraTekst_(e.parameter.ny, e.parameter.kilde || 'genvej', '', ''));

  var t = HtmlService.createTemplateFromFile('Index');
  t.noegle = k;
  t.plus = plusAdresse_();
  return t.evaluate()
    .setTitle('Husk Mig')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function doPost(e) {
  var b = {};
  try { b = JSON.parse(e.postData.contents || '{}'); } catch (x) { return json_({ ok: false, fejl: 'Ugyldig forespørgsel' }); }
  if (!noegleOk_(b.k)) return json_({ ok: false, fejl: 'Forkert nøgle' });
  try {
    switch (b.handling) {
      case 'synk':    return json_(synk_(b.opgaver || [], b.siden || ''));
      case 'outlook': return json_(gemOutlook_(b.aftaler || [], b.flagede || []));
      case 'ny':      return json_(nyFraTekst_(b.tekst || '', b.kilde || 'genvej', b.note || '', b.link || ''));
      // webappen på GitHub Pages
      case 'hent':    var h = ui_hent(b.k); h.ok = true; h.indst = indstTilWeb(); return json_(h);
      case 'gem':     return json_({ ok: true, opgave: ui_gem(b.k, b.opgave || {}) });
      default:        return json_({ ok: false, fejl: 'Ukendt handling' });
    }
  } catch (x) {
    console.error(x);
    return json_({ ok: false, fejl: String(x) });
  }
}

// Funktioner som webappen kalder (google.script.run). Alle kræver nøglen.
function ui_hent(k) {
  tjekNoegle_(k);
  var graense = tolkTilTekst(new Date(Date.now() - 30 * 864e5));
  var alle = laesAlle_().filter(function (o) { return !o.slettet && (!o.udfoert || o.udfoertTid >= graense); });
  alle.forEach(function (o) { delete o._raekke; delete o.kalEventId; });
  return { opgaver: alle, outlook: laesOutlook_(), nu: tolkTilTekst(new Date()), plus: plusAdresse_() };
}
function ui_gem(k, o) {
  tjekNoegle_(k);
  o.opdateret = new Date().toISOString();
  if (!o.id) { o.id = Utilities.getUuid(); o.oprettet = tolkTilTekst(new Date()); o.kilde = o.kilde || 'web'; }
  var res = gemListe_([o]);
  return res[0];
}
function ui_ny(k, tekst, note) {
  tjekNoegle_(k);
  return nyFraTekst_(tekst, 'web', note || '', '').opgave;
}
function tolkKildeTilWeb() { return tolkKilde(); }   // bruges i Index.html
function indstTilWeb() { return { morgen: INDST.morgen, formiddag: INDST.formiddag, eftermiddag: INDST.eftermiddag, aften: INDST.aften, navn: INDST.navn }; }

// ------------------------------------------------------------------
//  Synkronisering (pc-appen)
// ------------------------------------------------------------------
function synk_(indkomne, siden) {
  if (indkomne.length) gemListe_(indkomne);
  var nu = new Date().toISOString();
  // >= så intet går tabt, hvis to ændringer lander i samme millisekund (en dublet er harmløs)
  var aendrede = laesAlle_().filter(function (o) { return !siden || o.aendret >= siden; });
  aendrede.forEach(function (o) { delete o._raekke; delete o.kalEventId; });
  return { ok: true, nu: nu, opgaver: aendrede };
}

/** Gemmer en liste. Den nyeste ændring vinder (feltet "opdateret"). */
function gemListe_(liste) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = hentArk_().getSheetByName('Opgaver');
    var alle = laesAlle_();
    var efterId = {};
    alle.forEach(function (o) { efterId[o.id] = o; });
    var nuIso = new Date().toISOString();
    var resultat = [], nye = [], aendrede = [];
    liste.forEach(function (ind) {
      ind = norm_(ind);
      if (!ind.id) ind.id = Utilities.getUuid();
      var eks = efterId[ind.id];
      if (eks && eks.opdateret > ind.opdateret) {        // serveren har en nyere udgave
        eks.aendret = nuIso; aendrede.push(eks); resultat.push(eks); return;
      }
      ind.aendret = nuIso;
      if (eks) {
        var foerTid = eks.tidspunkt, foerAktiv = !eks.udfoert && !eks.slettet;
        ind.kalEventId = eks.kalEventId; ind._raekke = eks._raekke;
        ind.kilde = ind.kilde || eks.kilde; ind.oprettet = ind.oprettet || eks.oprettet;
        if (foerTid !== ind.tidspunkt || foerAktiv !== (!ind.udfoert && !ind.slettet) || eks.titel !== ind.titel) synkKalender_(ind);
        aendrede.push(ind);
      } else {
        synkKalender_(ind);
        nye.push(ind);
        efterId[ind.id] = ind;
      }
      resultat.push(ind);
    });
    aendrede.forEach(function (o) { sh.getRange(o._raekke, 1, 1, FELTER.length).setValues([tilRaekke_(o)]); });
    if (nye.length) {
      var forste = sh.getLastRow() + 1;
      if (sh.getMaxRows() < forste + nye.length) sh.insertRowsAfter(sh.getMaxRows(), nye.length + 200);
      var omr = sh.getRange(forste, 1, nye.length, FELTER.length);
      omr.setNumberFormat('@');
      omr.setValues(nye.map(tilRaekke_));
    }
    return resultat.map(function (o) { var c = {}; FELTER.forEach(function (f) { c[f] = o[f]; }); delete c.kalEventId; return c; });
  } finally {
    lock.releaseLock();
  }
}

function gemOutlook_(aftaler, flagede) {
  // Artelia-kalender og flagede mails gemmes ikke længere i Google (kun på pc'en). Ældre data ryddes.
  aftaler = []; flagede = [];
  var sh = hentArk_().getSheetByName('Outlook');
  sh.getRange(1, 1, 1, 3).setValues([[JSON.stringify(aftaler).substring(0, 49000), JSON.stringify(flagede).substring(0, 49000), new Date().toISOString()]]);
  return { ok: true };
}
function laesOutlook_() {
  var v = hentArk_().getSheetByName('Outlook').getRange(1, 1, 1, 3).getDisplayValues()[0];
  var res = { aftaler: [], flagede: [], tid: v[2] || '' };
  try { res.aftaler = JSON.parse(v[0] || '[]'); } catch (x) {}
  try { res.flagede = JSON.parse(v[1] || '[]'); } catch (x) {}
  return res;
}

// ------------------------------------------------------------------
//  Ny påmindelse fra tekst (Siri, del-menu, mail, webapp)
// ------------------------------------------------------------------
function nyFraTekst_(tekst, kilde, note, link, fra, type) {
  tekst = String(tekst || '').trim();
  if (!tekst) return { ok: false, fejl: 'Tom tekst' };
  // lange delte tekster: første linje er titlen, resten bliver noten
  var linjer = tekst.split(/\r?\n/);
  var foerste = linjer[0];
  if (foerste.length > 140) { note = (tekst + '\n' + (note || '')).trim(); foerste = foerste.substring(0, 80) + '…'; }
  else if (linjer.length > 1) note = (linjer.slice(1).join('\n') + '\n' + (note || '')).trim();
  var t = tolkTekst(foerste, new Date(), INDST);
  var o = {
    id: Utilities.getUuid(), type: type || 'note', titel: t.titel, note: note || '', fra: fra || '', tidspunkt: t.tid,
    vigtig: t.vigtig, link: link || '', kilde: kilde, oprettet: tolkTilTekst(new Date()), opdateret: new Date().toISOString()
  };
  var gemt = gemListe_([o])[0];
  return { ok: true, opgave: gemt, besked: 'Husket: ' + gemt.titel + ' · ' + tolkVisTid(gemt.tidspunkt) };
}

// ------------------------------------------------------------------
//  Mails til  navn+husk@gmail.com   (kører hvert 5. minut)
// ------------------------------------------------------------------
function tjekMails() {
  var label = GmailApp.getUserLabelByName('HuskMig') || GmailApp.createLabel('HuskMig');
  var traade = GmailApp.search('to:' + plusAdresse_() + ' -label:HuskMig newer_than:14d', 0, 20);
  traade.forEach(function (tr) {
    try {
      var msg = tr.getMessages()[0];
      var emne = String(msg.getSubject() || '').replace(/^\s*((fwd?|vs|videresendt|fw|re|sv)\s*:\s*)+/i, '').trim();
      var krop = String(msg.getPlainBody() || '');
      var fra = '';
      var mf = /(?:^|\n)[>\s*]*(?:Fra|From)\s*:\s*\*?([^\n<]+)/i.exec(krop);
      if (mf) fra = mf[1].replace(/[*"]/g, '').trim();
      var tidTekst = emne || krop.split(/\r?\n/)[0] || '(mail)';
      var note = krop.replace(/\r/g, '').replace(/\n{3,}/g, '\n\n').trim().substring(0, 600);
      nyFraTekst_(tidTekst, 'mail', note, tr.getPermalink(), fra, 'mail');
      tr.addLabel(label);
      if (INDST.arkiverMails) tr.moveToArchive();
    } catch (x) { console.error('Mail-import: ' + x); }
  });
  rydOp_();
}

function rydOp_() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var sh = hentArk_().getSheetByName('Opgaver');
    var alle = laesAlle_();
    var gU = tolkTilTekst(new Date(Date.now() - INDST.beholdUdfoerteDage * 864e5));
    var gS = new Date(Date.now() - INDST.beholdSlettedeDage * 864e5).toISOString();
    var behold = alle.filter(function (o) {
      if (o.slettet && o.opdateret < gS) return false;
      if (o.udfoert && o.udfoertTid && o.udfoertTid < gU) return false;
      return true;
    });
    if (behold.length === alle.length) return;
    var sidste = sh.getLastRow();
    if (sidste > 1) sh.getRange(2, 1, sidste - 1, FELTER.length).clearContent();
    if (behold.length) sh.getRange(2, 1, behold.length, FELTER.length).setValues(behold.map(tilRaekke_));
  } finally { lock.releaseLock(); }
}

// ------------------------------------------------------------------
//  Kalenderen "Husk Mig" – giver notifikation på telefonen
// ------------------------------------------------------------------
function huskKalender_() {
  var id = PROPS.getProperty('KAL_ID');
  var cal = id ? CalendarApp.getCalendarById(id) : null;
  if (!cal) {
    var fundne = CalendarApp.getCalendarsByName(INDST.kalenderNavn);
    cal = fundne.length ? fundne[0] : CalendarApp.createCalendar(INDST.kalenderNavn, { color: INDST.kalenderFarve || undefined });
    PROPS.setProperty('KAL_ID', cal.getId());
  }
  return cal;
}

var TYPE_IKON = { mail: '✉️', aftale: '📅', note: '📝', opgave: '✅' };

function synkKalender_(o) {
  if (!INDST.kalenderPaamindelser) return;
  try {
    var cal = huskKalender_();
    var start = tolkFraTekst(o.tidspunkt);
    var aktiv = !o.slettet && !o.udfoert && start && start.getTime() > Date.now() - 3600000;
    var ev = null;
    if (o.kalEventId) { try { ev = cal.getEventById(o.kalEventId); } catch (x) { ev = null; } }
    if (!aktiv) {
      if (ev) { try { ev.deleteEvent(); } catch (x) {} }
      o.kalEventId = '';
      return;
    }
    var slut = new Date(start.getTime() + 15 * 60000);
    var titel = (o.vigtig ? '❗ ' : '') + (TYPE_IKON[o.type] || '🔔') + ' ' + o.titel;
    var besk = [o.fra ? 'Fra: ' + o.fra : '', o.note, o.link].filter(function (x) { return x; }).join('\n\n');
    if (ev) {
      ev.setTitle(titel); ev.setTime(start, slut); ev.setDescription(besk);
    } else {
      ev = cal.createEvent(titel, start, slut, { description: besk });
      ev.removeAllReminders();
      ev.addPopupReminder(0);
      o.kalEventId = ev.getId();
    }
  } catch (x) { console.error('Kalender: ' + x); }
}

// ------------------------------------------------------------------
//  Data-arket
// ------------------------------------------------------------------
function hentArk_(opret) {
  var id = PROPS.getProperty('ARK_ID');
  var ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (x) { ss = null; } }
  if (!ss) {
    if (!opret) throw new Error('Kør  opsaet  først.');
    ss = SpreadsheetApp.create('Husk Mig data');
    PROPS.setProperty('ARK_ID', ss.getId());
  }
  var sh = ss.getSheetByName('Opgaver');
  if (!sh) {
    sh = ss.getSheets()[0]; sh.setName('Opgaver');
    sh.getRange(1, 1, 1, FELTER.length).setValues([FELTER]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), FELTER.length).setNumberFormat('@');   // alt som tekst
  }
  if (!ss.getSheetByName('Outlook')) ss.insertSheet('Outlook').getRange('A1:C1').setNumberFormat('@');
  return ss;
}

function laesAlle_() {
  var sh = hentArk_().getSheetByName('Opgaver');
  var n = sh.getLastRow();
  if (n < 2) return [];
  var v = sh.getRange(2, 1, n - 1, FELTER.length).getDisplayValues();
  var res = [];
  v.forEach(function (r, i) {
    if (!r[0]) return;
    var o = {};
    FELTER.forEach(function (f, j) { o[f] = r[j]; });
    o = norm_(o);
    o._raekke = i + 2;
    res.push(o);
  });
  return res;
}

function norm_(o) {
  var n = {};
  FELTER.forEach(function (f) {
    var v = o[f];
    if (BOOL_FELTER[f]) n[f] = (v === true || v === 'ja' || v === 'TRUE' || v === 'true');
    else n[f] = (v === undefined || v === null) ? '' : String(v);
  });
  if (!n.type) n.type = 'note';
  if (o._raekke) n._raekke = o._raekke;
  return n;
}

function tilRaekke_(o) {
  return FELTER.map(function (f) { return BOOL_FELTER[f] ? (o[f] ? 'ja' : '') : (o[f] === undefined || o[f] === null ? '' : String(o[f])); });
}

// ------------------------------------------------------------------
//  Små hjælpere
// ------------------------------------------------------------------
function plusAdresse_() {
  var mail = Session.getEffectiveUser().getEmail() || '';
  var i = mail.indexOf('@');
  return i > 0 ? mail.substring(0, i) + INDST.mailEndelse + mail.substring(i) : '';
}
function noegleOk_(k) { var n = PROPS.getProperty('NOEGLE'); return !!n && k === n; }
function tjekNoegle_(k) { if (!noegleOk_(k)) throw new Error('Forkert nøgle'); }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
