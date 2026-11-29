/**
 * Husk Mig – tolkning af almindelig dansk tekst til et tidspunkt.
 * Ingen AI: kun faste regler. Bruges både på serveren (mails, Siri) og i webappen
 * (forhåndsvisning mens du skriver). Alt i denne fil skal være almindelig JavaScript.
 *
 *   "Ring til Jens i morgen kl 10"      -> "Ring til Jens"      i morgen 10:00
 *   "Husk at sende tilbud om 2 timer"   -> "Sende tilbud"       om 2 timer
 *   "Møde med Ole fredag eftermiddag"   -> "Møde med Ole"       fredag 13:00
 *   "Betal regning 15/12 !"             -> "Betal regning"      15. dec 08:00, vigtig
 */

var TOLK_STANDARD = { morgen: '08:00', formiddag: '10:00', eftermiddag: '13:00', aften: '19:00' };

function tolkPad(n) { return (n < 10 ? '0' : '') + n; }

/** Date -> 'yyyy-MM-ddTHH:mm:ss' i lokal tid */
function tolkTilTekst(d) {
  return d.getFullYear() + '-' + tolkPad(d.getMonth() + 1) + '-' + tolkPad(d.getDate()) + 'T' +
         tolkPad(d.getHours()) + ':' + tolkPad(d.getMinutes()) + ':' + tolkPad(d.getSeconds());
}

/** 'yyyy-MM-ddTHH:mm(:ss)' -> Date i lokal tid */
function tolkFraTekst(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?/.exec(String(s || ''));
  if (!m) return null;
  return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0));
}

function tolkKlok(hhmm, dag) {
  var p = String(hhmm).split(':');
  return new Date(dag.getFullYear(), dag.getMonth(), dag.getDate(), +p[0], +(p[1] || 0), 0);
}

function tolkRundOp(d, min) {
  var t = new Date(d.getTime()); t.setSeconds(0, 0);
  var r = t.getMinutes() % min;
  if (r) t.setMinutes(t.getMinutes() + (min - r));
  return t;
}

function tolkNaesteArbejdsdag(d) {
  var n = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1);
  while (n.getDay() === 0 || n.getDay() === 6) n.setDate(n.getDate() + 1);
  return n;
}

/** Standard når teksten ikke siger noget om tid: om 1 time i dagtimerne, ellers næste morgen */
function tolkStandardTid(nu, indst) {
  var t = tolkRundOp(new Date(nu.getTime() + 3600000), 5);
  if (t.getHours() >= 7 && t.getHours() <= 21 && t.getDate() === nu.getDate()) return t;
  var dag = nu.getHours() < 5 ? nu : new Date(nu.getFullYear(), nu.getMonth(), nu.getDate() + 1);
  return tolkKlok(indst.morgen, dag);
}

var TOLK_TAL = { en: 1, et: 1, to: 2, tre: 3, fire: 4, fem: 5, seks: 6, syv: 7, otte: 8, ni: 9, ti: 10,
  tyve: 20, halvanden: 1.5, 'et par': 2, 'en halv': 0.5 };
var TOLK_UGEDAG = { 'søndag': 0, 'mandag': 1, 'tirsdag': 2, 'onsdag': 3, 'torsdag': 4, 'fredag': 5, 'lørdag': 6 };
var TOLK_MAANED = { jan: 0, januar: 0, feb: 1, februar: 1, mar: 2, marts: 2, apr: 3, april: 3, maj: 4, jun: 5, juni: 5,
  jul: 6, juli: 6, aug: 7, august: 7, sep: 8, sept: 8, september: 8, okt: 9, oktober: 9, nov: 10, november: 10, dec: 11, december: 11 };
var TOLK_SLUT = '(?=[\\s.,!?;:]|$)';

/**
 * tolkTekst("Ring til Jens i morgen kl 10") ->
 *   { titel, tid: 'yyyy-MM-ddTHH:mm:ss', vigtig, fundet, beskrivelse }
 */
function tolkTekst(tekst, nu, indst) {
  indst = indst || TOLK_STANDARD;
  nu = nu ? new Date(nu.getTime()) : new Date();
  var org = String(tekst || '').replace(/\s+/g, ' ').trim();
  var s = ' ' + org + ' ';
  var l = s.toLowerCase();

  // finder et mønster, og "visker det ud" af titlen (samme længde, så positionerne passer)
  function tag(re) {
    var m = re.exec(l);
    if (m) {
      var fra = m.index, til = m.index + m[0].length, blank = new Array(til - fra + 1).join(' ');
      l = l.substring(0, fra) + blank + l.substring(til);
      s = s.substring(0, fra) + blank + s.substring(til);
    }
    return m;
  }

  var vigtig = false, klok = null, dato = null, relMs = 0, relDage = 0, delDag = null;

  if (tag(new RegExp('\\s(vigtigt?:?|!{1,3})' + TOLK_SLUT))) vigtig = true;
  if (/!\s*$/.test(org)) { vigtig = true; s = s.replace(/!+\s*$/, ' '); l = l.replace(/!+\s*$/, ' '); }
  tag(/^\s*husk(?: mig)?(?: lige)?(?: at)?\s/);

  // klokkeslæt: "kl 10", "kl. 9.15", "klokken 14:30", "14:30"
  var m = tag(new RegExp('\\s(?:kl\\.?|klokken)\\s*(\\d{1,2})(?:[:.](\\d{2}))?' + TOLK_SLUT));
  if (!m) m = tag(new RegExp('\\s(\\d{1,2}):(\\d{2})' + TOLK_SLUT));
  if (m && +m[1] < 24 && +(m[2] || 0) < 60) klok = tolkPad(+m[1]) + ':' + (m[2] || '00');

  // relativ tid: "om 20 min", "om 2 timer", "om en halv time", "om et kvarter", "om 3 dage", "om en uge"
  m = tag(new RegExp('\\s(?:om|efter)\\s+(\\d+(?:[.,]\\d+)?|en halv|et par|halvanden|en|et|to|tre|fire|fem|seks|syv|otte|ni|ti|tyve)\\s*' +
    '(min(?:ut(?:ter)?)?|kvarter|t|time[r]?|dag(?:e)?|uge[r]?)' + TOLK_SLUT));
  if (m) {
    var tal = TOLK_TAL[m[1]] !== undefined ? TOLK_TAL[m[1]] : parseFloat(m[1].replace(',', '.'));
    var enh = m[2];
    if (/^min/.test(enh)) relMs = tal * 60000;
    else if (enh === 'kvarter') relMs = tal * 15 * 60000;
    else if (enh === 't' || /^time/.test(enh)) relMs = tal * 3600000;
    else if (/^dag/.test(enh)) relDage = Math.round(tal);
    else relDage = Math.round(tal * 7);
  }

  // dagsord
  var i0 = new Date(nu.getFullYear(), nu.getMonth(), nu.getDate());
  if (tag(new RegExp('\\si overmorgen' + TOLK_SLUT))) dato = new Date(i0.getTime() + 2 * 864e5);
  else if (tag(new RegExp('\\si ?morgen tidlig' + TOLK_SLUT))) { dato = new Date(i0.getTime() + 864e5); delDag = 'morgen'; }
  else if (tag(new RegExp('\\si ?morgen' + TOLK_SLUT))) dato = new Date(i0.getTime() + 864e5);
  else if (tag(new RegExp('\\si dag' + TOLK_SLUT))) dato = i0;
  if ((m = tag(new RegExp('\\s(?:i )?(aften|eftermiddag|formiddag)(?:en)?' + TOLK_SLUT)))) { delDag = m[1]; if (!dato) dato = i0; }

  // ugedag: "fredag", "på mandag", "næste tirsdag", "torsdag aften"
  m = tag(new RegExp('\\s(?:på |næste |på næste )?(mandag|tirsdag|onsdag|torsdag|fredag|lørdag|søndag)(?:\\s+(morgen|formiddag|eftermiddag|aften))?' + TOLK_SLUT));
  if (m) {
    var diff = (TOLK_UGEDAG[m[1]] - nu.getDay() + 7) % 7;
    if (m[2]) delDag = m[2];
    dato = new Date(i0.getTime() + diff * 864e5);
    if (diff === 0) {
      var kl = klok || (delDag ? indst[delDag] : null);
      if (!kl || tolkKlok(kl, dato) <= nu) dato = new Date(i0.getTime() + 7 * 864e5);
    }
  }

  // dato: "15/12", "15.12.2026", "d. 3/1", "den 15. december"
  m = tag(new RegExp('\\s(?:d\\.?\\s*|den\\s+)?(\\d{1,2})[/.-](\\d{1,2})(?:[/.-](\\d{2,4}))?' + TOLK_SLUT));
  if (m && +m[2] >= 1 && +m[2] <= 12 && +m[1] >= 1 && +m[1] <= 31) {
    var aar = m[3] ? (+m[3] < 100 ? 2000 + +m[3] : +m[3]) : nu.getFullYear();
    dato = new Date(aar, +m[2] - 1, +m[1]);
    if (!m[3] && dato < i0) dato = new Date(aar + 1, +m[2] - 1, +m[1]);
  } else {
    m = tag(new RegExp('\\s(?:d\\.?\\s*|den\\s+)?(\\d{1,2})\\.?\\s*(januar|februar|marts|april|maj|juni|juli|august|september|oktober|november|december|jan|feb|mar|apr|jun|jul|aug|sept|sep|okt|nov|dec)\\.?' + TOLK_SLUT));
    if (m) {
      dato = new Date(nu.getFullYear(), TOLK_MAANED[m[2]], +m[1]);
      if (dato < i0) dato = new Date(nu.getFullYear() + 1, TOLK_MAANED[m[2]], +m[1]);
    }
  }

  // sæt det sammen
  var tid = null, fundet = true;
  if (relMs) tid = tolkRundOp(new Date(nu.getTime() + relMs), 5);
  else if (relDage) tid = tolkKlok(klok || indst[delDag || 'morgen'], new Date(i0.getTime() + relDage * 864e5));
  else if (dato) tid = tolkKlok(klok || indst[delDag || 'morgen'], dato);
  else if (klok) { tid = tolkKlok(klok, i0); if (tid <= nu) tid = tolkKlok(klok, new Date(i0.getTime() + 864e5)); }
  else { tid = tolkStandardTid(nu, indst); fundet = false; }

  // titel: det der er tilbage, uden løse småord i enderne
  var titel = s.replace(/\s+/g, ' ').trim()
    .replace(/^[\s,.:;-]+|[\s,.:;-]+$/g, '')
    .replace(/\s+(på|den|d\.|kl\.?|om|til|i|og)$/i, '')
    .trim();
  if (!titel) titel = org || '(uden titel)';
  titel = titel.charAt(0).toUpperCase() + titel.substring(1);

  return { titel: titel, tid: tolkTilTekst(tid), vigtig: vigtig, fundet: fundet, beskrivelse: tolkVisTid(tid, nu) };
}

var TOLK_DAGNAVN = ['søn.', 'man.', 'tirs.', 'ons.', 'tors.', 'fre.', 'lør.'];
var TOLK_MDNAVN = ['jan.', 'feb.', 'mar.', 'apr.', 'maj', 'jun.', 'jul.', 'aug.', 'sep.', 'okt.', 'nov.', 'dec.'];

/** "i dag kl. 14:00", "i morgen kl. 08:00", "fre. 4. dec. kl. 08:00" */
function tolkVisTid(d, nu) {
  if (typeof d === 'string') d = tolkFraTekst(d);
  if (!d) return '';
  nu = nu || new Date();
  var i0 = new Date(nu.getFullYear(), nu.getMonth(), nu.getDate());
  var dage = Math.round((new Date(d.getFullYear(), d.getMonth(), d.getDate()) - i0) / 864e5);
  var kl = 'kl. ' + tolkPad(d.getHours()) + ':' + tolkPad(d.getMinutes());
  if (dage === 0) return 'i dag ' + kl;
  if (dage === 1) return 'i morgen ' + kl;
  if (dage === -1) return 'i går ' + kl;
  var txt = TOLK_DAGNAVN[d.getDay()] + ' ' + d.getDate() + '. ' + TOLK_MDNAVN[d.getMonth()];
  if (d.getFullYear() !== nu.getFullYear()) txt += ' ' + d.getFullYear();
  return txt + ' ' + kl;
}

/** Bruges af webappen: hele denne fil som tekst, så browseren kan tolke mens du skriver */
function tolkKilde() {
  var navne = ['tolkPad', 'tolkTilTekst', 'tolkFraTekst', 'tolkKlok', 'tolkRundOp', 'tolkNaesteArbejdsdag',
               'tolkStandardTid', 'tolkTekst', 'tolkVisTid'];
  var g = this;
  var kode = 'var TOLK_STANDARD=' + JSON.stringify(TOLK_STANDARD) + ';var TOLK_TAL=' + JSON.stringify(TOLK_TAL) +
    ';var TOLK_UGEDAG=' + JSON.stringify(TOLK_UGEDAG) + ';var TOLK_MAANED=' + JSON.stringify(TOLK_MAANED) +
    ';var TOLK_SLUT=' + JSON.stringify(TOLK_SLUT) + ';var TOLK_DAGNAVN=' + JSON.stringify(TOLK_DAGNAVN) +
    ';var TOLK_MDNAVN=' + JSON.stringify(TOLK_MDNAVN) + ';\n';
  navne.forEach(function (n) { kode += g[n].toString() + '\n'; });
  return kode;
}

if (typeof module !== 'undefined') {   // kun til test på pc (node) – ignoreres af Google
  module.exports = { tolkTekst: tolkTekst, tolkVisTid: tolkVisTid, tolkKilde: tolkKilde, tolkFraTekst: tolkFraTekst, tolkTilTekst: tolkTilTekst };
}
