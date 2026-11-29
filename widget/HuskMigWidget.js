// Husk Mig – widget til iPhonens hjemmeskærm (kører i appen Scriptable). Ingen AI.
// Viser forfaldne, dagens og kommende påmindelser + næste aftaler fra Outlook.
// Tryk på widget'en åbner Husk Mig. Opdateres af iOS ca. hvert 15. minut.

const API = 'https://script.google.com/macros/s/AKfycbyrKkLQxnPuqjPfEeU8bn0g3wV6GruvFBo-GYEFbSepbm_3-l3ODTYjbroGHWRmXW9IGA/exec';
const APP = 'https://halilbelek.github.io/huskmig/';
let NOEGLE = '__NOEGLE__';

const F = {
  bg1: new Color('#0b0f1a'), bg2: new Color('#171c33'), tekst: new Color('#e8ecf8'), svag: new Color('#8b95b3'),
  roed: new Color('#ff4d6d'), cyan: new Color('#22d3ee'), violet: new Color('#a78bfa'), groen: new Color('#34d399'), gul: new Color('#fbbf24')
};

// ---------- nøgle ----------
if (NOEGLE.indexOf('__') === 0) {
  if (Keychain.contains('huskmig_noegle')) NOEGLE = Keychain.get('huskmig_noegle');
  else if (!config.runsInWidget) {
    const a = new Alert(); a.title = 'Husk Mig'; a.message = 'Indsæt din nøgle (fra dit Husk Mig-link)';
    a.addTextField('Nøgle'); a.addAction('Gem'); await a.present();
    NOEGLE = a.textFieldValue(0).trim(); Keychain.set('huskmig_noegle', NOEGLE);
  }
}

// ---------- hjælpere ----------
function dato(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(s || '');
  return m ? new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]) : null;
}
const pad = n => (n < 10 ? '0' : '') + n;
const DAGE = ['søn', 'man', 'tir', 'ons', 'tor', 'fre', 'lør'];
function tidTekst(t, nu) {
  const i0 = new Date(nu.getFullYear(), nu.getMonth(), nu.getDate());
  const d = Math.round((new Date(t.getFullYear(), t.getMonth(), t.getDate()) - i0) / 864e5);
  const kl = pad(t.getHours()) + ':' + pad(t.getMinutes());
  if (t <= nu) {
    const min = Math.round((nu - t) / 60000);
    return min < 60 ? min + ' min siden' : min < 1440 ? Math.round(min / 60) + ' t siden' : Math.round(min / 1440) + ' d siden';
  }
  if (d === 0) return kl;
  if (d === 1) return 'i morgen ' + kl;
  if (d < 7) return DAGE[t.getDay()] + ' ' + kl;
  return t.getDate() + '/' + (t.getMonth() + 1);
}
const IKON = { teams: '💬', loop: '🔁', word: '📄', excel: '📊', siri: '🎙️', mail: '📨' };
function ikon(o) { return o.vigtig ? '❗' : (IKON[o.kilde] || ({ mail: '✉️', aftale: '📅', besked: '💬' })[o.type] || '📝'); }

// ---------- data (med lager, så widget'en virker offline) ----------
const fm = FileManager.local();
const lager = fm.joinPath(fm.documentsDirectory(), 'huskmig_cache.json');
async function hent() {
  try {
    const r = new Request(API);
    r.method = 'POST'; r.headers = { 'Content-Type': 'text/plain;charset=utf-8' }; r.timeoutInterval = 20;
    r.body = JSON.stringify({ k: NOEGLE, handling: 'hent' });
    const d = await r.loadJSON();
    if (!d.ok) throw new Error(d.fejl || 'fejl');
    fm.writeString(lager, JSON.stringify(d));
    return { d: d, gammel: false };
  } catch (e) {
    if (fm.fileExists(lager)) return { d: JSON.parse(fm.readString(lager)), gammel: true };
    return { d: null, fejl: String(e.message || e) };
  }
}

// ---------- tegning ----------
async function lavWidget() {
  const fam = config.widgetFamily || 'medium';
  const w = new ListWidget();
  const g = new LinearGradient(); g.colors = [F.bg1, F.bg2]; g.locations = [0, 1]; w.backgroundGradient = g;
  w.setPadding(14, 14, 12, 14);
  w.url = APP + '#k=' + NOEGLE;
  w.refreshAfterDate = new Date(Date.now() + 15 * 60000);

  const { d, gammel, fejl } = await hent();
  const nu = new Date();

  // overskrift
  const top = w.addStack(); top.centerAlignContent();
  const t1 = top.addText('🔔 Husk Mig'); t1.font = Font.boldSystemFont(fam === 'small' ? 13 : 14); t1.textColor = F.tekst;
  top.addSpacer();
  if (!d) {
    w.addSpacer(8);
    const f = w.addText('Kan ikke hente påmindelser'); f.font = Font.systemFont(12); f.textColor = F.svag;
    if (fejl) { const f2 = w.addText(fejl); f2.font = Font.systemFont(10); f2.textColor = F.roed; }
    return w;
  }

  const aktive = d.opgaver.filter(o => !o.udfoert && !o.slettet && dato(o.tidspunkt))
    .sort((a, b) => (a.tidspunkt < b.tidspunkt ? -1 : 1));
  const iMorgen = new Date(nu.getFullYear(), nu.getMonth(), nu.getDate() + 1);
  const forfaldne = aktive.filter(o => dato(o.tidspunkt) <= nu);
  const idag = aktive.filter(o => { const t = dato(o.tidspunkt); return t > nu && t < iMorgen; });

  function chip(stak, tal, farve) {
    if (!tal) return;
    const c = stak.addStack(); c.setPadding(2, 7, 2, 7); c.cornerRadius = 8;
    c.backgroundColor = new Color(farve.hex, 0.22);
    const tx = c.addText(String(tal)); tx.font = Font.boldSystemFont(11); tx.textColor = farve;
    stak.addSpacer(4);
  }
  chip(top, forfaldne.length, F.roed);
  chip(top, idag.length, F.cyan);
  if (gammel) { const o = top.addText('⟳'); o.font = Font.systemFont(10); o.textColor = F.svag; }

  w.addSpacer(fam === 'small' ? 6 : 8);

  const max = fam === 'small' ? 3 : fam === 'medium' ? 4 : fam === 'large' ? 8 : 4;
  const vis = aktive.slice(0, max);
  if (!vis.length) {
    w.addSpacer();
    const tom = w.addText('🎉 Intet at huske'); tom.font = Font.mediumSystemFont(13); tom.textColor = F.svag; tom.centerAlignText();
    w.addSpacer();
  }
  for (const o of vis) {
    const t = dato(o.tidspunkt);
    const farve = o.vigtig || t <= nu ? F.roed : t < iMorgen ? F.cyan : F.violet;
    const r = w.addStack(); r.centerAlignContent(); r.spacing = 6;
    if (fam !== 'small' && /^https?:/.test(o.link || '')) r.url = o.link;
    const streg = r.addStack(); streg.size = new Size(3, fam === 'small' ? 14 : 16); streg.cornerRadius = 2; streg.backgroundColor = farve;
    if (fam !== 'small') { const ik = r.addText(ikon(o)); ik.font = Font.systemFont(12); }
    const tt = r.addText(o.titel); tt.font = Font.semiboldSystemFont(fam === 'small' ? 11.5 : 13); tt.textColor = F.tekst; tt.lineLimit = 1;
    r.addSpacer();
    const kl = r.addText(tidTekst(t, nu)); kl.font = Font.mediumSystemFont(fam === 'small' ? 10 : 11); kl.textColor = farve; kl.lineLimit = 1;
    w.addSpacer(fam === 'small' ? 4 : 6);
  }
  if (aktive.length > vis.length && fam !== 'small') {
    const mere = w.addText('+ ' + (aktive.length - vis.length) + ' mere'); mere.font = Font.systemFont(10); mere.textColor = F.svag;
  }

  // næste aftaler fra Outlook (kun stor widget)
  if (fam === 'large') {
    const af = ((d.outlook && d.outlook.aftaler) || []).filter(a => !a.heldag && dato(a.slut || a.start) > nu)
      .sort((a, b) => (a.start < b.start ? -1 : 1)).slice(0, 3);
    if (af.length) {
      w.addSpacer(6);
      const h = w.addText('KALENDER'); h.font = Font.boldSystemFont(10); h.textColor = F.groen;
      w.addSpacer(4);
      for (const a of af) {
        const s = dato(a.start);
        const r = w.addStack(); r.centerAlignContent(); r.spacing = 6;
        const streg = r.addStack(); streg.size = new Size(3, 16); streg.cornerRadius = 2; streg.backgroundColor = F.groen;
        const tt = r.addText(a.titel); tt.font = Font.semiboldSystemFont(13); tt.textColor = F.tekst; tt.lineLimit = 1;
        r.addSpacer();
        const kl = r.addText(tidTekst(s, nu)); kl.font = Font.mediumSystemFont(11); kl.textColor = F.groen;
        w.addSpacer(6);
      }
    }
  }
  w.addSpacer();
  return w;
}

const widget = await lavWidget();
if (config.runsInWidget) Script.setWidget(widget);
else await widget.presentLarge();
Script.complete();
