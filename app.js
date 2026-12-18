/*
 * Fahrrapport – Schulfahrten erfassen und den Rapport des Arbeitgebers ausfüllen.
 *
 * Läuft ganz im Browser: keine Anmeldung, kein Server. Die Eingaben liegen im Browser (localStorage)
 * und auf Wunsch in einer eigenen Datendatei (z.B. im kDrive-Ordner) – nie online beim Tool.
 *
 * Aufbau dieser Datei:
 *   1. Grundlagen          Hilfsfunktionen für Datum, Zeit, Zahlen, Text
 *   2. Daten               Zustand S laden, prüfen und ergänzen
 *   3. Fahrten             Arten der Fahrt, Stationen, Kinder, Fahrt-Vorlagen
 *   4. Anzeige             Seite zeichnen (render), Prüfung, Zeilen der Fahrten
 *   5. Speichern           Datendatei (automatisch oder von Hand am Handy), Backup
 *   6. Bedienung Fahrten   Hinweise, Klicks und Eingaben im Reiter „Fahrten“
 *   7. Reiter „Tanken“     Tank-Rapport: Km-Stand, Liter, Waschen, Privat-Km
 *   8. PDF-Rapporte        Download, PDF pro Schule und Zwischenverdienst-Blatt
 *   9. Excel               Vorlage des Arbeitgebers direkt im XML ausfüllen
 *  10. Start               Web-App-Speicher, erste Anzeige, Datendatei verbinden
 *
 * Bibliotheken: jsPDF (window.jspdf) und JSZip (window.JSZip), beide MIT-Lizenz.
 */
{
  /* ============================================================================================
   1. Grundlagen
   Kleine Hilfsfunktionen. Datum als Text „JJJJ-MM-TT“, Monat als „JJJJ-MM“, Zeit als „HH:MM“,
   Dauer in Minuten.
   ============================================================================================ */

  /** Meldung, wenn eine Bibliothek fehlt (Web-App: Datei nicht neben index.html hochgeladen). */
  const LIBMSG = f =>
    `Ein Programmteil fehlt: „${f}“ wurde nicht geladen. Bei der Web-App muss diese Datei neben index.html liegen – danach die Seite neu laden.`;
  class LibError extends Error {
    constructor(f) {
      super(LIBMSG(f));
    }
  }
  const $ = s => document.querySelector(s),
    root = $('#root');
  const KEY = 'fahrrapport-v1';
  const MON = [
    'Januar',
    'Februar',
    'März',
    'April',
    'Mai',
    'Juni',
    'Juli',
    'August',
    'September',
    'Oktober',
    'November',
    'Dezember',
  ];
  const WD = ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'];
  const p2 = n => String(n).padStart(2, '0');
  const iso = d => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
  const pd = s => {
    const [y, m, d] = s.split('-').map(Number);
    return new Date(y, m - 1, d);
  };
  const esc = s =>
    String(s ?? '').replace(
      /[&<>"']/g,
      c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c],
    );
  const tm = s => {
    const m = /^(\d{1,2}):(\d{2})/.exec(s || '');
    return m ? +m[1] * 60 + +m[2] : null;
  };
  const CXL = ['ausgefallen', 'anderer', 'schulfrei'];
  const dur = e => {
    if (CXL.includes(e.k)) return 0;
    const a = tm(e.a),
      b = tm(e.b);
    if (a == null || b == null) return 0;
    let d = b - a;
    if (d < 0) d += 1440;
    return d;
  };
  const hm = m => `${Math.floor(m / 60)}:${p2(m % 60)}`;
  const dz = m => (m / 60).toFixed(2);
  const num = v => {
    const n = parseFloat(String(v || '').replace(',', '.'));
    return isNaN(n) ? 0 : n;
  };
  const fkm = n => (Math.round(n * 10) / 10).toString();
  const dLabel = s => {
    const d = pd(s);
    return `${WD[d.getDay()]} ${p2(d.getDate())}.${p2(d.getMonth() + 1)}.`;
  };
  const mLabel = k => {
    const [y, m] = k.split('-');
    return MON[m - 1] + ' ' + y;
  };
  const shiftM = (k, n) => {
    const [y, m] = k.split('-').map(Number);
    return iso(new Date(y, m - 1 + n, 1)).slice(0, 7);
  };
  const dim = k => {
    const [y, m] = k.split('-').map(Number);
    return new Date(y, m, 0).getDate();
  };
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  const ICO = {
    copy: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V5a1 1 0 0 0-1-1H5a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h3"/></svg>',
    del: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M6 6l12 12M18 6L6 18"/></svg>',
  };

  /* ============================================================================================
   2. Daten
   Alles, was gespeichert wird, steckt in S (wird als JSON gespeichert):
     profil   Angaben auf dem Rapport · entries  Fahrten · tank  Tank-Einträge
     hidden   entfernte Fahrt-Vorlagen · xmap/xs  Zuordnung Schule → Excel-Blatt, Kürzel und Ort
     locked   abgeschlossene Monate · updated  Zeitstempel für den Abgleich mit der Datendatei
   norm() ergänzt fehlende Felder und übernimmt Daten älterer Versionen.
   ============================================================================================ */

  const wohnort = () =>
    [S.profil.plz, S.profil.ort]
      .map(x => (x || '').trim())
      .filter(Boolean)
      .join(' ');
  const DEF = {
    v: 1,
    updated: 0,
    month: '',
    fmt: 'dez',
    profil: { name: '', vorname: '', plz: '', ort: '', wohnort: '', auto: '', schule: '', firma: '' },
    entries: [],
    hidden: [],
    tank: [],
    tankStart: {},
  };
  const norm = o => {
    const s = Object.assign({}, DEF, o || {});
    {
      const p = Object.assign({}, DEF.profil, s.profil);
      if (!p.plz && !p.ort && p.wohnort) {
        const m = /^\s*(\d{4,5})\s+(.+)$/.exec(p.wohnort);
        if (m) {
          p.plz = m[1];
          p.ort = m[2].trim();
        } else p.ort = p.wohnort.trim();
      }
      s.profil = p;
    }
    s.hidden = Array.isArray(s.hidden) ? s.hidden.slice() : [];
    s.xmap = s.xmap && typeof s.xmap === 'object' ? Object.assign({}, s.xmap) : {};
    s.locked = s.locked && typeof s.locked === 'object' ? Object.assign({}, s.locked) : {};
    s.xs = s.xs && typeof s.xs === 'object' ? JSON.parse(JSON.stringify(s.xs)) : {};
    s.profil = Object.assign({}, DEF.profil, s.profil);
    s.entries = Array.isArray(s.entries) ? s.entries.filter(e => e && /^\d{4}-\d{2}-\d{2}$/.test(e.d)) : [];
    s.entries.forEach(e => {
      if (e.s == null) e.s = s.profil.schule || '';
      if (!Array.isArray(e.st)) e.st = [];
    });
    s.tank = Array.isArray(s.tank)
      ? s.tank.filter(t => t && /^\d{4}-\d{2}-\d{2}$/.test(t.d)).map(t => Object.assign({}, t))
      : [];
    s.tankStart = s.tankStart && typeof s.tankStart === 'object' ? Object.assign({}, s.tankStart) : {};
    return s;
  };
  let S = norm();
  let storeOk = true; // false, wenn der Browser nichts speichern darf (z.B. privates Fenster)
  try {
    localStorage.setItem(KEY + '-t', '1');
    localStorage.removeItem(KEY + '-t');
  } catch (e) {
    storeOk = false;
  }
  try {
    const L = JSON.parse(localStorage.getItem(KEY) || 'null');
    if (L) S = norm(L);
  } catch (e) {}
  const todayIso = iso(new Date());
  if (!S.month) S.month = todayIso.slice(0, 7);
  const lastS = [...S.entries].sort((x, y) => x.d.localeCompare(y.d)).pop();
  const Q = {
    d: todayIso.startsWith(S.month) ? todayIso : S.month + '-01',
    k: '',
    ch: '',
    t: '',
    s: lastS ? lastS.s || '' : '',
    st: '',
    km: '',
    a: '',
    b: '',
  };
  const openSt = new Set();
  let pfOpen = null,
    pdfOpen = false;

  /* ============================================================================================
   3. Fahrten
   Art einer Fahrt (e.k): normal, übernommene Tour, Extrafahrt, divers, ausgefallen, anderer Fahrer,
   schulfrei. Stationen (e.st): {n Name, x ausgefallen, z zusätzlich, c Kommentar, a2 tatsächliche Anzahl}.
   „Basel (3x)“ = 3 Kinder; Namen in Klammern füllen die Strichli-Liste.
   ============================================================================================ */

  const isLocked = m => !!(S.locked && S.locked[m]);
  let unlockAsk = false;
  const KINDS = [
    ['', 'Normale Fahrt'],
    ['tour', 'Übernommene Tour (blau)'],
    ['extra', 'Extrafahrt (grün)'],
    ['divers', 'Diverse Fahrt, nicht verrechnet (violett)'],
    ['ausgefallen', 'Ganze Tour ausgefallen (rot)'],
    ['anderer', 'Anderer Fahrer übernimmt (rot)'],
    ['schulfrei', 'Schulfrei (rot)'],
  ];
  const kindOpts = k =>
    KINDS.map(([v, l]) => `<option value="${v}"${(k || '') === v ? ' selected' : ''}>${l}</option>`).join('');
  function setKind(e, k) {
    const was = CXL.includes(e.k);
    if (!was && CXL.includes(k)) {
      e.b0 = e.b;
      e.km0 = e.km;
    }
    if (was && !CXL.includes(k)) {
      if (e.b0 != null) e.b = e.b0;
      if (e.km0 != null) e.km = e.km0;
      delete e.b0;
      delete e.km0;
    }
    e.k = k || '';
    if (k === 'ausgefallen') {
      e.b = e.a;
      e.km = '0';
    }
    if (k === 'anderer') {
      e.b = e.a;
      e.km = 'A';
    }
    if (k === 'schulfrei') {
      e.a = '';
      e.b = '';
      e.km = '';
    }
  }
  const splitTop = txt => {
    const o = [];
    let d = 0,
      c = '';
    for (const ch of String(txt || '')) {
      if (ch === '(') d++;
      if (ch === ')') d = Math.max(0, d - 1);
      if (ch === ',' && !d) {
        o.push(c);
        c = '';
      } else c += ch;
    }
    o.push(c);
    return o.map(x => x.trim()).filter(Boolean);
  };
  const CNT = /\((\d+)\s*x\)/i;
  const stCnt = x => {
    const m = CNT.exec(x.n || '');
    return m ? +m[1] : 0;
  };
  const stRed = x => {
    const n = stCnt(x),
      a = x.a2;
    return n > 1 && a !== '' && a != null && +a < n && +a > 0;
  };
  function stRuns(x, base, red, blue) {
    if (x.x) return [{ t: x.n, col: red }];
    const col = x.z ? blue : base;
    if (!stRed(x)) return [{ t: x.n, col }];
    const m = CNT.exec(x.n),
      i = m.index,
      f = m[0];
    return [
      { t: x.n.slice(0, i) + f.slice(0, -1) + ' ', col },
      { t: +x.a2 + 'x', col: red },
      { t: ')' + x.n.slice(i + f.length), col },
    ];
  }
  const stText = x =>
    stRuns(x, null, null, null)
      .map(r => r.t)
      .join('');
  const stOf = txt => splitTop(txt).map(n => ({ n, x: false, c: '' }));
  const kidsOf = n => {
    const k = [];
    String(n || '').replace(/\(([^)]*)\)/g, (m, g) => {
      g.split(/[,;\/]/)
        .map(x => x.trim())
        .filter(x => x && !/^\d+\s*x$/i.test(x) && !/^\d+$/.test(x))
        .forEach(x => k.push(x));
      return m;
    });
    return k;
  };
  const schools = () =>
    [...new Set(S.entries.map(e => (e.s || '').trim()).filter(Boolean))].sort((a, b) =>
      a.localeCompare(b, 'de'),
    );
  const slug = x =>
    (x || 'ohne-Schule')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^A-Za-z0-9]+/g, '-')
      .replace(/^-|-$/g, '');
  const bySchool = es => {
    const m = new Map();
    es.forEach(e => {
      const k = (e.s || '').trim();
      const r = m.get(k) || { s: k, n: 0, min: 0, km: 0 };
      r.n++;
      r.min += dur(e);
      r.km += num(e.km);
      m.set(k, r);
    });
    return [...m.values()].sort((a, b) => (a.s ? 0 : 1) - (b.s ? 0 : 1) || a.s.localeCompare(b.s, 'de'));
  };

  const monthEntries = () =>
    S.entries
      .filter(e => e.d.startsWith(S.month))
      .sort((x, y) => x.d.localeCompare(y.d) || (x.a || '').localeCompare(y.a || ''));
  const byDay = es => {
    const m = {};
    es.forEach(e => {
      m[e.d] = (m[e.d] || 0) + dur(e);
    });
    return m;
  };
  function routes() {
    const m = new Map();
    [...S.entries]
      .sort((x, y) => x.d.localeCompare(y.d))
      .forEach(e => {
        const t = (e.t || '').trim();
        if (!t) return;
        const r = m.get(t) || { t, n: 0 };
        r.n++;
        r.s = e.s || '';
        r.st = (e.st || []).map(x => x.n);
        r.km = e.km;
        r.a = e.a;
        r.b = e.b;
        m.set(t, r);
      });
    return [...m.values()].filter(r => !S.hidden.includes(r.t)).sort((a, b) => b.n - a.n);
  }
  let allRoutes = false;
  const fmtH = m => (S.fmt === 'dez' ? dz(m) : hm(m));

  /* ============================================================================================
   4. Anzeige
   render() zeichnet die ganze Seite neu. Während getippt wird, wartet die Anzeige (pendR) bis das
   Feld verlassen wird, damit nichts unter den Fingern springt.
   ============================================================================================ */

  function render() {
    pendR = false;
    const LK = isLocked(S.month);
    const es = monthEntries(),
      days = byDay(es),
      tot = es.reduce((s, e) => s + dur(e), 0),
      km = es.reduce((s, e) => s + num(e.km), 0);
    const rs = routes();
    const groups = Object.keys(days)
      .sort()
      .map(
        d =>
          `<div class="day"><div class="dh"><span>${dLabel(d)}</span><span>${hm(days[d])} Std.</span></div>${es
            .filter(e => e.d === d)
            .map(rowH)
            .join('')}</div>`,
      )
      .join('');
    const first = pd(S.month + '-01').getDay(),
      lead = (first + 6) % 7,
      n = dim(S.month);
    let cal =
      ['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So'].map(w => `<div class="wd">${w}</div>`).join('') +
      '<div></div>'.repeat(lead);
    for (let i = 1; i <= n; i++) {
      const d = `${S.month}-${p2(i)}`,
        wd = pd(d).getDay(),
        m = days[d];
      cal += `<button type="button" class="cd${m ? ' on' : ''}${d === Q.d ? ' sel' : ''}${wd % 6 === 0 ? ' we' : ''}" data-day="${d}" aria-label="${dLabel(d)}${m ? ', ' + hm(m) + ' Std.' : ''}"><span class="n">${i}</span><span class="h">${m ? fmtH(m) : ''}</span></button>`;
    }
    const P = S.profil,
      pEmpty = !P.name && !P.vorname,
      sc = bySchool(es);
    root.innerHTML = `<header class="top"><div class="wrap topin">
 <div class="mnav"><div><button class="nb" id="mPrev" aria-label="Vorheriger Monat">‹</button><h1>${mLabel(S.month)}${LK ? '<span class="lockb">abgeschlossen</span>' : ''}</h1><button class="nb" id="mNext" aria-label="Nächster Monat">›</button></div><div class="status" id="status"></div></div>
 ${
   TAB === 't'
     ? tankHead()
     : `<div class="big"><span class="bignum">${hm(tot)}</span><span class="unit">Std. gearbeitet</span></div>
 <dl class="kpis"><div><dt>Dezimal</dt><dd>${dz(tot)}</dd></div><div><dt>Kilometer</dt><dd>${fkm(km)}</dd></div><div><dt>Fahrten</dt><dd>${es.length}</dd></div><div><dt>Arbeitstage</dt><dd>${Object.keys(days).length}</dd></div></dl>`
 }
 </div></header><div class="rule"></div>
 <nav class="wrap tabs" aria-label="Bereich"><button type="button" data-tab="f" aria-pressed="${TAB !== 't'}">Fahrten<small>${es.length}</small></button><button type="button" data-tab="t" aria-pressed="${TAB === 't'}">Tanken<small>${tankM(S.month).length}</small></button></nav>
 <div class="wrap grid"><section class="col">
 ${FS && !MOB ? '' : '<section class="card fc" id="fileCard"></section>'}${
   TAB === 't'
     ? tankLeft(LK)
     : `<form id="qa" class="card" novalidate><h2>Fahrt eintragen</h2><div class="qrow">
  <label class="f date"><span>Datum</span><span class="dwrap"><button type="button" data-dd="-1" aria-label="Tag zurück">‹</button><input type="date" id="qd" value="${esc(Q.d)}"><button type="button" data-dd="1" aria-label="Tag vor">›</button></span></label>
  <label class="f tr"><span>Transport / Strecke</span><input id="qt" list="routes" autocomplete="off" placeholder="z.B. Schulweg Oberdorf – Hinfahrt" value="${esc(Q.t)}"></label>
  <label class="f sc"><span>Schule</span><input id="qs" list="schools" autocomplete="off" placeholder="z.B. Schule Oberdorf" value="${esc(Q.s)}"></label>
  <label class="f km"><span>km</span><input id="qk" inputmode="decimal" value="${esc(Q.km)}"></label>
  <label class="f t"><span>Von</span><input type="time" id="qa1" value="${esc(Q.a)}"></label>
  <label class="f t"><span>Bis</span><input type="time" id="qb1" value="${esc(Q.b)}"></label>
  <label class="f kq"><span>Art</span><select id="qkind">${kindOpts(Q.k)}</select></label>
  ${Q.k === 'tour' ? `<label class="f sc"><span>Tour von Chauffeur</span><input id="qch" value="${esc(Q.ch)}" placeholder="Nachname" autocomplete="off"></label>` : ''}
  <label class="f stq"><span>Stationen (optional, mit Komma getrennt; Anzahl ab 2 Kindern als „Basel (3x)“; Namen nur bei Erwachsenen-Einrichtungen, z.B. „Wohnheim (Nachname)“)</span><input id="qst" autocomplete="off" placeholder="z.B. Bahnhof, Lindenweg 4, Schulhaus" value="${esc(Q.st)}"></label>
  <button class="btn pri" type="submit">+ Eintragen</button></div>
  <p class="err" id="qerr"></p>
  ${
    rs.length || S.hidden.length
      ? `<div class="chips">${rs
          .slice(0, allRoutes ? rs.length : 6)
          .map(
            (r, i) =>
              `<span class="chipw"><button type="button" class="chip" data-route="${i}">${esc(r.t)}<small>${r.s ? esc(r.s) + ' · ' : ''}${r.km ? esc(r.km) + ' km · ' : ''}${r.st && r.st.length ? r.st.length + ' Stationen · ' : ''}${esc(r.a || '')}${r.b ? '–' + esc(r.b) : ''}</small></button><button type="button" class="rx" data-rhide="${i}" title="Vorlage entfernen" aria-label="Vorlage ${esc(r.t)} entfernen">${ICO.del}</button></span>`,
          )
          .join(
            '',
          )}${rs.length > 6 ? `<button type="button" class="lnk" data-rall="1">${allRoutes ? 'Weniger anzeigen' : '+ ' + (rs.length - 6) + ' weitere Vorlagen'}</button>` : ''}${S.hidden.length ? `<button type="button" class="lnk" data-runhide="1">Entfernte Vorlagen zurückholen (${S.hidden.length})</button>` : ''}</div>`
      : ''
  }
  <datalist id="routes">${rs.map(r => `<option value="${esc(r.t)}">`).join('')}</datalist><datalist id="schools">${schools()
    .map(x => `<option value="${esc(x)}">`)
    .join('')}</datalist>
 </form>
 <div class="sheet"><fieldset class="lockfs"${LK ? ' disabled' : ''}>
 ${groups ? `<div class="legend" style="padding:8px 12px"><span><i style="background:#0070C0"></i>übernommene Tour / zusätzlicher Ort</span><span><i style="background:#00B050"></i>Extrafahrt</span><span><i style="background:#7030A0"></i>diverse Fahrt</span><span><i style="background:#E00000"></i>ausgefallen / anderer Fahrer / schulfrei</span></div>` : ''}${groups || `<div class="empty">Noch keine Fahrten im ${mLabel(S.month)}.<br>Trag oben die erste ein – oder tippe rechts im Kalender auf einen Tag.</div>`}</fieldset></div>`
 }
 </section><aside class="col">${FS && !MOB ? '<section class="card fc" id="fileCard"></section>' : ''}
 ${
   TAB === 't'
     ? tankAside(LK)
     : `<section class="card"><h2>Monatsübersicht</h2><p class="hint">Tag antippen, um dort einzutragen.</p><div class="cal">${cal}</div>
  <div class="calsum"><span>Total im Monat</span><span>${hm(tot)} Std. · ${dz(tot)}</span></div></section>`
 }
 <section class="card" id="xlCard"></section>
 <section class="card" id="lockCard"><h2>Monat abschliessen</h2><div>${LK ? `<p class="hint" style="margin:0 0 8px">✓ Abgeschlossen am ${new Date(S.locked[S.month]).toLocaleDateString('de-CH')}. Die Fahrten dieses Monats sind gesperrt.</p>${unlockAsk ? `<p class="warn" style="margin:0 0 8px">Wirklich wieder öffnen? Danach lassen sich die Fahrten wieder ändern.</p><div class="fbtn"><button type="button" class="pri" data-fa="unlock">Ja, wieder öffnen</button><button type="button" data-fa="unlockno">Abbrechen</button></div>` : `<div class="fbtn"><button type="button" data-fa="unlock">Monat wieder öffnen</button></div>`}` : `<p class="hint" style="margin:0 0 8px">Nach dem Abgeben abschliessen – dann lassen sich die Fahrten des ${mLabel(S.month)} nicht mehr aus Versehen ändern.</p><div class="fbtn"><button type="button" data-fa="lock">Monat abschliessen</button></div>`}</div></section>
 <details class="card" id="pfDet"${(pfOpen ?? pEmpty) ? ' open' : ''}><summary><h2>Angaben auf dem Rapport</h2></summary><div class="pf">
  ${[
    ['name', 'Name'],
    ['vorname', 'Vorname'],
    ['plz', 'PLZ'],
    ['ort', 'Wohnort'],
    ['auto', 'Auto Nr.'],
    ['firma', 'Arbeitgeber (Titel im PDF-Rapport)'],
  ]
    .map(
      ([k, l]) =>
        `<label class="f"><span>${l}</span><input id="p-${k}" data-p="${k}" value="${esc(P[k])}"${k === 'plz' ? ' inputmode="numeric" maxlength="5" placeholder="z.B. 3000"' : k === 'ort' ? ' placeholder="z.B. Bern"' : k === 'firma' ? ' placeholder="z.B. Muster Transport AG"' : ''}></label>`,
    )
    .join('')}
 </div></details>
 <details class="card" id="pdfDet"${pdfOpen ? ' open' : ''}><summary><h2>PDF-Rapporte und Backup</h2></summary><div class="exp">
  <div><p class="sh" style="margin-top:12px">${S.profil.firma ? esc(S.profil.firma) + ' – ' : ''}Rapport, ein PDF pro Schule</p>${sc.length ? `<ul class="sl">${sc.map((r, i) => `<li><b>${r.s ? esc(r.s) : 'Ohne Schule'}</b><small>${hm(r.min)} Std. · ${fkm(r.km)} km · ${r.n} Fahrt${r.n === 1 ? '' : 'en'}</small><button type="button" data-pdfk="${i}">PDF</button></li>`).join('')}</ul>${sc.length > 1 ? `<button type="button" id="pdfAll"><b>Alle ${sc.length} Schulen herunterladen</b><small>Eine Datei pro Schule, nacheinander</small></button>` : ''}` : `<p class="hint" style="margin:0">Sobald du Fahrten einträgst, erscheint hier jede Schule mit eigenem Rapport.</p>`}</div>
  <button type="button" id="pdfZ"><b>Rapport-Blatt Zwischenverdienst</b><small>Stunden pro Tag 1–31, Monatstotal · PDF</small></button></div>
  <div class="seg" role="group"><span>Stunden auf dem Zwischenverdienst-Blatt:</span><button type="button" data-fmt="dez" aria-pressed="${S.fmt === 'dez'}">Dezimal (2.75)</button><button type="button" data-fmt="hm" aria-pressed="${S.fmt === 'hm'}">Std:Min (2:45)</button></div>
  <p class="hint" style="margin:14px 0 0">Deine Einträge bleiben nur in diesem Browser auf diesem Computer. Speichere ab und zu ein Backup – falls du den Browserverlauf löschst, kannst du damit alles wiederherstellen.</p><div class="bk"><button type="button" class="lnk" id="bkSave">Backup speichern</button><label class="lnk">Backup laden<input type="file" id="bkLoad" accept=".json,application/json" hidden></label></div>
  </details></aside></div>`;
    renderStatus();
    renderFile();
    renderXl();
  }
  function checks() {
    const es = monthEntries(),
      out = [],
      byDayS = {},
      P = S.profil,
      miss = [
        ['name', 'Name'],
        ['vorname', 'Vorname'],
        ['plz', 'PLZ'],
        ['ort', 'Wohnort'],
        ['auto', 'Auto Nr.'],
      ]
        .filter(([k]) => !(P[k] || '').trim())
        .map(x => x[1]);
    if (miss.length) out.push(`Angaben auf dem Rapport fehlen: ${miss.join(', ')}`);
    if ((P.plz || '').trim() && !/^\d{4}$/.test(P.plz.trim()))
      out.push('PLZ prüfen: eine Schweizer PLZ hat 4 Ziffern');
    es.forEach(e => {
      const L = dLabel(e.d) + (e.t ? ` „${e.t}“` : e.a ? ` ${e.a}` : '');
      if (e.k === 'schulfrei') return;
      if (!(e.s || '').trim()) out.push(`${L}: Schule fehlt`);
      if (!e.a) out.push(`${L}: Von-Zeit fehlt`);
      else if (!e.b && !CXL.includes(e.k)) out.push(`${L}: Bis-Zeit fehlt`);
      if (!String(e.km || '').trim() && !CXL.includes(e.k)) out.push(`${L}: km fehlen`);
      if (e.k === 'tour' && !(e.ch || '').trim()) out.push(`${L}: Chauffeur der übernommenen Tour fehlt`);
      if (!CXL.includes(e.k) && e.a && e.b && dur(e) > 12 * 60)
        out.push(`${L}: über 12 Stunden – Zeiten prüfen`);
      (byDayS[e.d] = byDayS[e.d] || []).push(e);
    });
    Object.keys(byDayS)
      .sort()
      .forEach(d => {
        const l = byDayS[d]
          .filter(e => !CXL.includes(e.k) && tm(e.a) != null && tm(e.b) != null)
          .sort((a, b) => tm(a.a) - tm(b.a));
        for (let i = 1; i < l.length; i++) {
          const p = l[i - 1];
          if (tm(l[i].a) < tm(p.b) && tm(p.b) >= tm(p.a))
            out.push(`${dLabel(d)}: Zeiten überschneiden sich (${p.a}–${p.b} und ${l[i].a}–${l[i].b})`);
        }
      });
    tankChecks(S.month).forEach(x => out.push(x));
    if (typeof xTpl !== 'undefined' && xTpl) {
      const m = xMapping();
      Object.entries(m).forEach(([k, v]) => {
        if (!v) out.push(`„${k || 'Ohne Schule'}“ ist keinem Blatt der Excel-Vorlage zugeordnet`);
        else {
          const x = xSch(k, m);
          if (x.generic && !x.o)
            out.push(`„${k || 'Ohne Schule'}“: Ort fehlt (Excel-Rapport, z.B. „Musterdorf“)`);
        }
      });
    }
    return out;
  }
  function chkH() {
    const es = monthEntries();
    if (!es.length && !tankM(S.month).length) return '';
    const c = checks();
    if (!c.length) return '<div class="chk ok">✓ Prüfung: keine Auffälligkeiten.</div>';
    return `<div class="chk"><b>Vor dem Abgeben prüfen (${c.length}):</b><ul>${c
      .slice(0, 8)
      .map(x => `<li>${esc(x)}</li>`)
      .join('')}${c.length > 8 ? `<li>… und ${c.length - 8} weitere</li>` : ''}</ul></div>`;
  }
  function rowH(e) {
    const id = esc(e.id),
      f = (k, extra) => `id="f-${id}-${k}" data-id="${id}" data-f="${k}" value="${esc(e[k])}" ${extra}`;
    const m = dur(e);
    return `<div class="row"${e.k ? ` data-k="${esc(e.k)}"` : ''}><input class="rt" ${f('t', 'aria-label="Transport" placeholder="Transport"')}><input class="rs" list="schools" ${f('s', 'aria-label="Schule" placeholder="Schule"')}><span class="kmw"><input class="rk" ${f('km', 'inputmode="decimal" aria-label="km"')}></span><input type="time" ${f('a', 'aria-label="Von"')}><span class="dash">–</span><input type="time" ${f('b', 'aria-label="Bis"')}><span class="dur">${m ? hm(m) : '–'}</span><button type="button" class="ib" data-copy="${id}" title="Auf nächsten Werktag kopieren" aria-label="Auf nächsten Werktag kopieren">${ICO.copy}</button><button type="button" class="ib del" data-del="${id}" title="Löschen" aria-label="Löschen">${ICO.del}</button>${stH(e)}</div>`;
  }
  function stH(e) {
    const id = esc(e.id),
      st = e.st || [],
      nx = st.filter(x => x.x).length;
    const kh = `<select class="kd" id="f-${id}-k" data-id="${id}" data-f="k" aria-label="Art der Fahrt">${kindOpts(e.k)}</select>${e.k === 'tour' ? `<input class="chw" id="f-${id}-ch" data-id="${id}" data-f="ch" value="${esc(e.ch || '')}" placeholder="Chauffeur" aria-label="Tour von Chauffeur">` : ''}`;
    if (!openSt.has(e.id))
      return `<div class="stw">${kh}${st
        .map(
          x =>
            `<button type="button" class="stc${x.x ? ' x' : x.z ? ' z' : ''}" data-st="${id}">${stRuns(
              x,
              '',
              'r',
              '',
            )
              .map(r => (r.col === 'r' && !x.x ? `<span class="rc">${esc(r.t)}</span>` : esc(r.t)))
              .join('')}${x.c ? `<span class="cm">(${esc(x.c)})</span>` : ''}</button>`,
        )
        .join(
          '',
        )}<button type="button" class="stb" data-st="${id}" aria-expanded="false">${st.length ? 'Stationen bearbeiten' + (nx ? ` · ${nx} ausgefallen` : '') + (st.some(x => x.z) ? ` · ${st.filter(x => x.z).length} zusätzlich` : '') : '+ Stationen'}</button></div>`;
    return `<div class="stp"><h3>Stationen – Knopf antippen: gefahren → ausgefallen (rot) → zusätzlich (blau). Bei „(3x)“ unter „heute“ die tatsächliche Anzahl.</h3>${st.map((x, i) => `<div class="sti${x.x ? ' x' : x.z ? ' z' : ''}"><button type="button" class="xb${x.z ? ' z' : ''}" data-sx="${id}|${i}" aria-pressed="${!!x.x}">${x.x ? 'Ausgefallen' : x.z ? 'Zusätzlich' : 'Gefahren'}</button><input id="s-${id}-${i}-n" data-sid="${id}" data-si="${i}" data-sf="n" value="${esc(x.n)}" aria-label="Station">${stCnt(x) > 1 && !x.x ? `<label class="cnt${stRed(x) ? ' red' : ''}" title="Anzahl Kinder heute">heute<input id="s-${id}-${i}-a2" data-sid="${id}" data-si="${i}" data-sf="a2" type="number" min="0" max="${stCnt(x)}" inputmode="numeric" value="${x.a2 != null ? esc(x.a2) : ''}" placeholder="${stCnt(x)}"></label>` : '<span></span>'}<input id="s-${id}-${i}-c" data-sid="${id}" data-si="${i}" data-sf="c" value="${esc(x.c)}" placeholder="Kommentar (z.B. krank)" aria-label="Kommentar"><button type="button" class="ib del" data-sdel="${id}|${i}" aria-label="Station entfernen">${ICO.del}</button></div>`).join('')}
 <div class="sadd"><input id="sa-${id}" data-sadd="${id}" placeholder="Station hinzufügen" autocomplete="off"><button type="button" data-saddb="${id}">+</button></div>
 <button type="button" class="stb" data-st="${id}" aria-expanded="true" style="justify-self:start">Fertig</button></div>`;
  }
  function renderStatus() {
    const el = $('#status');
    if (!el) return;
    if (MAN()) {
      const un = S.entries.length && S.updated > mSync(),
        O = esc(ORT());
      el.innerHTML = `<span class="mst">${un ? '⚠ Noch nicht in ' + O + ' gespeichert' : mSync() ? '✓ Auf dem Stand von ' + O : 'Zuerst Daten aus ' + O + ' laden'}</span><label>Laden<input type="file" id="mLoad2" accept=".json,application/json,text/plain,*/*" hidden></label><button type="button" data-fa="msave">Speichern</button>`;
      return;
    }
    if (fhState === 'ok') {
      el.textContent = fErr ? '⚠ ' + fErr : '✓ Gespeichert in ' + ORT() + ' · ' + fhName;
      return;
    }
    if (fhState === 'need') {
      el.innerHTML = '<button type="button" data-fa="resume">Datendatei wieder verbinden</button>';
      return;
    }
    if (!storeOk) {
      el.innerHTML =
        '⚠ Dieser Browser speichert nicht – <button type="button" id="bkTop">Backup speichern</button>';
      return;
    }
    const lb = S.lastBackup,
      old =
        FS &&
        fhState !== 'ok' &&
        S.entries.length &&
        (!lb || (S.updated > lb && Date.now() - lb > 6 * 864e5));
    el.innerHTML =
      '✓ Nur auf diesem Computer gespeichert' +
      (old ? ' <button type="button" id="bkTop">Backup speichern</button>' : '');
  }
  let pendR = false;
  root.addEventListener(
    'toggle',
    ev => {
      if (ev.target.id === 'pfDet') pfOpen = ev.target.open;
      if (ev.target.id === 'pdfDet') pdfOpen = ev.target.open;
    },
    true,
  );
  root.addEventListener('focusout', ev => {
    if (!pendR) return;
    const nx = ev.relatedTarget;
    if (nx && nx.tagName === 'BUTTON') {
      setTimeout(() => {
        if (pendR) {
          pendR = false;
          rerender();
        }
      }, 400);
      return;
    }
    pendR = false;
    rerender();
  });
  function rerender() {
    setTimeout(() => {
      const a = document.activeElement?.id;
      render();
      if (a) {
        const el = document.getElementById(a);
        el && el.focus();
      }
    }, 0);
  }
  function markDirty() {
    S.updated = Date.now();
    try {
      localStorage.setItem(KEY, JSON.stringify(S));
      storeOk = true;
    } catch (e) {
      storeOk = false;
    }
    if (fhState === 'ok') {
      clearTimeout(wT);
      wT = setTimeout(writeF, 600);
    }
    renderStatus();
  }

  /* ============================================================================================
   5. Speichern
   Datendatei „Fahrrapport-Daten.json“ über die File System Access API (Computer, Android-Edge) mit
   automatischem Speichern und Konflikterkennung; sonst Laden/Speichern von Hand (MAN).
   ============================================================================================ */

  const ORT = () => {
    try {
      return localStorage.getItem('fahrrapport-ort') || 'Cloud';
    } catch (e) {
      return 'Cloud';
    }
  };
  const mSync = () => {
    try {
      return +localStorage.getItem('fahrrapport-msync') || 0;
    } catch (e) {
      return 0;
    }
  };
  const setMSync = v => {
    try {
      localStorage.setItem('fahrrapport-msync', String(v));
    } catch (e) {}
  };
  let mPending = null;
  const FS = !!(window.showSaveFilePicker && window.showOpenFilePicker),
    MOB = /Android|iPhone|iPad|Mobile/i.test(navigator.userAgent),
    VER = '0.25 · 18.12.2026';
  const MAN = () => !FS || (MOB && fhState !== 'ok');
  let fh = null,
    fhName = '',
    fhState = 'none',
    fBase = 0,
    wT = null,
    fErr = '',
    fConf = null,
    writing = false;
  const idb = (mode, fn) =>
    new Promise((res, rej) => {
      let r;
      try {
        r = indexedDB.open('fahrrapport', 1);
      } catch (e) {
        rej(e);
        return;
      }
      r.onupgradeneeded = () => r.result.createObjectStore('kv');
      r.onsuccess = () => {
        try {
          const tx = r.result.transaction('kv', mode),
            q = fn(tx.objectStore('kv'));
          tx.oncomplete = () => res(q && q.result);
          tx.onerror = () => rej(tx.error);
        } catch (e) {
          rej(e);
        }
      };
      r.onerror = () => rej(r.error);
    });
  const hGet = () => idb('readonly', o => o.get('file')).catch(() => null);
  const hSet = h => idb('readwrite', o => (h ? o.put(h, 'file') : o.delete('file'))).catch(() => {});
  /** Geladene Daten übernehmen; der gerade angezeigte Monat bleibt. */
  const adopt = o => {
    const m = S.month;
    S = o;
    S.month = m;
    keepLocal();
  };
  const keepLocal = () => {
    try {
      localStorage.setItem(KEY, JSON.stringify(S));
    } catch (e) {}
  };
  function cutJson(t) {
    if (t[0] !== '{') return null;
    let d = 0,
      q = false,
      x = false;
    for (let i = 0; i < t.length; i++) {
      const c = t[i];
      if (q) {
        if (x) x = false;
        else if (c === '\\') x = true;
        else if (c === '"') q = false;
        continue;
      }
      if (c === '"') q = true;
      else if (c === '{') d++;
      else if (c === '}') {
        d--;
        if (!d) return t.slice(0, i + 1);
      }
    }
    return null;
  }
  function parseData(raw) {
    const t = String(raw || '')
        .replace(/^﻿/, '')
        .trim(),
      E = c => {
        const e = new Error(c);
        e.code = c;
        return e;
      };
    if (!t) throw E('empty');
    if (t[0] === '<') throw E('html');
    let o = null;
    try {
      o = JSON.parse(t);
    } catch (e) {
      const c = cutJson(t);
      if (c)
        try {
          o = JSON.parse(c);
        } catch (e2) {}
      if (!o) throw E('json');
    }
    if (!o || !Array.isArray(o.entries)) throw E('format');
    return norm(o);
  }
  const dataMsg = e =>
    ({
      empty:
        'Die Datei ist leer – vermutlich hat die Cloud-App sie noch nicht fertig heruntergeladen. Kurz warten und nochmals versuchen.',
      html: 'Das ist die Fahrrapport.html (das Tool selbst). Bitte die Datei „Fahrrapport-Daten.json“ wählen.',
      json: 'Die Datei ist beschädigt oder unvollständig. Tipp: In der Cloud eine ältere Version der Datei wiederherstellen.',
      format: 'Diese Datei enthält keine Fahrrapport-Daten. Bitte „Fahrrapport-Daten.json“ wählen.',
    })[e && e.code] || 'Die Datei konnte nicht gelesen werden.';
  async function readF() {
    const t = await (await fh.getFile()).text();
    if (!t.trim()) return null;
    return parseData(t);
  }
  async function writeF(force) {
    if (!fh || fhState !== 'ok' || writing) return;
    writing = true;
    clearTimeout(wT);
    try {
      if (!force) {
        const cur = await readF().catch(() => null);
        if (cur && cur.updated > fBase && cur.updated !== S.updated) {
          fConf = cur;
          writing = false;
          renderFile();
          renderStatus();
          return;
        }
      }
      const data = JSON.stringify(S, null, 1),
        bytes = new Blob([data]).size,
        w = await fh.createWritable({ keepExistingData: false });
      await w.write(data);
      try {
        await w.truncate(bytes);
      } catch (e) {}
      await w.close();
      try {
        const chk = await readF();
        if (!chk || chk.updated !== S.updated) throw 0;
      } catch (e) {
        fErr = 'Kontrolle nach dem Speichern fehlgeschlagen – bitte „Speichern“ von Hand nutzen';
        writing = false;
        renderStatus();
        renderFile();
        return;
      }
      fBase = S.updated;
      fErr = '';
    } catch (e) {
      if (e && e.name === 'NotAllowedError') fhState = 'need';
      else fErr = 'Speichern in ' + fhName + ' fehlgeschlagen';
    }
    writing = false;
    renderStatus();
    renderFile();
  }
  async function syncF(quiet) {
    if (!fh || fhState !== 'ok' || fConf) return;
    let cur;
    try {
      cur = await readF();
    } catch (e) {
      if (e && e.name === 'NotAllowedError') {
        fhState = 'need';
      } else fErr = fhName + ': ' + dataMsg(e);
      renderStatus();
      renderFile();
      return;
    }
    if (cur && cur.updated > S.updated) {
      adopt(cur);
      fBase = cur.updated;
      render();
      if (!quiet) toast('Neueste Daten aus ' + ORT() + ' geladen.');
      return;
    }
    fBase = cur ? cur.updated : 0;
    if (!cur || S.updated > cur.updated) await writeF(true);
    renderFile();
  }
  async function fConnect(kind) {
    try {
      const opt = {
        types: [{ description: 'Fahrrapport-Daten', accept: { 'application/json': ['.json'] } }],
      };
      const h =
        kind === 'new'
          ? await window.showSaveFilePicker(Object.assign({ suggestedName: 'Fahrrapport-Daten.json' }, opt))
          : (await window.showOpenFilePicker(opt))[0];
      if (kind === 'open' && (await h.requestPermission({ mode: 'readwrite' })) !== 'granted') {
        toast('Ohne Schreibrecht kann nicht gespeichert werden.');
        return;
      }
      fh = h;
      fhName = h.name;
      fhState = 'ok';
      fErr = '';
      fConf = null;
      await hSet(h);
      if (kind === 'new') {
        S.updated = S.updated || Date.now();
        fBase = 0;
        await writeF(true);
        toast('Datendatei angelegt: ' + fhName);
      } else {
        await syncF(true);
        toast('Verbunden mit ' + fhName);
      }
      render();
    } catch (e) {
      if (e && e.name !== 'AbortError') toast('Datei konnte nicht verbunden werden.');
    }
  }
  async function fResume() {
    if (!fh) return;
    try {
      if ((await fh.requestPermission({ mode: 'readwrite' })) === 'granted') {
        fhState = 'ok';
        await syncF();
        render();
      }
    } catch (e) {
      toast('Zugriff auf ' + fhName + ' nicht möglich.');
    }
  }
  function renderFile() {
    const c = $('#fileCard');
    if (!c) return;
    const O = esc(ORT());
    let h = `<h2>Speicherort: ${O}</h2>`;
    if (MAN() && !fConf && fhState !== 'need') {
      const ms = mSync(),
        un = S.entries.length && S.updated > ms;
      h += FS
        ? `<p><b>Automatisch speichern</b> (falls dein Handy es erlaubt): Datendatei direkt verbinden.</p><div class="fbtn" style="margin-bottom:14px"><button type="button" data-fa="open">Bestehende öffnen</button><button type="button" data-fa="new">Neue anlegen</button></div><p><b>Oder von Hand abgleichen:</b></p>`
        : `<p>Auf diesem Gerät speichert der Browser nicht automatisch in eine Datei. So bleibt trotzdem alles auf einem Stand:</p>`;
      h += `<ol><li><b>Zu Beginn:</b> „Aus ${O} laden“ und die <i>Fahrrapport-Daten.json</i> wählen.</li><li>Fahrten eintragen.</li><li><b>Am Schluss:</b> „In ${O} speichern“ und die alte Datei dort ersetzen.</li></ol>`;
      if (mPending)
        h += `<p class="warn">Die gewählte Datei ist älter als deine Einträge hier. Trotzdem laden? Deine neueren Einträge gehen dann verloren.</p><div class="fbtn"><button type="button" class="pri" data-fa="mtake">Datei trotzdem laden</button><button type="button" data-fa="mcancel">Abbrechen</button></div>`;
      else {
        h += `<p class="hint" style="margin:0 0 10px">${ms ? 'Zuletzt abgeglichen: ' + new Date(ms).toLocaleString('de-CH', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : 'Noch nicht abgeglichen.'}${un ? ' <span class="warn">Es gibt Änderungen, die noch nicht gespeichert sind.</span>' : ''}</p>
  <div class="fbtn"><label>Aus ${O} laden<input type="file" id="mLoad" accept=".json,application/json,text/plain,*/*" hidden></label><button type="button" data-fa="msave">In ${O} speichern</button></div>`;
      }
    } else if (fConf)
      h += `<p class="warn">${esc(fhName)} wurde inzwischen auf einem anderen Gerät geändert.</p><div class="fbtn"><button type="button" class="pri" data-fa="takeFile">Version aus ${O} laden</button><button type="button" data-fa="keepMine">Meine Version behalten</button></div>`;
    else if (fhState === 'ok')
      h += `<p class="ok">✓ Verbunden mit ${esc(fhName)}</p><p class="hint" style="margin:0 0 10px">Jede Änderung wird sofort in diese Datei geschrieben. Liegt sie in einem Cloud-Ordner, gleicht die Cloud-App sie mit deinen anderen Geräten ab.${fErr ? ` <span class="warn">${esc(fErr)}</span>` : ''}</p><div class="fbtn"><button type="button" data-fa="sync">Jetzt abgleichen</button><button type="button" data-fa="off">Trennen</button></div>`;
    else if (fhState === 'need')
      h += `<p>Der Browser braucht deine Erlaubnis, um wieder auf <b>${esc(fhName)}</b> zuzugreifen.</p><div class="fbtn"><button type="button" class="pri" data-fa="resume">Weiter mit ${esc(fhName)}</button><button type="button" data-fa="off">Andere Datei wählen</button></div>`;
    else
      h += `<p>Verbinde den Fahrrapport mit einer Datendatei – in einem Cloud-Ordner (kDrive, OneDrive, Google Drive …) oder lokal. Danach wird jede Änderung automatisch dort gespeichert.</p><div class="fbtn"><button type="button" class="pri" data-fa="new">Neue Datendatei anlegen</button><button type="button" data-fa="open">Bestehende öffnen</button></div>`;
    h += `<label class="f ort"><span>Name des Speicherorts (nur Anzeige, z.B. kDrive, OneDrive, Google Drive, Computer)</span><input id="ortName" value="${ORT() === 'Cloud' ? '' : O}" placeholder="Cloud" autocomplete="off"></label><p class="hint" style="margin:10px 0 0">Fahrrapport Version ${VER}</p>`;
    c.innerHTML = h;
  }
  function mApply(o) {
    adopt(o);
    setMSync(S.updated);
    mPending = null;
    render();
    toast('Daten aus ' + ORT() + ' geladen: ' + S.entries.length + ' Fahrten.');
  }
  async function mSave() {
    const json = JSON.stringify(S, null, 1),
      name = 'Fahrrapport-Daten.json';
    let shared = false;
    try {
      const f = new File([json], name, { type: 'application/json' });
      if (navigator.canShare && navigator.canShare({ files: [f] })) {
        await navigator.share({ files: [f], title: 'Fahrrapport-Daten' });
        shared = true;
      }
    } catch (e) {
      if (e && e.name === 'AbortError') return;
    }
    if (!shared) {
      if (!(await saveFile(name, json))) return;
    }
    setMSync(S.updated);
    renderStatus();
    renderFile();
    if (!shared)
      toast(
        `Im Download-Ordner gespeichert – jetzt in der ${ORT()}-App hochladen und die alte Datei ersetzen.`,
      );
  }
  document.addEventListener('change', ev => {
    const t = ev.target;
    if (t.id === 'ortName') {
      try {
        t.value.trim()
          ? localStorage.setItem('fahrrapport-ort', t.value.trim())
          : localStorage.removeItem('fahrrapport-ort');
      } catch (e) {}
      render();
      return;
    }
    if ((t.id === 'mLoad' || t.id === 'mLoad2') && t.files[0]) {
      t.files[0]
        .text()
        .then(x => {
          const o = parseData(x);
          if (S.entries.length && S.updated > mSync() && o.updated < S.updated) {
            mPending = o;
            renderFile();
          } else mApply(o);
        })
        .catch(e => toast(dataMsg(e)))
        .finally(() => {
          t.value = '';
        });
    }
  });
  document.addEventListener('click', ev => {
    const b = ev.target.closest('[data-fa]');
    if (!b) return;
    const a = b.dataset.fa;
    if (a === 'lock') {
      S.locked[S.month] = Date.now();
      openSt.clear();
      unlockAsk = false;
      markDirty();
      render();
      toast(`${mLabel(S.month)} abgeschlossen.`);
      return;
    }
    if (a === 'unlock') {
      if (!unlockAsk) {
        unlockAsk = true;
        render();
        return;
      }
      delete S.locked[S.month];
      unlockAsk = false;
      markDirty();
      render();
      toast(`${mLabel(S.month)} wieder geöffnet.`);
      return;
    }
    if (a === 'unlockno') {
      unlockAsk = false;
      render();
      return;
    }
    if (a === 'msave') mSave();
    else if (a === 'mtake' && mPending) mApply(mPending);
    else if (a === 'mcancel') {
      mPending = null;
      renderFile();
    } else if (a === 'new' || a === 'open') fConnect(a);
    else if (a === 'resume') fResume();
    else if (a === 'sync') syncF();
    else if (a === 'off') {
      fh = null;
      fhName = '';
      fhState = 'none';
      fConf = null;
      hSet(null);
      render();
    } else if (a === 'takeFile' && fConf) {
      adopt(fConf);
      fBase = S.updated;
      fConf = null;
      render();
      toast('Version aus ' + ORT() + ' geladen.');
    } else if (a === 'keepMine' && fConf) {
      fBase = fConf.updated;
      fConf = null;
      S.updated = Date.now();
      keepLocal();
      writeF(true);
    }
  });
  document.addEventListener('visibilitychange', () => {
    if (fhState !== 'ok') return;
    if (document.visibilityState === 'visible') syncF();
    else if (wT) {
      writeF();
    }
  });

  /* ============================================================================================
   6. Bedienung Fahrten
   Hinweise (toast) mit „Rückgängig“ sowie alle Klicks und Eingaben im Reiter „Fahrten“.
   ============================================================================================ */

  /**
   * Kurzer Hinweis unten am Bildschirm. Mit undo (Funktion) erscheint der Knopf „Rückgängig“,
   * der diese Funktion ausführt und danach speichert und neu anzeigt.
   */
  let tt,
    undoFn = null;
  function toast(msg, undo) {
    undoFn = typeof undo === 'function' ? undo : null;
    let t = $('#toast');
    if (!t) {
      t = document.createElement('div');
      t.id = 'toast';
      t.className = 'toast';
      t.hidden = true;
      t.setAttribute('role', 'status');
      document.body.appendChild(t);
    }
    t.innerHTML = esc(msg) + (undo ? ' <button type="button" id="undo">Rückgängig</button>' : '');
    t.hidden = false;
    clearTimeout(tt);
    tt = setTimeout(() => (t.hidden = true), undoFn || msg.length > 60 ? 7000 : 3200);
  }
  document.addEventListener('click', ev => {
    if (ev.target.id !== 'undo' || !undoFn) return;
    const fn = undoFn;
    undoFn = null;
    fn();
    markDirty();
    render();
    $('#toast').hidden = true;
  });
  const nextWork = s => {
    const d = pd(s);
    do {
      d.setDate(d.getDate() + 1);
    } while (d.getDay() % 6 === 0);
    return iso(d);
  };

  root.addEventListener('click', ev => {
    const b = ev.target.closest('button');
    if (!b) return;
    if (b.id === 'mPrev' || b.id === 'mNext') {
      S.month = shiftM(S.month, b.id === 'mPrev' ? -1 : 1);
      Q.d = todayIso.startsWith(S.month) ? todayIso : S.month + '-01';
      TQ.d = Q.d;
      keepLocal();
      render();
      return;
    }
    if (b.dataset.dd) {
      const d = pd(Q.d || todayIso);
      d.setDate(d.getDate() + +b.dataset.dd);
      Q.d = iso(d);
      if (!Q.d.startsWith(S.month)) S.month = Q.d.slice(0, 7);
      render();
      $('#qd').focus();
      return;
    }
    if (b.dataset.rhide) {
      const r = routes()[+b.dataset.rhide];
      if (!r) return;
      S.hidden.push(r.t);
      markDirty();
      render();
      toast(
        'Vorlage entfernt – deine Fahrten bleiben erhalten.',
        () => (S.hidden = S.hidden.filter(x => x !== r.t)),
      );
      return;
    }
    if (b.dataset.rall) {
      allRoutes = !allRoutes;
      render();
      return;
    }
    if (b.dataset.runhide) {
      const n = S.hidden.length;
      S.hidden = [];
      markDirty();
      render();
      toast(n + (n === 1 ? ' Vorlage' : ' Vorlagen') + ' zurückgeholt.');
      return;
    }
    if (b.dataset.route) {
      const r = routes()[+b.dataset.route];
      if (r) {
        Q.t = r.t;
        if (r.s) Q.s = r.s;
        Q.st = (r.st || []).join(', ');
        Q.km = r.km || '';
        Q.a = r.a || '';
        Q.b = r.b || '';
      }
      render();
      $('#qa1').focus();
      return;
    }
    if (b.dataset.day) {
      Q.d = b.dataset.day;
      render();
      document.getElementById('qa').scrollIntoView({ behavior: 'smooth', block: 'start' });
      $('#qt').focus({ preventScroll: true });
      return;
    }
    if (b.dataset.st) {
      openSt.has(b.dataset.st) ? openSt.delete(b.dataset.st) : openSt.add(b.dataset.st);
      render();
      const f = document.getElementById('sa-' + b.dataset.st);
      f && f.focus({ preventScroll: true });
      return;
    }
    if (b.dataset.sx || b.dataset.sdel) {
      const [id, i] = (b.dataset.sx || b.dataset.sdel).split('|'),
        e = S.entries.find(x => x.id === id);
      if (!e || !e.st[+i]) return;
      if (b.dataset.sx) {
        const x = e.st[+i];
        if (x.x) {
          x.x = false;
          x.z = true;
        } else if (x.z) {
          x.z = false;
        } else x.x = true;
      } else e.st.splice(+i, 1);
      markDirty();
      render();
      if (b.dataset.sx && e.st[+i] && e.st[+i].x) {
        const c = document.getElementById(`s-${id}-${i}-c`);
        c && !c.value && c.focus();
      }
      return;
    }
    if (b.dataset.saddb) {
      addSt(b.dataset.saddb);
      return;
    }
    if (b.dataset.copy) {
      const e = S.entries.find(x => x.id === b.dataset.copy);
      if (!e) return;
      if (isLocked(nextWork(e.d).slice(0, 7))) {
        toast(`Der ${mLabel(nextWork(e.d).slice(0, 7))} ist abgeschlossen.`);
        return;
      }
      const n = Object.assign({}, e, {
        id: uid(),
        d: nextWork(e.d),
        st: (e.st || []).filter(x => !x.z).map(x => ({ n: x.n, x: false, c: '' })),
      });
      if (CXL.includes(n.k)) setKind(n, '');
      S.entries.push(n);
      markDirty();
      render();
      toast('Kopiert auf ' + dLabel(n.d) + (n.d.startsWith(S.month) ? '' : ' (nächster Monat)'));
      return;
    }
    if (b.dataset.del) {
      const i = S.entries.findIndex(x => x.id === b.dataset.del);
      if (i < 0) return;
      const gone = S.entries.splice(i, 1)[0];
      markDirty();
      render();
      toast('Fahrt gelöscht.', () => S.entries.push(gone));
      return;
    }
    if (b.dataset.fmt) {
      S.fmt = b.dataset.fmt;
      markDirty();
      render();
      return;
    }
    if (b.dataset.pdfk) {
      const r = bySchool(monthEntries())[+b.dataset.pdfk];
      if (r) pdfK(r.s);
      return;
    }
    if (b.id === 'pdfAll') {
      (async () => {
        for (const r of bySchool(monthEntries())) {
          await pdfK(r.s);
          await new Promise(z => setTimeout(z, 700));
        }
      })();
      return;
    }
    if (b.id === 'pdfZ') return pdfZ();
    if (b.id === 'bkSave' || b.id === 'bkTop') {
      S.lastBackup = Date.now();
      saveFile(`Fahrrapport-Backup_${todayIso}.json`, JSON.stringify(S, null, 1));
      keepLocal();
      renderStatus();
      return;
    }
  });
  root.addEventListener('input', ev => {
    const t = ev.target,
      map = { qd: 'd', qt: 't', qs: 's', qst: 'st', qkind: 'k', qch: 'ch', qk: 'km', qa1: 'a', qb1: 'b' };
    if (map[t.id]) Q[map[t.id]] = t.value;
    if (t.id === 'qt') {
      const r = routes().find(r => r.t === t.value);
      if (r) {
        if (!$('#qs').value && r.s) $('#qs').value = Q.s = r.s;
        if (!$('#qst').value && r.st && r.st.length) $('#qst').value = Q.st = r.st.join(', ');
        if (!$('#qk').value) $('#qk').value = Q.km = r.km || '';
        if (!$('#qa1').value) $('#qa1').value = Q.a = r.a || '';
        if (!$('#qb1').value) $('#qb1').value = Q.b = r.b || '';
      }
    }
  });
  root.addEventListener('change', ev => {
    const t = ev.target;
    if (t.id === 'qd') {
      if (Q.d && !Q.d.startsWith(S.month)) S.month = Q.d.slice(0, 7);
      pendR = true;
      return;
    }
    if (t.id === 'qkind') {
      Q.k = t.value;
      rerender();
      return;
    }
    if (t.dataset.f === 'k') {
      const e = S.entries.find(x => x.id === t.dataset.id);
      if (!e) return;
      setKind(e, t.value);
      markDirty();
      rerender();
      return;
    }
    if (t.dataset.f) {
      const e = S.entries.find(x => x.id === t.dataset.id);
      if (!e) return;
      e[t.dataset.f] = t.dataset.f === 's' ? t.value.trim() : t.value;
      markDirty();
      const r = t.closest('.row'),
        d = r && r.querySelector('.dur');
      if (d) {
        const m = dur(e);
        d.textContent = m ? hm(m) : '–';
      }
      pendR = true;
      return;
    }
    if (t.dataset.sf) {
      const e = S.entries.find(x => x.id === t.dataset.sid),
        x = e && e.st[+t.dataset.si];
      if (!x) return;
      x[t.dataset.sf] = t.value.trim();
      if (t.dataset.sf === 'a2') {
        if (x.a2 === '0') {
          x.x = true;
          x.a2 = '';
        } else if (x.a2 !== '' && +x.a2 >= stCnt(x)) x.a2 = '';
      }
      markDirty();
      rerender();
      return;
    }
    if (t.dataset.p) {
      S.profil[t.dataset.p] = t.value.trim();
      S.profil.wohnort = wohnort();
      pendR = true;
      markDirty();
      return;
    }
    if (t.id === 'bkLoad' && t.files[0]) {
      t.files[0]
        .text()
        .then(x => {
          S = parseData(x);
          markDirty();
          render();
          toast('Backup geladen: ' + S.entries.length + ' Fahrten.');
        })
        .catch(e => toast(dataMsg(e)))
        .finally(() => {
          t.value = '';
        });
    }
  });
  function addSt(id) {
    const inp = document.getElementById('sa-' + id),
      e = S.entries.find(x => x.id === id);
    if (!inp || !e) return;
    const add = stOf(inp.value);
    if (!add.length) {
      inp.focus();
      return;
    }
    e.st.push(...add);
    markDirty();
    render();
    const n = document.getElementById('sa-' + id);
    n && n.focus();
  }
  root.addEventListener('keydown', ev => {
    const t = ev.target;
    if (ev.key === 'Enter' && t.dataset && t.dataset.sadd) {
      ev.preventDefault();
      addSt(t.dataset.sadd);
    }
  });
  root.addEventListener('submit', ev => {
    ev.preventDefault();
    if (ev.target.id === 'tq') {
      tankSubmit();
      return;
    }
    const er = $('#qerr');
    if (!Q.d) {
      er.textContent = 'Bitte ein Datum wählen.';
      return;
    }
    if (isLocked(Q.d.slice(0, 7))) {
      er.textContent = `Der ${mLabel(Q.d.slice(0, 7))} ist abgeschlossen. Zum Ändern unter „Monat abschliessen“ wieder öffnen.`;
      return;
    }
    if (Q.k !== 'schulfrei') {
      if (!Q.a) {
        er.textContent = CXL.includes(Q.k)
          ? 'Bitte die Zeit der Tour angeben (Von).'
          : 'Bitte Von- und Bis-Zeit angeben.';
        $('#qa1').focus();
        return;
      }
      if (!Q.b && !CXL.includes(Q.k)) {
        er.textContent = 'Bitte Von- und Bis-Zeit angeben.';
        $('#qb1').focus();
        return;
      }
    }
    if (S.hidden.includes(Q.t.trim())) S.hidden = S.hidden.filter(x => x !== Q.t.trim());
    {
      const ne = {
        id: uid(),
        d: Q.d,
        t: Q.t.trim(),
        s: Q.s.trim(),
        st: stOf(Q.st),
        km: Q.km.trim(),
        a: Q.a,
        b: Q.b || Q.a,
        k: '',
      };
      if (Q.k === 'tour') ne.ch = Q.ch.trim();
      setKind(ne, Q.k);
      S.entries.push(ne);
    }
    S.month = Q.d.slice(0, 7);
    Q.t = '';
    Q.st = '';
    Q.km = '';
    Q.k = '';
    Q.ch = '';
    Q.a = '';
    Q.b = '';
    markDirty();
    render();
    $('#qt').focus();
    toast('Eingetragen.');
  });

  /* ============================================================================================
   7. Reiter „Tanken“
   Ein Eintrag pro Tankstopp, Wäsche oder Privatfahrt: {d, km Km-Stand, l Liter, w Waschanlage,
   p Preis, pk Privat-Km, b Bemerkung}. Gefahrene km = Km-Stand minus vorheriger Km-Stand; der
   Übertrag vom Vormonat kommt automatisch oder aus S.tankStart.
   ============================================================================================ */

  let TAB = 'f';
  try {
    TAB = localStorage.getItem(KEY + '-tab') === 't' ? 't' : 'f';
  } catch (e) {}
  const TQ = { d: '', km: '', l: '', w: '', p: '', pk: '', b: '' };
  const tankM = m =>
    (S.tank || [])
      .filter(t => t.d.startsWith(m))
      .sort((a, b) => a.d.localeCompare(b.d) || String(a.id).localeCompare(String(b.id)));
  function tankStartAuto(m) {
    const p = (S.tank || [])
      .filter(t => t.d < m + '-01' && num(t.km) > 0)
      .sort((a, b) => a.d.localeCompare(b.d) || String(a.id).localeCompare(String(b.id)))
      .pop();
    return p ? num(p.km) : null;
  }
  function tankStart(m) {
    const v = (S.tankStart || {})[m];
    return v != null && String(v).trim() !== '' ? num(v) : tankStartAuto(m);
  }
  function tankCalc(m) {
    let prev = tankStart(m);
    return tankM(m).map(t => {
      const km = num(t.km),
        l = num(t.l);
      let dr = null;
      if (km > 0) {
        if (prev != null) dr = Math.round((km - prev) * 10) / 10;
        prev = km;
      }
      return { t, dr, vb: dr > 0 && l > 0 ? (l * 100) / dr : null };
    });
  }
  function tankSum(m) {
    const R = tankCalc(m),
      o = { n: R.length, l: 0, dr: 0, lv: 0, pk: 0, p: 0, wn: 0, last: null };
    R.forEach(x => {
      const l = num(x.t.l);
      o.l += l;
      if (x.dr > 0) {
        o.dr += x.dr;
        if (l > 0) o.lv += l;
      }
      o.pk += num(x.t.pk);
      o.p += num(x.t.p);
      if ((x.t.w || '').trim() || num(x.t.p)) o.wn++;
      if (num(x.t.km) > 0) o.last = num(x.t.km);
    });
    o.vb = o.dr > 0 && o.lv > 0 ? (o.lv * 100) / o.dr : null;
    if (o.last == null) o.last = tankStart(m);
    return o;
  }
  const fl = n => (Math.round(n * 100) / 100).toFixed(2),
    fkm0 = n => Math.round(n).toLocaleString('de-CH');
  function tankChecks(m) {
    const out = [],
      R = tankCalc(m);
    if (!R.length) return out;
    if (tankStart(m) == null && R.some(x => num(x.t.km) > 0))
      out.push('Tank-Rapport: Übertrag Km-Stand vom Vormonat fehlt');
    R.forEach(x => {
      const L = 'Tanken ' + dLabel(x.t.d),
        t = x.t;
      if (num(t.l) > 0 && !(num(t.km) > 0)) out.push(`${L}: Km-Stand fehlt`);
      if (x.dr != null && x.dr <= 0) out.push(`${L}: Km-Stand ist nicht höher als der vorherige`);
      if (x.vb != null && (x.vb < 3 || x.vb > 25))
        out.push(`${L}: Verbrauch ${fl(x.vb)} l/100 km – Km-Stand und Liter prüfen`);
      if ((t.w || '').trim() && !num(t.p)) out.push(`${L}: Preis der Wäsche fehlt`);
      if (num(t.pk) > 0 && !(t.b || '').trim()) out.push(`${L}: Bemerkung zu den Privat-Km fehlt`);
    });
    return out;
  }
  const washNames = () => [...new Set((S.tank || []).map(t => (t.w || '').trim()).filter(Boolean))];
  function tankHead() {
    const o = tankSum(S.month);
    return `<div class="big"><span class="bignum">${fl(o.l)}</span><span class="unit">Liter getankt</span></div>
 <dl class="kpis"><div><dt>Gefahrene km</dt><dd>${fkm0(o.dr)}</dd></div><div><dt>Ø Verbrauch</dt><dd>${o.vb != null ? fl(o.vb) : '–'}</dd></div><div><dt>Privat-Km</dt><dd>${fkm(o.pk)}</dd></div><div><dt>Einträge</dt><dd>${o.n}</dd></div></dl>`;
  }
  function tankLeft(LK) {
    if (!TQ.d || !TQ.d.startsWith(S.month)) TQ.d = todayIso.startsWith(S.month) ? todayIso : S.month + '-01';
    const R = tankCalc(S.month),
      wl = washNames();
    const inp = (id, k, lab, extra) =>
      `<label class="f ${k}"><span>${lab}</span><input id="${id}" value="${esc(TQ[k])}" autocomplete="off" ${extra || ''}></label>`;
    const rowT = x => {
      const t = x.t,
        id = esc(t.id),
        f = (k, lab, extra) =>
          `<label class="tl tl-${k}"><span>${lab}</span><input id="t-${id}-${k}" data-tid="${id}" data-tf="${k}" value="${esc(t[k] ?? '')}" ${extra || ''}></label>`;
      const bad = x.dr != null && x.dr <= 0;
      return `<div class="trow"><label class="tl tl-d"><span>Datum</span><input type="date" id="t-${id}-d" data-tid="${id}" data-tf="d" value="${esc(t.d)}"></label>${f('km', 'Km-Stand', 'inputmode="numeric"')}${f('l', 'Liter', 'inputmode="decimal"')}
  <div class="tcalc${bad ? ' bad' : ''}"><span>${x.dr != null ? fkm0(x.dr) + ' km gefahren' : num(t.km) > 0 ? 'gefahrene km: Übertrag fehlt' : ''}</span><b>${x.vb != null ? fl(x.vb) + ' l/100 km' : ''}</b></div>
  <button type="button" class="ib del" data-tdel="${id}" title="Löschen" aria-label="Eintrag löschen">${ICO.del}</button>
  ${f('w', 'Waschanlage', 'list="washes"')}${f('p', 'Preis CHF', 'inputmode="decimal"')}${f('pk', 'Privat-Km', 'inputmode="decimal"')}${f('b', 'Bemerkung')}</div>`;
    };
    return `<form id="tq" class="card" novalidate><h2>Tanken, Waschen, Privat-Km eintragen</h2><p class="hint">Nur ausfüllen, was an diesem Tag anfällt – beim Tanken genügen Km-Stand und Liter. Gefahrene km und Verbrauch rechnet das Tool aus.</p><div class="qrow">
  <label class="f date"><span>Datum</span><span class="dwrap"><button type="button" data-tdd="-1" aria-label="Tag zurück">‹</button><input type="date" id="td" value="${esc(TQ.d)}"><button type="button" data-tdd="1" aria-label="Tag vor">›</button></span></label>
  <fieldset class="tg"><legend>Tanken (COOP)</legend>${inp('tkm', 'km', 'Km-Stand', 'inputmode="numeric" placeholder="z.B. 84 512"')}${inp('tl', 'l', 'Liter', 'inputmode="decimal" placeholder="z.B. 42.35"')}</fieldset>
  <fieldset class="tg"><legend>Waschen</legend>${inp('tw', 'w', 'Waschanlage', 'list="washes" placeholder="z.B. Softcar"')}${inp('tp', 'p', 'Preis CHF', 'inputmode="decimal" placeholder="z.B. 12.00"')}</fieldset>
  <fieldset class="tg"><legend>Privatkilometer</legend>${inp('tpk', 'pk', 'Privat-Km', 'inputmode="decimal"')}${inp('tb', 'b', 'Bemerkung', 'placeholder="z.B. Arzttermin"')}</fieldset>
  <button class="btn pri" type="submit">+ Eintragen</button></div><p class="err" id="terr"></p><datalist id="washes">${wl.map(w => `<option value="${esc(w)}">`).join('')}</datalist></form>
 <div class="sheet"><fieldset class="lockfs"${LK ? ' disabled' : ''}>${R.length ? R.map(rowT).join('') : `<div class="empty">Noch keine Tank-Einträge im ${mLabel(S.month)}.<br>Beim nächsten Tanken oben Km-Stand und Liter eintragen.</div>`}</fieldset></div>`;
  }
  function tankAside(LK) {
    const o = tankSum(S.month),
      auto = tankStartAuto(S.month),
      v = (S.tankStart || {})[S.month];
    return `<section class="card"><h2>Tank-Übersicht</h2><fieldset class="lockfs"${LK ? ' disabled' : ''}><label class="f"><span>Übertrag Km-Stand beim Tanken vom Vormonat</span><input id="tstart" inputmode="numeric" value="${esc(v ?? '')}" placeholder="${auto != null ? fkm0(auto) + ' (automatisch)' : 'einmal eintragen'}"></label></fieldset>
 <p class="hint" style="margin:6px 0 12px">${auto != null ? 'Kommt automatisch vom letzten Tanken im Vormonat. Nur eintragen, wenn es abweicht.' : 'Beim ersten Monat den Km-Stand vom letzten Tanken eintragen – danach übernimmt das Tool ihn selbst.'}</p>
 <dl class="tsum"><div><dt>Aktueller Km-Stand</dt><dd>${o.last != null ? fkm0(o.last) : '–'}</dd></div><div><dt>Gefahrene km</dt><dd>${fkm0(o.dr)}</dd></div><div><dt>Liter getankt</dt><dd>${fl(o.l)}</dd></div><div><dt>Ø Verbrauch</dt><dd>${o.vb != null ? fl(o.vb) + ' l/100 km' : '–'}</dd></div><div><dt>Wäschen</dt><dd>${o.wn}${o.p ? ' · CHF ' + fl(o.p) : ''}</dd></div><div><dt>Privat-Km</dt><dd>${fkm(o.pk)}</dd></div></dl></section>`;
  }
  function tankSubmit() {
    const er = $('#terr');
    er.textContent = '';
    if (!TQ.d) {
      er.textContent = 'Bitte ein Datum wählen.';
      return;
    }
    if (isLocked(TQ.d.slice(0, 7))) {
      er.textContent = `Der ${mLabel(TQ.d.slice(0, 7))} ist abgeschlossen. Zum Ändern unter „Monat abschliessen“ wieder öffnen.`;
      return;
    }
    const v = {};
    ['km', 'l', 'w', 'p', 'pk', 'b'].forEach(k => (v[k] = String(TQ[k] || '').trim()));
    v.km = v.km.replace(/[\s'’]/g, '');
    if (!v.km && !v.l && !v.w && !v.p && !v.pk && !v.b) {
      er.textContent = 'Bitte mindestens ein Feld ausfüllen.';
      $('#tkm').focus();
      return;
    }
    if (v.l && !v.km) {
      er.textContent = 'Beim Tanken bitte auch den Km-Stand eintragen.';
      $('#tkm').focus();
      return;
    }
    for (const [k, l] of [
      ['km', 'Km-Stand'],
      ['l', 'Liter'],
      ['p', 'Preis'],
      ['pk', 'Privat-Km'],
    ])
      if (v[k] && !/^\d+([.,]\d+)?$/.test(v[k])) {
        er.textContent = `${l}: bitte nur eine Zahl eintragen.`;
        $({ km: '#tkm', l: '#tl', p: '#tp', pk: '#tpk' }[k]).focus();
        return;
      }
    ['l', 'p', 'pk'].forEach(k => (v[k] = v[k].replace(',', '.')));
    if (!Array.isArray(S.tank)) S.tank = [];
    S.tank.push(Object.assign({ id: uid(), d: TQ.d }, v));
    S.month = TQ.d.slice(0, 7);
    ['km', 'l', 'w', 'p', 'pk', 'b'].forEach(k => (TQ[k] = ''));
    markDirty();
    render();
    $('#tkm').focus();
    toast('Eingetragen.');
  }
  root.addEventListener('click', ev => {
    const b = ev.target.closest('button');
    if (!b) return;
    if (b.dataset.tab) {
      TAB = b.dataset.tab;
      try {
        localStorage.setItem(KEY + '-tab', TAB);
      } catch (e) {}
      render();
      return;
    }
    if (b.dataset.tdd) {
      const d = pd(TQ.d || todayIso);
      d.setDate(d.getDate() + +b.dataset.tdd);
      TQ.d = iso(d);
      if (!TQ.d.startsWith(S.month)) S.month = TQ.d.slice(0, 7);
      render();
      $('#td').focus();
      return;
    }
    if (b.dataset.tdel) {
      const i = S.tank.findIndex(x => x.id === b.dataset.tdel);
      if (i < 0) return;
      const gone = S.tank.splice(i, 1)[0];
      markDirty();
      render();
      toast('Tank-Eintrag gelöscht.', () => S.tank.push(gone));
      return;
    }
  });
  root.addEventListener('input', ev => {
    const t = ev.target,
      m = { td: 'd', tkm: 'km', tl: 'l', tw: 'w', tp: 'p', tpk: 'pk', tb: 'b' };
    if (m[t.id]) TQ[m[t.id]] = t.value;
  });
  root.addEventListener('change', ev => {
    const t = ev.target;
    if (t.id === 'td') {
      if (TQ.d && !TQ.d.startsWith(S.month)) S.month = TQ.d.slice(0, 7);
      pendR = true;
      return;
    }
    if (t.id === 'tstart') {
      const v = t.value.replace(/[\s'’]/g, '');
      if (v) S.tankStart[S.month] = v;
      else delete S.tankStart[S.month];
      markDirty();
      pendR = true;
      return;
    }
    if (t.dataset.tf) {
      const e = S.tank.find(x => x.id === t.dataset.tid);
      if (!e) return;
      let v = t.value.trim();
      if (t.dataset.tf === 'km') v = v.replace(/[\s'’]/g, '');
      if (['l', 'p', 'pk'].includes(t.dataset.tf)) v = v.replace(',', '.');
      if (t.dataset.tf === 'd') {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) return;
        if (isLocked(v.slice(0, 7))) {
          toast(`Der ${mLabel(v.slice(0, 7))} ist abgeschlossen.`);
          t.value = e.d;
          return;
        }
        e.d = v;
        markDirty();
        if (!v.startsWith(S.month)) toast('Eintrag verschoben in den ' + mLabel(v.slice(0, 7)) + '.');
        rerender();
        return;
      }
      e[t.dataset.tf] = v;
      markDirty();
      pendR = true;
    }
  });

  /* ============================================================================================
   8. PDF-Rapporte
   Download-Helfer, Rapport als PDF pro Schule (pdfK) und Rapport-Blatt Zwischenverdienst (pdfZ).
   ============================================================================================ */

  async function saveFile(name, data) {
    try {
      const blob = data instanceof Blob ? data : new Blob([data], { type: 'application/json' });
      const u = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = u;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(u), 4000);
      toast('Heruntergeladen: ' + name);
      return true;
    } catch (e) {
      toast('Download fehlgeschlagen.');
      return false;
    }
  }
  function newPdf() {
    if (!window.jspdf) {
      toast(LIBMSG('jspdf.umd.min.js'));
      return null;
    }
    return new window.jspdf.jsPDF({ unit: 'mm', format: 'a4' });
  }
  const fullName = () => [S.profil.vorname, S.profil.name].filter(Boolean).join(' ');

  function pdfK(school) {
    school = school || '';
    const doc = newPdf();
    if (!doc) return;
    const B = [28, 100, 212],
      ST = [220, 233, 250],
      INK = [20, 30, 50],
      RED = [190, 30, 45],
      X = 15,
      cw = [20, 86, 16, 36, 22],
      xs = [X];
    cw.forEach(w => xs.push(xs[xs.length - 1] + w));
    const es = monthEntries().filter(e => (e.s || '').trim() === school),
      tot = es.reduce((s, e) => s + dur(e), 0),
      km = es.reduce((s, e) => s + num(e.km), 0);
    const PW = cw[1] - 4,
      AV = 18 * 12,
      LH = { 9.5: 4.3, 8.5: 3.9, 8: 3.6 };
    const font = (st, fs) => {
      doc.setFont('helvetica', st);
      doc.setFontSize(fs);
    };
    const KC = {
      tour: [0, 112, 192],
      extra: [0, 176, 80],
      divers: [112, 48, 160],
      ausgefallen: RED,
      anderer: RED,
      schulfrei: RED,
    };
    const KL = {
      tour: e => 'TOUR ' + (e.ch || '').toUpperCase() + ':',
      extra: () => 'EXTRAFAHRT:',
      divers: () => 'DIVERSE FAHRT (nicht verrechnet):',
      ausgefallen: () => 'AUSGEFALLEN',
      anderer: () => 'ANDERER GEF.',
      schulfrei: () => 'SCHULFREI',
    };
    function lay(e) {
      const L = [],
        kc = KC[e.k];
      if (e.k) {
        font('bold', 9);
        L.push({ fs: 8.5, segs: [{ t: KL[e.k](e), f: 'bold', c: kc }] });
      }
      if (e.k !== 'schulfrei' && (e.t || !(e.st || []).length)) {
        font('normal', 9.5);
        doc
          .splitTextToSize(e.t || '', PW)
          .forEach(l => L.push({ fs: 9.5, segs: [{ t: l, f: 'normal', c: kc }] }));
      }
      const st = e.st || [];
      if (st.length) {
        font('normal', 8.5);
        let cur = [],
          w = 0;
        const hx = h =>
          h && h.length === 8
            ? [parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16), parseInt(h.slice(6, 8), 16)]
            : h;
        st.forEach((x, i) => {
          const sep = i ? ' – ' : '',
            nm = stText(x),
            ws = doc.getTextWidth(sep),
            wn = doc.getTextWidth(nm),
            rs = stRuns(x, kc || null, 'FFFF0000', 'FF0070C0');
          if (cur.length && w + ws + wn > PW) {
            L.push({ fs: 8.5, segs: cur });
            cur = [];
            w = 0;
          }
          if (cur.length) {
            cur.push({ t: sep, f: 'normal', c: kc });
            w += ws;
          }
          rs.forEach(r => cur.push({ t: r.t, f: 'normal', c: hx(r.col) || kc }));
          w += wn;
        });
        if (cur.length) L.push({ fs: 8.5, segs: cur });
        font('italic', 8);
        st.forEach(x => {
          if (!x.x && !x.c) return;
          const txt = (x.x ? 'Ausgefallen: ' : '') + x.n + (x.c ? ' – ' + x.c : '');
          doc
            .splitTextToSize(txt, PW)
            .forEach(l => L.push({ fs: 8, segs: [{ t: l, f: 'italic', red: x.x }] }));
        });
      }
      const h = L.reduce((a, l) => a + LH[l.fs], 0) + 3.6;
      return { L, rh: Math.max(12, Math.ceil(h)) };
    }
    const pages = [];
    let cur = [],
      hh = 0;
    es.forEach(e => {
      const r = lay(e);
      r.e = e;
      if (cur.length && hh + r.rh > AV) {
        pages.push(cur);
        cur = [];
        hh = 0;
      }
      cur.push(r);
      hh += r.rh;
    });
    pages.push(cur);
    const P = S.profil,
      nm = [fullName(), wohnort()].filter(Boolean).join(', ');
    pages.forEach((rows, p) => {
      if (p) doc.addPage();
      const last = p === pages.length - 1;
      doc.setDrawColor(...B);
      doc.setLineWidth(0.35);
      const lab = (t, x, y) => {
        doc.setTextColor(...B);
        font('bold', 10.5);
        doc.text(t, x, y);
      };
      const val = (t, x, y) => {
        doc.setTextColor(...INK);
        font('normal', 11);
        doc.text(t || '', x, y);
      };
      lab('Name+Wohnort:', X, 22);
      val(nm, X + 30, 21.5);
      doc.line(X + 29, 23, X + 112, 23);
      lab('Monat+Jahr:', X, 33);
      val(mLabel(S.month), X + 25, 32.5);
      doc.line(X + 24, 34, X + 70, 34);
      lab('Auto Nr.:', X + 74, 33);
      val(P.auto, X + 92, 32.5);
      doc.line(X + 91, 34, X + 112, 34);
      doc.setFillColor(...ST);
      doc.setLineWidth(0.6);
      doc.rect(X + 116, 14, 64, 24, 'FD');
      doc.setTextColor(...B);
      font('bolditalic', 12.5);
      {
        const tt = ((S.profil.firma || '').trim() ? S.profil.firma.trim() + ' - ' : '') + 'RAPPORT';
        let fs = 12.5;
        while (doc.getTextWidth(tt) > 60 && fs > 7) {
          fs -= 0.5;
          doc.setFontSize(fs);
        }
        doc.text(tt, X + 119, 21);
      }
      font('italic', 9);
      doc.text('Schule:', X + 119, 27);
      val(doc.splitTextToSize(school, 58)[0] || '', X + 119, 34);
      if (pages.length > 1) {
        doc.setTextColor(...B);
        font('normal', 8);
        doc.text(`Seite ${p + 1}/${pages.length}`, X + 180, 42, { align: 'right' });
      }
      const T = 44,
        H = 7,
        F = T + H + AV;
      doc.setLineWidth(0.4);
      doc.rect(X, T, 180, H + AV + 10);
      doc.setTextColor(...B);
      font('bold', 9);
      ['Tag/Dat.', 'Transport', 'km', 'Arbeitszeit', 'Std./Min.'].forEach((h, i) =>
        doc.text(h, xs[i] + 1.5, T + 5),
      );
      doc.line(X, T + H, X + 180, T + H);
      let y = T + H;
      rows.forEach(({ e, L, rh }) => {
        if (rh === 12) {
          doc.setFillColor(...ST);
          doc.rect(xs[1] + 0.4, y + 6.6, cw[1] - 0.8, 5, 'F');
        }
        let by = y + 4.3;
        L.forEach(l => {
          let x = xs[1] + 2;
          l.segs.forEach(g => {
            font(g.f, l.fs);
            doc.setTextColor(...(g.x || g.red ? RED : g.c || INK));
            if (g.t) doc.text(g.t, x, by);
            const w = doc.getTextWidth(g.t);
            x += w;
          });
          by += LH[l.fs];
        });
        const m = dur(e);
        doc.setTextColor(...INK);
        font('normal', 9.5);
        doc.text(dLabel(e.d), xs[0] + 1.5, y + 7.3);
        if (e.km) doc.text(String(e.km), xs[3] - 2, y + 7.3, { align: 'right' });
        if (e.a || e.b)
          doc.text(`${e.a || ''} – ${e.b || ''}`, xs[3] + cw[3] / 2, y + 7.3, { align: 'center' });
        font('bold', 9.5);
        doc.text(m ? hm(m) : '', xs[5] - 2.5, y + 7.3, { align: 'right' });
        y += rh;
        doc.setLineWidth(0.35);
        doc.line(X, y, X + 180, y);
      });
      while (y + 12 <= F + 0.01) {
        doc.setFillColor(...ST);
        doc.rect(xs[1] + 0.4, y + 6.6, cw[1] - 0.8, 5, 'F');
        y += 12;
        doc.line(X, y, X + 180, y);
      }
      doc.setLineWidth(0.35);
      cw.slice(0, -1).forEach((w, i) => doc.line(xs[i + 1], T, xs[i + 1], i === 2 ? F + 10 : F));
      doc.line(xs[1], F, xs[1], F + 10);
      doc.setLineWidth(0.6);
      doc.line(X, F, X + 180, F);
      if (last) {
        doc.setTextColor(...B);
        font('bold', 11);
        doc.text('TOTAL STUNDEN:', xs[2] - 4, F + 6.6, { align: 'right' });
        font('italic', 9);
        doc.text('in Dezimal:', xs[2] + 2, F + 6.6);
        doc.setTextColor(...INK);
        font('bold', 11);
        doc.text(dz(tot), xs[4] - 2.5, F + 6.6, { align: 'right' });
        doc.setFillColor(...ST);
        doc.rect(xs[4] + 0.4, F + 0.4, cw[4] - 0.8, 9.2, 'F');
        doc.text(hm(tot), xs[5] - 2.5, F + 6.6, { align: 'right' });
        const nx = es.reduce((a, e) => a + (e.st || []).filter(x => x.x).length, 0);
        font('normal', 9);
        doc.setTextColor(...B);
        doc.text(
          `Total km: ${fkm(km)}  ·  Fahrten: ${es.length}${nx ? `  ·  Ausgefallene Stationen: ${nx}` : ''}`,
          X,
          F + 16,
        );
      } else {
        doc.setTextColor(...B);
        font('italic', 9);
        doc.text('Fortsetzung auf der nächsten Seite', xs[2] - 4, F + 6.6, { align: 'right' });
      }
      doc.setLineWidth(0.35);
      doc.line(xs[4], F, xs[4], F + 10);
    });
    return saveFile(`Rapport_${S.month}_${slug(school)}.pdf`, doc.output('blob'));
  }

  function pdfZ() {
    const doc = newPdf();
    if (!doc) return;
    const X = 15,
      days = byDay(monthEntries()),
      n = dim(S.month),
      tot = Object.values(days).reduce((a, b) => a + b, 0);
    doc.setTextColor(25, 25, 25);
    doc.setDrawColor(40, 40, 40);
    doc.setLineWidth(0.3);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(17);
    doc.text('Rapport-Blatt für Zwischenverdienst', X, 30);
    doc.text('(Jeden Monat abgeben!)', X, 38);
    const box = (x, y, l, v) => {
      doc.rect(x, y, 90, 13);
      doc.setFontSize(9);
      doc.setFont('helvetica', 'normal');
      doc.text(l, x + 1.5, y + 4);
      doc.setFontSize(12);
      doc.text(v || '', x + 3, y + 10.5);
    };
    box(X, 50, 'Name', S.profil.name);
    box(X + 90, 50, 'Vorname', S.profil.vorname);
    box(X, 63, 'Monat', mLabel(S.month));
    box(X + 90, 63, '', '');
    const T = 88,
      rh = 10,
      tw = 12,
      sw = 78;
    doc.setFontSize(10);
    [X, X + 90].forEach(x => {
      doc.rect(x, T, tw, 7);
      doc.rect(x + tw, T, sw, 7);
      doc.text('Tag', x + 1.5, T + 5);
      doc.text('Total gearbeitete Stunden', x + tw + 2, T + 5);
    });
    for (let i = 0; i < 16; i++)
      [0, 1].forEach(c => {
        const d = c ? i + 17 : i + 1,
          x = X + c * 90,
          y = T + 7 + i * rh;
        doc.rect(x, y, tw, rh);
        doc.rect(x + tw, y, sw, rh);
        if (d > 31) return;
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(10);
        doc.text(String(d), x + 1.5, y + 4.5);
        const m = d <= n ? days[`${S.month}-${p2(d)}`] : 0;
        if (m) {
          doc.setFontSize(12);
          doc.text(S.fmt === 'dez' ? dz(m) : hm(m) + ' h', x + tw + 4, y + 7);
        }
      });
    const y = T + 7 + 16 * rh + 3;
    doc.rect(X + 90, y, 90, 7);
    doc.rect(X + 90, y + 7, 90, 11);
    doc.setFontSize(10);
    doc.text('Total gearbeitete Stunden im Monat', X + 92, y + 5);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(13);
    doc.text(S.fmt === 'dez' ? dz(tot) : hm(tot) + ' h', X + 94, y + 14.5);
    saveFile(`Zwischenverdienst_${S.month}.pdf`, doc.output('blob'));
  }

  /* ============================================================================================
   9. Excel
   Die Vorlage des Arbeitgebers wird als ZIP geöffnet und nur in den nötigen Zellen des XML
   geändert – Formate, Formeln und Schutz bleiben erhalten. Excel rechnet beim Öffnen neu.
   Schulblatt: 6 Wochenblöcke à 12 Spalten, pro Werktag 9 Zeilen, 4 Fahrten à 2 Zeilen
   (B Text, I km, J von, K bis). Weitere Fahrten → „Wochenende & Ergänzungen“.
   ============================================================================================ */

  const XNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  /**
   * Art eines Blatts der Vorlage anhand seines Namens (gross/klein egal, auch ältere Vorlagen):
   * 'total', 'regeln', 'strichli' (früher „Kinderliste“), 'tank', 'wochenende', 'liste' (Kontroll-Liste
   * des Tools) oder '' für ein Schulblatt.
   */
  const xKind = name => {
    const n = String(name || '')
      .trim()
      .toLowerCase();
    if (n === 'total' || n === 'regeln') return n;
    if (n === 'kinderliste' || n.startsWith('strichli')) return 'strichli';
    if (n.startsWith('tank')) return 'tank';
    if (n.startsWith('wochenende')) return 'wochenende';
    if (n === 'fahrten-liste' || n === 'kontroll-liste') return 'liste';
    return '';
  };
  const xSpecial = name => xKind(name) !== '';
  /** Erstes Blatt einer Art, in der geöffneten Mappe (X.sheets) oder in xTpl.meta. */
  const xFind = (list, kind) => list.find(s => xKind(s.name) === kind);
  let xTpl = null,
    xWarn = [],
    xBusy = false,
    xFonts = { fonts: [], xfs: [] };
  const colN = c => {
    let n = 0;
    for (const ch of c) n = n * 26 + ch.charCodeAt(0) - 64;
    return n;
  };
  const colL = n => {
    let t = '';
    while (n > 0) {
      const m = (n - 1) % 26;
      t = String.fromCharCode(65 + m) + t;
      n = Math.floor((n - 1) / 26);
    }
    return t;
  };
  const xSerial = (y, m, d) => (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5;
  async function xOpen(buf) {
    if (!window.JSZip) throw new LibError('jszip.min.js');
    const zip = await JSZip.loadAsync(buf),
      P = new DOMParser(),
      rd = async p => {
        const f = zip.file(p);
        return f ? P.parseFromString(await f.async('string'), 'application/xml') : null;
      };
    const wb = await rd('xl/workbook.xml'),
      rels = await rd('xl/_rels/workbook.xml.rels');
    if (!wb || !rels) throw new Error('keine Excel-Datei');
    const rmap = {};
    [...rels.getElementsByTagName('Relationship')].forEach(
      r => (rmap[r.getAttribute('Id')] = r.getAttribute('Target')),
    );
    const sd = await rd('xl/sharedStrings.xml'),
      sst = sd
        ? [...sd.getElementsByTagNameNS(XNS, 'si')].map(si =>
            [...si.getElementsByTagNameNS(XNS, 't')].map(t => t.textContent).join(''),
          )
        : [];
    const sheets = [...wb.getElementsByTagNameNS(XNS, 'sheet')].map(x => {
      let t = rmap[x.getAttributeNS(RNS, 'id')] || '';
      t = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      return { name: x.getAttribute('name'), path: t };
    });
    const st = await rd('xl/styles.xml');
    let fonts = [],
      xfs = [];
    if (st) {
      fonts = [...(st.getElementsByTagNameNS(XNS, 'fonts')[0] || { children: [] }).children].map(f => {
        const g = n => {
          const e = [...f.children].find(x => x.localName === n);
          return e ? e.getAttribute('val') : null;
        };
        return { name: g('name'), sz: g('sz') };
      });
      const cx = st.getElementsByTagNameNS(XNS, 'cellXfs')[0];
      xfs = cx ? [...cx.children].map(x => +x.getAttribute('fontId') || 0) : [];
    }
    xFonts = { fonts, xfs, st, tint: {}, dirty: false };
    return {
      zip,
      wb,
      sheets,
      sst,
      P,
      rd,
      docs: {},
      async doc(sh) {
        return this.docs[sh.path] || (this.docs[sh.path] = await rd(sh.path));
      },
    };
  }
  function xSheet(doc) {
    const sd = doc.getElementsByTagNameNS(XNS, 'sheetData')[0],
      rows = {};
    [...sd.children].forEach(r => (rows[r.getAttribute('r')] = r));
    return {
      doc,
      cell(ref, create) {
        const m = /^([A-Z]+)(\d+)$/.exec(ref),
          rn = m[2];
        let row = rows[rn];
        if (!row) {
          if (!create) return null;
          row = doc.createElementNS(XNS, 'row');
          row.setAttribute('r', rn);
          sd.insertBefore(row, [...sd.children].find(x => +x.getAttribute('r') > +rn) || null);
          rows[rn] = row;
        }
        let c = [...row.children].find(x => x.getAttribute('r') === ref);
        if (!c && create) {
          c = doc.createElementNS(XNS, 'c');
          c.setAttribute('r', ref);
          const cn = colN(m[1]);
          row.insertBefore(
            c,
            [...row.children].find(x => colN(x.getAttribute('r').replace(/\d+/g, '')) > cn) || null,
          );
        }
        return c;
      },
    };
  }
  const xHasF = c => [...c.children].some(x => x.localName === 'f');
  function xClear(c) {
    if (!c || xHasF(c)) return false;
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    return true;
  }
  function xText(sh, ref, sst) {
    const c = sh.cell(ref);
    if (!c) return '';
    const t = c.getAttribute('t'),
      v = [...c.children].find(x => x.localName === 'v');
    if (t === 's') return v ? sst[+v.textContent] || '' : '';
    if (t === 'inlineStr') return [...c.getElementsByTagNameNS(XNS, 't')].map(x => x.textContent).join('');
    return v ? v.textContent : '';
  }
  function xNum(sh, ref, n) {
    const c = sh.cell(ref, true);
    if (xHasF(c)) return;
    xClear(c);
    const v = sh.doc.createElementNS(XNS, 'v');
    v.textContent = String(n);
    c.appendChild(v);
  }
  function xStr(sh, ref, runs) {
    if (typeof runs === 'string') runs = [{ t: runs }];
    runs = (runs || []).filter(r => r.t);
    const c = sh.cell(ref, true);
    if (xHasF(c)) return;
    xClear(c);
    if (!runs.length) return;
    const d = sh.doc,
      E = n => d.createElementNS(XNS, n),
      T = txt => {
        const t = E('t');
        t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        t.textContent = txt;
        return t;
      };
    const m = [];
    runs.forEach(r => {
      const col = r.col || (r.red ? 'FFFF0000' : null),
        l = m[m.length - 1];
      if (l && l.col === col) l.t += r.t;
      else m.push({ t: r.t, col });
    });
    c.setAttribute('t', 'inlineStr');
    const is = E('is');
    if (m.length === 1 && !m[0].col) is.appendChild(T(m[0].t));
    else
      m.forEach(r => {
        const re = E('r');
        {
          const f = xFonts.fonts[xFonts.xfs[+(c.getAttribute('s') || 0)] || 0] || {},
            rp = E('rPr');
          if (f.name) {
            const n = E('rFont');
            n.setAttribute('val', f.name);
            rp.appendChild(n);
          }
          if (r.col) {
            const co = E('color');
            co.setAttribute('rgb', r.col);
            rp.appendChild(co);
          }
          if (f.sz) {
            const z = E('sz');
            z.setAttribute('val', f.sz);
            rp.appendChild(z);
          }
          if (rp.firstChild) re.appendChild(rp);
        }
        re.appendChild(T(r.t));
        is.appendChild(re);
      });
    c.appendChild(is);
  }
  const xTime = s => {
    const m = /^(\d{1,2}):(\d{2})/.exec(s || '');
    return m ? Math.round((+m[1] + +m[2] / 100) * 100) / 100 : null;
  };
  /**
   * Zahl in einer anderen Schriftfarbe zeigen (km, Von, Bis bei Extrafahrt, Tour usw., wie im Blatt REGELN).
   * Zahlen lassen sich nur über den Zellstil färben: Schrift und Stil der Zelle werden kopiert, die Farbe
   * gesetzt und beides in styles.xml angehängt (pro Stil und Farbe nur einmal).
   */
  function xTintStyle(s, rgb) {
    const F = xFonts,
      key = s + '|' + rgb;
    if (F.tint[key] != null) return F.tint[key];
    const st = F.st,
      fontsEl = st && st.getElementsByTagNameNS(XNS, 'fonts')[0],
      cx = st && st.getElementsByTagNameNS(XNS, 'cellXfs')[0],
      xf = cx && cx.children[s];
    if (!xf || !fontsEl) return s;
    const fid = +xf.getAttribute('fontId') || 0,
      font = fontsEl.children[fid].cloneNode(true);
    [...font.children].filter(e => e.localName === 'color').forEach(e => font.removeChild(e));
    const col = st.createElementNS(XNS, 'color');
    col.setAttribute('rgb', rgb);
    // Reihenfolge laut Excel-Schema: … sz, color, name, family, charset, scheme
    const after = [...font.children].find(e => ['name', 'family', 'charset', 'scheme'].includes(e.localName));
    font.insertBefore(col, after || null);
    fontsEl.appendChild(font);
    fontsEl.setAttribute('count', fontsEl.children.length);
    const nx = xf.cloneNode(true);
    nx.setAttribute('fontId', fontsEl.children.length - 1);
    nx.setAttribute('applyFont', '1');
    cx.appendChild(nx);
    cx.setAttribute('count', cx.children.length);
    F.fonts.push(F.fonts[fid] || {});
    F.xfs.push(fontsEl.children.length - 1);
    F.dirty = true;
    return (F.tint[key] = cx.children.length - 1);
  }
  function xTint(sh, ref, rgb) {
    const c = sh.cell(ref);
    if (c && rgb) c.setAttribute('s', xTintStyle(+(c.getAttribute('s') || 0), rgb));
  }
  const XC = { red: 'FFFF0000', blue: 'FF0070C0', green: 'FF00B050', violet: 'FF7030A0' };
  const XKC = {
    tour: XC.blue,
    extra: XC.green,
    divers: XC.violet,
    ausgefallen: XC.red,
    anderer: XC.red,
    schulfrei: XC.red,
  };
  function xLines(e, weekend) {
    const st = e.st || [],
      kc = XKC[e.k] || null,
      lab = weekend && e.s ? (xTpl ? xLabel((e.s || '').trim()) : e.s) : '',
      pre = lab ? [{ t: lab + ': ', col: kc }] : [];
    if (e.k === 'schulfrei') return [[...pre, { t: 'SCHULFREI', col: XC.red }], []];
    const route = st.length
      ? st.flatMap((x, i) => [...(i ? [{ t: ' - ', col: kc }] : []), ...stRuns(x, kc, XC.red, XC.blue)])
      : [{ t: e.t || '', col: kc }];
    const cm = st
      .filter(x => x.x || x.c)
      .map(x => ({
        t: (x.x ? 'Ausgefallen: ' : '') + x.n + (x.c ? ' (' + x.c + ')' : ''),
        col: x.x ? XC.red : x.z ? XC.blue : kc,
      }));
    const join = a => a.flatMap((c, i) => (i ? [{ t: '; ', col: kc }, c] : [c]));
    if (e.k === 'tour')
      return [
        [...pre, { t: `Tour ${e.ch || ''}:`.replace(' :', ':'), col: kc }],
        [...route, ...(cm.length ? [{ t: '; ', col: kc }, ...join(cm)] : [])],
      ];
    if (e.k === 'extra')
      return [
        [...pre, { t: 'EXTRAFAHRT:' + (st.length && e.t ? ' ' + e.t : ''), col: kc }],
        [...route, ...(cm.length ? [{ t: '; ', col: kc }, ...join(cm)] : [])],
      ];
    if (e.k === 'ausgefallen' || e.k === 'anderer')
      return [
        [...pre, ...route],
        [
          { t: e.k === 'ausgefallen' ? 'AUSGEFALLEN' : 'ANDERER GEF.', col: XC.red },
          ...(cm.length ? [{ t: '; ', col: kc }, ...join(cm)] : []),
        ],
      ];
    let l2 = [];
    if (cm.length) l2 = [...pre, ...join(cm)];
    else if (st.length && e.t) l2 = [...pre, { t: e.t, col: kc }];
    else if (pre.length) l2 = [{ t: lab, col: kc }];
    return [route, l2];
  }
  /* Text auf zwei Zeilen verteilen: misst mit der Schrift der Zelle und der Breite der Spalten B–H */
  const xCv = document.createElement('canvas').getContext('2d');
  function xColW(doc) {
    if (doc.__cw) return doc.__cw;
    const m = {},
      fp = doc.getElementsByTagNameNS(XNS, 'sheetFormatPr')[0],
      def = (fp && +fp.getAttribute('defaultColWidth')) || 8.43;
    [...doc.getElementsByTagNameNS(XNS, 'col')].forEach(c => {
      for (let i = +c.getAttribute('min'); i <= +c.getAttribute('max'); i++) m[i] = +c.getAttribute('width');
    });
    return (doc.__cw = n => Math.round((m[n] || def) * 7) + 5);
  }
  function xFont(sh, ref) {
    const c = sh.cell(ref),
      f = xFonts.fonts[xFonts.xfs[+((c && c.getAttribute('s')) || 0)] || 0] || {};
    return `${((+f.sz || 11) * 96) / 72}px "${f.name || 'Calibri'}", Arial, sans-serif`;
  }
  const xW = (txt, font) => {
    xCv.font = font;
    return xCv.measureText(txt).width;
  };
  function xCut(runs, p, skip) {
    const a = [],
      b = [];
    let i = 0;
    runs.forEach(r => {
      const s0 = i,
        e0 = i + r.t.length;
      i = e0;
      if (e0 <= p) a.push(r);
      else if (s0 >= p + skip) b.push(r);
      else {
        if (p > s0) a.push({ ...r, t: r.t.slice(0, p - s0) });
        const st = Math.max(p + skip, s0);
        if (e0 > st) b.push({ ...r, t: r.t.slice(st - s0) });
      }
    });
    return [a, b];
  }
  function xFit(sh, o, r, l1, l2) {
    const cw = xColW(sh.doc);
    let px = 0;
    for (let c = colN('B'); c <= colN('H'); c++) px += cw(c + o);
    const avail = px * 0.94 - 8;
    const f1 = xFont(sh, colL(colN('B') + o) + r),
      f2 = xFont(sh, colL(colN('B') + o) + (r + 1)),
      tx = a => a.map(x => x.t).join(''),
      T1 = tx(l1),
      T2 = tx(l2);
    if (xW(T1, f1) <= avail && xW(T2, f2) <= avail) return [l1, l2, true];
    const all =
        l2.length && T1.trim()
          ? [...l1, { t: /:\s*$/.test(T1) ? ' ' : ' · ', col: null }, ...l2]
          : [...l1, ...l2],
      T = tx(all).replace(/\s+$/, '');
    let best = -1,
      bestSep = -1,
      bestOut = -1,
      dp = 0;
    for (let p = 1; p < T.length; p++) {
      const ch = T[p - 1];
      if (ch === '(') dp++;
      if (ch === ')') dp = Math.max(0, dp - 1);
      if (T[p] !== ' ') continue;
      if (xW(T.slice(0, p), f1) > avail) break;
      best = p;
      if (!dp) {
        bestOut = p;
        if (/[-,:·]/.test(ch)) bestSep = p;
      }
    }
    if (bestOut > 0 && xW(T.slice(0, bestOut), f1) >= avail * 0.55) best = bestOut;
    const p = bestSep > 0 && xW(T.slice(0, bestSep), f1) >= avail * 0.55 ? bestSep : best;
    if (p < 0) return [l1, l2, false];
    const [a, b] = xCut(all, p, 1);
    return [a, b, xW(tx(b), f2) <= avail];
  }
  function xTrip(sh, o, r, e, weekend) {
    const C = c => colL(colN(c) + o) + r,
      C2 = c => colL(colN(c) + o) + (r + 1),
      [l1, l2, ok] = xFit(sh, o, r, ...xLines(e, weekend));
    xStr(sh, C('B'), l1);
    xStr(sh, C2('B'), l2);
    if (e.k === 'schulfrei') return ok;
    const km = String(e.km || '').trim();
    if (/^\d+([.,]\d+)?$/.test(km)) xNum(sh, C('I'), parseFloat(km.replace(',', '.')));
    else if (km) xStr(sh, C('I'), [{ t: km, col: e.k === 'anderer' ? XC.red : null }]);
    /* Von = Bis (ausgefallen / anderer Fahrer): Bis um 0,000001 erhöhen, sonst rechnet die Formel der Vorlage wegen Rundung minimal negativ und Excel zeigt #### */
    const a = xTime(e.a),
      b = CXL.includes(e.k) ? (a != null ? Math.round((a + 0.000001) * 1e7) / 1e7 : null) : xTime(e.b);
    if (a != null) xNum(sh, C('J'), a);
    if (b != null) xNum(sh, C('K'), b);
    // ganze Fahrt in der Farbe ihrer Art: auch km, Von und Bis
    const kc = XKC[e.k];
    if (kc) ['I', 'J', 'K'].forEach(c => xTint(sh, C(c), kc));
    return ok;
  }
  const xSchoolSheets = () => (xTpl ? xTpl.meta.filter(m => !xSpecial(m.name)) : []);
  const xGeneric = m => !m.j1 || /^schule\s*\d+$/i.test(m.j1.trim());
  function xGuess(school, used) {
    const ss = xSchoolSheets(),
      k = school.trim().toLowerCase();
    if (!k) return '';
    const hit =
      ss.find(m => m.name.toLowerCase() === k || m.j1.trim().toLowerCase() === k) ||
      ss.find(
        m =>
          m.name.toLowerCase().includes(k) ||
          (m.j1.trim().length >= 3 && k.includes(m.j1.trim().toLowerCase())) ||
          (m.j2.trim().length >= 3 && k.includes(m.j2.trim().toLowerCase()) && !xGeneric(m)),
      );
    if (hit) return hit.name;
    const g = ss.find(m => xGeneric(m) && !used.includes(m.name));
    return g ? g.name : '';
  }
  function xSch(k, map) {
    const sn = (map || xMapping())[k],
      m = xTpl && xTpl.meta.find(x => x.name === sn),
      cur = S.xs[k] || {};
    const dk = m && !xGeneric(m) ? m.j1.trim() : k,
      do_ = m && !xGeneric(m) && !/^ort$/i.test(m.j2.trim()) ? m.j2.trim() : '';
    return {
      k: cur.k != null && cur.k !== '' ? cur.k : dk,
      o: cur.o != null && cur.o !== '' ? cur.o : do_,
      generic: !m || xGeneric(m),
    };
  }
  const xLabel = (k, map) => {
    const v = xSch(k, map);
    return [v.k, v.o].filter(Boolean).join(' ') || k || 'Ohne Schule';
  };
  function xMapping() {
    const sc = bySchool(
        monthEntries().filter(e => {
          const wd = pd(e.d).getDay();
          return wd % 6 !== 0;
        }),
      ).map(r => r.s),
      used = [],
      map = {};
    sc.forEach(k => {
      let v = S.xmap[k];
      if (v === undefined || (v && !xTpl.meta.some(m => m.name === v))) v = xGuess(k, used);
      if (v) used.push(v);
      map[k] = v;
    });
    return map;
  }
  async function xMeta(buf) {
    const X = await xOpen(buf);
    if (!xFind(X.sheets, 'total')) throw new Error('kein Blatt „Total“');
    const meta = [];
    for (const sh of X.sheets) {
      let j1 = '',
        j2 = '';
      if (!xSpecial(sh.name)) {
        const d = await X.doc(sh);
        if (d) {
          const t = xSheet(d);
          j1 = xText(t, 'J1', X.sst);
          j2 = xText(t, 'J2', X.sst);
        }
      }
      meta.push({ name: sh.name, j1, j2 });
    }
    return meta;
  }
  async function xLoadTpl(name, buf, store) {
    const meta = await xMeta(buf);
    xTpl = { name, buf, meta };
    if (store) await idb('readwrite', o => o.put({ name, buf }, 'xlsxTpl')).catch(() => {});
  }
  async function xKinder(X, warn, map) {
    const kl = xFind(X.sheets, 'strichli');
    if (!kl) return;
    const LN = kl.name.trim(),
      split = LN.toLowerCase().startsWith('strichli'),
      t = xSheet(await X.doc(kl));
    const sB5 = (t.cell('B5') || { getAttribute: () => null }).getAttribute('s');
    const sA = (t.cell('A5') || { getAttribute: () => null }).getAttribute('s'),
      sK = (t.cell('A6') || { getAttribute: () => null }).getAttribute('s'),
      sB = (t.cell('B6') || { getAttribute: () => null }).getAttribute('s');
    for (let r = 5; r <= 114; r++) for (let c = 1; c <= 64; c++) xClear(t.cell(colL(c) + r));
    const order = [],
      data = {};
    for (const e of monthEntries()) {
      if (e.k === 'schulfrei' || e.k === 'divers') continue;
      const sc = (e.s || '').trim() || 'Ohne Schule',
        d = +e.d.slice(8),
        h = (tm(e.a) ?? 0) < 720 ? 0 : 1;
      for (const x of e.st || [])
        for (const kid of kidsOf(x.n)) {
          const v = e.k === 'anderer' ? 'A' : e.k === 'ausgefallen' || x.x ? 0 : 1;
          if (!data[sc]) {
            data[sc] = {};
            order.push(sc);
          }
          const K = data[sc][kid] || (data[sc][kid] = {}),
            key = d + '|' + h,
            p = K[key];
          K[key] = p === 1 || v === 1 ? 1 : p === 'A' || v === 'A' ? 'A' : 0;
        }
    }
    let r = 5;
    const st = (ref, s) => {
      const c = t.cell(ref, true);
      if (s) c.setAttribute('s', s);
    };
    for (const sc of order) {
      if (r > 114) {
        warn.add(LN + ': nicht genug Zeilen in der Vorlage.');
        break;
      }
      if (split && sc !== 'Ohne Schule') {
        const v = xSch(sc, map);
        xStr(t, 'A' + r, v.k || sc);
        st('A' + r, sA);
        if (v.o) {
          xStr(t, 'B' + r, v.o);
          st('B' + r, sB5);
        }
      } else (xStr(t, 'A' + r, sc === 'Ohne Schule' ? sc : xLabel(sc, map)), st('A' + r, sA));
      r++;
      for (const kid of Object.keys(data[sc]).sort((a, b) => a.localeCompare(b, 'de'))) {
        if (r > 114) {
          warn.add(LN + ': nicht genug Zeilen in der Vorlage.');
          break;
        }
        const p = kid.split(/\s+/);
        xStr(t, 'A' + r, p[0]);
        st('A' + r, sK);
        if (p.length > 1) {
          xStr(t, 'B' + r, p.slice(1).join(' '));
          st('B' + r, sB);
        }
        Object.entries(data[sc][kid]).forEach(([key, v]) => {
          const [d, h] = key.split('|').map(Number),
            ref = colL(3 + (d - 1) * 2 + h) + r;
          typeof v === 'number' ? xNum(t, ref, v) : xStr(t, ref, v);
        });
        r++;
      }
      r++;
    }
  }
  async function xTank(X, warn) {
    const sh = xFind(X.sheets, 'tank'),
      rows = tankCalc(S.month),
      st = tankStart(S.month);
    if (!sh) {
      if (rows.length) warn.add('Die Vorlage hat kein Blatt „Tank-Rapport“ – die Tank-Einträge fehlen.');
      return;
    }
    const t = xSheet(await X.doc(sh));
    for (let r = 12; r <= 42; r++) for (const c of ['B', 'D', 'E', 'G', 'H', 'I', 'J']) xClear(t.cell(c + r));
    if (st != null) xNum(t, 'F7', st);
    else xClear(t.cell('F7'));
    const day = {};
    rows.forEach(x => {
      const d = +x.t.d.slice(8);
      (day[d] = day[d] || []).push(x);
    });
    Object.entries(day).forEach(([d, xs]) => {
      const r = 11 + +d,
        T = xs.map(x => x.t),
        sum = f => T.reduce((a, x) => a + num(x[f]), 0),
        kms = T.map(x => num(x.km)).filter(n => n > 0),
        drs = xs.map(x => x.dr).filter(n => n != null);
      if (xs.length > 1)
        warn.add(
          `${dLabel(T[0].d)}: ${xs.length} Tank-Einträge – im Tank-Rapport auf einer Zeile zusammengefasst.`,
        );
      if (kms.length) xNum(t, 'B' + r, Math.max(...kms));
      if (drs.length) xNum(t, 'D' + r, Math.round(drs.reduce((a, n) => a + n, 0) * 10) / 10);
      const l = sum('l');
      if (l) xNum(t, 'E' + r, Math.round(l * 100) / 100);
      const w = [...new Set(T.map(x => (x.w || '').trim()).filter(Boolean))].join(' / ');
      if (w) xStr(t, 'G' + r, w);
      const p = sum('p');
      if (p) xNum(t, 'H' + r, Math.round(p * 100) / 100);
      const pk = sum('pk');
      if (pk) xNum(t, 'I' + r, Math.round(pk * 10) / 10);
      const b = T.map(x => (x.b || '').trim())
        .filter(Boolean)
        .join('; ');
      if (b) xStr(t, 'J' + r, b);
    });
  }
  async function xListe(X, map) {
    const NAME = 'Kontroll-Liste',
      xe = v =>
        String(v).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
    const sty = await X.rd('xl/styles.xml');
    X.docs['xl/styles.xml'] = sty;
    const fe = sty.getElementsByTagNameNS(XNS, 'fonts')[0],
      cx = sty.getElementsByTagNameNS(XNS, 'cellXfs')[0];
    const bf = fe.children[0].cloneNode(true);
    bf.insertBefore(sty.createElementNS(XNS, 'b'), bf.firstChild);
    fe.appendChild(bf);
    fe.setAttribute('count', fe.children.length);
    const fB = fe.children.length - 1;
    const xf = (n, f) => {
      const x = sty.createElementNS(XNS, 'xf');
      x.setAttribute('numFmtId', n);
      x.setAttribute('fontId', f);
      x.setAttribute('fillId', 0);
      x.setAttribute('borderId', 0);
      x.setAttribute('xfId', 0);
      if (n) x.setAttribute('applyNumberFormat', 1);
      if (f) x.setAttribute('applyFont', 1);
      cx.appendChild(x);
      cx.setAttribute('count', cx.children.length);
      return cx.children.length - 1;
    };
    const sH = xf(0, fB),
      sD = xf(14, 0),
      sT = xf(20, 0),
      sN = xf(2, 0),
      sNB = xf(2, fB),
      sKB = xf(0, fB);
    const AL = {
      '': 'Normal',
      tour: 'Übernommene Tour',
      extra: 'Extrafahrt',
      divers: 'Diverse Fahrt (nicht verrechnet)',
      ausgefallen: 'Ganze Tour ausgefallen',
      anderer: 'Anderer Fahrer',
      schulfrei: 'Schulfrei',
    };
    const H = [
      'Datum',
      'Tag',
      'Schule',
      'Blatt in der Vorlage',
      'Art',
      'Transport',
      'Route / Stationen',
      'Ausgefallene Orte',
      'Zusätzliche Orte',
      'Kinder',
      'km',
      'Von',
      'Bis',
      'Std. (dezimal)',
      'Bemerkungen',
    ];
    const S_ = (c, r, v, s) =>
        v === '' || v == null
          ? ''
          : `<c r="${c}${r}" t="inlineStr"${s != null ? ` s="${s}"` : ''}><is><t xml:space="preserve">${xe(v)}</t></is></c>`,
      N_ = (c, r, v, s) => `<c r="${c}${r}"${s != null ? ` s="${s}"` : ''}><v>${v}</v></c>`,
      F_ = (c, r, f, s) => `<c r="${c}${r}"${s != null ? ` s="${s}"` : ''}><f>${xe(f)}</f></c>`;
    const rows = [`<row r="1">${H.map((h, i) => S_(colL(i + 1), 1, h, sH)).join('')}</row>`];
    let r = 1;
    for (const e of monthEntries()) {
      r++;
      const [y, m, d] = e.d.split('-').map(Number),
        st = e.st || [],
        wd = pd(e.d).getDay(),
        km = String(e.km || '').trim(),
        a = tm(e.a),
        b = CXL.includes(e.k) ? tm(e.a) : tm(e.b);
      const kids = [...new Set(st.flatMap(x => kidsOf(x.n)))].join(', '),
        cm = st
          .filter(x => x.c)
          .map(x => x.n + ': ' + x.c)
          .join('; ');
      rows.push(
        `<row r="${r}">` +
          N_('A', r, xSerial(y, m, d), sD) +
          S_('B', r, WD[wd]) +
          S_('C', r, (e.s || '').trim()) +
          S_('D', r, wd % 6 ? map[(e.s || '').trim()] || '' : 'Wochenende') +
          S_('E', r, AL[e.k || ''] + (e.k === 'tour' && e.ch ? ' von ' + e.ch : '')) +
          S_('F', r, e.t || '') +
          S_('G', r, st.map(stText).join(' - ')) +
          S_(
            'H',
            r,
            st
              .filter(x => x.x)
              .map(x => x.n)
              .join(', '),
          ) +
          S_(
            'I',
            r,
            st
              .filter(x => x.z)
              .map(x => x.n)
              .join(', '),
          ) +
          S_('J', r, kids) +
          (/^\d+([.,]\d+)?$/.test(km) ? N_('K', r, parseFloat(km.replace(',', '.'))) : S_('K', r, km)) +
          (a != null ? N_('L', r, a / 1440, sT) : '') +
          (b != null ? N_('M', r, b / 1440, sT) : '') +
          F_('N', r, `IF(OR(L${r}="",M${r}=""),0,ROUND(MOD(M${r}-L${r},1)*24,2))`, sN) +
          S_('O', r, cm) +
          '</row>',
      );
    }
    const last = r;
    r += 2;
    rows.push(
      `<row r="${r}">` +
        S_('A', r, 'Total', sKB) +
        F_('K', r, `SUM(K2:K${last})`, sNB) +
        F_('N', r, `SUM(N2:N${last})`, sNB) +
        '</row>',
    );
    const W = [11, 5, 22, 24, 22, 28, 46, 22, 22, 26, 7, 7, 7, 12, 32];
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${XNS}" xmlns:r="${RNS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${W.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.join('')}</sheetData><autoFilter ref="A1:O${Math.max(last, 2)}"/></worksheet>`;
    let sh = X.sheets.find(s => s.name === NAME);
    if (!sh) {
      const names = Object.keys(X.zip.files)
          .map(f => /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(f))
          .filter(Boolean)
          .map(m => +m[1]),
        path = `xl/worksheets/sheet${Math.max(0, ...names) + 1}.xml`,
        rid = 'rIdKontrollListe';
      const rels = await X.rd('xl/_rels/workbook.xml.rels'),
        rel = rels.createElementNS(
          'http://schemas.openxmlformats.org/package/2006/relationships',
          'Relationship',
        );
      rel.setAttribute('Id', rid);
      rel.setAttribute(
        'Type',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
      );
      rel.setAttribute('Target', path.replace('xl/', ''));
      rels.documentElement.appendChild(rel);
      X.docs['xl/_rels/workbook.xml.rels'] = rels;
      const ct = await X.rd('[Content_Types].xml'),
        ov = ct.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
      ov.setAttribute('PartName', '/' + path);
      ov.setAttribute(
        'ContentType',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      );
      ct.documentElement.appendChild(ov);
      X.docs['[Content_Types].xml'] = ct;
      const shs = X.wb.getElementsByTagNameNS(XNS, 'sheets')[0],
        ids = [...shs.children].map(x => +x.getAttribute('sheetId') || 0),
        ne = X.wb.createElementNS(XNS, 'sheet');
      ne.setAttribute('name', NAME);
      ne.setAttribute('sheetId', Math.max(0, ...ids) + 1);
      ne.setAttributeNS(RNS, 'r:id', rid);
      shs.appendChild(ne);
      let dn = X.wb.getElementsByTagNameNS(XNS, 'definedNames')[0];
      if (!dn) {
        dn = X.wb.createElementNS(XNS, 'definedNames');
        X.wb.documentElement.insertBefore(dn, X.wb.getElementsByTagNameNS(XNS, 'calcPr')[0] || null);
      }
      const fd = X.wb.createElementNS(XNS, 'definedName');
      fd.setAttribute('name', '_xlnm._FilterDatabase');
      fd.setAttribute('localSheetId', shs.children.length - 1);
      fd.setAttribute('hidden', '1');
      fd.textContent = `'${NAME}'!$A$1:$O$${Math.max(last, 2)}`;
      dn.appendChild(fd);
      sh = { name: NAME, path };
      X.sheets.push(sh);
    }
    X.zip.file(sh.path, xml);
  }
  function renderXl() {
    const c = $('#xlCard');
    if (!c) return;
    let h = '<h2>Excel-Rapport des Arbeitgebers</h2>' + chkH();
    const up = lab =>
      `<label class="lnk" style="display:inline-block">${lab}<input type="file" id="xlUp" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden></label>`;
    if (!xTpl) {
      c.innerHTML =
        h +
        `<p class="hint" style="margin:0 0 10px">Lade die Excel-Vorlage deines Arbeitgebers einmal hoch. Das Tool trägt dann deine Fahrten des Monats in die Schulblätter ein. Die Vorlage bleibt nur auf diesem Gerät.</p><div class="fbtn"><label>Vorlage wählen<input type="file" id="xlUp" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden></label></div>`;
      return;
    }
    const map = xMapping(),
      ks = Object.keys(map),
      ss = xSchoolSheets(),
      we = monthEntries().filter(e => pd(e.d).getDay() % 6 === 0).length;
    h += `<p class="hint" style="margin:0 0 10px">Vorlage: <b>${esc(xTpl.name)}</b> · ${up('andere Vorlage')}</p>`;
    if (ks.length)
      h += `<div class="xm">${ks
        .map(
          k =>
            `<label><b>${k ? esc(k) : 'Ohne Schule'}</b><span>→ Blatt in der Vorlage</span><select data-xmap="${esc(k)}"><option value="">– nicht übertragen –</option>${ss.map(m => `<option value="${esc(m.name)}"${map[k] === m.name ? ' selected' : ''}>${esc(m.name)}${m.j1 && m.j1 !== m.name ? ' (' + esc(m.j1) + (m.j2 ? ', ' + esc(m.j2) : '') + ')' : ''}</option>`).join('')}</select>${(() => {
              const v = xSch(k, map);
              return v.generic && map[k]
                ? `<span class="xsg"><label><span>Kürzel</span><input data-xk="${esc(k)}" value="${esc(v.k)}" placeholder="z.B. HPS" autocomplete="off"></label><label><span>Ort</span><input data-xo="${esc(k)}" value="${esc(v.o)}" placeholder="z.B. Musterdorf" autocomplete="off"></label></span>`
                : '';
            })()}</label>`,
        )
        .join('')}</div>`;
    else if (!we) h += `<p class="hint">Noch keine Fahrten im ${mLabel(S.month)}.</p>`;
    {
      const c = {};
      monthEntries().forEach(e => {
        if (pd(e.d).getDay() % 6) {
          const k = e.d + '|' + (e.s || '').trim();
          c[k] = (c[k] || 0) + 1;
        }
      });
      const ov = Object.values(c).reduce((a, n) => a + Math.max(0, n - 4), 0),
        wn = xFind(xTpl.meta, 'wochenende'),
        parts = [];
      if (we) parts.push(`${we} Wochenendfahrt${we === 1 ? '' : 'en'}`);
      if (ov) parts.push(`${ov} Fahrt${ov === 1 ? '' : 'en'} über 4 pro Tag`);
      if (parts.length)
        h += `<p class="hint" style="margin:0 0 10px">${parts.join(' und ')} → Blatt „${esc(wn ? wn.name : 'Wochenende')}“.</p>`;
    }
    {
      const tn = tankM(S.month).length,
        ts = !!xFind(xTpl.meta, 'tank');
      if (tn)
        h += `<p class="hint" style="margin:0 0 10px">${ts ? `${tn} Tank-Eintr${tn === 1 ? 'ag' : 'äge'} → Blatt „${esc(xFind(xTpl.meta, 'tank').name)}“.` : 'Diese Vorlage hat kein Blatt „Tank-Rapport“.'}</p>`;
    }
    h += `<label class="xck"><input type="checkbox" id="xlListe"${S.xliste ? ' checked' : ''}> Blatt „Kontroll-Liste“ anhängen (alle Fahrten als Liste, nur für die eigene Kontrolle)</label>`;
    h += `<div class="fbtn"><button type="button" class="pri" data-fa="xlgo"${xBusy ? ' disabled' : ''}>${xBusy ? 'Wird erstellt …' : 'Excel-Rapport erstellen'}</button></div>`;
    if (xWarn.length)
      h += `<div class="xw"><b>Nicht alles passte in die Vorlage:</b><ul>${xWarn.map(w => `<li>${esc(w)}</li>`).join('')}</ul></div>`;
    c.innerHTML = h;
  }
  async function xBuild() {
    const X = await xOpen(xTpl.buf),
      warn = new Set(),
      byName = n => X.sheets.find(s => s.name === n);
    const [y, mo] = S.month.split('-').map(Number),
      map = xMapping();
    Object.assign(S.xmap, map);
    const tot = xFind(X.sheets, 'total'),
      T = xSheet(await X.doc(tot));
    xStr(T, 'B4', [S.profil.name, S.profil.vorname].filter(Boolean).join(' '));
    xNum(T, 'B5', xSerial(y, mo, 1));
    xStr(T, 'B6', S.profil.auto || '');
    xStr(T, 'B7', wohnort());
    const we = xFind(X.sheets, 'wochenende'),
      targets = X.sheets.filter(s => !xSpecial(s.name));
    if (we) targets.push(we);
    for (const sh of targets) {
      const t = xSheet(await X.doc(sh));
      for (let w = 0; w < 6; w++)
        for (let r = 8; r <= 51; r++) {
          if ((r - 7) % 9 === 0) continue;
          for (const c of ['A', 'B', 'I', 'J', 'K']) xClear(t.cell(colL(colN(c) + w * 12) + r));
        }
    }
    const m0 = pd(S.month + '-01'),
      first = new Date(m0);
    first.setDate(1 - ((m0.getDay() + 6) % 7));
    const groups = {},
      wl = [];
    for (const e of monthEntries()) {
      const d = pd(e.d),
        wd = (d.getDay() + 6) % 7;
      if (wd >= 5) {
        wl.push(e);
        continue;
      }
      const k = (e.s || '').trim(),
        sn = map[k];
      if (!sn) {
        warn.add(`„${k || 'Ohne Schule'}“ ist keinem Blatt zugeordnet – diese Fahrten fehlen.`);
        continue;
      }
      const w = Math.floor(Math.round((d - first) / 864e5) / 7),
        key = sn + '|' + w + '|' + wd;
      (groups[key] = groups[key] || { sn, w, wd, es: [] }).es.push(e);
    }
    const generic = new Set();
    for (const g of Object.values(groups)) {
      const t = xSheet(await X.doc(byName(g.sn)));
      g.es.sort((a, b) => (a.a || '').localeCompare(b.a || ''));
      // mehr als 4 Fahrten pro Tag und Schule: der Rest kommt ins Blatt „Wochenende & Ergänzungen“
      if (g.es.length > 4) wl.push(...g.es.slice(4));
      g.es.slice(0, 4).forEach((e, k) => {
        if (!xTrip(t, g.w * 12, 8 + g.wd * 9 + 2 * k, e, false))
          warn.add(
            `${dLabel(e.d)} ${e.a || ''}, ${g.sn}: Transport-Text ist auch auf zwei Zeilen zu lang – bitte kürzen.`,
          );
      });
      generic.add(g.sn);
    }
    Object.entries(map).forEach(([k, sn]) => {
      const m = xTpl.meta.find(x => x.name === sn);
      if (sn && m && xGeneric(m) && generic.has(sn)) {
        X.docs[byName(sn).path] &&
          (() => {
            const t = xSheet(X.docs[byName(sn).path]),
              v = xSch(k, map);
            xStr(t, 'J1', v.k || k || '');
            xStr(t, 'J2', v.o || '');
          })();
      }
    });
    if (wl.length) {
      if (!we)
        warn.add(
          'Die Vorlage hat kein Blatt „Wochenende & Ergänzungen“ – Wochenendfahrten und Fahrten über 4 pro Tag fehlen.',
        );
      else {
        const t = xSheet(await X.doc(we)),
          slots = [];
        for (let w = 0; w < 6; w++)
          for (let b = 0; b < 5; b++) for (let k = 0; k < 4; k++) slots.push([w * 12, 8 + b * 9 + 2 * k]);
        wl.sort((a, b) => a.d.localeCompare(b.d) || (a.a || '').localeCompare(b.a || '')).forEach((e, i) => {
          if (i >= slots.length) {
            warn.add('Zu viele Fahrten für das Blatt „Wochenende & Ergänzungen“.');
            return;
          }
          const [o, r] = slots[i];
          const [yy, mm, dd] = e.d.split('-').map(Number);
          xNum(t, colL(1 + o) + r, xSerial(yy, mm, dd));
          if (!xTrip(t, o, r, e, true))
            warn.add(
              `${dLabel(e.d)} ${e.a || ''}, Wochenende: Transport-Text ist auch auf zwei Zeilen zu lang – bitte kürzen.`,
            );
        });
      }
    }
    await xKinder(X, warn, map);
    await xTank(X, warn);
    if (S.xliste) await xListe(X, map);
    if (xFonts.dirty) X.docs['xl/styles.xml'] = xFonts.st;
    const ser = new XMLSerializer();
    for (const [p, d] of Object.entries(X.docs)) {
      if (!d) continue;
      [...d.getElementsByTagNameNS(XNS, 'f')].forEach(f => {
        const c = f.parentNode;
        [...c.children].filter(x => x.localName === 'v').forEach(v => c.removeChild(v));
        if (c.getAttribute('t') && c.getAttribute('t') !== 'array') c.removeAttribute('t');
      });
      let x = ser.serializeToString(d);
      if (!x.startsWith('<?xml')) x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + x;
      X.zip.file(p, x);
    }
    const cp = X.wb.getElementsByTagNameNS(XNS, 'calcPr')[0];
    if (cp) {
      cp.setAttribute('fullCalcOnLoad', '1');
    } else {
      const n = X.wb.createElementNS(XNS, 'calcPr');
      n.setAttribute('fullCalcOnLoad', '1');
      const ext = X.wb.getElementsByTagNameNS(XNS, 'extLst')[0];
      X.wb.documentElement.insertBefore(n, ext && ext.parentNode === X.wb.documentElement ? ext : null);
    }
    let wx = ser.serializeToString(X.wb);
    if (!wx.startsWith('<?xml')) wx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + wx;
    X.zip.file('xl/workbook.xml', wx);
    const blob = await X.zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const nm = [S.profil.name, S.profil.vorname].filter(Boolean).join(' ') || 'Fahrrapport';
    return {
      blob,
      name: `${nm} Rapport ${MON[mo - 1]} ${String(y).slice(2)}.xlsx`.replace(/[\\/:*?"<>|]/g, ''),
      warn: [...warn],
    };
  }
  document.addEventListener('change', ev => {
    const t = ev.target;
    if (t.dataset && (t.dataset.xk !== undefined || t.dataset.xo !== undefined)) {
      const k = t.dataset.xk !== undefined ? t.dataset.xk : t.dataset.xo;
      S.xs[k] = Object.assign(xSch(k), S.xs[k] || {});
      S.xs[k][t.dataset.xk !== undefined ? 'k' : 'o'] = t.value.trim();
      delete S.xs[k].generic;
      markDirty();
      render();
      return;
    }
    if (t.id === 'xlListe') {
      S.xliste = t.checked;
      markDirty();
      return;
    }
    if (t.dataset && t.dataset.xmap !== undefined) {
      S.xmap[t.dataset.xmap] = t.value;
      markDirty();
      render();
      return;
    }
    if (t.id === 'xlUp' && t.files[0]) {
      const f = t.files[0];
      f.arrayBuffer()
        .then(b => xLoadTpl(f.name, b, true))
        .then(() => {
          xWarn = [];
          render();
          toast('Vorlage gespeichert: ' + f.name);
        })
        .catch(e =>
          toast(
            e instanceof LibError
              ? e.message
              : 'Diese Datei ist keine passende Excel-Vorlage (' + ((e && e.message) || 'Fehler') + ').',
          ),
        )
        .finally(() => {
          t.value = '';
        });
    }
  });
  document.addEventListener('click', async ev => {
    const b = ev.target.closest('[data-fa="xlgo"]');
    if (!b || xBusy || !xTpl) return;
    xBusy = true;
    renderXl();
    try {
      const r = await xBuild();
      xWarn = r.warn;
      markDirty();
      await saveFile(r.name, r.blob);
    } catch (e) {
      toast('Excel konnte nicht erstellt werden (' + ((e && e.message) || 'Fehler') + ').');
    }
    xBusy = false;
    renderXl();
  });
  (async () => {
    try {
      const t = await idb('readonly', o => o.get('xlsxTpl'));
      if (t && t.buf) {
        await xLoadTpl(t.name, t.buf, false);
        render();
      }
    } catch (e) {}
  })();

  /* ============================================================================================
   10. Start
   ============================================================================================ */

  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('sw.js').catch(() => {});
    });
  }
  try {
    navigator.storage && navigator.storage.persist && navigator.storage.persist().catch(() => {});
  } catch (e) {}
  render();
  (async () => {
    if (!FS) return;
    const h = await hGet();
    if (!h) return;
    fh = h;
    fhName = h.name;
    try {
      fhState = (await h.queryPermission({ mode: 'readwrite' })) === 'granted' ? 'ok' : 'need';
    } catch (e) {
      fhState = 'need';
    }
    if (fhState === 'ok') await syncF(true);
    render();
  })();
}
