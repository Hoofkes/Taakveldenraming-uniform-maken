'use strict';
/* ================= Wagenparkbeheer =================
 * Welke voertuigen hebben we, met welke constructie (koop, lease, lease-koop), hoe lang gaan ze mee en wanneer vervangen we ze.
 * Geen bedragen: die staan in de kredietenadministratie en de activa-administratie.
 * Opzet zoals de activa-administratie: één databestand (wagenpark-data.json) in de netwerkmap, inloggen, direct bewaren, oefenen.
 * Rollen: financieel adviseur (muteren), applicatiebeheerder (ook gebruikers), raadplegen (zonder wachtwoord). */
const APP_VERSIE = '2.0 (16-12-2026)';   // bij elke aanpassing ophogen; staat ook in WAGENPARK_VOORTGANG.md
const DATABESTAND = 'wagenpark-data.json';
const DATAMAP = 'jaarrekening\\mva\\stambestand voertuigen';
const CONSTR = ['Koop', 'Lease', 'Lease-koop'];
const HORIZON = 4;                       // automatisch plannen tot en met lopend jaar + 4
const VELD = {
  nr: 'V-nummer', kent: 'Kenteken', merk: 'Merk en type', doel: 'Gebruiksdoel', ber: 'Berijder / afdeling', constr: 'Constructie',
  jaar: 'Aanschafjaar', inGebruik: 'In gebruik sinds', lev: 'Levensduur (jaar)', vervangJaar: 'Gepland vervangen in', kred: 'Kredietnummer',
  activa: 'Activanummer', expl: 'Exploitatienummer', opm: 'Opmerking', buitenDatum: 'Datum buiten gebruik', reden: 'Reden buiten gebruik'
};
const GETAL = ['jaar', 'lev', 'vervangJaar'];

// ---------- hulpjes ----------
const $ = (s, el = document) => el.querySelector(s), $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = buf => [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
const uid = () => hex(crypto.getRandomValues(new Uint8Array(8)));
const nu = () => new Date().toISOString();
const isoVandaag = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const nlDatum = s => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s || ''); return m ? m[3] + '-' + m[2] + '-' + m[1] : (s ?? ''); };
const tijdNL = s => s ? new Date(s).toLocaleString('nl-NL', { dateStyle: 'short', timeStyle: 'short' }) : '';
const LJ = () => new Date().getFullYear();      // lopend jaar = kalenderjaar
const leeg = x => x === null || x === undefined || String(x).trim() === '';
const basis = nr => String(nr ?? '').split('-')[0].trim();
const volg = nr => { const i = String(nr ?? '').indexOf('-'); return i < 0 ? 0 : (parseInt(String(nr).slice(i + 1), 10) || 0); };
const nummer = (b, n) => b + '-' + String(n).padStart(2, '0');
const cmpNr = (a, b) => String(a.nr).localeCompare(String(b.nr), 'nl', { numeric: true });

// ---------- toestand ----------
let DATA = null, HUIDIG = null, bestandHandle = null, bestandTijd = 0, modus = '', bewaarStatus = '', scherm = 'start', zoekTekst = '';
// modus: 'bestand' (lezen en schrijven), 'lezen' (alleen lezen), 'oefen' (kopie, niets bewaren)
const isFA = () => HUIDIG && HUIDIG.rol === 'fa';
const magMuteren = () => !!HUIDIG && (modus === 'oefen' || (isFA() && modus === 'bestand'));
const isBeheer = () => isFA() && HUIDIG.beheer && sessionStorage.getItem('wp-beheer') === '1';
const rolNaam = () => !HUIDIG ? '' : HUIDIG.rol === 'raadplegen' ? 'raadplegen' : isBeheer() ? 'applicatiebeheerder' : 'financieel adviseur';

// ---------- IndexedDB: laatst gebruikte bestand onthouden ----------
const idb = {
  db: () => new Promise((res, rej) => { const r = indexedDB.open('wagenpark2', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }),
  async get(k) { try { const d = await this.db(); return await new Promise(res => { const r = d.transaction('kv').objectStore('kv').get(k); r.onsuccess = () => res(r.result); r.onerror = () => res(null); }); } catch { return null; } },
  async set(k, v) { try { const d = await this.db(); d.transaction('kv', 'readwrite').objectStore('kv').put(v, k); } catch { } }
};

// ---------- dialogen ----------
function dialoog(html, init, breed = false) {
  sluitDialoog();
  const a = document.createElement('div'); a.className = 'dialoog-achter'; a.id = 'dialoog';
  a.innerHTML = `<div class="dialoog${breed ? ' breed' : ''}">${html}</div>`; document.body.appendChild(a); init && init(a);
  return a;
}
function sluitDialoog() { $('#dialoog')?.remove(); }
function melding(titel, html) {
  return new Promise(res => dialoog(`<h2>${esc(titel)}</h2><div>${html}</div><div class="knoppen" style="margin-top:10px"><button class="primair" id="mlOk">OK</button></div>`,
    d => { $('#mlOk', d).onclick = () => { sluitDialoog(); res(); }; $('#mlOk', d).focus(); }));
}
function jaNee(titel, html, ja = 'Ja', nee = 'Nee') {
  return new Promise(res => dialoog(`<h2>${esc(titel)}</h2><p>${html}</p><div class="knoppen" style="margin-top:10px"><button class="primair" id="jnJa">${esc(ja)}</button><button id="jnNee">${esc(nee)}</button></div>`, d => {
    $('#jnJa', d).onclick = () => { sluitDialoog(); res(true); }; $('#jnNee', d).onclick = () => { sluitDialoog(); res(false); };
  }));
}

// ---------- databestand ----------
const fsOndersteund = () => !!window.showOpenFilePicker;
function normaliseer(d) {
  if (!d || d.app !== 'wagenpark' || !Array.isArray(d.voertuigen)) throw new Error('Dit is geen databestand van Wagenparkbeheer.');
  d.log = d.log || []; d.gebruikers = d.gebruikers || []; d.oudeLijst = d.oudeLijst || [[]]; d.instellingen = d.instellingen || {};
  return d;
}
async function leesBestand(h) { const f = await h.getFile(); const d = normaliseer(JSON.parse(await f.text())); bestandTijd = f.lastModified; return d; }
async function rechten(h) {          // eerst lezen + schrijven; lukt dat niet, dan alleen lezen
  for (const mode of ['readwrite', 'read']) {
    try { if ((await h.queryPermission({ mode })) === 'granted' || (await h.requestPermission({ mode })) === 'granted') return mode; } catch { }
  }
  return null;
}
async function openBestand(h) {
  try {
    if (!h) {
      [h] = await window.showOpenFilePicker({ id: 'wp-data', types: [{ description: 'Databestand Wagenparkbeheer', accept: { 'application/json': ['.json'] } }] });
      if (h.name !== DATABESTAND && !(await jaNee('Ander bestand?', `Je koos <b>${esc(h.name)}</b>. Het echte databestand heet <b>${DATABESTAND}</b> en staat in <b>${esc(DATAMAP)}</b>.<br>Een bestand met (1), kopie of een datum in de naam is meestal een kopie: dan zien je collega's jouw werk niet.<br><br>Toch dit bestand openen?`))) return;
    }
    const r = await rechten(h);
    if (!r) return melding('Geen toegang', 'Je hebt geen toestemming om het databestand te lezen.');
    DATA = await leesBestand(h); bestandHandle = h; modus = r === 'readwrite' ? 'bestand' : 'lezen';
    await idb.set('laatste', h);
    naLaden();
  } catch (e) { if (e.name !== 'AbortError') melding('Openen mislukt', esc(e.message)); }
}
async function nieuwBestand() {
  try {
    const h = await window.showSaveFilePicker({ id: 'wp-data', suggestedName: DATABESTAND, types: [{ description: 'Databestand Wagenparkbeheer', accept: { 'application/json': ['.json'] } }] });
    if ((await h.getFile()).size > 0) return melding('Gestopt', `<b>${esc(h.name)}</b> bestaat al. Er is niets overschreven.<br>Wil je met dit bestand werken? Klik dan op Start.`);
    DATA = normaliseer(JSON.parse($('#startdata').textContent));
    DATA.aangemaakt = nu();
    bestandHandle = h; modus = 'bestand'; bestandTijd = 0;
    await bewaarNu(true); await idb.set('laatste', h);
    naLaden();
  } catch (e) { if (e.name !== 'AbortError') melding('Aanmaken mislukt', esc(e.message)); }
}
const sessieSleutel = () => 'wp-sessie-' + (bestandHandle?.name || '');
function naLaden() {
  HUIDIG = null;
  const s = sessionStorage.getItem(sessieSleutel());
  if (s === 'raadplegen') { HUIDIG = { naam: 'raadplegen', rol: 'raadplegen' }; return naInloggen(); }
  const g = DATA.gebruikers.find(x => x.id === s && x.actief !== false);
  if (g && !g.moetWijzigen && modus === 'bestand') { HUIDIG = { ...g, rol: 'fa' }; return naInloggen(); }
  toon(DATA.gebruikers.some(x => x.hash) || modus !== 'bestand' ? 'login' : 'eersteBeheerder');
}
async function naInloggen() {
  if (planningBijwerken() > 0 && magMuteren()) await bewaarNu();     // raadplegen: planning alleen in het geheugen
  toon('dashboard');
}
function uitloggen() {
  if (modus === 'oefen') modus = HUIDIG.voorOefenen || 'bestand';
  sessionStorage.removeItem(sessieSleutel()); sessionStorage.removeItem('wp-beheer'); HUIDIG = null;
  leesBestand(bestandHandle).then(d => { DATA = d; toon('login'); }).catch(() => toon('login'));
}
// Vóór elke wijziging: heeft een collega intussen bewaard? Dan eerst de nieuwste gegevens inlezen.
async function ververs() {
  if (modus === 'oefen' || !bestandHandle) return false;
  try {
    const f = await bestandHandle.getFile();
    if (bestandTijd && f.lastModified !== bestandTijd) { DATA = normaliseer(JSON.parse(await f.text())); bestandTijd = f.lastModified; return true; }
  } catch { }
  return false;
}
async function bewaarNu(eerste) {
  if (modus !== 'bestand' || !bestandHandle) return true;
  try {
    if (!eerste && bestandTijd) {
      const f = await bestandHandle.getFile();
      if (f.lastModified !== bestandTijd) {
        DATA = normaliseer(JSON.parse(await f.text())); bestandTijd = f.lastModified; toon(scherm);
        await melding('Niet bewaard', 'Een collega heeft net ook iets bewaard. Jouw laatste wijziging is <b>niet</b> bewaard; je ziet nu de nieuwste gegevens. Voer je wijziging opnieuw uit.');
        return false;
      }
    }
    DATA.bewaard = nu(); DATA.bewaardDoor = HUIDIG?.naam || '';
    const w = await bestandHandle.createWritable(); await w.write(JSON.stringify(DATA, null, 1)); await w.close();
    bestandTijd = (await bestandHandle.getFile()).lastModified;
    bewaarStatus = 'Bewaard om ' + new Date().toLocaleTimeString('nl-NL');
  } catch (e) { bewaarStatus = 'BEWAREN MISLUKT'; await melding('Bewaren mislukt', esc(e.message) + '<br>Download voor de zekerheid een reservekopie (Gebruikers).'); }
  zetStatus();
  return true;
}
function zetStatus() {
  $('#bestandnaam').textContent = !bestandHandle ? '' : modus === 'oefen' ? 'OEFENEN (niets wordt bewaard)' : 'Databestand: ' + bestandHandle.name + (modus === 'lezen' ? ' (alleen lezen)' : '');
  $('#status').textContent = modus === 'oefen' ? '' : bewaarStatus;
}
function reservekopie() {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([JSON.stringify(DATA, null, 1)], { type: 'application/json' }));
  a.download = 'wagenpark-data reservekopie ' + nlDatum(isoVandaag()) + '.json'; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
// Raadplegers en collega's zien wijzigingen van anderen vanzelf (elke minuut controleren)
setInterval(async () => { if (HUIDIG && !$('#dialoog') && !document.querySelector('#inhoud input:focus') && await ververs()) { if (!magMuteren()) planningBijwerken(); toon(scherm); } }, 60000);

// ---------- oefenen (zoals de activa-administratie) ----------
async function oefenenStarten() {
  if (modus === 'oefen') return;
  if (!(await jaNee('Oefenen', 'Wil je oefenen?<br><br>Je werkt dan in een <b>kopie</b> van de gegevens. Alles mag: voertuigen toevoegen, plannen, wijzigen, in gebruik nemen en buiten gebruik stellen. <b>Niets wordt bewaard</b> en collega\'s merken er niets van.<br><br>Klik op <b>Stoppen met oefenen</b> om terug te gaan naar de echte gegevens.'))) return;
  DATA = JSON.parse(JSON.stringify(DATA)); HUIDIG.voorOefenen = modus; modus = 'oefen';
  toon('dashboard');
}
async function oefenenStoppen() {
  if (modus !== 'oefen') return;
  try { DATA = await leesBestand(bestandHandle); } catch (e) { return melding('Fout', 'De echte gegevens konden niet worden ingelezen: ' + esc(e.message) + '<br>Laad de pagina opnieuw.'); }
  modus = HUIDIG.voorOefenen || 'bestand'; bewaarStatus = 'Terug in de echte gegevens';
  toon('dashboard');
}

// ---------- wachtwoorden ----------
async function hashWachtwoord(pw, zout) {
  const k = await crypto.subtle.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveBits']);
  return hex(await crypto.subtle.deriveBits({ name: 'PBKDF2', salt: new TextEncoder().encode(zout), iterations: 150000, hash: 'SHA-256' }, k, 256));
}
async function zetWachtwoord(g, pw) { g.zout = hex(crypto.getRandomValues(new Uint8Array(16))); g.hash = await hashWachtwoord(pw, g.zout); }
const gebruikerRecord = () => DATA.gebruikers.find(g => g.id === HUIDIG?.id);

// ---------- voertuigen: zoeken, nummers, planning ----------
const V = () => DATA.voertuigen;
const inGebruik = () => V().filter(v => v.status === 'in gebruik').sort(cmpNr);
const gepland = () => V().filter(v => v.status === 'gepland').sort((a, b) => (a.vervangJaar || 0) - (b.vervangJaar || 0) || cmpNr(a, b));
const buitenGebruik = () => V().filter(v => v.status === 'buiten gebruik');
const vMetId = id => V().find(v => v.id === id) || null;
const opvolger = v => V().find(x => x.status === 'gepland' && x.vervangt === v.id) || null;
const einde = v => Number(v.jaar) > 0 && Number(v.lev) > 0 ? Number(v.jaar) + Number(v.lev) : null;
const maxVolg = b => V().filter(v => basis(v.nr) === b).reduce((m, v) => Math.max(m, volg(v.nr)), 0);
function nieuwBasis() {
  const n = V().map(v => /^V(\d+)$/.exec(basis(v.nr))).filter(m => m && +m[1] < 90).reduce((m, x) => Math.max(m, +x[1]), 0);
  return 'V' + String(n + 1).padStart(2, '0');
}
function logRegel(actie, nr, tekst = '') { DATA.log.push({ t: nu(), wie: HUIDIG?.naam || '', actie, nr: nr || '', tekst }); }
// Elk voertuig in gebruik krijgt een geplande vervanging zodra het einde van de levensduur binnen 4 jaar valt (zoals in de Excel).
// Te laat (einde al voorbij): gepland in het volgende jaar. Met de hand gekozen jaren blijven staan.
function planningBijwerken() {
  const jr = LJ(); let n = 0;
  for (const v of inGebruik()) {
    const e = einde(v); if (!e || v.geenVervanging) continue;
    const want = Math.max(e, jr + 1), g = opvolger(v);
    if (g) {
      if (g.auto && Number(g.vervangJaar) > jr && Number(g.vervangJaar) !== want) {
        if (want > jr + HORIZON) { DATA.voertuigen = V().filter(x => x !== g); logRegel('Geplande vervanging vervallen (levensduur aangepast)', g.nr); }
        else { logRegel('Geplande vervanging verschoven', g.nr, 'Gepland vervangen in: ' + g.vervangJaar + ' → ' + want); g.vervangJaar = want; }
        n++;
      }
    } else if (e <= jr + HORIZON) {
      const nr = nummer(basis(v.nr), maxVolg(basis(v.nr)) + 1);
      V().push({ id: uid(), nr, kent: '', merk: '', doel: v.doel, ber: v.ber, constr: v.constr, jaar: null, inGebruik: null, lev: v.lev, kred: null, activa: null,
        expl: v.constr === 'Koop' ? null : v.expl, opm: '', status: 'gepland', vervangt: v.id, vervangJaar: want, auto: true });
      logRegel('Vervanging automatisch gepland', nr, 'vervangt ' + v.nr + ' in ' + want); n++;
    }
  }
  return n;
}
async function wijziging(fn) {          // ververs → wijzig → plannen → bewaren → scherm
  if (!magMuteren()) return melding('Niet toegestaan', 'Alleen financieel adviseurs kunnen wijzigen.');
  if (await ververs()) toon(scherm);
  const r = await fn(); if (r === false) return;
  planningBijwerken();
  await bewaarNu(); toon(scherm);
}

// ---------- weergave ----------
const waarde = (v, k) => {
  const x = v[k];
  if (k === 'inGebruik') return nlDatum(x);
  if (k === 'buitenDatum') return /^\d{4}-/.test(x || '') ? nlDatum(x) : (x ?? '');
  return x ?? '';
};
function toon(naam) {
  scherm = naam; sluitDialoog(); zetStatus(); tekenNav();
  const el = $('#inhoud');
  const f = { start: schermStart, login: schermLogin, eersteBeheerder: schermEersteBeheerder, dashboard: schermDashboard, nu: schermNu, lopend: schermLopend,
    toekomst: schermToekomst, buiten: schermBuiten, oud: schermOud, logboek: schermLogboek, gebruikers: schermGebruikers }[naam];
  if (!HUIDIG && !['start', 'login', 'eersteBeheerder'].includes(naam)) return schermStart(el);
  (f || schermDashboard)(el);
}
function tekenNav() {
  const nav = $('#nav'); $('#testbalk')?.remove();
  if (!HUIDIG) { nav.innerHTML = ''; return; }
  const jr = LJ();
  const items = [['dashboard', 'Dashboard'], ['nu', 'Wagenpark ' + jr], ['lopend', 'Vervangingen ' + jr], ['toekomst', 'Vervangingen ' + (jr + 1) + ' e.v.'],
    ['buiten', 'Buiten gebruik'], ['oud', 'Oude lijst'], ['logboek', 'Logboek']];
  if (isBeheer()) items.push(['gebruikers', 'Gebruikers']);
  nav.innerHTML = items.map(([n, t]) => `<button data-nav="${n}" class="${scherm === n ? 'actief' : ''}">${t}</button>`).join('') +
    `<span class="rechts">Ingelogd: <b>${esc(HUIDIG.naam)}</b> (${rolNaam()}) · ${modus === 'oefen' ? '' : '<a href="#" id="navOefen">oefenen</a> · '}${isFA() && modus !== 'oefen' ? '<a href="#" id="navWw">wachtwoord</a> · ' : ''}<a href="#" id="navUit">uitloggen</a></span>`;
  $$('[data-nav]', nav).forEach(b => b.onclick = () => { zoekTekst = ''; toon(b.dataset.nav); });
  $('#navUit').onclick = e => { e.preventDefault(); uitloggen(); };
  if ($('#navOefen')) $('#navOefen').onclick = e => { e.preventDefault(); oefenenStarten(); };
  if ($('#navWw')) $('#navWw').onclick = e => { e.preventDefault(); wachtwoordWijzigen(gebruikerRecord(), false); };
  if (modus === 'oefen') {
    nav.insertAdjacentHTML('afterend', '<div id="testbalk">OEFENEN: je werkt in een kopie van de gegevens. Niets wordt bewaard en collega\'s merken er niets van. <button id="oefenStop">Stoppen met oefenen</button></div>');
    $('#oefenStop').onclick = oefenenStoppen;
  }
}

// ---------- start, inloggen ----------
function schermStart(el) {
  const ok = fsOndersteund(), beheer = location.hash === '#beheer';
  el.innerHTML = `<div class="kaart" style="max-width:640px"><h1>Wagenparkbeheer</h1>
    ${ok ? '' : '<div class="melding fout">Open de app in <b>Microsoft Edge</b> of <b>Google Chrome</b>.</div>'}
    <div id="startTekst"><p>Een ogenblik…</p></div>
    <div class="knoppen"><button class="primair" id="bStart" style="font-size:16px;padding:10px 24px" ${ok ? '' : 'disabled'}>Start</button></div>
    ${beheer ? '<div class="kaart" style="margin-top:16px"><h3>Applicatiebeheer</h3><div class="knoppen"><button id="bOpen">Ander databestand kiezen</button><button class="gevaar" id="bNieuw">Nieuw databestand aanmaken</button></div></div>' : ''}<p class="klein" style="margin-top:20px">Versie ${APP_VERSIE}</p></div>`;
  const zet = html => { $('#startTekst').innerHTML = html; };
  idb.get('laatste').then(async h => {
    if (!ok) return zet('');
    if (!h) {
      zet(`<p>Je gebruikt de app voor het eerst op deze computer. Klik op <b>Start</b> en kies <b>één keer</b> het bestand <b>${DATABESTAND}</b> in de map <b>${esc(DATAMAP)}</b>.</p>
        <p class="klein">Vraagt de browser daarna om toestemming? Kies <b>Bij elk bezoek toestaan</b>.</p>
        <p class="klein">Bestaat er nog geen databestand (eerste keer, applicatiebeheerder)? Klik dan op <a href="#" id="bEersteKeer">Nieuw databestand aanmaken</a>.</p>`);
      $('#bStart').onclick = () => openBestand();
      $('#bEersteKeer').onclick = e => { e.preventDefault(); nieuwDialoog(); };
      return;
    }
    zet('<p>Klik op <b>Start</b> om te beginnen.</p>');
    $('#bStart').onclick = () => openBestand(h);
    try { if (!beheer && (await h.queryPermission({ mode: 'readwrite' })) === 'granted') { DATA = await leesBestand(h); bestandHandle = h; modus = 'bestand'; naLaden(); } } catch { }
  });
  if (!beheer) return;
  $('#bOpen').onclick = () => openBestand();
  $('#bNieuw').onclick = nieuwDialoog;
}
function nieuwDialoog() {
  dialoog(`<h2>Nieuw databestand aanmaken</h2><div class="melding fout">Alleen voor de applicatiebeheerder, en maar <b>één keer</b>. Een bestaand bestand wordt nooit overschreven.</div>
    <p>Het bestand krijgt de voertuigen uit de Excel (zonder bedragen). Sla het op als <b>${DATABESTAND}</b> in <b>${esc(DATAMAP)}</b>.</p><p>Typ <b>NIEUW</b> om door te gaan.</p><input id="dCode" autocomplete="off" style="width:200px">
    <div class="knoppen" style="margin-top:12px"><button class="primair" id="dOk" disabled>Nieuw databestand aanmaken</button><button id="dAnn">Annuleren</button></div>`, d => {
    $('#dCode', d).oninput = e => { $('#dOk', d).disabled = e.target.value.trim().toUpperCase() !== 'NIEUW'; };
    $('#dOk', d).onclick = () => { sluitDialoog(); nieuwBestand(); };
    $('#dAnn', d).onclick = sluitDialoog;
  });
}
window.addEventListener('hashchange', () => { if (!HUIDIG) toon('start'); });
function schermEersteBeheerder(el) {
  el.innerHTML = `<div class="kaart" style="max-width:620px"><h1>Eerste applicatiebeheerder</h1>
    <p>Dit databestand heeft nog niemand met een wachtwoord. Maak eerst je eigen account. Je wordt financieel adviseur én applicatiebeheerder. Daarna voeg je collega's toe (menu Gebruikers).</p>
    <div class="veld"><label>Naam (zoals in het logboek)</label><input id="eNaam" style="width:300px"></div>
    <div class="veld"><label>Wachtwoord (minimaal 8 tekens)</label><input id="ePw1" type="password" autocomplete="new-password" style="width:300px"></div>
    <div class="veld"><label>Nog een keer</label><input id="ePw2" type="password" autocomplete="new-password" style="width:300px"></div>
    <div class="knoppen" style="margin-top:12px"><button class="primair" id="eOk">Account aanmaken</button></div></div>`;
  $('#eOk').onclick = async () => {
    const naam = $('#eNaam').value.trim(), a = $('#ePw1').value;
    if (!naam) return melding('Naam', 'Vul je naam in.');
    if (a.length < 8) return melding('Wachtwoord', 'Kies een wachtwoord van minimaal 8 tekens.');
    if (a !== $('#ePw2').value) return melding('Wachtwoord', 'De wachtwoorden zijn niet gelijk.');
    const g = { id: uid(), naam, beheer: true, actief: true, aangemaakt: nu(), laatstIngelogd: nu() };
    await zetWachtwoord(g, a); DATA.gebruikers.push(g);
    HUIDIG = { ...g, rol: 'fa' }; sessionStorage.setItem(sessieSleutel(), g.id); sessionStorage.setItem('wp-beheer', '1');
    logRegel('Gebruiker toegevoegd', '', naam + ' is eerste applicatiebeheerder');
    await bewaarNu(); naInloggen();
  };
}
function schermLogin(el) {
  const fa = DATA.gebruikers.filter(g => g.actief !== false && g.hash).sort((a, b) => a.naam.localeCompare(b.naam));
  let laatste = ''; try { laatste = localStorage.getItem('wp-laatste-gebruiker') || ''; } catch { }
  el.innerHTML = `<div class="kaart" style="max-width:560px"><h1>Wie werkt er?</h1>
    ${modus === 'lezen' ? '<div class="melding waarschuwing">Je hebt alleen leesrechten op het databestand. Je kunt raadplegen.</div>' : `
    <p class="klein">Financieel adviseurs (wijzigen) en applicatiebeheerders loggen in met hun wachtwoord.</p>
    <div class="veld"><label>Naam</label><select id="lNaam" style="width:300px">${fa.map(g => `<option value="${g.id}" ${g.id === laatste ? 'selected' : ''}>${esc(g.naam)}</option>`).join('')}</select></div>
    <div class="veld"><label>Wachtwoord</label><input id="lPw" type="password" autocomplete="current-password" style="width:300px"></div>
    <div class="veld" id="lBeheerVeld" style="display:none"><label><input type="checkbox" id="lBeheer"> Inloggen als applicatiebeheerder (ook gebruikers beheren)</label></div>
    <div class="klein" id="lFout" style="color:var(--rood)"></div>
    <div class="knoppen" style="margin-top:12px"><button class="primair" id="lOk">Inloggen</button></div>
    <p class="klein">Wachtwoord vergeten? Vraag een applicatiebeheerder om een tijdelijk wachtwoord.</p>`}</div>
    <div class="kaart" style="max-width:560px"><h3>Alleen raadplegen</h3><p class="klein">Voor alle belanghebbenden: alles bekijken, afdrukken en als PDF opslaan. Geen wachtwoord nodig.</p>
    <div class="knoppen"><button id="lRaad">Alleen raadplegen</button></div>
    <p class="klein">Databestand: <b>${esc(bestandHandle.name)}</b>${DATA.bewaard ? ' · laatst bewaard ' + tijdNL(DATA.bewaard) + (DATA.bewaardDoor ? ' door ' + esc(DATA.bewaardDoor) : '') : ''}</p></div>`;
  $('#lRaad').onclick = () => { HUIDIG = { naam: 'raadplegen', rol: 'raadplegen' }; sessionStorage.setItem(sessieSleutel(), 'raadplegen'); naInloggen(); };
  if (modus === 'lezen') return;
  const beheerVeld = () => { const g = fa.find(x => x.id === $('#lNaam').value); $('#lBeheerVeld').style.display = g?.beheer ? '' : 'none'; if (!g?.beheer) $('#lBeheer').checked = false; };
  $('#lNaam').onchange = beheerVeld; beheerVeld();
  const ok = async () => {
    const g = fa.find(x => x.id === $('#lNaam').value); if (!g) return;
    if ((await hashWachtwoord($('#lPw').value, g.zout)) !== g.hash) { $('#lFout').textContent = 'Naam of wachtwoord onjuist.'; return; }
    try { localStorage.setItem('wp-laatste-gebruiker', g.id); } catch { }
    sessionStorage.setItem('wp-beheer', g.beheer && $('#lBeheer').checked ? '1' : '0');
    if (await ververs()) { }
    const rec = DATA.gebruikers.find(x => x.id === g.id) || g;
    if (rec.moetWijzigen) return wachtwoordWijzigen(rec, true);
    rec.laatstIngelogd = nu(); HUIDIG = { ...rec, rol: 'fa' }; sessionStorage.setItem(sessieSleutel(), rec.id);
    await bewaarNu(); naInloggen();
  };
  $('#lOk').onclick = ok; $('#lPw').onkeydown = e => { if (e.key === 'Enter') ok(); };
  $('#lPw').focus();
}
function wachtwoordWijzigen(g, verplicht) {
  dialoog(`<h2>${verplicht ? 'Kies een eigen wachtwoord' : 'Wachtwoord wijzigen'}</h2>${verplicht ? '<p>Je hebt een tijdelijk wachtwoord gekregen. Kies nu je eigen wachtwoord.</p>' : ''}
    <div class="veld"><label>Nieuw wachtwoord (minimaal 8 tekens)</label><input id="wPw1" type="password" autocomplete="new-password"></div>
    <div class="veld"><label>Nog een keer</label><input id="wPw2" type="password" autocomplete="new-password"></div>
    <div class="knoppen" style="margin-top:12px"><button class="primair" id="wOk">Opslaan</button><button id="wAnn">Annuleren</button></div>`, d => {
    $('#wAnn', d).onclick = sluitDialoog;
    $('#wOk', d).onclick = async () => {
      const a = $('#wPw1', d).value;
      if (a.length < 8) return alert('Minimaal 8 tekens.');
      if (a !== $('#wPw2', d).value) return alert('De wachtwoorden zijn niet gelijk.');
      await ververs(); const rec = DATA.gebruikers.find(x => x.id === g.id); if (!rec) return;
      await zetWachtwoord(rec, a); rec.moetWijzigen = false; rec.laatstIngelogd = nu();
      HUIDIG = { ...rec, rol: 'fa' }; sessionStorage.setItem(sessieSleutel(), rec.id);
      logRegel('Wachtwoord gewijzigd', '', rec.naam); sluitDialoog();
      await bewaarNu();
      if (verplicht) naInloggen(); else melding('Klaar', 'Je wachtwoord is gewijzigd.');
    };
  });
}

// ---------- dashboard ----------
function schermDashboard(el) {
  const jr = LJ(), nuL = inGebruik(), lop = gepland().filter(g => g.vervangJaar <= jr), toek = gepland().filter(g => g.vervangJaar > jr);
  const nogPlannen = nuL.filter(v => !opvolger(v) && !v.geenVervanging && einde(v) && einde(v) <= jr + HORIZON).length;
  const tegel = (n, t, getal, uitleg) => `<button class="tegel" data-ga="${n}"><b>${t}</b><span class="getal">${getal}</span><span>${uitleg}</span></button>`;
  el.innerHTML = `<h1>Wagenparkbeheer ${jr}</h1>
    <p class="klein">Welke voertuigen hebben we, met welke constructie, hoe lang gaan ze mee en wanneer vervangen we ze. Bedragen staan in de kredieten- en activa-administratie.</p>
    <div class="tegels">
      ${tegel('nu', 'Wagenpark ' + jr, nuL.length, 'voertuigen in gebruik')}
      ${tegel('lopend', 'Vervangingen ' + jr, lop.length, 'gepland in het lopende jaar')}
      ${tegel('toekomst', 'Vervangingen ' + (jr + 1) + ' e.v.', toek.length, 'gepland in volgende jaren')}
      ${tegel('buiten', 'Buiten gebruik', buitenGebruik().length, 'voertuigen buiten gebruik gesteld')}
      ${tegel('oud', 'Oude lijst', '', 'de oude Excel-lijst, bewaard om op terug te vallen')}
    </div>
    ${nogPlannen && magMuteren() ? `<div class="melding waarschuwing">${nogPlannen} voertuig(en) bereiken binnen ${HORIZON} jaar het einde van de levensduur, maar hebben geen geplande vervanging (oranje in Wagenpark ${jr}).</div>` : ''}
    ${magMuteren() ? `<div class="kaart"><h3>Muteren (financieel adviseur)</h3><div class="knoppen">
      <button id="dVervang">Vervanging plannen</button><button id="dUitbr">Extra voertuig plannen (uitbreiding)</button><button id="dToev">Voertuig toevoegen dat al in gebruik is</button></div>
      <p class="klein">In gebruik nemen, wijzigen, schrappen en buiten gebruik stellen: klik in een lijst op het voertuig.</p></div>` : ''}
    ${isBeheer() ? `<div class="kaart"><h3>Applicatiebeheer</h3><div class="knoppen"><button id="dGebr">Gebruikers en instellingen</button><button id="dKopie">Reservekopie downloaden</button></div></div>` : ''}
    <p class="klein">Lopend jaar = het kalenderjaar. Vervangingen worden automatisch gepland zodra de levensduur binnen ${HORIZON} jaar afloopt (een te laat voertuig: volgend jaar).</p>`;
  $$('[data-ga]', el).forEach(b => b.onclick = () => toon(b.dataset.ga));
  if ($('#dVervang')) {
    $('#dVervang').onclick = kiesVoorVervanging;
    $('#dUitbr').onclick = () => formulierGepland(null);
    $('#dToev').onclick = () => formulierInGebruik(null);
  }
  if ($('#dGebr')) { $('#dGebr').onclick = () => toon('gebruikers'); $('#dKopie').onclick = reservekopie; }
}

// ---------- lijsten ----------
function lijstKop(el, titel, uitleg) {
  return `<div class="terugbalk noprint"><button data-ga="dashboard">Dashboard</button><button id="lPrint">Afdrukken</button><button id="lPdf">PDF</button>
    <input id="lZoek" placeholder="Zoeken (V-nummer, kenteken, merk, doel…)" style="width:280px" value="${esc(zoekTekst)}"></div>
    <h1>${esc(titel)}</h1>${uitleg ? `<p class="klein">${uitleg}</p>` : ''}`;
}
function koppelLijst(el, titel) {
  $$('[data-ga]', el).forEach(b => b.onclick = () => toon(b.dataset.ga));
  $('#lPrint', el).onclick = () => window.print();
  $('#lPdf', el).onclick = () => maakPdf(titel);
  const z = $('#lZoek', el);
  z.oninput = () => { zoekTekst = z.value; filter(el); };
  filter(el);
  $$('tr[data-id]', el).forEach(tr => tr.onclick = () => voertuigKaart(vMetId(tr.dataset.id)));
}
function filter(el) {
  const q = zoekTekst.trim().toLowerCase();
  $$('table.lijst tbody tr[data-id]', el).forEach(tr => { tr.style.display = !q || tr.textContent.toLowerCase().includes(q) ? '' : 'none'; });
}
const td = (x, cls = '') => `<td class="${cls}">${esc(x)}</td>`;
const vervangtTekst = g => { const o = vMetId(g.vervangt); return !g.vervangt ? 'uitbreiding (nieuw voertuig)' : !o ? '(onbekend)' : o.nr + (o.kent ? ' · ' + o.kent : '') + (o.merk ? ' · ' + o.merk : '') + (o.status === 'buiten gebruik' ? ' (al buiten gebruik)' : ''); };
function schermNu(el) {
  const jr = LJ(), titel = 'Wagenpark ' + jr + ' (in gebruik)';
  const kop = ['V-nummer', 'Kenteken', 'Merk en type', 'Gebruiksdoel', 'Berijder / afdeling', 'Constructie', 'Aanschafjaar', 'In gebruik sinds', 'Levensduur', 'Einde levensduur', 'Vervanging gepland', 'Kredietnr.', 'Activanr.', 'Exploitatienr.', 'Opmerking'];
  let h = lijstKop(el, titel, 'Klik op een voertuig voor alle gegevens' + (magMuteren() ? ' en om te wijzigen.' : '.') + ' Oranje = levensduur loopt binnen ' + HORIZON + ' jaar af en er is nog geen vervanging gepland. Rood = einde levensduur voorbij.');
  h += `<table class="lijst"><thead><tr>${kop.map(k => `<th>${k}</th>`).join('')}</tr></thead><tbody>`;
  for (const v of inGebruik()) {
    const e = einde(v), g = opvolger(v);
    const plan = g ? g.vervangJaar + ' (' + g.nr + ')' : v.geenVervanging ? 'niet vervangen' : '';
    const pcls = !g && !v.geenVervanging && e && e <= jr + HORIZON ? 'or' : '';
    h += `<tr class="klik" data-id="${v.id}">` + td(v.nr) + td(v.kent) + td(v.merk) + td(v.doel) + td(v.ber) + td(v.constr) + td(v.jaar) + td(nlDatum(v.inGebruik)) + td(v.lev) +
      td(e, e && e <= jr ? 'rd' : '') + td(plan, pcls) + td(v.kred) + td(v.activa) + td(v.expl) + td(v.opm) + '</tr>';
  }
  el.innerHTML = h + `</tbody></table><p class="klein">${inGebruik().length} voertuigen in gebruik.</p>`;
  koppelLijst(el, titel);
}
function geplandTabel(lijst, metJaarkop) {
  const jr = LJ();
  const kop = ['V-nummer (nieuw)', 'Vervangt', 'Gebruiksdoel', 'Constructie', 'Levensduur', 'Gepland in', 'Berijder / afdeling', 'Kredietnr.', 'Activanr.', 'Exploitatienr.', 'Opmerking'];
  let h = `<table class="lijst"><thead><tr>${kop.map(k => `<th>${k}</th>`).join('')}</tr></thead><tbody>`, vorig = null;
  for (const g of lijst) {
    if (metJaarkop && g.vervangJaar !== vorig) { vorig = g.vervangJaar; h += `<tr class="jaarkop"><td colspan="${kop.length}">${esc(vorig)} (${lijst.filter(x => x.vervangJaar === vorig).length})</td></tr>`; }
    h += `<tr class="klik" data-id="${g.id}">` + td(g.nr) + td(vervangtTekst(g)) + td(g.doel) + td(g.constr) + td(g.lev) + td(g.vervangJaar, g.vervangJaar < jr ? 'rd' : '') + td(g.ber) +
      td(g.kred) + td(g.activa) + td(g.expl) + td(g.opm) + '</tr>';
  }
  return h + '</tbody></table>';
}
function schermLopend(el) {
  const jr = LJ(), titel = 'Geplande vervangingen ' + jr, lijst = gepland().filter(g => g.vervangJaar <= jr);
  el.innerHTML = lijstKop(el, titel, 'Voertuigen die we dit jaar vervangen of extra aanschaffen.' + (magMuteren() ? ' Klik op een voertuig om het in gebruik te nemen, te wijzigen of te schrappen.' : '') + ' Rood = gepland in een eerder jaar en nog niet in gebruik genomen.') +
    geplandTabel(lijst, false) + `<p class="klein">${lijst.length} geplande vervangingen.</p>`;
  koppelLijst(el, titel);
}
function schermToekomst(el) {
  const jr = LJ(), titel = 'Geplande vervangingen ' + (jr + 1) + ' en later', lijst = gepland().filter(g => g.vervangJaar > jr);
  el.innerHTML = lijstKop(el, titel, 'Per jaar. Automatisch gepland = einde levensduur; met de hand aan te passen (klik op een voertuig).') + geplandTabel(lijst, true) + `<p class="klein">${lijst.length} geplande vervangingen.</p>`;
  koppelLijst(el, titel);
}
const datumSleutel = x => !x ? '' : /^\d{4}$/.test(String(x)) ? x + '-01-01' : String(x);
function schermBuiten(el) {
  const titel = 'Voertuigen buiten gebruik', lijst = buitenGebruik().sort((a, b) => datumSleutel(b.buitenDatum).localeCompare(datumSleutel(a.buitenDatum)) || cmpNr(a, b));
  const kop = ['V-nummer', 'Kenteken', 'Merk en type', 'Gebruiksdoel', 'Constructie', 'Aanschafjaar', 'Datum buiten gebruik', 'Reden', 'Kredietnr.', 'Activanr.', 'Opmerking'];
  let h = lijstKop(el, titel, 'Nieuwste eerst. Geel = datum onbekend, aanvullen. Oude regels hebben alleen een jaar.') + `<table class="lijst"><thead><tr>${kop.map(k => `<th>${k}</th>`).join('')}</tr></thead><tbody>`;
  for (const v of lijst) h += `<tr class="klik" data-id="${v.id}">` + td(v.nr) + td(v.kent) + td(v.merk) + td(v.doel) + td(v.constr) + td(v.jaar) + td(waarde(v, 'buitenDatum'), v.buitenDatum ? '' : 'or') + td(v.reden) + td(v.kred) + td(v.activa) + td(v.opm) + '</tr>';
  el.innerHTML = h + `</tbody></table><p class="klein">${lijst.length} voertuigen buiten gebruik.</p>`;
  koppelLijst(el, titel);
}
function schermOud(el) {
  const [kop, ...rijen] = DATA.oudeLijst, titel = 'Oude lijst voertuigen (Excel)';
  let h = lijstKop(el, titel, 'De oude lijst uit de Excel, ongewijzigd bewaard. Alleen om op terug te vallen bij een probleem; hier wordt niets gewijzigd.') +
    `<table class="lijst"><thead><tr>${(kop || []).map(k => `<th>${esc(k)}</th>`).join('')}</tr></thead><tbody>`;
  rijen.forEach((r, i) => { h += `<tr data-id="oud${i}">` + r.map(x => td(typeof x === 'number' && Math.abs(x) >= 1000 && !/^7\d{6}$/.test(String(x)) ? x.toLocaleString('nl-NL') : x)).join('') + '</tr>'; });
  el.innerHTML = h + '</tbody></table>';
  koppelLijst(el, titel);
  $$('tr[data-id]', el).forEach(tr => tr.onclick = null);
}
function schermLogboek(el) {
  const titel = 'Logboek';
  let h = lijstKop(el, titel, 'Alle wijzigingen, nieuwste eerst.') + '<table class="lijst"><thead><tr><th>Tijd</th><th>Wie</th><th>Actie</th><th>V-nummer</th><th>Details</th></tr></thead><tbody>';
  DATA.log.slice().reverse().forEach((r, i) => { h += `<tr data-id="log${i}">` + td(tijdNL(r.t)) + td(r.wie) + td(r.actie) + td(r.nr) + td(r.tekst) + '</tr>'; });
  el.innerHTML = h + '</tbody></table>';
  koppelLijst(el, titel);
  $$('tr[data-id]', el).forEach(tr => tr.onclick = null);
}
function maakPdf(titel) {
  if (!window.jspdf) return melding('PDF', 'PDF-module niet geladen.');
  const { jsPDF } = window.jspdf, doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' }), datum = nlDatum(isoVandaag());
  doc.setFontSize(13); doc.setTextColor(0, 32, 96); doc.text(titel, 10, 13);
  doc.setFontSize(8); doc.setTextColor(90); doc.text('Wagenparkbeheer · stand ' + datum, 10, 18);
  const tb = $('#inhoud table.lijst');
  doc.autoTable({ html: tb, startY: 22, useCss: false, theme: 'grid', margin: { left: 8, right: 8, top: 12, bottom: 12 },
    styles: { fontSize: 6.5, cellPadding: 0.8, overflow: 'linebreak', lineColor: [210, 210, 210], lineWidth: 0.1, textColor: [30, 30, 30] },
    headStyles: { fillColor: [180, 198, 231], textColor: [0, 32, 96], fontStyle: 'italic' },
    didParseCell: d => {
      const c = d.cell.raw; if (!c || d.section !== 'body') return;
      const tr = c.parentElement; if (tr && tr.style.display === 'none') { d.cell.text = ''; }
      if (tr?.classList.contains('jaarkop')) { d.cell.styles.fontStyle = 'bold'; d.cell.styles.fillColor = [242, 242, 242]; }
      if (c.classList?.contains('or')) d.cell.styles.fillColor = [255, 242, 204];
      if (c.classList?.contains('rd')) { d.cell.styles.fillColor = [253, 233, 233]; d.cell.styles.textColor = [192, 0, 0]; }
    },
    willDrawCell: d => { const tr = d.cell.raw?.parentElement; if (d.section === 'body' && tr && tr.style.display === 'none') return false; },
    didDrawPage: () => { doc.setFontSize(7); doc.setTextColor(120); doc.text('Pagina ' + doc.internal.getNumberOfPages(), 287, 205, { align: 'right' }); }
  });
  doc.save(titel + ' ' + datum + '.pdf');
}

// ---------- voertuigkaart (raadplegen + acties) ----------
function voertuigKaart(v) {
  if (!v) return;
  const velden = v.status === 'gepland' ? ['nr', 'doel', 'constr', 'lev', 'vervangJaar', 'ber', 'merk', 'kred', 'activa', 'expl', 'opm']
    : v.status === 'buiten gebruik' ? ['nr', 'kent', 'merk', 'doel', 'constr', 'jaar', 'inGebruik', 'lev', 'buitenDatum', 'reden', 'kred', 'activa', 'expl', 'opm']
      : ['nr', 'kent', 'merk', 'doel', 'ber', 'constr', 'jaar', 'inGebruik', 'lev', 'kred', 'activa', 'expl', 'opm'];
  const e = einde(v), g = opvolger(v);
  let extra = '';
  if (v.status === 'gepland') extra = `<dt>Vervangt</dt><dd>${esc(vervangtTekst(v))}</dd><dt>Planning</dt><dd>${v.auto ? 'automatisch (einde levensduur)' : 'met de hand'}</dd>`;
  if (v.status === 'in gebruik') extra = `<dt>Einde levensduur</dt><dd>${esc(e ?? 'onbekend (aanschafjaar of levensduur ontbreekt)')}</dd><dt>Vervanging</dt><dd>${g ? esc(g.nr + ' gepland in ' + g.vervangJaar) : v.geenVervanging ? 'niet vervangen (geschrapt)' : 'nog niet gepland'}</dd>`;
  const hist = V().filter(x => basis(x.nr) === basis(v.nr) && x !== v).sort(cmpNr);
  const statusTxt = { 'in gebruik': 'In gebruik', gepland: 'Gepland (nog aan te schaffen)', 'buiten gebruik': 'Buiten gebruik' }[v.status];
  const m = magMuteren();
  dialoog(`<h2>${esc(v.nr)} · ${esc(statusTxt)}</h2><dl class="kaartgeg">${velden.map(k => `<dt>${VELD[k]}</dt><dd>${esc(waarde(v, k)) || '<span class="klein">–</span>'}</dd>`).join('')}${extra}</dl>
    ${hist.length ? `<h3>Andere voertuigen met ${esc(basis(v.nr))}</h3><div class="klein">${hist.map(x => esc(x.nr + ' · ' + (x.kent || '') + ' · ' + (x.merk || '') + ' · ' + x.status)).join('<br>')}</div>` : ''}
    <div class="knoppen" style="margin-top:14px">
      ${m && v.status === 'gepland' ? '<button class="primair" id="kIn">In gebruik nemen</button><button id="kWijz">Wijzigen</button><button class="gevaar" id="kSchrap">Schrappen</button>' : ''}
      ${m && v.status === 'in gebruik' ? `<button id="kWijz">Wijzigen</button>${g ? '' : '<button id="kPlan">Vervanging plannen</button>'}<button class="gevaar" id="kBuiten">Buiten gebruik stellen</button>` : ''}
      ${m && v.status === 'buiten gebruik' ? '<button id="kWijz">Wijzigen</button>' : ''}
      <button id="kSluit">Sluiten</button></div>`, d => {
    $('#kSluit', d).onclick = sluitDialoog;
    if ($('#kIn', d)) $('#kIn', d).onclick = () => inGebruikNemen(v);
    if ($('#kSchrap', d)) $('#kSchrap', d).onclick = () => schrappen(v);
    if ($('#kPlan', d)) $('#kPlan', d).onclick = () => formulierGepland(null, v);
    if ($('#kBuiten', d)) $('#kBuiten', d).onclick = () => buitenGebruikStellen(v);
    if ($('#kWijz', d)) $('#kWijz', d).onclick = () => v.status === 'gepland' ? formulierGepland(v) : v.status === 'in gebruik' ? formulierInGebruik(v) : formulierBuiten(v);
  }, true);
}

// ---------- formulieren ----------
function keuzes(k) {      // bestaande waarden als keuzelijst (datalist): kiezen of zelf typen
  const s = new Set(V().map(v => v[k]).filter(x => !leeg(x)).map(String));
  return [...s].sort((a, b) => a.localeCompare(b, 'nl'));
}
function veldHtml(k, w, opties = {}) {
  const id = 'f_' + k, val = esc(w ?? '');
  let inp;
  if (k === 'constr') inp = `<select id="${id}"><option value=""></option>${CONSTR.map(c => `<option ${c === w ? 'selected' : ''}>${c}</option>`).join('')}</select>`;
  else if (k === 'inGebruik' || (k === 'buitenDatum' && (!w || /^\d{4}-/.test(w)))) inp = `<input id="${id}" type="date" value="${val}">`;
  else if (k === 'opm' || k === 'reden') inp = `<input id="${id}" value="${val}">`;
  else if (['doel', 'ber', 'merk'].includes(k)) inp = `<input id="${id}" list="dl_${k}" value="${val}"><datalist id="dl_${k}">${keuzes(k).map(x => `<option value="${esc(x)}">`).join('')}</datalist>`;
  else inp = `<input id="${id}" value="${val}" ${GETAL.includes(k) ? 'inputmode="numeric"' : ''} ${opties.ro ? 'readonly style="background:var(--grijs)"' : ''}>`;
  return `<div class="veld"><label>${VELD[k]}${opties.verplicht ? ' *' : ''}</label>${inp}</div>`;
}
function leesVeld(d, k) {
  const el = $('#f_' + k, d); if (!el) return undefined;
  const s = el.value.trim(); if (s === '') return null;
  if (GETAL.includes(k)) return Number(s);
  if (['kred', 'activa', 'expl'].includes(k) && /^\d+$/.test(s) && !s.startsWith('0')) return Number(s);
  return s;
}
function formulier(titel, velden, start, opties, opslaan, uitleg = '') {
  dialoog(`<h2>${esc(titel)}</h2>${uitleg ? `<p class="klein">${uitleg}</p>` : ''}<div class="velden">${velden.map(k => veldHtml(k, start[k], { verplicht: (opties.verplicht || []).includes(k), ro: (opties.ro || []).includes(k) })).join('')}</div>
    <div id="fFout" class="melding fout" style="display:none"></div>
    <div class="knoppen" style="margin-top:12px"><button class="primair" id="fOk">Opslaan</button><button id="fAnn">Annuleren</button></div>`, d => {
    $('#fAnn', d).onclick = sluitDialoog;
    $('#fOk', d).onclick = async () => {
      const w = {}; for (const k of velden) w[k] = leesVeld(d, k);
      const fout = [];
      for (const k of opties.verplicht || []) if (leeg(w[k])) fout.push(VELD[k] + ' invullen.');
      for (const k of GETAL) if (w[k] !== undefined && w[k] !== null && !(Number.isInteger(w[k]) && w[k] >= 0)) fout.push(VELD[k] + ': vul een heel getal in.');
      if (w.jaar && (w.jaar < 1950 || w.jaar > LJ() + 1)) fout.push('Aanschafjaar klopt niet.');
      if (w.vervangJaar && (w.vervangJaar < 2000 || w.vervangJaar > LJ() + 30)) fout.push('Gepland vervangen in: kies een jaar.');
      if (fout.length) { $('#fFout', d).style.display = ''; $('#fFout', d).innerHTML = fout.map(esc).join('<br>'); return; }
      sluitDialoog();
      await wijziging(() => opslaan(w));
    };
    $('input,select', d)?.focus();
  }, true);
}
function verschillen(v, w) {
  const r = [];
  for (const k in w) if (String(v[k] ?? '') !== String(w[k] ?? '')) { r.push(VELD[k] + ': ' + (waarde(v, k) || '(leeg)') + ' → ' + (waarde(w, k) || '(leeg)')); }
  return r;
}
function nrVrij(nr, eigen) { return !V().some(x => x !== eigen && String(x.nr).toUpperCase() === String(nr).toUpperCase()); }
// Voertuig in gebruik: toevoegen (al in gebruik) of wijzigen
function formulierInGebruik(v) {
  const nieuw = !v, start = v || { nr: nummer(nieuwBasis(), 1), constr: '', inGebruik: '' };
  const velden = ['nr', 'kent', 'merk', 'doel', 'ber', 'constr', 'jaar', 'inGebruik', 'lev', 'kred', 'activa', 'expl', 'opm'];
  formulier(nieuw ? 'Voertuig toevoegen (al in gebruik)' : 'Wijzigen ' + v.nr, velden, start, { verplicht: ['nr', 'doel', 'constr', 'jaar', 'lev'] }, w => {
    if (!/^V\d{2,3}(-\d{2})?$/i.test(w.nr)) { melding('V-nummer', 'Gebruik de vorm V05-01.'); return false; }
    w.nr = w.nr.toUpperCase();
    if (!nrVrij(w.nr, v)) { melding('V-nummer', w.nr + ' bestaat al.'); return false; }
    if (nieuw) {
      V().push({ id: uid(), ...w, status: 'in gebruik' }); logRegel('Voertuig toegevoegd (in gebruik)', w.nr, [w.kent, w.merk, w.constr].filter(Boolean).join(' · '));
    } else {
      const vs = verschillen(v, w); if (!vs.length) return false;
      Object.assign(v, w); logRegel('Voertuig gewijzigd', v.nr, vs.join('; '));
    }
  }, nieuw ? 'Voor een voertuig dat al rijdt maar nog niet in de lijst staat. Een nieuw voertuig dat nog moet komen: "Extra voertuig plannen".' : '');
}
// Gepland voertuig: vervanging plannen (oud = voertuig dat vervangen wordt), extra voertuig plannen (geen oud) of wijzigen
function formulierGepland(g, oud = null) {
  const jr = LJ(), nieuw = !g;
  const start = g || (oud ? { nr: nummer(basis(oud.nr), maxVolg(basis(oud.nr)) + 1), doel: oud.doel, constr: oud.constr, lev: oud.lev, ber: oud.ber, expl: oud.constr === 'Koop' ? null : oud.expl, vervangJaar: Math.max(einde(oud) || jr + 1, jr + 1) }
    : { nr: nummer(nieuwBasis(), 1), vervangJaar: jr + 1 });
  const velden = ['nr', 'doel', 'constr', 'lev', 'vervangJaar', 'ber', 'merk', 'kred', 'activa', 'expl', 'opm'];
  const titel = nieuw ? (oud ? 'Vervanging plannen voor ' + oud.nr : 'Extra voertuig plannen (uitbreiding)') : 'Wijzigen ' + g.nr + ' (gepland)';
  formulier(titel, velden, start, { verplicht: ['doel', 'constr', 'vervangJaar'], ro: ['nr'] }, w => {
    if (nieuw) {
      if (!nrVrij(w.nr)) w.nr = oud ? nummer(basis(oud.nr), maxVolg(basis(oud.nr)) + 1) : nummer(nieuwBasis(), 1);
      if (oud) delete oud.geenVervanging;
      V().push({ id: uid(), ...w, kent: '', jaar: null, inGebruik: null, status: 'gepland', vervangt: oud ? oud.id : null, auto: false });
      logRegel(oud ? 'Vervanging gepland' : 'Extra voertuig gepland', w.nr, (oud ? 'vervangt ' + oud.nr + ' · ' : '') + 'in ' + w.vervangJaar + ' · ' + w.constr);
    } else {
      const vs = verschillen(g, w); if (!vs.length) return false;
      if (w.vervangJaar !== g.vervangJaar) g.auto = false;          // met de hand gekozen jaar blijft staan
      Object.assign(g, w); logRegel('Geplande vervanging gewijzigd', g.nr, vs.join('; '));
    }
  }, oud ? `${esc(oud.nr)} (${esc(oud.kent || '')} ${esc(oud.merk || '')}): einde levensduur ${esc(einde(oud) ?? 'onbekend')}.` : nieuw ? 'Een voertuig dat erbij komt (geen vervanging). Het krijgt een nieuw V-nummer.' : 'Pas je het jaar aan, dan blijft dat jaar staan (geen automatische planning meer voor dit voertuig).');
}
function formulierBuiten(v) {
  const velden = ['kent', 'merk', 'doel', 'constr', 'jaar', 'buitenDatum', 'reden', 'kred', 'activa', 'opm'];
  formulier('Wijzigen ' + v.nr + ' (buiten gebruik)', velden, v, {}, w => {
    const vs = verschillen(v, w); if (!vs.length) return false;
    Object.assign(v, w); logRegel('Voertuig (buiten gebruik) gewijzigd', v.nr, vs.join('; '));
  });
}
function kiesVoorVervanging() {
  const lijst = inGebruik().filter(v => !opvolger(v));
  dialoog(`<h2>Vervanging plannen</h2><p class="klein">Kies het voertuig dat vervangen wordt. Voertuigen die al een geplande vervanging hebben, staan er niet bij.</p>
    <input id="kzZoek" placeholder="Zoeken…" style="width:100%;margin-bottom:6px"><div style="max-height:55vh;overflow:auto">${lijst.map(v => `<div class="kz" data-id="${v.id}">${esc(v.nr)} · ${esc(v.kent)} · ${esc(v.merk)} · ${esc(v.doel)} · einde levensduur ${esc(einde(v) ?? '?')}</div>`).join('')}</div>
    <div class="knoppen" style="margin-top:10px"><button id="kzAnn">Annuleren</button></div>`, d => {
    $('#kzAnn', d).onclick = sluitDialoog;
    $$('.kz', d).forEach(x => x.onclick = () => formulierGepland(null, vMetId(x.dataset.id)));
    const z = $('#kzZoek', d); z.focus(); z.oninput = () => { const q = z.value.toLowerCase(); $$('.kz', d).forEach(x => { x.style.display = x.textContent.toLowerCase().includes(q) ? '' : 'none'; }); };
  }, true);
}

// ---------- acties ----------
function inGebruikNemen(g) {
  const oud = vMetId(g.vervangt), oudActief = oud && oud.status === 'in gebruik';
  const ds = DATA.instellingen, doorStandaard = oud && basis(oud.nr) === ds.doorschuifVan ? ds.doorschuifNaar : '';
  const start = { ...g, jaar: LJ(), inGebruik: isoVandaag() };
  const velden = ['kent', 'merk', 'ber', 'constr', 'jaar', 'inGebruik', 'lev', 'kred', 'activa', 'expl', 'opm'];
  dialoog(`<h2>${esc(g.nr)} in gebruik nemen</h2><div class="velden">${velden.map(k => veldHtml(k, start[k], { verplicht: ['kent', 'constr', 'jaar', 'inGebruik', 'lev'].includes(k) })).join('')}</div>
    ${oudActief ? `<h3 style="margin-top:10px">Wat gebeurt er met ${esc(oud.nr)} (${esc(oud.kent || '')} ${esc(oud.merk || '')})?</h3>
      <label><input type="radio" name="oud" value="buiten" ${doorStandaard ? '' : 'checked'}> Buiten gebruik per de datum hierboven</label><br>
      <label><input type="radio" name="oud" value="door" ${doorStandaard ? 'checked' : ''}> Blijft in gebruik onder een ander V-nummer (doorschuiven), namelijk <input id="fDoor" value="${esc(doorStandaard)}" style="width:70px" placeholder="V03"> — het voertuig dat daar nu staat gaat buiten gebruik</label><br>
      <label><input type="radio" name="oud" value="blijft"> Blijft gewoon in gebruik (geen vervanging)</label>` : ''}
    <div id="fFout" class="melding fout" style="display:none"></div>
    <div class="knoppen" style="margin-top:12px"><button class="primair" id="fOk">In gebruik nemen</button><button id="fAnn">Annuleren</button></div>`, d => {
    $('#fAnn', d).onclick = sluitDialoog;
    $('#fOk', d).onclick = async () => {
      const w = {}; for (const k of velden) w[k] = leesVeld(d, k);
      const keuze = oudActief ? $('input[name=oud]:checked', d).value : null, door = (($('#fDoor', d) || {}).value || '').trim().toUpperCase();
      const fout = [];
      for (const k of ['kent', 'constr', 'jaar', 'inGebruik', 'lev']) if (leeg(w[k])) fout.push(VELD[k] + ' invullen.');
      if (keuze === 'door' && !/^V\d{2,3}$/.test(door)) fout.push('Vul bij doorschuiven het V-nummer in, bijvoorbeeld V03.');
      if (keuze === 'door' && door === basis(oud.nr)) fout.push('Doorschuiven naar hetzelfde V-nummer kan niet.');
      if (fout.length) { $('#fFout', d).style.display = ''; $('#fFout', d).innerHTML = fout.map(esc).join('<br>'); return; }
      sluitDialoog();
      await wijziging(() => {
        const g2 = vMetId(g.id); if (!g2 || g2.status !== 'gepland') { melding('Niet gelukt', 'Dit voertuig is intussen gewijzigd door een collega.'); return false; }
        Object.assign(g2, w, { status: 'in gebruik', vervangenIn: g2.vervangJaar }); delete g2.auto; delete g2.vervangJaar;
        logRegel('In gebruik genomen', g2.nr, [w.kent, w.merk, w.constr, 'per ' + nlDatum(w.inGebruik)].filter(Boolean).join(' · '));
        const o = vMetId(g2.vervangt);
        if (o && o.status === 'in gebruik' && keuze === 'buiten') zetBuiten(o, w.inGebruik, 'Vervangen door ' + g2.nr);
        if (o && o.status === 'in gebruik' && keuze === 'door') {
          const doel = inGebruik().find(x => basis(x.nr) === door);
          const nieuwNr = nummer(door, maxVolg(door) + 1), oudNr = o.nr;
          if (doel) {
            zetBuiten(doel, w.inGebruik, 'Vervangen door ' + oudNr + ' (doorgeschoven als ' + nieuwNr + ')');
            const pd = opvolger(doel); if (pd) pd.vervangt = o.id;
          }
          o.nr = nieuwNr; o.inGebruik = w.inGebruik;
          logRegel('Doorgeschoven', nieuwNr, oudNr + ' → ' + nieuwNr + (doel ? '; ' + doel.nr + ' buiten gebruik' : ''));
        }
      });
    };
  }, true);
}
function zetBuiten(v, datum, reden) {
  v.status = 'buiten gebruik'; v.buitenDatum = datum; v.reden = reden || '';
  logRegel('Buiten gebruik gesteld', v.nr, 'per ' + nlDatum(datum) + (reden ? ' · ' + reden : ''));
}
function buitenGebruikStellen(v) {
  const g = opvolger(v);
  dialoog(`<h2>${esc(v.nr)} buiten gebruik stellen</h2>
    <div class="veld"><label>Datum buiten gebruik *</label><input id="bDat" type="date" value="${isoVandaag()}"></div>
    <div class="veld"><label>Reden (bijvoorbeeld verkocht, gesloopt, ingeleverd)</label><input id="bRed"></div>
    ${g ? `<p class="klein">Er is een vervanging gepland (${esc(g.nr)} in ${esc(g.vervangJaar)}). Die blijft staan; schrap die apart als hij niet meer nodig is.</p>` : ''}
    <div class="knoppen" style="margin-top:12px"><button class="primair gevaar" id="bOk">Buiten gebruik stellen</button><button id="bAnn">Annuleren</button></div>`, d => {
    $('#bAnn', d).onclick = sluitDialoog;
    $('#bOk', d).onclick = async () => {
      const dat = $('#bDat', d).value, red = $('#bRed', d).value.trim(); if (!dat) return alert('Vul de datum in.');
      sluitDialoog();
      await wijziging(() => { const v2 = vMetId(v.id); if (!v2 || v2.status !== 'in gebruik') return false; zetBuiten(v2, dat, red); });
    };
  });
}
async function schrappen(g) {
  const oud = vMetId(g.vervangt);
  dialoog(`<h2>${esc(g.nr)} schrappen</h2><p>De geplande ${g.vervangt ? 'vervanging' : 'aanschaf'} gaat niet door en verdwijnt uit de planning.</p>
    ${oud && oud.status === 'in gebruik' ? `<label><input type="checkbox" id="sGeen" checked> ${esc(oud.nr)} niet meer automatisch opnieuw plannen</label><p class="klein">Later toch vervangen? Klik dan in Wagenpark op ${esc(oud.nr)} → Vervanging plannen.</p>` : ''}
    <div class="knoppen" style="margin-top:12px"><button class="primair gevaar" id="sOk">Schrappen</button><button id="sAnn">Annuleren</button></div>`, d => {
    $('#sAnn', d).onclick = sluitDialoog;
    $('#sOk', d).onclick = async () => {
      const geen = $('#sGeen', d)?.checked; sluitDialoog();
      await wijziging(() => {
        const g2 = vMetId(g.id); if (!g2) return false;
        DATA.voertuigen = V().filter(x => x !== g2);
        const o = vMetId(g2.vervangt); if (o && geen) o.geenVervanging = true;
        logRegel('Geplande vervanging geschrapt', g2.nr, (o ? 'vervangt ' + o.nr : 'uitbreiding') + ' · was gepland in ' + g2.vervangJaar);
      });
    };
  });
}

// ---------- gebruikers en instellingen (applicatiebeheerder) ----------
function schermGebruikers(el) {
  if (!isBeheer()) return toon('dashboard');
  const rij = g => `<tr><td>${esc(g.naam)}${g.id === HUIDIG.id ? ' <span class="klein">(jij)</span>' : ''}</td>
    <td><input type="checkbox" data-gbeh="${g.id}" ${g.beheer ? 'checked' : ''}></td><td><input type="checkbox" data-gact="${g.id}" ${g.actief !== false ? 'checked' : ''}></td>
    <td>${tijdNL(g.laatstIngelogd)}${g.moetWijzigen ? ' <span class="klein">(tijdelijk wachtwoord)</span>' : ''}</td>
    <td>${g.id === HUIDIG.id ? '' : `<button data-greset="${g.id}">Tijdelijk wachtwoord</button> <button class="gevaar" data-gweg="${g.id}">Verwijderen</button>`}</td></tr>`;
  el.innerHTML = `<div class="terugbalk"><button data-ga="dashboard">Dashboard</button></div><h1>Gebruikers en instellingen</h1>
    <p class="klein"><b>Financieel adviseur</b>: alles raadplegen en muteren. <b>Applicatiebeheerder</b> (vinkje): ook gebruikers en instellingen; kiest bij inloggen of hij als beheerder werkt. <b>Raadplegen</b>: iedereen, zonder account (knop Alleen raadplegen).</p>
    <table class="lijst"><thead><tr><th>Naam (financieel adviseur)</th><th>Applicatiebeheerder</th><th>Actief</th><th>Laatst ingelogd</th><th></th></tr></thead><tbody>${DATA.gebruikers.map(rij).join('')}</tbody></table>
    <div class="kaart" style="margin-top:14px"><h3>Financieel adviseur toevoegen</h3><div class="velden" style="max-width:640px">
      <div class="veld"><label>Naam</label><input id="gNaam"></div><div class="veld"><label>Tijdelijk wachtwoord (minimaal 8 tekens)</label><input id="gPw" autocomplete="off"></div></div>
      <label><input type="checkbox" id="gBeh"> Ook applicatiebeheerder</label><div class="knoppen"><button class="primair" id="gToev">Toevoegen</button></div>
      <p class="klein">Geef het tijdelijke wachtwoord persoonlijk door. Bij de eerste keer inloggen kiest de collega een eigen wachtwoord.</p></div>
    <div class="kaart"><h3>Doorschuifregel</h3><p class="klein">Bij in gebruik nemen van een vervanger voor <b>van</b> wordt standaard voorgesteld: het oude voertuig schuift door naar <b>naar</b> (het voertuig daar gaat buiten gebruik).</p>
      <div class="velden" style="max-width:420px"><div class="veld"><label>Van (V-nummer)</label><input id="iVan" value="${esc(DATA.instellingen.doorschuifVan || '')}"></div><div class="veld"><label>Naar (V-nummer)</label><input id="iNaar" value="${esc(DATA.instellingen.doorschuifNaar || '')}"></div></div>
      <div class="knoppen"><button id="iOk">Opslaan</button></div></div>
    <div class="kaart"><h3>Reservekopie</h3><div class="knoppen"><button id="gKopie">Reservekopie downloaden</button></div><p class="klein">Kopie van het databestand in je map Downloads.</p></div>`;
  $$('[data-ga]', el).forEach(b => b.onclick = () => toon(b.dataset.ga));
  const beheerders = () => DATA.gebruikers.filter(g => g.beheer && g.actief !== false).length;
  const zoek = id => DATA.gebruikers.find(g => g.id === id);
  const opslaan = async (fn) => { if (await ververs()) { } const r = fn(); if (r === false) return toon('gebruikers'); await bewaarNu(); toon('gebruikers'); };
  $$('[data-gbeh]', el).forEach(c => c.onchange = () => opslaan(() => {
    const g = zoek(c.dataset.gbeh); if (!g) return false;
    if (!c.checked && g.beheer && beheerders() <= 1) { alert('Er moet minimaal één applicatiebeheerder blijven.'); return false; }
    if (!c.checked && g.id === HUIDIG.id && !confirm('Je haalt je eigen beheerrecht weg. Doorgaan?')) return false;
    g.beheer = c.checked; logRegel('Gebruiker gewijzigd', '', g.naam + ': applicatiebeheerder ' + (c.checked ? 'ja' : 'nee'));
    if (g.id === HUIDIG.id) { HUIDIG.beheer = g.beheer; if (!g.beheer) setTimeout(() => toon('dashboard'), 0); }
  }));
  $$('[data-gact]', el).forEach(c => c.onchange = () => opslaan(() => {
    const g = zoek(c.dataset.gact); if (!g) return false;
    if (g.id === HUIDIG.id && !c.checked) { alert('Je kunt jezelf niet op niet-actief zetten.'); return false; }
    if (!c.checked && g.beheer && beheerders() <= 1) { alert('Er moet minimaal één applicatiebeheerder blijven.'); return false; }
    g.actief = c.checked; logRegel('Gebruiker gewijzigd', '', g.naam + ': ' + (c.checked ? 'actief' : 'niet actief'));
  }));
  $$('[data-gweg]', el).forEach(b => b.onclick = () => opslaan(() => {
    const g = zoek(b.dataset.gweg); if (!g) return false;
    if (g.beheer && beheerders() <= 1) { alert('Er moet minimaal één applicatiebeheerder blijven.'); return false; }
    if (!confirm(g.naam + ' verwijderen? Namen in het logboek blijven staan.')) return false;
    DATA.gebruikers = DATA.gebruikers.filter(x => x !== g); logRegel('Gebruiker verwijderd', '', g.naam);
  }));
  $$('[data-greset]', el).forEach(b => b.onclick = async () => {
    const pw = prompt('Tijdelijk wachtwoord (minimaal 8 tekens):'); if (!pw) return;
    if (pw.length < 8) return alert('Minimaal 8 tekens.');
    await ververs(); const g = zoek(b.dataset.greset); if (!g) return;
    await zetWachtwoord(g, pw); g.moetWijzigen = true; logRegel('Tijdelijk wachtwoord gegeven', '', g.naam);
    await bewaarNu(); toon('gebruikers'); melding('Klaar', esc(g.naam) + ' kiest bij de volgende keer inloggen een eigen wachtwoord.');
  });
  $('#gToev').onclick = async () => {
    const naam = $('#gNaam').value.trim(), pw = $('#gPw').value, beh = $('#gBeh').checked;
    if (!naam) return alert('Vul een naam in.');
    if (pw.length < 8) return alert('Tijdelijk wachtwoord: minimaal 8 tekens.');
    await ververs();
    if (DATA.gebruikers.some(g => g.naam.toLowerCase() === naam.toLowerCase())) return alert('Deze naam bestaat al.');
    const g = { id: uid(), naam, beheer: beh, actief: true, moetWijzigen: true, aangemaakt: nu() };
    await zetWachtwoord(g, pw); DATA.gebruikers.push(g); logRegel('Gebruiker toegevoegd', '', naam + (beh ? ' (ook applicatiebeheerder)' : ''));
    await bewaarNu(); toon('gebruikers');
  };
  $('#iOk').onclick = () => opslaan(() => {
    const van = $('#iVan').value.trim().toUpperCase(), naar = $('#iNaar').value.trim().toUpperCase();
    logRegel('Doorschuifregel gewijzigd', '', (DATA.instellingen.doorschuifVan || '-') + '→' + (DATA.instellingen.doorschuifNaar || '-') + ' wordt ' + (van || '-') + '→' + (naar || '-'));
    DATA.instellingen.doorschuifVan = van; DATA.instellingen.doorschuifNaar = naar;
  });
  $('#gKopie').onclick = reservekopie;
}

// ---------- start ----------
window.addEventListener('beforeunload', () => { });
toon('start');
