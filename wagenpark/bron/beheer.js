'use strict';
// ================= Databestand, inloggen en bevoegdheden (zoals bij begrotingswijzigingen) =================
// Het databestand (wagenpark-data.json) staat op de netwerkschijf in jaarrekening\mva\stambestand voertuigen.
// Iedereen werkt in hetzelfde bestand. Na elke actie wordt het direct bewaard.
const DATABESTAND = 'wagenpark-data.json';
const DATAMAP = 'jaarrekening\\mva\\stambestand voertuigen';
const ROLLEN = {
  beheerder: { naam: 'Applicatiebeheerder (alles)', mag: [] },
  beleid: { naam: 'Financieel beleid (ramingen)', mag: ['NV', 'IT', 'IA'] },
  admin: { naam: 'Financiële administratie (werkelijke bedragen)', mag: ['VV', 'VVok', 'WP'] }
};
// Financieel beleid: raadplegen, ramingen opvoeren (Nieuw voertuig, Voertuig vervangen jj-jj) en verwijderen (Voertuig jj-jj verwijderen).
// Financiële administratie: raadplegen, werkelijke prijzen en in gebruik nemen bij voertuigen die in het lopende jaar vervangen worden.
// Wijzigen, jaarovergang, instellingen en gebruikers: alleen de applicatiebeheerder.
let HUIDIG = null, bestandHandle = null, bestandTijd = 0, bewaarStatus = '', bewaarTimer = null, voorpagina = 'start', laatsteHandle = null;
const isBeheerder = () => HUIDIG?.rol === 'beheerder';
const mag = (actie) => !!HUIDIG && (!!oefen || HUIDIG.rol === 'beheerder' ||   // oefenen: alles mag (kopie)
   (ROLLEN[HUIDIG.rol]?.mag || []).includes(actie));
const hex = (buf) => [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
const uid = () => hex(crypto.getRandomValues(new Uint8Array(8)));
const nuIso = () => new Date().toISOString();
async function hashWachtwoord(pw, zout) {
  const sleutel = await crypto.subtle.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveBits']);
  return hex(await crypto.subtle.deriveBits({ name: 'PBKDF2', salt: new TextEncoder().encode(zout), iterations: 150000, hash: 'SHA-256' }, sleutel, 256));
}
async function zetWachtwoord(g, pw) { g.zout = hex(crypto.getRandomValues(new Uint8Array(16))); g.hash = await hashWachtwoord(pw, g.zout); }
const sessieSleutel = () => 'wp-sessie-' + (bestandHandle?.name || '');
function logBeheer(tekst) {
  const nu = new Date();
  S.log.push([isoDatum(nu) + 'T' + nu.toTimeString().slice(0, 8), gebruiker(), tekst, 'Gebruikers', '', '', '', '']);
}

// ---------- laatst gebruikte bestand onthouden (IndexedDB) ----------
const idb = {
  db: () => new Promise((res, rej) => { const r = indexedDB.open('wagenpark', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }),
  async get(k) { try { const d = await this.db(); return await new Promise(res => { const r = d.transaction('kv').objectStore('kv').get(k); r.onsuccess = () => res(r.result); r.onerror = () => res(null); }); } catch { return null; } },
  async set(k, v) { try { const d = await this.db(); d.transaction('kv', 'readwrite').objectStore('kv').put(v, k); } catch { } }
};

// ---------- databestand lezen ----------
function normaliseer(s) {
  if (!s || !Array.isArray(s.vi) || !s.p) throw new Error('Dit is geen databestand voor wagenparkbeheer.');
  if (!s.v1) { s.v1 = (s.voertuigen || []).filter(v => v.status === 'In gebruik'); s.v2 = (s.voertuigen || []).filter(v => v.status !== 'In gebruik'); delete s.voertuigen; }
  s.bg = s.bg || []; s.log = s.log || []; s.archief = s.archief || []; s.geschrapt = s.geschrapt || []; s.oudeLijst = s.oudeLijst || [[]];
  s.gebruikers = s.gebruikers || [];
  for (const g of s.gebruikers) if (!ROLLEN[g.rol]) g.rol = 'beleid';
  return s;
}
async function leesBestand(h) {
  const f = await h.getFile();
  const d = normaliseer(JSON.parse(await f.text()));
  bestandTijd = f.lastModified;
  return d;
}
async function vraagRechten(h) {
  const opt = { mode: 'readwrite' };
  if ((await h.queryPermission(opt)) === 'granted') return true;
  try { return (await h.requestPermission(opt)) === 'granted'; } catch { return false; }
}
function controleerBrowser() {
  if (!window.showOpenFilePicker) { melding('Deze browser kan het databestand niet openen en bewaren.\nGebruik Microsoft Edge of Google Chrome.'); return false; }
  return true;
}
async function openBestand(h) {
  try {
    if (!controleerBrowser()) return;
    if (!h) {
      const laatste = await idb.get('laatste');
      [h] = await window.showOpenFilePicker({ id: 'wp-data', ...(laatste ? { startIn: laatste } : {}), types: [{ description: 'Databestand wagenpark', accept: { 'application/json': ['.json'] } }] });
      if (h.name !== DATABESTAND && !vraag('Let op: je koos "' + h.name + '".\n\nHet echte databestand heet "' + DATABESTAND + '" en staat in ' + DATAMAP + '.\nEen bestand met (1), kopie of een datum in de naam is meestal een kopie: dan zien je collega\'s jouw werk niet.\n\nOK = toch dit bestand openen')) return;
    }
    if (!(await vraagRechten(h))) return melding('Geen toestemming om het databestand te lezen en te bewaren.');
    S = await leesBestand(h); bestandHandle = h;
    await idb.set('laatste', h);
    naLaden();
  } catch (e) { if (e.name !== 'AbortError') melding('Openen mislukt: ' + e.message); }
}
// Nieuw databestand: startgegevens (uit de Excel) + eerste applicatiebeheerder. Een bestaand bestand wordt nooit overschreven.
async function nieuwBestand() {
  try {
    if (!controleerBrowser()) return;
    const h = await window.showSaveFilePicker({ id: 'wp-data', suggestedName: DATABESTAND, types: [{ description: 'Databestand wagenpark', accept: { 'application/json': ['.json'] } }] });
    const bestaand = await h.getFile();
    if (bestaand.size > 0) return melding('Gestopt: "' + h.name + '" bestaat al. Er is niets overschreven.\n\nWil je met dit bestand werken? Kies dan "Databestand openen".');
    S = normaliseer(JSON.parse(document.getElementById('initData').textContent));
    bestandHandle = h; bestandTijd = 0;
    await bewaarNu(true);
    await idb.set('laatste', h);
    naLaden();
  } catch (e) { if (e.name !== 'AbortError') melding('Aanmaken mislukt: ' + e.message); }
}
function naLaden() {
  HUIDIG = null; F = null; oefen = null;
  const id = sessionStorage.getItem(sessieSleutel());
  const g = S.gebruikers.find(x => x.id === id && x.actief !== false);
  if (g && !g.moetWijzigen) return naInloggen(g);
  voorpagina = S.gebruikers.length ? 'login' : 'eersteBeheerder';
  render();
}
// Na inloggen: zoals bij openen van de Excel (wijzigingen vastleggen, komende jaren bijwerken, jaarovergang)
async function naInloggen(g) {
  HUIDIG = g; sessionStorage.setItem(sessieSleutel(), g.id);
  try { localStorage.setItem('wp-laatste-gebruiker', g.id); } catch { }
  g.laatstIngelogd = nuIso();
  const voor = JSON.stringify(S);
  const m = bijOpenen();
  sorteerV();
  actieveTab = 'Dashboard';
  if (JSON.stringify(S) !== voor) await bewaarNu();
  render();
  if (m) melding(m);
}
function uitloggen() {
  if (oefen) { S = JSON.parse(oefen.S); oefen = null; }
  sessionStorage.removeItem(sessieSleutel()); HUIDIG = null; F = null; voorpagina = 'login'; render();
}

// ---------- bewaren ----------
// Vóór elke actie: heeft een collega intussen bewaard? Dan eerst de nieuwste gegevens inlezen.
async function ververs() {
  if (oefen || !bestandHandle) return;
  try {
    const f = await bestandHandle.getFile();
    if (bestandTijd && f.lastModified !== bestandTijd) {
      S = normaliseer(JSON.parse(await f.text())); bestandTijd = f.lastModified;
      HUIDIG = S.gebruikers.find(g => g.id === HUIDIG?.id) || HUIDIG;
      if (actieveTab !== 'Invoer') render();
    }
  } catch { }
}
function bewaar() { if (oefen) return; clearTimeout(bewaarTimer); bewaarStatus = 'Bewaren…'; toonBestandInfo(); bewaarTimer = setTimeout(() => bewaarNu(), 200); }
async function bewaarNu(eerste) {
  clearTimeout(bewaarTimer);
  if (oefen || !bestandHandle) return;
  try {
    if (!eerste && bestandTijd) {
      const f = await bestandHandle.getFile();
      if (f.lastModified !== bestandTijd) {         // collega heeft net bewaard: niets overschrijven
        S = normaliseer(JSON.parse(await f.text())); bestandTijd = f.lastModified;
        HUIDIG = S.gebruikers.find(g => g.id === HUIDIG?.id) || HUIDIG;
        F = null; render();
        return melding('Een collega heeft net ook iets bewaard. Jouw laatste actie is NIET bewaard; je ziet nu de nieuwste gegevens.\nVoer je actie opnieuw uit.');
      }
    }
    S.bewaard = nuIso(); S.bewaardDoor = HUIDIG?.naam || '';
    const w = await bestandHandle.createWritable();
    await w.write(JSON.stringify(S, null, 1));
    await w.close();
    bestandTijd = (await bestandHandle.getFile()).lastModified;
    bewaarStatus = 'Bewaard om ' + new Date().toLocaleTimeString('nl-NL');
  } catch (e) {
    bewaarStatus = 'BEWAREN MISLUKT';
    melding('Bewaren mislukt: ' + e.message + '\n\nDownload voor de zekerheid een reservekopie (tabblad Gebruikers).');
  }
  toonBestandInfo();
}
function reservekopie() {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([JSON.stringify(S, null, 1)], { type: 'application/json' }));
  a.download = 'wagenpark-data reservekopie ' + nlDatum(isoDatum(vandaag())) + '.json'; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
function toonBestandInfo() {
  const el = document.getElementById('fileInfo'); if (!el) return;
  el.innerHTML = (oefen ? '<b>OEFENEN</b> · niets wordt bewaard' : bestandHandle ? 'Databestand: ' + esc(bestandHandle.name) + (bewaarStatus ? ' · ' + esc(bewaarStatus) : '') : '');
  const u = document.getElementById('userInfo');
  u.innerHTML = HUIDIG ? esc(HUIDIG.naam) + ' (' + esc(ROLLEN[HUIDIG.rol].naam.split(' (')[0].toLowerCase()) + ') <button data-act="wwijzig">Wachtwoord</button> <button data-act="uitlog">Uitloggen</button>' : '';
}

// ---------- voorpagina's: start, inloggen, eerste beheerder ----------
function renderVoorpagina() {
  document.getElementById('tabs').innerHTML = '';
  document.getElementById('oefenbalk').style.display = 'none';
  toonBestandInfo();
  let h = '<div class="kaart">';
  if (!bestandHandle) {
    h += '<h1>Wagenparkbeheer</h1><p>De gegevens staan in het databestand <b>' + DATABESTAND + '</b> in de map <b>' + esc(DATAMAP) + '</b>. Iedereen werkt in hetzelfde bestand; alles wordt direct bewaard.</p>' +
      (laatsteHandle ? '<p><button class="primair" data-act="laatste">Verder met ' + esc(laatsteHandle.name) + '</button></p>' : '') +
      '<p><button class="primair" data-act="openbestand">Databestand openen</button></p>' +
      '<p class="klein">Eerste keer (alleen applicatiebeheerder): <button data-act="nieuwbestand">Nieuw databestand aanmaken</button> — maakt het bestand met de gegevens uit de Excel. Een bestaand bestand wordt nooit overschreven.</p>' +
      '<p class="klein">Werkt in Microsoft Edge en Google Chrome.</p>';
  } else if (voorpagina === 'eersteBeheerder') {
    h += '<h1>Eerste applicatiebeheerder</h1><p>Dit databestand heeft nog geen gebruikers. Maak eerst je eigen account als applicatiebeheerder. Daarna voeg je collega\'s toe via het tabblad <b>Gebruikers</b>.</p>' +
      '<div class="veld"><label>Naam (zoals in het logboek)</label><input id="eNaam"></div><div class="veld"><label>Wachtwoord (min. 8 tekens)</label><input id="ePw1" type="password" autocomplete="new-password"></div>' +
      '<div class="veld"><label>Nog een keer</label><input id="ePw2" type="password" autocomplete="new-password"></div><p><button class="primair" data-act="eersteok">Account aanmaken</button></p>';
  } else if (voorpagina === 'nieuwWachtwoord') {
    h += '<h1>Kies een eigen wachtwoord</h1><p>Je hebt een tijdelijk wachtwoord gekregen. Kies nu je eigen wachtwoord.</p>' +
      '<div class="veld"><label>Nieuw wachtwoord (min. 8 tekens)</label><input id="wPw1" type="password" autocomplete="new-password"></div><div class="veld"><label>Nog een keer</label><input id="wPw2" type="password" autocomplete="new-password"></div>' +
      '<p><button class="primair" data-act="nieuwwwok">Opslaan</button></p>';
  } else {
    let laatste = ''; try { laatste = localStorage.getItem('wp-laatste-gebruiker') || ''; } catch { }
    const actief = S.gebruikers.filter(g => g.actief !== false).sort((a, b) => a.naam.localeCompare(b.naam));
    h += '<h1>Inloggen</h1><div class="veld"><label>Naam</label><select id="lNaam">' + actief.map(g => '<option value="' + g.id + '"' + (g.id === laatste ? ' selected' : '') + '>' + esc(g.naam) + '</option>').join('') + '</select></div>' +
      '<div class="veld"><label>Wachtwoord</label><input id="lPw" type="password" autocomplete="current-password"></div><div class="klein" id="lFout" style="color:#c00"></div>' +
      '<p><button class="primair" data-act="loginok">Inloggen</button></p><p class="klein">Wachtwoord vergeten? Vraag de applicatiebeheerder om een nieuw tijdelijk wachtwoord.</p>' +
      '<p class="klein">Databestand: <b>' + esc(bestandHandle.name) + '</b>' + (S.bewaard ? ' · laatst bewaard ' + new Date(S.bewaard).toLocaleString('nl-NL', { dateStyle: 'short', timeStyle: 'short' }) + (S.bewaardDoor ? ' door ' + esc(S.bewaardDoor) : '') : '') +
      ' · <button data-act="openbestand">Ander bestand</button></p>';
  }
  document.getElementById('sheets').innerHTML = h + '</div>';
  const pw = document.getElementById('lPw'); if (pw) { pw.focus(); pw.onkeydown = e => { if (e.key === 'Enter') inloggen(); }; }
}
let wachtOpNieuw = null;
async function inloggen() {
  const g = S.gebruikers.find(x => x.id === document.getElementById('lNaam').value);
  if (!g || (await hashWachtwoord(document.getElementById('lPw').value, g.zout)) !== g.hash) { document.getElementById('lFout').textContent = 'Naam of wachtwoord onjuist.'; return; }
  try { S = await leesBestand(bestandHandle); } catch { }                 // altijd de laatste stand
  const g2 = S.gebruikers.find(x => x.id === g.id) || g;
  if (g2.moetWijzigen) { wachtOpNieuw = g2; voorpagina = 'nieuwWachtwoord'; render(); return; }
  naInloggen(g2);
}
async function eersteBeheerder() {
  const naam = document.getElementById('eNaam').value.trim(), a = document.getElementById('ePw1').value, b = document.getElementById('ePw2').value;
  if (!naam) return melding('Vul je naam in.');
  if (a.length < 8) return melding('Kies een wachtwoord van minimaal 8 tekens.');
  if (a !== b) return melding('De wachtwoorden zijn niet gelijk.');
  const g = { id: uid(), naam, rol: 'beheerder', actief: true, aangemaakt: nuIso() };
  await zetWachtwoord(g, a);
  S.gebruikers.push(g); HUIDIG = g; logBeheer('Eerste applicatiebeheerder aangemaakt: ' + naam);
  await bewaarNu();
  naInloggen(g);
}
async function nieuwWachtwoordOk() {
  const a = document.getElementById('wPw1').value;
  if (a.length < 8) return melding('Minimaal 8 tekens.');
  if (a !== document.getElementById('wPw2').value) return melding('De wachtwoorden zijn niet gelijk.');
  await zetWachtwoord(wachtOpNieuw, a); wachtOpNieuw.moetWijzigen = false;
  HUIDIG = wachtOpNieuw; logBeheer('Wachtwoord gewijzigd door ' + wachtOpNieuw.naam);
  await bewaarNu();
  naInloggen(wachtOpNieuw);
}
async function eigenWachtwoord() {
  if (oefen) return melding('Stop eerst met oefenen.');
  const a = prompt('Nieuw wachtwoord (min. 8 tekens):'); if (a === null) return;
  if (a.length < 8) return melding('Minimaal 8 tekens.');
  if (prompt('Nog een keer:') !== a) return melding('De wachtwoorden zijn niet gelijk.');
  await ververs();
  const g = S.gebruikers.find(x => x.id === HUIDIG.id);
  await zetWachtwoord(g, a); HUIDIG = g; logBeheer('Wachtwoord gewijzigd door ' + g.naam);
  await bewaarNu(); melding('Je wachtwoord is gewijzigd.');
}

// ---------- tabblad Gebruikers (alleen applicatiebeheerder) ----------
function renderGebruikers() {
  if (!isBeheerder()) return '';
  const rolOpties = r => Object.entries(ROLLEN).map(([k, v]) => '<option value="' + k + '"' + (k === r ? ' selected' : '') + '>' + v.naam + '</option>').join('');
  return '<h1>Gebruikers</h1><p class="klein"><b>Applicatiebeheerder</b>: alles, ook wijzigen, werkelijke prijzen, jaarovergang, standaardbedragen, doorschuifregel en gebruikers beheren. ' +
    '<b>Financieel beleid</b>: alles raadplegen, ramingen opvoeren (Nieuw voertuig, Voertuig vervangen jj-jj) en verwijderen (Voertuig jj-jj verwijderen). ' +
    '<b>Financiële administratie</b>: alles raadplegen, bij voertuigen die in het lopende jaar vervangen worden de werkelijke prijzen verwerken en het voertuig in gebruik nemen (Vervanging voertuig). ' +
    'Iedereen mag raadplegen, afdrukken, PDF maken en oefenen.</p>' +
    '<table class="grid"><thead><tr><th>Naam</th><th>Rol</th><th>Actief</th><th>Laatst ingelogd</th><th></th></tr></thead><tbody>' +
    S.gebruikers.map(g => '<tr><td>' + esc(g.naam) + (g.id === HUIDIG.id ? ' <span class="klein">(jij)</span>' : '') + '</td><td><select data-grol="' + g.id + '">' + rolOpties(g.rol) + '</select></td>' +
      '<td><input type="checkbox" data-gactief="' + g.id + '"' + (g.actief !== false ? ' checked' : '') + '></td><td>' + (g.laatstIngelogd ? new Date(g.laatstIngelogd).toLocaleString('nl-NL') : '') + '</td>' +
      '<td>' + (g.id === HUIDIG.id ? '' : '<button class="btn" data-greset="' + g.id + '">Tijdelijk wachtwoord geven</button> ') + '<button class="btn" data-gweg="' + g.id + '">Verwijderen</button></td></tr>').join('') +
    '</tbody></table><h2>Gebruiker toevoegen</h2><div class="rij"><label>Naam <input id="gNaam"></label> <label>Rol <select id="gRol">' + rolOpties('beleid') + '</select></label> ' +
    '<label>Tijdelijk wachtwoord (min. 8) <input id="gPw" autocomplete="off"></label> <button class="btn" data-act="gtoevoegen">Toevoegen</button></div>' +
    '<p class="klein">Geef het tijdelijke wachtwoord persoonlijk door. Bij de eerste keer inloggen kiest de gebruiker een eigen wachtwoord.</p>' +
    '<h2>Reservekopie</h2><p><button class="btn" data-act="reserve">Reservekopie downloaden</button> <span class="klein">Kopie van het databestand in je map Downloads.</span></p>';
}
function koppelGebruikers() {
  const beheerders = () => S.gebruikers.filter(g => g.rol === 'beheerder' && g.actief !== false).length;
  const zoek = id => S.gebruikers.find(x => x.id === id);
  const klaar = async (tekst) => { logBeheer(tekst); if (!oefen) await bewaarNu(); render(); };
  document.querySelectorAll('[data-grol]').forEach(s => s.onchange = async () => {
    await ververs(); const g = zoek(s.dataset.grol); if (!g) return render();
    if (g.rol === 'beheerder' && s.value !== 'beheerder' && beheerders() <= 1) { melding('Er moet minimaal één applicatiebeheerder blijven.'); return render(); }
    if (g.id === HUIDIG.id && !vraag('Je wijzigt je eigen rol. Daarna ben je geen applicatiebeheerder meer. Doorgaan?')) return render();
    const oud = ROLLEN[g.rol].naam; g.rol = s.value; if (g.id === HUIDIG.id) HUIDIG = g;
    await klaar('Rol ' + g.naam + ': ' + oud + ' → ' + ROLLEN[g.rol].naam);
    if (g.id === HUIDIG.id) { actieveTab = 'Dashboard'; render(); }
  });
  document.querySelectorAll('[data-gactief]').forEach(c => c.onchange = async () => {
    await ververs(); const g = zoek(c.dataset.gactief); if (!g) return render();
    if (!c.checked && g.rol === 'beheerder' && beheerders() <= 1) { melding('Er moet minimaal één applicatiebeheerder blijven.'); return render(); }
    if (g.id === HUIDIG.id && !c.checked) { melding('Je kunt je eigen account niet op niet-actief zetten.'); return render(); }
    g.actief = c.checked; await klaar('Gebruiker ' + g.naam + ' ' + (c.checked ? 'geactiveerd' : 'gedeactiveerd'));
  });
  document.querySelectorAll('[data-gweg]').forEach(b => b.onclick = async () => {
    await ververs(); const g = zoek(b.dataset.gweg); if (!g) return render();
    if (g.rol === 'beheerder' && beheerders() <= 1) return melding('Er moet minimaal één applicatiebeheerder blijven.');
    if (g.id === HUIDIG.id) return melding('Je kunt je eigen account niet verwijderen.');
    if (!vraag('Gebruiker ' + g.naam + ' verwijderen? Namen in het logboek blijven staan.')) return;
    S.gebruikers = S.gebruikers.filter(x => x !== g); await klaar('Gebruiker verwijderd: ' + g.naam);
  });
  document.querySelectorAll('[data-greset]').forEach(b => b.onclick = async () => {
    const pw = prompt('Tijdelijk wachtwoord (min. 8 tekens):'); if (!pw) return;
    if (pw.length < 8) return melding('Minimaal 8 tekens.');
    await ververs(); const g = zoek(b.dataset.greset); if (!g) return render();
    await zetWachtwoord(g, pw); g.moetWijzigen = true; await klaar('Tijdelijk wachtwoord gegeven aan ' + g.naam);
    melding('Klaar. ' + g.naam + ' kiest bij de volgende keer inloggen een eigen wachtwoord.');
  });
}
async function gebruikerToevoegen() {
  const naam = document.getElementById('gNaam').value.trim(), pw = document.getElementById('gPw').value, rol = document.getElementById('gRol').value;
  if (!naam) return melding('Vul een naam in.');
  if (pw.length < 8) return melding('Tijdelijk wachtwoord: minimaal 8 tekens.');
  await ververs();
  if (S.gebruikers.some(g => g.naam.toLowerCase() === naam.toLowerCase())) return melding('Deze naam bestaat al.');
  const g = { id: uid(), naam, rol, actief: true, moetWijzigen: true, aangemaakt: nuIso() };
  await zetWachtwoord(g, pw); S.gebruikers.push(g);
  logBeheer('Gebruiker toegevoegd: ' + naam + ' (' + ROLLEN[rol].naam + ')');
  if (!oefen) await bewaarNu();
  render();
}

// ---------- knoppen van de voorpagina's en de bovenbalk ----------
document.addEventListener('click', async e => {
  const t = e.target.closest('[data-act]'); if (!t) return;
  switch (t.dataset.act) {
    case 'openbestand': openBestand(); break;
    case 'laatste': openBestand(laatsteHandle); break;
    case 'nieuwbestand': nieuwBestand(); break;
    case 'loginok': inloggen(); break;
    case 'eersteok': eersteBeheerder(); break;
    case 'nieuwwwok': nieuwWachtwoordOk(); break;
    case 'uitlog': uitloggen(); break;
    case 'wwijzig': eigenWachtwoord(); break;
    case 'gtoevoegen': gebruikerToevoegen(); break;
    case 'reserve': reservekopie(); break;
  }
});
window.addEventListener('beforeunload', e => { if (bewaarTimer) { e.preventDefault(); e.returnValue = ''; } });

// ---------- start ----------
(async () => {
  laatsteHandle = await idb.get('laatste');
  render();
})();
