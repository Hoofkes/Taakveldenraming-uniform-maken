'use strict';
// ================= weergave, bestanden, afdrukken en PDF =================
let actieveTab = 'Dashboard';
let gewijzigd = false, bestandHandle = null, bestandNaam = '';
// ---------- Oefenen (zoals bij begrotingswijzigingen en kredieten) ----------
// Werkt in een kopie van de gegevens in het geheugen. Stoppen = alles van het oefenen is weer weg.
let oefen = null;           // {S, gewijzigd} = echte stand van voor het oefenen
function oefenenStarten() {
  if (oefen) return;
  if (!vraag('Wil je oefenen?\n\nJe werkt dan in een KOPIE van de gegevens. Alles mag: voertuigen invoeren, vervangen, wijzigen, jaarovergang, afdrukken en PDF maken. Niets wordt bewaard.\n\nKlik op "Stoppen met oefenen" om terug te gaan naar de echte gegevens.')) return;
  oefen = { S: JSON.stringify(S), gewijzigd };
  S = JSON.parse(oefen.S); F = null; actieveTab = 'Dashboard';
  toonBestandInfo(); render();
}
function oefenenStoppen() {
  if (!oefen) return;
  if (!vraag('Stoppen met oefenen?\nAlles wat je tijdens het oefenen hebt ingevoerd, is dan weer weg.')) return;
  S = JSON.parse(oefen.S); gewijzigd = oefen.gewijzigd; oefen = null; F = null; actieveTab = 'Dashboard';
  toonBestandInfo(); render();
  melding('Terug in de echte gegevens.');
}

function esc(s) { return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
// Bedragen: punt tussen duizendtallen, komma voor decimalen, min-teken voor negatief.
function fmtBedrag(x, altijd2) {
  if (!isNum(x)) return x ?? '';
  const neg = x < 0, a = Math.abs(r2(x));
  const dec = altijd2 || Math.abs(a - Math.round(a)) > 0.0001 ? 2 : 0;
  let [g, d] = a.toFixed(dec).split('.');
  g = g.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (neg ? '-' : '') + g + (d ? ',' + d : '');
}
function fmtCel(x, soort) {
  x = ev(x);
  if (x === null || x === undefined || x === '') return '';
  if (soort === 'b' && isNum(x)) return fmtBedrag(x);
  if (isNum(x)) return String(r2(x)).replace('.', ',');
  return esc(x);
}
function td(x, soort, cls) { const n = isNum(ev(x)) ? ' n' : ''; return '<td class="' + (cls || '') + n + '">' + fmtCel(x, soort) + '</td>'; }
function markeerGewijzigd() { if (oefen) return; gewijzigd = true; toonBestandInfo(); }

// ---------- tabbladen ----------
function tabLijst() {
  const t = ['Dashboard', naamVBlad(), naamIBlad(), BG, 'Wijzigingen', 'Oude lijst voertuigen'];
  if (F) t.push('Invoer');
  return t;
}
function render() {
  if (actieveTab !== 'Dashboard' && actieveTab !== 'Invoer' && !tabLijst().includes(actieveTab)) {
    // na een jaarovergang heten de tabbladen anders
    actieveTab = actieveTab.startsWith('In gebruik') ? naamVBlad() : actieveTab.startsWith('Voertuigen komende') ? naamIBlad() : 'Dashboard';
  }
  if (actieveTab === 'Invoer' && !F) actieveTab = 'Dashboard';
  document.getElementById('tabs').innerHTML = tabLijst().map(t => '<div class="tab' + (t === actieveTab ? ' act' : '') + '" data-tab="' + esc(t) + '">' + esc(t) + '</div>').join('');
  let h = '';
  if (actieveTab === 'Dashboard') h = renderDashboard();
  else if (actieveTab === 'Invoer') h = renderInvoer();
  else {
    h = '<div class="tabknoppen noprint"><button data-act="dash">Dashboard</button><button data-act="print">Afdrukken</button><button data-act="pdf">PDF</button></div>';
    if (actieveTab === naamVBlad()) h += renderV();
    else if (actieveTab === naamIBlad()) h += renderI();
    else if (actieveTab === BG) h += renderBG();
    else if (actieveTab === 'Wijzigingen') h += renderLog();
    else if (actieveTab === 'Oude lijst voertuigen') h += renderOud();
  }
  document.getElementById('oefenbalk').style.display = oefen ? 'block' : 'none';
  document.body.classList.toggle('oefenen', !!oefen);
  document.getElementById('sheets').innerHTML = '<div class="sheet act">' + h + '</div>';
  document.getElementById('printTab').textContent = actieveTab;
  if (actieveTab === 'Invoer') koppelInvoer();
  if (actieveTab === 'Dashboard') koppelDashboard();
}

// ---------- Dashboard ----------
function renderDashboard() {
  const jr = lopendJaar(), kj = komendeJarenTxt();
  const par = [['aanbet', 'Aanbetaling'], ['belet', 'Belettering'], ['opbouw', 'Opbouw'], ['slot', 'Slotbetaling'], ['slotJr', 'Slotbetaling na ... jaar'],
    ['lev', 'Levensduur (jaar)'], [null, 'Afschrijftermijn (jaar) = levensduur min slotbetaling na ... jaar'], ['lease', 'Jaarlease (info)'], ['btw', 'BTW-percentage (Sport boeken we incl. btw)']];
  let rows = '';
  for (const [k, l] of par) {
    let cel;
    if (!k) cel = '<td class="calc">' + P.afschr + ' (+' + P.slotJr + ')</td>';
    else {
      const x = S.p[k], shown = k === 'btw' ? String(r2(N(x) * 100)).replace('.', ',') + '%' : (['slotJr', 'lev'].includes(k) ? String(x) : '€ ' + fmtBedrag(N(x)));
      cel = '<td><input data-par="' + k + '" value="' + esc(shown) + '"></td>';
    }
    rows += '<tr><td style="width:420px">' + esc(l) + '</td>' + cel + '</tr>';
  }
  return '<div class="dash"><h1>Dashboard wagenpark</h1>' +
    '<div class="rij"><b style="font-size:15px">Lopend jaar</b><b style="font-size:15px;width:80px">' + jr + '</b><button class="btn" data-act="jaar">Jaarovergang</button>' +
    (oefen ? '<button class="oefenknop" data-act="oefenstop">Stoppen met oefenen</button>' : '<button class="oefenknop" data-act="oefen" title="Werken in een kopie: niets wordt bewaard">Oefenen</button>') + '</div>' +
    '<div class="klein">Wordt bij openen in een nieuw jaar automatisch opgehoogd (jaarovergang).</div>' +
    '<div class="blok"><div class="kop">LOPEND BOEKJAAR ' + jr + '</div><div class="knoppen">' +
    '<button data-scherm="NV">Nieuw voertuig</button><button data-scherm="VV">Vervanging voertuig</button><button data-scherm="WV">Wijzigen voertuig</button></div></div>' +
    '<div class="blok"><div class="kop">KOMENDE JAREN (' + (jr + 1) + ' en later)</div><div class="knoppen">' +
    '<button data-scherm="IT">Voertuig vervangen ' + kj + '</button><button data-scherm="IW">Voertuig wijzigen ' + kj + '</button><button data-scherm="IA">Voertuig ' + kj + ' verwijderen</button></div></div>' +
    '<div class="rij klein" style="margin-top:18px">Doorschuifregel: oud voertuig van <input class="ds" data-ds="doorschuifVan" value="' + esc(S.doorschuifVan) + '"> wordt (bij vervanging): <input class="ds" data-ds="doorschuifNaar" value="' + esc(S.doorschuifNaar) + '"></div>' +
    '<h2>Standaardbedragen lease-koop</h2><table class="par">' + rows + '</table></div>';
}
function koppelDashboard() {
  document.querySelectorAll('[data-par]').forEach(el => el.addEventListener('change', () => {
    const k = el.dataset.par; let s = el.value.replace('€', '').trim(), pct = s.endsWith('%');
    if (pct) s = s.slice(0, -1);
    let x = parseGetal(s);
    if (x === null) { melding('Vul een getal in.'); render(); return; }
    if (k === 'btw' && (pct || x >= 1)) x = x / 100;
    S.p[k] = x; markeerGewijzigd(); render();
  }));
  document.querySelectorAll('[data-ds]').forEach(el => el.addEventListener('change', () => { S[el.dataset.ds] = el.value.trim(); markeerGewijzigd(); render(); }));
}

// ---------- In gebruik & te vervangen ----------
const V_KOLOM = [['nr', 'V-nummer'], ['kred', 'Kredietnr.'], ['kent', 'Kenteken'], ['doel', 'Gebruiksdoel'], ['wijze', 'Soort aanschaf'], ['ber', 'Berijder'],
  ['jaar', 'Aanschafjaar'], ['lev', 'Levensduur'], ['kost', 'Aanschafkosten (werkelijk)', 'b'], ['actjr', 'Te activeren in jaar'], ['activa', 'Activakaart'],
  ['aanb', 'Aanbetaling (werkelijk)', 'b'], ['bijk', 'Bijkomende kosten (werkelijk)', 'b'], ['slot', 'Slotbetaling (raming)', 'b'], ['expl', 'Exploitatienr.'],
  ['lease', 'Leasesom 1 jaar', 'b'], ['status', 'Status']];
const V_KOP2 = { kost: 'Aanschafkosten (raming; Sport incl. btw)', aanb: 'Aanbetaling (raming; Sport incl. btw)', bijk: 'Bijkomende kosten (raming; Sport incl. btw)', slot: 'Slotbetaling (raming; Sport incl. btw)' };
function vRij(v, deel1) {
  const f = vFlags(v, deel1);
  let h = '<tr>';
  for (const [k, , s] of V_KOLOM) {
    let cls = '';
    if (deel1) {
      if (k === 'kost' && f.fl3) cls = 'or';
      if ((k === 'aanb' || k === 'bijk') && f.fl1) cls = 'or';
      if (k === 'slot' && f.fl2) cls = 'or';
      if (k === 'expl' && f.fl4) cls = 'or';
    } else if (v.werkelijk && ['kost', 'aanb', 'bijk', 'slot'].includes(k) && !leeg(vVal(v, k))) cls = 'wk';
    if (k === 'activa') cls = f.fl5 === 1 ? 'gl' : f.fl5 === 2 ? 'gr' : '';
    h += td(vVal(v, k), s, cls);
  }
  return h + '</tr>';
}
function totRij(lijst, label) {
  let h = '<tr class="tot">';
  V_KOLOM.forEach(([k], c) => {
    if (c === 0) h += '<td colspan="8">' + esc(label) + '</td>';
    else if (c < 8) return;
    else if (['kost', 'aanb', 'bijk', 'slot'].includes(k)) h += td(lijst.reduce((s, v) => s + (isNum(vVal(v, k)) ? vVal(v, k) : 0), 0), 'b');
    else h += '<td></td>';
  });
  return h + '</tr>';
}
function renderV() {
  const jr = lopendJaar();
  let h = '<h1>In gebruik en te vervangen ' + jr + '</h1><h2>Voertuigen in gebruik (werkelijke bedragen)</h2><table class="grid pdf"><thead><tr>' + V_KOLOM.map(k => '<th>' + esc(k[1]) + '</th>').join('') + '</tr></thead><tbody>';
  h += S.v1.map(v => vRij(v, true)).join('') + '<tr class="leeg"><td colspan="17"></td></tr>' + totRij(S.v1, 'Totaal in gebruik (werkelijk; slotbetaling = raming)') + '</tbody></table>';
  h += '<h2>Voertuigen nog aan te schaffen (ramingen, Sport incl. btw)</h2><table class="grid d2 pdf"><thead><tr>' + V_KOLOM.map(k => '<th>' + esc(V_KOP2[k[0]] || k[1]) + '</th>').join('') + '</tr></thead><tbody>';
  h += S.v2.map(v => vRij(v, false)).join('') + '<tr class="leeg"><td colspan="17"></td></tr>' + totRij(S.v2, 'Totaal nog aan te schaffen (raming)') + '</tbody></table>';
  h += '<h2>Toelichting</h2>' + [
    'Deel 1: voertuigen in gebruik, werkelijke bedragen. Deel 2 (oranje): nog aan te schaffen in het lopende jaar, ramingen; overgezet bij de jaarovergang.',
    'Koop: kolom Aanschafkosten = bedrag. Lease-koop: aanschafkosten = aanbetaling + bijkomende kosten + slotbetaling.',
    "Muteren via het Dashboard: 'Vervanging voertuig' (aanschaf bevestigen). Nieuw V-nummer: 'Nieuw voertuig'.",
    "Deel 2: ramingen vervangen door de werkelijke prijzen via 'Vervanging voertuig' > 'Werkelijke prijzen verwerken'. Lichtgroen = werkelijke prijs (raming vervangen).",
    "Sport: bedragen in deel 2 zijn inclusief btw (Sport boeken we incl. btw; percentage staat op het Dashboard).",
    "Licht oranje = bedragen van het lopende jaar (koopsom, aanbetaling, bijkomende kosten, slotbetaling): te controleren door de financiele administratie. De kleur verdwijnt bij 'Wijzigen voertuig' > Bedragen lopend jaar gecontroleerd = Ja, of vanzelf bij de jaarovergang.",
    'Activakaart: geel = ontbreekt of te controleren (afschrijving eindigt dit jaar); groen = afschrijving afgerond (aanschafjaar + afschrijvingstermijn < lopend jaar) of ' + dsNaar() + ': geen activakaart nodig.'
  ].map(s => '<p class="toel">' + esc(s) + '</p>').join('');
  return h;
}

// ---------- Voertuigen komende jaren ----------
function renderI() {
  const jr = lopendJaar(), jaren = [jr + 1, jr + 2, jr + 3, jr + 4];
  const kop = ['V-nummer', 'Kredietnr.', 'Gebruiksdoel', 'Soort aanschaf', 'Aanschafjaar', 'Afschrijftermijn', 'Einde levensduur', 'Te activeren', 'Jaar activering', 'Activanummer', 'Exploitatienr.', 'Jaarlease (info)', ...jaren, 'Opmerking'];
  let h = '<h1>Voertuigen komende jaren ' + (jr + 1) + '-' + (jr + 4) + '</h1><table class="grid pdf"><thead><tr>' + kop.map(k => '<th>' + esc(k) + '</th>').join('') + '</tr></thead><tbody>';
  const tot = { teact: 0, j: [0, 0, 0, 0] };
  for (const i of S.vi) {
    const fl = activaVlag(i.nr, i.activa);
    const acls = fl === 1 ? 'gl' : fl === 2 ? 'gr' : i.activaGeel ? 'gl' : '';
    const afs = viAfschr(i);
    const afsTxt = i.reg === 'Lease-koop' ? afs + ' (+' + viDL(i) + ')' : afs;
    h += '<tr>' + td(i.nr) + td(i.kred) + td(i.doel) + td(i.reg) + td(i.jaar) + '<td class="n">' + esc(afsTxt ?? '') + '</td>' + td(viEinde(i)) + td(viTeact(i), 'b') + td(viActjr(i)) +
      td(i.activa, '', acls) + td(i.expl) + td(viJlease(i), 'b') + jaren.map(y => td(viJaarBedrag(i, y), 'b')).join('') + td(i.opm) + '</tr>';
    tot.teact += N(viTeact(i)); jaren.forEach((y, k) => tot.j[k] += viJaarBedrag(i, y));
  }
  h += '<tr class="leeg"><td colspan="17"></td></tr><tr class="tot"><td colspan="7">Totaal</td>' + td(tot.teact, 'b') + '<td colspan="4"></td>' + tot.j.map(x => td(x, 'b')).join('') + '<td></td></tr></tbody></table>';
  h += '<h2>Toelichting</h2>' + [
    'Eén regel per V-nummer: het eerstvolgende voertuig. Volgorde: aanschafjaar, daarna V-nummer. Geel = activanummer nog invullen of aanpassen.',
    'Te activeren: lease-koop = aanbetaling + belettering + opbouw + slotbetaling; koop = koopprijs (invullen; Sport incl. btw).',
    'Uitgaven per jaar: lease-koop aanbetaling, belettering en opbouw in aanschafjaar, slotbetaling in jaar activering; koop in aanschafjaar. Lease-koop Sport: bedragen incl. btw.',
    "Jaarovergang: de regels van het nieuwe jaar gaan naar 'In gebruik & te vervangen <jj>'; hier komt het volgende voertuig voor terug.",
    'Afschrijftermijn lease-koop: 6 (+2) = 6 jaar afschrijving na activering, 2 jaar (of 1) tot de slotbetaling; samen de levensduur van 8 jaar.',
    'Standaardbedragen lease-koop: zie het Dashboard.'
  ].map(s => '<p class="toel">' + esc(s) + '</p>').join('');
  return h;
}

// ---------- Buiten gebruik, Wijzigingen, Oude lijst ----------
function renderBG() {
  let h = '<h1>Voertuigen buiten gebruik</h1><table class="grid pdf"><thead><tr>' + ['V-nummer', 'Kredietnr.', 'Kenteken', 'Gebruiksdoel', 'Aanschafjaar', 'Datum buiten gebruik', 'Activakaart'].map(k => '<th>' + k + '</th>').join('') + '</tr></thead><tbody>';
  for (const g of S.bg) {
    const d = typeof g.datum === 'string' ? nlDatum(g.datum) : g.datum;
    h += '<tr>' + td(g.nr) + td(g.kred) + td(g.kent) + td(g.doel) + td(g.jaar, '', leeg(g.jaar) ? 'gl' : '') + td(d, '', leeg(d) ? 'gl' : '') + td(g.activa) + '</tr>';
  }
  return h + '</tbody></table><p class="toel">Oude voertuigen (zonder volgnummer) hebben alleen een jaar. Geel = onbekend, aanvullen.</p>';
}
function renderLog() {
  let h = '<h1>Wijzigingen</h1><table class="grid pdf"><thead><tr>' + ['Datum en tijd', 'Gebruiker', 'Actie', 'Tabblad', 'V-nummer', 'Veld', 'Was', 'Wordt'].map(k => '<th>' + k + '</th>').join('') + '</tr></thead><tbody>';
  for (const r of S.log) {
    const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(r[0]);
    h += '<tr><td>' + (m ? m[3] + '-' + m[2] + '-' + m[1] + ' ' + m[4] + ':' + m[5] : esc(r[0])) + '</td>' + r.slice(1).map(x => '<td>' + esc(x) + '</td>').join('') + '</tr>';
  }
  return h + '</tbody></table>';
}
function renderOud() {
  const [kop, ...rows] = S.oudeLijst;
  let h = '<h1>Voertuigen (oude lijst)</h1><table class="grid pdf"><thead><tr>' + kop.map(k => '<th>' + esc(k) + '</th>').join('') + '</tr></thead><tbody>';
  for (const r of rows) h += '<tr>' + r.map((x, c) => td(x, [14, 16].includes(c) ? 'b' : '')).join('') + '</tr>';
  return h + '</tbody></table>';
}

// ---------- Invoer ----------
function renderInvoer() {
  const L = keuzelijsten();
  let h = '<div class="invoer"><h1>' + esc(F.def.titel) + '</h1><div class="knoppen"><button class="ok" data-act="ok">Bevestigen</button>' +
    (F.def.extra ? '<button class="wk" data-act="extra">' + esc(F.def.extra.tekst) + '</button>' : '') +
    '<button data-act="terug">Terug naar dashboard</button></div><p class="notitie" style="font-style:italic">Vul de gele cellen in en klik op Bevestigen. Rood = nog invullen.</p><table>';
  for (const v of F.def.velden) {
    const cls = (F.rood.has(v.nm) ? 'rood' : '') + (v.grijs ? ' grijs' : '');
    const val = F.vals[v.nm] ?? '';
    let inp;
    if (v.lijst) {                     // keuzelijst; bij vrije lijsten kan ook een nieuwe waarde worden getypt
      const opts = L[v.lijst].map(String);
      if (val && !opts.includes(val)) opts.unshift(val);
      inp = '<select data-veld="' + v.nm + '" class="' + cls + '"><option value=""></option>' + opts.map(o => '<option' + (o === val ? ' selected' : '') + '>' + esc(o) + '</option>').join('') +
        (v.vrij ? '<option value="' + NIEUW + '">(anders: zelf invullen…)</option>' : '') + '</select>';
    } else {
      inp = '<input data-veld="' + v.nm + '" class="' + cls + '" value="' + esc(val) + '"' + (v.grijs ? ' readonly' : '') + ' autocomplete="off">';
    }
    const hint = F.def.hint ? F.def.hint(v.nm) : '';
    h += '<tr><td class="lab">' + esc(v.label) + '</td><td>' + inp + '</td><td class="hint">' + esc(hint) + '</td></tr>';
  }
  h += '</table>' + F.def.notes.map(n => '<p class="notitie">' + esc(n) + '</p>').join('') + '</div>';
  return h;
}
// Velden bijwerken zonder het scherm opnieuw op te bouwen (voorgevulde waarden en hints).
const NIEUW = '__nieuw__';
function vernieuwVelden() {
  document.querySelectorAll('[data-veld]').forEach(el => {
    const v = F.vals[el.dataset.veld] ?? '';
    if (el.tagName === 'SELECT' && v && ![...el.options].some(o => o.value === v)) { const o = document.createElement('option'); o.textContent = v; el.insertBefore(o, el.options[1] || null); }
    if (el.value !== v) el.value = v;
    const h = el.closest('tr').querySelector('.hint'); if (h) h.textContent = F.def.hint ? F.def.hint(el.dataset.veld) : '';
  });
}
function koppelInvoer() {
  document.querySelectorAll('[data-veld]').forEach(el => {
    const nm = el.dataset.veld;
    el.addEventListener('input', () => { F.vals[nm] = el.value; F.dirty.add(nm); });
    el.addEventListener('change', () => {
      if (el.value === NIEUW) {          // nieuwe waarde typen
        const w = (prompt('Nieuwe waarde voor ' + F.def.velden.find(v => v.nm === nm).label + ':', '') || '').trim();
        if (w && ![...el.options].some(o => o.value === w)) { const o = document.createElement('option'); o.textContent = w; el.insertBefore(o, el.options[1] || null); }
        el.value = w || (F.vals[nm] ?? '');
      }
      F.vals[nm] = el.value; F.dirty.add(nm);
      if (F.def.wijzig) { F.def.wijzig(nm); vernieuwVelden(); }
    });
  });
}

// ---------- klikken ----------
document.addEventListener('click', e => {
  const t = e.target.closest('[data-tab],[data-act],[data-scherm]');
  if (!t) return;
  if (t.dataset.tab) {
    if (t.dataset.tab !== 'Invoer' && F && actieveTab === 'Invoer') { /* invulscherm blijft bewaard */ }
    actieveTab = t.dataset.tab; render(); return;
  }
  if (t.dataset.scherm) { toonScherm(t.dataset.scherm); return; }
  switch (t.dataset.act) {
    case 'dash': actieveTab = 'Dashboard'; render(); break;
    case 'print': afdrukken(); break;
    case 'pdf': maakPdf(); break;
    case 'jaar': jaarovergangHandmatig(); break;
    case 'ok': syncInvoer(); voerUit(F.def.ok); break;
    case 'extra': syncInvoer(); voerUit(F.def.extra.actie); break;
    case 'terug': sluitScherm(); break;
    case 'oefen': oefenenStarten(); break;
    case 'oefenstop': oefenenStoppen(); break;
  }
});
function syncInvoer() { document.querySelectorAll('[data-veld]').forEach(el => { if (F.vals[el.dataset.veld] !== el.value) { F.vals[el.dataset.veld] = el.value; } }); }

// ---------- afdrukken en PDF ----------
function afdrukken() { document.getElementById('printDatum').textContent = 'Afgedrukt: ' + nlDatum(isoDatum(vandaag())); window.print(); }
function maakPdf() {
  if (!window.jspdf) return melding('PDF-module niet geladen.');
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  const titel = actieveTab, datum = nlDatum(isoDatum(vandaag()));
  let y = 18;
  const tabellen = document.querySelectorAll('#sheets table.pdf');
  const koppen = document.querySelectorAll('#sheets h1, #sheets h2');
  doc.setFontSize(13); doc.text(document.querySelector('#sheets h1').textContent, 10, 14);
  tabellen.forEach((tb, k) => {
    const h2 = tb.previousElementSibling && tb.previousElementSibling.tagName === 'H2' ? tb.previousElementSibling.textContent : '';
    if (h2) { doc.setFontSize(10); doc.text(h2, 10, y + 2); y += 4; }
    const kopKleur = tb.classList.contains('d2') ? [198, 89, 17] : [31, 78, 121];
    const kleuren = { or: [255, 217, 179], gl: [255, 255, 0], gr: [198, 239, 206], wk: [226, 239, 218] };
    doc.autoTable({
      html: tb, startY: y + 1, useCss: false, theme: 'grid', margin: { left: 8, right: 8, top: 16, bottom: 14 },
      styles: { fontSize: 6, cellPadding: 0.7, overflow: 'linebreak', lineColor: [200, 200, 200], lineWidth: 0.1, textColor: [30, 30, 30] },
      headStyles: { fillColor: kopKleur, textColor: [255, 255, 255], fontStyle: 'bold' },
      didParseCell: d => {
        const el = d.cell.raw; if (!el || !el.classList) return;
        if (d.section === 'body') {
          for (const k in kleuren) if (el.classList.contains(k)) d.cell.styles.fillColor = kleuren[k];
          if (el.classList.contains('n')) d.cell.styles.halign = 'right';
          if (el.parentElement && el.parentElement.classList.contains('tot')) { d.cell.styles.fontStyle = 'bold'; d.cell.styles.fillColor = [242, 242, 242]; }
        }
      }
    });
    y = doc.lastAutoTable.finalY + 6;
  });
  const toel = [...document.querySelectorAll('#sheets p.toel')].map(p => p.textContent);
  if (toel.length) {
    doc.setFontSize(7);
    for (const s of toel) {
      const regels = doc.splitTextToSize(s, 275);
      if (y + regels.length * 3 > 195) { doc.addPage(); y = 18; }
      doc.text(regels, 10, y); y += regels.length * 3 + 1;
    }
  }
  const n = doc.getNumberOfPages();
  for (let p = 1; p <= n; p++) {
    doc.setPage(p); doc.setFontSize(8);
    doc.text('Gemeente Best - Wagenparkbeheer', 8, 7);
    doc.text(titel, 148.5, 7, { align: 'center' });
    doc.text('Afgedrukt: ' + datum, 289, 7, { align: 'right' });
    doc.text('Pagina ' + p + ' van ' + n, 289, 205, { align: 'right' });
  }
  doc.save(titel.replace(/[\\/:*?"<>|&]/g, '').replace(/\s+/g, ' ') + ' ' + datum + '.pdf');
}

// ---------- openen en opslaan (.json) ----------
function toonBestandInfo() {
  document.getElementById('fileInfo').innerHTML = (oefen ? '<b>OEFENEN</b> · ' : '') + (bestandNaam ? 'Bestand: ' + esc(bestandNaam) : 'Startgegevens (nog geen .json geopend)') +
    (gewijzigd ? ' <span class="dirty">● niet opgeslagen wijzigingen</span>' : '');
}
function laadStand(obj, naam) {
  const s = obj;
  if (!s || !Array.isArray(s.vi) || !s.p) throw new Error('Dit is geen wagenpark-bestand.');
  if (!s.v1) { s.v1 = (s.voertuigen || []).filter(v => v.status === 'In gebruik'); s.v2 = (s.voertuigen || []).filter(v => v.status !== 'In gebruik'); delete s.voertuigen; }
  s.bg = s.bg || []; s.log = s.log || []; s.archief = s.archief || []; s.geschrapt = s.geschrapt || []; s.oudeLijst = s.oudeLijst || [[]];
  S = s; F = null; bestandNaam = naam || ''; gewijzigd = false;
  const zonderStand = () => JSON.stringify(Object.assign({}, S, { stand: null }));
  const voor = zonderStand();
  const m = bijOpenen();
  sorteerV();
  if (zonderStand() !== voor) gewijzigd = true;
  actieveTab = 'Dashboard';
  toonBestandInfo(); render();
  if (m) melding(m);
}
function standVoorOpslaan() { return JSON.stringify(Object.assign({ versie: 1, opgeslagen: new Date().toISOString() }, S), null, 1); }
async function opslaan(alsNieuw) {
  if (oefen) return melding('Je bent aan het oefenen: er wordt niets bewaard.\nKlik op "Stoppen met oefenen" om terug te gaan naar de echte gegevens.');
  const data = standVoorOpslaan();
  try {
    if (window.showSaveFilePicker && (alsNieuw || !bestandHandle)) {
      bestandHandle = await window.showSaveFilePicker({ suggestedName: bestandNaam || 'wagenpark.json', types: [{ description: 'Wagenpark (.json)', accept: { 'application/json': ['.json'] } }] });
      bestandNaam = bestandHandle.name;
    }
    if (bestandHandle) {
      const w = await bestandHandle.createWritable(); await w.write(data); await w.close();
    } else {
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([data], { type: 'application/json' }));
      a.download = bestandNaam || 'wagenpark.json'; a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 2000);
      if (!bestandNaam) bestandNaam = 'wagenpark.json';
    }
    gewijzigd = false; toonBestandInfo();
  } catch (e) { if (e.name !== 'AbortError') melding('Opslaan is niet gelukt: ' + e.message); }
}
async function openen() {
  if (oefen) return melding('Stop eerst met oefenen.');
  if (gewijzigd && !vraag('Er zijn niet opgeslagen wijzigingen. Toch een ander bestand openen?')) return;
  if (window.showOpenFilePicker) {
    try {
      const [h] = await window.showOpenFilePicker({ types: [{ description: 'Wagenpark (.json)', accept: { 'application/json': ['.json'] } }] });
      const tekst = await (await h.getFile()).text();
      laadStand(JSON.parse(tekst), h.name); bestandHandle = h;
    } catch (e) { if (e.name !== 'AbortError') melding('Openen is niet gelukt: ' + e.message); }
  } else document.getElementById('fileInput').click();
}
document.getElementById('fileInput').addEventListener('change', async e => {
  const f = e.target.files[0]; if (!f) return;
  try { laadStand(JSON.parse(await f.text()), f.name); bestandHandle = null; } catch (er) { melding('Openen is niet gelukt: ' + er.message); }
  e.target.value = '';
});
document.getElementById('bOpen').addEventListener('click', openen);
document.getElementById('bSave').addEventListener('click', () => opslaan(false));
document.getElementById('bSaveAs').addEventListener('click', () => opslaan(true));
window.addEventListener('beforeunload', e => { if (gewijzigd) { e.preventDefault(); e.returnValue = ''; } });
const gebEl = document.getElementById('gebruiker');
gebEl.value = localStorage.getItem('wagenpark_gebruiker') || '';
gebEl.addEventListener('change', () => localStorage.setItem('wagenpark_gebruiker', gebEl.value.trim()));

// ---------- start ----------
laadStand(JSON.parse(document.getElementById('initData').textContent), '');
