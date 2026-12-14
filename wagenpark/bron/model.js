'use strict';
// ================= Wagenparkbeheer: rekenmodel en acties (overgezet uit de Excel-macro's) =================
let S = null;                 // de hele stand (wordt opgeslagen als .json)
const PERS_JAREN = 8;
const STD_AFSCHR = 8;

// ---------- algemene hulpfuncties ----------
function leeg(x) { return x === null || x === undefined || (typeof x === 'string' && x.trim() === ''); }
function isNum(x) { return typeof x === 'number' && isFinite(x); }
function N(x) { x = ev(x); return isNum(x) ? x : 0; }                       // Excel N() / NulOf
function Leeg(w, vervang) { return leeg(w) ? vervang : w; }
function r2(x) { return Math.round((x + (x >= 0 ? 1e-9 : -1e-9)) * 100) / 100; }
function basis(v) { v = String(v ?? ''); const i = v.indexOf('-'); return i >= 0 ? v.slice(0, i) : v; }
function volg(v) { v = String(v ?? ''); const i = v.indexOf('-'); return i >= 0 ? (parseInt(v.slice(i + 1), 10) || 0) : 0; }
function nummer(b, n) { return b + '-' + String(n).padStart(2, '0'); }
function up(x) { return String(x ?? '').trim().toUpperCase(); }
function cmpTxt(a, b) { a = up(a); b = up(b); return a < b ? -1 : a > b ? 1 : 0; }
function cmpVal(a, b) {      // sorteren zoals Excel: getallen voor tekst, lege cellen achteraan
  const la = leeg(a), lb = leeg(b);
  if (la || lb) return la === lb ? 0 : (la ? 1 : -1);
  if (isNum(a) && isNum(b)) return a - b;
  if (isNum(a)) return -1; if (isNum(b)) return 1;
  return cmpTxt(a, b);
}
function vandaag() { return new Date(); }
function isoDatum(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
function nlDatum(iso) { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso); return m ? m[3] + '-' + m[2] + '-' + m[1] : iso; }

// ---------- parameters (Dashboard) ----------
const P = {
  get aanbet() { return N(S.p.aanbet); }, get belet() { return N(S.p.belet); }, get opbouw() { return N(S.p.opbouw); },
  get slot() { return N(S.p.slot); }, get slotJr() { return N(S.p.slotJr); }, get lev() { return N(S.p.lev); },
  get afschr() { return this.lev - this.slotJr - 1; }, get lease() { return N(S.p.lease); }, get btw() { return N(S.p.btw); }
};
// Waarde van een cel: getal, tekst of een verwijzing naar een standaardbedrag (=p_...).
function ev(x) {
  if (typeof x === 'string' && x.startsWith('=')) {
    let s = 0;
    for (const t of x.slice(1).split('+')) {
      const k = t.trim();
      s += ({ p_Aanbet: P.aanbet, p_Belet: P.belet, p_Opbouw: P.opbouw, p_Slot: P.slot, p_Lease: P.lease }[k] ?? 0);
    }
    return s;
  }
  return x;
}
function lopendJaar() { return Number(S.lopendJaar); }
function dsVan() { return String(S.doorschuifVan ?? '').trim(); }
function dsNaar() { return String(S.doorschuifNaar ?? '').trim(); }
function btwFactor(doel) { return String(doel ?? '').trim().toLowerCase() === 'sport' ? 1 + P.btw : 1; }
function komendeJarenTxt() { const j = lopendJaar(); return String(j + 1).slice(-2) + '-' + String(j + 4).slice(-2); }
function naamVBlad() { return 'In gebruik & te vervangen ' + String(lopendJaar()).slice(-2); }
function naamIBlad() { return 'Voertuigen komende jaren ' + komendeJarenTxt(); }
const BG = 'Buiten gebruik';

// ---------- blad 'In gebruik & te vervangen': v1 = deel 1 (in gebruik), v2 = deel 2 (nog aan te schaffen) ----------
function alleV() { return S.v1.concat(S.v2); }
function vKost(v) { return v.wijze === 'Lease-koop' ? N(v.aanb) + N(v.bijk) + N(v.slot) : ev(v.kost); }
function vVal(v, k) { return k === 'kost' ? vKost(v) : ev(v[k]); }
function zoekRij(b, status) { return alleV().find(v => basis(v.nr) === b && v.status === status) || null; }
function zoekNummer(nr) { return alleV().find(v => String(v.nr ?? '') === nr) || null; }
function lijstVan(v) { return S.v1.includes(v) ? S.v1 : S.v2; }
function verwijderV(v) { const l = lijstVan(v); l.splice(l.indexOf(v), 1); }
function teVervangen(st) { return String(st ?? '').startsWith('Te vervangen'); }
function teVervangenAanwezig(b) { return S.v2.some(v => basis(v.nr) === b && teVervangen(v.status)); }
// controlevlaggen (verborgen kolommen R t/m W)
function vFlags(v, deel1) {
  const jr = lopendJaar(), g = ev(v.jaar), j = ev(v.actjr), s = v.ctrl, w = v.wijze;
  const f = {};
  if (deel1) {
    f.fl1 = isNum(g) && g === jr && s != jr && w === 'Lease-koop' ? 1 : 0;
    f.fl2 = isNum(j) && j === jr && s != jr && w === 'Lease-koop' ? 1 : 0;
    f.fl3 = isNum(g) && g === jr && s != jr && w === 'Koop' ? 1 : 0;
    f.fl4 = (f.fl1 || f.fl2 || f.fl3) && (leeg(v.expl) || v.expl === 'n.n.b.') ? 1 : 0;
  }
  f.fl5 = activaVlag(v.nr, v.activa, ev(v.jaar), ev(v.lev));
  return f;
}
function activaVlag(nr, activa, jaar, lev) {
  if (leeg(nr)) return 0;
  if (String(nr).slice(0, 3) === dsNaar()) return 2;                       // V03 altijd groen
  if (jaar !== undefined) {
    const g = isNum(jaar) ? jaar : 0, h = isNum(lev) ? lev : 0;
    if (g > 0 && h > 0 && g + h === lopendJaar()) return 1;
    if (g > 0 && h > 0 && g + h < lopendJaar()) return 2;
  }
  return (leeg(activa) || activa === 'n.n.b.') ? 1 : 0;
}

// ---------- blad 'Voertuigen komende jaren' ----------
function vervallen(i) { return String(i.opm ?? '').startsWith('VERVALLEN'); }
function viDL(i) { return leeg(i.hd) ? P.slotJr : N(i.hd); }
function viHA(i) { return i.reg !== 'Lease-koop' ? null : (i.std ? P.aanbet : i.ha); }
function viHB(i) { return i.reg !== 'Lease-koop' ? null : (i.std ? P.belet + P.opbouw : i.hb); }
function viHS(i) { return i.reg !== 'Lease-koop' ? null : (i.std ? P.slot : i.hs); }
function viAfschr(i) { return i.reg === 'Lease-koop' ? P.lev - viDL(i) - 1 : i.afschr; }   // lease-koop: activeringsduur (econ. levensduur 8 - jaren tot slotbetaling - 1)
function viAfschrVanaf(i) { return i.reg === 'Lease-koop' || i.reg === 'Koop' ? N(viActjr(i)) + 1 : null; }
function viEinde(i) { return i.reg === 'Lease-koop' ? N(i.jaar) + P.lev : i.reg === 'Koop' ? N(i.jaar) + N(viAfschr(i)) : 0; }
function viActjr(i) { return i.reg === 'Lease-koop' ? N(i.jaar) + viDL(i) : i.reg === 'Koop' ? N(i.jaar) : 0; }
function viTeact(i) { return i.reg === 'Lease-koop' ? (N(viHA(i)) + N(viHB(i)) + N(viHS(i))) * btwFactor(i.doel) : i.teact; }
function viJlease(i) { return i.reg === 'Lease-koop' ? (leeg(i.jlease) || i.jlease === 0 ? P.lease : i.jlease) : 0; }
function viJaarBedrag(i, y) {
  if (i.nul) return 0;
  if (i.reg === 'Lease-koop') {
    return btwFactor(i.doel) * ((y === N(i.jaar) ? N(viHA(i)) + N(viHB(i)) : 0) + (y === viActjr(i) ? N(viHS(i)) : 0));
  }
  return y === N(i.jaar) ? N(i.teact) : 0;
}
function viVal(i, k) {
  switch (k) {
    case 'afschr': return viAfschr(i); case 'einde': return viEinde(i); case 'teact': return viTeact(i);
    case 'actjr': return viActjr(i); case 'jlease': return viJlease(i);
    case 'ha': return viHA(i); case 'hb': return viHB(i); case 'hs': return viHS(i);
    default: return i[k];
  }
}
function zoekVI(b) { return S.vi.find(i => basis(i.nr) === b) || null; }
// SchrijfVIRij: delen = null -> standaardbedragen; anders [aanbetaling, belettering, opbouw, slotbetaling]
function schrijfVI(i, delen) {
  if (i.reg === 'Lease-koop') {
    if (!delen) { i.std = true; delete i.ha; delete i.hb; delete i.hs; }
    else { i.std = false; i.ha = Number(delen[0]); i.hb = Number(delen[1]) + Number(delen[2]); i.hs = Number(delen[3]); }
    if (leeg(i.jlease) || i.jlease === 0) i.jlease = null;
    delete i.nul;
  } else {
    if (i.std !== undefined) { i.teact = null; i.afschr = null; }           // formules van lease-koop vervallen
    delete i.std; delete i.ha; delete i.hb; delete i.hs;
    i.jlease = 0;
    delete i.nul;
  }
}
function markeerActiva(i, aan) { i.activaGeel = !!aan; }
function sorteerVI() { S.vi.sort((a, b) => cmpVal(N(a.jaar), N(b.jaar)) || cmpVal(a.nr, b.nr)); }
function sorteerV() { S.v1.sort((a, b) => cmpVal(a.nr, b.nr)); S.v2.sort((a, b) => cmpVal(a.nr, b.nr)); }
function sorteerBG() { S.bg.sort((a, b) => cmpVal(a.nr, b.nr)); }
function isGeschrapt(b) { return S.geschrapt.some(x => up(x) === up(b)); }
function schrapToevoegen(b) { if (!isGeschrapt(b)) S.geschrapt.push(b); }
function schrapVerwijderen(b) { const k = S.geschrapt.findIndex(x => up(x) === up(b)); if (k >= 0) S.geschrapt.splice(k, 1); }
function archiveerVI(i) {
  S.archief.push([new Date().toISOString().slice(0, 19), i.nr, i.kred ?? '', i.doel ?? '', i.reg ?? '', i.jaar ?? '', viAfschr(i) ?? '', viEinde(i),
    viTeact(i) ?? '', viActjr(i), i.activa ?? '', i.expl ?? '', viJlease(i), ...[1, 2, 3, 4].map(k => viJaarBedrag(i, lopendJaar() + k)),
    i.opm ?? '', viHA(i) ?? '', viHB(i) ?? '', viHS(i) ?? '', i.hm ?? '']);
}

// ---------- nummers ----------
function maxVolg(b) {
  let m = 0;
  for (const v of alleV()) if ((v.status === 'In gebruik' || teVervangen(v.status)) && basis(v.nr) === b && volg(v.nr) > m) m = volg(v.nr);
  for (const g of S.bg) { const vn = String(g.nr ?? ''); if (up(basis(vn)) === b && volg(vn) > m) m = volg(vn); }
  return m;
}
function nummerBestaatAl(v) { return !!zoekNummer(v) || S.bg.some(g => up(g.nr) === up(v)); }
function maxNr(v, m) { const b = up(basis(v)); if (b[0] === 'V' && b.length > 1 && /^\d+$/.test(b.slice(1)) && Number(b.slice(1)) > m) return Number(b.slice(1)); return m; }
function volgendBasisNummer() {
  let m = 0;
  for (const v of alleV()) m = maxNr(v.nr, m);
  for (const i of S.vi) m = maxNr(i.nr, m);
  for (const g of S.bg) if (String(g.nr ?? '').includes('-')) m = maxNr(g.nr, m);     // oude nummers zonder volgnummer tellen niet mee
  return 'V' + String(m + 1).padStart(2, '0');
}
function baseBestaat(b) {
  for (const v of alleV()) if ((v.status === 'In gebruik' || teVervangen(v.status)) && basis(v.nr) === b) return "op '" + naamVBlad() + "'";
  if (zoekVI(b)) return "op '" + naamIBlad() + "'";
  if (S.bg.some(g => up(basis(g.nr)) === b)) return "op 'Buiten gebruik'";
  return '';
}

// ---------- keuzelijsten (verborgen kolommen Q:AD op het Dashboard) ----------
function keuzelijsten() {
  const L = { te: [], inG: [], vi: [], doel: [], ber: [], expl: [], jaar: [], reg: ['Koop', 'Lease-koop'], jn: ['Ja', 'Nee'], basis: ['Nieuw voertuig'], alle: [], oud: ['Buiten gebruik', 'Doorschuiven', 'Blijft in gebruik'], mapD: [], mapE: [] };
  const uniek = (arr, s) => { s = String(s ?? '').trim(); if (s && !arr.some(x => up(x) === up(s))) arr.push(s); };
  const map = (d, e) => { d = String(d ?? '').trim(); e = String(e ?? '').trim(); if (!d || !e || e === 'n.n.b.') return; if (L.mapD.some(x => up(x) === up(d))) return; L.mapD.push(d); L.mapE.push(e); };
  const bas = [];
  for (const v of alleV()) {
    const st = String(v.status ?? '');
    if (st === 'In gebruik' || teVervangen(st)) {
      if (!leeg(v.nr)) (st === 'In gebruik' ? L.inG : L.te).push(String(v.nr));
      uniek(L.doel, v.doel); uniek(bas, basis(v.nr)); map(v.doel, v.expl);
      if (!leeg(v.nr)) L.alle.push(String(v.nr));
      if (String(v.ber ?? '') !== 'n.n.b.') uniek(L.ber, v.ber);
      if (String(v.expl ?? '') !== 'n.n.b.') uniek(L.expl, v.expl);
    }
  }
  for (const i of S.vi) {
    if (N(i.jaar) > lopendJaar() && !leeg(i.nr)) L.vi.push(String(i.nr));
    uniek(L.doel, i.doel); uniek(bas, basis(i.nr)); map(i.doel, i.expl);
    if (String(i.expl ?? '') !== 'n.n.b.') uniek(L.expl, i.expl);
  }
  for (let k = 1; k <= 4; k++) L.jaar.push(lopendJaar() + k);
  for (const b of bas.sort(cmpTxt)) if (!zoekVI(b)) { const r = zoekRij(b, 'In gebruik'); if (r) L.basis.push(String(r.nr)); }
  L.doel.sort(cmpTxt); L.ber.sort(cmpTxt); L.expl.sort(cmpTxt);
  return L;
}
function explVoorDoel(d) { const L = keuzelijsten(); const k = L.mapD.findIndex(x => up(x) === up(d)); return k >= 0 ? L.mapE[k] : ''; }

// ---------- wijzigingenlogboek (was -> wordt) ----------
const V_KOPPEN = [['nr', 'V-nummer'], ['kred', 'Kredietnr.'], ['kent', 'Kenteken'], ['doel', 'Gebruiksdoel'], ['wijze', 'Soort aanschaf'], ['ber', 'Berijder'],
  ['jaar', 'Aanschafjaar'], ['lev', 'Levensduur'], ['kost', 'Aanschafkosten'], ['actjr', 'Te activeren in jaar'], ['activa', 'Activakaart'], ['aanb', 'Aanbetaling'],
  ['bijk', 'Bijkomende kosten'], ['slot', 'Slotbetaling'], ['expl', 'Exploitatienr.'], ['lease', 'Leasesom 1 jaar'], ['status', 'Status']];
const I_KOPPEN = [['kred', 'Kredietnr.'], ['doel', 'Gebruiksdoel'], ['reg', 'Soort aanschaf'], ['jaar', 'Aanschafjaar'], ['afschr', 'Afschrijftermijn'],
  ['activa', 'Activanummer'], ['teact', 'Te activeren'], ['jlease', 'Jaarlease'], ['expl', 'Exploitatienr.'], ['opm', 'Opmerking']];
const B_KOPPEN = [['kred', 'Kredietnr.'], ['kent', 'Kenteken'], ['doel', 'Gebruiksdoel'], ['jaar', 'Aanschafjaar'], ['datum', 'Datum buiten gebruik'], ['activa', 'Activakaart']];
function norm(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return String(r2(v));
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return nlDatum(s);
  return s;
}
function normLeeg(v) { const s = norm(v); return s === '0' ? '' : s; }
function leesStand() {
  const d = [];
  for (const v of alleV()) {
    const st = String(v.status ?? '');
    if (st === 'In gebruik' || teVervangen(st)) {
      d.push(['R|V|' + v.nr, norm(v.doel) + ', ' + norm(v.kent) + ', ' + st]);
      for (const [k, h] of V_KOPPEN) d.push(['V|' + v.nr + '|' + h, norm(vVal(v, k))]);
    }
  }
  for (const i of S.vi) {
    d.push(['R|I|' + i.nr, norm(i.doel) + ', ' + norm(i.reg) + ', ' + norm(i.jaar)]);
    for (const [k, h] of I_KOPPEN) d.push(['I|' + i.nr + '|' + h, norm(viVal(i, k))]);
  }
  for (const g of S.bg) {
    d.push(['R|B|' + g.nr, norm(g.doel) + ', ' + norm(g.kent)]);
    for (const [k, h] of B_KOPPEN) d.push(['B|' + g.nr + '|' + h, norm(g[k])]);
  }
  return d;
}
function bladNaam(code) { return code === 'V' ? naamVBlad() : code === 'I' ? naamIBlad() : BG; }
function gebruiker() { return (typeof HUIDIG !== 'undefined' && HUIDIG ? HUIDIG.naam : '') || 'onbekend'; }
function vangWijzigingen(actie) {
  try {
    const nieuw = leesStand();
    if (!S.stand) { S.stand = nieuw; return; }
    const oud = new Map(S.stand), nw = new Map(nieuw), regels = [];
    const nu = new Date(), t = isoDatum(nu) + 'T' + nu.toTimeString().slice(0, 8);
    const log = (code, nr, veld, was, wordt) => regels.push([t, gebruiker(), actie, bladNaam(code), nr, veld, was, wordt]);
    for (const [k, w] of oud) if (k.startsWith('R|') && !nw.has(k)) { const p = k.split('|'); log(p[1], p[2], '(hele regel verwijderd)', w, ''); }
    for (const [k, w] of nw) {
      const p = k.split('|');
      if (k.startsWith('R|')) { if (!oud.has(k)) log(p[1], p[2], '(hele regel toegevoegd)', '', w); }
      else if (oud.has(k) && oud.get(k) !== w) log(p[0], p[1], p[2], oud.get(k), w);
    }
    S.log.push(...regels);
    S.stand = nieuw;
    if (regels.length) markeerGewijzigd();
  } catch (e) { console.error(e); }                       // logboek mag een actie nooit blokkeren
}

// ---------- verplaatsen ----------
function naarBuitenGebruik(v, datum) {
  S.bg.push({ nr: v.nr, kred: v.kred ?? null, kent: v.kent ?? null, doel: v.doel ?? null, jaar: v.jaar ?? null, datum: isoDatum(datum), activa: v.activa ?? null, org: JSON.parse(JSON.stringify(v)) });   // org: gegevens toen het in gebruik was (overzicht per peildatum)
  verwijderV(v);
  sorteerBG();
}
function leegV() { return { nr: null, kred: null, kent: null, doel: null, wijze: null, ber: null, jaar: null, lev: null, kost: null, actjr: null, activa: null, aanb: null, bijk: null, slot: null, expl: null, lease: null, status: null, ctrl: null }; }
function leegI() { return { nr: null, kred: null, doel: null, reg: null, jaar: null, activa: null, expl: null, opm: null, hm: null, hd: null, activaGeel: false, jlease: null, teact: null, afschr: null }; }

// ---------- VullKomendeJaren: lijst komende jaren volgt de voertuigen in gebruik ----------
function vullKomendeJaren() {
  const jr = lopendJaar(); let n = 0;
  // A. personenvoertuigen: geen koopsom maar aanbetaling, bijkomende kosten en slotbetaling
  for (const i of S.vi) {
    if (i.reg === 'Koop' && !vervallen(i) && N(viAfschr(i)) === PERS_JAREN) {
      i.reg = 'Lease-koop'; schrijfVI(i, null); markeerActiva(i, true); n++;
    }
  }
  // B. voertuigen in gebruik
  for (const v of S.v1.slice()) {
    if (String(v.status) !== 'In gebruik') continue;
    if (!(N(v.jaar) > 0 && N(v.lev) > 0)) continue;
    const b = basis(v.nr), e = N(v.jaar) + N(v.lev), overdue = e <= jr, jaarNieuw = overdue ? jr + 1 : e;
    const lease = v.wijze === 'Lease-koop', pers = N(v.lev) === PERS_JAREN, doel = String(v.doel ?? ''), fac = btwFactor(doel);
    let ri = zoekVI(b);
    if (ri) {
      if (!vervallen(ri) && ri.reg !== 'Doorschuiven') {
        const handm = !leeg(ri.hm);
        if (overdue || !handm) {
          if (jaarNieuw > jr + 4) { archiveerVI(ri); S.vi.splice(S.vi.indexOf(ri), 1); n++; ri = null; }
          else if (N(ri.jaar) !== jaarNieuw) {
            ri.jaar = jaarNieuw; markeerActiva(ri, true);                        // jaar verschoven: activakaart aanpassen
            if (b === dsVan()) { const rd = zoekVI(dsNaar()); if (rd) rd.jaar = jaarNieuw; }
            n++;
          }
        }
        if (ri && !handm) {
          if (ri.reg === 'Koop') {
            if (N(ri.teact) !== N(vKost(v)) || N(viAfschr(ri)) !== N(v.lev)) {
              ri.teact = N(vKost(v)); ri.afschr = N(v.lev); markeerActiva(ri, true); n++;
            }
          } else if (ri.reg === 'Lease-koop' && lease) {
            const a = N(v.aanb) / fac, bk = N(v.bijk) / fac, s = N(v.slot) / fac;
            if (a + bk + s > 0) {
              if (Math.abs(a - N(viHA(ri))) > 0.005 || Math.abs(bk - N(viHB(ri))) > 0.005 || Math.abs(s - N(viHS(ri))) > 0.005) {
                schrijfVI(ri, [a, bk, 0, s]); markeerActiva(ri, true); n++;
              }
            }
          }
        }
      }
    } else if (!teVervangenAanwezig(b) && !isGeschrapt(b) && jaarNieuw <= jr + 4) {
      const lease2 = lease || pers;                                              // personenvoertuig: altijd lease-koop
      const i = leegI();
      i.nr = nummer(b, maxVolg(b) + 1); i.doel = doel; i.reg = lease2 ? 'Lease-koop' : 'Koop'; i.jaar = jaarNieuw;
      let ex = String(v.expl ?? ''); if (!ex || ex === 'n.n.b.') ex = explVoorDoel(doel);
      if (ex && ex !== 'n.n.b.') i.expl = isNaN(Number(ex)) ? ex : Number(ex);
      S.vi.push(i);
      schrijfVI(i, null); markeerActiva(i, true);
      if (lease2) {
        if (lease) {
          const a = N(v.aanb), bk = N(v.bijk), s = N(v.slot);
          if (a + bk + s > 0) schrijfVI(i, [a / fac, bk / fac, 0, s / fac]);
          const dl = N(v.actjr) - N(v.jaar);
          if (dl >= 1 && dl <= 3) i.hd = dl;
        }
      } else { i.teact = N(vKost(v)); i.afschr = N(v.lev); }
      n++;
      if (b === dsVan() && !zoekVI(dsNaar())) {                                // V01 wordt V03: doorschuifregel in de lijst
        const rn = zoekRij(dsNaar(), 'In gebruik'), d = leegI();
        d.nr = nummer(dsNaar(), maxVolg(dsNaar()) + 1); d.doel = rn ? rn.doel : doel; d.reg = 'Doorschuiven'; d.jaar = jaarNieuw;
        S.vi.push(d); schrijfVI(d, null);
      }
    }
  }
  if (n > 0) sorteerVI();
  return n;
}

// ---------- jaarovergang ----------
function zetOverNaarVoertuigen(i, jaar) {
  const lease = i.reg === 'Lease-koop', fac = btwFactor(i.doel), ro = zoekRij(basis(i.nr), 'In gebruik'), v = leegV();
  v.nr = i.nr; v.kred = Leeg(i.kred, 'n.n.b.'); v.kent = 'n.n.b.'; v.doel = i.doel; v.wijze = i.reg;
  v.ber = Leeg(ro ? ro.ber : '', 'n.n.b.'); v.jaar = jaar; v.actjr = viActjr(i); v.activa = Leeg(i.activa, 'n.n.b.');
  let w = i.expl; if (leeg(w) && ro) w = ro.expl;
  if (lease) {
    v.lev = P.lev; v.aanb = r2(N(viHA(i)) * fac); v.bijk = r2(N(viHB(i)) * fac); v.slot = r2(N(viHS(i)) * fac);
    v.lease = viJlease(i); v.expl = Leeg(w, 'n.n.b.');
  } else {
    v.lev = viAfschr(i) ?? null; v.kost = Leeg(i.teact, 'n.n.b.');
    if (!leeg(w)) v.expl = w;
  }
  v.status = 'Te vervangen ' + jaar;
  S.v2.push(v);
}
function voerJaarovergangUit() {
  const nieuwJaar = lopendJaar() + 1;
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  for (let k = S.vi.length - 1; k >= 0; k--) {
    const i = S.vi[k];
    if (N(i.jaar) <= nieuwJaar) {
      if (i.reg !== 'Doorschuiven' && !vervallen(i)) zetOverNaarVoertuigen(i, nieuwJaar);
      S.vi.splice(k, 1);
    }
  }
  S.lopendJaar = nieuwJaar;
  vullKomendeJaren();
  sorteerVI(); sorteerV();
  vangWijzigingen('Jaarovergang');
}

// ---------- bij openen (Auto_Open) ----------
function bijOpenen() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld bij openen)');
  if (vullKomendeJaren() > 0) vangWijzigingen('Automatisch bijgewerkt (komende jaren)');
  let melding = '';
  if (vandaag().getFullYear() > lopendJaar()) {
    while (vandaag().getFullYear() > lopendJaar()) voerJaarovergangUit();
    melding = 'Jaarovergang uitgevoerd. Lopend jaar is nu ' + lopendJaar() + '.\nControleer de lijsten en sla het bestand op.';
  }
  return melding;
}
