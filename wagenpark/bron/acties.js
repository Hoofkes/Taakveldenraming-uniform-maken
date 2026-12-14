'use strict';
// ================= invulschermen (blad 'Invoer') en knopacties =================
let F = null;      // huidig invulscherm: {code, vals, rood, grijs, dirty, def}

function parseGetal(s) {
  let t = String(s).replace(/€/g, '').replace(/\s/g, '');
  if (t === '') return null;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t) || t.includes(',')) t = t.replace(/\./g, '').replace(',', '.');
  if (!/^-?(\d+\.?\d*|\.\d+)$/.test(t)) return null;
  const x = Number(t); return isFinite(x) ? x : null;
}
// Waarde van een invulveld: leeg = null, getal = number, anders de tekst.
function W(nm) {
  const s = String(F.vals[nm] ?? '').trim();
  if (s === '') return null;
  const x = parseGetal(s); return x === null ? s : x;
}
function WS(nm) { const w = W(nm); return w === null ? '' : String(w); }
function rood(nm) { F.rood.add(nm); }
function blokKleur() { F.rood.clear(); }
function mis(t, nm, label) { if (W(nm) === null) { t.push(label); rood(nm); } }
function misGetal(t, nm, label) {
  const w = W(nm);
  if (w === null) mis(t, nm, label);
  else if (typeof w !== 'number') { t.push(label + ' (moet een getal zijn)'); rood(nm); }
}
function wijzigt(nm, huidig) { if (W(nm) === null) return false; return normLeeg(W(nm)) !== normLeeg(huidig); }
function melding(s) { alert(s); }
function vraag(s) { return confirm(s); }
function toonWaarde(x, fmt) {
  x = ev(x);
  if (x === null || x === undefined) return '';
  if (typeof x === 'number') return fmt ? fmtBedrag(x, true) : String(r2(x)).replace('.', ',');
  return String(x);
}
function zet(nm, x) { F.vals[nm] = toonWaarde(x, F.def.velden.find(v => v.nm === nm)?.fmt); }

// ---------- definities van de schermen ----------
const SCHERMEN = {
  NV: () => ({
    titel: 'Nieuw voertuig (geen vervanging) - lopend boekjaar ' + lopendJaar(), ok: nieuwVoertuigUitvoeren,
    velden: [{ nm: 'NV_Nr', label: 'V-nummer (automatisch)', grijs: true }, { nm: 'NV_Doel', label: 'Gebruiksdoel', lijst: 'doel', vrij: true },
      { nm: 'NV_Reg', label: 'Soort aanschaf', lijst: 'reg' }, { nm: 'NV_Ber', label: 'Berijder (optioneel)', lijst: 'ber', vrij: true },
      { nm: 'NV_Expl', label: 'Exploitatienr. (optioneel)', lijst: 'expl', vrij: true }, { nm: 'NV_Activa', label: 'Activanummer (optioneel)' }, { nm: 'NV_Koop', label: 'Koop: bedrag', fmt: 1 },
      { nm: 'NV_Afschr', label: 'Koop: afschrijftermijn (jr)' }, { nm: 'NV_Aanb', label: 'Lease: aanbetaling', fmt: 1 },
      { nm: 'NV_Bijk', label: 'Lease: bijkomende kosten', fmt: 1 }, { nm: 'NV_Slot', label: 'Lease: slotbetaling (raming)', fmt: 1 }],
    notes: ["Het voertuig komt bij 'nog aan te schaffen' (raming; lease excl. btw, Sport: btw erbij).",
      "V-nummer en volgnummer (-01) worden automatisch toegekend. Aankoop bevestigen via 'Vervanging voertuig'.",
      'Lease-koop: de standaardbedragen van het Dashboard worden ingevuld (aan te passen); leeg = standaardbedrag. Afschrijftermijn leeg = 8 jaar.'],
    init() { zet('NV_Nr', nummer(volgendBasisNummer(), 1)); },
    wijzig(nm) {                       // lease-koop: standaardbedragen invullen
      if (nm !== 'NV_Reg') return;
      const std = { NV_Aanb: P.aanbet, NV_Bijk: P.belet + P.opbouw, NV_Slot: P.slot };
      for (const k in std) {
        if (WS('NV_Reg') === 'Lease-koop') { if (W(k) === null || !F.dirty.has(k)) zet(k, std[k]); }
        else if (!F.dirty.has(k)) F.vals[k] = '';
      }
    }
  }),
  VV: () => ({
    titel: 'Vervanging voertuig - lopend boekjaar ' + lopendJaar(), ok: vervangingVoertuigUitvoeren,
    extra: { tekst: 'Werkelijke prijzen verwerken (raming vervangen)', actie: werkelijkePrijzenUitvoeren },
    velden: [{ nm: 'VV_Nieuw', label: 'Nieuw voertuig (uit planning)', lijst: 'te' }, { nm: 'VV_OudInfo', label: 'Huidig voertuig (aanpasbaar)', lijst: 'inG' },
      { nm: 'VV_Reg', label: 'Soort aanschaf (aanpasbaar)', lijst: 'reg' }, { nm: 'VV_Kenteken', label: 'Nieuw kenteken' },
      { nm: 'VV_Ber', label: 'Berijder', lijst: 'ber', vrij: true }, { nm: 'VV_Krediet', label: 'Kredietnummer (optioneel)' }, { nm: 'VV_Activa', label: 'Activanummer (optioneel)' },
      { nm: 'VV_Kosten', label: 'Koop: aanschafkosten', fmt: 1 }, { nm: 'VV_Aanb', label: 'Lease: aanbetaling', fmt: 1 },
      { nm: 'VV_Bijk', label: 'Lease: bijkomende kosten', fmt: 1 }, { nm: 'VV_Slot', label: 'Lease: slotbetaling (raming)', fmt: 1 },
      { nm: 'VV_Uit', label: 'Huidig voertuig: wat gebeurt ermee?', lijst: 'oud' }],
    notes: ['Alleen voertuigen uit de planning (met budget). Huidig voertuig = eerste 3 tekens (Vxx); voorgevulde cellen zijn aan te passen.',
      'Doorschuiven (bijv. V01 wordt V03) of afstoten (buiten gebruik) is een keuze; alleen het doorschuifvoertuig kan doorschuiven.',
      'Bedragen zoals geboekt (Sport incl. btw); slotbetaling is een raming (leeg = planning).',
      "Knop 'Werkelijke prijzen verwerken': vervangt alleen de geraamde bedragen door de werkelijke prijzen; het voertuig blijft bij 'nog aan te schaffen' (kenteken niet nodig). Lege bedragvelden = raming blijft staan."],
    wijzig(nm) {
      if (nm !== 'VV_Nieuw') return;
      const nv = WS('VV_Nieuw'), rn = zoekNummer(nv);
      const eerste = (() => { if (!nv.includes('-')) return null; const b = basis(nv) + '-'; return alleV().find(v => String(v.nr ?? '').startsWith(b)) || null; })();
      const set = (k, x) => { if (!F.dirty.has(k)) F.vals[k] = x; };
      set('VV_OudInfo', !nv ? '' : !eerste ? '' : eerste.nr === nv ? '(geen huidig voertuig)' : String(eerste.nr));
      set('VV_Reg', rn ? String(rn.wijze ?? '') : '');
      set('VV_Ber', nv && eerste ? String(eerste.ber ?? '') : '');
      set('VV_Uit', !nv ? 'Buiten gebruik' : (nv.includes('-') && basis(nv) === dsVan() ? 'Doorschuiven' : 'Buiten gebruik'));
      // werkelijke prijzen al verwerkt: die bedragen voorinvullen
      for (const [k, c] of [['VV_Kosten', 'kost'], ['VV_Aanb', 'aanb'], ['VV_Bijk', 'bijk'], ['VV_Slot', 'slot']]) {
        if (F.dirty.has(k)) continue;
        F.vals[k] = rn && rn.werkelijk ? toonWaarde(c === 'kost' ? (rn.wijze === 'Lease-koop' ? null : rn.kost) : rn[c], true) : '';
      }
    },
    hint(nm) {        // raming tonen naast de bedragvelden
      const rn = zoekNummer(WS('VV_Nieuw')); if (!rn) return '';
      const c = { VV_Kosten: 'kost', VV_Aanb: 'aanb', VV_Bijk: 'bijk', VV_Slot: 'slot' }[nm]; if (!c) return '';
      if (c === 'kost' && rn.wijze === 'Lease-koop') return '';
      if (c !== 'kost' && rn.wijze !== 'Lease-koop') return '';
      const x = c === 'kost' ? rn.kost : ev(rn[c]);
      return (rn.werkelijk ? 'werkelijk: ' : 'raming: ') + (isNum(x) ? fmtBedrag(x, true) : (x ?? '(leeg)'));
    }
  }),
  WV: () => ({
    titel: 'Wijzigen voertuig - lopend boekjaar ' + lopendJaar(), ok: wijzigenVoertuigUitvoeren,
    velden: [{ nm: 'WV_Voertuig', label: 'Voertuig', lijst: 'alle' }, { nm: 'WV_Krediet', label: 'Kredietnr.' }, { nm: 'WV_Kent', label: 'Kenteken' },
      { nm: 'WV_Doel', label: 'Gebruiksdoel', lijst: 'doel', vrij: true }, { nm: 'WV_Reg', label: 'Soort aanschaf', lijst: 'reg' },
      { nm: 'WV_Ber', label: 'Berijder', lijst: 'ber', vrij: true }, { nm: 'WV_Jaar', label: 'Aanschafjaar' }, { nm: 'WV_Lev', label: 'Levensduur' },
      { nm: 'WV_Koop', label: 'Aanschafkosten (koop)', fmt: 1 }, { nm: 'WV_ActJr', label: 'Jaar activering' }, { nm: 'WV_Activa', label: 'Activakaart' },
      { nm: 'WV_Aanb', label: 'Aanbetaling (lease-koop)', fmt: 1 }, { nm: 'WV_Bijk', label: 'Bijkomende kosten (lease-koop)', fmt: 1 },
      { nm: 'WV_Slot', label: 'Slotbetaling (raming)', fmt: 1 }, { nm: 'WV_Expl', label: 'Exploitatienr.', lijst: 'expl', vrij: true },
      { nm: 'WV_Lease', label: 'Jaarlease', fmt: 1 }, { nm: 'WV_Ctrl', label: 'Bedragen lopend jaar gecontroleerd?', lijst: 'jn' },
      { nm: 'WV_Uit', label: 'Buiten gebruik stellen?', lijst: 'jn' }],
    notes: ['Kies eerst het voertuig: de velden worden dan voorgevuld met de huidige waarden. Pas aan wat verandert.',
      'In gebruik: werkelijke bedragen; slotbetaling blijft een raming. Nog aan te schaffen: ramingen (Sport incl. btw).',
      'Gecontroleerd = Ja: exploitatienummer moet zijn ingevuld (staat voorgevuld op basis van het gebruiksdoel); de licht oranje bedragen verdwijnen. Lease-koop: aanschafkosten = totaal van aanbetaling, bijkomende kosten en slotbetaling.'],
    wijzig(nm) {
      if (nm !== 'WV_Voertuig') return;
      const v = zoekNummer(WS('WV_Voertuig'));
      for (const [k, c] of WV_VELDEN) if (!F.dirty.has(k)) zet(k, v ? vVal(v, c) : null);
      if (!F.dirty.has('WV_Expl') && v && (leeg(v.expl) || v.expl === 'n.n.b.')) zet('WV_Expl', explVoorDoel(v.doel) || null);
    }
  }),
  IT: () => ({
    titel: 'Voertuig vervangen ' + komendeJarenTxt() + ' (komende jaren)', ok: investeringToevoegenUitvoeren,
    velden: [{ nm: 'IT_Nr', label: 'Voertuig (nieuw, of vervanging van)', lijst: 'basis' }, { nm: 'IT_Doel', label: 'Gebruiksdoel', lijst: 'doel', vrij: true },
      { nm: 'IT_Reg', label: 'Soort aanschaf', lijst: 'reg' }, { nm: 'IT_Jaar', label: 'Aanschafjaar', lijst: 'jaar' },
      { nm: 'IT_Krediet', label: 'Kredietnummer (optioneel)' }, { nm: 'IT_Activa', label: 'Activanummer (optioneel)' }, { nm: 'IT_Koop', label: 'Koop: koopprijs', fmt: 1 },
      { nm: 'IT_Afschr', label: 'Koop: afschrijftermijn (jr)' }, { nm: 'IT_Aanb', label: 'Lease: aanbetaling', fmt: 1 },
      { nm: 'IT_Bijk', label: 'Lease: bijkomende kosten', fmt: 1 }, { nm: 'IT_Slot', label: 'Lease: slotbetaling', fmt: 1 }],
    notes: ['Bedragen leeg = standaardbedrag. Lease excl. btw (Sport: btw komt erbij).',
      'V-nummer en volgnummer worden automatisch toegekend (nieuw -01, vervanging -02 of hoger).'],
    init() { F.vals.IT_Nr = 'Nieuw voertuig'; F.vals.IT_Jaar = String(lopendJaar() + 1); }
  }),
  IW: () => ({
    titel: 'Voertuig wijzigen ' + komendeJarenTxt() + ' (komende jaren)', ok: investeringWijzigenUitvoeren,
    velden: [{ nm: 'IW_Nr', label: 'Voertuig', lijst: 'vi' }, { nm: 'IW_Krediet', label: 'Kredietnr.' }, { nm: 'IW_Doel', label: 'Gebruiksdoel', lijst: 'doel', vrij: true },
      { nm: 'IW_Reg', label: 'Soort aanschaf', lijst: 'reg' }, { nm: 'IW_Jaar', label: 'Aanschafjaar', lijst: 'jaar' }, { nm: 'IW_Afschr', label: 'Afschrijftermijn (jr)' },
      { nm: 'IW_Koop', label: 'Koop: te activeren', fmt: 1 }, { nm: 'IW_Aanb', label: 'Lease: aanbetaling', fmt: 1 }, { nm: 'IW_Bijk', label: 'Lease: bijkomende kosten', fmt: 1 },
      { nm: 'IW_Slot', label: 'Lease: slotbetaling', fmt: 1 }, { nm: 'IW_Slotjr', label: 'Lease: slotbetaling na (jaren)' },
      { nm: 'IW_Std', label: 'Lease: terug naar standaard?', lijst: 'jn' }, { nm: 'IW_Activa', label: 'Activanummer' },
      { nm: 'IW_Expl', label: 'Exploitatienr.', lijst: 'expl', vrij: true }, { nm: 'IW_Lease', label: 'Jaarlease (info)', fmt: 1 }, { nm: 'IW_Opm', label: 'Opmerking' },
      { nm: 'IW_Einde', label: 'Einde levensduur (berekend)', grijs: true }, { nm: 'IW_ActJr', label: 'Jaar activering (berekend)', grijs: true },
      { nm: 'IW_Teact', label: 'Te activeren (berekend)', fmt: 1, grijs: true }],
    notes: ['Kies eerst het voertuig: de velden worden dan voorgevuld met de huidige waarden. Pas aan wat verandert.',
      'Lease-bedragen excl. btw (Sport: btw komt erbij). Grijze velden zijn berekend.', "Alleen jaren na het lopende jaar. Voor dit jaar: 'Wijzigen voertuig'."],
    wijzig(nm) {
      if (nm !== 'IW_Nr') return;
      const i = S.vi.find(x => String(x.nr) === WS('IW_Nr'));
      for (const [k, c] of IW_VELDEN) if (!F.dirty.has(k)) zet(k, i ? viVal(i, c) : null);
      if (!F.dirty.has('IW_Slotjr')) zet('IW_Slotjr', i && i.reg === 'Lease-koop' ? viActjr(i) - N(i.jaar) : null);
      if (!F.dirty.has('IW_Koop')) zet('IW_Koop', i && i.reg === 'Koop' ? i.teact : null);
    }
  }),
  IA: () => ({
    titel: 'Voertuig ' + komendeJarenTxt() + ' verwijderen (komende jaren)', ok: investeringAfvoerenUitvoeren,
    velden: [{ nm: 'IA_Nr', label: 'Voertuig', lijst: 'vi' }],
    notes: ['Het huidige voertuig blijft in gebruik.', 'Alleen jaren na het lopende jaar.']
  })
};
const WV_VELDEN = [['WV_Krediet', 'kred'], ['WV_Kent', 'kent'], ['WV_Doel', 'doel'], ['WV_Reg', 'wijze'], ['WV_Ber', 'ber'], ['WV_Jaar', 'jaar'], ['WV_Lev', 'lev'],
  ['WV_Koop', 'kost'], ['WV_ActJr', 'actjr'], ['WV_Activa', 'activa'], ['WV_Aanb', 'aanb'], ['WV_Bijk', 'bijk'], ['WV_Slot', 'slot'], ['WV_Expl', 'expl'], ['WV_Lease', 'lease']];
const IW_VELDEN = [['IW_Krediet', 'kred'], ['IW_Doel', 'doel'], ['IW_Reg', 'reg'], ['IW_Jaar', 'jaar'], ['IW_Afschr', 'afschr'], ['IW_Aanb', 'ha'], ['IW_Bijk', 'hb'],
  ['IW_Slot', 'hs'], ['IW_Activa', 'activa'], ['IW_Expl', 'expl'], ['IW_Lease', 'jlease'], ['IW_Opm', 'opm'], ['IW_Einde', 'einde'], ['IW_ActJr', 'actjr'], ['IW_Teact', 'teact']];

function toonScherm(code) {
  const L = keuzelijsten();
  if (code === 'VV' && L.te.length === 0) return melding("Er zijn geen voertuigen om in gebruik te nemen.\nEen voertuig moet eerst gepland zijn (budget): 'Nieuw voertuig', of via de jaarovergang.");
  if (code === 'WV' && L.alle.length === 0) return melding('Er zijn geen voertuigen.');
  if ((code === 'IW' || code === 'IA') && L.vi.length === 0) return melding('Er staan geen voertuigen voor komende jaren (na ' + lopendJaar() + ').');
  F = { code, vals: {}, rood: new Set(), dirty: new Set(), def: null };
  F.def = SCHERMEN[code]();
  for (const v of F.def.velden) F.vals[v.nm] = '';
  if (F.def.init) F.def.init();
  if (F.def.wijzig) F.def.velden.forEach(v => F.def.wijzig(v.nm));
  F.dirty.clear();
  actieveTab = 'Invoer';
  render();
}
function sluitScherm() { F = null; actieveTab = 'Dashboard'; render(); }
// Bevestigen: actie uitvoeren, daarna alles opnieuw tekenen
function voerUit(fn) {
  const voor = JSON.stringify(S);
  let klaar = false;
  try { klaar = fn() === true; }
  catch (e) { console.error(e); melding('Fout: ' + e.message); }
  if (JSON.stringify(S) !== voor) markeerGewijzigd();
  if (klaar) sluitScherm(); else render();
}

// ================= lopend boekjaar =================
function voegVoertuigToe(b, doel, lease, ber, expl, a, bk, s, k, af, activa) {
  const jr = lopendJaar(), fac = btwFactor(doel), nr = nummer(b, maxVolg(b) + 1);
  if (nummerBestaatAl(nr)) throw new Error('Het V-nummer ' + nr + ' bestaat al; een V-nummer moet uniek blijven.');
  const v = leegV();
  Object.assign(v, { nr, kred: 'n.n.b.', kent: 'n.n.b.', doel, wijze: lease ? 'Lease-koop' : 'Koop', ber: Leeg(ber, 'n.n.b.'), jaar: jr, activa: Leeg(activa, 'n.n.b.'), expl: Leeg(expl, 'n.n.b.') });
  if (lease) Object.assign(v, { lev: P.lev, aanb: r2(a * fac), bijk: r2(bk * fac), slot: r2(s * fac), lease: P.lease, actjr: jr + P.slotJr });
  else Object.assign(v, { lev: af, kost: k, actjr: jr });
  v.status = 'Te vervangen ' + jr;
  S.v2.push(v);
  sorteerV();
  return nr;
}
function nieuwVoertuigUitvoeren() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  blokKleur();
  const t = [];
  mis(t, 'NV_Doel', 'Gebruiksdoel');
  mis(t, 'NV_Reg', 'Soort aanschaf');
  const lease = WS('NV_Reg') === 'Lease-koop';
  if (W('NV_Reg') !== null) {
    if (lease) {                       // leeg = standaardbedrag
      for (const [k, l] of [['NV_Aanb', 'Aanbetaling'], ['NV_Bijk', 'Bijkomende kosten'], ['NV_Slot', 'Slotbetaling']]) if (W(k) !== null) misGetal(t, k, l);
    } else misGetal(t, 'NV_Koop', 'Koop: bedrag');
  }
  if (t.length) return melding('Nog invullen (rood gemarkeerd): ' + t.join(', ') + '.');
  const b = volgendBasisNummer(), bestaat = baseBestaat(b);
  if (bestaat) { rood('NV_Nr'); return melding(b + ' bestaat al (' + bestaat + "). Een nieuw voertuig krijgt een nieuw V-nummer.\nIs het een vervanging? Dan staat die al gepland (budget): gebruik 'Vervanging voertuig'."); }
  const doel = WS('NV_Doel'), ber = WS('NV_Ber'), expl = W('NV_Expl') ?? '';
  let a = 0, bk = 0, s = 0, k = 0, af = 0;
  if (lease) {
    a = W('NV_Aanb') ?? P.aanbet; bk = W('NV_Bijk') ?? (P.belet + P.opbouw); s = W('NV_Slot') ?? P.slot;
  } else { k = W('NV_Koop'); af = W('NV_Afschr') !== null ? Number(W('NV_Afschr')) : STD_AFSCHR; }
  const v = voegVoertuigToe(b, doel, lease, ber, expl, a, bk, s, k, af, W('NV_Activa'));
  melding(v + " staat nu bij 'nog aan te schaffen' (raming).\nBevestig de aankoop later met 'Vervanging voertuig'.");
  vangWijzigingen('Nieuw voertuig');
  return true;
}
function kentekenFout(kent, oudKent, eigen) {
  if (up(kent) === 'N.N.B.') return "Het kenteken mag niet 'n.n.b.' zijn.";
  if (oudKent && up(kent) === up(oudKent)) return 'Het kenteken moet een nieuw kenteken zijn, niet dat van het huidige voertuig.';
  for (const v of S.v1) if (up(v.kent) === up(kent) && v !== eigen) return 'Dit kenteken staat al bij ' + v.nr + '.';
  return '';
}
function oudVoertuigUit(b, datum, doorschuif) {
  if (doorschuif && b === dsVan()) {
    let naarNr = nummer(dsNaar(), maxVolg(dsNaar()) + 1), naarDoel = null;
    const rd = zoekRij(dsNaar(), 'In gebruik');
    if (rd) { naarNr = nummer(dsNaar(), maxVolg(dsNaar()) + 1); naarDoel = rd.doel; naarBuitenGebruik(rd, datum); }
    const ro = zoekRij(b, 'In gebruik');
    if (ro) {
      while (nummerBestaatAl(naarNr)) naarNr = nummer(dsNaar(), volg(naarNr) + 1);
      ro.nr = naarNr;
      if (naarDoel !== null && naarDoel !== undefined) ro.doel = naarDoel;
    }
  } else {
    const ro = zoekRij(b, 'In gebruik');
    if (ro) naarBuitenGebruik(ro, datum);
  }
}
function vervangingVoertuigUitvoeren() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  blokKleur();
  const t = [];
  mis(t, 'VV_Nieuw', 'Nieuw voertuig (uit planning)');
  if (t.length) return melding('Kies eerst het nieuwe voertuig uit de planning (rood gemarkeerd).');
  const v = WS('VV_Nieuw');
  let rn = zoekNummer(v);
  if (!rn) return melding(v + " staat niet op '" + naamVBlad() + "'.");
  if (!teVervangen(rn.status)) return melding(v + ' is al in gebruik.');
  const regSheet = rn.wijze === 'Lease-koop';
  let lease = regSheet;
  if (W('VV_Reg') !== null) lease = WS('VV_Reg') === 'Lease-koop';
  const doel = String(rn.doel ?? ''), b = basis(v);
  let oudNr = '', ro0 = null, bOud = '';
  if (W('VV_OudInfo') !== null && !WS('VV_OudInfo').startsWith('(')) oudNr = WS('VV_OudInfo');
  if (oudNr) {
    ro0 = zoekNummer(oudNr);
    if (!ro0) { rood('VV_OudInfo'); return melding(oudNr + " staat niet op '" + naamVBlad() + "'."); }
    if (String(ro0.status) !== 'In gebruik') { rood('VV_OudInfo'); return melding(oudNr + ' is niet in gebruik.'); }
    bOud = basis(oudNr);
  }
  mis(t, 'VV_Kenteken', 'Nieuw kenteken');
  if (lease) {
    misGetal(t, 'VV_Aanb', 'Aanbetaling'); misGetal(t, 'VV_Bijk', 'Bijkomende kosten');
    if (W('VV_Slot') !== null) misGetal(t, 'VV_Slot', 'Slotbetaling');
  } else misGetal(t, 'VV_Kosten', 'Aanschafkosten');
  if (t.length) return melding('Nog invullen (rood gemarkeerd): ' + t.join(', ') + '.');
  const nieuwKent = WS('VV_Kenteken').trim();
  const oudKent = ro0 ? String(ro0.kent ?? '').trim() : '';
  const f = kentekenFout(nieuwKent, oudKent, ro0);
  if (f) { rood('VV_Kenteken'); return melding(f); }
  let keuze = WS('VV_Uit'); if (!keuze) keuze = 'Buiten gebruik';
  const doorschuif = keuze === 'Doorschuiven', uit = !!ro0 && keuze !== 'Blijft in gebruik';
  if (doorschuif) {
    if (!ro0) { rood('VV_Uit'); return melding('Er is geen huidig voertuig om door te schuiven.'); }
    if (bOud !== dsVan()) { rood('VV_Uit'); return melding('Doorschuiven kan alleen voor ' + dsVan() + ' (wordt ' + dsNaar() + "). Kies 'Buiten gebruik' of 'Blijft in gebruik'."); }
  }
  const datum = vandaag();
  let bericht;
  if (!ro0) bericht = v + ' in gebruik nemen?\nEr is geen huidig voertuig dat vervangen wordt.';
  else if (doorschuif) bericht = v + ' als vervanging bevestigen?\nHet huidige voertuig ' + bOud + ' schuift door naar ' + dsNaar() + '; het huidige ' + dsNaar() + '-voertuig gaat buiten gebruik.';
  else if (uit) bericht = v + ' als vervanging bevestigen?\nHet huidige voertuig ' + bOud + ' gaat buiten gebruik (afgestoten).';
  else bericht = v + ' als vervanging bevestigen?\nHet huidige voertuig ' + bOud + ' blijft in gebruik.';
  if (!vraag(bericht)) return;
  if (uit) oudVoertuigUit(bOud, datum, doorschuif);
  let a = 0, bk = 0, s = 0, k = 0, slotGegeven = false;
  if (lease) {
    a = W('VV_Aanb'); bk = W('VV_Bijk');
    slotGegeven = W('VV_Slot') !== null; if (slotGegeven) s = W('VV_Slot');
    if (lease !== regSheet && !slotGegeven) { s = r2(P.slot * btwFactor(doel)); slotGegeven = true; }
  } else k = W('VV_Kosten');
  let ber = '';
  if (W('VV_Ber') !== null && WS('VV_Ber') !== 'n.n.b.') ber = WS('VV_Ber');
  rn = zoekNummer(v);
  if (lease !== regSheet) {                         // soort aanschaf is bij aankoop aangepast
    rn.wijze = lease ? 'Lease-koop' : 'Koop';
    if (lease) { rn.lev = P.lev; rn.lease = P.lease; rn.kost = null; }
    else { rn.lev = STD_AFSCHR; rn.aanb = rn.bijk = rn.slot = null; rn.lease = null; }
  }
  rn.kent = nieuwKent;
  let dlj = N(rn.actjr) - N(rn.jaar);               // geplande jaren tot de slotbetaling
  if (dlj < 1 || dlj > 3) dlj = P.slotJr;
  rn.jaar = datum.getFullYear(); rn.inGebruik = isoDatum(datum);
  if (lease) {
    rn.actjr = datum.getFullYear() + dlj; rn.aanb = a; rn.bijk = bk;
    if (slotGegeven) rn.slot = s;                    // leeg = raming uit de planning blijft staan
  } else { rn.actjr = datum.getFullYear(); rn.kost = k; }
  if (W('VV_Krediet') !== null) rn.kred = W('VV_Krediet');
  if (W('VV_Activa') !== null) rn.activa = W('VV_Activa');
  if (ber) rn.ber = ber;
  rn.status = 'In gebruik';
  delete rn.werkelijk;
  verwijderV(rn); S.v1.push(rn);                    // naar deel 1
  sorteerV();
  schrapVerwijderen(b);                             // nieuw voertuig: nieuwe cyclus
  vullKomendeJaren();
  melding(v + ' is in gebruik genomen (datum ' + nlDatum(isoDatum(datum)) + ').' +
    (doorschuif ? '\nHet vorige voertuig ' + bOud + ' is doorgeschoven naar ' + dsNaar() + '.' : uit ? '\nHet vorige voertuig ' + bOud + " staat op 'Buiten gebruik'." : ''));
  vangWijzigingen('Vervanging voertuig');
  return true;
}
// NIEUW: werkelijke prijzen vervangen de ramingen van een voertuig in 'nog aan te schaffen' (zonder het in gebruik te nemen).
function werkelijkePrijzenUitvoeren() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  blokKleur();
  const t = [];
  mis(t, 'VV_Nieuw', 'Nieuw voertuig (uit planning)');
  if (t.length) return melding('Kies eerst het voertuig uit de planning (rood gemarkeerd).');
  const v = WS('VV_Nieuw'), rn = zoekNummer(v);
  if (!rn) return melding(v + " staat niet op '" + naamVBlad() + "'.");
  if (!teVervangen(rn.status)) return melding(v + ' is al in gebruik.');
  const lease = rn.wijze === 'Lease-koop';
  if (W('VV_Reg') !== null && WS('VV_Reg') !== rn.wijze) {
    rood('VV_Reg');
    return melding("De soort aanschaf van " + v + " is " + rn.wijze + ". Een andere soort aanschaf kan alleen bij 'Bevestigen' (in gebruik nemen).");
  }
  const velden = lease ? [['VV_Aanb', 'aanb', 'Aanbetaling'], ['VV_Bijk', 'bijk', 'Bijkomende kosten'], ['VV_Slot', 'slot', 'Slotbetaling']]
    : [['VV_Kosten', 'kost', 'Aanschafkosten']];
  if (!velden.some(([k]) => W(k) !== null)) {
    velden.forEach(([k]) => rood(k));
    return melding('Vul de werkelijke prijs in (rood gemarkeerd)' + (lease ? '; lege bedragvelden houden de raming.' : '.'));
  }
  for (const [k, , l] of velden) if (W(k) !== null) misGetal(t, k, l);
  if (t.length) return melding('Controleer (rood gemarkeerd): ' + t.join(', ') + '.');
  const regels = [];
  for (const [k, c, l] of velden) if (W(k) !== null) {
    const oud = ev(rn[c]);
    regels.push(l + ': ' + (isNum(oud) ? fmtBedrag(oud, true) : (oud ?? '(leeg)')) + ' -> ' + fmtBedrag(W(k), true));
  }
  if (!vraag('Ramingen van ' + v + ' vervangen door de werkelijke prijzen?\n' + regels.join('\n') + "\n\nHet voertuig blijft bij 'nog aan te schaffen'. In gebruik nemen doe je met 'Bevestigen'.")) return;
  for (const [k, c] of velden) if (W(k) !== null) rn[c] = W(k);
  rn.werkelijk = true;
  melding('De werkelijke prijzen van ' + v + ' zijn verwerkt (lichtgroen op het tabblad).');
  vangWijzigingen('Werkelijke prijzen (raming vervangen)');
  return true;
}
function wijzigenVoertuigUitvoeren() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  blokKleur();
  const t = [];
  mis(t, 'WV_Voertuig', 'Voertuig');
  if (t.length) return melding('Kies eerst een voertuig uit de lijst (rood gemarkeerd).');
  const v = WS('WV_Voertuig'), r = zoekNummer(v);
  if (!r) return melding(v + " staat niet op '" + naamVBlad() + "'.");
  const gepland = teVervangen(r.status);
  const velden = [['WV_Krediet', 'kred', false], ['WV_Kent', 'kent', false], ['WV_Doel', 'doel', false], ['WV_Reg', 'wijze', false], ['WV_Ber', 'ber', false],
    ['WV_Jaar', 'jaar', true], ['WV_Lev', 'lev', true], ['WV_Koop', 'kost', true], ['WV_ActJr', 'actjr', true], ['WV_Activa', 'activa', false],
    ['WV_Aanb', 'aanb', true], ['WV_Bijk', 'bijk', true], ['WV_Slot', 'slot', true], ['WV_Expl', 'expl', false], ['WV_Lease', 'lease', true]];
  const kop = c => V_KOPPEN.find(x => x[0] === c)[1];
  for (const [nm, c, num] of velden) if (num && W(nm) !== null) misGetal(t, nm, kop(c));
  if (t.length) return melding('Controleer (rood gemarkeerd): ' + t.join(', ') + '.');
  if (W('WV_Kent') !== null) {
    const kent = WS('WV_Kent').trim();
    if (normLeeg(kent) !== normLeeg(r.kent) && up(kent) !== 'N.N.B.') {
      const f = kentekenFout(kent, '', r);
      if (f) { rood('WV_Kent'); return melding(f); }
    }
  }
  const regOud = String(r.wijze ?? '');
  const regNieuw = W('WV_Reg') !== null ? WS('WV_Reg') : regOud;
  const uit = WS('WV_Uit') === 'Ja', ctrl = WS('WV_Ctrl') === 'Ja';
  let aantal = 0;
  for (const [nm, c] of velden) if (!(c === 'kost' && regNieuw === 'Lease-koop')) if (normLeeg(W(nm)) !== normLeeg(vVal(r, c))) aantal++;
  if (ctrl) {
    const e = W('WV_Expl') === null ? String(r.expl ?? '') : WS('WV_Expl');
    if (!e.trim() || up(e) === 'N.N.B.') { rood('WV_Expl'); return melding('Vul eerst het exploitatienummer in (bijv. wegen 617901) voordat je de bedragen als gecontroleerd markeert.'); }
  }
  if (aantal === 0 && !uit && !ctrl) return melding('Er is niets gewijzigd. Pas een van de voorgevulde velden aan.');
  if (uit && !vraag(gepland ? v + ' van de planning halen (nog niet aangeschaft)?' : v + ' buiten gebruik stellen (datum ' + nlDatum(isoDatum(vandaag())) + ')?')) return;
  let wijz = '', bedragGew = false;
  for (const [nm, c, num] of velden) {
    const nw = W(nm), cur = vVal(r, c);
    if (normLeeg(nw) !== normLeeg(cur) && !(c === 'kost' && regNieuw === 'Lease-koop')) {
      if (['kost', 'aanb', 'bijk', 'slot'].includes(c)) bedragGew = true;
      wijz += '\n' + kop(c) + ': ' + (normLeeg(cur) || '(leeg)') + ' -> ' + (normLeeg(nw) || '(leeg)');
      if (nw === null) r[c] = null;
      else if (num) r[c] = Number(nw);
      else if (c === 'kent') r[c] = String(nw).trim();
      else r[c] = nw;
    }
  }
  if (regNieuw !== regOud) {                        // bedragen die niet bij de nieuwe soort aanschaf horen vervallen
    if (regNieuw === 'Lease-koop') r.kost = null;
    else { r.aanb = r.bijk = r.slot = null; r.lease = null; }
  }
  if (bedragGew) r.ctrl = null;                     // bedragen gewijzigd: opnieuw laten controleren
  if (ctrl) { r.ctrl = lopendJaar(); wijz += '\nBedragen lopend jaar gecontroleerd door de financiele administratie'; }
  if (uit) {
    if (gepland) verwijderV(r);
    else {
      naarBuitenGebruik(r, vandaag());
      const ri = zoekVI(basis(v));
      if (ri && vraag('Ook de geplande vervanging ' + ri.nr + ' (' + ri.jaar + ") afvoeren van 'Voertuigen komende jaren'?")) { S.vi.splice(S.vi.indexOf(ri), 1); sorteerVI(); }
    }
  }
  sorteerV();
  vullKomendeJaren();
  if (uit) wijz += '\n' + (gepland ? '(van de planning gehaald)' : '(buiten gebruik gesteld)');
  melding(v + ' is gewijzigd:' + wijz);
  vangWijzigingen('Wijzigen voertuig');
  return true;
}

// ================= komende jaren =================
function investeringToevoegenUitvoeren() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  const jr = lopendJaar();
  blokKleur();
  const t = [];
  mis(t, 'IT_Nr', 'Voertuig'); mis(t, 'IT_Reg', 'Soort aanschaf'); misGetal(t, 'IT_Jaar', 'Aanschafjaar');
  const nieuw = WS('IT_Nr') === 'Nieuw voertuig';
  let b = '', ro = null;
  if (W('IT_Nr') !== null) {
    if (nieuw) b = volgendBasisNummer();
    else {
      b = up(basis(WS('IT_Nr')));
      ro = zoekRij(b, 'In gebruik');
      if (!ro) { rood('IT_Nr'); return melding("Kies 'Nieuw voertuig' of een voertuig uit de lijst."); }
    }
  }
  if (!ro) mis(t, 'IT_Doel', 'Gebruiksdoel');
  if (t.length) return melding('Nog invullen (rood gemarkeerd): ' + t.join(', ') + '.');
  const jaar = Math.round(Number(W('IT_Jaar')));
  if (jaar <= jr) { rood('IT_Jaar'); return melding('Een voertuig dat dit jaar (' + jr + ") wordt aangeschaft, hoort niet op 'Voertuigen komende jaren'.\nGebruik daarvoor de knoppen onder 'Lopend boekjaar'."); }
  if (jaar > jr + 4) { rood('IT_Jaar'); return melding('De lijst loopt t/m ' + (jr + 4) + '. Latere voertuigen komen er automatisch bij zodra hun vervangingsjaar in beeld komt.'); }
  if (zoekVI(b)) return melding(b + " staat al op 'Voertuigen komende jaren'. Gebruik 'Voertuig wijzigen " + komendeJarenTxt() + "'.");
  const lease = WS('IT_Reg') === 'Lease-koop';
  let doel = '', expl = '';
  if (ro) { doel = String(ro.doel ?? ''); expl = ro.expl; }
  if (W('IT_Doel') !== null) doel = WS('IT_Doel');
  const vnr = nummer(b, maxVolg(b) + 1);
  if (nummerBestaatAl(vnr)) { rood('IT_Nr'); return melding(vnr + ' bestaat al; een V-nummer moet uniek blijven.'); }
  const i = leegI();
  Object.assign(i, { nr: vnr, doel, reg: lease ? 'Lease-koop' : 'Koop', jaar });
  if (W('IT_Krediet') !== null) i.kred = W('IT_Krediet');
  if (W('IT_Activa') !== null) i.activa = W('IT_Activa');
  if (!leeg(expl) && expl !== 'n.n.b.') i.expl = expl;
  S.vi.push(i);
  schrijfVI(i, null); markeerActiva(i, true); i.hm = 'H';
  if (lease) {
    if (!(W('IT_Aanb') === null && W('IT_Bijk') === null && W('IT_Slot') === null)) {
      const a = W('IT_Aanb') !== null ? Number(W('IT_Aanb')) : P.aanbet;
      const bk = W('IT_Bijk') !== null ? Number(W('IT_Bijk')) : P.belet + P.opbouw;
      const s = W('IT_Slot') !== null ? Number(W('IT_Slot')) : P.slot;
      schrijfVI(i, [a, bk, 0, s]);
    }
  } else {
    if (W('IT_Koop') !== null) i.teact = Number(W('IT_Koop'));
    i.afschr = W('IT_Afschr') !== null ? Math.round(Number(W('IT_Afschr'))) : STD_AFSCHR;
  }
  if (!leeg(i.activa)) markeerActiva(i, false);       // activanummer al bekend: geen gele markering
  if (!nieuw) schrapVerwijderen(b);
  sorteerVI();
  melding(vnr + " is toegevoegd aan 'Voertuigen komende jaren'.");
  vangWijzigingen('Voertuig vervangen (komende jaren)');
  return true;
}
function investeringWijzigenUitvoeren() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  blokKleur();
  const t = [];
  mis(t, 'IW_Nr', 'Voertuig');
  if (t.length) return melding('Kies eerst een voertuig uit de lijst (rood gemarkeerd).');
  const v = WS('IW_Nr'), r = zoekVI(basis(v)), jr = lopendJaar();
  if (!r) return melding(v + " staat niet op 'Voertuigen komende jaren'.");
  if (N(r.jaar) <= jr) return melding(v + " is voor het lopende jaar. Wijzigen kan via 'Wijzigen voertuig' (lopend boekjaar).");
  if (vervallen(r)) return melding(v + " is vervallen. Verwijder het definitief via de knop 'Voertuig " + komendeJarenTxt() + " verwijderen' zodra de activakaart is aangepast.");
  const regOud = String(r.reg ?? ''), reg = W('IW_Reg') !== null ? WS('IW_Reg') : regOud;
  for (const nm of ['IW_Afschr', 'IW_Koop', 'IW_Aanb', 'IW_Bijk', 'IW_Slot', 'IW_Lease', 'IW_Jaar', 'IW_Slotjr']) if (W(nm) !== null) misGetal(t, nm, 'Waarde');
  if (reg === 'Koop' && regOud !== 'Koop') misGetal(t, 'IW_Koop', 'Koopprijs (nieuwe soort aanschaf is koop)');
  if (!t.length && W('IW_Jaar') !== null && Number(W('IW_Jaar')) <= jr) { rood('IW_Jaar'); return melding("Een voertuig van het lopende jaar hoort niet op 'Voertuigen komende jaren' maar bij 'nog aan te schaffen'.\nKies een aanschafjaar na " + jr + '.'); }
  if (!t.length && W('IW_Jaar') !== null && Number(W('IW_Jaar')) > jr + 4) { rood('IW_Jaar'); return melding('De lijst loopt t/m ' + (jr + 4) + '. Kies een jaar binnen die periode.'); }
  if (!t.length && W('IW_Slotjr') !== null && (Number(W('IW_Slotjr')) < 1 || Number(W('IW_Slotjr')) > 3)) { rood('IW_Slotjr'); return melding('De slotbetaling valt 1 tot 3 jaar na de aanschaf.'); }
  if (t.length) return melding('Controleer (rood gemarkeerd): ' + t.join(', ') + '.');
  // wat is er t.o.v. de huidige waarden aangepast? (vooraf bepalen)
  const chA = wijzigt('IW_Aanb', viHA(r)), chB = wijzigt('IW_Bijk', viHB(r)), chS = wijzigt('IW_Slot', viHS(r));
  const aT = W('IW_Aanb'), bT = W('IW_Bijk'), sT = W('IW_Slot'), std = WS('IW_Std') === 'Ja';
  const chD = reg === 'Lease-koop' && wijzigt('IW_Slotjr', N(viActjr(r)) - N(r.jaar));
  let gew = reg !== regOud || chA || chB || chS || chD;
  gew = gew || wijzigt('IW_Jaar', r.jaar) || wijzigt('IW_Doel', r.doel) || wijzigt('IW_Krediet', r.kred) || wijzigt('IW_Expl', r.expl);
  gew = gew || wijzigt('IW_Opm', r.opm) || wijzigt('IW_Afschr', viAfschr(r)) || wijzigt('IW_Activa', r.activa) || wijzigt('IW_Lease', viJlease(r));
  if (reg === 'Koop') gew = gew || wijzigt('IW_Koop', viTeact(r));
  if (std) gew = true;
  let mut = reg !== regOud || chA || chB || chS || chD || std;
  mut = mut || wijzigt('IW_Jaar', r.jaar) || wijzigt('IW_Afschr', viAfschr(r)) || wijzigt('IW_Doel', r.doel);
  if (reg === 'Koop') mut = mut || wijzigt('IW_Koop', viTeact(r));
  const activaNieuw = wijzigt('IW_Activa', r.activa);
  if (!gew) return melding('Er is niets gewijzigd. Pas een van de voorgevulde velden aan.');
  let nvt = '';
  if (reg !== regOud) { r.reg = reg; schrijfVI(r, null); }
  if (wijzigt('IW_Doel', r.doel)) r.doel = WS('IW_Doel');
  if (wijzigt('IW_Krediet', r.kred)) r.kred = W('IW_Krediet');
  if (wijzigt('IW_Activa', r.activa)) r.activa = W('IW_Activa');
  if (wijzigt('IW_Jaar', r.jaar)) {                // aanschafjaar (en bij doorschuifregel ook het doorschuifvoertuig)
    const jaar = Math.round(Number(W('IW_Jaar')));
    r.jaar = jaar;
    if (basis(r.nr) === dsVan()) { const rd = zoekVI(dsNaar()); if (rd) rd.jaar = jaar; }
  }
  if (reg === 'Lease-koop') {
    if (std) schrijfVI(r, null);
    if (chA || chB || chS) {
      let a = N(viHA(r)), bk = N(viHB(r)), s = N(viHS(r));
      if (chA) a = Number(aT); if (chB) bk = Number(bT); if (chS) s = Number(sT);
      schrijfVI(r, [a, bk, 0, s]);
    }
    if (W('IW_Koop') !== null) nvt += ' koopbedrag';
    if (chD) r.hd = Math.round(Number(W('IW_Slotjr')));
    if (wijzigt('IW_Lease', viJlease(r))) r.jlease = Number(W('IW_Lease'));
  } else {
    if (W('IW_Koop') !== null) r.teact = Number(W('IW_Koop'));
    if (W('IW_Afschr') !== null) r.afschr = Math.round(Number(W('IW_Afschr')));
    else if (leeg(r.afschr)) r.afschr = STD_AFSCHR;
    if (chA || chB || chS) nvt += ' lease-bedragen';
    if (std) nvt += ' standaardbedragen';
  }
  if (wijzigt('IW_Expl', r.expl)) r.expl = WS('IW_Expl');
  if (wijzigt('IW_Opm', r.opm)) r.opm = WS('IW_Opm');
  if (mut) r.hm = 'H';                              // handmatig aangepast: volgt niet meer automatisch het voertuig in gebruik
  const activaKlaar = activaNieuw && !leeg(r.activa);
  if (activaKlaar) markeerActiva(r, false); else if (mut) markeerActiva(r, true);
  sorteerVI();
  const nietGebruikt = /koopbedrag|lease-bedragen|standaardbedragen/.test(nvt) ? '\nNiet gebruikt (past niet bij soort aanschaf ' + reg + ').' : '';
  if (mut && !activaKlaar) melding(v + ' is gewijzigd.\nDe activakaart is geel gemarkeerd: pas die aan.' + nietGebruikt);
  else melding(v + ' is gewijzigd.' + nietGebruikt);
  vangWijzigingen('Voertuig wijzigen (komende jaren)');
  return true;
}
function investeringAfvoerenUitvoeren() {
  vangWijzigingen('Handmatig gewijzigd (vastgesteld)');
  blokKleur();
  const t = [];
  mis(t, 'IA_Nr', 'Voertuig');
  if (t.length) return melding('Kies eerst een voertuig uit de lijst (rood gemarkeerd).');
  const v = WS('IA_Nr'), r = zoekVI(basis(v));
  if (!r) return melding(v + " staat niet op 'Voertuigen komende jaren'.");
  if (N(r.jaar) <= lopendJaar()) return melding(v + " is voor het lopende jaar. Afvoeren kan via 'Wijzigen voertuig' (lopend boekjaar).");
  let m;
  if (vervallen(r)) {
    if (!vraag(r.nr + ' definitief uit de lijst verwijderen?\nHeb je de activakaart al aangepast?')) return;
    S.vi.splice(S.vi.indexOf(r), 1);
    schrapToevoegen(basis(v));
    m = " is definitief verwijderd van 'Voertuigen komende jaren'.";
  } else {
    if (!vraag(r.nr + ' (' + r.jaar + ') laten vervallen?\nHet voertuig blijft met een gele activakaart in de lijst staan, zodat je de activakaart kunt aanpassen.\nVerwijder het daarna definitief met dezelfde knop. Het huidige voertuig blijft in gebruik.')) return;
    r.opm = 'VERVALLEN - activakaart aanpassen, daarna definitief verwijderen';
    r.nul = true;
    markeerActiva(r, true);
    schrapToevoegen(basis(v));
    m = ' is vervallen: de activakaart is geel gemarkeerd. Pas die aan en verwijder het voertuig daarna definitief.';
  }
  sorteerVI();
  melding(v + m);
  vangWijzigingen('Voertuig verwijderen (komende jaren)');
  return true;
}

// ================= jaarovergang (knop) =================
function jaarovergangHandmatig() {
  const w = prompt('Wachtwoord voor de jaarovergang:');
  if (w === null) return;
  if (w !== 'Best') return melding('Onjuist wachtwoord.');
  if (!vraag('Jaarovergang van ' + lopendJaar() + ' naar ' + (lopendJaar() + 1) + ' nu uitvoeren?\nTerugdraaien kan alleen door het bestand opnieuw te openen zonder op te slaan.')) return;
  voerJaarovergangUit();
  markeerGewijzigd();
  render();
  melding('Lopend jaar is nu ' + lopendJaar() + '.');
}
