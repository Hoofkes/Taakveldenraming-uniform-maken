# Wagenparkbeheer – voortgang en afspraken

Laatste update: 15-12-2026. Branch: `claude/nifty-babbage-6fd1gh`, map `wagenpark/`.
Plek bij de gebruiker: map `jaarrekening/mva/stambestand voertuigen` (HTML en databestand `wagenpark-data.json`).

## Historie

1. **Excel zonder macro's + .bas** (branch `claude/festive-cannon-37n264`): `Wagenpark_beheer.xlsx` met module `Wagenpark_macro.bas`. Macro's niet getest in Excel.
2. **Excel met macro's** (`Wagenpark_beheer_.xlsm`): invulschermen, logboek, lijst komende jaren, controlekleuren, afdrukken en mailen. Met bedragen (ramingen, lease, btw).
3. **HTML versie 1 (11 t/m 14-12-2026)**: de .xlsm één-op-één omgezet naar HTML, met bedragen, werkelijke prijzen, rollen en overzichten. Staat in de git-historie (commit e531e90).
4. **HTML versie 2 (15-12-2026, huidig)**: opnieuw opgebouwd in de opzet van de activa-administratie. **Geen bedragen meer**: die staan in de kredietenadministratie en de activa-administratie.

## Doel (afspraak 15-12-2026)

De module gaat over: welke voertuigen hebben we, met welke constructie (koop, lease, lease-koop), hoe lang gaan ze mee (levensduur) en wanneer vervangen we ze. Op elk moment een actueel overzicht, nu en in de toekomst.
- Activa-administratie: hoe investeringslasten verwerkt worden.
- Investeringsmodule / kredieten: in welke jaren geïnvesteerd wordt, en de bedragen.

## Bestanden

| Bestand | Wat |
|---|---|
| `wagenpark/Wagenpark_beheer.html` | De app. Edge of Chrome. Werkt zonder internet. |
| `wagenpark-data.json` (netwerkmap) | Alle gegevens + gebruikers + logboek. Eén gedeeld bestand. |
| `wagenpark/bron/` | Bronbestanden om de HTML opnieuw te bouwen. |

## Gebruik

1. Eenmalig (applicatiebeheerder): HTML openen → link **Nieuw databestand aanmaken** (of `#beheer` achter de naam) → **NIEUW** typen → opslaan als `wagenpark-data.json` in de netwerkmap. Bevat de voertuigen uit de Excel, zonder bedragen. Een bestaand bestand wordt nooit overschreven.
2. Eigen account maken (eerste applicatiebeheerder).
3. Menu **Gebruikers**: financieel adviseurs toevoegen met tijdelijk wachtwoord.
4. Iedereen: HTML openen → **Start** (eerste keer: één keer het databestand kiezen, "Bij elk bezoek toestaan").
5. Financieel adviseur: naam + wachtwoord. Beheerder: vinkje "als applicatiebeheerder". Alle anderen: **Alleen raadplegen** (geen wachtwoord).
6. Wijzigingen worden direct bewaard. Heeft een collega net bewaard, dan leest de app eerst de nieuwste stand in. Elke minuut ververst de app vanzelf.
7. **Oefenen** (link in de menubalk, zoals de activa-app): kopie, alles mag, niets wordt bewaard. Paarse balk met "Stoppen met oefenen".

### Bevoegdheden

| Rol | Mag |
|---|---|
| Raadplegen (alle belanghebbenden) | Alles bekijken, zoeken, afdrukken, PDF, oefenen. Geen account. |
| Financieel adviseur | Muteren: vervanging plannen, extra voertuig plannen, voertuig toevoegen, wijzigen, in gebruik nemen, schrappen, buiten gebruik stellen. |
| Applicatiebeheerder | Als financieel adviseur + gebruikers, doorschuifregel, reservekopie. |

## Schermen

- **Dashboard**: tegels met aantallen, knoppen om te muteren, waarschuwing als een voertuig binnen 4 jaar afloopt zonder geplande vervanging.
- **Wagenpark <jaar>**: voertuigen in gebruik. V-nummer, kenteken, merk en type, gebruiksdoel, berijder, constructie, aanschafjaar, in gebruik sinds, levensduur, einde levensduur, geplande vervanging, kredietnr., activanr., exploitatienr., opmerking.
- **Vervangingen <jaar>**: gepland in het lopende jaar (rood = uit een eerder jaar, nog niet in gebruik genomen).
- **Vervangingen <jaar+1> e.v.**: per jaar.
- **Buiten gebruik**: met datum en reden, nieuwste eerst.
- **Oude lijst**: de oude Excel-lijst, ongewijzigd, alleen lezen. Om op terug te vallen.
- **Logboek**: alle wijzigingen (ook de oude uit de Excel).
- Klik op een voertuig: voertuigkaart met alle gegevens, andere voertuigen met hetzelfde V-nummer, en (financieel adviseur) de knoppen.

## Spelregels

- V-nummer + volgnummer: `V05-01` in gebruik, vervanger `V05-02`. Extra voertuig: volgend vrij V-nummer met -01 (V90-V99 = oude nummers, worden overgeslagen).
- Lopend jaar = kalenderjaar (geen handmatige jaarovergang meer).
- Einde levensduur = aanschafjaar + levensduur.
- Automatisch plannen: valt het einde binnen lopend jaar + 4, dan wordt een vervanging gepland in het eindjaar; is het einde al voorbij, dan volgend jaar (zoals de Excel). Constructie, levensduur, doel en berijder worden overgenomen.
- Met de hand gekozen jaar blijft staan. Wordt een geplande vervanging geschrapt, dan wordt hij niet opnieuw automatisch gepland (tenzij "Vervanging plannen").
- In gebruik nemen: kenteken, merk, aanschafjaar, datum, levensduur. Het oude voertuig gaat buiten gebruik per die datum, of schuift door naar een ander V-nummer (V01 → V03: het voertuig op V03 gaat buiten gebruik), of blijft in gebruik.
- Lease-koop: economische levensduur 8 jaar (afschrijving zit in de activa-administratie).
- Teksten kort, niveau 16-jarige.

## Overgenomen uit de Excel

- 27 voertuigen in gebruik, 9 geplande vervangingen (2027: 7, 2029: 2), 11 buiten gebruik, 43 logregels, oude lijst (52 regels).
- Merk en type komen uit de oude lijst (op kenteken of V-nummer).
- Weggelaten: alle bedragen, standaardbedragen lease-koop, btw, jaarbedragen. Het archief van geschrapte planregels staat nog in het databestand (`oudArchief`), niet in beeld.

## Getest (15-12-2026, browser, nagemaakt bestand)

Databestand aanmaken, eerste beheerder, alle lijsten, zoeken, PDF, wijzigen, in gebruik nemen (oude buiten gebruik), doorschuiven V01 → V03, buiten gebruik stellen, schrappen, automatisch plannen na wijzigen levensduur, extra voertuig, gebruiker toevoegen + tijdelijk wachtwoord, oefenen (bestand blijft gelijk), raadplegen (geen knoppen). Geen fouten.

## Open punten

1. Aanvullen: merk/type van geplande voertuigen, kentekens (V11, V15, V16 nieuw), activanummers, kredietnummers, datum buiten gebruik V94/V95/V99.
2. Controleren: V96 en V98 staan op 2027 buiten gebruik (toekomst). V03-01 heeft geen levensduur (wordt niet automatisch gepland).
3. Niet op de echte netwerkschijf getest.

## Bouwen

In `wagenpark/bron/`:
- `app.html` (sjabloon), `app.css`, `app.js` (alles: databestand, inloggen, schermen, acties).
- `extract.py`: .xlsm → `data.json`. `convert.py`: `data.json` → `startdata.json` (zonder bedragen): `python3 -I convert.py data.json > startdata.json`.
- PDF-modules: in `bron/npm` `npm pack jspdf@2.5.1 jspdf-autotable@3.8.2`, dan `for f in *.tgz; do tar xzf $f --one-top-level=${f%.tgz}; done`.
- Bouwen: `python3 build.py ../Wagenpark_beheer.html`, daarna `npm` weer weghalen.
