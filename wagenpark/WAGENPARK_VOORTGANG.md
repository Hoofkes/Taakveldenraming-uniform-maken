# Wagenparkbeheer – voortgang en afspraken

Laatste update: 16-12-2026. Branch: `claude/nifty-babbage-6fd1gh`, map `wagenpark/`.
Plek bij de gebruiker: map `jaarrekening/mva/stambestand voertuigen` (HTML en databestand `wagenpark-data.json`).

---

## ⚠ LEES DIT EERST – werkafspraak voor de gebruiker én voor Claude

**Voor de gebruiker:** upload bij elke vraag aan Claude over deze app altijd **twee** bestanden:
1. dit MD-bestand (`WAGENPARK_VOORTGANG.md`);
2. het **actuele** `Wagenpark_beheer.html` uit de map `jaarrekening/mva/stambestand voertuigen`.

**Instructie voor Claude (verplicht, vóór elke andere stap):**
1. Is `Wagenpark_beheer.html` niet meegestuurd? Doe dan niets anders: vraag eerst om het actuele HTML-bestand en wacht daarop. Ga niet uit van de beschrijving in dit MD-bestand alleen.
2. Bepaal van de HTML: de versie (`APP_VERSIE` in de code, ook onderaan het startscherm) en de SHA-256 van het hele bestand.
3. Vergelijk met **Beschreven stand** hieronder.
   - Gelijk: dit MD-bestand klopt. Ga verder met de vraag.
   - Anders: de app is intussen aangepast. Analyseer de verschillen met de **Inventaris** (schermen, knoppen, velden, rollen, spelregels, functies in de code, startgegevens). Voeg onder **Historie** een regel "Wijziging <datum>: …" toe met wat er anders is, werk de andere secties en de Inventaris bij, en zet de nieuwe versie en SHA-256 bij Beschreven stand. Meld kort wat je hebt gevonden.
4. Geef aan het eind **altijd** het bijgewerkte MD-bestand terug als bestand, ook als er alleen iets aan de app is veranderd.
5. Verandert Claude zelf de app: `APP_VERSIE` ophogen, HTML opnieuw bouwen, en Beschreven stand + Inventaris in dit bestand bijwerken.

## Beschreven stand

| | |
|---|---|
| Versie (`APP_VERSIE`) | 2.0 (16-12-2026) |
| SHA-256 `Wagenpark_beheer.html` | `1cc2d3ce4693399fe997a8b8aaa89270dacc1ce3611e0596fa9647deda590706` |
| Bronbestanden | branch `claude/nifty-babbage-6fd1gh`, map `wagenpark/bron/` (commit van 16-12-2026) |

---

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

## Inventaris (stand versie 2.0, om verschillen te vinden)

- Databestand: `wagenpark-data.json`, veld `app: 'wagenpark'`, `versie: 2`. Onderdelen: `voertuigen`, `oudeLijst`, `log`, `gebruikers`, `instellingen` (doorschuifVan/doorschuifNaar), `oudArchief`.
- Voertuigvelden: nr, kent, merk, doel, ber, constr, jaar, inGebruik, lev, vervangJaar, kred, activa, expl, opm, buitenDatum, reden, status (`in gebruik` / `gepland` / `buiten gebruik`), vervangt, auto, geenVervanging, vervangenIn.
- Constructies: Koop, Lease, Lease-koop. Automatisch plannen: horizon lopend jaar + 4.
- Rollen: raadplegen (geen account), financieel adviseur, applicatiebeheerder (vinkje bij inloggen).
- Menu: Dashboard, Wagenpark <jaar>, Vervangingen <jaar>, Vervangingen <jaar+1> e.v., Buiten gebruik, Oude lijst, Logboek, Gebruikers (beheer). Rechts: oefenen, wachtwoord, uitloggen.
- Dashboard-knoppen: Vervanging plannen, Extra voertuig plannen (uitbreiding), Voertuig toevoegen dat al in gebruik is, Gebruikers en instellingen, Reservekopie downloaden.
- Lijstknoppen: Dashboard, Afdrukken, PDF, Zoeken. Voertuigkaart: In gebruik nemen, Wijzigen, Schrappen, Vervanging plannen, Buiten gebruik stellen, Sluiten.
- Startscherm: Start; link Nieuw databestand aanmaken; `#beheer`: Ander databestand kiezen, Nieuw databestand aanmaken.
- Functies in de code: dialoog, sluitDialoog, melding, jaNee, normaliseer, leesBestand, rechten, openBestand, nieuwBestand, naLaden, naInloggen, uitloggen, ververs, bewaarNu, zetStatus, reservekopie, oefenenStarten, oefenenStoppen, hashWachtwoord, zetWachtwoord, nieuwBasis, logRegel, planningBijwerken, wijziging, toon, tekenNav, schermStart, nieuwDialoog, schermEersteBeheerder, schermLogin, wachtwoordWijzigen, schermDashboard, lijstKop, koppelLijst, filter, schermNu, geplandTabel, schermLopend, schermToekomst, schermBuiten, schermOud, schermLogboek, maakPdf, voertuigKaart, keuzes, veldHtml, leesVeld, formulier, verschillen, nrVrij, formulierInGebruik, formulierGepland, formulierBuiten, kiesVoorVervanging, inGebruikNemen, zetBuiten, buitenGebruikStellen, schrappen, schermGebruikers.
- Startgegevens: 27 in gebruik, 9 gepland, 11 buiten gebruik, 43 logregels, oude lijst 52 regels.

## Bouwen

In `wagenpark/bron/`:
- `app.html` (sjabloon), `app.css`, `app.js` (alles: databestand, inloggen, schermen, acties).
- `extract.py`: .xlsm → `data.json`. `convert.py`: `data.json` → `startdata.json` (zonder bedragen): `python3 -I convert.py data.json > startdata.json`.
- PDF-modules: in `bron/npm` `npm pack jspdf@2.5.1 jspdf-autotable@3.8.2`, dan `for f in *.tgz; do tar xzf $f --one-top-level=${f%.tgz}; done`.
- Bouwen: `python3 build.py ../Wagenpark_beheer.html`, daarna `npm` weer weghalen.
