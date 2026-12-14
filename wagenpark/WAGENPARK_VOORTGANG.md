# Wagenparkbeheer – voortgang en afspraken

Laatste update: 14-12-2026. Branch: `claude/nifty-babbage-6fd1gh`, map `wagenpark/`.
Plek bij de gebruiker: map `jaarrekening/mva/stambestand voertuigen` (HTML en .json).

## Historie

1. **Excel zonder macro's + .bas** (branch `claude/festive-cannon-37n264`): `Wagenpark_beheer.xlsx` met module `Wagenpark_macro.bas`. Macro's niet getest in Excel.
2. **Excel met macro's** (`Wagenpark_beheer_.xlsm`): verder uitgebouwd met invulschermen (blad Invoer), wijzigingenlogboek, lijst komende jaren die automatisch het wagenpark volgt, controlekleuren, afdrukken en mailen.
3. **HTML (huidig, 11-12-2026)**: de .xlsm is omgezet naar één HTML-bestand. Werking gelijk aan de macro's, plus twee uitbreidingen (zie hieronder). De Excel en de .bas worden niet meer bijgewerkt.

## Bestanden

| Bestand | Wat |
|---|---|
| `wagenpark/Wagenpark_beheer.html` | De applicatie. Werkt in de browser (Edge of Chrome aanbevolen), zonder internet. |
| `wagenpark.json` (bij gebruiker) | De gegevens. Wordt gemaakt met "Opslaan als…" en daarna geopend met "Openen…". |
| `wagenpark/bron/` | Bronbestanden om de HTML opnieuw te bouwen (zie "Bouwen"). |
| `wagenpark/WAGENPARK_VOORTGANG.md` | Dit bestand. |

Afspraak: bij wijzigingen alleen de bronbestanden aanpassen en de HTML opnieuw bouwen.

## Gebruik

1. HTML openen. Zonder .json zie je de startgegevens (overgenomen uit de .xlsm).
2. Eerste keer: **Opslaan als…** → `wagenpark.json` maken.
3. Daarna steeds: **Openen…** → .json kiezen, werken, **Opslaan**.
4. Rechtsboven **Gebruiker** invullen (komt in het logboek).
5. Bij niet opgeslagen wijzigingen staat bovenin een gele melding en waarschuwt de browser bij sluiten.

Edge/Chrome: Opslaan schrijft direct terug in hetzelfde .json-bestand. Andere browsers: Opslaan downloadt een nieuw bestand.

## Opbouw (tabbladen)

### Dashboard
- Lopend jaar (nu 2026) + knop **Jaarovergang** (wachtwoord `Best`). Bij openen in een nieuw kalenderjaar gaat de jaarovergang vanzelf (eventueel meerdere jaren).
- Blok **Lopend boekjaar**: Nieuw voertuig, Vervanging voertuig, Wijzigen voertuig.
- Blok **Komende jaren**: Voertuig vervangen jj-jj, Voertuig wijzigen jj-jj, Voertuig jj-jj verwijderen.
- Doorschuifregel: V01 wordt (bij vervanging) V03.
- Standaardbedragen lease-koop (lichtgroen, aanpasbaar): aanbetaling 10.000, belettering 5.000, opbouw 7.000, slotbetaling 35.000, slotbetaling na 2 jaar, levensduur 8, afschrijftermijn = 8 − 2 = 6 (+2), jaarlease 12.000, btw 21% (Sport incl. btw).

### In gebruik & te vervangen <jj>
- Deel 1: voertuigen in gebruik (werkelijke bedragen; slotbetaling = raming). Deel 2 (oranje kop): nog aan te schaffen in het lopende jaar (ramingen).
- Kolommen: V-nummer, Kredietnr., Kenteken, Gebruiksdoel, Soort aanschaf, Berijder, Aanschafjaar, Levensduur, Aanschafkosten, Te activeren in jaar, Activakaart, Aanbetaling, Bijkomende kosten, Slotbetaling, Exploitatienr., Leasesom 1 jaar, Status.
- Lease-koop: aanschafkosten = aanbetaling + bijkomende kosten + slotbetaling.
- Kleuren: licht oranje = bedragen lopend jaar nog te controleren (verdwijnt bij "Gecontroleerd = Ja" of jaarovergang); activakaart geel = ontbreekt/te controleren, groen = afgeschreven of V03; lichtgroen (deel 2) = werkelijke prijs ingevuld.

### Voertuigen komende jaren <jj-jj>
- Eén regel per V-nummer = het eerstvolgende voertuig, venster lopend jaar +1 t/m +4. Volgorde: aanschafjaar, V-nummer.
- Volgt automatisch de voertuigen in gebruik (vervangingsjaar = aanschafjaar + levensduur; achterstallig = volgend jaar). Handmatig gewijzigde regels volgen niet meer automatisch.
- Personenvoertuig (afschrijving 8 jaar) wordt altijd lease-koop.
- Regels buiten het venster gaan naar het (niet zichtbare) archief.

### Buiten gebruik, Wijzigingen, Oude lijst voertuigen
- Buiten gebruik: geel = jaar of datum onbekend.
- Wijzigingen: logboek was → wordt per actie (datum, gebruiker, actie, tabblad, V-nummer, veld).
- Oude lijst voertuigen: alleen ter info.

Elk tabblad heeft knoppen **Dashboard**, **Afdrukken** (browser, A4 liggend) en **PDF** (download).

## Spelregels (van de gebruiker)

- V-nummer + volgnummer: `V05-01` is in gebruik, vervanger is `V05-02`. Nieuw voertuig krijgt automatisch het volgende vrije V-nummer met -01.
- Personen- en bedrijfsauto's = lease-koop. Overige voertuigen/machines = koop, afschrijving volgens eigen levensduur.
- Lease-koop: aanbetaling, belettering, opbouw in aanschafjaar; slotbetaling 2 jaar later = jaar activering; afschrijving 6 jaar. Einde levensduur = aanschafjaar + 8.
- Jaarlease alleen ter info (exploitatie), niet in investeringen.
- Afschrijving per jaar niet tonen (zit in activamodule). Wel activanummer per toekomstige investering.
- V01/V03 doorschuif: bij vervanging V01 wordt oude V01 de nieuwe V03; oude V03 gaat buiten gebruik.
- Lopende lease-contracten lopen volledig via "In gebruik".
- Negatieve bedragen met minteken, punten tussen duizendtallen. Teksten kort, niveau 16-jarige.

## Uitbreidingen in de HTML (t.o.v. de .xlsm)

1. **Nieuw voertuig, lease-koop**: standaardbedragen worden direct ingevuld (aanbetaling, bijkomende kosten = belettering + opbouw, slotbetaling). Aan te passen; leeg = standaard. Sport: btw erbij.
2. **Vervanging voertuig**: knop **Werkelijke prijzen verwerken (raming vervangen)**. Vervangt alleen de geraamde bedragen in deel 2 door werkelijke prijzen; voertuig blijft "nog aan te schaffen" (kenteken niet nodig). Lege bedragvelden = raming blijft. Naast de velden staat de huidige raming. Bij later Bevestigen worden de werkelijke prijzen voorgevuld.
3. **Mailen** is vervangen door **PDF**-export (zelf aan mail toevoegen).
4. Opslag in .json in plaats van in de werkmap.
5. Keuzelijsten Gebruiksdoel, Berijder en Exploitatienr.: kiezen uit de lijst, of onderaan "(anders: zelf invullen…)" voor een nieuwe waarde.
6. **Activanummer (optioneel)** bij intake: Nieuw voertuig, Vervanging voertuig en Voertuig vervangen jj-jj. Wijzigen kon al (Wijzigen voertuig: Activakaart; Voertuig wijzigen jj-jj: Activanummer). Ingevuld bij komende jaren = geen gele markering.
7. **Oefenen** (zoals bij begrotingswijzigingen en kredieten): paarse knop op het Dashboard. Je werkt in een kopie; alles mag (ook jaarovergang, afdrukken, PDF). Opslaan en Openen zijn geblokkeerd. "Stoppen met oefenen" = alles van het oefenen is weer weg.

## Getest (11-12-2026, browser)

Startgegevens gelijk aan de .xlsm (totaal in gebruik 1.953.731; jaarbedragen komende jaren gelijk). Getest: alle zes schermen, werkelijke prijzen, jaarovergang 2026 → 2027, logboek, PDF. Geen fouten.

14-12-2026 getest: keuzelijsten, activanummer bij intake, oefenen starten/stoppen (gegevens na stoppen precies gelijk aan ervoor).

## Bekende punten

- Bij het openen van de startgegevens staat "niet opgeslagen" aan: de logboekstand uit de .xlsm is niet overgenomen; na de eerste keer opslaan is dat weg.
- Koopvoertuig met afschrijftermijn 8 wordt automatisch lease-koop (regel personenvoertuig, net als in de .xlsm).
- Archief is niet als tabblad zichtbaar (wel bewaard in de .json).

## Open punten / volgende stappen

1. Gebruiker vult aan: activanummers, activakaarten, kredietnummers, kentekens, datum buiten gebruik V94/V95/V99.
2. Controleren: V96 en V98 staan op 2027 buiten gebruik (toekomst).
3. Mogelijke uitbreidingen: historie per V-nummer, archief zichtbaar maken.

## Bouwen

In `wagenpark/bron/`:
- `model.js` (rekenmodel, jaarovergang, komende jaren, logboek), `acties.js` (invulschermen en knoppen), `ui.js` (weergave, opslaan, afdrukken, PDF), `app.css`, `app.html` (sjabloon).
- `data.json` = startgegevens; `extract.py` haalt die uit de .xlsm (`python3 -I extract.py Wagenpark_beheer_.xlsm > data.json`).
- PDF-modules ophalen: in `bron/npm` `npm pack jspdf@2.5.1 jspdf-autotable@3.8.2`, dan `for f in *.tgz; do tar xzf $f --one-top-level=${f%.tgz}; done`.
- Bouwen: `python3 build.py ../Wagenpark_beheer.html`.
