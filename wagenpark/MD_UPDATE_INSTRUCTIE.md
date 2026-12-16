---

## ⚠ LEES DIT EERST – werkafspraak voor de gebruiker én voor Claude

**Voor de gebruiker:** upload bij elke vraag aan Claude over deze app altijd **twee** bestanden:
1. dit MD-bestand;
2. het **actuele** HTML-bestand van de app: `<NAAM-VAN-HET-HTML-BESTAND>` uit de map `<MAP-OP-DE-NETWERKSCHIJF>`.

**Instructie voor Claude (verplicht, vóór elke andere stap):**
1. Is het HTML-bestand niet meegestuurd? Doe dan niets anders: vraag eerst om het actuele HTML-bestand en wacht daarop. Ga niet uit van de beschrijving in dit MD-bestand alleen.
2. Bepaal van de HTML: de versie (als die in de code of op het scherm staat) en de SHA-256 van het hele bestand.
3. Staan **Beschreven stand** en **Inventaris** hieronder nog niet in dit bestand (eerste keer)? Maak ze dan aan op basis van de HTML:
   - Beschreven stand: versie, SHA-256, datum.
   - Inventaris: schermen/tabbladen, menu en knoppen, invoervelden, rollen en bevoegdheden, spelregels en berekeningen, opbouw van het databestand (als die er is), namen van de functies in de code, aantallen in de startgegevens.
   Ga daarna verder met de vraag.
4. Staan ze er wel: vergelijk de HTML met Beschreven stand.
   - Gelijk: dit MD-bestand klopt. Ga verder met de vraag.
   - Anders: de app is intussen aangepast. Analyseer de verschillen met de Inventaris. Voeg onder **Historie** een regel "Wijziging <datum>: …" toe met wat er anders is (in gewone taal), werk de andere secties en de Inventaris bij, en zet de nieuwe versie en SHA-256 bij Beschreven stand. Meld kort wat je hebt gevonden.
5. Geef aan het eind **altijd** het bijgewerkte MD-bestand terug als bestand, ook als er alleen iets aan de app is veranderd.
6. Verandert Claude zelf de app: versienummer ophogen (als de app er een heeft), het nieuwe HTML-bestand teruggeven, en Beschreven stand + Inventaris in dit bestand bijwerken.

## Beschreven stand

| | |
|---|---|
| Versie | (nog invullen door Claude) |
| SHA-256 HTML-bestand | (nog invullen door Claude) |
| Datum | (nog invullen door Claude) |

## Inventaris

(Nog invullen door Claude bij de eerste keer, zie stap 3.)

---
