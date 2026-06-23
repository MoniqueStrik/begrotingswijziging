# Prompt: Automatisch vullen tabblad Coda in Format_2026_begrotingswijziging_raad.xlsx

## Taak

Voeg een tabblad **Coda** toe aan het bestand `Format_2026_begrotingswijziging_raad.xlsx` (of overschrijf het bestaande Coda-tabblad). Het tabblad Coda wordt **automatisch gekoppeld** aan het tabblad **'Invullen groen'** via **directe celverwijzingen** (Excel-formules). Geen macro's, geen VBA. De koppeling werkt daardoor live: zodra iets wordt ingevuld in 'Invullen groen', past Coda zich automatisch aan.

De overige tabbladen (Raad, Invullen groen, Tabellen) worden **niet gewijzigd**.

---

## Structuur van 'Invullen groen' — vaste rijen en kolommen

De sectiekoppen en datarijen in 'Invullen groen' staan op **vaste rijnummers** in dit format. Gebruik deze rijnummers in de celverwijzingen:

| Sectie | Kop op rij | Datarijen | Saldo-rij |
|---|---|---|---|
| A. Uitgaven en inkomsten | 16 | 17 t/m 74 | 75 |
| B. Dekking uitgaven en inkomsten | 77 | 78 t/m 109 | 110 |
| C. Investeringen | 120 | 121 t/m 167 | 168 |
| D. Reserves | 170 | 171 t/m 216 | 217 |
| E. Voorzieningen | 219 | 220 t/m 272 | 273 |
| Sluitrekening balans | — | 276 | — |

**Vaste kolommen in 'Invullen groen':**

| Kolom | Letter | Inhoud |
|---|---|---|
| E | 5 | Nr grootboek (gebruiker vult in) |
| G | 7 | Omschrijving grootboek (formule) |
| H | 8 | Nr kostencategorie (formule) |
| J | 10 | Nr verbijzondering (gebruiker vult in) |
| K | 11 | Omschrijving verbijzondering (formule) |
| L | 12 | Bedrag begrotingsjaar 2026 (gebruiker vult in) |
| M | 13 | Bedrag mjr 2027 (gebruiker vult in) |
| N | 14 | Bedrag mjr 2028 (gebruiker vult in) |
| O | 15 | Bedrag mjr 2029 (gebruiker vult in) |
| L4 | — | Begrotingswijzigingsnummer, bijv. `W12/2026` (gebruiker vult in) |

---

## Stap 1 — Koptekst rijen 1–4 overnemen uit Inleesformat_Coda.xlsx

Kopieer rijen 1 t/m 4 inclusief stijl, opmaak, kolombreedtes en uitlijning uit `Inleesformat_Coda.xlsx` (tabblad `Format 2026 begr.wijzigingen`) naar het Coda-tabblad.

Lay-out koptekst:

| Rij | A | B | C | D | E | F | G | H | I |
|-----|---|---|---|---|---|---|---|---|---|
| 1 | Begrotingswijziging | | [C1: zie hieronder] | | | | | | |
| 2 | | | | | | Baten en lasten: | Baten en lasten: | Baten en lasten: | Baten en lasten: |
| 3 | | | | | | 2026 | 2027 | 2028 | 2029 |
| 4 | Grootboek | Econ.Categorie | Verbijzondering | Verdere verbijz. | Omschrijving | Bedrag: | Bedrag: | Bedrag: | Bedrag: |

**Cel C1 in Coda** krijgt de formule:
```
='Invullen groen'!L4
```
Hierdoor is het begrotingswijzigingsnummer automatisch gekoppeld.

Geen gemeente Best-logo in het Coda-tabblad.

---

## Stap 2 — Kolomtoewijzing via celverwijzingen

Elke datarij in Coda verwijst direct naar de corresponderende cel in 'Invullen groen'. Gebruik `IFERROR(...,"")` om lege of foutieve cellen leeg te tonen.

| Kolom Coda | Formule (voorbeeld voor rij n in 'Invullen groen') | Toelichting |
|---|---|---|
| A – Grootboek | `=IFERROR(IF('Invullen groen'!E{n}>0,'Invullen groen'!E{n},""),"")` | Sectie 6.1; leeg als geen grootboeknummer. Bij sectie 6.2: vaste tekst `+` (gecentreerd) |
| B – Econ.Categorie | `=IFERROR(IF('Invullen groen'!H{n}>0,'Invullen groen'!H{n},""),"")` | Leeg als 0 |
| C – Verbijzondering | `=IFERROR(IF('Invullen groen'!J{n}>0,'Invullen groen'!J{n},""),"")` | Leeg als niet gevuld |
| D – Verdere verbijz. | *(leeg)* | Voorlopig geen verwijzing |
| E – Omschrijving | Zie §Omschrijvingsformule | Max. 36 tekens, begint met prefix |
| F – Bedrag 2026 | `=IFERROR(IF('Invullen groen'!L{n}=0,"",INT('Invullen groen'!L{n})),"")` | Geheel getal, leeg als 0 |
| G – Bedrag 2027 | `=IFERROR(IF('Invullen groen'!M{n}=0,"",INT('Invullen groen'!M{n})),"")` | Idem |
| H – Bedrag 2028 | `=IFERROR(IF('Invullen groen'!N{n}=0,"",INT('Invullen groen'!N{n})),"")` | Idem |
| I – Bedrag 2029 | `=IFERROR(IF('Invullen groen'!O{n}=0,"",INT('Invullen groen'!O{n})),"")` | Idem |

**Celopmaak bedragen:** stel in op getalnotatie `0` (gehele integers, geen decimalen, geen scheidingstekens).

---

## Stap 3 — Omschrijvingsformule (Coda kolom E)

De omschrijving wordt volledig via een Excel-formule opgebouwd. De formule combineert:
1. Een **prefix** op basis van cel `L4` van 'Invullen groen' (schuine streep → koppelteken, jaartal afgekort naar 2 cijfers, bijv. `W12/2026` → `W12-26`)
2. De **tekstbron** op basis van de inhoud van kolom E en J
3. **Afkapping** op maximaal 36 tekens op woordgrens

### Prefix (herbruikbare hulpformule of benoemde cel)

Zet de prefix als hulpformule in een verborgen cel of gebruik een benoemde bereik. De prefix wordt als volgt afgeleid uit `'Invullen groen'!L4`:

```
=SUBSTITUTE(LEFT(SUBSTITUTE('Invullen groen'!L4,"/","-"),LEN(SUBSTITUTE('Invullen groen'!L4,"/","-"))-2),RIGHT(SUBSTITUTE('Invullen groen'!L4,"/","-"),4),RIGHT(SUBSTITUTE('Invullen groen'!L4,"/","-"),2))
```

Vereenvoudigd: vervang `/` door `-` en vervang de laatste 4 cijfers (jaartal) door de laatste 2 cijfers.

### Tekstbron per rij (kolom E)

De tekstbron wordt gekozen met:

```
=IF(LEFT(TEXT('Invullen groen'!E{n},"0"),1)="6",
    'Invullen groen'!K{n},
    IF('Invullen groen'!J{n}>0,
        'Invullen groen'!G{n},
        'Invullen groen'!K{n}))
```

### Volledige omschrijvingsformule (kolom E, rij n)

```
=IFERROR(
  LEFT(
    prefix & " " & LOWER(tekstbron),
    36
  ),
  ""
)
```

Waarbij `prefix` en `tekstbron` de bovenstaande samengestelde formules zijn, ingevuld als geneste formule of via hulpkolommen.

**Let op:** afkappen op woordgrens is in pure Excel niet volledig automatiseerbaar zonder hulpkolom. Gebruik de volgende aanpak:
- Bereken de volledige tekst (max. 36 tekens met `LEFT(...,36)`).
- Controleer of teken 36 geen spatie is én teken 37 bestaat: zo ja, zoek het laatste spatieteken vóór positie 36 met `FIND` of `SEARCH` gecombineerd met `SUBSTITUTE` en `LEN`, en knip daar af.
- Implementeer dit als geneste `IF`-formule of met een hulpkolom die de positie van de laatste spatie berekent.

**Reinigingsstappen** (verwerk in de formule of hulpkolom vóór `LEFT`):
1. Verwijder 4-cijferige jaarcijfers: gebruik `SUBSTITUTE` voor bekende jaren (`2024`, `2025`, `2026`, `2027`, `2028`, `2029`).
2. Verwijder `Taakveld <nummer>`: gebruik `SUBSTITUTE` of `TRIM(SUBSTITUTE(...))`.
3. Pas afkortingen toe halverwege de zin (niet als eerste woord):
   - `installaties` → `inst`
   - `ruwbouw` → `ruwb`
   - `afbouw` → `afb`
   - `bijstelling` → `bijst`
   - `investeringen` → `invest`

---

## Stap 4 — Secties in het Coda-tabblad

### 4.1 Wanneer een rij zichtbaar is (rijen activeren/verbergen)

Een Coda-datarij is alleen zichtbaar als de bijbehorende 'Invullen groen'-rij daadwerkelijk een grootboeknummer bevat. Gebruik in kolom A de `IF`-formule als filter:

```
=IF('Invullen groen'!E{n}>0, 'Invullen groen'!E{n}, "")
```

Rijen met een lege kolom A (geen grootboeknummer) worden als leeg beschouwd en kunnen worden verborgen via opmaak of conditionele opmaak (geen macro nodig).

### 4.2 Sectie 6.1 — Lasten/baten exploitatie (secties A en B samen)

- Coda-rijen verwijzen naar **'Invullen groen' rijen 17 t/m 74** (sectie A) en **78 t/m 109** (sectie B).
- Totaal: maximaal 68 + 32 = 100 datarijen in het Coda-tabblad voor sectie 6.1.
- Kolom A = grootboeknummer uit kolom E.
- Kolom C = verbijzondering uit kolom J.
- Kolommen F–I = bedragen uit kolommen L–O.

### 4.3 Sectie 6.2 — Balansrijen (secties C, D en E)

- Coda-rijen verwijzen naar **'Invullen groen' rijen 121 t/m 167** (C), **171 t/m 216** (D) en **220 t/m 272** (E).
- Verwerk alleen rijen waar kolom J gevuld is én J ≠ 2999999:
  ```
  =IF(AND('Invullen groen'!J{n}>0, 'Invullen groen'!J{n}<>2999999), "+", "")
  ```
- Kolom A = gecentreerd `+` (geen grootboeknummer).
- Kolom C = verbijzondering uit kolom J.
- Kolom E = omschrijving uit kolom G, opgebouwd conform §3.
- Kolommen F–I = bedragen uit kolommen L–O.

### 4.4 Sectie 6.3 — Sluitrekening balans

Vaste waarden (hardcoded, geen verwijzing nodig):

| Kolom | Waarde |
|---|---|
| A | `2999999` |
| B | `86100` |
| E | prefix & `" sluitrekening balans"` (of vergelijkbaar) |

Bedragen per jaar (F–I): **automatisch berekend** als de negatieve som van alle balansrijen uit sectie 6.2:

```
=IFERROR(-SUM(Coda!F{eerste_balansrij}:F{laatste_balansrij}), 0)
```

Waarbij de range alle rijen van sectie 6.2 in het Coda-tabblad omvat. **Niet overnemen uit 'Invullen groen'.**

---

## Stap 5 — Technische verwerking (openpyxl)

1. Laad `Format_2026_begrotingswijziging_raad.xlsx` met `openpyxl.load_workbook(..., data_only=False)`.
2. Laad `Inleesformat_Coda.xlsx` voor de koptekstopmaak.
3. Kopieer rijen 1–4 van het Inleesformat naar het Coda-tabblad (cel voor cel, inclusief font, fill, border, alignment, number_format, kolombreedtes).
4. Wis alle datarijen in Coda vanaf rij 5.
5. Vul rij 5 en verder met de formules zoals beschreven in §2, §3 en §4. Gebruik `{n}` als plaatshouder voor het rijnummer in 'Invullen groen'.
6. Stel celopmaak bedragen (kolommen F–I) in op `0`.
7. Verwijder het gemeente Best-logo: verwijder de drawing-relatie van het Coda-tabblad uit de xlsx ZIP-structuur.
8. Wijzig **niets** aan tabbladen Raad, Invullen groen en Tabellen.
9. Voer `scripts/recalc.py` uit om formules te herberekenen.
10. Controleer op fouten (#REF!, #DIV/0!, #VALUE!, #NAME?) en herstel indien nodig.
11. Sla op.

---

## Stap 6 — Verificatiechecklist (uitvoeren vóór opslaan)

Controleer elk punt. Bij één of meer fouten (✗): **niet opslaan**, eerst herstellen.

| # | Controle | Resultaat |
|---|---|---|
| 1 | Coda-kolommen F–I bevatten `IF`-formules die verwijzen naar kolommen L–O van 'Invullen groen' | ☐ |
| 2 | Cel C1 bevat de formule `='Invullen groen'!L4` | ☐ |
| 3 | Bedragen: celopmaak `0`, gehele integers, minteken direct vóór getal (bijv. `-218000`) | ☐ |
| 4 | PREFIX OMSCHRIJVING: begint met begrotingswijzigingsnummer koppelteken-notatie afgekort jaartal (bijv. `W12-26`) + spatie | ☐ |
| 5 | OMSCHRIJVING LENGTE: maximaal 36 tekens, afgekapt op woordgrens | ☐ |
| 6 | OMSCHRIJVING INHOUD: kleine letters behalve prefix; geen komma's; haakjes met codes verwijderd | ☐ |
| 7 | KOLOM A EXPLOITATIE (sectie 6.1): formule verwijst naar kolom E van 'Invullen groen' | ☐ |
| 8 | KOLOM A BALANS (sectie 6.2): vaste tekst `+`, gecentreerd | ☐ |
| 9 | SLUITREKENING: grootboek `2999999`, econ.cat `86100`, bedragen = negatieve som balansrijen via formule | ☐ |
| 10 | KOPTEKST RIJEN 1–4: ongewijzigd overgenomen uit Inleesformat Coda | ☐ |
| 11 | GEEN MACRO'S of VBA in het bestand | ☐ |
| 12 | OVERIGE TABBLADEN: Raad, Invullen groen en Tabellen zijn ongewijzigd | ☐ |

---

## Benodigde bestanden

| Bestand | Rol |
|---|---|
| `Format_2026_begrotingswijziging_raad.xlsx` | Doelbestand: bevat tabbladen Raad, Coda, Invullen groen, Tabellen |
| `Inleesformat_Coda.xlsx` | Bron voor koptekst rijen 1–4 van het Coda-tabblad |
