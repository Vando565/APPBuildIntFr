# Parcs Building International — applicatie

Statische webapp op GitHub Pages. **Er staan geen bedrijfsgegevens in de code**: de app leest
de SharePoint-lijsten *Parcs* en *Cellules* met de rechten van de persoon die inlogt.
De lijst *Donnees_internes* wordt door deze versie **niet** opgevraagd.

Adres: https://vando565.github.io/APPBuildIntFr/

## Bestanden

| Bestand | Wat het doet |
|---|---|
| `index.html` | de pagina en de opmaak |
| `app.js` | de schermen: overzicht, parkpagina, gebouwpagina, celpagina, zoeken, fiche prospect |
| `sharepoint.js` | inloggen bij Microsoft en de lijsten lezen (alleen lezen) |
| `config.js` | **het enige bestand dat je moet aanpassen** |
| `data-demo.json` | oefengegevens om de app te tonen zonder login (geen huurprijzen) |
| `img/` | 78 bestanden: foto's per park, grondplannen en niveauplannen |

Met `?src=demo` achter het adres lees je altijd `data-demo.json`, ook als de login werkt.
Handig om te tonen zonder in te loggen.

---

## 1. App registreren in Microsoft Entra

Ga naar **entra.microsoft.com** → *Applications* → *App registrations* → **New registration**.

1. Naam: `Parcs Building International`
2. Supported account types: **Accounts in this organizational directory only** (single tenant)
3. Redirect URI: kies **Single-page application (SPA)** en vul in:
   `https://vando565.github.io/APPBuildIntFr/`
4. Klik **Register**.
5. Noteer op de overzichtspagina: **Application (client) ID** en **Directory (tenant) ID**.
   Die twee zijn geen geheimen — ze horen in een webapp thuis en mogen gewoon doorgestuurd worden.
6. *API permissions* → *Add a permission* → **Microsoft Graph** → **Delegated permissions** →
   vink **Sites.Read.All** aan (en laat `User.Read` staan) → *Add permissions*.
7. Klik **Grant admin consent for …**. Deze knop vraagt beheerdersrechten.
   Zonder die stap kan de app de lijsten niet lezen.
8. Wil je ook lokaal testen: voeg bij *Authentication* een tweede SPA-redirect toe,
   `http://localhost:8000`.

Vul daarna in `config.js` in:

```js
clientId : "…",   // Application (client) ID
tenantId : "…",   // Directory (tenant) ID
```

Controleer in datzelfde bestand ook of het adres van de site klopt:

```js
sharepointHost : "buildinginternational.sharepoint.com",
sharepointPath : "/sites/BuildingInternational",
```

---

## 2. De twee lijsten vullen

Gebruik het bestand `Donnees-SharePoint-Parcs.xlsx`. Dat bevat drie bladen:
*Parcs* (12 rijen), *Cellules* (123 rijen) en *Donnees_internes* (bewust leeg).

**Namen van de kolommen letterlijk overnemen** — de app zoekt op de getoonde kolomnaam,
niet op de interne naam. Accenten en spaties horen erbij.

### Lijst *Parcs*

| Kolom | Type |
|---|---|
| ID parc | Eén regel tekst |
| Nom | Eén regel tekst |
| Commune · Code postal · Secteur · Adresse | Eén regel tekst |
| Accès · Description | Meerdere regels tekst |
| Lien site web | Hyperlink |
| Plan général | Hyperlink |
| Plan note | Eén regel tekst |
| Photos | Meerdere regels tekst (één adres per regel) |

### Lijst *Cellules*

| Kolom | Type |
|---|---|
| ID cellule · Parc · Nom | Eén regel tekst |
| Type | Keuze: `Entrepôt`, `Bureaux`, `Mixte` |
| **Statut** | **Keuze: `Disponible`, `Loué`, `Projet`** |
| Surface totale (m²) · Surface max (m²) | Getal |
| Bureaux (m²) · Entrepôt (m²) · RDC (m²) · Étage ou mezzanine (m²) | Getal |
| Places de parking | Getal |
| Bail · Charges · Dépôt de garantie · Taxe foncière · Supplément | Eén regel tekst |
| Loyer annuel HT (€) · Loyer mensuel HT (€) | Getal |
| Équipements · Répartition · Remarque | Meerdere regels tekst |
| Hauteur libre (m) · Dimensions des portes | Eén regel tekst |
| Portes sectionnelles · Quais de chargement | Getal |
| Monte-charge · Plateforme élévatrice | Keuze, met als enige keuze `Oui` |
| Puissance électrique · Chauffage / climatisation · Norme énergétique | Eén regel tekst |
| DPE | Keuze A–G |
| Année de construction | Getal |
| Date de disponibilité | Datum |
| Plan RDC · Plan étage | Hyperlink |
| Zone plan | Meerdere regels tekst |
| **Bâtiment** | Eén regel tekst — de ID van het gebouw waar dit deel bij hoort |
| **Niveau** | Eén regel tekst — `Rez-de-chaussée`, `Étage` of `Rez-de-chaussée + étage` |
| **Zone RDC · Zone étage** | Meerdere regels tekst |
| Photos | Meerdere regels tekst (één adres per regel) |
| Source | Eén regel tekst |
| Lien annonce | Hyperlink |

> **Geen Ja/Nee-kolommen gebruiken.** Die staan automatisch op "Nee" en dan toont de app iets
> wat er niet is. Een keuzekolom met één keuze `Oui` laat je gewoon leeg als het niet van toepassing is.

> **Een lege cel betekent: toon niets.** Er verschijnt dus nergens "geen laadkade" of "0 quais".
> Laat leeg wat je niet weet.

> **De kolommen Zone plan, Zone RDC en Zone étage niet met de hand aanpassen.** Daar staat de
> omtrek van elke unit op de tekening in, uitgerekend uit het plan. Verandert een indeling,
> stuur dan het nieuwe plan door.

---

## 3. Gebouwen met meerdere verhuurbare delen

Vier gebouwen zijn opgedeeld: Euraparc 3 en 4, Artiparc 1 en Artiparc 6.
Die staan als twee soorten rijen in de lijst *Cellules*:

* het **gebouw** zelf — met `Zone plan` (de vorm op het globale plan) en
  `Plan RDC` / `Plan étage` (de twee niveauplannen);
* elk **deel** — met `Bâtiment` ingevuld op de ID van dat gebouw, `Niveau`,
  en `Zone RDC` en/of `Zone étage` (de vorm op het niveauplan).

De app rekent de status van het gebouw zelf uit: groen zodra één van de delen vrij is.
Die hoef je dus niet in te vullen.

---

## 4. Productfiches versturen

De app kan de PDF-fiche van een unit openen en doorsturen. De fiches zelf staan
in SharePoint, niet op GitHub.

**Eenmalig klaarzetten**

1. Maak op de site *BuildingInternational* een documentbibliotheek met de naam
   **Fiches** (Nieuw → Documentbibliotheek). Een gewone map **Fiches** in
   *Documenten* werkt ook — de app zoekt eerst de bibliotheek, dan de map.
2. Zet er de PDF's in. Submappen mogen, bijvoorbeeld één per park.
3. Noem elk bestand naar de **ID van de cellule**: `euraparc-5.pdf`,
   `artiparc-1-c.pdf`, `valorparc1-10.1.pdf`.
   Hoofdletters maken niet uit; een spatie of liggend streepje telt als koppelteken.
   De volledige lijst met verwachte namen staat in `Noms-fichiers-fiches.txt`.

Heeft een bestand om een of andere reden een andere naam, zet die naam dan in een
extra kolom **Fiche** (één regel tekst) in de lijst *Cellules*. Staat daar een
volledige https-link in, dan toont de app enkel de knop *Ouvrir la fiche*.

**Wat de gebruiker ziet**

Op de pagina van een unit, net onder de cijfers:

* **Ouvrir la fiche** — opent de PDF in SharePoint. Werkt voor wie ingelogd is.
* **Envoyer la fiche** (op de gsm) — opent de deelknop van iOS of Android met de
  PDF als bijlage: mail, WhatsApp, AirDrop. Op de computer heet die knop
  *Télécharger la fiche* en komt het bestand gewoon in de downloads terecht.

Staat er geen fiche voor die unit, dan verschijnen de knoppen niet.

De app downloadt de PDF al stil op de achtergrond zodra je de unit opent (tot 8 MB).
Dat moet, anders weigert iPhone het delen omdat er te veel tijd tussen de klik en
het versturen zit.

Er is geen extra toestemming van de beheerder voor nodig: `Sites.Read.All` dekt ook
de bestanden op de site. Een fiche vervangen = het bestand in SharePoint overschrijven.

---

## 5. Register van de werken

Een derde lijst, **Travaux**, houdt per unit bij wat er aan werken en onderhoud
gebeurd is. De lijst is niet verplicht: bestaat ze niet, dan toont de app niets
en hoef je niets te wijzigen.

### De lijst aanmaken

Op de site *BuildingInternational* → **Nieuw** → **Lijst** → **Lege lijst**,
naam **Travaux**.

Daarna de kolommen. De namen moeten letterlijk kloppen, want `config.js` zoekt
erop.

1. De kolom **Titel** die er al staat, hernoemen naar **Cellule**.
   Klik op de kolomkop → *Kolominstellingen* → *Naam wijzigen*.
   Die kolom is verplicht, dus ze kan nooit leeg blijven.
2. **Date des travaux** — Datum en tijd, enkel datum
3. **Catégorie** — Keuze, met: Toiture · Électricité · Chauffage et climatisation ·
   Sécurité incendie · Portes et quais · Sanitaires · Peinture et finitions ·
   Espaces verts et voirie · Autre
4. **Description** — Meerdere regels tekst
5. **Entreprise** — Eén regel tekst
6. **Coût (€)** — Getal, twee decimalen
7. **Prochaine échéance** — Datum en tijd, enkel datum

Bijlagen staan standaard aan: foto's, een factuur of een keuringsverslag kan je
rechtstreeks aan een regel hangen, ook vanaf je gsm.

### Wat er in *Cellule* moet staan

De ID van de unit zoals in de lijst *Cellules*: `euraparc-5`, `artiparc-1-c`,
`valorparc1-10.1`. Hoofdletters maken niet uit en een spatie of liggend streepje
telt als koppelteken, maar de rest moet kloppen, anders vindt de app de regel niet.

De knop *Ajouter une intervention* in de app probeert dat veld al ingevuld mee te
geven. Werkt dat niet in jullie versie van SharePoint, typ dan de ID over uit de
titel van het formulier.

### In de app

Onderaan elke unit staat het blok **Travaux et entretien**: de drie laatste
interventies, en twee knoppen — één om een interventie toe te voegen, één om de
volledige lijst in SharePoint te openen, al gefilterd op die unit.

In de prospectweergave verschijnt dat blok niet; het zijn interne gegevens.

### Twee handige weergaven in SharePoint

* **Par cellule** — gegroepeerd op *Cellule*
* **À faire** — gefilterd op *Prochaine échéance*, oplopend gesorteerd.
  Zo zie je in één blik wat er aankomt: batterijen, keuringen, brandblussers.

---

## 6. Overschakelen en testen

In `config.js` staat `source : "sharepoint"`. Zodra de twee ID's ingevuld zijn en de
beheerder toestemming gegeven heeft, leest de app uit SharePoint.
Werkt er iets niet, zet dan tijdelijk `?src=demo` achter het adres: dan draait de app
op `data-demo.json` en weet je dat het aan de koppeling ligt en niet aan de app zelf.

---

## Wat nog ontbreekt aan gegevens

* Valorparc I unit 9 en 10.1 tot 10.4 — geen fiche
* Icarus 1 en 2 — geen fiche
* Drie van de zes units van Loos — geen fiche
* Artiparc 4, 7 en 8 — enkel de oppervlakte van het plan

Allemaal in te vullen via SharePoint zodra de koppeling werkt.
