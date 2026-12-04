# Parcs Building International — applicatie

Statische webapp op GitHub Pages. **Er staan geen bedrijfsgegevens in de code**: de app leest
de SharePoint-lijsten *Parcs* en *Cellules* met de rechten van de persoon die inlogt.
De lijst *Donnees_internes* wordt door deze versie **niet** opgevraagd.

Adres: https://vando565.github.io/APPBuildIntFr/

## Bestanden

| Bestand | Wat het doet |
|---|---|
| `index.html` | de pagina en de opmaak |
| `app.js` | de schermen: overzicht, parkpagina, celpagina, zoeken, fiche prospect |
| `sharepoint.js` | inloggen bij Microsoft en de lijsten lezen (alleen lezen) |
| `config.js` | **het enige bestand dat je moet aanpassen** |
| `data-demo.json` | oefengegevens om de app te tonen zonder login (geen huurprijzen) |
| `img/plan-carvin.png` | het grondplan van Carvin |

## 1. App registreren in Microsoft Entra

Ga naar **entra.microsoft.com** → *Applications* → *App registrations* → **New registration**.

1. Naam: `Parcs Building International`
2. Supported account types: **Accounts in this organizational directory only** (single tenant)
3. Redirect URI: kies **Single-page application (SPA)** en vul in:
   `https://vando565.github.io/APPBuildIntFr/`
4. Klik **Register**.
5. Noteer op de overzichtspagina: **Application (client) ID** en **Directory (tenant) ID**.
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

## 2. Kolommen bijmaken in SharePoint

De lijsten *Parcs* en *Cellules* bestaan al. Hieronder wat er nog bij moet.
**Namen letterlijk overnemen** — de app zoekt op de getoonde kolomnaam.

**Parcs**

| Kolom | Type |
|---|---|
| Plan général | Hyperlink |
| Plan note | Eén regel tekst |
| Photos | Meerdere regels tekst (één adres per regel) |

**Cellules**

| Kolom | Type |
|---|---|
| Hauteur libre (m) | Eén regel tekst |
| Portes sectionnelles | Getal |
| Dimensions des portes | Eén regel tekst |
| Quais de chargement | Getal |
| Monte-charge | Keuze, met als enige keuze `Oui` |
| Plateforme élévatrice | Keuze, met als enige keuze `Oui` |
| Puissance électrique | Eén regel tekst |
| Chauffage / climatisation | Eén regel tekst |
| Norme énergétique | Eén regel tekst |
| DPE | Keuze A–G |
| Année de construction | Getal |
| Date de disponibilité | Datum |
| Supplément | Eén regel tekst |
| Plan RDC | Hyperlink |
| Plan étage | Hyperlink |
| Zone plan | Meerdere regels tekst |
| Photos | Meerdere regels tekst (één adres per regel) |

> **Geen Ja/Nee-kolommen gebruiken.** Die staan automatisch op "Nee" en dan toont de app iets
> wat er niet is. Een keuzekolom met één keuze `Oui` laat je gewoon leeg als het niet van toepassing is.
> Hetzelfde voor getallen: laat leeg in plaats van `0` te typen.

**Regel in heel de app: een leeg veld verschijnt nergens.** Geen "0 quais", geen "geen monte-charge".

### De zones van het plan van Carvin

Plak deze waarden in de kolom **Zone plan** van de lijst *Cellules*
(het zijn de hoekpunten van elke unit, in procenten van de afbeelding):

```
poseidon-01  14.29,7.98 27.66,7.98 27.66,31.21 14.29,31.21
poseidon-02  27.66,7.98 41.12,7.98 41.12,31.21 27.66,31.21
poseidon-03  41.12,7.98 51.43,7.98 51.43,31.21 41.12,31.21
poseidon-04  51.43,7.98 61.79,7.98 61.79,31.21 51.43,31.21
poseidon-05  61.79,7.98 75.21,7.98 75.21,31.21 61.79,31.21
poseidon-06  75.21,7.98 90.70,7.98 90.70,31.21 75.21,31.21
poseidon-07  22.90,67.50 41.44,67.50 41.44,90.73 22.90,90.73
poseidon-08  41.44,67.50 51.80,67.50 51.80,90.73 41.44,90.73
poseidon-09  51.80,67.50 62.12,67.50 62.12,90.73 51.80,90.73
poseidon-10  62.12,67.50 76.60,67.50 76.60,90.73 62.12,90.73
poseidon-11  76.60,67.50 90.06,67.50 90.06,90.73 76.60,90.73
```

En in de lijst *Parcs*, rij `poseidon`, kolom **Plan général**: `img/plan-carvin.png`

## 3. Online zetten

In GitHub: *Add file* → *Upload files* → sleep alle bestanden erin, met de map `img/` erbij.
Settings → Pages → *Deploy from a branch* → `main` → `/ (root)`.

Op de telefoon: openen in Chrome of Safari en "Toevoegen aan startscherm".

## Onderweg uitproberen

* `…/?src=demo` toont de app met de oefengegevens, zonder login.
* Zolang `clientId` leeg is, toont de app een nette melding in plaats van een foutmelding.

## Veiligheid

* Geen wachtwoorden of sleutels in deze bestanden. `clientId` en `tenantId` zijn niet geheim.
* De app leest alleen. Ze schrijft niets naar SharePoint.
* Er wordt niets van de gegevens bewaard op het toestel; enkel de Microsoft-aanmelding blijft onthouden.
* Wie geen toegang heeft tot het SharePoint-team, ziet niets — ook niet via deze app.
