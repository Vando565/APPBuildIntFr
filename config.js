/* Configuration de l'application — à compléter après l'enregistrement dans Microsoft Entra.
   Ces deux identifiants ne sont pas secrets : ils peuvent rester dans le dépôt public. */
const CONFIG = {

  /* 1. Microsoft Entra (laisser vide tant que l'enregistrement n'existe pas) */
  clientId : "48e28a95-b137-481c-9414-9270ed1e438e",                 // Application (client) ID
  tenantId : "bb7c052c-3d4f-4605-8f4e-9a9520f89df3",                 // Directory (tenant) ID
  redirectUri : "https://vando565.github.io/APPBuildIntFr/",

  /* 2. Le site SharePoint qui contient les listes */
  sharepointHost : "buildinginternational.sharepoint.com",
  sharepointPath : "/sites/BuildingInternational",

  /* 3. Les listes (nom affiché dans SharePoint) */
  listeParcs    : "Parcs",
  listeCellules : "Cellules",
  /* Registre des travaux et de l'entretien. Tant que la liste n'existe pas,
     l'application n'affiche rien : aucun réglage à changer. */
  listeTravaux  : "Travaux",
  /* Données internes : liste à droits restreints. Si l'utilisateur n'y a pas
     accès, l'application n'affiche simplement rien. */
  listeInternes : "Données internes",

  /* 5. Contact affiché sur la fiche prospect */
  contact : "+33 3 20 25 71 61 · info@buildinginternational.fr",

  /* 5 bis. Bibliothèque de documents qui contient les fiches produit (PDF).
        Le nom du fichier doit reprendre l'ID de la cellule : « euraparc-5.pdf ».
        Les sous-dossiers sont parcourus (par parc, par exemple).
        Laisser vide pour désactiver le bouton d'envoi. */
  bibliothequeFiches : "Fiches",
  /* bibliothèque des notices techniques, lues dans l’app (dossier = thème) */
  bibliothequeDocs   : "Documentation",

  /* 6. Correspondance entre les colonnes SharePoint et l'application.
        À gauche : le nom de la colonne tel qu'il s'affiche dans SharePoint.
        Ne modifier que si une colonne est renommée dans SharePoint. */
  colonnesParcs : {
    "ID parc":"id", "Nom":"nom", "Commune":"commune", "Code postal":"cp",
    "Secteur":"secteur", "Adresse":"adresse", "Accès":"acces",
    "Description":"description", "Lien site web":"site",
    "Plan général":"planGeneral", "Plan note":"planNote", "Photos":"photos",
    "Code portail":"codePortail", "Code porte":"codePorte"
  },
  colonnesCellules : {
    "ID cellule":"id", "Parc":"parc", "Nom":"nom", "Type de bien":"type", "Statut":"statut",
    "Surface totale (m²)":"surface", "Surface max (m²)":"surfaceMax",
    "Bureaux (m²)":"bureaux", "Entrepôt (m²)":"entrepot",
    "RDC (m²)":"rdc", "Étage ou mezzanine (m²)":"etage",
    "Places de parking":"parking",
    "Bail":"bail", "Loyer annuel HT (€)":"loyerAn", "Loyer mensuel HT (€)":"loyerMois",
    "Charges":"charges", "Dépôt de garantie":"depot", "Taxe foncière":"taxe",
    "Supplément":"supplement",
    "Équipements":"equipements", "Répartition":"repartition",
    "Hauteur libre (m)":"hauteur", "Portes sectionnelles":"portes",
    "Dimensions des portes":"dimPortes", "Quais de chargement":"quais",
    "Monte-charge":"monteCharge", "Plateforme élévatrice":"plateforme",
    "Puissance électrique":"puissance", "Chauffage / climatisation":"chauffage",
    "Norme énergétique":"norme", "DPE":"dpe", "Année de construction":"annee",
    "Date de disponibilité":"dispoDate",
    "Plan RDC":"planRdc", "Plan étage":"planEtage", "Zone plan":"zonePlan",
    "Bâtiment":"batiment", "Niveau":"niveau", "Zone RDC":"zoneRdc", "Zone étage":"zoneEtage",
    "Photos":"photos", "Source":"source", "Lien annonce":"annonce", "Remarque":"remarque",
    "Fiche":"fiche"
  },
  /* SharePoint garde parfois deux noms pour une même colonne : celui de la
     création et celui que la vue affiche. Les deux écritures sont donc
     acceptées, de même que les versions sans accent. */
  colonnesInternes : {
    "ID cellule":"cellule", "Locataire":"locataire", "Contact":"contact",
    "Téléphone":"tel", "E-mail":"mail", "Date de prise d’effet":"effet",
    "Type de bail":"bail", "Prochaine échéance triennale":"triennale",
    "Date limite de congé":"conge", "Loyer actuel HT (€)":"loyer",
    "Indice et date d’indexation":"indice", "Compteur électricité (PDL)":"elec",
    "Compteur gaz (PCE)":"gaz", "Compteur eau":"eau", "Code portail":"portail",
    "Code alarme":"alarme", "Emplacement des clés":"cles", "Remarques":"note"
  },
  colonnesTravaux : {
    "Cellule":"cellule", "Cellules":"cellule",
    "Date des travaux":"date", "Date":"date",
    "Catégorie":"categorie", "Categorie":"categorie",
    "Description":"description",
    "Entreprise":"entreprise",
    "Coût (€)":"cout", "Cout (€)":"cout", "Coût":"cout",
    "Prochaine échéance":"echeance", "Prochaine echeance":"echeance"
  }
};
