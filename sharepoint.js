/* Connexion Microsoft et lecture des listes SharePoint via Microsoft Graph.
   Lecture seule. La liste « Donnees_internes » n'est jamais demandée par cette version.
   Aucune donnée métier n'est conservée dans le navigateur : tout reste en mémoire. */
const SP = (() => {
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const SCOPES = ["User.Read", "Sites.Read.All"];
  let app = null, account = null;

  const configured = () => !!(CONFIG.clientId && CONFIG.tenantId);

  async function init() {
    if (!configured() || app) return account;
    app = new msal.PublicClientApplication({
      auth: {
        clientId: CONFIG.clientId,
        authority: "https://login.microsoftonline.com/" + CONFIG.tenantId,
        redirectUri: CONFIG.redirectUri
      },
      cache: { cacheLocation: "localStorage", storeAuthStateInCookie: false }
    });
    await app.initialize();
    const res = await app.handleRedirectPromise();
    if (res && res.account) account = res.account;
    else account = app.getAllAccounts()[0] || null;
    if (account) app.setActiveAccount(account);
    return account;
  }

  /* Une application posée sur l'écran d'accueil n'a pas le droit d'ouvrir une
     fenêtre surgissante : Microsoft répond alors « popup_window_error ».
     Dans ce cas on passe par une redirection dans la même page ; au retour,
     handleRedirectPromise() ci-dessus récupère la session. */
  const horsNavigateur = () =>
    (window.matchMedia && window.matchMedia("(display-mode: standalone)").matches) ||
    window.navigator.standalone === true;

  async function interactif(nom, params) {
    if (horsNavigateur()) { await app[nom + "Redirect"](params); return null; }
    try {
      return await app[nom + "Popup"](params);
    } catch (e) {
      const m = String((e && (e.errorCode || e.message)) || "");
      if (/popup|window/i.test(m)) { await app[nom + "Redirect"](params); return null; }
      throw e;
    }
  }

  async function login() {
    await init();
    if (!app) throw new Error("not-configured");
    const res = await interactif("login", { scopes: SCOPES, prompt: "select_account" });
    if (!res) return null;                      // redirection en cours
    account = res.account; app.setActiveAccount(account);
    return account;
  }

  async function logout() {
    if (!app || !account) return;
    await interactif("logout", { account });
    account = null;
  }

  async function token() {
    await init();
    if (!app) throw new Error("not-configured");
    if (!account) throw new Error("not-signed-in");
    try {
      const r = await app.acquireTokenSilent({ scopes: SCOPES, account });
      return r.accessToken;
    } catch (e) {
      /* la session a expiré : il faut repasser par Microsoft */
      const r = await interactif("acquireToken", { scopes: SCOPES, account });
      if (!r) throw new Error("reconnexion");
      return r.accessToken;
    }
  }

  async function get(url) {
    const t = await token();
    const r = await fetch(url.startsWith("http") ? url : GRAPH + url,
      { headers: { Authorization: "Bearer " + t, Accept: "application/json" } });
    if (!r.ok) {
      const body = await r.text().catch(() => "");
      const err = new Error("graph-" + r.status);
      err.status = r.status; err.body = body;
      throw err;
    }
    return r.json();
  }

  async function all(url) {
    const out = [];
    let next = url;
    while (next) {
      const j = await get(next);
      out.push(...(j.value || []));
      next = j["@odata.nextLink"] || null;
    }
    return out;
  }

  /* --- lecture des listes --------------------------------------------- */

  let SITE = null;
  async function siteId() {
    if (SITE) return SITE;
    const j = await get(`/sites/${CONFIG.sharepointHost}:${CONFIG.sharepointPath}`);
    SITE = j.id;
    return SITE;
  }

  async function listIds(site) {
    const ls = await all(`/sites/${site}/lists?$select=id,name,displayName&$top=200`);
    const by = {};
    for (const l of ls) { by[l.displayName] = l.id; by[l.name] = l.id; }
    return by;
  }

  /* SharePoint donne aux colonnes un nom interne illisible
     (« Surface_x0020_totale »). On fait donc correspondre le nom affiché
     au nom interne, puis le nom interne à la clé utilisée par l'application. */
  async function mapping(site, list, table) {
    const cols = await all(`/sites/${site}/lists/${list}/columns?$select=name,displayName&$top=300`);
    const m = {};
    for (const c of cols) if (table[c.displayName]) m[c.name] = table[c.displayName];
    return m;
  }

  function clean(v) {
    if (v === null || v === undefined) return undefined;
    if (typeof v === "object") {
      if (v.Url) return v.Url;                    // colonne hyperlien
      if (Array.isArray(v)) return v.length ? v : undefined;
      return undefined;
    }
    if (typeof v === "string") { const s = v.trim(); return s === "" ? undefined : s; }
    if (typeof v === "number" && !isFinite(v)) return undefined;
    return v;
  }

  async function rows(site, list, table) {
    const m = await mapping(site, list, table);
    const items = await all(`/sites/${site}/lists/${list}/items?expand=fields&$top=999`);
    return items.map(it => {
      const o = {};
      for (const [internal, key] of Object.entries(m)) {
        const v = clean(it.fields[internal]);
        if (v !== undefined) o[key] = v;
      }
      return o;
    });
  }

  async function load() {
    const site = await siteId();
    const ids = await listIds(site);
    const pid = ids[CONFIG.listeParcs], cid = ids[CONFIG.listeCellules];
    if (!pid || !cid) {
      const e = new Error("liste-introuvable");
      e.detail = `Listes trouvées : ${Object.keys(ids).join(", ") || "aucune"}`;
      throw e;
    }
    const [parcs, cellules] = await Promise.all([
      rows(site, pid, CONFIG.colonnesParcs),
      rows(site, cid, CONFIG.colonnesCellules)
    ]);
    return { parcs, cellules };
  }

  /* --- registre des travaux ------------------------------------------
     Liste facultative : tant qu'elle n'existe pas, on renvoie null et
     l'application n'affiche rien. On garde aussi le nom interne de la
     colonne « Cellule », nécessaire pour filtrer la vue SharePoint. */
  async function travaux() {
    try {
      if (!CONFIG.listeTravaux) return null;
      const site = await siteId();
      const ids = await listIds(site);
      const id = ids[CONFIG.listeTravaux];
      if (!id) return null;
      const [meta, cols] = await Promise.all([
        get(`/sites/${site}/lists/${id}?$select=webUrl`),
        all(`/sites/${site}/lists/${id}/columns?$select=name,displayName&$top=300`)
      ]);
      /* on accepte le nom affiché comme le nom interne : selon les listes,
         Graph renvoie l'un ou l'autre après un renommage */
      const m = {}, cand = [];
      for (const c of cols) {
        const k = CONFIG.colonnesTravaux[c.displayName] || CONFIG.colonnesTravaux[c.name];
        if (!k) continue;
        if (k === "cellule") { cand.push(c); continue; }
        m[c.name] = k;
      }
      /* « Title » est la colonne d'origine de la liste : on ne la retient
         que si aucune vraie colonne Cellule n'existe */
      const cc = cand.find(c => c.name !== "Title") || cand[0];
      if (!cc) return null;
      m[cc.name] = "cellule";
      const champ = cc.name;
      const items = await all(`/sites/${site}/lists/${id}/items?expand=fields&$top=999`);
      const rows = items.map(it => {
        const o = {};
        for (const [internal, key] of Object.entries(m)) {
          const v = clean(it.fields[internal]);
          if (v !== undefined) o[key] = v;
        }
        return o;
      });
      return { url: String(meta.webUrl || "").replace(/\/$/, ""), champ, rows };
    } catch (e) { return null; }
  }

  /* --- données internes ------------------------------------------------
     Liste à droits restreints : un refus (403) n'est pas une erreur,
     l'application n'affiche alors rien pour cet utilisateur. */
  async function internes() {
    try {
      if (!CONFIG.listeInternes) return null;
      const site = await siteId();
      const ids = await listIds(site);
      const id = ids[CONFIG.listeInternes];
      if (!id) return null;
      const cols = await all(`/sites/${site}/lists/${id}/columns?$select=name,displayName&$top=300`);
      const m = {}; let champ = null;
      for (const c of cols) {
        const k = CONFIG.colonnesInternes[c.displayName] || CONFIG.colonnesInternes[c.name];
        if (!k) continue;
        m[c.name] = k;
        if (k === "cellule") champ = c.name;
      }
      if (!champ) return null;
      const items = await all(`/sites/${site}/lists/${id}/items?expand=fields&$top=999`);
      const par = {};
      for (const it of items) {
        const o = {};
        for (const [i, k] of Object.entries(m)) {
          const v = clean(it.fields[i]);
          if (v !== undefined && String(v).trim() !== "" && String(v) !== "0") o[k] = v;
        }
        if (o.cellule) par[String(o.cellule).toLowerCase().trim()] = o;
      }
      return par;
    } catch (e) { return null; }
  }

  /* --- fiches produit (PDF) ------------------------------------------
     Les fiches sont des fichiers déposés dans une bibliothèque de documents
     de la même site SharePoint. Le nom du fichier reprend l'ID de la cellule.
     Lecture seule, avec l'autorisation Sites.Read.All déjà accordée. */

  const EXT = /\.(pdf|docx?|xlsx?|pptx?|png|jpe?g)$/i;
  const key = s => String(s || "").toLowerCase().trim().replace(/[_\s]+/g, "-");
  const base = n => key(String(n).replace(EXT, ""));

  async function ficheDrive(site, nom) {
    const want = String(nom || CONFIG.bibliothequeFiches || "").trim();
    if (!want) return null;
    const ds = await all(`/sites/${site}/drives?$select=id,name&$top=100`);
    const d = ds.find(x => key(x.name) === key(want));
    if (d) return { drive: d.id, root: `/drives/${d.id}/root` };
    /* pas de bibliothèque à ce nom : on cherche un dossier du même nom
       dans la bibliothèque de documents par défaut */
    const def = ds.find(x => /^(documents|shared documents|documents partag)/i.test(x.name || "")) || ds[0];
    if (!def) return null;
    try {
      const f = await get(`/drives/${def.id}/root:/${encodeURIComponent(want)}`);
      return { drive: def.id, root: `/drives/${def.id}/items/${f.id}` };
    } catch (e) { return null; }
  }

  async function walk(drive, path, out, depth) {
    const items = await all(`${path}/children?$top=500`);
    for (const it of items) {
      if (it.folder) { if (depth < 3) await walk(drive, `/drives/${drive}/items/${it.id}`, out, depth + 1); continue; }
      if (!EXT.test(it.name || "")) continue;
      const f = { drive, id: it.id, name: it.name, size: it.size || 0, webUrl: it.webUrl };
      const b = base(it.name);
      if (!out[b]) out[b] = f;
      out[key(it.name)] = f;
    }
  }

  /* renvoie { "euraparc-5": {drive,id,name,size,webUrl}, … } — jamais d'erreur :
     tant que la bibliothèque n'existe pas, l'objet est simplement vide */
  async function fiches() {
    try {
      const site = await siteId();
      const d = await ficheDrive(site);
      if (!d) return {};
      const out = {};
      await walk(d.drive, d.root, out, 0);
      return out;
    } catch (e) { return {}; }
  }

  /* les notices techniques : on garde l’arborescence, le dossier fait le thème.
     Rien n’est téléchargé ici : on ouvre le PDF dans SharePoint. */
  async function notices() {
    try {
      const site = await siteId();
      const d = await ficheDrive(site, CONFIG.bibliothequeDocs);
      if (!d) return null;
      const out = [];
      await parcours(d.drive, d.root, "", out, 0);
      if (!out.length) return null;
      out.sort((a, b) => (a.dossier || "\uffff").localeCompare(b.dossier || "\uffff", "fr") || a.nom.localeCompare(b.nom, "fr", { numeric:true }));
      return out;
    } catch (e) { return null; }
  }

  async function parcours(drive, path, dossier, out, depth) {
    const items = await all(`${path}/children?$top=500`);
    for (const it of items) {
      if (it.folder) { if (depth < 3) await parcours(drive, `/drives/${drive}/items/${it.id}`, dossier ? dossier + " / " + it.name : it.name, out, depth + 1); continue; }
      if (!/\.(pdf|docx?|xlsx?|pptx?|jpe?g|png)$/i.test(it.name || "")) continue;
      out.push({ dossier, nom: it.name, taille: it.size || 0, url: it.webUrl });
    }
  }

  /* le lien de téléchargement est pré-authentifié et de courte durée :
     on le redemande juste avant de télécharger */
  async function ficheBlob(f) {
    const j = await get(`/drives/${f.drive}/items/${f.id}`);
    const url = j["@microsoft.graph.downloadUrl"];
    if (!url) throw new Error("lien-indisponible");
    const r = await fetch(url);
    if (!r.ok) throw new Error("telechargement-" + r.status);
    return r.blob();
  }

  return { init, login, logout, load, configured, fiches, ficheBlob, notices, travaux, internes, cle: key, user: () => account };
})();
