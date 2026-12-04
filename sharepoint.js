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

  async function login() {
    await init();
    if (!app) throw new Error("not-configured");
    const res = await app.loginPopup({ scopes: SCOPES, prompt: "select_account" });
    account = res.account; app.setActiveAccount(account);
    return account;
  }

  async function logout() {
    if (!app || !account) return;
    await app.logoutPopup({ account });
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
      const r = await app.acquireTokenPopup({ scopes: SCOPES, account });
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

  async function siteId() {
    const j = await get(`/sites/${CONFIG.sharepointHost}:${CONFIG.sharepointPath}`);
    return j.id;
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

  return { init, login, logout, load, configured, user: () => account };
})();
