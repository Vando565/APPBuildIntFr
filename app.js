/* Parcs Building International — application
   Les données viennent des listes SharePoint. Tout le monde se connecte : il n'y a
   pas de jeu de démonstration, et aucune donnée métier n'est publiée sur GitHub.
   Règle générale : un champ vide dans SharePoint n'apparaît nulle part dans l'application. */
{
/* ---------- constantes d'affichage ---------- */
const STATUS = {
  dispo : ["Disponible",     "var(--free)", "disponible",   "disponibles"],
  loue  : ["Loué",           "var(--let)",  "louée",        "louées"],
  nc    : ["Non renseigné",  "var(--nc)",   "non renseignée","non renseignées"],
  projet: ["Projet",         "#e0a100",     "en projet",    "en projet"]
};
const ST_IN = {"disponible":"dispo","loué":"loue","loue":"loue","projet":"projet","non renseigné":"nc","non renseigne":"nc"};
const TYPE = { E:"Entrepôt", B:"Bureaux" };
const SVC = ["Assurance bâtiment","Surveillance du site par Sécuritas","Entretien des espaces verts et de la voirie","Nettoyage des parties vitrées","Entretien toiture et réseaux extérieurs"];
const MZL = { poseidon:"mezzanine", olympus:"étage", falcon:"R+1" };
/* plan schématique de secours, pour les parcs dont on n'a pas encore le plan dessiné */
const SCHEMA = {
  olympus:[["olympus-1","olympus-2","olympus-3","olympus-4","olympus-5","olympus-6","olympus-7","olympus-8"],
           ["olympus-16","olympus-15","olympus-14","olympus-13","olympus-12","olympus-11","olympus-10","olympus-9"]],
  falcon :[["falcon-09","falcon-10","falcon-11","falcon-12","falcon-13","falcon-14","falcon-15","falcon-16"],
           ["falcon-01","falcon-02","falcon-03","falcon-04","falcon-05","falcon-06","falcon-07","falcon-08"]],
  healthparc:[["healthparc-6","healthparc-5","healthparc-4","healthparc-3","healthparc-2","healthparc-1"]]
};

/* ---------- petits utilitaires ---------- */
const $ = s => document.querySelector(s), app = $("#app");
const has = v => v !== undefined && v !== null && v !== "" && !(typeof v === "number" && v === 0);
const num = v => { if (!has(v)) return null; const n = parseFloat(String(v).replace(/\s/g,"").replace(",",".")); return isFinite(n) ? n : null; };
const txt = v => has(v) ? String(v).trim() : null;
const fr  = n => Number(n).toLocaleString("fr-FR");
const eur = n => fr(Math.round(n)) + " €";
const esc = s => String(s).replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const list = v => !has(v) ? [] : (Array.isArray(v) ? v : String(v).split(/[\r\n;]+/)).map(x=>String(x).trim()).filter(Boolean);
const isImg = u => /\.(png|jpe?g|webp|gif|svg)(\?|$)/i.test(u||"");
const dateFR = v => { const d = new Date(v); return isNaN(d) ? txt(v) : d.toLocaleDateString("fr-FR"); };

let SITES = [], ALL = [], mode = "int", FICHES = {}, TRAVAUX = null, INTERNES = null, NOTICES = null;
/* le partage de fichier existe sur téléphone ; sur ordinateur on télécharge */
const CAN_SHARE = !!(navigator.canShare && navigator.share);
const nkey = s => String(s || "").toLowerCase().trim().replace(/[_\s]+/g, "-");
const ficheOf = u => {
  if (u.fiche && /^https?:/i.test(u.fiche)) return { webUrl: u.fiche, name: u.fiche.split("/").pop(), ext: true };
  return (u.fiche && FICHES[nkey(u.fiche.replace(/\.(pdf|docx?|xlsx?|pptx?|png|jpe?g)$/i,""))])
      || (u.fiche && FICHES[nkey(u.fiche)])
      || FICHES[nkey(u.id)] || null;
};
const pro = () => mode === "pro";
const shown = u => !pro() || u.st === "dispo" || u.st === "projet";
const sum = a => a.reduce((t,u) => t + (u.m2 || 0), 0);

const toastEl = $("#toast"); let tt;
const toast = m => { toastEl.textContent = m; toastEl.classList.add("on"); clearTimeout(tt); tt = setTimeout(()=>toastEl.classList.remove("on"), 2400); };

/* ---------- mise en forme des données ---------- */
function build(raw) {
  const parcs = (raw.parcs || []).map(p => ({
    id: txt(p.id) || "", nom: txt(p.nom) || "", commune: txt(p.commune), cp: txt(p.cp),
    secteur: txt(p.secteur) || "Autres", adresse: txt(p.adresse), acces: txt(p.acces),
    description: txt(p.description), site: txt(p.site),
    planGeneral: txt(p.planGeneral), planNote: txt(p.planNote),
    codePortail: txt(p.codePortail), codePorte: txt(p.codePorte),
    photos: list(p.photos), units: []
  }));
  const byId = {}, byNom = {};
  parcs.forEach(p => { byId[p.id.toLowerCase()] = p; byNom[p.nom.toLowerCase()] = p; });

  for (const c of (raw.cellules || [])) {
    const key = String(txt(c.parc) || "").toLowerCase();
    const p = byId[key] || byNom[key];
    if (!p) continue;
    const u = {
      id: txt(c.id) || (p.id + "-" + (p.units.length + 1)),
      site: p,
      b: txt(c.nom) || "Cellule",
      t: (txt(c.type) || "").toLowerCase().startsWith("bur") ? "B" : "E",
      st: ST_IN[(txt(c.statut) || "").toLowerCase()] || "nc",
      m2: num(c.surface), max: num(c.surfaceMax),
      bur: num(c.bureaux), ent: num(c.entrepot),
      gf: num(c.rdc), mz: num(c.etage), park: num(c.parking),
      bail: txt(c.bail), loyerAn: num(c.loyerAn), loyerMois: num(c.loyerMois),
      charges: txt(c.charges), depot: txt(c.depot), taxe: txt(c.taxe), supplement: txt(c.supplement),
      equip: list(c.equipements), repartition: txt(c.repartition),
      hauteur: txt(c.hauteur), portes: txt(c.portes), dimPortes: txt(c.dimPortes),
      quais: txt(c.quais), monteCharge: txt(c.monteCharge), plateforme: txt(c.plateforme),
      puissance: txt(c.puissance), chauffage: txt(c.chauffage), norme: txt(c.norme),
      dpe: txt(c.dpe), annee: txt(c.annee), dispoDate: has(c.dispoDate) ? dateFR(c.dispoDate) : null,
      planRdc: txt(c.planRdc), planEtage: txt(c.planEtage), zone: txt(c.zonePlan),
      bat: txt(c.batiment), niveau: txt(c.niveau), zoneRdc: txt(c.zoneRdc), zoneEt: txt(c.zoneEtage),
      lots: [], parent: null,
      photos: list(c.photos), source: txt(c.source), url: txt(c.annonce), note: txt(c.remarque),
      fiche: txt(c.fiche)
    };
    if (u.m2 == null && u.gf != null) u.m2 = u.gf + (u.mz || 0);
    p.units.push(u);
  }
  /* un lot appartient à un bâtiment : il quitte la liste du parc et rejoint son bâtiment */
  const tous = parcs.flatMap(p => p.units), parId = {};
  tous.forEach(u => parId[u.id] = u);
  const lots = tous.filter(u => u.bat && parId[u.bat] && parId[u.bat] !== u);
  lots.forEach(l => { const b = parId[l.bat]; l.parent = b; b.lots.push(l); });
  parcs.forEach(p => {
    p.units = p.units.filter(u => !u.parent);
    p.units.sort((a,b) => a.id.localeCompare(b.id, "fr", { numeric:true }));
    p.cover = p.photos[0] || (p.units.find(u => u.photos.length) || {}).photos?.[0] || null;
  });
  /* le statut d’un bâtiment découle de ses lots */
  tous.filter(u => u.lots.length).forEach(b => {
    b.lots.sort((a,c) => a.id.localeCompare(c.id, "fr", { numeric:true }));
    b.st = ["dispo","projet","loue","nc"].find(k => b.lots.some(l => l.st === k)) || b.st;
  });
  SITES = parcs;
  ALL = tous;
}

/* ---------- morceaux réutilisables ---------- */
const pill = s => `<span class="pill ${s === "projet" ? "chantier" : s}">${STATUS[s][0]}</span>`;
const img = (src, cls="", alt="") => `<div class="ph ${cls}">${src ? `<img src="${esc(src)}" alt="${esc(alt)}" loading="lazy" onerror="this.remove()">` : ""}</div>`;
const surf = u => u.m2 == null ? "à compléter" : (u.max ? `${fr(u.m2)} à ${fr(u.max)} m²` : `${fr(u.m2)} m²`);
const month = u => u.loyerMois != null ? u.loyerMois : (u.loyerAn != null ? Math.round(u.loyerAn/12) : null);
const ext = (href, label) => `<a class="btn" href="${esc(href)}" target="_blank" rel="noopener">${label} ↗</a>`;
const kv = rows => { const r = rows.filter(x => x && has(x[1]));
  return r.length ? `<div class="kv">${r.map(([a,b]) => `<div>${a}</div><div${String(b).length > 26 ? ' class="w"' : ""}>${b}</div>`).join("")}</div>` : ""; };
const split = u => { const s = [];
  if (u.bur) s.push([u.bur + " m²","bureaux"], [u.ent + " m²","entrepôt"]);
  else if (u.gf && u.mz) s.push([u.gf + " m²","rez-de-chaussée"], [u.mz + " m²", MZL[u.site.id] || "étage"]);
  if (u.mz && !u.gf && !u.bur) s.push([u.mz + " m²","mezzanine"]);
  return s; };
const gallery = (l, alt) => l.length ? `<div class="gal"><div class="strip" id="strip">${l.map((p,i)=>img(p,"",alt+" – photo "+(i+1))).join("")}</div>${l.length>1?`<div class="galnav"><button data-g="-1" aria-label="Photo précédente">‹</button><span id="gcount">1 / ${l.length}</span><button data-g="1" aria-label="Photo suivante">›</button></div>`:""}</div>` : "";
const docPanel = (title, docs) => { const d = docs.filter(x => has(x[1])); if (!d.length) return "";
  const imgs = d.filter(x => isImg(x[1])), btns = d.filter(x => !isImg(x[1]));
  return `<div class="panel"><h2>${title}</h2>${imgs.length?`<div class="docs">${imgs.map(([n,u])=>`<figure><a href="${esc(u)}" target="_blank" rel="noopener"><img src="${esc(u)}" alt="${esc(n)}" loading="lazy" onerror="this.closest('figure').remove()"></a><figcaption>${n}</figcaption></figure>`).join("")}</div>`:""}${btns.length?`<div class="acts">${btns.map(([n,u])=>ext(u,n)).join("")}</div>`:""}</div>`; };

/* plan dessiné : image du parc + zones cliquables */
const planMap = (s, sel) => { if (!s.planGeneral || !s.units.some(u => u.zone)) return "";
  const z = s.units.filter(u => u.zone && (shown(u) || u === sel));
  return `<div class="pmap"><img src="${esc(s.planGeneral)}" alt="Plan ${esc(s.nom)}">
  <svg viewBox="0 0 100 100" preserveAspectRatio="none">${z.map(u => `<g class="zone${sel===u?" sel":""}" tabindex="0" role="link" data-go="${u.id}" aria-label="${esc(u.b)}, ${STATUS[u.st][0]}"><polygon points="${esc(u.zone)}" fill="${STATUS[u.st][1]}"/></g>`).join("")}</svg></div>`; };

/* plan schématique de secours */
const planSchema = (s, sel) => { const rows = SCHEMA[s.id]; if (!rows) return "";
  const find = id => s.units.find(u => u.id === id); const D = 26, GAP = rows.length > 1 ? 40 : 0;
  const R = rows.map((r,i) => { const us = r.map(find).filter(Boolean); return { us, tot: us.reduce((a,u)=>a+(u.gf||450),0), y: i*(D+GAP) }; }).filter(o=>o.us.length);
  if (!R.length) return ""; const W = 150, H = R.at(-1).y + D;
  let g = `<svg viewBox="-2 -2 ${W+4} ${H+4}" role="img" aria-label="Plan ${esc(s.nom)}">`;
  if (GAP) g += `<rect class="park" x="0" y="${D+4}" width="${W}" height="${GAP-8}" rx="3"/><text class="lab" x="${W/2}" y="${D+GAP/2+1.2}" text-anchor="middle">Parking</text>`;
  R.forEach(o => { let x = 0; const k = W/o.tot;
    for (const u of o.us) { const w = (u.gf||450)*k, n = u.b.replace(/^Cellule\s*/i,"");
      g += `<g class="cell${sel===u?" sel":""}" tabindex="0" role="link" data-go="${u.id}" aria-label="${esc(u.b)}, ${STATUS[u.st][0]}"><rect x="${x}" y="${o.y}" width="${w}" height="${D}" rx="1.2" fill="${sel===u?"#141414":STATUS[u.st][1]}"/><text x="${x+w/2}" y="${o.y+D/2}" text-anchor="middle">${esc(n)}</text>${u.m2&&w>=12?`<text class="s" x="${x+w/2}" y="${o.y+D/2+5}" text-anchor="middle">${u.m2} m²</text>`:""}</g>`; x += w; } });
  return g + "</svg>"; };
const legend = s => { const ks = ["dispo","projet","loue","nc"].filter(k => s.units.some(u => u.st === k && shown(u)));
  return ks.length ? `<div class="legend" style="margin-top:8px">${ks.map(k=>`<span><i class="dotc" style="background:${STATUS[k][1]}"></i>${STATUS[k][0]}</span>`).join("")}</div>` : ""; };
const planPanel = (s, sel, title) => { const m = planMap(s, sel) || planSchema(s, sel); if (!m) return "";
  return `<div class="panel plan">${title?`<h2>${title}</h2>`:""}${m}${legend(s)}${s.planNote?`<p class="note" style="margin-top:6px">${esc(s.planNote)}</p>`:""}</div>`; };

/* plan d’un niveau : image du bâtiment + zones cliquables des lots */
const levelMap = (b, plan, key, sel) => { if (!plan || !b.lots.some(l => l[key])) return "";
  const z = b.lots.filter(l => l[key] && (shown(l) || l === sel));
  return `<div class="pmap"><img src="${esc(plan)}" alt="Plan ${esc(b.b)}">
  <svg viewBox="0 0 100 100" preserveAspectRatio="none">${z.map(l => `<g class="zone${sel===l?" sel":""}" tabindex="0" role="link" data-go="${l.id}" aria-label="${esc(l.b)}, ${STATUS[l.st][0]}"><polygon points="${esc(l[key])}" fill="${STATUS[l.st][1]}"/></g>`).join("")}</svg></div>`; };
const lotsPanel = (b, sel) => { if (!b.lots.length) return "";
  const niv = [["Rez-de-chaussée", b.planRdc, "zoneRdc"], ["Étage", b.planEtage, "zoneEt"]]
    .map(([t,p,k]) => { const m = levelMap(b,p,k,sel); return m ? `<div class="niv"><h3>${t}</h3>${m}</div>` : ""; }).join("");
  if (!niv) return "";
  const ks = ["dispo","projet","loue","nc"].filter(k => b.lots.some(l => l.st === k && shown(l)));
  return `<div class="panel plan"><h2>${sel?"Situation dans le bâtiment":"Plans des niveaux"}</h2>${niv}
   ${ks.length?`<div class="legend" style="margin-top:8px">${ks.map(k=>`<span><i class="dotc" style="background:${STATUS[k][1]}"></i>${STATUS[k][0]}</span>`).join("")}</div>`:""}</div>`; };

/* fiche produit : ouvrir dans SharePoint, ou envoyer depuis le téléphone */
const ficheBar = u => { const f = ficheOf(u); if (!f) return "";
  return `<div class="acts" style="margin:16px 0 0">
   ${f.ext ? "" : `<button class="btn pri" data-send="${esc(u.id)}">${CAN_SHARE ? "Envoyer la fiche" : "Télécharger la fiche"}</button>`}
   ${f.webUrl ? ext(f.webUrl, "Ouvrir la fiche") : ""}</div>`; };

/* registre des travaux : les trois dernières lignes, puis les liens SharePoint.
   Jamais visible en mode prospect : ce sont des données internes. */
const travauxPanel = u => { if (!TRAVAUX || pro()) return "";
  const lien = (p, q) => TRAVAUX.url + "/" + p + "?" + q;
  const f = `FilterField1=${encodeURIComponent(TRAVAUX.champ)}&FilterValue1=${encodeURIComponent(u.id)}&FilterType1=Text`;
  const vue = lien("AllItems.aspx", f);
  const neuf = lien("NewForm.aspx", `Source=${encodeURIComponent(vue)}&${encodeURIComponent(TRAVAUX.champ)}=${encodeURIComponent(u.id)}`);
  const l = (TRAVAUX.par[nkey(u.id)] || []).slice()
    .sort((a,b) => String(b.date||"").localeCompare(String(a.date||"")));
  const ligne = t => `<div class="trv"><b>${t.date?dateFR(t.date):"—"}</b>
    <span>${t.categorie?`<i>${esc(t.categorie)}</i> · `:""}${esc(t.description||"")}${t.entreprise?" · "+esc(t.entreprise):""}${t.cout!=null?" · "+eur(num(t.cout)||0):""}${t.echeance?`<br><em>Prochaine échéance : ${dateFR(t.echeance)}</em>`:""}</span></div>`;
  return `<div class="panel" style="margin-top:14px"><h2>Travaux et entretien</h2>
   ${l.length ? l.slice(0,3).map(ligne).join("") : `<p class="sub" style="margin:0">Aucune intervention enregistrée pour cette cellule.</p>`}
   <div class="acts"><a class="btn pri" href="${esc(neuf)}" target="_blank" rel="noopener">Ajouter une intervention ↗</a>
    ${l.length ? ext(vue, l.length > 3 ? `Les ${l.length} interventions` : "Voir dans SharePoint") : ""}</div></div>`; };

/* Données internes : visible seulement pour qui a accès à la liste restreinte.
   Pas d'accès, ou rien d'encodé, et le bloc ne s'affiche pas du tout. */
const internesPanel = u => { if (pro()) return "";
  const d = INTERNES && INTERNES[String(u.id).toLowerCase()];
  if (!d) return INTERNES ? "" : `<div class="panel lockp"><h2>Données internes</h2>
    <p class="sub" style="margin:0">Réservé aux personnes autorisées.</p></div>`;
  const L = [["Locataire", d.locataire], ["Contact", d.contact], ["Téléphone", d.tel], ["E-mail", d.mail],
    ["Type de bail", d.bail], ["Prise d’effet", d.effet && dateFR(d.effet)],
    ["Prochaine échéance", d.triennale && dateFR(d.triennale)], ["Limite de congé", d.conge && dateFR(d.conge)],
    ["Loyer actuel HT", d.loyer != null && eur(num(d.loyer) || 0)], ["Indexation", d.indice],
    ["Compteur électricité", d.elec], ["Compteur gaz", d.gaz], ["Compteur eau", d.eau],
    ["Code portail", d.portail], ["Code alarme", d.alarme], ["Clés", d.cles]].filter(x => has(x[1]));
  if (!L.length && !d.note) return "";
  return `<div class="panel"><h2>Données internes</h2>${kv(L.map(([a,b]) => [a, esc(String(b))]))}
   ${d.note ? `<p class="note" style="margin-top:10px">${esc(d.note)}</p>` : ""}</div>`; };

const SECRET = { t:null, id:null };
const cacher = () => { const b = document.querySelector("[data-code].on"); if (b) { b.classList.remove("on"); for (const v of b.querySelectorAll(".codev")) v.textContent = "•••••"; b.querySelector(".codeb").textContent = "Afficher les codes"; } clearTimeout(SECRET.t); };
const accesPanel = s => { if (pro()) return "";
  const L = [["Portail", s.codePortail], ["Porte", s.codePorte]].filter(x => has(x[1]));
  if (!L.length) return "";
  return `<div class="panel code" data-code="${esc(s.id)}"><h2>Codes d’accès</h2>
   ${L.map(([a,b]) => `<div class="crow"><i>${a}</i><b class="codev" data-v="${esc(String(b))}">•••••</b></div>`).join("")}
   <div class="acts"><button type="button" class="btn codeb">Afficher les codes</button></div>
   <p class="sub" style="margin:8px 0 0">Visible 30 secondes. Les codes ne sont jamais publiés : ils viennent de SharePoint.</p></div>`; };

const urow = (u, showSite) => { const m = month(u), vis = m && (!pro() || u.st === "dispo");
  const det = u.lots.length ? `${u.lots.length} lots` : (u.niveau ? esc(u.niveau) : null);
  return `<a class="row" href="#${u.id}">${img(u.photos[0] || u.site.cover,"th")}<span><span class="t">${showSite?esc(u.site.nom)+" · ":""}${esc(u.b)}</span><br><span class="m">${TYPE[u.t]}${det?" · "+det:""}${split(u).length?" · "+split(u).map(([a,b])=>a+" "+b).join(" + "):""}${showSite&&u.site.commune?" · "+esc(u.site.commune):""}</span></span><span class="r">${surf(u)}<br>${vis?`<span class="m">${eur(m)} HT/mois</span><br>`:""}${pill(u.st)}</span></a>`; };

/* ---------- écrans ---------- */
/* un bâtiment qui contient plusieurs lots cède sa place à ses lots : sinon sa
   surface est comptée deux fois. Les projets à bâtir gardent leur couleur dans
   la barre, mais ne comptent ni comme cellule ni comme surface connue. */
const lotsDe = s => s.units.flatMap(u => u.lots.length ? u.lots : [u]);
const cellulesDe = s => lotsDe(s).filter(u => u.st !== "projet");

const VERSION = "2026-12-23a";

const home = () => {
  /* ne comptent que les vraies cellules : ni les bâtiments qui en contiennent
     plusieurs (leurs lots sont comptés à leur place), ni les projets à bâtir. */
  const cel = ALL.filter(u => !u.lots.length && u.st !== "projet");
  const d = cel.filter(u => u.st === "dispo"), lo = cel.filter(u => u.st === "loue");
  const groups = [...new Set(SITES.map(s => s.secteur))];
  const figs = [[SITES.length,"parcs"], ...(pro()?[]:[[cel.length,"cellules"]]),
                [d.length,"cellules disponibles"], ...(pro()||!lo.length?[]:[[lo.length,"cellules louées"]]),
                [fr(sum(d))+" m²","disponibles"], ...(pro()||!sum(lo)?[]:[[fr(sum(lo))+" m²","loués"]])];
  return `<h1>${pro()?"Nos cellules disponibles":"Tous nos parcs, toutes les cellules"}</h1>
  <p class="sub">${pro()?"Uniquement les offres disponibles et les projets, sans données internes.":"Touchez un parc, puis une cellule sur le plan ou dans la liste."}</p>
  <div class="figs">${figs.map(([a,b])=>`<div class="fig"><b>${a}</b><span>${b}</span></div>`).join("")}</div>
  ${groups.map(g => { const ss = SITES.filter(s => s.secteur === g && (!pro() || s.units.some(shown))); if (!ss.length) return "";
    return `<p class="grph">${esc(g)}</p><div class="sites">${ss.map(s => { const L = lotsDe(s), C = cellulesDe(s), c = k => L.filter(u => u.st === k).length, n = C.length;
      /* la barre se lit en surface, pas en nombre de cellules : trois petites
         cellules libres sur sept ne veulent pas dire que le parc est à moitié
         vide. Sans surfaces connues, on retombe sur le nombre de cellules. */
      const tot = sum(L), part = k => tot ? sum(L.filter(u => u.st === k)) / tot * 100 : c(k) / (L.length || 1) * 100;
      return `<a class="site" href="#${s.id}">${img(s.cover,"",s.nom)}<div class="bd"><h3>${esc(s.nom)}</h3>
      <p class="sub">${esc(s.commune||"")}${n?" · "+n+" cellule"+(n>1?"s":""):" · aucune cellule connue"}${sum(C)?" · "+fr(sum(C))+" m²":""}</p>
      ${L.length?`<div class="bar">${["dispo","projet","nc",...(pro()?[]:["loue"])].map(k=>part(k)?`<i style="width:${part(k)}%;background:${STATUS[k][1]}"></i>`:"").join("")}</div>
      <div class="legend">${["dispo","projet","loue","nc"].filter(k=>c(k)&&(!pro()||k==="dispo"||k==="projet")).map(k=>`<span><i class="dotc" style="background:${STATUS[k][1]}"></i>${c(k)} ${STATUS[k][c(k)>1?3:2]}</span>`).join("")}</div>`:""}
      </div></a>`; }).join("")}</div>`; }).join("")}
  <p class="sub vers">Version ${VERSION}</p>`; };

const site = s => { const v = s.units.filter(shown);
  return `<a class="back" href="#">← Aperçu</a>
  <div class="hero ph">${s.cover?`<img src="${esc(s.cover)}" alt="${esc(s.nom)}" onerror="this.remove()">`:""}<div class="cap"><h1>${esc(s.nom)}</h1><p>${esc(s.adresse || [s.commune,s.cp].filter(Boolean).join(" "))}</p></div></div>
  <div class="figs">${(C => [[C.length||"–","cellules"],[sum(C)?fr(sum(C))+" m²":"–","surface connue"],[C.filter(u=>u.st==="dispo").length,"disponibles"]])(cellulesDe(s)).map(([a,b])=>`<div class="fig"><b>${a}</b><span>${b}</span></div>`).join("")}</div>
  <div class="two"><div class="stack">
   ${planPanel(s, null, "Plan du parc")}
   ${s.planGeneral && !s.units.some(u=>u.zone) ? docPanel("Plan du parc", [["Plan général", s.planGeneral]]) : ""}
   <div class="panel"><h2>Le parc</h2>${s.description?`<p style="margin:0 0 8px">${esc(s.description)}</p>`:""}
    ${kv([["Accès",s.acces?esc(s.acces):null],["Adresse",s.adresse?esc(s.adresse):null]])}
    ${s.site?`<div class="acts">${ext(s.site,"Voir sur le site web")}</div>`:""}</div>
   ${s.photos.length>1?`<div class="panel"><h2>Photos</h2>${gallery(s.photos.slice(0,14), s.nom)}</div>`:""}
  </div><div class="panel"><h2>Cellules</h2>${v.length?v.map(u=>urow(u)).join(""):`<p class="sub">${s.units.length?"Aucune cellule disponible pour le moment.":"Aucune cellule connue pour ce parc."}</p>`}</div></div>
  ${accesPanel(s)}`; };

const unit = u => { const s = u.site, m = month(u);
  const figs = [[surf(u),"surface totale"], ...split(u), ...(m?[[eur(m),"HT par mois"]]:[])];
  const info = [["Type",TYPE[u.t]],["Surface",surf(u)],
    ...split(u).map(([a,b])=>[b[0].toUpperCase()+b.slice(1),a]),
    ["Répartition",u.repartition?esc(u.repartition):null],
    ["Parking",u.park?u.park+" places":null],
    ["Disponible le",u.dispoDate]];
  const tech = [["Hauteur libre",u.hauteur],["Portes sectionnelles",u.portes],["Dimensions des portes",u.dimPortes],
    ["Quais de chargement",u.quais],["Monte-charge",u.monteCharge],["Plateforme élévatrice",u.plateforme],
    ["Puissance électrique",u.puissance],["Chauffage / climatisation",u.chauffage],
    ["Norme énergétique",u.norme],["DPE",u.dpe],["Année de construction",u.annee]];
  const cond = [["Bail",u.bail],["Loyer annuel",u.loyerAn!=null?eur(u.loyerAn)+" HT":null],
    ["Loyer mensuel",m?eur(m)+" HT":null],["Supplément",u.supplement],["Charges",u.charges],
    ["Dépôt de garantie",u.depot],["Taxe foncière",u.taxe]];
  const techKv = kv(tech), condKv = kv(cond);
  const up = u.parent ? ["#"+u.parent.id, u.parent.b] : ["#"+s.id, s.nom];
  return `<a class="back" href="${up[0]}">← ${esc(up[1])}</a>
  <div style="display:flex;gap:12px;align-items:center;flex-wrap:wrap"><h1 style="margin:0">${esc(u.b)}</h1>${pill(u.st)}</div>
  <p class="sub">${TYPE[u.t]}${u.niveau?" · "+esc(u.niveau):""} · ${esc(s.nom)}${s.adresse||s.commune?", "+esc(s.adresse||s.commune):""}</p>
  <div class="figs">${figs.map(([a,b])=>`<div class="fig"><b>${a}</b><span>${b}</span></div>`).join("")}</div>
  ${ficheBar(u)}
  ${u.note && !pro() ? `<p class="note" style="color:#b45309;font-weight:600">${esc(u.note)}</p>` : ""}
  <div class="two"><div class="stack">
   ${(u.lots.length ? lotsPanel(u,null) : u.parent ? lotsPanel(u.parent,u) : "")
     || docPanel("Plans de la cellule",[["Plan rez-de-chaussée",u.planRdc||(u.parent||{}).planRdc],["Plan étage",u.planEtage||(u.parent||{}).planEtage]])}
   ${u.lots.length?`<div class="panel"><h2>Lots du bâtiment</h2>${u.lots.filter(shown).map(l=>urow(l)).join("") || `<p class="sub">Aucun lot disponible pour le moment.</p>`}</div>`:""}
   ${planPanel(s,u.parent||u,"Situation sur le plan")}
   ${u.equip.length?`<div class="panel"><h2>Équipements et prestations</h2><ul class="svc">${[...u.equip,...SVC].map(x=>`<li>${esc(x)}</li>`).join("")}</ul></div>`:""}
  </div><div class="stack">
   <div class="panel"><h2>Surfaces</h2>${kv(info)}</div>
   ${techKv?`<div class="panel"><h2>Caractéristiques techniques</h2>${techKv}</div>`:""}
   ${condKv||u.st==="dispo"||u.st==="projet"?`<div class="panel"><h2>Conditions</h2>${condKv}${s.acces?`<p class="note">Accès : ${esc(s.acces)}</p>`:""}
    <div class="acts">${u.st==="dispo"||u.st==="projet"?`<button class="btn pri" data-fiche="${u.id}">Fiche prospect</button>`:""}${u.url?ext(u.url,"Annonce"):""}</div></div>`:""}
   ${internesPanel(u)}
  </div></div>
  ${travauxPanel(u)}`; };

const koctets = n => n >= 1048576 ? (n/1048576).toFixed(1).replace(".", ",") + " Mo" : Math.max(1, Math.round(n/1024)) + " ko";
const docs = () => {
  if (!NOTICES || !NOTICES.length)
    return `<h1>Documentation technique</h1><p class="sub">Aucun document pour l’instant. Déposez les notices dans la bibliothèque « ${esc(CONFIG.bibliothequeDocs || "Documentation")} » de SharePoint ; un sous-dossier par thème.</p>`;
  const groupes = [...new Set(NOTICES.map(d => d.dossier))];
  return `<h1>Documentation technique</h1>
  <p class="sub">Notices et modes d’emploi. Touchez un document pour le lire.</p>
  ${groupes.map(g => `<div class="panel"><h2>${esc(g || "Divers")}</h2>
    ${NOTICES.filter(d => d.dossier === g).map(d => `<a class="trv doc" href="${esc(d.url)}" target="_blank" rel="noopener">
      <b>${esc(d.nom.replace(/\.[a-z0-9]+$/i, "").replace(/[_-]+/g, " "))}</b><em>${koctets(d.taille)}</em></a>`).join("")}
  </div>`).join("")}`; };

const search = () => `<h1>Rechercher une cellule</h1><p class="sub">Un prospect appelle : « Environ 400 m² avec des bureaux ? » Voici la réponse.</p>
  <div class="filters"><label>Parc<select id="fSite"><option value="">Tous les parcs</option>${SITES.filter(s=>s.units.length).map(s=>`<option value="${s.id}">${esc(s.nom)}</option>`).join("")}</select></label>
  <label>Type<select id="fType"><option value="">Tous</option><option value="E">Entrepôt</option><option value="B">Bureaux</option></select></label>
  <label>Min. m²<input id="fMin" type="number" inputmode="numeric" value="350" step="50"></label>
  <label>Max. m²<input id="fMax" type="number" inputmode="numeric" value="800" step="50"></label>
  ${pro()?"":`<div class="chips" id="fSt">${["dispo","projet","loue","nc"].map(k=>`<button class="chip" data-k="${k}" aria-pressed="${k==="dispo"}">${STATUS[k][0]}</button>`).join("")}</div>`}</div>
  <div class="panel" id="res"></div>`;
const runSearch = () => { if (!$("#fSite")) return;
  const si = $("#fSite").value, ty = $("#fType").value, mi = +$("#fMin").value || 0, ma = +$("#fMax").value || 1e9;
  const sts = pro() ? ["dispo","projet"] : [...document.querySelectorAll("#fSt .chip[aria-pressed=true]")].map(b=>b.dataset.k);
  const r = ALL.filter(u => u.m2 != null && (!si || u.site.id === si) && (!ty || u.t === ty) && (u.max || u.m2) >= mi && u.m2 <= ma && sts.includes(u.st)).sort((a,b)=>a.m2-b.m2);
  $("#res").innerHTML = `<p class="sub" style="padding:2px 4px 6px">${r.length} résultat${r.length>1?"s":""}</p>` +
    (r.length ? r.map(u=>urow(u,true)).join("") : `<p class="sub" style="padding:10px 4px">Aucune cellule ne correspond à ces critères.</p>`); };

const fiche = u => { const s = u.site, m = month(u), p = u.photos[0] || s.cover;
  const money = [u.bail, u.loyerAn!=null?"Loyer : "+eur(u.loyerAn)+" HT par an":null, u.supplement,
    u.charges?"Charges : "+u.charges:null, u.depot?"Dépôt de garantie : "+u.depot:null,
    u.taxe?"Taxe foncière : "+String(u.taxe).toLowerCase():null, u.park?u.park+" places de parking":null].filter(Boolean);
  const sp = split(u).length ? "Surfaces : "+split(u).map(([a,b])=>a+" "+b).join(" + ") : null;
  return `${p?img(p,"",s.nom):""}<div class="in">
  <div class="wm"><b>BUILDING</b><span>INTERNATIONAL</span></div>
  <div class="head"><div><h3>${esc((s.commune||"").toUpperCase())} – ${esc(s.nom)} – ${esc(u.b)} – ${surf(u)}</h3>
   <p style="color:#555;margin:4px 0 0">${esc(s.adresse || [s.commune,s.cp].filter(Boolean).join(" "))}</p></div>${m?`<div class="p">${eur(m)} HT par mois</div>`:""}</div>
  <div class="cols"><div><h4>Conditions financières et juridiques</h4>
   ${(money.length?money:["Bail commercial","Loyer et conditions : nous consulter"]).map(x=>`<p>${esc(x)}</p>`).join("")}
   ${sp?`<p>${esc(sp)}</p>`:""}${u.repartition?`<p>${esc(u.repartition)}</p>`:""}</div>
  <div><h4>Équipements et prestations</h4>${[...u.equip,...SVC].map(x=>`<p>${esc(x)}</p>`).join("")}</div></div>
  ${s.acces?`<p style="margin-top:12px">${esc(s.acces)}</p>`:""}
  <p style="margin-top:12px">Contact : ${esc(CONFIG.contact)}</p>
  <div class="acts"><button class="btn pri" id="fCopy">Copier le texte</button><button class="btn" id="fClose">Fermer</button></div>
  <p style="color:#777;font-size:12.5px;margin-top:10px">Établie automatiquement à partir des données de la cellule.</p></div>`; };

const state = (title, body, btn) => `<div class="state"><h2>${title}</h2><p class="sub">${body}</p>${btn||""}</div>`;

/* ---------- envoi de la fiche produit ---------- */
/* On prépare le fichier dès l'ouverture de la cellule : le partage doit partir
   immédiatement après le clic, sinon le téléphone le refuse. */
const prepare = f => { if (!f || f.ext || f.blob || f.wait || f.size > 8e6) return;
  f.wait = SP.ficheBlob(f).then(b => { f.blob = b; }).catch(() => {}).finally(() => { f.wait = null; }); };

async function envoyer(u, btn) {
  const f = ficheOf(u); if (!f || f.ext) return;
  const lab = btn.textContent;
  btn.disabled = true; btn.textContent = "Préparation…";
  try {
    if (f.wait) await f.wait;
    const blob = f.blob || (f.blob = await SP.ficheBlob(f));
    const file = new File([blob], f.name, { type: blob.type || "application/pdf" });
    const titre = `${u.site.nom} – ${u.b}${u.m2 ? " – " + fr(u.m2) + " m²" : ""}`;
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      await navigator.share({ files: [file], title: titre, text: titre });
    } else {
      const url = URL.createObjectURL(blob), a = document.createElement("a");
      a.href = url; a.download = f.name; document.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);
      toast("Fiche téléchargée");
    }
  } catch (e) {
    if (!e || e.name !== "AbortError") toast("Fiche indisponible pour le moment");
  } finally { btn.disabled = false; btn.textContent = lab; }
}

/* ---------- navigation ---------- */
let route = location.hash.slice(1), ready = false;
const nav = h => { route = h; try { history.pushState(null,"",h?"#"+h:location.pathname+location.search); } catch(e){} render(); };
function render() {
  cacher();
  $("#ov").classList.remove("on");
  if (!ready) return;
  const h = route; let r = "home", html;
  const s = SITES.find(x => x.id === h), u = ALL.find(x => x.id === h);
  if (h === "recherche") { r = "recherche"; html = search(); }
  else if (h === "documentation" && !pro()) { r = "documentation"; html = docs(); }
  else if (s) html = site(s);
  else if (u) { html = unit(u); prepare(ficheOf(u)); }
  else html = home();
  app.innerHTML = html;
  for (const a of document.querySelectorAll("[data-r]")) a.setAttribute("aria-current", a.dataset.r === r ? "page" : "false");
  const st = $("#strip");
  if (st) st.addEventListener("scroll", () => { const i = Math.round(st.scrollLeft/st.clientWidth), c = $("#gcount"); if (c) c.textContent = `${i+1} / ${st.children.length}`; }, { passive:true });
  if (r === "recherche") runSearch();
  window.scrollTo(0,0);
}
addEventListener("hashchange", () => { route = location.hash.slice(1); render(); });
addEventListener("popstate", () => { route = location.hash.slice(1); render(); });
document.addEventListener("click", e => { const a = e.target.closest('a[href^="#"]'); if (!a) return; e.preventDefault(); nav(a.getAttribute("href").slice(1)); });
app.addEventListener("input", () => runSearch());
app.addEventListener("click", e => {
  const c = e.target.closest("[data-go]"); if (c) { nav(c.dataset.go); return; }
  const g = e.target.closest("[data-g]"); if (g) { const st = $("#strip"); st.scrollBy({ left: st.clientWidth * +g.dataset.g, behavior:"smooth" }); return; }
  const ch = e.target.closest("#fSt .chip"); if (ch) { ch.setAttribute("aria-pressed", ch.getAttribute("aria-pressed") !== "true"); runSearch(); return; }
  const sd = e.target.closest("[data-send]"); if (sd) { envoyer(ALL.find(x => x.id === sd.dataset.send), sd); return; }
  const cd = e.target.closest(".codeb");
  if (cd) { const box = cd.closest("[data-code]"), aan = box.classList.contains("on");
    cacher();
    if (!aan) { box.classList.add("on");
      for (const v of box.querySelectorAll(".codev")) v.textContent = v.dataset.v;
      cd.textContent = "Masquer";
      SECRET.t = setTimeout(cacher, 30000); }
    return; }
  const f = e.target.closest("[data-fiche]"); if (f) { $("#sheet").innerHTML = fiche(ALL.find(x => x.id === f.dataset.fiche)); $("#ov").classList.add("on"); }
});
app.addEventListener("keydown", e => { const c = e.target.closest("[data-go]"); if (c && (e.key === "Enter" || e.key === " ")) { e.preventDefault(); nav(c.dataset.go); } });
document.addEventListener("keydown", e => { const st = $("#strip"); if (!st || $("#ov").classList.contains("on") || /INPUT|SELECT/.test(document.activeElement.tagName)) return;
  if (e.key === "ArrowRight" || e.key === "ArrowLeft") st.scrollBy({ left: st.clientWidth * (e.key === "ArrowRight" ? 1 : -1), behavior:"smooth" }); });
$("#ov").addEventListener("click", e => { if (e.target.id === "ov" || e.target.id === "fClose") $("#ov").classList.remove("on");
  if (e.target.id === "fCopy") { const t = $("#sheet .in").innerText.replace(/Copier le texte[\s\S]*$/,"").trim();
    navigator.clipboard?.writeText(t).then(()=>toast("Texte copié"), ()=>toast("Copie impossible ici")); } });
const setMode = m => { mode = m; document.body.classList.toggle("pro", m === "pro"); $("#mInt").setAttribute("aria-pressed", m === "int"); $("#mPro").setAttribute("aria-pressed", m === "pro"); if (m === "pro" && route === "documentation") { location.hash = ""; return; } render(); };
$("#mInt").onclick = () => setMode("int");
$("#mPro").onclick = () => { setMode("pro"); toast("Affichage prospect : offres disponibles uniquement"); };

/* ---------- démarrage ---------- */
const acct = $("#acct");
const setAcct = (on, label) => { acct.classList.toggle("on", !!on); acct.querySelector("span").textContent = label; };
async function start(data) { build(data); ready = true; render(); }

async function boot() {
  if (!SP.configured()) {
    setAcct(false, "Hors ligne");
    app.innerHTML = state("Configuration à compléter",
      "L’enregistrement de l’application dans Microsoft Entra n’est pas encore fait. Complétez <code>clientId</code> et <code>tenantId</code> dans <code>config.js</code>.");
    return;
  }
  const a = await SP.init().catch(() => null);
  if (!a) { signedOut(); return; }
  await loadSP();
}
function signedOut() {
  setAcct(false, "Se connecter");
  app.innerHTML = state("Connexion requise",
    "Les données sont dans SharePoint. Connectez-vous avec votre compte Microsoft professionnel.",
    `<div class="acts" style="justify-content:center"><button class="btn pri" id="go">Se connecter avec Microsoft</button></div>`);
  const b = $("#go"); if (b) b.onclick = () => doLogin();
}
async function doLogin() {
  try { await SP.login(); await loadSP(); }
  catch (e) { toast("Connexion annulée ou refusée"); }
}
async function loadSP() {
  const u = SP.user();
  setAcct(true, (u && (u.name || u.username)) ? String(u.name || u.username).split(" ")[0] : "Connecté");
  app.innerHTML = state("Chargement des données…","Lecture des listes SharePoint.");
  try {
    const [data, idx, trv, intr, doc] = await Promise.all([SP.load(), SP.fiches(), SP.travaux(), SP.internes(), SP.notices()]);
  NOTICES = doc;
    INTERNES = intr;
    FICHES = idx || {};
    if (trv) { trv.par = {}; for (const t of trv.rows) (trv.par[nkey(t.cellule)] ||= []).push(t); }
    TRAVAUX = trv;
    await start(data);
  }
  catch (e) {
    const msg = e.status === 403 ? "Votre compte n’a pas accès à ce site SharePoint, ou l’autorisation de lecture n’a pas encore été accordée par un administrateur."
      : e.status === 404 ? "Le site SharePoint est introuvable. Vérifiez <code>sharepointHost</code> et <code>sharepointPath</code> dans <code>config.js</code>."
      : e.message === "liste-introuvable" ? "Les listes n’ont pas été trouvées. " + esc(e.detail || "")
      : e.message === "reconnexion" ? "Votre session Microsoft a expiré. Reconnexion en cours…"
      : "Erreur de lecture : " + esc(e.message);
    app.innerHTML = state("Données non chargées", msg,
      `<div class="acts" style="justify-content:center"><button class="btn pri" id="again">Réessayer</button></div>`);
    const b = $("#again"); if (b) b.onclick = () => loadSP();
  }
}
acct.onclick = async () => {
  if (!SP.configured()) { toast("Configuration Entra à compléter"); return; }
  if (SP.user()) { await SP.logout(); location.reload(); } else doLogin();
};
boot();
}
