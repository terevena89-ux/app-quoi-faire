// =========================================================
// Films : date de sortie, affiche et réalisateur, trouvés en ligne.
// Wikipédia (fr, puis en pour l'affiche) + Wikidata : gratuits, sans compte ni clé.
// Même méthode que app-mediatheque/sources.js, en plus strict (titre identique obligatoire) :
// ici personne ne choisit dans une liste, donc plutôt rien qu'un mauvais film.
// =========================================================

async function lireJSON(url) {
  const rep = await fetch(url, { signal: AbortSignal.timeout(8000) });
  if (!rep.ok) throw new Error("réponse " + rep.status);
  return rep.json();
}
// « Spider-Man : Homecoming » = « spider man homecoming »
export const titreNu = t => { const s = String(t || "").toLowerCase().trim(); return s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, " ").trim() || s; }; // titre non latin : gardé tel quel

const wiki = (langue, p) => lireJSON(`https://${langue}.wikipedia.org/w/api.php?` + new URLSearchParams({ action: "query", format: "json", origin: "*", redirects: "1", ...p }));
const entites = (ids, props) => lireJSON("https://www.wikidata.org/w/api.php?" + new URLSearchParams({ action: "wbgetentities", format: "json", origin: "*", ids: ids.join("|"), props, languages: "fr|en" })).then(j => j.entities || {});
const enHauteur = th => th && th.height >= th.width * 1.15 ? th.source : "";

// Précision Wikidata : 11 = jour, 10 = mois, 9 = année
function enDate(v) {
  const m = /^\+?(\d{4})-(\d{2})-(\d{2})/.exec(v.time);
  if (!m) return "";
  return v.precision >= 11 ? `${m[1]}-${m[2]}-${m[3]}` : v.precision === 10 ? `${m[1]}-${m[2]}` : m[1];
}
// Lieu de sortie (P291) : France, sinon un voisin qui sort les films la même semaine (Belgique, Suisse, Italie).
// Sinon la 2e date : la toute première est souvent une avant-première (Los Angeles…).
const PAYS = ["Q142", "Q31", "Q39", "Q38"];
function sortieDe(entite) {
  const dates = (entite?.claims?.P577 || []).map(c => ({
    d: c.mainsnak?.datavalue?.value?.time ? enDate(c.mainsnak.datavalue.value) : "",
    lieux: (c.qualifiers?.P291 || []).map(x => x.datavalue?.value?.id)
  })).filter(x => x.d).sort((a, b) => a.d.localeCompare(b.d));
  const chez = PAYS.map(p => dates.find(x => x.lieux.includes(p))).find(Boolean);
  const proche = dates[1] && dates[1].d.slice(0, 4) === dates[0].d.slice(0, 4) ? dates[1] : dates[0];
  return { date: (chez || proche || {}).d || "", premiere: dates[0]?.d || "" };
}

// → { sortie: "2027-02-10" | "2027-02" | "2027" | "", annee, createur, image } ; {} si le film n'est pas trouvé.
// Lève une erreur si le réseau ne répond pas (à distinguer de « pas trouvé »).
export async function infosFilm(titre, annee) {
  const r = await wiki("fr", { generator: "search", gsrsearch: `${titre} ${annee || ""} film`, gsrlimit: "8",
    prop: "pageimages|description|langlinks|pageprops", piprop: "thumbnail", pithumbsize: "500", pilicense: "any", lllang: "en", lllimit: "max", ppprop: "wikibase_item" });
  const cible = titreNu(titre);
  const pages = Object.values(r.query?.pages || {}).filter(p => p.pageprops?.wikibase_item && /film/i.test(p.description || "")
    && !/personnage|série de films|franchise/i.test(p.description) && titreNu(p.title.replace(/\s*\([^)]*\)\s*$/, "")) === cible);
  if (!pages.length) return {};
  const ents = await entites(pages.map(p => p.pageprops.wikibase_item), "claims");
  // plusieurs films du même nom : l'année la plus proche ; sans année, le plus récent
  const choix = pages.map(p => {
    const e = ents[p.pageprops.wikibase_item], s = sortieDe(e), an = +s.premiere.slice(0, 4) || null;
    return { p, e, s, an, ecart: annee ? (an ? Math.abs(an - annee) : 1) : -(an || 0) };
  }).sort((a, b) => a.ecart - b.ecart)[0];
  if (annee && choix.ecart > 1) return {};
  const out = { sortie: choix.s.date, annee: choix.an, createur: "", image: "" };
  const reals = (choix.e?.claims?.P57 || []).map(c => c.mainsnak?.datavalue?.value?.id).filter(Boolean).slice(0, 2);
  // affiche et réalisateur : facultatifs, un échec ne doit pas faire perdre la date
  await Promise.all([
    reals.length && entites(reals, "labels").then(l => { out.createur = reals.map(i => l[i]?.labels?.fr?.value || l[i]?.labels?.en?.value).filter(Boolean).join(", "); }).catch(() => {}),
    (async () => {
      const en = choix.p.langlinks?.[0]?.["*"];
      if (en) {
        const j = await wiki("en", { titles: en, prop: "pageimages", piprop: "thumbnail", pithumbsize: "500", pilicense: "any" });
        out.image = enHauteur(Object.values(j.query?.pages || {})[0]?.thumbnail);
      }
      if (!out.image) out.image = enHauteur(choix.p.thumbnail);
    })().catch(() => { out.image = enHauteur(choix.p.thumbnail); })
  ]);
  return out;
}
