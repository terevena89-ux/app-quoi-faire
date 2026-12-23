// =========================================================
// Quoi faire ? — le « cerveau » de l'appli (version Firebase).
// L'interface est reprise de l'ancienne version Apps Script ;
// seuls l'enregistrement des données et l'Excel ont changé.
// Plan du fichier :
//   1. Réglages de base et listes de valeurs
//   2. Stockage (Firebase) et lecteur de liens (mini Apps Script)
//   3. Utilitaires
//   4. Idées, événements, calendrier, adresses, Radar, notes (affichage)
//   5. Formulaires
//   6. Apparence, Excel (export / import)
//   7. Clics et démarrage
// =========================================================

import { initializeApp } from "https://www.gstatic.com/firebasejs/12.4.0/firebase-app.js";
import {
  getAuth, GoogleAuthProvider, signInWithPopup,
  onAuthStateChanged, signOut
} from "https://www.gstatic.com/firebasejs/12.4.0/firebase-auth.js";
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager,
  collection, doc, onSnapshot, setDoc, updateDoc, deleteDoc, writeBatch, terminate, clearIndexedDbPersistence,
  query, where, getDocs, getDocsFromServer, serverTimestamp
} from "https://www.gstatic.com/firebasejs/12.4.0/firebase-firestore.js";
import { firebaseConfig } from "./firebase-config.js";
import { chargerExcelJS, ajouterFeuille, telechargerClasseur, lireClasseur } from "./excel-style.js";
import { infosFilm, titreNu } from "./films.js";

/* ---------- 1. Réglages de base ---------- */

const VERSION = "v1.9.1";
const NOM_APPLI = "app-quoi-faire"; // dossier dans Firestore et nom des fichiers Excel

// Adresse du mini Apps Script « lecteur de liens » (celle qui finit par /exec).
// Vide = pas encore branché : on peut quand même tout remplir à la main.
const LECTEUR_URL = "https://script.google.com/macros/s/AKfycbw7TcvRAan2cbuHaLLqGOlq__GZe64IXZ-XdpRL964U3CkReaUkn-D4fdnrMiwIVoDh/exec";

// Les colonnes de chaque tableau : clé dans l'appli <-> en-tête dans Excel.
// Ce sont les mêmes en-têtes que l'ancien Google Sheet, pour pouvoir le réimporter.
const IDEES = {
  nom: "Idées", arr: "idees",
  // groupe : sous-catégorie (ex. « Balade dans Paris ») ; au tirage, un groupe compte pour une seule idée
  keys: ["id", "nom", "cat", "avec", "duree", "lieu", "ie", "budget", "energie", "derniere", "notes", "epingle", "groupe"],
  headers: ["ID", "Activité", "Catégorie", "Avec qui", "Durée", "Lieu", "Intérieur/Extérieur", "Budget", "Énergie", "Dernière fois", "Notes", "Épinglée", "Groupe"]
};
const EVTS = {
  nom: "Événements", arr: "evts",
  // niveau : prix de 0 à 3 (Gratuit, €, €€, €€€), déduit du prix en euros s'il est vide
  // heure : pour un événement réservé (« 20:00 »), facultative
  // lieu : le NOM du lieu (« Musée de la Marine ») ; adresse : la rue et la ville, à part
  // billets : ouverture de la billetterie (concerts) ; jours : jours choisis d'un festival (« 2027-07-03, 2027-07-04 »)
  keys: ["id", "titre", "type", "lieu", "zone", "debut", "fin", "prix", "lien", "image", "desc", "avec", "statut", "ajoute", "niveau", "heure", "adresse", "billets", "jours"],
  headers: ["ID", "Titre", "Type", "Lieu", "Zone", "Début", "Fin", "Prix", "Lien", "Image", "Description", "Avec qui", "Statut", "Ajouté le", "Niveau de prix", "Heure", "Adresse", "Billetterie", "Jours choisis"]
};
// Films : la fiche (titre, affiche, vu ou pas) vit dans Médiathèque (S.medias) ; ici, seulement ce que
// Médiathèque ne garde pas (elle efface les champs qu'elle ne connaît pas). Même id des deux côtés.
// sortie : « 2027-02-10 », « 2027-02 » ou « 2027 » ; salle : « non » = plus en salle ; hors Excel :
// manuel (date fixée par moi), cherche (dernière recherche en ligne), qf (ajouté depuis ici), desc
const FILMS = {
  nom: "Films", arr: "films",
  keys: ["id", "titre", "sortie", "salle", "lien", "ajoute"],
  headers: ["ID", "Titre", "Sortie", "En salle", "Lien", "Ajouté le"]
};
// Radar : les sites des lieux à surveiller
const SOURCES = {
  nom: "Sources", arr: "sources",
  keys: ["id", "nom", "lien", "cat", "notes"],
  headers: ["ID", "Nom", "Lien", "Catégorie", "Notes"]
};
// Adresses : restos, bars, musées… à tester ou adorés, avec leur position pour la carte
const ADRESSES = {
  nom: "Adresses", arr: "adresses",
  keys: ["id", "nom", "cat", "style", "adresse", "ville", "prix", "statut", "lien", "lat", "lng", "notes", "epingle", "ajoute"],
  headers: ["ID", "Nom", "Catégorie", "Style", "Adresse", "Ville", "Prix", "Statut", "Lien", "Latitude", "Longitude", "Notes", "Épinglée", "Ajouté le"]
};
const TABLES = [IDEES, EVTS, FILMS, ADRESSES, SOURCES];
const DATE_KEYS = ["derniere", "debut", "fin", "ajoute", "billets"];

const LISTES = {
  avec: ["Solo", "Couple", "Amis"],
  cat: ["Culture", "Sortie", "Sport", "Cuisine", "Créatif", "Apprendre", "Détente", "Maison", "Nature", "Jeux", "Projets"],
  duree: ["Soirée", "Demi-journée", "Journée"],
  lieu: ["Maison", "Paris", "IDF", "Hors IDF"],
  ie: ["Intérieur", "Extérieur", "Les deux"],
  budget: ["Gratuit", "€", "€€", "€€€"],
  energie: ["Chill", "Moyen", "Actif"],
  type: ["Expo", "Théâtre", "Concert / Festival", "Visite", "Atelier", "Autre"], // les films (« Ciné ») sont à part
  zone: ["Paris", "IDF", "Hors IDF"],
  statut: ["À voir", "Réservé", "Fait", "Pas intéressé"],
  srcCat: ["Salles de concert", "Sites d’info", "Salles de spectacle", "Ciné", "Musées"],
  adrCat: ["Restau", "Bar", "Café", "Musée", "Lieu à visiter", "Boutique", "Activité"],
  adrStatut: ["À tester", "Adoré"]
};

// Mode démo (adresse se terminant par ?demo) : données gardées dans ce navigateur
// seulement, sans connexion. Sert à tester l'appli sans compte.
const MODE_DEMO = new URLSearchParams(location.search).has("demo");

// Lien reçu via le menu « Partager » d'Android : il arrive dans url, text ou title selon l'appli d'origine.
let SHARED = MODE_DEMO ? "" : (() => {
  const p = new URLSearchParams(location.search);
  const s = [p.get("url"), p.get("text"), p.get("title")].filter(Boolean).join(" ");
  // Recharger l'appli ne doit pas rajouter le même lien une deuxième fois.
  if (s) history.replaceState(null, "", location.pathname);
  return s;
})();

const S = {
  idees: [], evts: [], sources: [], adresses: [], films: [], medias: [], notes: "", ameliorations: "", L: LISTES, tab: "idees", picks: [],
  pret: false, compte: "",
  // filtres communs au tirage et à la liste d'idées
  f: { avec: "Couple", duree: "Soirée", ou: "Peu importe", meteo: "Peu importe", budget: "Tout" },
  mode: "tirage", q: "", tri: "cat", filt: false, lf: { cat: "Toutes", pin: "Toutes" }, open: {},
  ef: { zone: "Tout", prix: "Tout" }, archive: false, later: false,
  af: { statut: "Tous", cat: "Toutes", prix: "Tout" }, aview: "Liste",
  // tableau des adresses : tri par colonne et filtres à plusieurs choix (flèches ▾ des en-têtes)
  atri: { k: "nom", s: 1 }, acol: { cat: [], style: [], prix: [], statut: [] },
  // À venir : ecat = onglet (Expos, Théâtre…), cal = calendrier ouvert ; calMode : Semaine / Mois
  fopen: {}, // filtres dépliés, par onglet
  addOpen: {}, // cadre « Ajouter » déplié, par onglet
  ecat: "Expos", cal: false, calMode: "Mois", calWeek: "", calMonth: "", calDay: "",
  // vues ouvertes au démarrage, choisies dans Paramètres (synchronisées entre appareils)
  reglages: { vueIdees: "tirage", vueEvts: "Liste" }
};
const REG_DEFAUT = { vueIdees: "tirage", vueEvts: "Liste" };
const MO = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."];

/* ---------- 2. Stockage : Firebase ---------- */
// Rangement dans Firestore :
//   users/{mon uid}/app-quoi-faire/donnees            -> { notes }
//   users/{mon uid}/app-quoi-faire/donnees/idees/{id} -> une idée par document (pareil pour evts, sources, adresses)
// Un document par élément : deux appareils qui modifient deux idées différentes ne se gênent pas.
// Si les deux modifient la même : la dernière modification gagne.

let db = null, auth = null, uid = null, arrets = [];
const coll = arr => collection(db, "users", uid, NOM_APPLI, "donnees", arr);
const refDonnees = () => doc(db, "users", uid, NOM_APPLI, "donnees");
const collMedias = () => collection(db, "users", uid, "app-mediatheque", "donnees", "medias");

// Le refus du serveur arrive plus tard (on n'attend pas le réseau) : on nomme la fiche concernée.
function erreurEcriture(err, nom) {
  console.error(err);
  toast("Échec de l’enregistrement" + (nom ? " : " + nom : ""));
}
// On n'attend pas la réponse du serveur : hors ligne, Firestore garde l'écriture
// en attente et l'envoie tout seul au retour du réseau.
function ecrire(arr, o) {
  if (MODE_DEMO) return sauverDemo();
  const propre = {};
  Object.keys(o).forEach(k => { if (o[k] !== undefined && k !== "st") propre[k] = o[k]; });
  setDoc(doc(coll(arr), String(o.id)), propre).catch(e => erreurEcriture(e, o.nom || o.titre));
}
// Action sur un seul champ (épingler, statut, « fait ») : on n'écrit que ce champ, pour ne pas
// écraser une modification faite entre-temps sur un autre appareil.
function ecrireChamps(arr, o, champs) {
  if (MODE_DEMO) return sauverDemo();
  updateDoc(doc(coll(arr), String(o.id)), champs).catch(e => erreurEcriture(e, o.nom || o.titre));
}
function effacer(arr, id) {
  if (MODE_DEMO) return sauverDemo();
  deleteDoc(doc(coll(arr), String(id))).catch(erreurEcriture);
}

// Plusieurs écritures liées (films : ici ET dans Médiathèque), tout ou rien par paquet de 400.
// ops : [action, tableau, id, données], action = set (tout le document) / maj (ces champs) / del
function lot(ops) {
  ops.forEach(([act, arr, id, d]) => {
    const i = S[arr].findIndex(x => x.id === id);
    if (act === "del") { if (i >= 0) S[arr].splice(i, 1); }
    else if (act === "maj") { if (i >= 0) S[arr][i] = { ...S[arr][i], ...d }; }
    else if (i >= 0) S[arr][i] = { ...d, id };
    else S[arr].push({ ...d, id });
  });
  if (MODE_DEMO) { sauverMediasDemo(); sauverDemo(); return Promise.resolve(); }
  const envois = [];
  for (let k = 0; k < ops.length; k += 400) {
    const b = writeBatch(db);
    ops.slice(k, k + 400).forEach(([act, arr, id, d]) => {
      const ref = arr === "medias" ? doc(collMedias(), id) : doc(coll(arr), id);
      if (act === "del") return b.delete(ref);
      let o = { ...d };
      if (arr === "medias") { delete o.id; o.maj = serverTimestamp(); } // même format que Médiathèque
      else if (act === "set") o.id = id;
      act === "set" ? b.set(ref, o) : b.update(ref, o);
    });
    envois.push(b.commit());
  }
  return Promise.all(envois);
}

// Démo : les films viennent de la démo de Médiathèque (même navigateur)
function lireMediasDemo() {
  try { return (JSON.parse(localStorage.getItem("mediatheque-demo")) || {}).medias || []; } catch (e) { return []; }
}
function sauverMediasDemo() {
  try {
    const d = JSON.parse(localStorage.getItem("mediatheque-demo")) || {};
    d.medias = (d.medias || []).filter(m => m.type !== "film").concat(S.medias);
    localStorage.setItem("mediatheque-demo", JSON.stringify(d));
  } catch (e) { /* stockage plein ou bloqué */ }
}

// Mode démo : tout l'état est recopié dans le navigateur, juste après chaque modification
let demoT = null;
function sauverDemo() {
  clearTimeout(demoT);
  demoT = setTimeout(() => {
    const d = { idees: S.idees, evts: S.evts, sources: S.sources, adresses: S.adresses, films: S.films, notes: S.notes, ameliorations: S.ameliorations, reglages: S.reglages };
    try { localStorage.setItem("qf-demo", JSON.stringify(d)); } catch (e) { /* stockage plein ou bloqué */ }
  }, 0);
}
function demarrerDemo() {
  let d = {};
  try { d = JSON.parse(localStorage.getItem("qf-demo")) || {}; } catch (e) { /* rien de gardé */ }
  ["idees", "evts", "sources", "adresses", "films"].forEach(arr => { S[arr] = Array.isArray(d[arr]) ? d[arr] : []; });
  S.evts = S.evts.map(normEvt);
  S.medias = lireMediasDemo().filter(m => m.type === "film");
  S.notes = String(d.notes || "");
  S.ameliorations = String(d.ameliorations || "");
  S.reglages = Object.assign({}, REG_DEFAUT, d.reglages);
  uid = "demo";
  S.compte = "Mode démo (données sur cet appareil seulement)";
  majSynchro();
  demarrerAffichage();
  ranger();
}

function newId() {
  try { return crypto.randomUUID().slice(0, 8); } catch (e) { return Math.random().toString(16).slice(2, 10); }
}
// Un identifiant de document ne peut pas contenir « / »
const idPropre = id => String(id == null ? "" : id).trim().replace(/\//g, "-").replace(/^\.+$/, "");

// Enregistre un élément : on garde toutes les colonnes du tableau (vides si besoin)
// et la date de création « cree », qui sert à garder l'ordre d'ajout.
function upsert(T, o) {
  if (!o.id) o.id = newId();
  const out = {};
  T.keys.forEach(k => { out[k] = o[k] === undefined || o[k] === null ? "" : o[k]; });
  if (out.lien) out.lien = lienSur(out.lien);
  if (out.image) out.image = lienSur(out.image);
  out.cree = o.cree || Date.now();
  ecrire(T.arr, out);
  return out;
}

// Prix en euros -> niveau 0 à 3 : gratuit, jusqu'à 15 €, jusqu'à 40 €, au-delà.
function niveauPrix(prix) {
  const s = String(prix == null ? "" : prix).toLowerCase();
  if (/gratuit|libre|free/.test(s)) return "Gratuit";
  const m = s.replace(",", ".").match(/[0-9]+([.][0-9]+)?/);
  if (!m) return "";
  const n = +m[0];
  return n === 0 ? "Gratuit" : n <= 15 ? "€" : n <= 40 ? "€€" : "€€€";
}

// « 12 rue Oberkampf, 75011 Paris » -> « Paris 11e » ; hors Paris, le nom de la ville.
function villeDe(adr) {
  const s = String(adr || "");
  let m = s.match(/\b75(0\d\d|116)\b/);
  if (m) {
    const n = m[1] === "116" ? 16 : +m[1];
    return n >= 1 && n <= 20 ? "Paris " + (n === 1 ? "1er" : n + "e") : "Paris";
  }
  m = s.match(/\b\d{5}\s+([^,]+)/);
  if (m) return m[1].trim();
  return /\bparis\b/i.test(s) ? "Paris" : "";
}

// Le mini Apps Script qui lit les pages web (le navigateur n'a pas le droit de le faire lui-même).
// Il ne reçoit que le lien ou le texte à lire, jamais tes données.
async function lecteur(action, params) {
  if (!LECTEUR_URL) throw new Error("lecteur de liens pas encore branché");
  if (!navigator.onLine) throw new Error("pas de réseau");
  // Envoi en « texte simple » : c'est ce qu'Apps Script accepte depuis une autre adresse.
  // 20 s max (réseau très lent : le bouton restait sur « Lecture… ») ; page d'erreur Google = message clair
  let rep, r;
  try {
    rep = await fetch(LECTEUR_URL, { method: "POST", body: JSON.stringify(Object.assign({ action }, params)), signal: AbortSignal.timeout(20000) });
  } catch (e) { throw new Error(e.name === "TimeoutError" ? "le lecteur de liens met trop de temps à répondre" : "le lecteur de liens est injoignable"); }
  try { r = rep.ok ? await rep.json() : null; } catch (e) { r = null; }
  if (!r) throw new Error("le lecteur de liens ne répond pas");
  if (!r.ok) throw new Error(r.erreur || "lecture impossible");
  return r.data;
}

// Les mêmes noms de fonctions que l'ancien serveur Apps Script :
// l'interface les appelle avec call('saveIdee', …) comme avant.
const API = {
  saveIdee: o => upsert(IDEES, o),
  deleteIdee: id => effacer("idees", id),
  saveEvt: o => {
    if (!o.statut) o.statut = "À voir";
    // pas de sansFinInventee ici : une fin saisie à la main doit rester (fait au retour du lecteur)
    separerLieu(o);
    if (!o.ajoute) o.ajoute = today();
    if (!o.niveau) o.niveau = niveauPrix(o.prix);
    return upsert(EVTS, o);
  },
  deleteEvt: id => effacer("evts", id),
  saveSource: o => upsert(SOURCES, o),
  deleteSource: id => effacer("sources", id),
  // Enregistrée tout de suite ; sans position connue, le lecteur de liens la place ensuite
  // sur la carte, en arrière-plan (avant, fermer l'appli pendant ce temps perdait la fiche).
  saveAdresse: o => {
    if (!o.statut) o.statut = "À tester";
    if (!o.ajoute) o.ajoute = today();
    if (!o.ville) o.ville = villeDe(o.adresse);
    const out = upsert(ADRESSES, o);
    if ((out.lat === "" || out.lat == null) && out.adresse) placerAdresse(out);
    return out;
  },
  deleteAdresse: id => effacer("adresses", id),
  saveNotes: txt => {
    if (MODE_DEMO) { sauverDemo(); return true; }
    setDoc(refDonnees(), { notes: String(txt || "").slice(0, 500000) }, { merge: true }).catch(erreurEcriture);
    return true;
  },
  extractEvent: url => lecteur("event", { url }).then(normEvt),
  parseEventText: (texte, type, titre) => lecteur("texte", { texte, type, titre }),
  extractPlace: url => lecteur("place", { url })
};
async function placerAdresse(a) {
  try {
    const g = await lecteur("geocode", { adresse: a.adresse });
    const ici = S.adresses.find(x => x.id === a.id) || a;
    if (!g || ici.adresse !== a.adresse) return; // adresse changée entre-temps
    ici.lat = g.lat; ici.lng = g.lng;
    ecrireChamps("adresses", ici, { lat: g.lat, lng: g.lng });
    if (S.tab === "adresses" && S.aview === "Carte") render();
  } catch (e) { /* hors ligne ou pas branché : reste sans position */ }
}
// Paramètres › Améliorations : bloc-notes de mes idées d'amélioration de l'appli (module notes-idees.js).
// Champ séparé de « notes » (l'onglet Notes en vrac) ; synchronisé, dans le même document.
function sauverAmeliorations(texte) {
  S.ameliorations = texte;
  if (MODE_DEMO) return sauverDemo();
  setDoc(refDonnees(), { ameliorations: texte }, { merge: true }).catch(erreurEcriture);
}
function sauverReglages() {
  if (MODE_DEMO) return sauverDemo();
  setDoc(refDonnees(), { reglages: S.reglages }, { merge: true }).catch(erreurEcriture);
}

// Film : le lecteur de liens met une fin « au hasard » à +1 mois. On ne la garde pas :
// un film n'a pas de date de fin connue (le calendrier l'affiche quand même sur 1 mois).
// « Spectacle » s'appelle « Théâtre » depuis la v1.9.0 (le lecteur de liens et les vieux Excel disent encore Spectacle)
const normEvt = o => o && o.type === "Spectacle" ? { ...o, type: "Théâtre" } : o;
function sansFinInventee(o) {
  if (o.type === "Ciné" && o.debut && o.fin === plusUnMois(o.debut)) o.fin = "";
  return o;
}

function call(fn, ...args) {
  return Promise.resolve().then(() => API[fn](...args))
    .catch(e => { const m = String(e && e.message || e); toast(m.charAt(0).toUpperCase() + m.slice(1)); throw e; });
}

// Transforme en texte toujours dans le même ordre (Firestore peut renvoyer
// les champs dans un autre ordre) : sert à voir si quelque chose a vraiment changé.
const enTexte = v => JSON.stringify(v, (k, x) =>
  x && typeof x === "object" && !Array.isArray(x) ? Object.fromEntries(Object.entries(x).sort()) : x);
const parCree = (a, b) => (a.cree || 0) - (b.cree || 0);

// Indicateur de synchro : synchronisé / en attente d'envoi / hors ligne
const enAttente = {};
function majSynchro(cle, meta) {
  if (cle) enAttente[cle] = !!(meta && meta.hasPendingWrites);
  const el = $("#sync");
  if (!el || !uid) { if (el) el.hidden = true; return; }
  const etat = !navigator.onLine ? "horsligne" : Object.values(enAttente).some(Boolean) ? "attente" : "ok";
  const txt = { ok: "synchro", attente: "en attente", horsligne: "hors ligne" }[etat];
  el.className = "sync " + etat;
  el.title = { ok: "Tout est enregistré en ligne", attente: "Modifications pas encore envoyées", horsligne: "Hors ligne : tout est gardé sur l’appareil" }[etat];
  el.innerHTML = ICON["nuage_" + etat] + txt;
  el.hidden = false;
}
window.addEventListener("online", () => majSynchro());
window.addEventListener("offline", () => majSynchro());

// Un changement venu d'un autre appareil pendant que je tape : on attend que j'aie fini.
let renduEnAttente = false;
function rerendre() {
  if (!S.pret) return;
  const a = document.activeElement;
  if (a && a.closest && a.closest("#main") && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName)) { renduEnAttente = true; return; }
  render();
}
document.addEventListener("focusout", () => { if (renduEnAttente) setTimeout(() => { renduEnAttente = false; rerendre(); }, 50); });

const serveur = {}; // tableau -> true quand sa dernière lecture vient bien du serveur (pas de la copie locale)
function ecouter() {
  const attendus = new Set(["idees", "evts", "sources", "adresses", "donnees"]);
  const premier = cle => { if (attendus.delete(cle) && !attendus.size) demarrerAffichage(); };
  // « films » n'est pas dans « attendus » : l'appli s'ouvre sans l'attendre
  ["idees", "evts", "sources", "adresses", "films"].forEach(arr => {
    arrets.push(onSnapshot(coll(arr), { includeMetadataChanges: true }, snap => {
      majSynchro(arr, snap.metadata);
      serveur[arr] = !snap.metadata.fromCache;
      let recu = snap.docs.map(d => d.data()).sort(parCree);
      if (arr === "evts") recu = recu.map(normEvt);
      if (enTexte(recu) !== enTexte(S[arr])) {
        S[arr] = recu;
        if (arr === "idees") S.picks = S.picks.filter(id => recu.some(i => i.id === id));
        rerendre();
      }
      premier(arr);
      ranger();
    }, accesRefuse));
  });
  // Médiathèque : seulement les films « À voir » (un film vu disparaît donc d'ici tout seul)
  arrets.push(onSnapshot(query(collMedias(), where("type", "==", "film"), where("statut", "==", "avoir")), { includeMetadataChanges: true }, snap => {
    majSynchro("medias", snap.metadata);
    serveur.medias = !snap.metadata.fromCache;
    if (snap.docChanges().length || !S.mediasLus) {
      S.mediasLus = true;
      S.medias = snap.docs.map(d => ({ ...d.data(), id: d.id }));
      if (S.tab === "evts") rerendre();
    }
    ranger();
  }, e => { console.error(e); toast("Films de Médiathèque illisibles"); }));
  arrets.push(onSnapshot(refDonnees(), { includeMetadataChanges: true }, snap => {
    majSynchro("donnees", snap.metadata);
    serveur.donnees = !snap.metadata.fromCache;
    const n = snap.exists() ? String(snap.data().notes || "") : "";
    S.ameliorations = snap.exists() ? String(snap.data().ameliorations || "") : "";
    window.NotesIdees?.maj(S.ameliorations); // un autre appareil a pu les changer
    // réglages : ils ne changent pas la vue déjà ouverte, seulement celle du prochain démarrage
    const rg = snap.exists() && snap.data().reglages;
    if (rg) S.reglages = Object.assign({}, REG_DEFAUT, rg);
    // pas d'écrasement pendant que j'écris mes notes
    if (n !== S.notes && !notesSale && document.activeElement?.id !== "notes") {
      S.notes = n;
      if (S.tab === "notes") rerendre();
    }
    premier("donnees");
    ranger();
  }, accesRefuse));
}

// Les règles de sécurité refusent l'accès (mauvais compte, par ex.) : l'appli restait
// sur « Chargement… » sans issue. On le dit, avec de quoi changer de compte.
function accesRefuse(err) {
  console.error(err);
  if (S.pret) return toast("Accès refusé aux données");
  $("#main").innerHTML = `<div class="empty">Accès refusé à tes données.<br>Ce compte Google n’a peut-être pas le droit d’ouvrir l’appli.
    <div class="actions" style="justify-content:center;margin-top:16px"><button class="btn" data-act="logout">Se déconnecter</button>
    <button class="btn primary" data-act="reessayer">Réessayer</button></div></div>`;
}

function demarrerAffichage() {
  S.pret = true;
  // vues de départ choisies dans Paramètres
  S.mode = S.reglages.vueIdees === "liste" ? "liste" : "tirage";
  S.cal = S.reglages.vueEvts === "Calendrier";
  suggest();
  // lien partagé : Google Maps -> Adresses, le reste -> À venir
  const lien = SHARED; SHARED = "";
  if (lien && estLienMaps(lien)) { S.tab = "adresses"; render(); extractAdr(lien); }
  else if (lien) { S.tab = "evts"; render(); extract(lien); }
  else render(true);
}

function demarrerFirebase() {
  const app = initializeApp(firebaseConfig);
  auth = getAuth(app);
  // Cache local permanent : l'appli fonctionne hors ligne avec la dernière copie connue
  db = initializeFirestore(app, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) });
  onAuthStateChanged(auth, user => {
    arrets.forEach(f => f()); arrets = [];
    if (!user) { uid = null; S.pret = false; majSynchro(); renderConnexion(); return; }
    uid = user.uid;
    S.compte = user.displayName || user.email || "";
    ecouter();
  });
}

async function seConnecter(btn) {
  const fournisseur = new GoogleAuthProvider();
  const err = $("#lerr");
  if (err) err.textContent = "";
  btn.disabled = true;
  try {
    await signInWithPopup(auth, fournisseur);
  } catch (e) {
    // Fenêtre bloquée : la connexion par redirection ne marche pas hors du domaine Firebase
    // (stockage tiers bloqué), on demande donc d'autoriser la fenêtre.
    if (e.code === "auth/popup-closed-by-user" || e.code === "auth/cancelled-popup-request") return;
    const msg = {
      "auth/popup-blocked": "Autorise les fenêtres pop-up pour te connecter.",
      "auth/network-request-failed": "Pas de réseau : réessaie une fois connecté.",
      "auth/unauthorized-domain": "Cette adresse n’est pas autorisée à se connecter."
    }[e.code] || "Connexion impossible, réessaie.";
    console.error(e);
    if (err) err.textContent = msg;
  } finally { btn.disabled = false; }
}

// Déconnexion : on efface aussi la copie locale des données (PC partagé, par ex.)
async function seDeconnecter() {
  await signOut(auth);
  try { await terminate(db); await clearIndexedDbPersistence(db); } catch (e) { console.error(e); }
  location.reload();
}

function renderConnexion() {
  $("#main").innerHTML = `<div class="empty"><h2 class="ltitre">Quoi faire ?</h2>Idées de sorties, événements à ne pas rater, adresses.<br>Connecte-toi avec ton compte Google pour les retrouver sur tous tes appareils.
    <div class="actions" style="justify-content:center;margin-top:16px"><button class="btn primary" data-act="login">Se connecter avec Google</button></div>
    <div class="meta" id="lerr" style="margin-top:10px"></div></div>`;
}

/* ---------- 3. Utilitaires ---------- */
const $ = s => document.querySelector(s);
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
// Seuls les liens web passent (un lien « javascript: » importé s'exécuterait avec ma session)
const lienSur = u => /^https?:\/\//i.test(String(u || "").trim()) ? String(u).trim() : "";
const list = v => String(v || "").split(",").map(s => s.trim()).filter(Boolean);
const rank = (arr, v) => Math.max(0, arr.indexOf(v));
function today() { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
function days(a, b) { return Math.round((Date.parse(b + "T12:00:00") - Date.parse(a + "T12:00:00")) / 864e5); }
function fmt(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-").map(Number);
  return d + (d === 1 ? "er" : "") + " " + MO[m - 1] + (y !== new Date().getFullYear() ? " " + y : "");
}
// annuler : fonction appelée si on touche « Annuler » (le message reste alors un peu plus longtemps)
let toastT;
function toast(msg, annuler) {
  let t = $(".toast");
  if (!t) { t = document.createElement("div"); t.className = "toast"; document.body.appendChild(t); }
  t.innerHTML = "";
  const span = document.createElement("span");
  span.textContent = msg;
  t.appendChild(span);
  if (annuler) {
    const b = document.createElement("button");
    b.textContent = "Annuler";
    b.onclick = () => { t.hidden = true; annuler(); };
    t.appendChild(b);
  }
  t.hidden = false;
  clearTimeout(toastT); toastT = setTimeout(() => t.hidden = true, annuler ? 10000 : 3200);
}
const plur = (n, mot) => n + " " + mot + (n > 1 ? "s" : "");

/* ---------- 4. Idées : filtres et tirage ---------- */
// Prix de 0 à 3 partout : Gratuit, €, €€, €€€. Le filtre garde ce qui ne dépasse pas le niveau choisi.
const PRIX_MAX = { Gratuit: 0, "€ max": 1, "€€ max": 2 };
const PRIX_CHOIX = ["Tout", "Gratuit", "€ max", "€€ max"];
function prixOk(niveau, choix) {
  if (!(choix in PRIX_MAX)) return true;
  const r = S.L.budget.indexOf(niveau);
  return r < 0 ? choix !== "Gratuit" : r <= PRIX_MAX[choix];
}

function matches(i) {
  const f = S.f;
  if (f.avec !== "Tous" && !list(i.avec).includes(f.avec)) return false;
  if (rank(S.L.duree, i.duree) > rank(S.L.duree, f.duree)) return false;
  if (f.ou === "Maison" && i.lieu !== "Maison") return false;
  if (f.ou === "Dehors" && !["Paris", "IDF"].includes(i.lieu)) return false;
  if (f.ou === "Hors IDF" && i.lieu !== "Hors IDF") return false;
  if (f.meteo === "Il pleut" && i.ie === "Extérieur") return false;
  return prixOk(i.budget, f.budget);
}
const epingle = i => !!i.epingle && i.epingle !== "non";
const grp = i => String(i.groupe || "").trim();
const auHasard = arr => arr[Math.floor(Math.random() * arr.length)];

// Une entrée par idée seule, et une seule par groupe quelle que soit sa taille.
function entrees(pool) {
  const out = [], parG = {};
  pool.forEach(i => {
    const g = grp(i);
    if (!g) out.push({ items: [i] });
    else if (parG[g]) parG[g].items.push(i);
    else out.push(parG[g] = { g, items: [i] });
  });
  return out;
}
// Les idées épinglées (qui collent aux filtres) restent dans le tirage ; le hasard complète.
// Un groupe tiré propose une de ses idées au hasard (sous-tirage).
function suggest() {
  const ents = entrees(S.idees.filter(matches));
  const pris = [];
  ents.forEach(e => { const p = e.items.find(epingle); if (p && pris.length < 3) pris.push({ e, i: p }); });
  const reste = ents.filter(e => !pris.some(p => p.e === e));
  while (pris.length < 3 && reste.length) {
    const e = reste.splice(Math.floor(Math.random() * reste.length), 1)[0];
    pris.push({ e, i: auHasard(e.items) });
  }
  S.picks = pris.map(p => p.i.id);
}
async function togglePin(id) {
  const i = S.idees.find(x => x.id === id);
  i.epingle = epingle(i) ? "" : "oui";
  render();
  vibre("ok"); toast(i.epingle ? "📌 Épinglée : elle reste dans tes tirages" : "Désépinglée");
  ecrireChamps("idees", i, { epingle: i.epingle });
}

/* ---------- événements ---------- */
// « À voir » et « Réservé » : encore à venir. « Fait » et « Pas intéressé » : rangés dans les passés.
const actif = e => !e.statut || e.statut === "À voir" || e.statut === "Réservé";
const reserve = e => e.statut === "Réservé";

// Onglet d'un événement. « Autres » n'apparaît que s'il contient quelque chose.
const catEvt = e => e.type === "Expo" ? "Expos" : e.type === "Théâtre" ? "Théâtre" : /Concert|Festival/.test(e.type) ? "Concerts" : e.type === "Ciné" ? "Films" : "Autres";
const CATS = ["Expos", "Théâtre", "Concerts", "Films", "Autres"];
const TYPE_ONGLET = { Expos: "Expo", Théâtre: "Théâtre", Concerts: "Concert / Festival" };

// Trois genres de dates :
//   jour    : un seul jour précis (concert, atelier…) — début = fin, ou pas de fin pour ces types-là
//   ouvert  : pas de fin connue (films à l'affiche, spectacles en tournée…)
//   periode : une date de fin (expos, festivals…)
const JOUR_UNIQUE = ["Concert / Festival", "Atelier", "Visite"];
function evGenre(e) {
  if (!e.debut) return e.fin ? "periode" : "sansdate";
  if (e.type === "Ciné") return "ouvert";
  if (e.fin === e.debut || (!e.fin && JOUR_UNIQUE.includes(e.type))) return "jour";
  return e.fin ? "periode" : "ouvert";
}
// Fin « réelle » pour ranger dans les passés : un film disparaît 1 mois après sa sortie.
function finEffective(e) {
  const g = evGenre(e);
  if (g === "jour") return e.debut;
  if (e.type === "Ciné" && e.debut) return e.fin || plusUnMois(e.debut);
  return e.fin;
}
const dansN = n => n <= 0 ? "Aujourd’hui" : n === 1 ? "Demain" : n < 15 ? "Dans " + n + " j" : "Dans " + Math.round(n / 7) + " sem.";

function evState(e) {
  const t = today(), g = evGenre(e), fin = finEffective(e);
  if (!actif(e)) return { arch: true, label: e.statut, key: e.fin || e.debut || "" };
  if (fin && fin < t) return { arch: true, label: "Terminé", key: fin };
  if (e.debut && e.debut > t) { const n = days(t, e.debut); return { label: dansN(n), cls: "soon", key: e.debut }; }
  if (g === "jour") return { label: "Aujourd’hui", cls: "urgent", key: e.debut };
  if (g === "ouvert") return { label: "À l’affiche", key: fin || "9998", ouvert: true };
  if (e.fin) {
    const n = days(t, e.fin);
    const label = n === 0 ? "Dernier jour !" : n < 15 ? "Finit dans " + n + " j" : "Finit dans " + Math.round(n / 7) + " sem.";
    return { label, cls: n <= 14 ? "urgent" : "", key: e.fin };
  }
  return { label: "Sans date", key: "9999" };
}

// « 20:00 » -> « 20 h », « 20:30 » -> « 20 h 30 »
const fmtHeure = h => { const m = String(h || "").match(/^(\d{1,2}):(\d{2})/); return m ? +m[1] + " h" + (m[2] !== "00" ? " " + m[2] : "") : ""; };
const jourSemaine = iso => new Date(iso + "T12:00:00").toLocaleDateString("fr-FR", { weekday: "short" });

// La ligne de date, avec l'icône de son genre : [icône, texte]
function dateLigne(e) {
  const g = evGenre(e), t = today(), h = fmtHeure(e.heure);
  if (g === "sansdate") return [ICON.g_sans, "sans date"];
  if (g === "jour") return [ICON.g_jour, jourSemaine(e.debut) + " " + fmt(e.debut) + (h ? " · " + h : "")];
  if (g === "ouvert") return [ICON.g_ouvert, (e.debut <= t ? "depuis le " : "sortie le ") + fmt(e.debut) + (h ? " · " + h : "")];
  if (!e.debut || e.debut <= t) return [ICON.g_periode, "jusqu’au " + fmt(e.fin)];
  return [ICON.g_periode, fmt(e.debut) + " → " + fmt(e.fin)];
}
// Période déjà commencée : part du temps écoulé, en % (barre de temps restant).
// Début inconnu : la barre part du jour où je l'ai ajoutée.
function progression(e) {
  const debut = e.debut || e.ajoute;
  if (evGenre(e) !== "periode" || !debut || !e.fin) return null;
  const t = today();
  if (debut > t || e.fin < t) return null;
  const total = days(debut, e.fin);
  return total > 0 ? Math.round(100 * days(debut, t) / total) : null;
}
// Étiquettes de la carte : compte à rebours, et « Réservé » si c'est le cas
function badges(e) {
  const h = fmtHeure(e.heure);
  return `<span class="badge ${e.st.cls || ""}">${esc(e.st.label)}</span>` +
    (reserve(e) ? `<span class="badge resa">${ICON.check}Réservé${h && evGenre(e) !== "jour" ? " · " + esc(h) : ""}</span>` : "");
}
// Libellés raccourcis pour tenir à droite d'une ligne (« Finit dans 10 j » -> « Fin 10 j »)
const tagCourt = s => String(s).replace(/^Finit dans /, "Fin ").replace(/^Dernier jour !$/, "Dernier jour");

// Avant, le lieu mélangeait nom et adresse (« Philharmonie – 221 av. Jean-Jaurès, 75019 Paris »).
// On sépare : ce qui est avant « – » est le nom ; une simple adresse va dans « adresse ».
const ressembleAdresse = s => /^\s*\d/.test(s) || /\b\d{5}\b/.test(s);
function separerLieu(o) {
  if (o.adresse || !o.lieu) return o;
  const s = String(o.lieu);
  const i = s.indexOf(" – ");
  if (i > 0) { o.adresse = s.slice(i + 3).trim(); o.lieu = s.slice(0, i).trim(); }
  else if (ressembleAdresse(s)) { o.adresse = s; o.lieu = ""; }
  return o;
}
// Nom du lieu à afficher ; sans nom connu, la ville (« Paris 5e »)
function nomLieu(e) {
  const o = separerLieu(Object.assign({}, e));
  return o.lieu || villeDe(o.adresse) || "";
}
const lieuPrix = e => [nomLieu(e) || e.zone, e.prix !== "" && e.prix != null ? (typeof e.prix === "number" ? e.prix + " €" : e.prix) : niveauEvt(e)].filter(Boolean).join(" · ");
function evSorted() {
  return S.evts.map(e => Object.assign({ st: evState(e) }, e)).sort((a, b) => a.st.key < b.st.key ? -1 : a.st.key > b.st.key ? 1 : 0);
}

/* ---------- émojis ---------- */
const EMO_CAT = { Culture: "🏛️", Sortie: "🍹", Sport: "🏃", Cuisine: "🍳", Créatif: "🎨", Apprendre: "📚", Détente: "🛋️",
  Maison: "🏠", Nature: "🌿", Jeux: "🎲", Projets: "🗺️" };
const EMO_TYPE = { Expo: "🖼️", Ciné: "🎬", "Concert / Festival": "🎶", Concert: "🎶", Festival: "🎶", Théâtre: "🎭",
  Visite: "🧭", Atelier: "✂️", Autre: "✨" };
// Icônes au trait des types (thème Suisse : posées sur le fond teinté quand il n'y a pas d'image)
const svgT = d => `<svg viewBox="0 0 24 24" width="28" height="28" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
const IC_TYPE = {
  Expo: svgT('<path d="M8.5 7L12 3.5 15.5 7"/><rect x="3.5" y="7" width="17" height="13" rx="1"/><rect x="6.5" y="10" width="11" height="7"/>'),
  Ciné: svgT('<rect x="3" y="9" width="18" height="11" rx="1.5"/><path d="M3 9l2.5-5 15.5 2-1 3M8 4.5L10 9M13.5 5.2L15.5 9"/>'),
  Concert: svgT('<path d="M9 18V5l11-2v13"/><circle cx="6.5" cy="18" r="2.5"/><circle cx="17.5" cy="16" r="2.5"/>'),
  Théâtre: svgT('<path d="M5 4h14v7a7 7 0 0 1-14 0z"/><path d="M9 9h.01M15 9h.01M9.5 13.5a3.5 3.5 0 0 0 5 0"/>'),
  Visite: svgT('<circle cx="12" cy="12" r="9"/><path d="M15.5 8.5l-2 5-5 2 2-5z"/>'),
  Atelier: svgT('<circle cx="6" cy="6" r="2.5"/><circle cx="6" cy="18" r="2.5"/><path d="M8 7.5L20 18M8 16.5L20 6"/>'),
  Autre: svgT('<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/>')
};
IC_TYPE["Concert / Festival"] = IC_TYPE.Festival = IC_TYPE.Concert;
const typeIc = t => `<span class="cic">${IC_TYPE[t] || IC_TYPE.Autre}</span>`;
const catEmo = c => EMO_CAT[c] || "💡";

// Petites illustrations plates multicolores des catégories d'idées (thèmes Suisse).
// Une par catégorie de base ; une ampoule pour les catégories créées en plus.
const ill = d => `<svg viewBox="0 0 24 24" aria-hidden="true">${d}</svg>`;
const ILLU = {
  Culture: ill('<path d="M12 3l9 5H3z" fill="#ff6f61"/><rect x="3" y="8" width="18" height="2" fill="#2f3e8f"/><rect x="5" y="10" width="2.4" height="7" fill="#fff"/><rect x="10.8" y="10" width="2.4" height="7" fill="#fff"/><rect x="16.6" y="10" width="2.4" height="7" fill="#fff"/><rect x="3" y="17" width="18" height="3" rx="1" fill="#4e69c6"/>'),
  Sortie: ill('<path d="M5 4h14l-7 8z" fill="#ff4d8d"/><path d="M7.6 6.6h8.8L12 11.4z" fill="#ffb3cf"/><rect x="11.2" y="11.6" width="1.6" height="6.6" fill="#5a6b8c"/><rect x="8" y="18.2" width="8" height="2" rx="1" fill="#5a6b8c"/><circle cx="17" cy="5" r="2.6" fill="#ffd23f"/><path d="M8 2l3 6" stroke="#2ec4b6" stroke-width="1.6" stroke-linecap="round"/>'),
  Sport: ill('<circle cx="12" cy="12" r="9" fill="#ff8a3d"/><path d="M3 12h18M12 3v18M5.6 5.6c3 3 3 9.8 0 12.8M18.4 5.6c-3 3-3 9.8 0 12.8" stroke="#9c3d0c" stroke-width="1.4" fill="none"/>'),
  Cuisine: ill('<path d="M3.5 12.5h17a8.5 6.5 0 0 1-17 0z" fill="#e2574c"/><rect x="3" y="11.5" width="18" height="1.6" rx=".8" fill="#9e2f27"/><circle cx="8.5" cy="10.5" r="2" fill="#ffd23f"/><circle cx="12.5" cy="9.8" r="1.8" fill="#4caf50"/><circle cx="15.8" cy="10.8" r="1.5" fill="#ff9f1c"/><path d="M9.5 6c0-1.6 1.6-1.6 1.6-3.2M13.5 6c0-1.6 1.6-1.6 1.6-3.2" stroke="#8a94a8" stroke-width="1.4" fill="none" stroke-linecap="round"/>'),
  "Créatif": ill('<path d="M12 3c5 0 9 3.6 9 8 0 2.4-1.8 3.4-3.6 3.4h-2c-1.3 0-2 1-1.4 2.2.7 1.4-.2 3.4-2 3.4C7 20 3 16 3 11.5S7 3 12 3z" fill="#f6d6a8"/><circle cx="7.5" cy="10.5" r="1.7" fill="#e2574c"/><circle cx="10.5" cy="7" r="1.7" fill="#ffd23f"/><circle cx="15" cy="7.2" r="1.7" fill="#4caf50"/><circle cx="17.6" cy="10.8" r="1.7" fill="#4e69c6"/>'),
  Apprendre: ill('<path d="M2 6c3-1.5 7-1.5 10 1v13c-3-2.5-7-2.5-10-1z" fill="#7c6cf0"/><path d="M22 6c-3-1.5-7-1.5-10 1v13c3-2.5 7-2.5 10-1z" fill="#a99df7"/><path d="M4 8c2.4-.8 4.6-.6 6.5.8V18c-1.9-1.3-4.1-1.5-6.5-.8z" fill="#fff"/><path d="M20 8c-2.4-.8-4.6-.6-6.5.8V18c1.9-1.3 4.1-1.5 6.5-.8z" fill="#fff"/><path d="M16 7v6l1.3-1 1.3 1V6.6z" fill="#ff4d6d"/>'),
  "Détente": ill('<path d="M4 9h13v5a5 5 0 0 1-5 5H9a5 5 0 0 1-5-5z" fill="#2ec4b6"/><path d="M17 10.5h1.5a2.5 2.5 0 0 1 0 5H17" stroke="#1b8a80" stroke-width="1.8" fill="none"/><rect x="3" y="19" width="15" height="2" rx="1" fill="#f6d6a8"/><rect x="5.5" y="9" width="10" height="2" fill="#a7f0e6"/><path d="M8.5 6c0-1.4 1.3-1.4 1.3-2.8M12 6c0-1.4 1.3-1.4 1.3-2.8" stroke="#8a94a8" stroke-width="1.4" fill="none" stroke-linecap="round"/>'),
  Maison: ill('<rect x="5" y="10" width="14" height="10" fill="#ffd23f"/><path d="M2.5 11L12 3l9.5 8z" fill="#e2574c"/><rect x="10" y="14" width="4" height="6" fill="#8d5a3b"/><rect x="6.5" y="12.5" width="2.6" height="2.6" fill="#74c0fc"/><rect x="14.9" y="12.5" width="2.6" height="2.6" fill="#74c0fc"/>'),
  Nature: ill('<circle cx="18" cy="6" r="3" fill="#ffd23f"/><rect x="10.9" y="14" width="2.2" height="7" fill="#8d5a3b"/><circle cx="12" cy="10" r="6" fill="#4caf50"/><circle cx="9.5" cy="8.5" r="2.4" fill="#7ed67f"/><path d="M3 21h18" stroke="#2e7d32" stroke-width="2" stroke-linecap="round"/>'),
  Jeux: ill('<rect x="10" y="3" width="11" height="11" rx="2.5" fill="#4caf50" transform="rotate(12 15.5 8.5)"/><rect x="3" y="9" width="12" height="12" rx="2.6" fill="#e2574c"/><circle cx="6.5" cy="12.5" r="1.2" fill="#fff"/><circle cx="9" cy="15" r="1.2" fill="#fff"/><circle cx="11.5" cy="17.5" r="1.2" fill="#fff"/><circle cx="15.5" cy="6.5" r="1.1" fill="#fff"/><circle cx="17.5" cy="10" r="1.1" fill="#fff"/>'),
  Projets: ill('<path d="M3 6.5l6-3 6 3 6-3v14l-6 3-6-3-6 3z" fill="#bfe8d4"/><path d="M9 3.5l6 3v14l-6-3z" fill="#7fd1ae"/><path d="M5 14c2-1.2 3 1 5 0s3-3.2 5-2.2 3 2.2 4 1" stroke="#ff7a1a" stroke-width="1.8" fill="none" stroke-dasharray="2 1.6" stroke-linecap="round"/><circle cx="18.5" cy="12.2" r="2" fill="#e2574c"/>')
};
const ILLU_DEFAUT = ill('<path d="M12 3a6 6 0 0 0-3.6 10.8c.6.5 1 1.2 1 2V17h5.2v-1.2c0-.8.4-1.5 1-2A6 6 0 0 0 12 3z" fill="#ffd23f"/><rect x="9.4" y="17.6" width="5.2" height="2" rx=".8" fill="#8a94a8"/><rect x="10.2" y="20" width="3.6" height="1.6" rx=".8" fill="#5a6b8c"/><path d="M10.5 9.5l1.5 2 1.5-2" stroke="#e08a00" stroke-width="1.3" fill="none"/>');
const catIllu = c => `<span class="ill" data-c="${esc(c || "")}">${ILLU[c] || ILLU_DEFAUT}</span>`;
const typeEmo = t => EMO_TYPE[t] || "✨";

const svg = d => `<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
const NUAGE = '<path d="M7 18a4.5 4.5 0 0 1-.6-9 6 6 0 0 1 11.4 1.6A3.7 3.7 0 0 1 17.5 18z"/>';
const ICON = {
  check: svg('<path d="M5 12.5l4.5 4.5L19 7.5"/>'),
  // genres de dates : un seul jour / sans fin connue / période — et le billet « réservé »
  g_jour: svg('<rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M9 3v4M15 3v4"/><circle cx="12" cy="15" r="1.4" fill="currentColor"/>'),
  g_ouvert: svg('<circle cx="5" cy="12" r="2" fill="currentColor"/><path d="M7 12h3M13 12h2M18 12h.01M21 12h.01"/>'),
  g_periode: svg('<circle cx="5" cy="12" r="2" fill="currentColor"/><circle cx="19" cy="12" r="2" fill="currentColor"/><path d="M7 12h10"/>'),
  g_sans: svg('<circle cx="12" cy="12" r="8"/><path d="M12 8v4l2.5 2"/>'),
  billet: svg('<path d="M4 8h16v3a2 2 0 0 0 0 4v3H4v-3a2 2 0 0 0 0-4z"/><path d="M9 12.5l2 2 4-4"/>'),
  // mini pop-up
  dots: svg('<circle cx="5" cy="12" r="1.3" fill="currentColor"/><circle cx="12" cy="12" r="1.3" fill="currentColor"/><circle cx="19" cy="12" r="1.3" fill="currentColor"/>'),
  x: svg('<path d="M6 6l12 12M18 6L6 18"/>'),
  plus: svg('<path d="M12 5v14M5 12h14"/>'),
  trash: svg('<path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/>'),
  ouvrir: svg('<path d="M14 4h6v6"/><path d="M20 4l-9 9"/><path d="M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5"/>'),
  iti: svg('<path d="M3 11l18-8-8 18-2-8z"/>'),
  shuffle: svg('<path d="M16 3h5v5"/><path d="M4 20L21 3"/><path d="M21 16v5h-5"/><path d="M15 15l6 6"/><path d="M4 4l5 5"/>'),
  edit: svg('<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/>'),
  next: svg('<path d="M5 12h14"/><path d="M13 6l6 6-6 6"/>'),
  filtre: svg('<path d="M4 5h16l-6 7.5V18l-4 2v-7.5z"/>'),
  pin: svg('<path d="M9 3h6l-1 6 3.5 3.5V15h-11v-2.5L10 9z"/><path d="M12 15v6"/>'),
  spark: svg('<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z"/><path d="M19 15l.7 2 2 .7-2 .7-.7 2-.7-2-2-.7 2-.7z"/>'),
  prev: svg('<path d="M19 12H5"/><path d="M11 6l-6 6 6 6"/>'),
  map: svg('<path d="M12 21s-6-5.6-6-11a6 6 0 0 1 12 0c0 5.4-6 11-6 11z"/><circle cx="12" cy="10" r="2.2"/>'),
  // Radar (sites à surveiller) et Paramètres (v1.5.0)
  radar: svg('<circle cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="4.5"/><path d="M12 12l5.5-5.5"/>'),
  gear: svg('<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>'),
  target: svg('<circle cx="12" cy="12" r="7"/><circle cx="12" cy="12" r="2.5"/><path d="M12 2v3M12 19v3M2 12h3M19 12h3"/>'),
  list: svg('<path d="M9 6h11M9 12h11M9 18h11"/><path d="M4.5 6h.01M4.5 12h.01M4.5 18h.01"/>'),
  grille: svg('<rect x="4" y="4" width="7" height="7" rx="1.5"/><rect x="13" y="4" width="7" height="7" rx="1.5"/><rect x="4" y="13" width="7" height="7" rx="1.5"/><rect x="13" y="13" width="7" height="7" rx="1.5"/>'),
  cal: svg('<rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M9 3v4M15 3v4"/>'),
  dice: svg('<rect x="4" y="4" width="16" height="16" rx="3"/><circle cx="9" cy="9" r=".6" fill="currentColor"/><circle cx="15" cy="15" r=".6" fill="currentColor"/><circle cx="15" cy="9" r=".6" fill="currentColor"/><circle cx="9" cy="15" r=".6" fill="currentColor"/>'),
  // indicateur de synchro
  nuage_ok: svg(NUAGE + '<path d="M9.5 13.5l2 2 3.5-3.5"/>'),
  nuage_attente: svg(NUAGE + '<path d="M12 15.5v-4M10.3 13l1.7-1.7 1.7 1.7"/>'),
  nuage_horsligne: svg(NUAGE + '<path d="M3 3l18 18"/>')
};

/* ---------- rendu ---------- */
// acc : couleur d'accent de la ligne (1 à 5), pour distinguer les filtres d'un coup d'œil
function chipRow(label, key, opts, store, icon, acc) {
  return `<div class="row" data-acc="${acc || 1}" data-k="${key}"><span class="lbl">${label}</span><div class="chips">${opts.map(o =>
    `<button class="chip ${store[key] === o ? "on" : ""}" data-act="${store === S.f ? "f" : store === S.af ? "af" : "ef"}" data-k="${key}" data-v="${esc(o)}">${icon && icon(o) ? `<span class="emoji">${icon(o)} </span>` : ""}${esc(o)}</button>`).join("")}</div></div>`;
}

// Filtres repliés derrière une petite pastille qui résume les choix (en gras : un vrai choix,
// point orange : au moins un filtre actif). On la touche pour déplier les lignes de pastilles.
// lignes : [libellé, clé, choix possibles, où ranger le choix, icône, couleur d'accent]
const NEUTRES = ["Tout", "Tous", "Toutes", "Peu importe"];
const RESUME_NEUTRE = { ou: "partout", budget: "tout prix", prix: "tout prix", zone: "toutes zones", statut: "tous statuts" };
function blocFiltres(zone, lignes) {
  const morceaux = [];
  let actifs = 0;
  lignes.forEach(([, key, , store]) => {
    const v = store[key];
    if (NEUTRES.includes(v)) { if (RESUME_NEUTRE[key]) morceaux.push(RESUME_NEUTRE[key]); }
    else { actifs++; morceaux.push(`<b>${esc(v)}</b>`); }
  });
  const ouvert = !!S.fopen[zone];
  return `<button class="fresume ${ouvert ? "open" : ""}" data-act="fopen" data-v="${zone}" aria-expanded="${ouvert}" title="Filtres">${ICON.filtre}<span>${morceaux.join(" · ")}</span>${actifs ? '<i class="dot"></i>' : ""}</button>` +
    (ouvert ? `<div class="fpli">${lignes.map(([l, k, o, st, ic, acc]) => chipRow(l, k, o, st, ic, acc)).join("")}</div>` : "");
}

function renderIdees() {
  const t = today();
  // films à l'affiche exclus : ils n'ont pas de vraie date limite
  const urgents = evSorted().filter(e => !e.st.arch && !e.st.ouvert && e.st.key !== "9999" && days(t, e.st.key) <= 14).slice(0, 3);
  const quand = { Soirée: "ce soir", "Demi-journée": "cet aprèm", Journée: "aujourd’hui" }[S.f.duree] || "aujourd’hui";
  const seg = [["tirage", ICON.dice, "Tirage"], ["liste", ICON.list, "Liste"]].map(([m, ic, l]) =>
    `<button class="${S.mode === m ? "on" : ""}" data-act="mode" data-v="${m}" aria-pressed="${S.mode === m}">${ic} ${l}</button>`).join("");
  // Même ordre que sur À venir et Adresses : titre, bascule de vue, filtres, puis le contenu
  const apres = blocFiltres("idees", [
      ["Avec qui", "avec", ["Tous"].concat(S.L.avec), S.f, null, 1],
      ["J’ai", "duree", S.L.duree.slice(), S.f, null, 2],
      ["Où", "ou", ["Peu importe", "Maison", "Dehors", "Hors IDF"], S.f, null, 3],
      ["Météo", "meteo", ["Peu importe", "Il pleut"], S.f, null, 4],
      ["Prix", "budget", PRIX_CHOIX, S.f, null, 5]]) +
    (urgents.length ? `<div class="alert"><div class="eyebrow">À ne pas rater</div>${urgents.map(e =>
      `<div class="ln"><span>${esc(e.titre)}</span><strong>${esc(e.st.label)}</strong></div>`).join("")}</div>` : "");
  return `<section class="hero"><h2>On fait quoi ${quand}&nbsp;?</h2>${btnAjout("new-idee")}${btnReglages()}</section>` +
    (S.mode === "liste" ? renderListe(seg, apres) : renderTirage(seg, apres));
}

// apres : filtres et « À ne pas rater », placés juste sous la bascule de vue
function renderTirage(seg, apres) {
  const picks = S.picks.map(id => S.idees.find(i => i.id === id)).filter(Boolean);
  const n = entrees(S.idees.filter(matches)).length;
  // écran vide : un bouton pour agir tout de suite
  const vide = S.idees.length
    ? "Aucune idée pour ces filtres.<br>Élargis un peu les filtres."
    : `Pas encore d’idées.<div class="actions" style="justify-content:center;margin-top:12px">
        <button class="btn primary" data-act="new-idee">Ajouter une idée</button><button class="btn" data-act="settings">Importer</button></div>`;
  return `<div class="modebar"><div class="seg">${seg}</div><span class="grow"></span>
      ${n > picks.length ? `<button class="btn primary sm" data-act="suggest">${ICON.dice} Nouveau tirage</button>` : ""}</div>` +
    (apres || "") +
    (picks.length ? `<div class="pgrid">${picks.map(ideaCard).join("")}</div>` : `<div class="empty"><span class="big">🫥</span>${vide}</div>`);
}

// Petite carte : les 3 idées tiennent côte à côte sur un téléphone.
// Pas de boutons : la toucher ouvre le mini pop-up (épingler, fait aujourd'hui, modifier…).
function ideaCard(i) {
  const pin = epingle(i);
  return `<div class="card pc ${pin ? "pinned" : ""}" data-act="idee-pop" data-id="${esc(i.id)}">
    ${pin ? `<span class="pinmark" aria-label="Épinglée">${ICON.pin}</span>` : ""}
    <div class="emo" data-c="${esc(i.cat)}">${catEmo(i.cat)}</div>${catIllu(i.cat)}
    <div class="kcat">${esc(i.cat || "")}</div>
    ${grp(i) ? `<div class="gk">${esc(grp(i))}</div>` : ""}
    <h3>${esc(i.nom)}</h3>
    <div class="ptags">${[i.lieu, i.budget].filter(Boolean).map(esc).join(" · ")}</div>
  </div>`;
}

// Bascule de vue, même style que Tirage / Liste sur la page Idées (icône + mot)
const basculeVue = (act, cur, vues) => `<div class="modebar"><div class="seg">${vues.map(([v, ic]) =>
  `<button class="${cur === v ? "on" : ""}" data-act="${act}" data-v="${v}" aria-pressed="${cur === v}">${ic} ${v}</button>`).join("")}</div></div>`;

// Titre de page (v1.5.0 : il remplace l'ancien bandeau du haut) avec, à droite,
// le bouton « + Add » qui déplie le cadre d'ajout, puis le bouton des Paramètres.
// actAdd : action à lancer à la place (ex. Radar → ajouter un site)
// Bouton d'ajout : icône + seule, au même endroit sur les 3 onglets (v1.6.0)
const btnAjout = (act, ouvert, zone) => `<button class="addbtn ic ${ouvert ? "on" : ""}" data-act="${act}" data-v="${zone || ""}"
  ${act === "add-open" ? `aria-expanded="${ouvert}"` : ""} title="${ouvert ? "Fermer" : "Ajouter"}" aria-label="${ouvert ? "Fermer" : "Ajouter"}">${ouvert ? ICON.x : ICON.plus}</button>`;
const btnReglages = () => `<button class="gear" data-act="settings" title="Réglages" aria-label="Réglages">${ICON.gear}</button>`;
function titrePage(zone, titre, compte, actAdd, extra) {
  const ouvert = !actAdd && !!S.addOpen[zone];
  return `<div class="ptitle"><h2>${titre}</h2>${compte ? `<span class="pcount">${esc(compte)}</span>` : ""}
    ${extra || ""}${btnAjout(actAdd || "add-open", ouvert, zone)}${btnReglages()}</div>`;
}
// Cadre d'ajout : coller un lien (lu automatiquement) ou remplir à la main
function blocAjout(zone, titre, idChamp, aide, actLire, idBtn, actMain) {
  if (!S.addOpen[zone]) return "";
  return `<div class="card addc"><div class="lbl">${titre}</div>
    <div class="add"><input type="url" id="${idChamp}" placeholder="${aide}" inputmode="url">
      <button class="btn primary" data-act="${actLire}" id="${idBtn}">Lire</button>
      <button class="btn" data-act="${actMain}">${ICON.edit} À la main</button></div></div>`;
}

function renderEvts() {
  const presents = CATS.filter(c => c !== "Autres" || S.evts.some(e => catEvt(e) === c));
  if (!presents.includes(S.ecat)) S.ecat = "Expos";
  const cat = S.ecat, film = cat === "Films" && !S.cal;
  const btnCal = `<button class="gear ${S.cal ? "on" : ""}" data-act="cal-open" aria-pressed="${S.cal}" title="Calendrier" aria-label="Calendrier">${ICON.cal}</button>`;
  return titrePage("evts", "À venir", "", "", btnCal) +
    blocAjout("evts", film ? "Ajouter un film" : "Ajouter un événement", "url", "Coller un lien…", "extract", "go", film ? "new-film" : "new-evt") +
    (S.cal ? renderCal() :
      `<div class="ecats" role="tablist">${presents.map(c =>
        `<button role="tab" class="${c === cat ? "on" : ""}" aria-selected="${c === cat}" data-act="ecat" data-v="${c}">${c}</button>`).join("")}</div>` +
      (film ? renderFilms() : renderCat(cat)));
}

// Onglets Expos, Théâtre, Concerts, Autres
function renderCat(cat) {
  const all = evSorted().filter(e => catEvt(e) === cat);
  const conc = cat === "Concerts";
  const vis = conc ? all : all.filter(e => (S.ef.zone === "Tout" || e.zone === S.ef.zone) && prixOk(niveauEvt(e), S.ef.prix));
  const act = vis.filter(e => !e.st.arch), arch = vis.filter(e => e.st.arch).reverse();
  // expos, théâtre : ce qui est ouvert ou commence dans les 7 jours ; le reste derrière un lien
  const lim = addDays(today(), 7);
  const now = conc ? act : act.filter(e => !e.debut || e.debut <= lim).sort((a, b) => reserve(b) - reserve(a));
  const later = conc ? [] : act.filter(e => e.debut && e.debut > lim).sort((a, b) => reserve(b) - reserve(a));
  const vide = { Expos: "Aucune expo en cours.", Théâtre: "Aucune pièce en cours.", Concerts: "Aucun concert prévu.", Autres: "Rien en cours." }[cat];
  const vue = vueCat(cat), grand = vue === "cartes";
  const liste = arr => grand ? `<div class="evgrid">${arr.map(evCard).join("")}</div>` : listeEvts(arr);
  return (vue ? `<button class="avvue" data-act="vuecat" title="${grand ? "Afficher en lignes" : "Afficher en cartes"}" aria-label="${grand ? "Afficher en lignes" : "Afficher en cartes"}">${grand ? ICON.list : ICON.grille}</button>` : "") +
    (conc ? "" : blocFiltres("evts", [
      ["Zone", "zone", ["Tout"].concat(S.L.zone), S.ef, null, 3],
      ["Prix", "prix", PRIX_CHOIX, S.ef, null, 5]])) +
    (now.length ? liste(now) : `<div class="empty">${vide}</div>`) +
    (later.length ? `<button class="link" data-act="later">${S.later ? "Masquer" : "Voir"} ce qui commence plus tard (${later.length})</button>` +
      (S.later ? liste(later) : "") : "") + blocPasses(arch);
}
// Cartes ou lignes, au choix par onglet, retenu sur cet appareil
const VUES = { Expos: "cartes", Théâtre: "lignes" };
const cleVue = cat => cat === "Expos" ? "qf-vue-expos" : "qf-vue-theatre";
const vueCat = cat => VUES[cat] ? qfLire(cleVue(cat), VUES[cat]) : "";
// Passés et faits : volontairement effacés (petit texte gris, puis lignes grises sans image)
const blocPasses = arch => arch.length ? `<div class="avpasses"><button data-act="archive" aria-expanded="${S.archive}">Passés (${arch.length})<i>›</i></button>${S.archive ? arch.map(e => {
  const d = e.fin || e.debut;
  return `<div class="avp" data-act="ev-pop" data-id="${esc(e.id)}"><span>${esc(e.titre || "(sans titre)")}</span><time>${e.statut === "Fait" ? "✓ " : ""}${d ? esc(fmt(d)) : ""}</time></div>`;
}).join("") : ""}</div>` : "";
const listeEvts = arr => `<div class="avl">${arr.map(e => catEvt(e) === "Concerts" ? evConcert(e) : evLigne(e)).join("")}</div>`;

/* ---------- Films (liste partagée avec Médiathèque) ---------- */
const JOURS_SALLE = 42; // 6 semaines à l'affiche
const URL_MEDIA = id => new URL(`../app-mediatheque/${MODE_DEMO ? "?demo" : ""}#fiche=${encodeURIComponent(id)}`, location.href.split("#")[0]).href;
const JOUR_ISO = /^\d{4}-\d{2}-\d{2}$/;
const moisLong = iso => { const s = new Date(iso.slice(0, 7) + "-15T12:00:00").toLocaleDateString("fr-FR", iso.slice(0, 4) === today().slice(0, 4) ? { month: "long" } : { month: "long", year: "numeric" }); return s[0].toUpperCase() + s.slice(1); };
const jourMois = iso => +iso.slice(8) + (iso.slice(8) === "01" ? "er" : "") + " " + MO[+iso.slice(5, 7) - 1]; // année déjà dans le titre du groupe
const infoFilm = id => S.films.find(x => x.id === id) || {};

// Où ranger un film : « salle », « mois » (à venir), « tard » (année seule), « inconnu », ou "" = pas montré ici
function etatFilm(m, i = infoFilm(m.id)) {
  const t = today(), an = +t.slice(0, 4), sortie = i.sortie || (m.annee ? String(m.annee) : "");
  const r = { m, i, sortie, ou: "" };
  if (i.salle === "non") return r;
  if (!sortie) r.ou = i.qf ? "inconnu" : "";
  else if (sortie.length === 4) r.ou = +sortie > an ? "tard" : +sortie === an ? "inconnu" : "";
  else {
    const jour = JOUR_ISO.test(sortie) ? sortie : sortie + "-01";
    if (jour > t || sortie === t.slice(0, 7)) r.ou = "mois";
    else if (days(jour, t) <= JOURS_SALLE) { r.ou = "salle"; r.pct = Math.round(100 * days(jour, t) / JOURS_SALLE); r.reste = JOURS_SALLE - days(jour, t); }
  }
  return r;
}
const mesFilms = () => {
  const infos = new Map(S.films.map(i => [i.id, i]));
  return S.medias.filter(m => m.statut === "avoir" && !m.aVerifier).map(m => etatFilm(m, infos.get(m.id) || {})).filter(f => f.ou)
    .sort((a, b) => a.sortie.localeCompare(b.sortie) || String(a.m.titre).localeCompare(String(b.m.titre), "fr"));
};
const affiche = (m, cls) => `<span class="affi ${cls || ""}" data-t="Ciné">${IC_TYPE["Ciné"]}${imageEvt({ image: m.miniature || m.image })}</span>`;
const quandFilm = s => !s ? "date inconnue" : JOUR_ISO.test(s) ? fmt(s) : s.length === 7 ? moisLong(s).toLowerCase() : s;

function renderFilms() {
  const films = mesFilms(), salle = films.filter(f => f.ou === "salle");
  const groupes = [];
  films.filter(f => f.ou !== "salle").forEach(f => {
    const nom = f.ou === "mois" ? moisLong(f.sortie) : f.ou === "tard" ? "Plus tard" : "Date inconnue";
    const g = groupes.find(x => x.nom === nom);
    if (g) g.l.push(f); else groupes.push({ nom, l: [f] });
  });
  const rang = g => ["mois", "tard", "inconnu"].indexOf(g.l[0].ou);
  groupes.sort((a, b) => rang(a) - rang(b));
  const evts = evSorted().filter(e => catEvt(e) === "Films");
  const places = evts.filter(e => !e.st.arch && reserve(e)); // places déjà réservées avant la v1.9.0 : gardées telles quelles
  setTimeout(chercherSorties, 0);
  return (places.length ? listeEvts(places) : "") +
    (salle.length ? `<section class="salle"><h4>Au cinéma actuellement</h4><div class="salleg">${salle.map(f =>
      `<button data-act="film-pop" data-id="${esc(f.m.id)}">${affiche(f.m, "gr")}<b>${esc(f.m.titre)}</b><span class="prog ${f.reste <= 7 ? "fin" : ""}"><i style="width:${f.pct}%"></i></span></button>`).join("")}</div></section>` : "") +
    groupes.map(g => `<h4 class="avh">${esc(g.nom)}</h4><div class="avl">${g.l.map(f =>
      `<div class="avi film" data-act="film-pop" data-id="${esc(f.m.id)}">${affiche(f.m)}<div class="avt"><b>${esc(f.m.titre)}</b>${f.m.createur ? `<small>${esc(f.m.createur)}</small>` : ""}</div>${f.ou === "tard" ? `<time>${esc(f.sortie)}</time>` : JOUR_ISO.test(f.sortie) ? `<time>${jourMois(f.sortie)}</time>` : ""}</div>`).join("")}</div>`).join("") +
    (films.length || places.length ? "" : `<div class="empty">${S.mediasLus || MODE_DEMO ? "Aucun film à venir." : "Chargement…"}</div>`) +
    blocPasses(evts.filter(e => e.st.arch).reverse());
}

// Même film ? Même titre (sans accents ni ponctuation), et années à 1 an près quand on les connaît
const memeFilm = (m, titre, an) => titreNu(m.titre) === titreNu(titre) && (!an || !m.annee || Math.abs(m.annee - an) <= 1);
const nouveauMedia = (titre, an, image) => ({ type: "film", titre, annee: an || null, createur: "", genres: [], image: lienSur(image), miniature: "", statut: "avoir", passages: [], tags: [], avis: "", cree: Date.now() });

async function enregistrerFilm(o) {
  const an = +String(o.sortie || "").slice(0, 4) || null;
  if (o.id) {
    const i = infoFilm(o.id), m = S.medias.find(x => x.id === o.id);
    if (!m) throw new Error("ce film n’est plus dans ta liste");
    // champ date vidé alors qu'on ne connaissait que le mois ou l'année : on garde ce qu'on savait
    const sortie = o.sortie || (JOUR_ISO.test(i.sortie || "") ? "" : i.sortie || "");
    const change = sortie !== (i.sortie || "");
    const ops = [["set", "films", o.id, { ...i, titre: o.titre, sortie, lien: lienSur(o.lien), manuel: change ? !!o.sortie : !!i.manuel, salle: change ? "" : i.salle || "", cree: i.cree || Date.now() }]];
    const champs = {};
    if (o.titre !== m.titre) champs.titre = o.titre;
    if (an && !m.annee) champs.annee = an;
    if (Object.keys(champs).length) ops.push(["maj", "medias", o.id, champs]);
    lot(ops).catch(e => erreurEcriture(e, o.titre));
    return o.id;
  }
  let deja = S.medias.find(m => memeFilm(m, o.titre, an));
  if (!deja && !MODE_DEMO) { // déjà vu ou commencé : pas dans S.medias, on demande à la base
    const r = await Promise.race([getDocs(query(collMedias(), where("titre", "==", o.titre))), new Promise(ok => setTimeout(ok, 4000))]).catch(() => null);
    deja = r && r.docs.map(d => ({ ...d.data(), id: d.id })).find(m => m.type === "film" && memeFilm(m, o.titre, an));
  }
  if (deja && deja.statut !== "avoir") return null;
  const id = deja ? deja.id : "qf-" + newId(), i = infoFilm(id);
  const ops = deja ? [] : [["set", "medias", id, nouveauMedia(o.titre, an, o.image)]];
  if (deja && deja.aVerifier) ops.push(["maj", "medias", id, { aVerifier: false }]);
  ops.push(["set", "films", id, { ...i, titre: o.titre, sortie: o.sortie || i.sortie || "", manuel: !!o.sortie || !!i.manuel, salle: "", lien: lienSur(o.lien) || i.lien || "", desc: o.desc || i.desc || "", ajoute: i.ajoute || today(), qf: true, cree: i.cree || Date.now() }]);
  lot(ops).catch(e => erreurEcriture(e, o.titre));
  return id;
}

function supprimerFilm(id) {
  const m = S.medias.find(x => x.id === id), i = S.films.find(x => x.id === id);
  if (!m) return closeForm();
  lot([["del", "medias", id], ["del", "films", id]]).catch(e => erreurEcriture(e, m.titre));
  closeForm(); render(); vibre("suppr");
  toast("Film supprimé des deux applis", () => {
    lot([["set", "medias", id, m]].concat(i ? [["set", "films", id, i]] : [])).catch(e => erreurEcriture(e, m.titre));
    render(); toast("Restauré");
  });
}
function plusEnSalle(id) {
  const m = S.medias.find(x => x.id === id), i = infoFilm(id);
  const mettre = salle => { lot([["set", "films", id, { ...infoFilm(id), titre: m.titre, salle, cree: i.cree || Date.now() }]]).catch(e => erreurEcriture(e, m.titre)); render(); };
  mettre("non"); closeForm(); vibre("ok");
  toast("Plus en salle, gardé dans Médiathèque", () => mettre(""));
}

// Dates de sortie manquantes ou à revérifier (une sortie peut bouger) : à l'ouverture de l'onglet Films,
// un film à la fois. Ne touche jamais à une date que j'ai mise moi-même.
let rechercheFilms = false;
async function chercherSorties() {
  if (rechercheFilms || !navigator.onLine || !(MODE_DEMO || (serveur.films && serveur.medias))) return;
  const t = today(), an = +t.slice(0, 4);
  const aFaire = m => {
    const i = infoFilm(m.id), age = i.cherche ? days(i.cherche, t) : 999;
    if (m.statut !== "avoir" || m.aVerifier || i.salle === "non") return false;
    if (i.qf && !i.cherche && !m.image && !m.miniature) return true; // affiche
    if (i.manuel || !(m.annee ? m.annee >= an - 1 : i.qf)) return false;
    return JOUR_ISO.test(i.sortie || "") ? i.sortie > t && age >= 14 : age >= 7;
  };
  const liste = S.medias.filter(aFaire).slice(0, 25);
  if (!liste.length) return;
  rechercheFilms = true;
  try {
    for (const { id, titre, annee } of liste) {
      const r = await infosFilm(titre, annee);
      const m = S.medias.find(x => x.id === id);
      if (!m || m.titre !== titre) continue; // supprimé, vu ou renommé entre-temps
      const i = infoFilm(id), champs = {};
      if (r.image && !m.image && !m.miniature) champs.image = r.image;
      if (r.createur && !m.createur) champs.createur = r.createur;
      if (r.annee && !m.annee) champs.annee = r.annee;
      const ops = [["set", "films", id, { ...i, titre, sortie: i.manuel ? i.sortie : r.sortie || i.sortie || "", cherche: t, cree: i.cree || Date.now() }]];
      if (i.qf && Object.keys(champs).length) ops.push(["maj", "medias", id, champs]); // fiches créées dans Médiathèque : on n'y touche pas
      lot(ops).catch(e => console.error(e));
      if (S.tab === "evts" && S.ecat === "Films" && !S.cal) rerendre();
    }
  } catch (e) { console.warn("Recherche des sorties arrêtée", e); }
  rechercheFilms = false;
}

/* ---------- Rangement automatique ---------- */
// Lendemain d'un concert : réservé -> « Fait », pas réservé -> supprimé pour de bon.
// Seulement avec des données confirmées par le serveur, et seulement pour les concerts finis APRÈS
// l'arrivée de la v1.9.0 (rangeDepuis) : les passés d'avant restent.
function ranger() {
  if (!S.pret || !(MODE_DEMO || (serveur.evts && serveur.donnees))) return;
  const t = today();
  if (!S.reglages.rangeDepuis) { S.reglages.rangeDepuis = t; sauverReglages(); }
  const ouvert = (form && form.base.id) || (popup && popup.id);
  const finis = S.evts.filter(e => {
    if (catEvt(e) !== "Concerts" || !actif(e) || e.id === ouvert) return false;
    const fin = [e.debut, e.fin].filter(Boolean).sort().pop();
    return fin && fin < t && fin >= S.reglages.rangeDepuis;
  });
  if (finis.length) {
    finis.forEach(e => {
      if (reserve(e)) { e.statut = "Fait"; ecrireChamps("evts", e, { statut: "Fait" }); }
      else { S.evts = S.evts.filter(x => x.id !== e.id); effacer("evts", e.id); }
    });
    rerendre();
  }
  transfererFilms();
}

// Anciens films « À voir » d'ici -> Médiathèque, sans doublon. Id fixe (« qf- » + ancien id) : deux appareils
// qui transfèrent en même temps écrivent la même fiche. La suppression ici est dans le même paquet que la création.
let transfert = false;
async function transfererFilms() {
  const aPasser = () => S.evts.filter(e => e.type === "Ciné" && actif(e) && !reserve(e) && e.titre && !(popup && popup.id === e.id) && !(form && form.base.id === e.id));
  if (transfert || !aPasser().length) return;
  transfert = true;
  try {
    const tous = MODE_DEMO ? S.medias.slice() : (await getDocsFromServer(query(collMedias(), where("type", "==", "film")))).docs.map(d => ({ ...d.data(), id: d.id }));
    let n = 0;
    const liste = aPasser();
    for (let k = 0; k < liste.length; k += 100) {
      const ops = [];
      liste.slice(k, k + 100).forEach(e => {
        const an = +String(e.debut || "").slice(0, 4) || null;
        const memes = tous.filter(m => m.id === "qf-" + e.id || memeFilm(m, e.titre, an));
        const deja = memes.find(m => m.statut === "avoir") || memes[0];
        // déjà vu dans Médiathèque : rangé dans les passés, sans rien changer là-bas
        if (deja && deja.statut !== "avoir") return ops.push(["maj", "evts", e.id, { statut: "Fait" }]);
        const id = deja ? deja.id : "qf-" + e.id;
        if (!deja) { const m = nouveauMedia(e.titre, an, e.image); ops.push(["set", "medias", id, m]); tous.push({ ...m, id }); }
        else if (deja.aVerifier) ops.push(["maj", "medias", id, { aVerifier: false }]);
        const i = infoFilm(id);
        ops.push(["set", "films", id, { ...i, titre: e.titre, sortie: i.sortie || e.debut || "", manuel: !!(i.manuel || e.debut), salle: i.salle || "", lien: i.lien || e.lien || "", desc: i.desc || e.desc || "", ajoute: i.ajoute || e.ajoute || today(), qf: true, cree: i.cree || Date.now() }],
          ["del", "evts", e.id]);
        n++;
      });
      await lot(ops);
    }
    rerendre();
    if (n) toast(n > 1 ? n + " films passés dans Médiathèque" : "1 film passé dans Médiathèque");
  } catch (e) { console.error("Transfert des films", e); /* hors ligne : au prochain démarrage */ }
  transfert = false;
}

/* ---------- calendrier ---------- */
function addDays(iso, n) {
  const d = new Date(iso + "T12:00:00"); d.setDate(d.getDate() + n);
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
}
function plusUnMois(iso) {
  let [y, m, d] = iso.split("-").map(Number);
  m++; if (m > 12) { m = 1; y++; }
  d = Math.min(d, new Date(y, m, 0).getDate());
  return y + "-" + String(m).padStart(2, "0") + "-" + String(d).padStart(2, "0");
}
// Période pendant laquelle l'événement est « ouvert » dans le calendrier.
// Sans fin connue (films…) : affiché sur 1 mois après le début, avec une barre qui s'efface.
function evRange(e) {
  const g = evGenre(e);
  if (g === "jour") return [e.debut, e.debut];
  if (g === "ouvert") return [e.debut, e.fin || plusUnMois(e.debut)];
  if (e.debut) return [e.debut, e.fin || e.debut];
  if (e.fin) { const d = e.ajoute && e.ajoute < e.fin ? e.ajoute : today(); return [d < e.fin ? d : e.fin, e.fin]; }
  return null;
}
const lundi = iso => addDays(iso, -((new Date(iso + "T12:00:00").getDay() + 6) % 7));
function shiftMonth(k) {
  let [y, m] = S.calMonth.split("-").map(Number);
  m += k; if (m < 1) { m = 12; y--; } if (m > 12) { m = 1; y++; }
  S.calMonth = y + "-" + String(m).padStart(2, "0");
}
// Flèches du calendrier : une semaine ou un mois de plus / de moins
function shiftCal(k) {
  if (S.calMode === "Mois") return shiftMonth(k);
  S.calWeek = addDays(S.calWeek, 7 * k);
  S.calDay = addDays(S.calDay, 7 * k);
}
// Bascule semaine / mois : on garde le jour sélectionné
function setCalMode(m) {
  S.calMode = m;
  S.calMonth = S.calDay.slice(0, 7);
  S.calWeek = lundi(S.calDay);
}

// Jours cochés d'un concert ou d'un festival : ceux que j'ai choisis, sinon tous
const joursFestival = e => { const l = []; if (e.debut && e.fin > e.debut) for (let d = e.debut; d <= e.fin && l.length < 31; d = addDays(d, 1)) l.push(d); return l; };
const joursChoisis = e => { const tous = joursFestival(e), l = list(e.jours).filter(d => tous.includes(d)); return l; };
function joursEvt(e) {
  const tous = joursFestival(e), choisis = joursChoisis(e);
  return choisis.length ? choisis : tous.length ? tous : [e.debut || e.fin].filter(Boolean);
}

// Une semaine du calendrier : numéros, noms des concerts (jour entouré : plein = réservé, pointillé = pas
// encore), puis un trait fin sans nom par expo ou pièce. large : vue semaine.
function rangeeSemaine(ws, ponctuels, periodes, t, mois, large) {
  const we = addDays(ws, 6), jours = [...Array(7)].map((_, i) => addDays(ws, i));
  const maxN = large ? 5 : 2, maxT = large ? 12 : 5;
  let caches = 0;
  const cercle = {}, etages = [];
  const noms = [];
  ponctuels.forEach(({ e, j }) => {
    const ici = jours.map((iso, i) => j.includes(iso) ? i : -1).filter(i => i >= 0);
    if (!ici.length) return;
    const ok = !actif(e) || reserve(e);
    ici.forEach(i => { cercle[i] = cercle[i] === "cr" || ok ? "cr" : "cp"; });
    // nom sur 3 colonnes ; en fin de semaine il s'étend vers la gauche
    const s = ici[0], droite = s > 4, a = droite ? s - 2 : s, b = droite ? s : s + 2;
    let k = etages.findIndex(l => l.every(([x, y]) => b < x || a > y));
    if (k < 0) { if (etages.length >= maxN) { caches++; return; } k = etages.length; etages.push([]); }
    etages[k].push([a, b]);
    noms.push(`<span class="cnom ${ok ? "" : "p"} ${droite ? "d" : ""}" style="grid-column:${a + 1}/${b + 2};grid-row:${k + 2}">${esc(e.titre)}</span>`);
  });
  const n = etages.length, lignes = [];
  const traits = periodes.filter(x => x.r[0] <= we && x.r[1] >= ws).map(x => {
    const s = x.r[0] < ws ? 0 : jours.indexOf(x.r[0]), f = x.r[1] > we ? 6 : jours.indexOf(x.r[1]);
    let k = lignes.findIndex(fin => fin < s);
    if (k < 0) { if (lignes.length >= maxT) { caches++; return ""; } k = lignes.length; lignes.push(f); } else lignes[k] = f;
    return `<i class="ctrait ${reserve(x.e) ? "r" : ""} ${x.r[0] < ws ? "" : "a"} ${x.r[1] > we ? "" : "z"}" data-t="${esc(x.e.type)}" style="grid-column:${s + 1}/${f + 2};grid-row:${n + k + 2}"></i>`;
  }).join("");
  const cases = jours.map((iso, i) => {
    const cls = [mois && iso.slice(0, 7) !== mois && "out", iso < t && "past", iso === t && "today", iso === S.calDay && "sel", i >= 5 && "we"].filter(Boolean).join(" ");
    return `<button class="day ${cls}" style="grid-column:${i + 1}" data-act="day" data-v="${iso}">${large ? `<small>${jourSemaine(iso)}</small>` : ""}<span class="num ${cercle[i] || ""}">${+iso.slice(8)}</span></button>`;
  }).join("");
  const plus = caches ? `<div class="plusN" style="grid-row:${n + lignes.length + 2}">+${caches}</div>` : "";
  return `<div class="week ${large ? "large" : ""}" style="grid-template-rows:${large ? 46 : 31}px ${n ? `repeat(${n}, 16px)` : ""} ${lignes.length ? `repeat(${lignes.length}, 5px)` : ""} ${caches ? "14px" : "4px"}">${cases}${noms.join("")}${traits}${plus}</div>`;
}

function renderCal() {
  const t = today();
  if (!S.calDay) S.calDay = t;
  if (!S.calMonth) S.calMonth = S.calDay.slice(0, 7);
  if (!S.calWeek) S.calWeek = lundi(S.calDay);
  const evs = S.evts.filter(e => catEvt(e) !== "Films"); // pas de films dans le calendrier
  const duJour = e => catEvt(e) === "Concerts" || evGenre(e) === "jour";
  // les concerts faits restent entourés dans les jours passés
  const ponctuels = evs.filter(e => duJour(e) && (actif(e) || e.statut === "Fait")).map(e => ({ e, j: joursEvt(e) })).filter(x => x.j.length)
    .sort((a, b) => reserve(b.e) - reserve(a.e) || a.j[0].localeCompare(b.j[0]) || String(a.e.titre).localeCompare(String(b.e.titre), "fr"));
  // ce qui finit le plus tôt en haut
  const periodes = evs.filter(e => !duJour(e) && actif(e)).map(e => ({ e, r: evRange(e) })).filter(x => x.r)
    .sort((a, b) => a.r[1].localeCompare(b.r[1]) || a.r[0].localeCompare(b.r[0]) || String(a.e.titre).localeCompare(String(b.e.titre), "fr"));

  let titre, corps;
  if (S.calMode === "Mois") {
    const [y, m] = S.calMonth.split("-").map(Number);
    const debutGrille = lundi(S.calMonth + "-01");
    const finMois = S.calMonth + "-" + String(new Date(y, m, 0).getDate()).padStart(2, "0");
    corps = `<div class="dows">${["L", "M", "M", "J", "V", "S", "D"].map(d => `<div class="dow">${d}</div>`).join("")}</div>`;
    for (let ws = debutGrille; ws <= finMois; ws = addDays(ws, 7)) corps += rangeeSemaine(ws, ponctuels, periodes, t, S.calMonth, false);
    titre = new Date(y, m - 1, 1).toLocaleDateString("fr-FR", { month: "long", year: "numeric" });
  } else {
    const a = S.calWeek, b = addDays(a, 6);
    const moisDe = iso => new Date(iso + "T12:00:00").toLocaleDateString("fr-FR", { month: "long" });
    titre = a.slice(5, 7) === b.slice(5, 7) ? `${+a.slice(8)} – ${+b.slice(8)} ${moisDe(b)}` : `${+a.slice(8)} ${moisDe(a)} – ${+b.slice(8)} ${moisDe(b)}`;
    corps = rangeeSemaine(a, ponctuels, periodes, t, "", true);
  }

  const types = [...new Set(periodes.map(x => x.e.type).filter(Boolean))];
  const st = e => Object.assign({ st: evState(e) }, e);
  const jour = ponctuels.filter(x => x.j.includes(S.calDay)).map(x => st(x.e))
    .concat(periodes.filter(x => x.r[0] <= S.calDay && S.calDay <= x.r[1]).map(x => st(x.e)).sort((a, b) => reserve(b) - reserve(a)));
  const titreJour = new Date(S.calDay + "T12:00:00").toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long" });
  const unite = S.calMode === "Mois" ? "Mois" : "Semaine";

  return `<div class="row"><div class="chips">${["Semaine", "Mois"].map(v =>
      `<button class="chip ${S.calMode === v ? "on" : ""}" data-act="calmode" data-v="${v}">${v}</button>`).join("")}${S.calDay !== today() ? `<button class="chip" data-act="cal-today">Aujourd’hui</button>` : ""}</div></div>
    <div class="calhead"><button class="ibtn" data-act="cal-prev" aria-label="${unite} précédent${unite === "Semaine" ? "e" : ""}">${ICON.prev}</button><b>${titre}</b><button class="ibtn go" data-act="cal-next" aria-label="${unite} suivant${unite === "Semaine" ? "e" : ""}">${ICON.next}</button></div>
    <div class="cal">${corps}</div>
    <div class="legend">${types.map(ty => `<span><i class="ctrait a z" data-t="${esc(ty)}"></i>${esc(ty)}</span>`).join("")}
      ${ponctuels.length ? `<span><i class="lrond cr"></i>réservé</span><span><i class="lrond cp"></i>pas réservé</span>` : ""}</div>
    <div class="dayhead">${titreJour}</div>
    ${jour.length ? listeEvts(jour) : '<div class="empty">Rien ce jour-là.</div>'}`;
}

const niveauEvt = e => e.niveau || niveauPrix(e.prix);
const imageEvt = e => e.image ? `<img src="${esc(e.image)}" referrerpolicy="no-referrer" alt="" loading="lazy" onerror="this.remove()">` : "";

// Carte (2 par ligne) : image avec le temps restant, titre sur 2 lignes, date, barre, lieu · prix
function evCard(e) {
  const [ic, date] = dateLigne(e), p = progression(e), h = tagCourt(e.st.label), t = today();
  // « jusqu'au 20 janv. 2027 » ne tient pas : année retirée quand toutes les dates sont à moins de 11 mois
  const quand = [e.debut, e.fin].every(d => !d || Math.abs(days(t, d)) < 330) ? date.replace(/ \d{4}(?!\d)/g, "") : date;
  return `<article class="card evc ${reserve(e) ? "reserve" : ""}" data-act="ev-pop" data-id="${esc(e.id)}">
    <div class="cover" data-t="${esc(e.type)}">${typeIc(e.type)}${imageEvt(e)}
      <div class="tags"><span class="tg t-${e.st.cls || "neutre"}">${esc(h)}</span>${reserve(e) ? '<span class="tg resa">✓ Réservé</span>' : ""}</div></div>
    <div class="evbody"><h3>${esc(e.titre || "(sans titre)")}</h3>
      <div class="quand">${ic}<span>${esc(quand)}</span></div>
      ${p !== null ? `<div class="prog ${e.st.cls === "urgent" ? "fin" : ""}"><i style="width:${p}%"></i></div>` : ""}
      <div class="evinfo"><div>${esc(lieuPrix(e))}</div></div></div></article>`;
}

// Une ligne par expo, pièce… : petite image, titre, lieu · prix, barre de temps, temps restant à droite.
// Pas de boutons : la toucher ouvre le mini pop-up.
function evLigne(e) {
  const p = progression(e), g = evGenre(e);
  const datee = g === "jour" || (e.debut && e.debut > today()); // la date compte plus que « Dans 3 sem. »
  const infos = [datee ? dateLigne(e)[1] : "", catEvt(e) === "Autres" && e.type !== "Autre" ? e.type : "", lieuPrix(e)].filter(Boolean).join(" · ");
  return `<div class="avi ${reserve(e) ? "resa" : ""}" data-act="ev-pop" data-id="${esc(e.id)}">
    <span class="avv" data-t="${esc(e.type)}">${IC_TYPE[e.type] || IC_TYPE.Autre}${imageEvt(e)}</span>
    <div class="avt"><b>${esc(e.titre || "(sans titre)")}</b><small>${esc(infos)}</small>${p !== null ? `<div class="prog ${e.st.cls === "urgent" ? "fin" : ""}"><i style="width:${p}%"></i></div>` : ""}</div>
    <div class="avd"><time class="${e.st.cls === "urgent" ? "ur" : ""}">${esc(tagCourt(e.st.label))}</time>${reserve(e) ? '<span class="avok">✓ Réservé</span>' : ""}</div></div>`;
}

// Concert ou festival : la date en grand. Réservé = cadre vert ; sinon discret (gris, pointillés).
function evConcert(e) {
  const t = today(), r = reserve(e) || e.statut === "Fait", d = e.debut || e.fin, tous = joursFestival(e), choisis = joursChoisis(e);
  const f = tous.length ? e.fin : d, moisDe = iso => MO[+iso.slice(5, 7) - 1];
  // année écrite seulement si le mois seul prêterait à confusion
  const an = d && (d < t ? d.slice(0, 4) !== t.slice(0, 4) : days(t, d) > 330) ? " " + d.slice(0, 4) : "";
  const quand = !d ? "<strong>?</strong>sans date" : f > d
    ? `${jourSemaine(d)}–${jourSemaine(f)}<strong>${+d.slice(8)}–${+f.slice(8)}</strong>${d.slice(0, 7) === f.slice(0, 7) ? moisDe(d) : moisDe(d) + "–" + moisDe(f)}${an}`
    : `${d === t ? '<span class="ur">auj.</span>' : jourSemaine(d)}<strong>${+d.slice(8)}</strong>${moisDe(d)}${an}`;
  const infos = [choisis.length && choisis.length < tous.length ? plur(choisis.length, "jour") + " sur " + tous.length : "", fmtHeure(e.heure), lieuPrix(e)].filter(Boolean).join(" · ");
  const billets = !r && e.billets && e.billets >= t ? `<small class="ur">${e.billets === t ? "Billets aujourd’hui" : "Billets dès le " + jourMois(e.billets)}</small>` : "";
  return `<div class="avc ${r ? "ok" : ""}" data-act="ev-pop" data-id="${esc(e.id)}"><div class="avj">${quand}</div>
    <div class="avt"><b>${esc(e.titre || "(sans titre)")}</b>${infos ? `<small>${esc(infos)}</small>` : ""}${billets}</div>
    ${reserve(e) ? '<span class="avok">✓ Réservé</span>' : ""}</div>`;
}

const TRIS = [["cat", "Par catégorie"], ["nom", "A → Z"]];
const LF_DEFAUT = { cat: "Toutes", pin: "Toutes" };

// En plus des filtres du haut : catégorie et épinglées (repliés derrière l'entonnoir)
function lfMatch(i) {
  const f = S.lf;
  return (f.cat === "Toutes" || i.cat === f.cat) && (f.pin === "Toutes" || epingle(i));
}

function renderListe(seg, apres) {
  const cats = ["Toutes"].concat([...new Set(S.idees.map(i => i.cat).filter(Boolean))].sort((a, b) => a.localeCompare(b, "fr")));
  const actif = S.tri !== "cat" || Object.keys(LF_DEFAUT).some(k => S.lf[k] !== LF_DEFAUT[k]);
  const ligne = (label, k, opts, icone) => `<div class="row"><span class="lbl">${label}</span><div class="chips">${opts.map(o =>
    `<button class="chip ${S.lf[k] === o ? "on" : ""}" data-act="lf" data-k="${k}" data-v="${esc(o)}">${icone && icone(o) ? `<span class="emoji">${icone(o)} </span>` : ""}${esc(o)}</button>`).join("")}</div></div>`;
  return `<div class="modebar"><div class="seg">${seg}</div>
      <input type="search" id="q" placeholder="Rechercher…" value="${esc(S.q)}">
      <button class="ibtn fbtn ${S.filt ? "open" : ""} ${actif ? "actif" : ""}" data-act="filt" title="Trier et filtrer" aria-label="Trier et filtrer">${ICON.filtre}</button></div>
    ${apres || ""}
    ${S.filt ? `<div class="fpanel">
      <div class="row"><span class="lbl">Trier</span><div class="chips">${TRIS.map(([k, l]) =>
        `<button class="chip ${S.tri === k ? "on" : ""}" data-act="tri" data-v="${k}">${l}</button>`).join("")}</div></div>
      ${ligne("Catégorie", "cat", cats, c => c === "Toutes" ? "" : catEmo(c))}
      ${ligne("Afficher", "pin", ["Toutes", "Épinglées"], o => o === "Épinglées" ? "📌" : "")}
      ${actif ? `<button class="link" data-act="lf-reset">Tout réinitialiser</button>` : ""}
    </div>` : ""}
    <div id="items">${renderItems()}</div>`;
}

// Catégorie d'un groupe : la plus fréquente parmi toutes ses idées.
function catGroupe(g) {
  const n = {};
  S.idees.forEach(i => { if (grp(i) === g && i.cat) n[i.cat] = (n[i.cat] || 0) + 1; });
  return Object.keys(n).sort((a, b) => n[b] - n[a])[0] || "";
}

function renderItems() {
  const q = S.q.trim().toLowerCase();
  const items = S.idees.filter(i => matches(i) && lfMatch(i) && (!q || (i.nom + " " + grp(i)).toLowerCase().includes(q)));
  if (!items.length) return S.idees.length ? '<div class="empty">Aucune idée pour ces filtres.</div>'
    : '<div class="empty">Pas encore d’idées.<div class="actions" style="justify-content:center;margin-top:12px"><button class="btn primary" data-act="new-idee">Ajouter une idée</button></div></div>';
  const nom = (a, b) => String(a.nom).localeCompare(String(b.nom), "fr");
  const ligne = (i, cls, avecGroupe) => { const on = epingle(i); return `<div class="item li ${cls || ""}" data-act="idee-pop" data-id="${esc(i.id)}"><div class="emo" data-c="${esc(i.cat)}">${catEmo(i.cat)}</div>${catIllu(i.cat)}
      <div class="txt">${esc(i.nom)}${avecGroupe && grp(i) ? `<span class="gm">${esc(grp(i))}</span>` : ""}</div>
      <button class="pact ${on ? "on" : ""}" data-act="pin" data-id="${esc(i.id)}" title="${on ? "Désépingler" : "Épingler"}" aria-label="${on ? "Désépingler" : "Épingler"} ${esc(i.nom)}" aria-pressed="${on}">${ICON.pin}</button></div>`; };

  // les épinglées d'abord, dans un bloc à part ; le reste en idées seules et en groupes repliables
  const pins = items.filter(epingle).sort(nom);
  const unites = entrees(items.filter(i => !epingle(i))).map(e => e.g
    ? { nom: e.g, g: e.g, cat: catGroupe(e.g), items: e.items.sort(nom) }
    : { nom: e.items[0].nom, cat: e.items[0].cat, i: e.items[0] });
  const parNom = (a, b) => String(a.nom).localeCompare(String(b.nom), "fr");
  unites.sort(S.tri === "cat" ? (a, b) => String(a.cat).localeCompare(String(b.cat), "fr") || parNom(a, b) : parNom);

  let cat = null;
  const reste = unites.map(u => {
    // en tri par catégorie, un petit intertitre à chaque nouvelle catégorie
    const titre = S.tri === "cat" && u.cat !== cat ? `<div class="ghead"><span class="emoji">${catEmo(u.cat)} </span>${esc(u.cat || "Sans catégorie")}</div>` : "";
    cat = u.cat;
    if (!u.g) return titre + ligne(u.i);
    const ouvert = !!S.open[u.g] || !!q;
    return titre + `<div class="item li grp ${ouvert ? "open" : ""}" data-act="grp" data-v="${esc(u.g)}" aria-expanded="${ouvert}">
        <div class="emo" data-c="${esc(u.cat)}">${catEmo(u.cat)}</div>${catIllu(u.cat)}<div class="txt">${esc(u.g)}</div>
        <span class="gn">${u.items.length}</span><span class="chev">›</span></div>` +
      (ouvert ? u.items.map(i => ligne(i, "sub")).join("") : "");
  }).join("");
  return `<div class="count">${plur(items.length, "idée")}</div>` +
    (pins.length ? `<div class="pinbloc"><div class="ghead"><span class="emoji">📌 </span>Épinglées</div>${pins.map(i => ligne(i, "", true)).join("")}</div>` : "") +
    (pins.length && unites.length && S.tri !== "cat" ? '<div class="ghead">Toutes les autres</div>' : "") + reste;
}

/* ---------- Adresses : à tester ou adorées, en liste ou sur une carte ---------- */
const EMO_ADR = { Restau: "🍽️", Bar: "🍸", Café: "☕", Musée: "🏛️", "Lieu à visiter": "📍", Boutique: "🛍️", Activité: "🎯" };
const adrEmo = c => EMO_ADR[c] || "🏷️"; // pas 📌 : réservé aux épinglées
const aPos = a => a.lat !== "" && a.lat != null && !isNaN(+a.lat) && +a.lat !== 0;
// catégories par défaut d'abord, puis celles créées au fil de l'eau
const adrCats = () => [...new Set((S.L.adrCat || []).concat(S.adresses.map(a => a.cat).filter(Boolean)))];
const adrVisibles = () => S.adresses.filter(a => (S.af.statut === "Tous" || a.statut === S.af.statut) &&
  (S.af.cat === "Toutes" || a.cat === S.af.cat) && prixOk(a.prix, S.af.prix));
const quoiChercher = a => encodeURIComponent([a.nom, a.adresse].filter(Boolean).join(" "));
const mapsUrl = a => lienSur(a.lien) || "https://www.google.com/maps/search/?api=1&query=" + quoiChercher(a);
const itineraire = a => "https://www.google.com/maps/dir/?api=1&destination=" + (aPos(a) ? a.lat + "," + a.lng : quoiChercher(a));
// lien Google Maps (partagé depuis l'appli Maps ou copié)
const estLienMaps = s => /maps[.]app[.]goo[.]gl|goo[.]gl[/]maps|google[.][a-z.]+[/]maps|maps[.]google[.]/i.test(s);

function renderAdresses() {
  const vis = adrVisibles();
  const cats = ["Toutes"].concat(adrCats().filter(c => S.adresses.some(a => a.cat === c)));
  const vues = basculeVue("aview", S.aview, [["Liste", ICON.list], ["Carte", ICON.map], ["Radar", ICON.radar]]);
  // Radar (3e vue, v1.5.0) : les sites à surveiller ; « Add » y ajoute un site
  if (S.aview === "Radar") return titrePage("adresses", "Adresses", "", "new-src") + vues + renderRadar();
  return titrePage("adresses", "Adresses") +
    blocAjout("adresses", "Ajouter une adresse", "aurl", "Coller un lien Maps…", "adr-extract", "ago", "new-adr") + vues +
    // en Liste, les filtres passent par les flèches ▾ des en-têtes du tableau
    (S.aview === "Liste" ? renderAdrListe() : "") +
    (S.aview === "Liste" ? "" : blocFiltres("adresses", [
      ["Statut", "statut", ["Tous"].concat(S.L.adrStatut), S.af, o => ({ Adoré: "♥", "À tester": "🔖" })[o], 1]]
      .concat(cats.length > 2 ? [["Type", "cat", cats, S.af, c => EMO_ADR[c], 4]] : [])
      .concat([["Prix", "prix", PRIX_CHOIX, S.af, null, 5]])) + renderCarte(vis));
}

// dist : distance affichée à la place du prix (liste « les plus proches »)
function adrLigne(a, dist) {
  const on = epingle(a);
  const meta = [a.style, a.ville].filter(Boolean).join(" · ");
  // toucher la ligne : mini pop-up (Maps, itinéraire, épingler, modifier…)
  return `<div class="item li adr" data-act="adr-pop" data-id="${esc(a.id)}"><div class="emo" data-c="${esc(a.cat)}">${adrEmo(a.cat)}</div>
    <div class="txt">${esc(a.nom)}${meta ? `<span class="gm">${esc(meta)}</span>` : ""}</div>
    ${a.statut === "Adoré" ? '<span class="heart" title="Adoré">♥</span>' : ""}
    ${on ? `<span class="pinmark" aria-label="Épinglée">${ICON.pin}</span>` : ""}
    ${dist || a.prix ? `<span class="when">${esc(dist || a.prix)}</span>` : ""}</div>`;
}

/* Liste des adresses façon tableur (v1.4.0) :
   en-têtes de colonnes collés en haut (Nom, Style, Prix, Statut), une flèche ▾ sur chacun
   pour trier et filtrer ; puis une carte séparée par type (Restau, Bar…) à la couleur du type. */
const ACOLS = [["nom", "Nom", ""], ["style", "Style", ""], ["prix", "€", "r"], ["statut", "Statut", "c"]];
const ACOL_NOM = { cat: "Type", style: "Style", prix: "Prix", statut: "Statut" };
const prixRang = p => { const r = S.L.budget.indexOf(p); return r < 0 ? 9 : r; };
// prix en points : ●●○ (Gratuit = 0)
const prixPoints = p => { const n = prixRang(p); return n === 9 ? "" : n ? `<span class="dots">${"●".repeat(n)}<i>${"●".repeat(3 - n)}</i></span>` : `<span class="gratuit">Gratuit</span>`; }; // au lieu d'un « 0 » isolé
const statutPastille = s => s ? `<span class="pst ${s === "Adoré" ? "a" : ""}">${esc(s)}</span>` : "";
const acolActifs = () => Object.keys(S.acol).filter(k => S.acol[k].length);
function adrTableau() {
  const q = S.acol;
  const vis = S.adresses.filter(a => Object.keys(q).every(k => !q[k].length || q[k].includes(a[k] || "")));
  const { k, s } = S.atri;
  return vis.sort((a, b) => s * (k === "prix" ? prixRang(a.prix) - prixRang(b.prix)
    : String(a[k] || "").localeCompare(String(b[k] || ""), "fr", { numeric: true })) ||
    String(a.nom).localeCompare(String(b.nom), "fr"));
}
const ACG = '<colgroup><col><col class="cst"><col class="cpx"><col class="cstat"></colgroup>';
const adrRang = a => `<tr data-act="adr-pop" data-id="${esc(a.id)}"><td>${esc(a.nom)}</td><td>${esc(a.style || "")}</td>
  <td class="r">${prixPoints(a.prix)}</td><td class="c">${statutPastille(a.statut)}</td></tr>`;
const adrCarte = (cls, c, titre, l) => `<div class="tcarte ${cls}"${c !== null ? ` data-c="${esc(c)}"` : ""}>
  <div class="tband">${titre}<span class="nb">${l.length}</span></div><table>${ACG}<tbody>${l.map(adrRang).join("")}</tbody></table></div>`;

function renderAdrListe() {
  if (!S.adresses.length) return `<div class="empty"><span class="big">📍</span>Aucune adresse pour l’instant.<br>Dans Google Maps : Partager → Copier le lien, puis colle-le ici.</div>`;
  const vis = adrTableau();
  const ent = ACOLS.map(([k, l, cl]) => {
    const actif = k === "nom" ? S.acol.cat.length : S.acol[k].length;
    return `<th class="${cl} ${actif ? "f" : ""}" data-act="acol" data-k="${k}">${l}<span class="ar">${actif ? "▼" : "▾"}</span></th>`;
  }).join("");
  const filtres = acolActifs().map(k => `<button class="chip on" data-act="acol-raz" data-k="${k}">${ACOL_NOM[k]} : ${esc(S.acol[k].join(", "))} ✕</button>`).join("");
  const pins = vis.filter(epingle), autres = vis.filter(a => !epingle(a));
  const cats = adrCats().concat(autres.some(a => !a.cat) ? [""] : []);
  const cartes = (pins.length ? adrCarte("pin", null, `<span class="emoji garde">📌 </span>Épinglées`, pins) : "") +
    cats.map(c => { const l = autres.filter(a => (a.cat || "") === c); return l.length ? adrCarte("", c, `<span class="emoji garde">${adrEmo(c)} </span>${esc(c || "Sans catégorie")}`, l) : ""; }).join("");
  return (filtres ? `<div class="afiltres">${filtres}</div>` : "") +
    `<div class="tentete"><table>${ACG}<thead><tr>${ent}</tr></thead></table></div>` +
    `<div class="tcartes">${cartes || '<div class="empty">Aucune adresse pour ces filtres.</div>'}</div>`;
}

// Feuille du bas d'une colonne : trier, et garder seulement certaines valeurs (plusieurs choix)
let feuilleCol = null; // { k, sel }
function ouvrirFeuilleCol(k) {
  const fk = k === "nom" ? "cat" : k; // la colonne Nom filtre par type
  feuilleCol = { k, fk, sel: S.acol[fk].slice() };
  afficherFeuilleCol();
}
function afficherFeuilleCol() {
  const { k, fk, sel } = feuilleCol;
  let vals = [...new Set(S.adresses.map(a => a[fk] || "").filter(Boolean))];
  vals = fk === "cat" ? adrCats().filter(c => vals.includes(c)) : fk === "prix" ? vals.sort((a, b) => prixRang(a) - prixRang(b))
    : vals.sort((a, b) => a.localeCompare(b, "fr"));
  const [asc, desc] = k === "prix" ? ["Moins cher", "Plus cher"] : ["A → Z", "Z → A"];
  const t = S.atri;
  form = null; popup = null;
  $("#modal").innerHTML = `<div class="overlay" data-act="close-bg"><div class="sheet fcol">
    <h2>${k === "nom" ? "Nom et type" : ACOLS.find(c => c[0] === k)[1]}</h2>
    <div class="lbl">Trier</div><div class="chips">
      <button class="chip ${t.k === k && t.s > 0 ? "on" : ""}" data-act="acol-tri" data-v="1">↑ ${asc}</button>
      <button class="chip ${t.k === k && t.s < 0 ? "on" : ""}" data-act="acol-tri" data-v="-1">↓ ${desc}</button></div>
    ${vals.length ? `<div class="lbl">${fk === "cat" ? "Garder seulement ces types" : "Garder seulement"}</div><div class="chips">${vals.map(v =>
      `<button class="chip ${sel.includes(v) ? "on" : ""}" data-act="acol-val" data-v="${esc(v)}">${fk === "cat" ? `<span class="emoji">${adrEmo(v)} </span>` : ""}${esc(v)}</button>`).join("")}</div>` : ""}
    <div class="foot"><button class="btn" data-act="acol-vide">Réinitialiser</button><button class="btn primary" data-act="acol-ok">Appliquer</button></div>
  </div></div>`;
}

function renderCarte(vis) {
  const sans = vis.filter(a => !aPos(a)).length;
  return `<div class="mapbar"><button class="btn sm" data-act="locate">${ICON.target} Autour de moi</button>
      ${sans ? `<button class="link meta" data-act="sanspos">${plur(sans, "adresse")} sans position</button>` : ""}</div>
    <div id="map"></div><div id="near"></div>`;
}

/* carte : Leaflet + OpenStreetMap, chargés seulement quand on ouvre la carte (version fixe) */
let leafletLib = null, LMAP = null, moiMk = null, MOI = null;
function loadLeaflet() {
  return leafletLib || (leafletLib = new Promise((ok, ko) => {
    const base = "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/";
    const css = document.createElement("link");
    // integrity : empreinte du fichier, le navigateur refuse une copie modifiée chez cdnjs
    css.rel = "stylesheet"; css.href = base + "leaflet.min.css"; css.crossOrigin = "anonymous";
    css.integrity = "sha512-h9FcoyWjHcOcmEVkxOfTLnmZFWIH0iZhZT1H2TbOq55xssQGEJHEaIm+PgoUaZbRvQTNTluNOEfb1ZRy6D3BOw==";
    document.head.appendChild(css);
    const s = document.createElement("script");
    s.crossOrigin = "anonymous";
    s.integrity = "sha512-puJW3E/qXDqYp9IfhAI54BJEaWIfloJ7JWs7OeD5i6ruC9JZL1gERT1wjtwXFlh7CjE7ZJ+/vcRZRkIYIb6p4g==";
    s.src = base + "leaflet.min.js";
    s.onload = () => ok(window.L);
    s.onerror = () => { leafletLib = null; ko(new Error("carte indisponible")); };
    document.head.appendChild(s);
  }));
}
function fermerCarte() { if (LMAP) { LMAP.remove(); LMAP = null; moiMk = null; } }

async function drawMap() {
  const el = $("#map");
  if (!el) return;
  let L;
  try { L = await loadLeaflet(); } catch (e) {
    el.innerHTML = '<div class="empty">Carte indisponible : pas de réseau ?<div class="actions" style="justify-content:center;margin-top:10px"><button class="btn sm" data-act="carte-retry">Réessayer</button></div></div>';
    return;
  }
  if (!document.body.contains(el)) return;
  fermerCarte();
  const pts = adrVisibles().filter(aPos);
  LMAP = L.map(el, { zoomControl: false });
  L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", { maxZoom: 19, attribution: "© OpenStreetMap" }).addTo(LMAP);
  pts.forEach(a => L.circleMarker([+a.lat, +a.lng], { radius: 8, weight: 2, color: "#fff", fillOpacity: 1,
    fillColor: a.statut === "Adoré" ? "#ff641f" : "#4e69c6" }).bindPopup(popupAdr(a)).addTo(LMAP));
  if (MOI) { addMoi(); LMAP.setView(MOI, 15); }
  else if (pts.length) LMAP.fitBounds(L.latLngBounds(pts.map(a => [+a.lat, +a.lng])), { padding: [30, 30], maxZoom: 15 });
  else LMAP.setView([48.8566, 2.3522], 12);
  renderNear();
}

function popupAdr(a) {
  return `<b>${esc(a.nom)}</b>${a.statut === "Adoré" ? ' <span style="color:#ff641f">♥</span>' : ""}<br>
    <span>${esc([a.style, a.ville, a.prix].filter(Boolean).join(" · "))}</span><br>
    <a href="${esc(itineraire(a))}" target="_blank" rel="noopener">Itinéraire</a> · <button class="link" data-act="edit-adr" data-id="${esc(a.id)}">Modifier</button>`;
}

function addMoi() {
  if (!LMAP || !MOI) return;
  if (moiMk) moiMk.remove();
  moiMk = window.L.circleMarker(MOI, { radius: 7, weight: 3, color: "#fff", fillColor: "#1f8a5b", fillOpacity: 1 }).addTo(LMAP).bindTooltip("Toi");
}

function locate(btn) {
  if (!navigator.geolocation) return toast("Position indisponible sur cet appareil");
  btn.disabled = true;
  navigator.geolocation.getCurrentPosition(p => {
    btn.disabled = false;
    MOI = [p.coords.latitude, p.coords.longitude];
    addMoi(); if (LMAP) LMAP.setView(MOI, 15);
    renderNear();
  }, () => { btn.disabled = false; toast("Position refusée ou indisponible ici"); },
  { enableHighAccuracy: true, timeout: 10000, maximumAge: 60000 });
}

// distance à vol d'oiseau, en km
function dist(p, q) {
  const r = x => x * Math.PI / 180;
  const a = Math.sin(r(q[0] - p[0]) / 2) ** 2 + Math.cos(r(p[0])) * Math.cos(r(q[0])) * Math.sin(r(q[1] - p[1]) / 2) ** 2;
  return 12742 * Math.asin(Math.sqrt(a));
}
const fmtDist = d => d < 1 ? Math.max(50, Math.round(d * 20) * 50) + " m" : d.toFixed(1).replace(".", ",") + " km";

function renderNear() {
  const box = $("#near");
  if (!box) return;
  if (!MOI) { box.innerHTML = ""; return; }
  const proches = adrVisibles().filter(aPos).map(a => ({ a, d: dist(MOI, [+a.lat, +a.lng]) })).sort((x, y) => x.d - y.d).slice(0, 6);
  box.innerHTML = proches.length ? '<div class="ghead">Les plus proches</div>' + proches.map(x => adrLigne(x.a, fmtDist(x.d))).join("") : "";
}

async function togglePinAdr(id) {
  const a = S.adresses.find(x => x.id === id);
  a.epingle = epingle(a) ? "" : "oui";
  render();
  vibre("ok"); toast(a.epingle ? "📌 Épinglée" : "Désépinglée");
  ecrireChamps("adresses", a, { epingle: a.epingle });
}

async function extractAdr(text) {
  const mots = String(text || "").split("\n").join(" ").split(" ");
  const url = mots.find(w => /^https?:\/\/./i.test(w));
  if (!url) return toast("Colle un lien qui commence par http");
  const dup = S.adresses.find(a => a.lien === url);
  if (dup) { toast("Déjà dans tes adresses"); return openForm("adr", dup); }
  const btn = $("#ago");
  if (btn) { btn.disabled = true; btn.textContent = "Lecture…"; }
  try {
    const out = await call("extractPlace", url);
    const infos = out.infos; delete out.infos;
    openForm("adr", out, infos);
  } catch (e) {
    openForm("adr", { lien: url, statut: "À tester" }, ["Lecture impossible : complète à la main."]);
  } finally { if (btn) { btn.disabled = false; btn.textContent = "Lire"; } }
}

/* ---------- Radar : les sites à surveiller ---------- */
const EMO_SRC = { "Salles de concert": "🎸", "Sites d’info": "📰", "Salles de spectacle": "🎭", Ciné: "🎬", Musées: "🏛️" };
// catégories par défaut d'abord, puis celles créées au fil de l'eau
function srcCats() {
  return [...new Set((S.L.srcCat || []).concat(S.sources.map(s => s.cat).filter(Boolean).sort((a, b) => a.localeCompare(b, "fr"))))];
}
const domaine = u => String(u).replace(/^https?:\/\/(www[.])?/i, "").replace(/\/$/, "");

function renderRadar() {
  const groupes = srcCats().map(c => ({ cat: c, items: S.sources.filter(s => s.cat === c) })).filter(g => g.items.length);
  return `<div class="radar-bar">
      <button class="btn primary" data-act="prompt">${ICON.spark} Demander à une IA</button>
    </div>` +
    (groupes.length ? groupes.map(g => `<div class="card srcg">
      <div class="srch"><div class="emo" data-c="${esc(g.cat)}">${EMO_SRC[g.cat] || "📌"}</div>
        <h3>${esc(g.cat)}<small>${g.items.length}</small></h3>
        <button class="btn" data-act="open-cat" data-v="${esc(g.cat)}">Tout ouvrir</button></div>
      ${g.items.map(s => `<div class="src">
        <a class="srcl" href="${esc(lienSur(s.lien))}" target="_blank" rel="noopener"><b>${esc(s.nom)}</b><span>${esc(s.notes || domaine(s.lien))}</span></a>
        <button class="ibtn sm" data-act="edit-src" data-id="${esc(s.id)}" title="Modifier" aria-label="Modifier">${ICON.edit}</button>
        <a class="ibtn sm go" href="${esc(lienSur(s.lien))}" target="_blank" rel="noopener" title="Ouvrir" aria-label="Ouvrir ${esc(s.nom)}">${ICON.next}</a>
      </div>`).join("")}</div>`).join("")
    : `<div class="empty"><span class="big">📡</span>Aucun site pour l’instant.<br>Ajoute les salles, musées et sites que tu consultes souvent.</div>`);
}

// Ouvre tous les sites d'une catégorie. Si le navigateur bloque l'ouverture groupée,
// on propose de les ouvrir un par un (chaque appui compte comme un clic autorisé).
function openCat(cat) {
  const liste = S.sources.filter(s => s.cat === cat && s.lien);
  const bloques = [];
  liste.forEach(s => {
    const w = window.open(lienSur(s.lien) || "about:blank", "_blank");
    if (w) { try { w.opener = null; } catch (e) { /* autre origine */ } } else bloques.push(s);
  });
  if (!bloques.length) return toast(plur(liste.length, "onglet") + " ouvert" + (liste.length > 1 ? "s" : ""));
  form = null;
  $("#modal").innerHTML = `<div class="overlay" data-act="close-bg"><div class="sheet">
    <h2>${esc(cat)}</h2>
    <div class="infos">Ton navigateur a bloqué l’ouverture groupée. Touche chaque site ci-dessous, ou autorise les pop-ups pour cette appli.</div>
    ${bloques.map(s => `<a class="item" href="${esc(lienSur(s.lien))}" target="_blank" rel="noopener" data-act="opened">
      <div class="txt">${esc(s.nom)}<div class="meta">${esc(domaine(s.lien))}</div></div>${ICON.next}</a>`).join("")}
    <div class="foot"><span></span><button class="btn" data-act="close">Fermer</button></div>
  </div></div>`;
}

/* ---------- prompt pour une IA ---------- */
const QUAND = [["soir", "Ce soir"], ["demain", "Demain"], ["we", "Ce week-end"], ["semaine", "Cette semaine"], ["mois", "Ce mois-ci"], ["3mois", "Les 3 prochains mois"]];
const QUOI = [["voir", "Ce que je peux voir ou faire"], ["inscr", "Les inscriptions et billetteries ouvertes"], ["deux", "Les deux"]];

function openPrompt() {
  form = null;
  const sel = (id, opts, v) => `<select id="${id}">${opts.map(([k, l]) => `<option value="${k}" ${k === v ? "selected" : ""}>${esc(l)}</option>`).join("")}</select>`;
  $("#modal").innerHTML = `<div class="overlay" data-act="close-bg"><div class="sheet" id="pform">
    <h2>Demander à une IA</h2>
    <div class="field"><label>Sites à lui faire lire</label><div class="checks">${srcCats().filter(c => S.sources.some(s => s.cat === c)).map(c =>
      `<label><input type="checkbox" name="pc" value="${esc(c)}" checked> ${esc(c)}</label>`).join("")}</div></div>
    <div class="grid2">
      <div class="field"><label for="p_quand">Quand</label>${sel("p_quand", QUAND, "soir")}</div>
      <div class="field"><label for="p_avec">Avec qui</label>${sel("p_avec", [["", "Peu importe"]].concat(S.L.avec.map(a => [a, a])), S.f.avec)}</div>
    </div>
    <div class="grid2">
      <div class="field"><label for="p_quoi">Je cherche</label>${sel("p_quoi", QUOI, "voir")}</div>
      <div class="field"><label for="p_budget">Budget</label>${sel("p_budget", [["", "Peu importe"], ["gratuit", "Gratuit seulement"], ["20", "Moins de 20 €"], ["50", "Moins de 50 €"]], "")}</div>
    </div>
    <div class="field"><label for="p_plus">Précisions</label><input type="text" id="p_plus" placeholder="ex. plutôt jazz, pas trop tard, près de Bastille…"></div>
    <div class="field"><label for="p_out">Texte à coller dans l’IA</label><textarea id="p_out" class="pout" readonly></textarea></div>
    <div class="foot"><button class="btn" data-act="close">Fermer</button>${S.sources.length ? `<button class="btn primary" data-act="copy-prompt">Copier le texte</button>` : `<button class="btn primary" disabled>Ajoute d’abord des sites</button>`}</div>
  </div></div>`;
  majPrompt();
}

function fmtLong(iso) { return new Date(iso + "T12:00:00").toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long", year: "numeric" }); }

function periode(k) {
  const t = today(), dow = new Date(t + "T12:00:00").getDay();
  const du = (a, b) => `du ${fmtLong(a)} au ${fmtLong(b)}`;
  if (k === "soir") return `ce soir, ${fmtLong(t)}`;
  if (k === "demain") return `demain, ${fmtLong(addDays(t, 1))}`;
  if (k === "we") {
    if (dow === 0) return `aujourd’hui, ${fmtLong(t)} (dimanche)`;
    const sam = dow === 6 ? t : addDays(t, 6 - dow);
    return `ce week-end, ${du(sam, addDays(sam, 1))}`;
  }
  if (k === "semaine") return `cette semaine, ${du(t, addDays(t, dow === 0 ? 0 : 7 - dow))}`;
  if (k === "mois") { const [y, m] = t.split("-").map(Number); return `ce mois-ci, ${du(t, `${y}-${String(m).padStart(2, "0")}-${String(new Date(y, m, 0).getDate()).padStart(2, "0")}`)}`; }
  return `dans les 3 prochains mois, ${du(t, addDays(t, 90))}`;
}

function buildPrompt() {
  const cats = [...document.querySelectorAll('input[name="pc"]:checked')].map(c => c.value);
  const v = id => $("#" + id).value;
  const sites = cats.map(c => `## ${c}\n` + S.sources.filter(s => s.cat === c).map(s => `- ${s.nom} : ${s.lien}${s.notes ? " (" + s.notes + ")" : ""}`).join("\n")).join("\n\n");
  const quoi = v("p_quoi");
  const avec = { Solo: "seul", Couple: "en couple", Amis: "entre amis" }[v("p_avec")];
  const budget = { gratuit: "uniquement des choses gratuites", 20: "moins de 20 € par personne", 50: "moins de 50 € par personne" }[v("p_budget")];
  const lignes = [
    "Tu m’aides à choisir mes sorties à Paris. Ouvre chacune des pages ci-dessous et lis leur programmation à jour (concerts, spectacles, films, expositions, événements…).",
    "", sites, "",
    "Ce que je veux savoir, pour " + periode(v("p_quand")) + (avec ? ", " + avec : "") + " :"
  ];
  if (quoi !== "inscr") lignes.push("- ce que je peux aller voir ou faire sur cette période ;");
  if (quoi !== "voir") lignes.push("- les événements dont les inscriptions ou la billetterie sont ouvertes en ce moment, ouvrent bientôt ou ferment bientôt (avec les dates).");
  if (budget) lignes.push("Budget : " + budget + ".");
  if (v("p_plus").trim()) lignes.push("Précisions : " + v("p_plus").trim());
  lignes.push("", "Pour chaque proposition, donne : le nom, le lieu, la date et l’heure, le prix, s’il reste des places, et le lien direct. Classe par date, et mets en premier ce qui est le plus immanquable.",
    "Si une page est inaccessible ou ne donne pas l’info, dis-le clairement au lieu de deviner.");
  return lignes.join("\n");
}
function majPrompt() { const o = $("#p_out"); if (o) o.value = buildPrompt(); }

async function copyPrompt() {
  const ta = $("#p_out");
  try { await navigator.clipboard.writeText(ta.value); }
  catch (e) { ta.removeAttribute("readonly"); ta.select(); document.execCommand("copy"); ta.setAttribute("readonly", ""); }
  closeForm(); toast("Copié : colle-le dans ton IA");
}

/* ---------- bloc-notes ---------- */
let notesT = null, notesSale = false;
function renderNotes() {
  // Notes s'ouvre depuis les Paramètres (v1.5.0) : flèche ‹ pour revenir à la section d'avant
  return `<div class="ptitle"><button class="gear" data-act="notes-retour" title="Retour" aria-label="Retour">${ICON.prev}</button><h2>Notes</h2></div>
    <div class="notesbar"><span class="meta" id="nstate">${notesSale ? "Modifié…" : "Enregistré automatiquement"}</span></div>
    <textarea class="notes" id="notes" placeholder="Une idée en vrac, un resto conseillé, un film à voir…">${esc(S.notes)}</textarea>`;
}
function noteChanged(v) {
  S.notes = v; notesSale = true;
  const st = $("#nstate"); if (st) st.textContent = "Modifié…";
  clearTimeout(notesT); notesT = setTimeout(saveNotesNow, 1200);
}
async function saveNotesNow() {
  clearTimeout(notesT);
  if (!notesSale) return;
  notesSale = false;
  try {
    await call("saveNotes", S.notes);
    const st = $("#nstate"); if (st && !notesSale) st.textContent = "Enregistré ✓";
  } catch (e) { notesSale = true; }
}

// anim = true : les cartes apparaissent en cascade (changement d'onglet, nouveau tirage…).
// Hauteur de l'en-tête de l'appli (collé en haut) : les en-têtes du tableau se collent juste dessous
function hauteurEntete() {
  const h = document.querySelector("header");
  if (h) document.documentElement.style.setProperty("--hdr", h.offsetHeight + "px");
}
window.addEventListener("resize", hauteurEntete);

function render(anim) {
  document.body.classList.toggle("pret", !!S.pret); // la barre d'onglets du bas n'apparaît qu'une fois connecté
  if (!S.pret) { if (!uid && auth) renderConnexion(); return; }
  // ancien onglet Radar (avant v1.5.0) : c'est maintenant la 3e vue d'Adresses
  if (S.tab === "radar") { S.tab = "adresses"; S.aview = "Radar"; }
  document.querySelectorAll("[data-tab]").forEach(b => b.classList.toggle("on", b.dataset.tab === S.tab));
  const main = $("#main");
  main.classList.remove("anim");
  fermerCarte();
  main.innerHTML = S.tab === "idees" ? renderIdees() : S.tab === "evts" ? renderEvts() : S.tab === "adresses" ? renderAdresses() :
    renderNotes();
  if (S.tab === "adresses" && S.aview === "Carte") drawMap();
  hauteurEntete();
  if (anim) {
    main.querySelectorAll(".card,.item").forEach((el, i) => { el.style.animationDelay = Math.min(i, 12) * 55 + "ms"; });
    void main.offsetWidth; // relance l'animation
    main.classList.add("anim");
  }
  // nouveau tirage : les 3 cartes d'idées se retournent l'une après l'autre
  if (S.retourne) {
    S.retourne = false;
    main.querySelectorAll(".pgrid .card.pc").forEach((el, i) => { el.style.animationDelay = i * 90 + "ms"; el.classList.add("retourne"); });
  }
}

/* ---------- 5. Formulaires ---------- */
const F_IDEE = [
  ["nom", "Activité", "text"], ["cat", "Catégorie", "cat"], ["groupe", "Groupe (facultatif)", "groupe"], ["avec", "Avec qui", "checks", "avec"],
  ["duree", "Durée", "select", "duree", "half"], ["lieu", "Lieu", "select", "lieu", "half"],
  ["ie", "Intérieur / extérieur", "select", "ie", "half"], ["budget", "Niveau de prix", "select", "budget", "half"],
  ["energie", "Énergie", "select", "energie", "half"], ["derniere", "Dernière fois", "date", "", "half"],
  ["notes", "Notes", "textarea"]
];
const F_EVT = [
  ["titre", "Titre", "text"], ["lien", "Lien", "url"],
  ["type", "Type", "select", "type", "half"], ["zone", "Zone", "select", "zone", "half"],
  ["lieu", "Nom du lieu", "text"], ["adresse", "Adresse", "text"],
  ["debut", "Début", "date", "", "half"], ["fin", "Fin", "date", "", "half"],
  ["prix", "Prix en €", "text", "", "half"], ["niveau", "Niveau de prix", "select", "budget", "half"],
  ["statut", "Statut", "select", "statut", "half"], ["heure", "Heure (si réservé)", "time", "", "half"],
  ["billets", "Ouverture de la billetterie", "date"],
  ["avec", "Avec qui", "checks", "avec"], ["desc", "Description", "textarea"]
];
const F_FILM = [["titre", "Titre", "text"], ["sortie", "Date de sortie", "date"], ["lien", "Lien", "url"]];
const F_SRC = [["nom", "Nom", "text"], ["lien", "Lien", "url"], ["cat", "Catégorie", "srccat"], ["notes", "Notes", "textarea"]];
const F_ADR = [
  ["nom", "Nom", "text"], ["cat", "Catégorie", "adrcat", "", "half"], ["style", "Style", "style", "", "half"],
  ["adresse", "Adresse", "text"], ["prix", "Niveau de prix", "select", "budget", "half"], ["statut", "Statut", "select", "adrStatut", "half"],
  ["lien", "Lien (Google Maps ou site)", "url"], ["notes", "Notes", "textarea"]
];
// Ce qui change d'un type de fiche à l'autre (« supprime » : message après suppression)
const KINDS = {
  idee: { fields: F_IDEE, save: "saveIdee", del: "deleteIdee", arr: "idees", req: "nom", nouveau: "Nouvelle idée", vide: "Donne un nom à l’activité", supprime: "Idée supprimée" },
  evt: { fields: F_EVT, save: "saveEvt", del: "deleteEvt", arr: "evts", req: "titre", nouveau: "Nouvel événement", vide: "Donne un titre à l’événement", supprime: "Événement supprimé" },
  film: { fields: F_FILM, arr: "medias", req: "titre", nouveau: "Nouveau film", vide: "Donne un titre au film" }, // enregistré par enregistrerFilm
  src: { fields: F_SRC, save: "saveSource", del: "deleteSource", arr: "sources", req: "nom", nouveau: "Nouveau site", vide: "Donne un nom au site", supprime: "Site supprimé" },
  adr: { fields: F_ADR, save: "saveAdresse", del: "deleteAdresse", arr: "adresses", req: "nom", nouveau: "Nouvelle adresse", vide: "Donne un nom à l’adresse", supprime: "Adresse supprimée" }
};
let form = null;

function fieldHtml([k, label, type, src], v) {
  const id = "f_" + k;
  let input;
  if (type === "select") input = `<select id="${id}"><option value="">— Aucun —</option>${S.L[src].concat(v && !S.L[src].includes(v) ? v : []).map(o => `<option ${o === v ? "selected" : ""}>${esc(o)}</option>`).join("")}</select>`;
  else if (type === "checks") input = `<div class="checks">${S.L[src].map(o => `<label><input type="checkbox" name="${id}" value="${esc(o)}" ${list(v).includes(o) ? "checked" : ""}> ${esc(o)}</label>`).join("")}</div>`;
  else if (type === "textarea") input = `<textarea id="${id}">${esc(v)}</textarea>`;
  else if (type === "cat" || type === "srccat") {
    // liste proposée + saisie libre : une nouvelle catégorie se crée en la tapant
    const cats = type === "cat" ? [...new Set(S.L.cat.concat(S.idees.map(i => i.cat).filter(Boolean)))] : srcCats();
    input = `<input type="text" id="${id}" list="cats" value="${esc(v)}" placeholder="Choisis ou tape une nouvelle catégorie"><datalist id="cats">${cats.map(c => `<option value="${esc(c)}">`).join("")}</datalist>`;
  } else if (type === "adrcat" || type === "style") {
    // catégorie d'adresse ou style (indien, bistrot, art…) : propositions + saisie libre
    const opts = type === "adrcat" ? adrCats() : [...new Set(S.adresses.map(a => a.style).filter(Boolean))].sort((a, b) => a.localeCompare(b, "fr"));
    input = `<input type="text" id="${id}" list="l_${type}" value="${esc(v)}" placeholder="${type === "style" ? "ex. indien, bistrot, art" : "Choisis ou tape"}"><datalist id="l_${type}">${opts.map(c => `<option value="${esc(c)}">`).join("")}</datalist>`;
  } else if (type === "groupe") {
    // sous-catégorie : au tirage, toutes les idées d'un groupe comptent pour une seule
    const gs = [...new Set(S.idees.map(grp).filter(Boolean))].sort((a, b) => a.localeCompare(b, "fr"));
    input = `<input type="text" id="${id}" list="grps" value="${esc(v)}" placeholder="ex. Balade dans Paris"><datalist id="grps">${gs.map(g => `<option value="${esc(g)}">`).join("")}</datalist>`;
  } else input = `<input type="${type}" id="${id}" value="${esc(v)}">`;
  return `<div class="field" data-champ="${k}"><label for="${id}">${label}</label>${input}</div>`;
}

// coller : la page n'a pas pu être lue (ex. Shotgun), le bloc « coller le texte » s'ouvre directement.
function openForm(kind, obj, infos, coller) {
  if (kind === "evt") obj = separerLieu(Object.assign({}, obj));
  const fields = KINDS[kind].fields;
  form = { kind, fields, base: Object.assign({}, obj) };
  let html = "", half = [];
  const flush = () => { if (half.length) { html += `<div class="grid2">${half.join("")}</div>`; half = []; } };
  fields.forEach(f => { const h = fieldHtml(f, obj[f[0]]); if (f[4] === "half") half.push(h); else { flush(); html += h; } });
  flush();
  const titre = obj.id ? "Modifier" : KINDS[kind].nouveau;
  const notes = (infos || []).filter(Boolean);
  $("#modal").innerHTML = `<div class="overlay" data-act="close-bg"><div class="sheet">
    <h2>${titre}</h2>
    ${notes.length ? `<div class="infos">${notes.map(esc).join("<br>")}</div>` : ""}
    ${kind === "evt" ? `<details class="paste" ${coller ? "open" : ""}><summary>Compléter en collant le texte de la page</summary>
      <textarea id="f_texte" placeholder="Colle ici le texte de la page de l’événement"></textarea>
      <button class="btn sm" data-act="parse-texte">Compléter la fiche</button>
      <div class="meta">Sur le téléphone : appui long sur la page → Tout sélectionner → Copier. Seules les cases vides sont remplies.</div></details>` : ""}
    ${html}
    <div class="foot">
      ${obj.id ? `<button class="link sup" data-act="delete">Supprimer</button>` : "<span></span>"}
      <span style="display:flex;gap:8px"><button class="btn" data-act="close">Annuler</button><button class="btn primary" data-act="save">Enregistrer</button></span>
    </div></div></div>`;
  champBilletterie();
}
// « Ouverture de la billetterie » : seulement pour un concert ou un festival
function champBilletterie() {
  const b = $('#modal [data-champ="billets"]');
  if (b) b.hidden = catEvt({ type: $("#f_type").value }) !== "Concerts";
}
// Film : les champs viennent des deux applis
const objForm = (kind, id) => {
  const o = S[KINDS[kind].arr].find(x => x.id === id);
  if (kind !== "film" || !o) return o;
  const i = infoFilm(id);
  return { id, titre: o.titre, sortie: JOUR_ISO.test(i.sortie || "") ? i.sortie : "", lien: i.lien || "" };
};

function readForm() {
  const o = Object.assign({}, form.base);
  form.fields.forEach(([k, , type]) => {
    if (type === "checks") o[k] = [...document.querySelectorAll(`input[name="f_${k}"]:checked`)].map(c => c.value).join(", ");
    else o[k] = $("#f_" + k).value.trim();
  });
  return o;
}

function closeForm() { $("#modal").innerHTML = ""; form = null; popup = null; }

// Erreur de saisie : sous le champ concerné (le toast apparaissait loin, par-dessus un autre champ)
function champErreur(k, msg) {
  const champ = $("#f_" + k), bloc = champ && champ.closest(".field");
  if (!bloc) return toast(msg);
  bloc.classList.add("err");
  (bloc.querySelector(".ferr") || bloc.appendChild(Object.assign(document.createElement("div"), { className: "ferr" }))).textContent = msg;
  champ.scrollIntoView({ block: "center", behavior: "smooth" });
  champ.focus({ preventScroll: true });
  vibre("suppr");
}

// Fermer un formulaire modifié : on demande d'abord (la saisie était perdue sans prévenir)
function formModifie() {
  if (!form || !$("#f_" + form.fields[0][0])) return false;
  const o = readForm();
  const n = (v, type) => type === "checks" ? list(v).sort().join() : String(v ?? "").trim();
  return form.fields.some(([k, , type]) => n(o[k], type) !== n(form.base[k], type));
}
function fermerForm() {
  if (!formModifie()) return closeForm();
  // Même question à 3 boutons dans toutes les applis (module commun garde-fiche.js)
  GardeFiche.demander().then(r => {
    if (r === "enregistrer") $('#modal [data-act="save"]')?.click();
    else if (r === "jeter") closeForm();
  });
}
function garderForm() {
  const foot = $("#modal .sheet .foot");
  if (!foot || !foot.dataset.avant) return;
  foot.innerHTML = foot.dataset.avant; delete foot.dataset.avant; foot.classList.remove("abandon");
}

/* ---------- mini pop-up de présentation (toucher une carte ou une ligne) ---------- */
// Les actions courantes en gros boutons ; Modifier et Supprimer rangés dans le menu « ⋯ ».
let popup = null; // { kind, id, menu }
function ouvrirPopup(kind, id) { popup = { kind, id, menu: false }; afficherPopup(); }
const btnPop = (act, ic, label, cls) => `<button class="pb ${cls || ""}" data-act="${act}"><i>${ic}</i>${label}</button>`;
const lienPop = (url, ic, label, cls) => `<a class="pb ${cls || ""}" href="${esc(lienSur(url))}" target="_blank" rel="noopener"><i>${ic}</i>${label}</a>`;

function afficherPopup() {
  if (!popup) return;
  const K = KINDS[popup.kind], o = S[K.arr].find(x => x.id === popup.id);
  if (!o) return closeForm();
  form = null;
  let vignette, kicker = "", etiquettes = "", infos = [], notes = "", btns = [];
  if (popup.kind === "evt") {
    const e = Object.assign({ st: evState(o) }, o);
    vignette = `<div class="pimg" data-t="${esc(e.type)}"><span>${typeEmo(e.type)}</span>${typeIc(e.type)}${imageEvt(e)}</div>`;
    kicker = e.type ? `<span class="emoji garde">${typeEmo(e.type)} </span>${esc(e.type)}` : "";
    etiquettes = badges(e);
    const [ic, quand] = dateLigne(e);
    infos.push(`<div class="quand">${ic}<span>${esc(quand)}</span></div>`);
    const p = progression(e);
    if (p !== null) infos.push(`<div class="prog"><i style="width:${p}%"></i></div>`);
    if (lieuPrix(e)) infos.push(`<div>${esc(lieuPrix(e))}</div>`);
    // l'adresse en petit, sous le nom du lieu
    const adr = separerLieu(Object.assign({}, e)).adresse;
    if (adr) infos.push(`<div class="padr">${esc(adr)}</div>`);
    notes = e.desc || ""; // description entière
    if (e.lien) btns.push(lienPop(e.lien, ICON.ouvrir, "Ouvrir", "p"));
    const conc = catEvt(e) === "Concerts", passe = conc && e.st.arch && [e.debut, e.fin].filter(Boolean).sort().pop() < today();
    if (conc && e.billets && e.billets >= today() && !reserve(e)) infos.push(`<div class="ur">Billets dès le ${jourMois(e.billets)}</div>`);
    const tous = conc && !passe ? joursFestival(e) : [], pris = joursChoisis(e);
    if (tous.length) infos.push(`<div class="fjours"><span>J’y vais</span>${tous.map(d => `<button class="chip ${pris.includes(d) ? "on" : ""}" data-act="pop-jour" data-v="${d}" aria-pressed="${pris.includes(d)}">${jourSemaine(d)} ${+d.slice(8)}</button>`).join("")}</div>`);
    if (!passe) btns.push(btnPop("pop-resa", ICON.billet, reserve(e) ? "Réservé ✓" : "Réservé", reserve(e) ? "r on" : "r"));
    // concert : Réservé ou Supprimer (« Fait » se met tout seul le lendemain)
    if (conc && (passe || actif(e))) btns.push(btnPop("pop-del", ICON.trash, "Supprimer"));
    else btns.push(actif(e) ? btnPop("pop-fait", ICON.check, "Fait") : btnPop("pop-avoir", ICON.prev, "Remettre"));
  } else if (popup.kind === "film") {
    const f = etatFilm(o), j = JOUR_ISO.test(f.sortie);
    vignette = affiche(o, "pop");
    kicker = esc([o.createur, list((o.genres || []).join(","))[0]].filter(Boolean).join(" · "));
    infos.push(`<div class="quand">${ICON.g_jour}<span>${f.ou === "salle" ? "en salle depuis le " + esc(fmt(j ? f.sortie : f.sortie + "-01")) : !f.sortie || f.ou === "inconnu" ? "date de sortie inconnue" : j ? "sortie le " + esc(fmt(f.sortie)) : "sortie : " + esc(quandFilm(f.sortie))}</span></div>`);
    if (f.ou === "salle") infos.push(`<div class="prog ${f.reste <= 7 ? "fin" : ""}"><i style="width:${f.pct}%"></i></div>`);
    notes = f.i.desc || "";
    if (f.i.lien) btns.push(lienPop(f.i.lien, ICON.ouvrir, "Ouvrir", "p"));
    btns.push(lienPop(URL_MEDIA(o.id), ICON.check, "Médiathèque"));
    if (f.ou === "salle") btns.push(btnPop("pop-salle", ICON.x, "Plus en salle"));
  } else if (popup.kind === "idee") {
    vignette = `<div class="pimg" data-c="${esc(o.cat)}"><span>${catEmo(o.cat)}</span></div>${catIllu(o.cat)}`;
    kicker = esc([o.cat, grp(o)].filter(Boolean).join(" · "));
    if (o.derniere) infos.push(`<div>Dernière fois : ${esc(fmt(o.derniere))}</div>`);
    notes = o.notes || "";
    btns.push(btnPop("pop-pin", ICON.pin, epingle(o) ? "Épinglée" : "Épingler", epingle(o) ? "on" : ""));
    btns.push(btnPop("pop-faitidee", ICON.check, o.derniere === today() ? "Fait aujourd’hui ✓" : "Fait aujourd’hui", o.derniere === today() ? "r on" : ""));
  } else {
    vignette = `<div class="pimg" data-c="${esc(o.cat)}"><span>${adrEmo(o.cat)}</span></div>`;
    kicker = esc([o.cat, o.style].filter(Boolean).join(" · "));
    if (o.statut === "Adoré") etiquettes = '<span class="badge adore">♥ Adoré</span>';
    const ligne = [o.adresse || o.ville, o.prix].filter(Boolean).join(" · ");
    if (ligne) infos.push(`<div>${esc(ligne)}</div>`);
    notes = o.notes || "";
    btns.push(lienPop(mapsUrl(o), ICON.map, "Maps", "p"));
    btns.push(lienPop(itineraire(o), ICON.iti, "Itinéraire"));
    btns.push(btnPop("pop-pin", ICON.pin, epingle(o) ? "Épinglée" : "Épingler", epingle(o) ? "on" : ""));
  }
  const titre = o.titre || o.nom || "(sans titre)";
  const menu = `<span class="pmenu"><button class="pmini ${popup.menu ? "on" : ""}" data-act="pop-menu" aria-label="Plus d’actions" aria-expanded="${popup.menu}">${ICON.dots}</button>
    ${popup.menu ? `<div class="pdd"><button data-act="pop-edit">${ICON.edit}Modifier</button><button class="sup" data-act="pop-del">${ICON.trash}Supprimer</button></div>` : ""}</span>`;
  // Déjà affiché (on vient d'épingler, de cocher, d'ouvrir le menu…) : on redessine sans rejouer l'ouverture
  const deja = popup.vu && $("#modal .pop") ? " deja" : "";
  popup.vu = true;
  $("#modal").innerHTML = `<div class="overlay centre${deja}" data-act="close-bg"><div class="pop" role="dialog" aria-label="${esc(titre)}">
    <div class="ptop">${vignette}
      <div class="ptx">${kicker ? `<div class="kicker">${kicker}</div>` : ""}<h3>${esc(titre)}</h3>${etiquettes ? `<div class="pbds">${etiquettes}</div>` : ""}</div>
      <div class="pcoin">${menu}<button class="pmini" data-act="close" aria-label="Fermer">${ICON.x}</button></div></div>
    ${infos.length ? `<div class="pinfo">${infos.join("")}</div>` : ""}
    ${notes ? `<div class="pnotes">${esc(notes)}</div>` : ""}
    <div class="pbtns">${btns.join("")}</div>
  </div></div>`;
  // coche animée sur le bouton qu'on vient d'activer (Réservé, Épinglée, Fait aujourd'hui)
  if (popupCoche) {
    const b = $(`#modal .pb[data-act="${popupCoche}"].on`);
    popupCoche = "";
    if (b) b.classList.add("coche");
  }
}
let popupCoche = "";

// Change le statut d'un événement depuis le pop-up
async function statutPop(statut, message, fermer) {
  const ev = S.evts.find(x => x.id === popup.id);
  const avant = ev.statut || "";
  ev.statut = statut; ecrireChamps("evts", ev, { statut });
  render(); vibre("ok");
  // la carte disparaît quand on ferme : on laisse quelques secondes pour annuler
  toast(message, fermer ? () => {
    ev.statut = avant; ecrireChamps("evts", ev, { statut: avant });
    render(); toast("Remis dans les à venir");
  } : undefined);
  if (fermer) closeForm(); else afficherPopup();
}

async function saveForm(btn) {
  const o = readForm();
  const K = KINDS[form.kind];
  if (!o[K.req]) return champErreur(K.req, K.vide);
  if (form.kind === "evt" && o.debut && o.fin && o.fin < o.debut) return champErreur("fin", "La fin est avant le début");
  if (form.kind === "evt" && !o.niveau) o.niveau = niveauPrix(o.prix);
  // adresse modifiée : on recalcule la position et la ville
  if (form.kind === "adr" && o.adresse !== String(form.base.adresse || "")) { o.lat = ""; o.lng = ""; o.ville = ""; }
  if (form.kind === "src") {
    if (!o.lien) return champErreur("lien", "Ajoute le lien du site");
    if (!/^https?:\/\//i.test(o.lien)) o.lien = "https://" + o.lien;
    let hote = "";
    try { hote = new URL(o.lien).hostname; } catch (e) { /* pas un lien */ }
    if (!/\.[a-z]{2,}$/i.test(hote) || /\s/.test(o.lien)) return champErreur("lien", "Ce lien n’a pas l’air valide");
    if (!o.cat) o.cat = "Autres";
  }
  btn.disabled = true; btn.textContent = "…";
  if (form.kind === "film") return validerFilm(o, btn);
  try {
    const saved = await call(K.save, o);
    const arr = S[K.arr];
    const i = arr.findIndex(x => x.id === saved.id);
    if (i >= 0) arr[i] = saved; else arr.push(saved);
    // événement lointain : on déplie « ce qui commence plus tard » pour le voir tout de suite
    if (form.kind === "evt" && saved.debut > addDays(today(), 7)) S.later = true;
    if (form.kind === "evt") S.ecat = catEvt(saved); // on montre l'onglet où il vient d'arriver
    closeForm(); render(); vibre("ok"); toast("Enregistré");
  } catch (e) { btn.disabled = false; btn.textContent = "Enregistrer"; }
}

async function validerFilm(o, btn) {
  try {
    const id = await enregistrerFilm(o);
    if (!id) {
      btn.disabled = false; btn.textContent = "Enregistrer";
      return champErreur(o.sortie ? "titre" : "sortie", o.sortie ? "Déjà vu ou commencé dans Médiathèque" : "Déjà vu dans Médiathèque. Un autre film du même nom ? Mets sa date de sortie.");
    }
    const m = S.medias.find(x => x.id === id);
    if (S.tab === "evts") { S.ecat = "Films"; S.cal = false; }
    closeForm(); render(); vibre("ok");
    toast(m && !etatFilm(m).ou ? "Rangé dans Médiathèque (plus en salle)" : "Enregistré");
  } catch (e) { console.error(e); toast("Échec de l’enregistrement"); btn.disabled = false; btn.textContent = "Enregistrer"; }
}

// Suppression immédiate, avec « Annuler » pendant quelques secondes.
async function deleteForm(btn) {
  btn.disabled = true;
  await supprimer(form.kind, form.base.id);
}
async function supprimer(kind, id) {
  if (kind === "film") return supprimerFilm(id);
  const K = KINDS[kind];
  const avant = S[K.arr].find(x => x.id === id);
  await call(K.del, id);
  S[K.arr] = S[K.arr].filter(x => x.id !== id);
  if (kind === "idee") S.picks = S.picks.filter(x => x !== id);
  closeForm(); render();
  vibre("suppr"); toast(K.supprime, avant && (() => {
    ecrire(K.arr, avant);
    S[K.arr] = S[K.arr].filter(x => x.id !== id).concat([avant]).sort(parCree);
    render(); toast("Restauré");
  }));
}

async function extract(text) {
  // premier mot qui commence par http (le texte partagé peut contenir un titre avant le lien)
  const mots = String(text || "").replace(/[\n\t]/g, " ").split(" ");
  const url = mots.find(w => /^https?:\/\/./i.test(w));
  if (!url) return toast("Colle un lien qui commence par http");
  const dup = S.evts.find(e => e.lien === url);
  if (dup) { toast("Déjà dans ta liste"); return openForm("evt", dup); }
  const dupF = S.films.find(f => f.lien === url && S.medias.some(m => m.id === f.id));
  if (dupF) { toast("Déjà dans ta liste"); return openForm("film", objForm("film", dupF.id)); }
  const ongletFilms = S.ecat === "Films" && !S.cal, typeOnglet = S.cal ? "" : TYPE_ONGLET[S.ecat] || "";
  const btn = $("#go");
  if (btn) { btn.disabled = true; btn.textContent = "Lecture…"; }
  // texte partagé avec le lien (partage Android) : il peut contenir la date, le lieu ou le prix
  const reste = mots.filter(w => w !== url).join(" ").trim();
  try {
    const out = await call("extractEvent", url);
    const infos = out.infos, bloque = out.bloque; delete out.infos; delete out.bloque;
    if (reste.length > 15) {
      try { remplirVides(out, await call("parseEventText", reste, out.type, out.titre)); } catch (e) { /* le lien suffit */ }
    }
    sansFinInventee(out);
    const inconnu = !out.type || out.type === "Autre";
    if (out.type === "Ciné" || (ongletFilms && inconnu))
      return openForm("film", { titre: out.titre || "", sortie: out.debut || "", lien: out.lien || url, image: out.image || "", desc: out.desc || "" });
    if (inconnu && typeOnglet) out.type = typeOnglet;
    openForm("evt", Object.assign({ statut: "À voir", avec: "" }, out), (infos || []).filter(i => !/^Film : fin/.test(i)), bloque);
  } catch (e) {
    if (ongletFilms) return openForm("film", { lien: url }, ["Lecture impossible : complète à la main."]);
    openForm("evt", { lien: url, statut: "À voir", type: typeOnglet }, ["Lecture impossible : colle le texte de la page ci-dessous, ou complète à la main."], true);
  } finally { if (btn) { btn.disabled = false; btn.textContent = "Lire"; } }
}

// Ne remplit que les cases vides ; renvoie les noms de ce qui a été ajouté.
const NOMS_CHAMPS = { debut: "date", fin: "fin", lieu: "lieu", zone: "zone", prix: "prix" };
// Le titre, lui, est remplacé quand le texte en donne une version plus complète.
function remplirVides(o, r) {
  const ajout = Object.keys(NOMS_CHAMPS).filter(k => r[k] && !o[k]);
  ajout.forEach(k => { o[k] = r[k]; });
  if (ajout.includes("prix") && !o.niveau) o.niveau = niveauPrix(o.prix);
  const noms = ajout.map(k => NOMS_CHAMPS[k]);
  if (r.titre) { o.titre = r.titre; noms.unshift("titre"); }
  return noms;
}

async function completerTexte(btn) {
  const texte = $("#f_texte").value.trim();
  if (!texte) return toast("Colle d’abord le texte de la page");
  const o = readForm();
  btn.disabled = true; btn.textContent = "Lecture…";
  try {
    const ajout = remplirVides(o, sansFinInventee(Object.assign({ type: o.type }, await call("parseEventText", texte, o.type, o.titre))));
    openForm("evt", o, [ajout.length ? "Complété depuis le texte : " + ajout.join(", ") + ". Vérifie avant d’enregistrer." : "Rien de plus trouvé dans ce texte."]);
  } catch (e) { btn.disabled = false; btn.textContent = "Compléter la fiche"; }
}

/* ---------- 6. Apparence ---------- */
// v1.7.0 : style + luminosité, calculés par appliquerTheme() d'index.html (window.QF_STYLES)
// sw : pastilles d'aperçu (fond, carte, encre, accent)
const STYLES = [
  { id: "suisse", nom: "Suisse", sw: ["#f4f3f0", "#ffffff", "#161616", "#ec5a2e"] },
  { id: "journal", nom: "Journal", sw: ["#fbf8f2", "#0078bf", "#17153a", "#ff48b0"] }
];
const LUMS = [["auto", "Auto"], ["jour", "Jour"], ["sombre", "Sombre"]];
const choixStyle = () => qfLire("qf-style", "suisse");
const choixLum = () => qfLire("qf-lum", "auto");
// le téléphone passe en mode sombre (le soir, par exemple) : on suit si « Auto »
window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", appliquerTheme);
function setTheme(cle, v) {
  try { localStorage.setItem(cle, v); } catch (e) { /* stockage indisponible : vaut pour cette fois */ }
  appliquerTheme();
  document.querySelectorAll(`.themes [data-k="${cle}"]`).forEach(b => b.classList.toggle("on", b.dataset.v === v));
}

/* ---------- Excel : export / import ---------- */
let importEnAttente = null;

// Réglages : sections dessinées par reglages-communs.js (même ordre dans toutes mes applis)
const blocSync = document.createElement("div");
blocSync.className = "rc-ligne";
blocSync.innerHTML = `<span class="rc-nom">Synchro</span><span id="sync" class="sync" hidden></span>`;

ReglagesCommuns.init({
  appli: NOM_APPLI, nom: "Quoi faire ?", version: VERSION.replace("v", ""),
  classes: { titre: "lbl rg-titre", groupe: "card rg-carte", bouton: "btn" },
  theme: {
    lire: () => ({ auto: "auto", jour: "clair", sombre: "sombre" })[choixLum()] || "auto",
    changer: v => setTheme("qf-lum", v === "clair" ? "jour" : v),
    plus: () => [{ titre: "Style", lignes: [{ element: blocStyle() }] }]
  },
  nomNotes: "Améliorations",
  notes: () => NotesIdees.ouvrir(S.ameliorations, sauverAmeliorations, "Améliorations"),
  excel: { exporter, importer: () => $("#file").click() },
  compte: { info: () => MODE_DEMO ? "Mode démo : sur cet appareil seulement" : `Connecté : ${S.compte}`, synchro: MODE_DEMO ? null : blocSync,
    deconnecter: MODE_DEMO ? null : () => { if (!confirm("Se déconnecter ? Tes données restent dans ton compte.")) return; closeForm(); S.pret = false; seDeconnecter(); } },
  reinit: { cles: ["qf-style", "qf-lum", "qf-vibre", "qf-vue-expos", "qf-vue-theatre"] },
  // La touche retour est gérée ici par synchroHisto (elle voit aussi .rc-ecran)
  garde: { ouvrir: () => null, fermer: () => {} },
  apres: () => majSynchro()
});

// Choix du style, avec ses pastilles de couleur
function blocStyle() {
  const el = document.createElement("div");
  el.className = "themes rc-ligne";
  el.innerHTML = `<div class="chips wrap">${STYLES.map(t =>
    `<button class="chip ${t.id === choixStyle() ? "on" : ""}" data-k="qf-style" data-v="${t.id}"><span class="swatch">${t.sw.map(c => `<i style="background:${c}"></i>`).join("")}</span>${t.nom}</button>`).join("")}</div>`;
  el.addEventListener("click", e => { const b = e.target.closest("[data-v]"); if (b) setTheme("qf-style", b.dataset.v); });
  return el;
}

// Vue de départ d'un onglet : synchronisée, et appliquée tout de suite
// (« Cartes », choix d'avant la v1.9.0, compte comme « Liste »)
const vueDepart = (nom, k, choix) => ({ nom, choix, lire: () => choix.some(c => c[0] === S.reglages[k]) ? S.reglages[k] : choix[0][0], changer: v => {
  S.reglages[k] = v;
  if (k === "vueIdees") S.mode = v; else S.cal = v === "Calendrier";
  sauverReglages(); render();
} });

function openSettings() {
  form = null; importEnAttente = null;
  $("#modal").innerHTML = `<div class="overlay" data-act="close-bg"><div class="sheet">
    <h2>Réglages</h2>
    <div id="reglages-communs"></div>
    <input type="file" id="file" accept=".xlsx" hidden>
    <div class="foot"><span></span><button class="btn" data-act="close">Fermer</button></div>
  </div></div>`;
  const imp = document.createElement("div");   // résultat de l'import, affiché sous les boutons Excel
  imp.id = "imp";
  ReglagesCommuns.dessiner($("#reglages-communs"), {
    avant: uid ? [
      { titre: "Carnet", lignes: [{ nom: "Notes", ouvrir: () => { closeForm(); if (S.tab !== "notes") S.tabAvant = S.tab; S.tab = "notes"; render(true); window.scrollTo(0, 0); } }] },
      { titre: "Au démarrage", lignes: [
        vueDepart("Idées", "vueIdees", [["tirage", "Tirage"], ["liste", "Liste"]]),
        vueDepart("À venir", "vueEvts", [["Liste", "Liste"], ["Calendrier", "Calendrier"]])
      ] }
    ] : [],
    affichage: [navigator.vibrate ? { nom: "Vibration", interrupteur: true, lire: vibreOn, changer: v => {
      try { localStorage.setItem("qf-vibre", v ? "oui" : "non"); } catch (e) { /* stockage bloqué */ }
      vibre("ok");
    } } : null],
    donnees: [{ element: imp }]
  });
}

// Largeur des colonnes Excel (en caractères) ; 14 par défaut
const LARGEURS = { nom: 34, titre: 34, desc: 50, notes: 40, lien: 40, image: 30, adresse: 34, lieu: 26, avec: 18, cat: 16, style: 16, ville: 14, groupe: 20 };

// Date « 2026-10-20 » -> vraie date Excel (affichée 20/10/2026)
function versExcel(k, v) {
  if (DATE_KEYS.includes(k) && /^\d{4}-\d{2}-\d{2}$/.test(v || "")) {
    const [y, m, d] = v.split("-").map(Number);
    return new Date(Date.UTC(y, m - 1, d));
  }
  return v === undefined || v === null ? "" : v;
}

// true si le fichier est parti (pour le rappel de sauvegarde)
async function exporter() {
  toast("Préparation du fichier…");
  try {
    const ExcelJS = await chargerExcelJS();
    const wb = new ExcelJS.Workbook();
    TABLES.forEach(T => {
      const cols = T.headers.map((h, i) => ({ header: h, key: T.keys[i], width: LARGEURS[T.keys[i]] || 14 }));
      const lignes = S[T.arr].filter(o => T !== FILMS || S.medias.some(m => m.id === o.id)).map(o => { const l = {}; T.keys.forEach(k => { l[k] = versExcel(k, o[k]); }); return l; });
      const ws = ajouterFeuille(wb, T.nom, cols, lignes);
      T.keys.forEach((k, i) => { if (DATE_KEYS.includes(k)) ws.getColumn(i + 1).eachCell((c, n) => { if (n > 1) c.numFmt = "dd/mm/yyyy"; }); });
    });
    const wn = ajouterFeuille(wb, "Notes", [{ header: "Notes", key: "notes", width: 100 }], [{ notes: S.notes }]);
    wn.getCell("A2").alignment = { wrapText: true, vertical: "top" };
    await telechargerClasseur(wb, NOM_APPLI);
    toast("Fichier téléchargé");
    return true;
  } catch (e) {
    console.error(e);
    toast(/ExcelJS/.test(e && e.message) ? "Pas de réseau : l’outil Excel n’a pas pu être chargé" : "Export impossible, réessaie");
    return false;
  }
}

// Valeur brute d'une case Excel : texte, nombre, ou date « AAAA-MM-JJ »
function valeurCase(v) {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) return isNaN(v) ? "" : v.toISOString().slice(0, 10);
  if (typeof v === "object") {
    if (v.richText) return v.richText.map(t => t.text).join("");
    if (v.hyperlink) return typeof v.text === "string" ? v.text : valeurCase(v.text) || v.hyperlink;
    if ("result" in v) return valeurCase(v.result);
    return "";
  }
  return v;
}
// Une feuille -> [{ en-tête: valeur }] (les lignes entièrement vides sont ignorées)
function lignesFeuille(ws) {
  const entetes = [];
  ws.getRow(1).eachCell((c, i) => { entetes[i] = String(valeurCase(c.value)).trim(); });
  const lignes = [];
  ws.eachRow((rang, n) => {
    if (n === 1) return;
    const o = {};
    let plein = false;
    entetes.forEach((h, i) => { if (!h) return; const v = valeurCase(rang.getCell(i).value); o[h] = v; if (v !== "") plein = true; });
    if (plein) lignes.push(o);
  });
  return lignes;
}
// Feuille Notes : tout le texte de la colonne A (sans l'en-tête « Notes » de l'export)
function texteNotes(ws) {
  const morceaux = [];
  ws.eachRow((rang, n) => {
    const v = String(valeurCase(rang.getCell(1).value)).trim();
    if (v && !(n === 1 && v.toLowerCase() === "notes")) morceaux.push(v);
  });
  return morceaux.join("\n");
}

const sansAccents = s => s.normalize("NFD").replace(/[̀-ͯ]/g, "");
const norm = s => sansAccents(String(s || "").toLowerCase()).replace(/[^a-z0-9]/g, "");
const nomCle = s => sansAccents(String(s || "").toLowerCase()).replace(/\s+/g, " ").trim();

function cibleImport(s) {
  const h = Object.keys(s.rows[0] || {}).map(norm);
  const n = norm(s.name);
  if (n === "films") return FILMS;
  if (/idee/.test(n) || h.includes("activite")) return IDEES;
  if (/evenement/.test(n) || h.includes("titre")) return EVTS;
  if (/adresse/.test(n) || h.includes("style")) return ADRESSES;
  if (/source/.test(n) || (h.includes("nom") && h.includes("lien"))) return SOURCES;
  return null;
}

// Accepte 2026-10-20, 20/10/2026 ou un numéro de série Excel.
function dateIso(v) {
  if (v === "" || v === null || v === undefined) return "";
  if (v instanceof Date) return isNaN(v) ? "" : v.toISOString().slice(0, 10);
  if (typeof v === "number") return isFinite(v) ? new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10) : "";
  const s = String(v).trim();
  let y, mo, d, m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) [, y, mo, d] = m.map(Number);
  else {
    m = s.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})$/);
    if (!m) return "";
    [d, mo, y] = [+m[1], +m[2], +m[3] < 100 ? 2000 + +m[3] : +m[3]];
  }
  // date impossible (20/13/2026, 31/02…) : refusée plutôt qu'affichée « 20 undefined »
  const t = new Date(Date.UTC(y, mo - 1, d));
  if (t.getUTCFullYear() !== y || t.getUTCMonth() !== mo - 1 || t.getUTCDate() !== d) return "";
  return y + "-" + String(mo).padStart(2, "0") + "-" + String(d).padStart(2, "0");
}

function rowToObj(T, row) {
  const map = {};
  T.headers.forEach((h, i) => { map[norm(h)] = T.keys[i]; });
  const o = {};
  Object.keys(row).forEach(col => {
    const k = map[norm(col)];
    if (!k) return;
    let v = row[col];
    if (DATE_KEYS.includes(k)) v = dateIso(v);
    else if (typeof v === "boolean") v = v ? "oui" : "";
    else if (typeof v === "string") v = v.trim();
    o[k] = v;
  });
  // Ancien fichier Activités.xlsx : colonnes Solo / A plusieurs (0 ou 1)
  if (T === IDEES && !("avec" in o)) {
    let solo, plus;
    Object.keys(row).forEach(col => {
      if (norm(col) === "solo") solo = row[col];
      if (norm(col) === "aplusieurs") plus = row[col];
    });
    const avec = [];
    if (+solo === 1) avec.push("Solo");
    if (+plus === 1) avec.push("Couple", "Amis");
    if (avec.length) o.avec = avec.join(", ");
  }
  if (o.id !== undefined) o.id = idPropre(o.id);
  if (T === FILMS) {
    // le film doit exister dans Médiathèque (son propre Excel le restaure, avec un autre id possible)
    const m = S.medias.find(x => x.id === o.id) || S.medias.find(x => memeFilm(x, o.titre, +String(o.sortie || "").slice(0, 4) || null));
    if (!m) return null;
    o.id = m.id;
    if (o.sortie !== undefined) o.sortie = /^\d{4}(-\d{2}){0,2}$/.test(o.sortie) ? String(o.sortie) : dateIso(o.sortie);
  }
  return o[T.keys[1]] ? (T === EVTS ? normEvt(o) : o) : null;
}

// Fusionne les lignes d'un onglet avec ce qui existe déjà.
// Même ID (ou même nom) : mise à jour, une case vide n'efface rien. Sinon : ajout.
// simuler = true : on compte sans rien changer.
function fusion(T, rows, simuler, aEcrire) {
  const data = S[T.arr].map(o => Object.assign({}, o));
  const parId = {}, parNom = {};
  // ligne sans ID : même nom ET même adresse (ou même début) ; deux adresses d'une même enseigne restent deux
  const cle = r => nomCle(r[T.keys[1]]) + "|" + (T === ADRESSES ? nomCle(r.adresse) : T === EVTS ? String(r.debut || "") : "");
  data.forEach((r, i) => { parId[r.id] = i; parNom[cle(r)] = i; });
  const touches = new Set();
  let ajout = 0, maj = 0, cree = Date.now();
  rows.forEach(row => {
    const o = rowToObj(T, row);
    if (!o) return;
    const i = o.id && parId[o.id] !== undefined ? parId[o.id] : parNom[cle(o)];
    if (i !== undefined) {
      T.keys.forEach(k => { if (k !== "id" && k in o && o[k] !== "") data[i][k] = o[k]; });
      touches.add(i);
      maj++;
    } else {
      if (T === EVTS) {
        if (!o.statut) o.statut = "À voir";
        if (!o.ajoute) o.ajoute = today();
        if (!o.niveau) o.niveau = niveauPrix(o.prix);
      }
      if (T === ADRESSES) {
        if (!o.statut) o.statut = "À tester";
        if (!o.ajoute) o.ajoute = today();
        if (!o.ville) o.ville = villeDe(o.adresse);
      }
      o.id = o.id || newId();
      const full = {};
      T.keys.forEach(k => { full[k] = o[k] === undefined || o[k] === null ? "" : o[k]; });
      if (T === FILMS) { full.manuel = !!full.sortie; full.qf = true; }
      full.cree = cree++;
      data.push(full);
      parId[full.id] = parNom[cle(full)] = data.length - 1;
      touches.add(data.length - 1);
      ajout++;
    }
  });
  if (!simuler) {
    touches.forEach(i => aEcrire.push([T.arr, data[i]]));
    S[T.arr] = data;
  }
  return { ajout, maj };
}

function importer(sheets, simuler) {
  const res = { idees: { ajout: 0, maj: 0 }, evts: { ajout: 0, maj: 0 }, sources: { ajout: 0, maj: 0 }, adresses: { ajout: 0, maj: 0 }, films: { ajout: 0, maj: 0 }, ignores: [], notes: "" };
  const aEcrire = [];
  sheets.forEach(s => {
    if (norm(s.name) === "notes") { res.notes = s.notes; return; }
    const T = s.rows.length ? cibleImport(s) : null;
    if (!T) { if (s.rows.length) res.ignores.push(s.name); return; }
    const r = fusion(T, s.rows, simuler, aEcrire);
    res[T.arr].ajout += r.ajout;
    res[T.arr].maj += r.maj;
  });
  // Notes : on ajoute le texte du fichier s'il n'est pas déjà dans mes notes
  const nouvellesNotes = res.notes && !S.notes.includes(res.notes);
  if (!simuler) {
    if (nouvellesNotes) { S.notes = S.notes ? S.notes + "\n\n" + res.notes : res.notes; call("saveNotes", S.notes); }
    // envoi par paquets (Firestore accepte 500 écritures par paquet)
    res.envois = [];
    if (MODE_DEMO) sauverDemo();
    else for (let i = 0; i < aEcrire.length; i += 400) {
      const lot = writeBatch(db);
      aEcrire.slice(i, i + 400).forEach(([arr, o]) => lot.set(doc(coll(arr), String(o.id)), o));
      res.envois.push(lot.commit());
    }
  }
  res.nouvellesNotes = !!nouvellesNotes;
  return res;
}

async function importFile(file) {
  const box = $("#imp");
  box.innerHTML = '<div class="infos">Lecture du fichier…</div>';
  try {
    const wb = await lireClasseur(file);
    const sheets = wb.worksheets.map(ws => norm(ws.name) === "notes"
      ? { name: ws.name, rows: [], notes: texteNotes(ws) }
      : { name: ws.name, rows: lignesFeuille(ws) });
    const r = importer(sheets, true);
    const total = ["idees", "evts", "sources", "adresses", "films"].reduce((n, k) => n + r[k].ajout + r[k].maj, 0);
    if (!total && !r.nouvellesNotes) {
      box.innerHTML = '<div class="infos">Rien à importer : aucun onglet ne ressemble à Idées, Événements, Adresses ou Sources.</div>';
      return;
    }
    importEnAttente = sheets;
    box.innerHTML = `<div class="infos">
        <b>Idées</b> : ${plur(r.idees.ajout, "nouvelle")}, ${r.idees.maj} mise${r.idees.maj > 1 ? "s" : ""} à jour<br>
        <b>Événements</b> : ${r.evts.ajout} nouveau${r.evts.ajout > 1 ? "x" : ""}, ${r.evts.maj} mis à jour<br>
        ${r.films.ajout + r.films.maj ? `<b>Films</b> : ${plur(r.films.ajout + r.films.maj, "date")} de sortie<br>` : ""}
        <b>Radar</b> : ${r.sources.ajout} nouveau${r.sources.ajout > 1 ? "x" : ""} site${r.sources.ajout > 1 ? "s" : ""}, ${r.sources.maj} mis à jour<br>
        <b>Adresses</b> : ${plur(r.adresses.ajout, "nouvelle")}, ${r.adresses.maj} mise${r.adresses.maj > 1 ? "s" : ""} à jour
        ${r.nouvellesNotes ? "<br><b>Notes</b> : ajoutées à la suite des tiennes" : ""}
        ${r.ignores.length ? "<br>Onglets ignorés : " + r.ignores.map(esc).join(", ") : ""}</div>
      <div class="actions"><button class="btn primary" data-act="imp-ok">Importer</button></div>`;
  } catch (e) {
    // ExcelJS pas chargé = réseau, pas la faute du fichier
    box.innerHTML = '<div class="infos">' + (/ExcelJS/.test(e && e.message) ? "Pas de réseau : l’outil Excel n’a pas pu être chargé." : "Impossible de lire ce fichier : est-ce bien un .xlsx ?") + '</div>';
  }
}

// « Import terminé » seulement quand le serveur a tout reçu. Hors ligne, l'envoi attend le
// réseau : au bout de 8 s on le dit, plutôt que de faire croire que c'est fini.
async function confirmImport(btn) {
  if (!importEnAttente) return;
  btn.disabled = true; btn.textContent = "Import…";
  const r = importer(importEnAttente, false);
  importEnAttente = null;
  suggest(); closeForm(); render(); ranger();
  const fini = await Promise.race([
    Promise.all(r.envois || []).then(() => "ok", e => { console.error(e); return "ko"; }),
    new Promise(ok => setTimeout(() => ok("attente"), 8000))
  ]);
  toast({ ok: "Import terminé", ko: "L’import n’a pas pu être enregistré en entier : réessaie", attente: "Import gardé sur l’appareil, envoi en cours…" }[fini]);
}

/* ---------- 7. Clics et démarrage ---------- */
// Vibrations (Android ; l'iPhone les ignore). Réglage gardé sur chaque appareil, activé par défaut.
function vibreOn() { try { return localStorage.getItem("qf-vibre") !== "non"; } catch (e) { return true; } }
const VIBRE = { toc: 8, ok: [12, 60, 18], suppr: 35, tirage: [8, 40, 8, 40, 8] };
function vibre(type) {
  // le navigateur refuse de vibrer tant qu'on n'a pas touché l'écran au moins une fois
  if (!vibreOn() || !navigator.vibrate || (navigator.userActivation && !navigator.userActivation.hasBeenActive)) return;
  try { navigator.vibrate(VIBRE[type] || 8); } catch (e) { /* refusé par le navigateur : pas grave */ }
}

document.addEventListener("click", async e => {
  // petit toc sur tout ce qui se touche (boutons, pastilles, cartes, onglets)
  if (e.target.closest("button, a, [data-act], [data-tab], label")) vibre("toc");
  const tab = e.target.closest("[data-tab]");
  if (tab) { if (!S.pret) return; saveNotesNow(); S.tab = tab.dataset.tab; render(true); window.scrollTo(0, 0); return; }
  const el = e.target.closest("[data-act]");
  if (!el) return;
  const act = el.dataset.act, id = el.dataset.id;
  if (act === "close-bg" && e.target !== el) return;
  switch (act) {
    case "login": seConnecter(el); break;
    case "logout": closeForm(); S.pret = false; seDeconnecter(); break;   // écran d'erreur de chargement
    case "f": S.f[el.dataset.k] = el.dataset.v; suggest(); render(true); break;
    case "ef": S.ef[el.dataset.k] = el.dataset.v; render(true); break;
    case "suggest": vibre("tirage"); suggest(); S.retourne = true; render(); break;
    case "mode": S.mode = el.dataset.v; render(true); break;
    case "grp": S.open[el.dataset.v] = !S.open[el.dataset.v]; $("#items").innerHTML = renderItems(); break;
    case "later": S.later = !S.later; render(); break;
    case "af": S.af[el.dataset.k] = el.dataset.v; render(); break;
    case "aview": S.aview = el.dataset.v; render(true); break;
    case "adr-extract": extractAdr($("#aurl").value); break;
    case "new-adr": openForm("adr", { statut: "À tester" }); break;
    case "edit-adr": openForm("adr", S.adresses.find(x => x.id === id)); break;
    // mini pop-up : ouvrir, menu ⋯, et ses actions
    case "ev-pop": ouvrirPopup("evt", id); break;
    case "film-pop": ouvrirPopup("film", id); break;
    case "pop-salle": plusEnSalle(popup.id); break;
    case "pop-jour": {
      const ev = S.evts.find(x => x.id === popup.id), d = el.dataset.v, l = joursChoisis(ev);
      ev.jours = (l.includes(d) ? l.filter(x => x !== d) : l.concat(d)).sort().join(", ");
      ecrireChamps("evts", ev, { jours: ev.jours });
      render(); afficherPopup(); break;
    }
    case "ecat": S.ecat = el.dataset.v; S.archive = S.later = false; render(true); break;
    case "vuecat":
      try { localStorage.setItem(cleVue(S.ecat), vueCat(S.ecat) === "cartes" ? "lignes" : "cartes"); } catch (err) { /* stockage bloqué */ }
      render(true); break;
    case "cal-open": S.cal = !S.cal; render(true); break;
    case "idee-pop": ouvrirPopup("idee", id); break;
    case "adr-pop": ouvrirPopup("adr", id); break;
    // tableau des adresses : feuille du bas d'une colonne (trier / garder seulement)
    case "acol": ouvrirFeuilleCol(el.dataset.k); break;
    case "acol-tri": S.atri = { k: feuilleCol.k, s: +el.dataset.v }; afficherFeuilleCol(); break;
    case "acol-val": { const v = el.dataset.v, s = feuilleCol.sel; feuilleCol.sel = s.includes(v) ? s.filter(x => x !== v) : s.concat(v); afficherFeuilleCol(); break; }
    // seulement cette colonne (les filtres des autres colonnes restent)
    case "acol-vide": feuilleCol.sel = []; if (S.atri.k === feuilleCol.k) S.atri = { k: "nom", s: 1 }; afficherFeuilleCol(); break;
    case "acol-ok": S.acol[feuilleCol.fk] = feuilleCol.sel; feuilleCol = null; closeForm(); render(); break;
    case "acol-raz": S.acol[el.dataset.k] = []; render(); break;
    case "pop-menu": popup.menu = !popup.menu; afficherPopup(); break;
    case "pop-edit": { const { kind, id: pid } = popup; popup = null; openForm(kind, objForm(kind, pid)); break; }
    case "pop-del": { const { kind, id: pid } = popup; closeForm(); supprimer(kind, pid); break; }
    case "pop-resa": popupCoche = "pop-resa"; { const r = reserve(S.evts.find(x => x.id === popup.id)); statutPop(r ? "À voir" : "Réservé", r ? "Plus marqué comme réservé" : "Marqué comme réservé"); } break;
    case "pop-fait": statutPop("Fait", "Noté comme fait", true); break;
    case "pop-avoir": statutPop("À voir", "Remis dans les à venir"); break;
    case "pop-pin": {
      popupCoche = "pop-pin";
      const p = popup;
      await (p.kind === "idee" ? togglePin(p.id) : togglePinAdr(p.id));
      popup = p; afficherPopup(); break;
    }
    case "pop-faitidee": {
      popupCoche = "pop-faitidee";
      const i = S.idees.find(x => x.id === popup.id);
      i.derniere = i.derniere === today() ? "" : today();
      ecrireChamps("idees", i, { derniere: i.derniere });
      render(); vibre("ok"); toast(i.derniere ? "Noté : fait aujourd’hui" : "Date retirée"); afficherPopup(); break;
    }
    case "locate": locate(el); break;
    case "parse-texte": completerTexte(el); break;
    case "pin": togglePin(id); break;
    case "edit-idee": openForm("idee", S.idees.find(x => x.id === id)); break;
    case "new-idee": openForm("idee", { avec: S.f.avec }); break;
    case "new-evt": openForm("evt", { statut: "À voir", type: S.cal ? "" : TYPE_ONGLET[S.ecat] || "" }); break;
    case "new-film": openForm("film", {}); break;
    case "calmode": setCalMode(el.dataset.v); render(); break;
    case "fopen": S.fopen[el.dataset.v] = !S.fopen[el.dataset.v]; render(); break;
    case "add-open": {
      S.addOpen[el.dataset.v] = !S.addOpen[el.dataset.v]; render();
      const champ = $(el.dataset.v === "evts" ? "#url" : "#aurl");
      if (champ) champ.focus();
      break;
    }
    case "extract": extract($("#url").value); break;
    case "archive": S.archive = !S.archive; render(); break;

    case "settings": openSettings(); break;
    case "notes-retour": saveNotesNow(); S.tab = S.tabAvant || "idees"; render(true); window.scrollTo(0, 0); break;
    case "new-src": openForm("src", { cat: "" }); break;
    case "edit-src": openForm("src", S.sources.find(x => x.id === id)); break;
    case "open-cat": openCat(el.dataset.v); break;
    case "opened": el.style.opacity = ".45"; break;
    case "prompt": openPrompt(); break;
    case "copy-prompt": copyPrompt(); break;
    case "imp-ok": confirmImport(el); break;
    case "cal-today": S.calDay = today(); setCalMode(S.calMode); render(); break;
    case "cal-prev": shiftCal(-1); render(); break;
    case "cal-next": shiftCal(1); render(); break;
    case "day": S.calDay = el.dataset.v; render(); break;
    case "lf": S.lf[el.dataset.k] = el.dataset.v; render(); break;
    case "lf-reset": S.lf = Object.assign({}, LF_DEFAUT); S.tri = "cat"; render(); break;
    case "tri": S.tri = el.dataset.v; render(); break;
    case "filt": S.filt = !S.filt; render(); break;
    case "reessayer": location.reload(); break;
    case "carte-retry": render(); break;
    case "sanspos": {
      const noms = adrVisibles().filter(a => !aPos(a)).map(a => a.nom);
      toast("Sans position : " + noms.slice(0, 3).join(", ") + (noms.length > 3 ? "…" : "")); break;
    }
    case "save": saveForm(el); break;
    case "delete": deleteForm(el); break;
    case "close": case "close-bg": fermerForm(); break;
    case "abandon": closeForm(); break;
    case "garder": garderForm(); break;
  }
});
document.addEventListener("change", e => {
  if (e.target.id === "file" && e.target.files[0]) importFile(e.target.files[0]);
  if (e.target.closest("#pform")) majPrompt();
  if (e.target.id === "f_type") champBilletterie();
});
document.addEventListener("input", e => {
  if (e.target.closest("#pform") && e.target.id !== "p_out") majPrompt();
  if (e.target.id === "q") { S.q = e.target.value; $("#items").innerHTML = renderItems(); }
  if (e.target.id === "notes") noteChanged(e.target.value);
  const err = e.target.closest(".field.err");
  if (err) { err.classList.remove("err"); err.querySelector(".ferr")?.remove(); }
});
// Quitter l'appli (ou passer en arrière-plan sur le téléphone) enregistre les notes tout de suite.
// Au retour sur l'appli, la date a pu changer : rangement des concerts finis.
document.addEventListener("visibilitychange", () => { if (document.hidden) saveNotesNow(); else ranger(); });
document.addEventListener("keydown", e => {
  if (e.key === "Enter" && e.target.id === "url") extract(e.target.value);
  if (e.key === "Enter" && e.target.id === "aurl") extractAdr(e.target.value);
  if (e.key === "Escape" && (form || popup)) fermerForm();
});

/* ---------- Bouton Retour du téléphone (v1.7.0) ---------- */
// Sans historique, Retour fermait toute l'appli. Quand une « couche » s'ouvre (fiche, formulaire,
// Paramètres, Améliorations, écran Notes), on ajoute une étape à l'historique : Retour la ferme.
// Depuis l'écran principal, Retour quitte l'appli comme avant.
let coucheEnHisto = false, popIgnores = 0;
const coucheOuverte = () => !!($("#modal").innerHTML.trim() || document.querySelector(".ni-ecran, .rc-ecran") || S.tab === "notes");
function synchroHisto() {
  const o = coucheOuverte();
  if (o && !coucheEnHisto) { history.pushState({ qf: 1 }, ""); coucheEnHisto = true; }
  // couche fermée par un bouton : on retire l'étape ajoutée (sans fermer autre chose)
  else if (!o && coucheEnHisto) { coucheEnHisto = false; popIgnores++; history.back(); }
}
window.addEventListener("popstate", () => {
  if (popIgnores) { popIgnores--; return; }
  coucheEnHisto = false;
  if (document.querySelector(".ni-ecran")) NotesIdees.fermer();
  else if (document.querySelector(".rc-ecran")) document.querySelector(".rc-retour-b").click();
  else if ($("#modal").innerHTML.trim()) fermerForm(); // formulaire modifié : demande d'abord
  else if (S.tab === "notes") { saveNotesNow(); S.tab = S.tabAvant || "idees"; render(true); }
  synchroHisto(); // encore une couche (ou la question « Abandonner ? ») : on remet l'étape
});
const surveilleCouches = new MutationObserver(synchroHisto);
[$("#modal"), $("#main"), document.body].forEach(n => surveilleCouches.observe(n, { childList: true }));

// Le « gardien » hors ligne (service worker) : garde une copie des fichiers de l'appli,
// et installe tout seul les nouvelles versions.
if ("serviceWorker" in navigator && !MODE_DEMO && location.protocol === "https:") {
  // updateViaCache "none" : pour savoir s'il existe une nouvelle version, toujours
  // demander sw.js au serveur, jamais à la mémoire du téléphone
  navigator.serviceWorker.register("sw.js", { updateViaCache: "none" }).then(reg => {
    // Sur Android, l'appli installée reste souvent ouverte en arrière-plan :
    // à chaque retour dessus, on vérifie s'il y a une mise à jour
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible") reg.update().catch(() => {});
    });
  }).catch(() => {}); // pas de gardien possible : l'appli marche quand même
  // Quand la nouvelle version prend le relais, on recharge la page une fois pour l'afficher
  // (sauf à la toute première installation). Fiche ouverte : on attend qu'elle soit fermée.
  const avaitUneVersion = !!navigator.serviceWorker.controller;
  let dejaRecharge = false;
  const recharger = () => {
    if (dejaRecharge) return;
    // Aussi pendant la frappe : Notes, Améliorations (enregistrées avec un léger retard) ou champ actif
    const ecrit = document.querySelector(".ni-ecran") || S.tab === "notes"
      || /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement?.tagName || "");
    if (form || $("#modal").innerHTML || ecrit) return setTimeout(recharger, 3000);
    dejaRecharge = true;
    saveNotesNow();
    setTimeout(() => location.reload(), 300);
  };
  navigator.serviceWorker.addEventListener("controllerchange", () => { if (avaitUneVersion) recharger(); });
}

window.qfDemarre = true; // le code a bien été chargé : pas de message « Impossible de charger » (index.html)
if (MODE_DEMO) demarrerDemo(); else demarrerFirebase();
