// =========================================================
// Service worker : un petit « gardien » qui tourne en arrière-plan.
// Il garde une copie des fichiers de l'appli pour qu'elle s'ouvre
// même sans réseau. (Les données, elles, sont gérées par Firebase.)
// À CHAQUE NOUVELLE VERSION : changer le numéro ci-dessous.
// =========================================================
const CACHE = "quoi-faire-v1.12.2";
// Bibliothèques à version fixe : cache à part, gardé d'une version à l'autre
// (sinon une mise à jour suivie d'une ouverture hors ligne bloquait l'appli).
const LIBS = "quoi-faire-libs";

// Fichiers de l'appli à garder dès l'installation
const FICHIERS = [
  "./", "index.html", "style.css", "app.js", "films.js", "champs-mobile.js", "notes-idees.js", "reglages-communs.js", "CHANGELOG.md", "garde-fiche.js", "excel-style.js", "firebase-config.js",
  "manifest.json", "icones/icone.svg", "icones/icone-192.png", "icones/icone-512.png", "icones/icone-maskable-512.png"
];
const FIREBASE = ["app", "auth", "firestore"].map(m => `https://www.gstatic.com/firebasejs/12.4.0/firebase-${m}.js`);

// Ne ranger que les bonnes réponses (une page d'erreur 404/500 pendant un
// déploiement remplaçait sinon la bonne copie). « opaque » = réponse d'un autre site, illisible mais valable.
const bonne = rep => rep && (rep.ok || rep.type === "opaque");

// IMPORTANT : GitHub autorise le téléphone à garder chaque fichier 10 minutes
// sans revérifier. On demande donc toujours au serveur (« reload » / « no-cache ») ;
// sinon on risquerait de ranger l'ancienne version sous l'étiquette de la nouvelle.
self.addEventListener("install", e => {
  e.waitUntil(
    caches.open(CACHE)
      .then(c => c.addAll(FICHIERS.map(f => new Request(f, { cache: "reload" }))))
      // Firebase pré-chargé si absent ; un échec ici ne bloque pas l'installation
      .then(() => caches.open(LIBS)).then(c => Promise.all(FIREBASE.map(u =>
        c.match(u).then(d => d || fetch(u).then(rep => bonne(rep) && c.put(u, rep))).catch(() => {}))))
      .then(() => self.skipWaiting())
  );
});

// Supprime les copies des anciennes versions
self.addEventListener("activate", e => {
  e.waitUntil(
    caches.keys()
      // Caches shared by all my apps (same github.io origin): only delete our own prefix, else the others die offline
      .then(noms => Promise.all(noms.filter(n => n.startsWith("quoi-faire-") && n !== CACHE && n !== LIBS).map(n => caches.delete(n))))
      .then(() => self.clients.claim())
  );
});

// Bibliothèques et polices à version fixe : on peut garder la copie pour toujours
const FIXES = ["www.gstatic.com", "cdnjs.cloudflare.com", "fonts.googleapis.com", "fonts.gstatic.com"];

self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);

  if (FIXES.includes(url.hostname)) {
    e.respondWith(
      // copie « opaque » inutilisable pour un script vérifié par empreinte (mode cors) : on reprend au réseau
      caches.match(req).then(copie => (copie && !(copie.type === "opaque" && req.mode === "cors")) ? copie : fetch(req).then(rep => {
        if (bonne(rep)) { const clone = rep.clone(); caches.open(LIBS).then(c => c.put(req, clone)); }
        return rep;
      }))
    );
    return;
  }

  // Fichiers de l'appli : on essaie d'abord le réseau (pour avoir la dernière version),
  // et si pas de réseau, on prend la copie. « ignoreSearch » : un lien partagé
  // (…/?url=…) ouvre quand même l'appli hors ligne.
  // « no-cache » = « vérifie auprès du serveur que c'est la dernière version » ;
  // on passe req.url et pas req : le navigateur refuse de modifier une demande d'ouverture de page.
  // Réseau très faible (métro) : au bout de 3 s on sert la copie si elle existe ; le réseau
  // continue en arrière-plan et met la copie à jour pour la prochaine fois.
  if (url.origin === location.origin) {
    const reseau = fetch(req.url, { cache: "no-cache" }).then(rep => {
      if (!url.search && bonne(rep)) {
        const clone = rep.clone();
        caches.open(CACHE).then(c => c.put(req, clone));
      }
      return rep;
    });
    const copie = () => caches.match(req, { ignoreSearch: true });
    const attente = new Promise(ok => setTimeout(ok, 3000)).then(copie).then(c => c || reseau);
    e.respondWith(Promise.race([reseau, attente]).catch(() => copie().then(c => c || Response.error())));
    e.waitUntil(reseau.catch(() => {}));
  }
  // Le reste (connexion Google, base de données, lecteur de liens, carte) passe sans être touché.
});
