---
name: html-on-confluence
description: Use when building, fixing or deploying an HTML/JS widget, dashboard, page de garde or tool inside a Confluence Server/Data Center page (HTML macro, Refined content layout macro, empty layout macro) — script loading under CSP, JS attachments, shared JSON autosave, Confluence REST API, Cognos iframes, Excel/PDF/PPTX libraries, or errors like "Invalid or unexpected token", a widget stuck on "Chargement", "Chart.register is not a function".
---

# HTML on Confluence (ArianeGroup, Server/DC)

Méthode validée pour faire tourner de vraies apps HTML/JS dans une page Confluence **sans plugin serveur, sans token, sans CDN, sans admin**. Tout tourne dans le navigateur de l'utilisateur, avec sa session Confluence.

## 1. Contraintes de l'environnement

| Contrainte | Conséquence |
|---|---|
| Confluence Server/DC (pas Cloud) : version 9 vue (`AJS.params` deprecated), 7.19 aussi mentionnée | Pas de Forge/OAuth. Lire le contexte via les `<meta>`, pas `AJS.params` |
| CSP stricte : scripts CDN bloqués | Toutes les libs en **pièces jointes** de la page |
| `<script src="pièce-jointe">` bloqué (`application/octet-stream` + `nosniff`) | **fetch puis injection inline** (`script.text = code`) |
| `fetch()` same-origin OK | REST Confluence et `/download/attachments/` librement accessibles |
| Cross-origin (Planisware, SharePoint `collab-internal…`, Cognos) | CORS bloque. Pas de lecture de données ni de pixels d'iframe |
| PowerShell désactivé, pas de script local, admin trop lent (≥ 2 mois) | Pas de synchro par script. Plan B : bouton d'import manuel d'un Excel |
| Macro Refined `rw-content-layout` : contenu stocké **hors** du storage de la page | Impossible de cloner le bloc via le storage format. `POST /rest/api/content/{id}/copy` répond 404 |
| Le contenu de la macro passe par Velocity / jQuery `.html()` | `$`, `${`, backticks, `\`, `</script`, `]]>` dans du JS **inline** = code corrompu |
| L'éditeur de macro convertit `&quot;` en `"` à l'enregistrement | Un `onerror="..."` contenant des entités casse et le code s'affiche en texte |
| L'éditeur tronque les gros contenus (base64) | Pas d'images base64 dans la macro : images en pièces jointes |
| L'« empty layout macro » écrase les hauteurs et n'exécute jamais le `<script>` inline | Hauteurs explicites + loader `img onerror` |
| La sanitization de la macro peut supprimer des éléments du HTML statique | Le JS construit son DOM lui-même au démarrage |

## 2. Choisir l'architecture

**Par défaut : A. Macro HTML + widget `.js` en pièce jointe.** C'est la seule qui a marché partout (Group Reviews, MPR/MPPR, T1E, risques ESA, moteurs Vinci/Vulcain, drawio2excel).

| Option | Quand | Statut |
|---|---|---|
| **A. Macro (CSS scopé + conteneur + loader) + `xxx-widget.js` en PJ** | Tout widget non trivial, libs externes | ✅ défaut |
| B. Fichier unique : JS dans `<textarea>` caché + `img onerror` qui l'injecte | Petit widget, pas de PJ voulue (TT-curve, FavHub, A6 Adaptations) | ⚠️ a échoué sur Group Reviews |
| C. Fichier unique : `<script>` inline en **ES5 « Velocity-safe »** | Le code de Ruben qui marche déjà ainsi, content layout macro uniquement | ⚠️ jamais dans l'empty layout |

Plusieurs pages qui partagent le même JS (pages WP) : le loader cherche la PJ sur la page courante, puis sur le parent (`/rest/api/content/{id}?expand=ancestors`), ou sur la page désignée par `data-page-id` / `data-lib-page`.

## 3. Le loader (option A) — à coller dans la macro

Règle absolue pour l'attribut `onerror` : **zéro `"`, `<`, `>`, `&`, `$`, backtick, `\`**. Donc chaînes en `'…'`, pas de `=>`, pas de `&&`, pas de `<` en comparaison, messages posés via `.textContent` et jamais via `innerHTML`.

```html
<style>
  #xyz-app { display:block; min-height:600px; }  /* hauteur explicite : la macro écrase sinon */
</style>
<div id="xyz-app" data-js="xyz-widget.js" data-page-id="" data-xyz-id="main">
  <div class="xyz-diag" style="padding:12px 14px;border:1px solid #c62828;color:#8f1d15;font:13px sans-serif">
    Chargement du widget… Si ce message reste affiché : F12 → Console, et envoyer l'erreur.
  </div>
</div>
<img src="data:,x" alt="" style="display:none" onerror="(function(){var root=document.getElementById('xyz-app');if(!root)return;if(root.getAttribute('data-booted'))return;root.setAttribute('data-booted','1');var meta=function(n){var e=document.querySelector('meta[name='+n+']');return e?e.getAttribute('content'):''};var ctx=meta('ajs-context-path')||'';var pid=root.getAttribute('data-page-id')||meta('ajs-page-id');var url=ctx+'/download/attachments/'+pid+'/'+root.getAttribute('data-js')+'?t='+Date.now();var diag=root.querySelector('.xyz-diag');fetch(url,{credentials:'same-origin',cache:'no-store'}).then(function(r){if(!r.ok)throw new Error('HTTP '+r.status+' sur '+url);return r.text()}).then(function(code){var s=document.createElement('script');s.text=code;document.head.appendChild(s)}).catch(function(e){if(diag)diag.textContent='Widget non chargé : '+e.message})})()">
```

Le widget `.js` (fetché brut, donc **pas** soumis à Velocity : ES6+ autorisé) :
- trouve son conteneur (`#xyz-app`), retire `.xyz-diag` une fois monté ;
- relance une recherche du conteneur quelques fois si la macro le rend tard (boot avec retry) ;
- capte `window.onerror` tant qu'il n'est pas monté et affiche l'erreur exacte dans le cadre.

## 4. Charger des libs tierces (Chart.js, SheetJS, ExcelJS, jsPDF, pdf.js, PptxGenJS, three.js, Plotly)

Pièges validés :
1. Confluence expose un `define()` AMD : les builds UMD s'y enregistrent et `window.THREE` / `ExcelJS` / `jspdf` restent vides → **masquer `define`, `require`, `module`, `exports` pendant l'injection**.
2. Un autre widget de la page peut déjà avoir posé `window.Chart` (v2) → **ne jamais faire `if (window.Chart) skip`**. Injecter toujours, capturer dans un namespace privé, restaurer l'ancien global.
3. Vérifier la version au démarrage (`typeof LIBS.Chart.register !== 'function'` → message clair « chart.umd.min.js n'est pas Chart.js v4 »).

```js
function loadLibs(ctx, pageId, libs, NS) {           // libs: [{file:'chart.umd.min.js', global:'Chart'}, …]
  var HOOKS = ['define', 'require', 'module', 'exports'];
  return libs.reduce(function (p, lib) {
    return p.then(function () {
      return fetch(ctx + '/download/attachments/' + pageId + '/' + lib.file, { credentials: 'same-origin' })
        .then(function (r) { if (!r.ok) throw new Error(lib.file + ' introuvable en pièce jointe (HTTP ' + r.status + ')'); return r.text(); })
        .then(function (code) {
          var prev = window[lib.global], saved = {};
          HOOKS.forEach(function (k) { saved[k] = window[k]; window[k] = undefined; });
          try { var s = document.createElement('script'); s.text = code; document.head.appendChild(s); }
          finally { HOOKS.forEach(function (k) { window[k] = saved[k]; }); }
          NS[lib.global] = window[lib.global];
          if (prev !== undefined) window[lib.global] = prev;   // ne pas casser les autres widgets
          if (!NS[lib.global]) throw new Error(lib.file + ' injecté mais ' + lib.global + ' absent');
        });
    });
  }, Promise.resolve());
}
```

Noms de fichiers à imposer **exactement** dans les instructions d'installation : `xlsx.full.min.js`, `chart.umd.min.js` (v4.4.x), `pptxgen.bundle.js`, `exceljs.bare.min.js`, `jspdf.umd.min.js`, `jspdf.plugin.autotable.min.js`, `jszip.min.js`, `pdf.min.js` + son worker, `three.min.js`.

Limites connues : réécrire un Excel avec ExcelJS perd graphiques/TCD/images. Petits exports PNG/XLSX/PDF : un writer natif sans lib évite une dépendance.

## 5. JS inline « Velocity-safe » (options B/C, et tout JS dans la macro)

Pipeline validé : source ES6 → Babel `@babel/preset-env` (target `ie 11`, sans regenerator) → renommer les identifiants contenant `$` (`$`/`$$` → `qs`/`qsa`, `a$b` → `a__b`) → scanner :

```bash
F=out.js
grep -c '`' $F; grep -c '\${' $F; grep -cP '\$[A-Za-z{!_]' $F
grep -cP '#(if|else|elseif|end|set|foreach|macro|include|parse|stop|break|define|evaluate)\b|##|#\*' $F
grep -c ']]>' $F; grep -c '</script' $F; node --check $F
```
Tout doit être à 0 (seuls `$/` et `$|` de fin de regex sont tolérés). Option B : couper aussi toute chaîne `</textarea>` du payload (`'</text' + 'area>'`), sinon le textarea hôte se ferme en avance.

## 6. Contexte de page et REST API

```js
function meta(n){ var e = document.querySelector('meta[name=' + n + ']'); return e ? e.getAttribute('content') : ''; }
var CTX = meta('ajs-context-path') || '', PAGE = meta('ajs-page-id'), USER = meta('ajs-remote-user');
```

| Besoin | Endpoint |
|---|---|
| Lister une PJ | `GET /rest/api/content/{id}/child/attachment?filename=X&expand=version` |
| Télécharger une PJ | `GET {ctx}/download/attachments/{id}/{file}` (ou `ctx + att._links.download`) |
| Créer une PJ | `POST /rest/api/content/{id}/child/attachment` (FormData `file` + `minorEdit=true`) |
| Mettre à jour une PJ | `POST /rest/api/content/{id}/child/attachment/{attId}/data` |
| Lire un tableau d'une page | `GET /rest/api/content/{id}?expand=body.view` (ou `body.storage`) → `DOMParser` → colonnes par **nom d'en-tête** (insensible à la casse), jamais par position |
| Table Excerpt / Multiexcerpt | Cibler la macro par nom (`LLPM_Schedule`, `DigitalPlanning`…), fallback sur un en-tête connu |
| Sous-pages | `GET /rest/api/content/{id}/child/page?limit=200` ; arbre complet via CQL `ancestor={id}` |
| Ancêtres | `GET /rest/api/content/{id}?expand=ancestors` |
| Créer une page | `POST /rest/api/content` `{type:'page', title, space:{key}, ancestors:[{id}], body:{storage:{value, representation:'storage'}}}` |
| Dupliquer une page Refined | Copy API = 404 → page générée avec macro **Include Page** de la page source ; le widget détecte une content property `xxx-snapshot` pour passer en mode snapshot |
| Content properties | `GET/POST /rest/api/content/{id}/property[/key]`, `PUT` avec `version.number + 1`, 409 → GET puis retry, découper au-delà de ~24–32 Ko |
| Team Calendars | Liste : `/rest/calendar-services/1.0/calendar/subcalendars.json` (id sous `subCalendar.id`). Événements : `/rest/calendar-services/1.0/calendar/export/subcalendar/{id}.ics`. `events.json` est inutilisable. `DTEND` all-day exclusif → −1 jour |
| Labels | Tagger des pages (`a6-projet`, `a6-statut-*`…) pour piloter un widget sans config cachée |

Toutes les écritures (POST/PUT) : `credentials:'same-origin'` + header `X-Atlassian-Token: no-check` (obligatoire pour les uploads, sinon blocage XSRF).

## 7. Sauvegarde partagée (jamais localStorage seul)

Exigence de Ruben : les données sont **sur la page**, visibles par tout le monde. `localStorage` ne sert que de brouillon/cache de secours.

- **JSON en pièce jointe** (défaut) : `nom-widget-data.json`, ou un fichier par instance/groupe (`dtc-opportunities-lio-d.json`).
- Autosave avec debounce (~2,5 s), chip de statut (Enregistré / En cours / Hors ligne / Lecture seule), bouton « Sync now ».
- Avant d'écrire, relire `version.number` : s'il a bougé, **fusion champ par champ** ou demande avant d'écraser. Polling 60–90 s pour récupérer les modifs des autres.
- 403 sur l'upload → mode lecture seule explicite (il faut le droit « ajouter des pièces jointes »).
- Chaque save crée une version de PJ : prévoir l'option de couper l'autosave.
- Import/reset d'un JSON = **remplacement**, pas fusion.
- Plusieurs instances sur une page (onglets Aura) : attribut `data-xyz-id` obligatoire → un fichier et un cache par instance, garde anti-doublon qui affiche une erreur au lieu d'écraser.
- Communication live entre widgets d'une même page : global + événement (`window.__DTCW_DATA` + `dtcw:update`).

## 8. Cognos (12.0.3)

- Le code iframe Cognos collé tel quel dans une macro HTML s'affiche. Recopier **tous** ses attributs (`allow`, `gesture`…) en le parsant avec `DOMParser`, pas par regex.
- Iframe configurable sans toucher au code : bouton Réglages → coller le code iframe/URL → config partagée (PJ ou content property).
- Plusieurs dashboards : chargement **séquentiel**, et créer l'iframe une seule fois après lecture de la config (le double chargement donne « Impossible d'extraire le tableau de bord »).
- Masquer le chrome Cognos : paramètres `ui_appbar=false&ui_navbar=false`, sinon recadrage côté client.
- « Figer » un dashboard : Screen Capture API (`getDisplayMedia`, validation de l'utilisateur à chaque fois), tuiles ×2/×3 avec chevauchement (évite la ligne noire en scaling Windows non entier), PNG stocké en PJ → visible sans accès au data pack.
- Lire les chiffres d'un iframe Cognos : **impossible** (cross-origin). Pour les données : export Excel natif du rapport → bouton « Importer un Excel » (SheetJS) dans le widget.

## 9. Conventions de design (validées par Ruben)

- Look **éditorial / infographie BI** : angles vifs, filets, palette retenue, typographie moderne (Segoe UI Variable / SF Pro / Inter, jamais Arial).
- **Interdits** (« trop IA / vibe-coded ») : glassmorphism, faux Liquid Glass, dégradés, néon, couleurs criardes, conteneurs arrondis partout, emojis (→ icônes SVG inline), fausses télémétries et micro-labels décoratifs, animation permanente.
- Animations légères avec rebond (« bouncy »), en respectant `prefers-reduced-motion` (souvent actif en VDI : prévoir un override `motion=on`).
- Une touche de « blob tracking » acceptée, à dose légère.
- **UI en anglais** par défaut. Les valeurs littérales attendues dans les tableaux sources restent telles quelles (« Déroulé », labels `a6-*`).
- Jamais de **taux de présence** (%) dans un widget d'effectif ou d'absences.
- TV : 16:9 fixe, polices très grandes. PC : responsive dans la largeur de la page.
- Un objet `XXX_CONFIG` en tête du `.js` + attributs `data-*` sur le conteneur pour les réglages par page. CSS scopé sous `#xyz-app` (ou Shadow DOM).
- Données démo embarquées : le widget s'ouvre en standalone et affiche « Données démo » vs « Live · Confluence ».
- Erreurs explicites à l'écran, jamais d'échec silencieux.
- Vocabulaire métier corrigé = définitif (EPCU pas EFA, BFF pas EFF, AGS = ArianeGroup).

## 10. Méthode de travail

1. Relire le code existant et ces conventions avant de patcher. Traiter les listes de modifs numérotées point par point.
2. Ne jamais demander les vraies données (confidentielles). Bâtir à partir de la structure décrite et générer des fichiers d'exemple fictifs au même format (Excel, PDF, drawio).
3. Tester avant de livrer :
   - `node --check` sur chaque JS, plus le scan de caractères interdits sur la macro ;
   - Playwright (ou jsdom) sur une page Confluence simulée : `<meta name="ajs-page-id">`, `<meta name="ajs-context-path">`, mock de `/download/attachments/…` servi en `application/octet-stream`, de `/rest/api/content/**` (404 avant le 1er save, puis versions, 409, 403, 500), d'un `define()` AMD global et d'un `window.Chart` v2 préexistant ;
   - captures d'écran, plusieurs largeurs, clair/sombre si applicable.
4. Livrer : `xxx-macro.html` + `xxx-widget.js` + libs aux noms exacts (zip si nombreux) + installation numérotée :
   1. Éditer la page → insérer la content layout macro (Refined) → bloc HTML ;
   2. coller `xxx-macro.html` ;
   3. joindre les fichiers à la page **avec ces noms exacts** ;
   4. publier ;
   5. vérifier que le 1er enregistrement crée `xxx-data.json`.
5. Dire clairement « testé en simulation, pas sur ta vraie instance » et lister ce qu'il faut valider (droits PJ pour toute l'équipe, accumulation de versions, duplication de template…). Marquer « à valider » chaque règle métier ambiguë.
6. Pour une correction : fichier complet de remplacement par défaut. Un snippet seulement si la modif tient en quelques lignes.

## 11. Diagnostic rapide

| Symptôme | Cause probable | Fix |
|---|---|---|
| Le code s'affiche en texte sur la page | `&quot;` converti en `"` dans `onerror` | Loader sans `"`, `<`, `>`, `&` (§3) |
| « Invalid or unexpected token », bloqué sur « Chargement » | JS inline corrompu par Velocity / `.html()` | Passer le JS en PJ (§3) ou pipeline ES5-safe (§5) |
| Rien ne se passe, aucune erreur | `<script>` inline dans l'empty layout | Loader `img onerror` |
| Widget écrasé à quelques px | Empty/content layout macro | Hauteur explicite sur le conteneur |
| `THREE` / `ExcelJS` / `jspdf` undefined après injection | Lib captée par le `define` AMD de Confluence | Masquer `define`/`require` (§4) |
| `Chart.register is not a function` | Chart.js v2 déjà présent sur la page | Namespace privé + check de version (§4) |
| Chaque utilisateur voit des données différentes | Stockage localStorage | JSON en PJ (§7) |
| Deux widgets mélangent leurs données | Même fichier de sauvegarde | `data-xyz-id` distinct (§7) |
| `blocked by CORS policy` / réponse `opaque` | Planisware, SharePoint, Cognos | Pas de contournement front : import Excel manuel ou export planifié |
| `copy` → 404 | API de copie absente | Macro Include Page (§6) |
| Showcase qui ne tourne qu'après ~20 s | `prefers-reduced-motion` en VDI | 1re scène courte + override `motion=on` |
| Éléments du HTML statique disparus | Sanitization de la macro | Construire le DOM en JS |
