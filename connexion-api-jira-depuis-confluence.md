# Connecter un widget Confluence à l'API Jira (sans token, sans admin)

Ce document explique comment le widget **KPI burndown** (`kpi-burndown-widget.js`) lit les tickets Jira en direct depuis une page Confluence, et comment refaire la même chose pour un autre widget.

Contexte : Confluence Server/Data Center (`https://atlas.fr.space.corp/confluence`) et Jira Server/Data Center (`https://atlas.fr.space.corp/jira`).

---

## 1. Le principe en une phrase

Le widget tourne **dans le navigateur du lecteur**, sur la page Confluence. Il appelle l'**API REST de Jira** avec un simple `fetch()`, en envoyant les **cookies de session** du lecteur. Jira répond avec les droits de cette personne. Il n'y a ni token, ni mot de passe stocké, ni serveur intermédiaire, ni plugin.

```
Navigateur du lecteur
 ├─ page Confluence  https://atlas.fr.space.corp/confluence/...
 │    └─ kpi-burndown-widget.js
 │         └─ fetch('/jira/rest/api/2/search?...', { credentials: 'include' })
 └─ cookies de session Jira (le lecteur est déjà connecté via le SSO)
                                   │
                                   ▼
                     https://atlas.fr.space.corp/jira  →  JSON
```

## 2. Pourquoi ça marche : même origine

Un navigateur bloque normalement les appels d'une page vers un autre site (règle CORS). C'est ce qui empêche de lire Planisware, SharePoint ou Cognos depuis Confluence.

Ici, Jira et Confluence sont sur **le même domaine** (`atlas.fr.space.corp`) : seul le chemin change (`/jira` et `/confluence`). Pour le navigateur, c'est la **même origine**. L'appel n'est donc pas bloqué, et les cookies de session partent avec la requête.

> Si Jira était sur un autre domaine, il faudrait passer par le proxy « Application Link » de Confluence, ou demander à un admin Jira d'autoriser l'origine de Confluence (réglage CORS de Jira).

## 3. Le test qui l'a prouvé

Le test a été lancé dans la console du navigateur (F12, onglet Console), depuis une page Confluence. Il fait trois choses :

1. Il liste les Jira reliés à Confluence : `GET /confluence/rest/jiraanywhere/1.0/servers`. Résultat : un serveur « Jira », `https://atlas.fr.space.corp/jira`.
2. Il essaie le proxy Application Link de Confluence : `GET /confluence/plugins/servlet/applinks/proxy?appId=<id>&path=<url>/rest/api/2/myself`. Résultat : `200`.
3. Il essaie l'appel direct : `GET https://atlas.fr.space.corp/jira/rest/api/2/myself`. Résultat : **`200`**.

`/rest/api/2/myself` renvoie le profil de l'utilisateur connecté, ce qui prouve que la session est bien transmise. Le widget utilise l'**appel direct**, le plus simple. Le proxy reste une solution de secours.

Version courte du test, à coller dans la console :

```js
fetch('/jira/rest/api/2/myself', { credentials: 'include' }).then(r => r.status)
// 200 = OK · 401 = pas connecté à Jira dans ce navigateur
```

## 4. Les appels faits par le widget

Tous les appels passent par une seule fonction :

```js
function jget(path) {
  return fetch('/jira' + path, {
    credentials: 'include',              // envoie les cookies de session
    headers: { Accept: 'application/json' },
    cache: 'no-store'                    // toujours des données fraîches
  }).then(r => {
    if (r.status === 401 || r.status === 403) throw new Error('Accès Jira refusé : se connecter à Jira');
    if (!r.ok) throw new Error('Erreur Jira HTTP ' + r.status);   // ex. 400 = JQL invalide (message lu dans errorMessages)
    return r.json();
  });
}
```

| Besoin | Appel | Remarque |
|---|---|---|
| Trouver le champ « Manager » | `GET /rest/api/2/field` | Liste de tous les champs. On cherche celui dont le nom est `Manager` et on récupère son id technique (`customfield_xxxxx`). |
| Lire les tickets | `GET /rest/api/2/search?jql=…&fields=…&expand=changelog&maxResults=100&startAt=…` | JQL encodée avec `encodeURIComponent`. |

Champs demandés : `summary, status, assignee, duedate, created, resolutiondate, resolution`, plus le champ Manager.

`expand=changelog` renvoie l'**historique** de chaque ticket : tous les changements de statut et de résolution, avec leur date. C'est ce qui permet de reconstruire le passé.

Écritures : **aucune**. Le widget ne fait que des `GET`.

## 5. Pagination

Jira renvoie au maximum 100 tickets par appel (parfois moins selon la configuration du serveur).

1. Premier appel avec `startAt=0` : on lit `total` et `maxResults` dans la réponse.
2. On calcule les `startAt` restants (100, 200, …).
3. On les appelle par lots de 3 en parallèle, pour aller vite sans surcharger Jira.
4. On concatène tous les `issues`.

## 6. La JQL : ouverts maintenant, plus historique

L'utilisateur fournit la JQL des **tickets ouverts**, par exemple :

```
(project = A6 or project = A6B2) AND issuetype IN (Action, Task) AND affectedVersion is not EMPTY AND resolution = Unresolved
```

Pour dessiner le passé, il faut aussi les tickets **fermés pendant la période affichée**. Le widget transforme donc la JQL :

1. Il retire `ORDER BY …`.
2. Il retire la clause `resolution = Unresolved` (ou `is EMPTY`).
3. Il ajoute la condition de période.

```
((project = A6 or project = A6B2) AND issuetype IN (Action, Task) AND affectedVersion is not EMPTY)
AND (resolution = Unresolved OR resolved >= "2026-09-24")
```

La date est le début de la période d'historique choisie (3M, 6M, 1Y…). Si on choisit une période plus ancienne, le widget refait l'appel avec une date plus ancienne. Si la JQL n'a pas de clause de résolution (cas du NQT), seule la condition de période est ajoutée.

## 7. Reconstruire l'historique

Pour chaque ticket, on connaît sa date de création, son statut et sa résolution actuels, et la liste datée des changements (`changelog.histories[].items[]`, champs `status` et `resolution`, avec `fromString`).

**Situation d'un ticket à une date D :**

- Si le ticket a été créé après D, il n'existait pas encore.
- Sinon, on cherche le premier changement de statut **après** D. Sa valeur `fromString` est le statut qu'avait le ticket à la date D. S'il n'y a aucun changement après D, c'est le statut actuel.
- On fait de même pour la résolution. Le ticket était **ouvert** à la date D si sa résolution était vide à cette date.

On applique ce calcul à la fin de chaque période (semaine, mois ou année), et la dernière barre correspond à maintenant. On obtient ainsi les barres empilées par statut.

Les autres calculs en découlent :

- Courbe **Opened vs closed** : dates de création (`created`) contre dates de résolution (`resolutiondate`).
- Projection : `duedate` des tickets ouverts.

## 8. Détails techniques utiles

- **Format des dates Jira** : `2026-10-01T12:33:44.123+0100`. Certains navigateurs ne savent pas lire `+0100` sans les deux-points. Le widget le convertit en `+01:00` avant de le lire.
- **Liens vers les tickets** : `https://atlas.fr.space.corp/jira/browse/<KEY>`.
- **Champs « objet »** : l'assignee ou le manager peuvent être un utilisateur (`displayName`), une option (`value`) ou une liste. On en extrait un texte lisible.
- **Plusieurs burndowns sur une page** : chaque bloc a sa JQL. Les résultats sont gardés en mémoire pendant la visite, pour ne pas rappeler Jira à chaque clic.

## 9. Installation dans Confluence (rappel)

Les scripts externes sont bloqués par la politique de sécurité (CSP) de Confluence. Le widget est donc :

1. **joint à une page** (`kpi-burndown-widget.js`) ;
2. **chargé par un petit lanceur** dans le bloc HTML de la content layout macro : une image invisible dont l'événement `onerror` télécharge le `.js` avec `fetch`, puis l'injecte dans la page ;
3. **réglé dans le HTML collé**, sans toucher au JavaScript :

```html
<div id="kbd-app" data-js="kpi-burndown-widget.js" data-page-id=""
     data-jql="project = A6 AND ... AND resolution = Unresolved"
     data-history-weeks="12" data-title="Mon burndown">
```

Règle : pas de guillemets doubles `"` dans `data-jql`, utiliser des guillemets simples `'`. Jira accepte les deux.

## 10. Limites et sécurité

- **Droits** : chaque lecteur voit les données avec **ses propres droits Jira**. Sans accès au projet, ou avec une session Jira expirée, il voit un message d'erreur clair (HTTP 401/403).
- **Aucun secret** : pas de mot de passe ni de token dans le code ni sur la page.
- **Lecture seule** : le widget ne modifie rien dans Jira.
- **Historique au présent** : il est reconstruit à partir des tickets qui correspondent à la JQL **aujourd'hui**. Un ticket dont la version ou le type a changé est compté selon sa valeur actuelle.
- **Volume** : une très longue période (« All », 5 ans) peut charger beaucoup de tickets avec leur historique. Le chargement est alors plus lent.
- **Hors Confluence** : sur un autre domaine, l'appel direct serait bloqué (CORS). La méthode ne fonctionne que parce que Jira et Confluence partagent `atlas.fr.space.corp`.

## 11. Réutiliser la méthode dans un autre widget

Le minimum à copier :

```js
async function jiraSearch(jql, fields) {
  const out = [];
  let startAt = 0, total = 1;
  while (startAt < total) {
    const r = await fetch('/jira/rest/api/2/search?jql=' + encodeURIComponent(jql) +
      '&fields=' + fields.join(',') + '&maxResults=100&startAt=' + startAt,
      { credentials: 'include', headers: { Accept: 'application/json' } });
    if (!r.ok) throw new Error('Jira HTTP ' + r.status);
    const j = await r.json();
    out.push(...j.issues);
    total = j.total;
    startAt += j.issues.length || 100;
  }
  return out;
}

// exemple
jiraSearch('project = NQT AND resolution = Unresolved', ['summary', 'status', 'duedate'])
  .then(list => console.log(list.length, 'tickets'));
```

Ajoute `&expand=changelog` à la requête si tu as besoin de l'historique des statuts.
