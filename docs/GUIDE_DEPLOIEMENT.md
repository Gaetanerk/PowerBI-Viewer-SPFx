# Visionneuse Power BI — Mise en place

Le package `power-bi-viewer.sppkg` ne contient qu'une valeur propre au client : le nom de l'application Entra ID de l'API, déclaré pour la demande d'accès (§ 2.3). Il suffit de le déployer et de remplir 2 champs dans la WebPart : le portail affiche les rapports autorisés pour chaque utilisateur.

```text
Page SharePoint ──► GET /api/reports                    ──► Azure Function   (liste des rapports autorisés)
   (WebPart)    ◄── { reports: [ … ] }
                ──► GET /api/getEmbedToken?reportId=…   ──► Azure Function ──► Power BI   (rapport choisi)
                ◄── { reportId, embedUrl, embedToken, expiration }
```

Les utilisateurs n'ont **pas besoin de licence Power BI** : l'espace de travail des rapports doit être sur une capacité Fabric (F) ou Power BI Embedded (A).

---

## 1. Côté API — à faire de ton côté

| ✔ | Obligation |
|---|---|
| ☐ | **Route** `GET /api/getEmbedToken?reportId=<GUID>` |
| ☐ | **Réponse** `{ reportId, reportName, embedUrl, embedToken, expiration }`, avec `expiration` au format `2026-12-01T15:00:00Z` (le champ `expiration` de GenerateToken, tel quel) |
| ☐ | **Mode portail** : route `GET /api/reports` → `{ "reports": [ { "reportId", "reportName", "category", "order" } ] }`, limitée aux **rapports autorisés pour l'utilisateur connecté**. `category` = thématique du menu, `order` = ordre dans la thématique (tous deux facultatifs) |
| ☐ | **Erreurs** par code HTTP : 401 jeton invalide · 403 non autorisé · 404 rapport inconnu · 503 indisponible |
| ☐ | **Application Entra ID** qui protège la fonction et **expose un scope délégué** (ex. `user_impersonation`), présente dans le tenant du client |
| ☐ | **Validation du jeton** reçu en `Authorization: Bearer …` (tenant, audience, scope) et des droits de l'utilisateur sur le rapport |
| ☐ | **CORS** : origine `https://<tenant>.sharepoint.com`, méthodes `GET, OPTIONS`, requête `OPTIONS` acceptée **sans authentification** |
| ☐ | Fonction en niveau *anonymous* (pas de clé `?code=`), joignable en HTTPS depuis Internet |

La WebPart rappelle la même route environ 5 minutes avant `expiration` pour renouveler le jeton : chaque appel doit générer un nouvel Embed Token.

En mode portail, la liste `/api/reports` ne sert qu'à l'affichage : `getEmbedToken` doit continuer à vérifier que l'utilisateur a le droit de voir le rapport demandé. Exemple de réponse :

```json
{
  "reports": [
    { "reportId": "f6bfd646-b718-44dc-a378-b73e6b528204", "reportName": "Indicateurs téléphoniques", "category": "Qualité de gestion", "order": 2 }
  ]
}
```

---

## 2. Déployer le package dans SharePoint

**Prérequis : un catalogue d'applications** sur le tenant du client.

1. Centre d'administration SharePoint › **Plus de fonctionnalités** › **Applications** › **Ouvrir**.
2. **Charger** `power-bi-viewer.sppkg`, puis **Activer**.
3. **Autoriser SharePoint à appeler l'API** — ⚠️ **indispensable**, une seule fois par tenant, par un administrateur : Centre d'administration SharePoint › **Avancé** › **Accès aux API** › demande `Interiale-SPN_extranet-minju-api-01` / `user_impersonation` › **Approuver**.

   La demande est déclarée dans [config/package-solution.json](../config/package-solution.json) (`webApiPermissionRequests`) : `resource` = nom affiché de l'application Entra ID de l'API, `scope` = scope délégué qu'elle expose (page « Exposer une API »). Pour un autre client, adapter ces deux valeurs et refaire le package.

   Sans cette étape, la WebPart ne peut pas obtenir de jeton : message « Votre identité n'a pas pu être vérifiée ».

---

## 3. Remplir la WebPart

Modifier la page › ajouter **Visionneuse Power BI** › bouton **Configurer** :

```text
┌─────────────────────────────────────────────────┐
│ Visionneuse Power BI                         ✕  │
│                                                 │
│ Service de rapports                             │
│                                                 │
│ URL de l'API d'intégration Power BI             │
│ ┌─────────────────────────────────────────────┐ │
│ │ https://ta-function.azurewebsites.net       │ │ ◄── ①
│ └─────────────────────────────────────────────┘ │
│ ID client de l'API (Entra ID)                   │
│ ┌─────────────────────────────────────────────┐ │
│ │ aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee        │ │ ◄── ②
│ └─────────────────────────────────────────────┘ │
│                                                 │
│ En-tête · Bandeau d'accueil · Couleurs          │ ◄── facultatif
│                                                 │
│ Affichage                                       │
│ Hauteur automatique   (●) Activée               │ ◄── laisser activé
└─────────────────────────────────────────────────┘
```

| | Champ | Valeur |
|---|---|---|
| ① | URL de l'API | URL de la Function App, **sans** `/api/getEmbedToken` |
| ② | ID client de l'API | **Application (client) ID** de l'application Entra ID de l'API (page « Vue d'ensemble ») |

Facultatif : nom de l'application et logo (en-tête), titre et texte du bandeau d'accueil, couleurs du bandeau et du menu (couleurs CSS : `#401d68`, `rgb(…)`, `rgba(…)`…).

Publier la page : le portail s'affiche avec les rapports autorisés pour l'utilisateur.

---

## 4. Si ça ne s'affiche pas

| Message | À vérifier |
|---|---|
| Le portail n'est pas configuré | Un des 2 champs est vide ou invalide |
| Aucun rapport n'est disponible pour votre compte | `/api/reports` renvoie une liste vide pour cet utilisateur |
| Votre identité n'a pas pu être vérifiée (`AADSTS…`) | Étape 2.3 non faite, ou mauvais ID client |
| Le service de rapports est inaccessible | CORS, URL de l'API, API non joignable |
| Réponse inattendue | Format de la réponse (§ 1), notamment `expiration` sans `Z` |
| Non autorisé / introuvable | Réponse 403 / 404 de l'API |
