# Visionneuse Power BI Embedded — WebPart SPFx

WebPart SharePoint Online qui affiche un rapport Power BI Embedded (scénario **« App owns data »**), y compris pour des utilisateurs invités en B2B.

La WebPart est **uniquement une visionneuse** : elle appelle l'API d'intégration (Azure Function) avec `AadHttpClient`, reçoit un Embed Token en lecture seule et affiche le rapport avec le SDK `powerbi-client`. Elle ne contient aucun secret. Seule valeur propre au client : la demande d'accès à l'API (`webApiPermissionRequests` dans [config/package-solution.json](config/package-solution.json)), à approuver dans Centre d'administration SharePoint › Accès aux API.

**Déploiement, contrat de l'API, configuration Entra ID : [docs/GUIDE_DEPLOIEMENT.md](docs/GUIDE_DEPLOIEMENT.md)** (document à transmettre à l'équipe de l'API).

## Technologies

| Élément | Version |
|---|---|
| SharePoint Framework (chaîne Heft) | 1.23.2 |
| Node.js | >= 22.14 et < 23 |
| React | 17.0.1 |
| TypeScript | 5.8 |
| Fluent UI | `@fluentui/react` 8 |
| SDK Power BI | `powerbi-client` 2.24.1 |
| Contrôles du panneau | `@pnp/spfx-property-controls` 3.25.0 (sélecteur de logo) |

## Structure

```text
src/webparts/powerBiViewer/
├── PowerBiViewerWebPart.ts            Panneau de propriétés, création du service (API réelle ou simulation)
├── components/PowerBiViewer.tsx       Affichage : powerbi-client, renouvellement du jeton, dimensionnement, erreurs
├── components/PowerBiPortal.tsx       Mode portail : menu par thématique, accueil, filtre, lien ?rapport=…
├── services/
│   ├── apiConfig.ts                   Route /api/getEmbedToken, délai d'appel, URL du simulateur
│   ├── PowerBiApiService.ts           Appel de l'API et validation des réponses
│   └── SimulationTransport.ts         Transport du mode simulation (builds de développement uniquement)
├── models/IPowerBiModels.ts           Types partagés et erreur normalisée
└── loc/strings.ts                     Libellés français

tools/Start-BackendSimulator.ps1       Simulateur local de l'API (vrais Embed Tokens)
docs/GUIDE_DEPLOIEMENT.md              Guide de déploiement et d'intégration
```

## Commandes

```bash
npm install
npm start            # build de développement + serveur local (workbench hébergé)
npx heft test        # compilation, lint et tests unitaires
npm run build        # build de production + package
```

`npm start` sert la WebPart sur `https://localhost:4321` ; ouvrir ensuite `https://<tenant>.sharepoint.com/_layouts/workbench.aspx`.

Le package est produit dans **`sharepoint/solution/power-bi-viewer.sppkg`**. Incrémenter `version` dans [config/package-solution.json](config/package-solution.json) à chaque livraison.

## Propriétés de la WebPart

| Champ | Contenu |
|---|---|
| URL de l'API d'intégration Power BI | URL de la Function App, HTTPS, sans route ni paramètre |
| ID client de l'API (Entra ID) | Application (client) ID ou Application ID URI de l'API (masqué en simulation) |
| Nom de l'application, logo | En-tête du portail (facultatifs). Logo choisi avec le sélecteur de fichiers SharePoint : image d'une bibliothèque du site, lien, ou fichier du poste (réduit à 160 px et enregistré dans la WebPart) |
| Titre et texte du bandeau | Bandeau de la page d'accueil (un retour à la ligne = une nouvelle ligne) |
| Couleurs | Fond du bandeau, fond du menu et de l'en-tête, élément sélectionné, survol : couleurs CSS (`#hex`, `rgb()`, `rgba()`, `hsl()`, nom) ; vide = couleur par défaut |
| Hauteur automatique | Activée par défaut ; sinon hauteur fixe de 300 à 2 000 px |
| Mode simulation | Builds de développement uniquement, absent du package de production |

## Mode simulation

Permet de tester la WebPart de bout en bout avec un vrai rapport Power BI, sans l'API réelle. Le simulateur reproduit exactement le contrat de l'Azure Function : `GET /api/getEmbedToken?reportId=…` → `{ reportId, reportName, embedUrl, embedToken, expiration }`, `reportId` obligatoire, en-tête `Authorization` exigé, CORS, erreurs `{ status, error }`. Il génère un vrai Embed Token à chaque appel avec votre compte Power BI (licence Pro, PPU ou essai requise).

1. Terminal 1, à la racine du projet : `./tools/Start-BackendSimulator.ps1`. Au premier lancement, il crée l'espace de travail « Visionneuse Power BI - Tests » et y publie le rapport d'exemple Microsoft AdventureWorks Sales. Il affiche ensuite les **ID des rapports disponibles**.
2. Terminal 2 : `npm start`, puis ouvrir le workbench.
3. Ajouter la WebPart, cliquer sur **Configurer** et activer **Mode simulation**. Les 14 rapports fictifs du simulateur s'affichent (3 thématiques ; chacun ouvre l'un des vrais rapports de l'espace de test sous son nom fictif).

| Option du simulateur | Effet |
|---|---|
| `-TokenLifetimeMinutes 10` | Jetons de 10 min : renouvellement observable au bout de 5 min environ |
| `-SimulateErrors` | ID de test supplémentaires : `test-acces-refuse` (403), `test-rapport-supprime` (404), `test-indisponible` (503), `test-perte-droits` (403 au renouvellement) |
| `-PbixPath "C:\chemin\rapport.pbix"` | Publie ce rapport dans l'espace de travail de test |
| `-Port 7072` | Autre port (saisir alors l'URL dans la WebPart) |

En mode simulation, la WebPart utilise le même `PowerBiApiService` qu'en production ; seul le transport change (`fetch` avec un jeton factice au lieu d'`AadHttpClient`).

## Affichage

- Largeur : 100 % de la section (sections pleine largeur acceptées).
- Hauteur automatique : page active du rapport à la largeur disponible + barre des onglets, plafonnée à la hauteur visible de l'écran ; recalculée au redimensionnement et au changement de page.
- Ajustement Power BI `FitToPage` (page entière visible, sans défilement interne) ; `FitToWidth` pour les pages très hautes.
- Plein écran : bouton à droite de l'en-tête pour afficher le portail seul sur tout l'écran, puis pour le quitter (Échap fonctionne aussi). Masqué si le navigateur ou l'hôte (iframe) bloque le plein écran.
