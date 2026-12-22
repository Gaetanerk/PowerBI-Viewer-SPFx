/**
 * Valeurs fixes du raccordement à l'API d'intégration Power BI.
 *
 * L'URL de l'API et l'ID client (ressource Entra ID) sont saisis dans le panneau de propriétés de la WebPart.
 * Seule la demande d'accès à l'API (webApiPermissionRequests, config/package-solution.json) est propre au client.
 */

/** Route de l'Azure Function qui renvoie l'Embed Token d'un rapport (GET ?reportId=…), relative à l'URL de base. */
export const EMBED_ROUTE: string = '/api/getEmbedToken';

/** Route de l'Azure Function qui renvoie la liste des rapports autorisés pour l'utilisateur (mode portail). */
export const REPORTS_ROUTE: string = '/api/reports';

/** Délai au-delà duquel un appel à l'API est considéré comme en échec réseau. */
export const API_TIMEOUT_MS: number = 30000;

/** URL du simulateur local (tools/Start-BackendSimulator.ps1), utilisée en mode simulation si aucune URL n'est saisie. */
export const SIMULATION_DEFAULT_URL: string = 'http://localhost:7071';
