/**
 * Valeurs fixes du raccordement à l'API d'intégration Power BI.
 *
 * Aucun paramètre propre à un client n'est figé dans le package : l'URL de l'API, l'ID client
 * (ressource Entra ID) et le rapport sont saisis dans le panneau de propriétés de la WebPart.
 * Le même .sppkg peut donc être déployé chez n'importe quel client.
 */

/** Route de l'Azure Function qui renvoie l'Embed Token d'un rapport (GET ?reportId=…), relative à l'URL de base. */
export const EMBED_ROUTE: string = '/api/getEmbedToken';

/** Route de l'Azure Function qui renvoie la liste des rapports autorisés pour l'utilisateur (mode portail). */
export const REPORTS_ROUTE: string = '/api/reports';

/** Délai au-delà duquel un appel à l'API est considéré comme en échec réseau. */
export const API_TIMEOUT_MS: number = 30000;

/** URL du simulateur local (tools/Start-BackendSimulator.ps1), utilisée en mode simulation si aucune URL n'est saisie. */
export const SIMULATION_DEFAULT_URL: string = 'http://localhost:7071';
