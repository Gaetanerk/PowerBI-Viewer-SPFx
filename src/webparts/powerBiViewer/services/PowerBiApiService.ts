import { AadHttpClient, IHttpClientOptions } from '@microsoft/sp-http';
import { IEmbedConfig, IPowerBiService, IReportInfo, PowerBiErrorKind, PowerBiServiceError } from '../models/IPowerBiModels';
import { API_TIMEOUT_MS, EMBED_ROUTE, REPORTS_ROUTE } from './apiConfig';

const GUID_PATTERN: RegExp = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
// Date ISO 8601 avec fuseau obligatoire : sans fuseau, le navigateur interpréterait l'heure en heure locale.
const ISO_DATE_WITH_TZ_PATTERN: RegExp = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:\d{2})$/;

/**
 * Valide et normalise l'URL de base saisie dans le panneau de propriétés.
 * Retourne undefined si elle est vide ou invalide (HTTPS obligatoire, http://localhost toléré pour les tests).
 */
export function normalizeApiBaseUrl(value: string | undefined): string | undefined {
  const trimmed = (value || '').trim().replace(/\/+$/, '');
  if (!trimmed) {
    return undefined;
  }
  try {
    const url = new URL(trimmed);
    const isLocalhost = url.protocol === 'http:' && url.hostname === 'localhost';
    if ((url.protocol !== 'https:' && !isLocalhost) || url.search || url.hash) {
      return undefined;
    }
    return trimmed;
  } catch {
    return undefined;
  }
}

/**
 * Valide la ressource Entra ID saisie dans le panneau : Application (client) ID (GUID) ou Application ID URI
 * (api://… ou https://…). Retourne undefined si elle est vide ou invalide.
 */
export function normalizeApiResource(value: string | undefined): string | undefined {
  const trimmed = (value || '').trim();
  if (GUID_PATTERN.test(trimmed) || /^(api|https):\/\/[^\s?#]+$/i.test(trimmed)) {
    return trimmed;
  }
  return undefined;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isNonEmptyString(value: unknown): value is string {
  return typeof value === 'string' && value.trim().length > 0;
}

function invalidResponse(detail: string): PowerBiServiceError {
  return new PowerBiServiceError('invalidResponse', `Réponse de l'API invalide : ${detail}`);
}

/**
 * Choisit le rapport dans embedUrl[] (format du tutoriel Microsoft « Embed for your customers ») :
 * celui dont le reportId correspond au rapport demandé, sinon le premier (comme l'exemple Microsoft).
 */
function pickReportDetail(details: unknown[], requestedReportId: string): Record<string, unknown> {
  const records = details.filter(isRecord);
  const requested = requestedReportId.trim().toLowerCase();
  const match = records.find(detail => isNonEmptyString(detail.reportId) && detail.reportId.toLowerCase() === requested);
  const detail = match || records[0];
  if (!detail) {
    throw invalidResponse('embedUrl[] ne contient aucun rapport');
  }
  return detail;
}

/**
 * Valide la réponse de la route d'intégration. Format de l'Azure Function :
 *   { reportId, reportName, embedUrl, embedToken, expiration }
 * Le format du tutoriel Microsoft « Embed for your customers » est également accepté :
 *   { accessToken, embedUrl: [ { reportId, reportName, embedUrl } ], expiry }
 */
export function parseEmbedConfig(json: unknown, requestedReportId: string = ''): IEmbedConfig {
  if (!isRecord(json)) {
    throw invalidResponse('objet JSON attendu');
  }
  let reportId: unknown = json.reportId;
  let embedUrl: unknown = json.embedUrl;
  if (Array.isArray(json.embedUrl)) {
    const detail = pickReportDetail(json.embedUrl, requestedReportId);
    reportId = detail.reportId;
    embedUrl = detail.embedUrl;
  }
  const embedToken: unknown = json.accessToken !== undefined ? json.accessToken : json.embedToken;
  const expiration: unknown = json.expiry !== undefined ? json.expiry : json.expiration;

  if (!isNonEmptyString(reportId) || !GUID_PATTERN.test(reportId)) {
    throw invalidResponse('reportId doit être le GUID du rapport Power BI');
  }
  if (!isNonEmptyString(embedUrl)) {
    throw invalidResponse('embedUrl manquant');
  }
  let embedHost: string;
  try {
    const url = new URL(embedUrl);
    embedHost = url.protocol === 'https:' ? url.hostname.toLowerCase() : '';
  } catch {
    embedHost = '';
  }
  if (!/(^|\.)powerbi\.com$/.test(embedHost)) {
    throw invalidResponse('embedUrl doit être une URL https du domaine powerbi.com');
  }
  if (!isNonEmptyString(embedToken)) {
    throw invalidResponse('accessToken (Embed Token) manquant');
  }
  if (!isNonEmptyString(expiration) || !ISO_DATE_WITH_TZ_PATTERN.test(expiration) || isNaN(Date.parse(expiration))) {
    throw invalidResponse('expiry doit être une date ISO 8601 avec fuseau (ex. 2026-12-01T15:00:00Z)');
  }

  return { reportId, embedUrl, embedToken, expiration: new Date(expiration) };
}

/**
 * Valide la réponse de la route reports. Format attendu :
 *   { reports: [ { reportId, reportName, category?, order? } ] }   (un tableau à la racine est aussi accepté)
 * Une entrée invalide est ignorée (avec un avertissement en console) pour ne pas priver l'utilisateur des autres
 * rapports ; un identifiant en double n'est conservé qu'une fois.
 */
export function parseReportList(json: unknown): IReportInfo[] {
  const items: unknown = Array.isArray(json) ? json : isRecord(json) ? json.reports : undefined;
  if (!Array.isArray(items)) {
    throw invalidResponse('objet { reports: [...] } attendu');
  }
  const seen = new Set<string>();
  const reports: IReportInfo[] = [];
  items.forEach((item: unknown, index: number) => {
    if (!isRecord(item) || !isNonEmptyString(item.reportId) || !isNonEmptyString(item.reportName)) {
      console.warn(`[PowerBiViewer] Entrée ${index} de la liste des rapports ignorée : reportId et reportName obligatoires.`);
      return;
    }
    const reportId = item.reportId.trim();
    if (seen.has(reportId.toLowerCase())) {
      return;
    }
    seen.add(reportId.toLowerCase());
    reports.push({
      reportId,
      reportName: item.reportName.trim(),
      category: isNonEmptyString(item.category) ? item.category.trim() : undefined,
      order: typeof item.order === 'number' && isFinite(item.order) ? item.order : undefined
    });
  });
  return reports;
}

/**
 * Convertit une réponse HTTP en erreur à partir du statut. Le corps du tutoriel Microsoft ({ status, error: "texte" })
 * n'est pas affiché ; un corps { error: { code, correlationId } } fournit en plus les informations pour le support.
 */
export function errorFromHttpStatus(status: number, body: unknown): PowerBiServiceError {
  let kind: PowerBiErrorKind;
  if (status === 400) {
    kind = 'badRequest';
  } else if (status === 401) {
    kind = 'unauthorized';
  } else if (status === 403) {
    kind = 'forbidden';
  } else if (status === 404) {
    kind = 'notFound';
  } else if (status >= 400 && status < 500 && status !== 408 && status !== 429) {
    kind = 'badRequest';
  } else {
    kind = 'server';
  }

  const error = isRecord(body) && isRecord(body.error) ? body.error : {};
  return new PowerBiServiceError(kind, `L'API a répondu HTTP ${status}`, {
    status,
    code: isNonEmptyString(error.code) ? error.code : undefined,
    correlationId: isNonEmptyString(error.correlationId) ? error.correlationId : undefined
  });
}

/** Réponse HTTP minimale attendue du transport (HttpClientResponse SPFx ou Response du navigateur). */
export interface IApiResponse {
  ok: boolean;
  status: number;
  json(): Promise<unknown>;
}

/** Transport HTTP : AadHttpClient en production, fetch vers le simulateur local en développement. */
export interface IApiTransport {
  fetch(url: string, options: IHttpClientOptions): Promise<IApiResponse>;
}

/**
 * Transport de production. L'AadHttpClient fourni par SPFx obtient silencieusement, pour l'utilisateur déjà
 * connecté à SharePoint, un jeton Entra ID délégué dont l'audience est la ressource de l'API (ID client saisi dans la WebPart),
 * et l'ajoute en en-tête Authorization: Bearer. Aucun jeton n'est manipulé ni stocké par ce code.
 */
export function createAadTransport(client: AadHttpClient): IApiTransport {
  return { fetch: (url, options) => client.fetch(url, AadHttpClient.configurations.v1, options) };
}

/** Client de l'API d'intégration Power BI (Azure Function). Identique en production et en simulation. */
export class PowerBiApiService implements IPowerBiService {
  public constructor(
    private readonly _transport: IApiTransport,
    private readonly _baseUrl: string
  ) {}

  /** GET {URL}/api/getEmbedToken?reportId=… : chargement initial et chaque renouvellement de l'Embed Token. */
  public async getEmbedConfig(reportId: string): Promise<IEmbedConfig> {
    const id = reportId.trim();
    const json = await this._request(`${EMBED_ROUTE}?reportId=${encodeURIComponent(id)}`);
    return parseEmbedConfig(json, id);
  }

  /** GET {URL}/api/reports : liste des rapports autorisés pour l'utilisateur (mode portail). */
  public async getReports(): Promise<IReportInfo[]> {
    return parseReportList(await this._request(REPORTS_ROUTE));
  }

  private async _request(pathAndQuery: string): Promise<unknown> {
    const controller = new AbortController();
    const timeout = window.setTimeout(() => controller.abort(), API_TIMEOUT_MS);
    const options: IHttpClientOptions = {
      method: 'GET',
      headers: { Accept: 'application/json' },
      signal: controller.signal
    };

    let response: IApiResponse;
    try {
      response = await this._transport.fetch(`${this._baseUrl}${pathAndQuery}`, options);
    } catch (error) {
      throw this._toTransportError(error);
    } finally {
      window.clearTimeout(timeout);
    }

    let json: unknown;
    try {
      json = await response.json();
    } catch {
      json = undefined;
    }

    if (!response.ok) {
      throw errorFromHttpStatus(response.status, json);
    }
    if (json === undefined) {
      throw invalidResponse('corps JSON absent ou illisible');
    }
    return json;
  }

  /** Erreur survenue avant toute réponse HTTP : obtention du jeton Entra ID, CORS, réseau ou délai dépassé. */
  private _toTransportError(error: unknown): PowerBiServiceError {
    const message = error instanceof Error ? error.message : '';
    // Les échecs d'obtention du jeton (consentement absent, ressource inconnue…) remontent avec un code AADSTS.
    if (/AADSTS|consent|token/i.test(message)) {
      return new PowerBiServiceError('unauthorized', 'Impossible d\'obtenir un jeton Entra ID pour l\'API', {
        code: (/AADSTS\d+/.exec(message) || [])[0]
      });
    }
    return new PowerBiServiceError('network', 'API injoignable (réseau, CORS ou délai dépassé)');
  }
}
