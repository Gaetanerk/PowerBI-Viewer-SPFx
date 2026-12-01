/** Informations d'intégration renvoyées par la route getEmbedToken, après validation. */
export interface IEmbedConfig {
  /** GUID du rapport Power BI (utilisé par powerbi-client). */
  reportId: string;
  embedUrl: string;
  /** Embed Token (embedToken, ou accessToken au format du tutoriel Microsoft). */
  embedToken: string;
  /** expiration (ou expiry au format du tutoriel Microsoft). */
  expiration: Date;
}

export type PowerBiErrorKind =
  | 'badRequest'
  | 'unauthorized'
  | 'forbidden'
  | 'notFound'
  | 'server'
  | 'network'
  | 'invalidResponse'
  | 'embed'
  | 'tokenExpired';

/** Erreur normalisée. Ne contient jamais de jeton : seuls le code et la référence de corrélation sont conservés. */
export class PowerBiServiceError extends Error {
  public readonly kind: PowerBiErrorKind;
  public readonly status?: number;
  public readonly code?: string;
  public readonly correlationId?: string;

  public constructor(kind: PowerBiErrorKind, message: string, details?: { status?: number; code?: string; correlationId?: string }) {
    super(message);
    // Nécessaire avec une cible ES5 pour que instanceof fonctionne sur une sous-classe d'Error.
    Object.setPrototypeOf(this, PowerBiServiceError.prototype);
    this.name = 'PowerBiServiceError';
    this.kind = kind;
    this.status = details?.status;
    this.code = details?.code;
    this.correlationId = details?.correlationId;
  }
}

/** Rapport autorisé pour l'utilisateur, renvoyé par la route reports (mode portail). */
export interface IReportInfo {
  reportId: string;
  reportName: string;
  /** Thématique de regroupement dans le portail ; undefined = rapport non classé. */
  category?: string;
  /** Ordre d'affichage dans la thématique ; undefined = ordre de la réponse. */
  order?: number;
}

/** Contrat commun au service réel (API d'intégration) et au service de simulation. */
export interface IPowerBiService {
  /** Utilisé pour le chargement initial et pour chaque renouvellement de l'Embed Token. */
  getEmbedConfig(reportId: string): Promise<IEmbedConfig>;
  /** Liste des rapports autorisés pour l'utilisateur connecté (mode portail). */
  getReports(): Promise<IReportInfo[]>;
}
