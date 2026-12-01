// Vérifie la validation du contrat de l'API décrit dans docs/GUIDE_DEPLOIEMENT.md (section 2).
jest.mock('@microsoft/sp-http', () => ({ AadHttpClient: { configurations: { v1: {} } } }));

import { IHttpClientOptions } from '@microsoft/sp-http';
import {
  errorFromHttpStatus,
  IApiTransport,
  normalizeApiBaseUrl,
  normalizeApiResource,
  parseEmbedConfig,
  parseReportList,
  PowerBiApiService
} from './PowerBiApiService';
import { PowerBiServiceError } from '../models/IPowerBiModels';

const validResponse = {
  reportId: 'f6bfd646-b718-44dc-a378-b73e6b528204',
  embedUrl: 'https://app.powerbi.com/reportEmbed?reportId=f6bfd646-b718-44dc-a378-b73e6b528204&groupId=be8908da-da25-452e-b220-163f52476cdd',
  embedToken: 'H4sIAAAAAAAEAB2Wxa6E',
  expiration: '2026-12-01T15:00:00Z'
};

const REPORT_GUID = validResponse.reportId;

/** Réponse de getEmbedInfo() dans l'exemple Microsoft « Embed for your customers » (Node.js, App Owns Data). */
const microsoftSampleResponse = {
  accessToken: validResponse.embedToken,
  embedUrl: [{ reportId: REPORT_GUID, reportName: 'AdventureWorks Sales', embedUrl: validResponse.embedUrl }],
  expiry: validResponse.expiration,
  status: 200
};

function kindOf(action: () => unknown): string | undefined {
  try {
    action();
    return undefined;
  } catch (error) {
    return error instanceof PowerBiServiceError ? error.kind : 'autre';
  }
}

describe('parseEmbedConfig — format du tutoriel Microsoft', () => {
  it('accepte { accessToken, embedUrl: [ { reportId, reportName, embedUrl } ], expiry, status }', () => {
    const config = parseEmbedConfig(microsoftSampleResponse, REPORT_GUID);
    expect(config).toEqual({
      reportId: REPORT_GUID,
      embedUrl: validResponse.embedUrl,
      embedToken: microsoftSampleResponse.accessToken,
      expiration: new Date('2026-12-01T15:00:00Z')
    });
  });

  it('choisit dans embedUrl[] le rapport demandé, sinon le premier', () => {
    const other = { reportId: 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee', reportName: 'Autre', embedUrl: 'https://app.powerbi.com/reportEmbed?reportId=autre' };
    const response = { ...microsoftSampleResponse, embedUrl: [other, ...microsoftSampleResponse.embedUrl] };
    expect(parseEmbedConfig(response, REPORT_GUID.toUpperCase()).reportId).toBe(REPORT_GUID);
    expect(parseEmbedConfig(response, '').reportId).toBe(other.reportId);
  });

  it.each([
    ['embedUrl[] vide', { embedUrl: [] }],
    ['accessToken vide', { accessToken: '' }],
    ['expiry sans fuseau', { expiry: '2026-12-01T15:00:00' }],
    ['embedUrl[] hors powerbi.com', { embedUrl: [{ reportId: REPORT_GUID, reportName: 'x', embedUrl: 'https://exemple.com' }] }]
  ])('rejette : %s', (_label, override) => {
    expect(kindOf(() => parseEmbedConfig({ ...microsoftSampleResponse, ...override }, REPORT_GUID))).toBe('invalidResponse');
  });
});

describe('parseEmbedConfig — format à plat', () => {
  it('accepte une réponse conforme', () => {
    const config = parseEmbedConfig(validResponse);
    expect(config.reportId).toBe(validResponse.reportId);
    expect(config.expiration.toISOString()).toBe('2026-12-01T15:00:00.000Z');
  });

  it('accepte une expiration avec décalage horaire et millisecondes', () => {
    const config = parseEmbedConfig({ ...validResponse, expiration: '2026-12-01T16:00:00.123+01:00' });
    expect(config.expiration.toISOString()).toBe('2026-12-01T15:00:00.123Z');
  });

  it.each([
    ['reportId non GUID', { reportId: 'rapport-001' }],
    ['embedUrl hors powerbi.com', { embedUrl: 'https://exemple.com/reportEmbed' }],
    ['embedUrl en http', { embedUrl: 'http://app.powerbi.com/reportEmbed' }],
    ['embedToken vide', { embedToken: '' }],
    ['expiration sans fuseau', { expiration: '2026-12-01T15:00:00' }],
    ['expiration non ISO', { expiration: '01/12/2026 15:00' }]
  ])('rejette : %s', (_label, override) => {
    expect(kindOf(() => parseEmbedConfig({ ...validResponse, ...override }))).toBe('invalidResponse');
  });
});

describe('errorFromHttpStatus', () => {
  it.each([
    [400, 'badRequest'],
    [401, 'unauthorized'],
    [403, 'forbidden'],
    [404, 'notFound'],
    [429, 'server'],
    [500, 'server'],
    [503, 'server']
  ])('HTTP %i → %s', (status, kind) => {
    expect(errorFromHttpStatus(status, undefined).kind).toBe(kind);
  });

  it('extrait code et correlationId du corps d\'erreur', () => {
    const error = errorFromHttpStatus(403, { error: { code: 'REPORT_FORBIDDEN', message: 'x', correlationId: 'abc-123' } });
    expect(error.code).toBe('REPORT_FORBIDDEN');
    expect(error.correlationId).toBe('abc-123');
  });
});

describe('normalizeApiBaseUrl', () => {
  it.each([
    ['https://func-powerbi.azurewebsites.net/', 'https://func-powerbi.azurewebsites.net'],
    ['  https://api.exemple.fr/powerbi  ', 'https://api.exemple.fr/powerbi'],
    ['http://localhost:7071', 'http://localhost:7071'],
    ['http://func-powerbi.azurewebsites.net', undefined],
    ['https://func-powerbi.azurewebsites.net/?code=secret', undefined],
    ['', undefined]
  ])('%s → %s', (input, expected) => {
    expect(normalizeApiBaseUrl(input)).toBe(expected);
  });
});

describe('normalizeApiResource', () => {
  it('accepte un ID client (GUID) ou une URI api:// / https://', () => {
    expect(normalizeApiResource(' aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee ')).toBe('aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee');
    expect(normalizeApiResource('api://aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee')).toBe('api://aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee');
    expect(normalizeApiResource('https://client.onmicrosoft.com/powerbi-api')).toBe('https://client.onmicrosoft.com/powerbi-api');
  });

  it('refuse une valeur vide ou invalide', () => {
    expect(normalizeApiResource('')).toBeUndefined();
    expect(normalizeApiResource('mon-api')).toBeUndefined();
    expect(normalizeApiResource('http://api.client.fr')).toBeUndefined();
    expect(normalizeApiResource('api://x?y=1')).toBeUndefined();
  });
});

describe('PowerBiApiService', () => {
  function transport(status: number, body: unknown): IApiTransport & { calls: Array<{ url: string; options: IHttpClientOptions }> } {
    const calls: Array<{ url: string; options: IHttpClientOptions }> = [];
    return {
      calls,
      fetch: (url, options) => {
        calls.push({ url, options });
        return Promise.resolve({ ok: status < 400, status, json: () => Promise.resolve(body) });
      }
    };
  }

  it('envoie GET {base}/api/getEmbedToken?reportId=… et lit la réponse de l\'Azure Function', async () => {
    const fake = transport(200, { ...validResponse, reportName: 'AdventureWorks Sales' });
    const config = await new PowerBiApiService(fake, 'https://func-powerbi.azurewebsites.net').getEmbedConfig(REPORT_GUID);
    expect(config).toEqual({
      reportId: REPORT_GUID,
      embedUrl: validResponse.embedUrl,
      embedToken: validResponse.embedToken,
      expiration: new Date(validResponse.expiration)
    });
    expect(fake.calls[0].url).toBe(`https://func-powerbi.azurewebsites.net/api/getEmbedToken?reportId=${REPORT_GUID}`);
    expect(fake.calls[0].options.method).toBe('GET');
    expect(fake.calls[0].options.body).toBeUndefined();
    expect(fake.calls[0].options.headers).toMatchObject({ Accept: 'application/json' });
  });

  it('accepte aussi la réponse du tutoriel Microsoft', async () => {
    const fake = transport(200, microsoftSampleResponse);
    const config = await new PowerBiApiService(fake, 'https://func-powerbi.azurewebsites.net').getEmbedConfig(REPORT_GUID);
    expect(config.embedToken).toBe(microsoftSampleResponse.accessToken);
  });

  it('encode le reportId dans l\'URL', async () => {
    const fake = transport(200, microsoftSampleResponse);
    await new PowerBiApiService(fake, 'https://x.fr').getEmbedConfig('a b&c').catch(() => undefined);
    expect(fake.calls[0].url).toBe('https://x.fr/api/getEmbedToken?reportId=a%20b%26c');
  });

  it('accepte le corps d\'erreur du tutoriel { status, error }', async () => {
    const fake = transport(403, { status: 403, error: 'Forbidden' });
    await expect(new PowerBiApiService(fake, 'http://localhost:7071').getEmbedConfig('r')).rejects.toMatchObject({ kind: 'forbidden', status: 403 });
  });

  it('convertit une réponse 403 en erreur forbidden', async () => {
    const fake = transport(403, { error: { code: 'USER_FORBIDDEN', correlationId: 'x' } });
    await expect(new PowerBiApiService(fake, 'http://localhost:7071').getEmbedConfig('r')).rejects.toMatchObject({ kind: 'forbidden', code: 'USER_FORBIDDEN' });
  });

  it('convertit un échec réseau en erreur network', async () => {
    const failing: IApiTransport = { fetch: () => Promise.reject(new TypeError('Failed to fetch')) };
    await expect(new PowerBiApiService(failing, 'http://localhost:7071').getEmbedConfig('r')).rejects.toMatchObject({ kind: 'network' });
  });

  it('envoie GET {base}/api/reports et lit la liste des rapports', async () => {
    const fake = transport(200, { reports: [{ reportId: REPORT_GUID, reportName: 'Ventes', category: 'Finance', order: 1 }] });
    const reports = await new PowerBiApiService(fake, 'https://func-powerbi.azurewebsites.net').getReports();
    expect(fake.calls[0].url).toBe('https://func-powerbi.azurewebsites.net/api/reports');
    expect(fake.calls[0].options.method).toBe('GET');
    expect(reports).toEqual([{ reportId: REPORT_GUID, reportName: 'Ventes', category: 'Finance', order: 1 }]);
  });

  it('convertit une erreur de la route reports comme celles de getEmbedToken', async () => {
    const fake = transport(401, { status: 401, error: 'Unauthorized' });
    await expect(new PowerBiApiService(fake, 'http://localhost:7071').getReports()).rejects.toMatchObject({ kind: 'unauthorized' });
  });
});

describe('parseReportList', () => {
  beforeEach(() => {
    jest.spyOn(console, 'warn').mockImplementation(() => undefined);
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  it('accepte { reports: [...] } et un tableau à la racine', () => {
    const item = { reportId: 'a', reportName: 'A' };
    expect(parseReportList({ reports: [item] })).toEqual([{ reportId: 'a', reportName: 'A', category: undefined, order: undefined }]);
    expect(parseReportList([item])).toHaveLength(1);
  });

  it('refuse une réponse sans liste', () => {
    expect(kindOf(() => parseReportList({ value: [] }))).toBe('invalidResponse');
    expect(kindOf(() => parseReportList('texte'))).toBe('invalidResponse');
  });

  it('ignore les entrées invalides et les identifiants en double', () => {
    const reports = parseReportList({
      reports: [
        { reportId: 'a', reportName: 'A', category: ' Finance ', order: 2 },
        { reportId: '', reportName: 'Sans ID' },
        { reportId: 'b' },
        'texte',
        { reportId: 'A', reportName: 'Doublon' },
        { reportId: 'c', reportName: 'C', category: '', order: 'premier' }
      ]
    });
    expect(reports).toEqual([
      { reportId: 'a', reportName: 'A', category: 'Finance', order: 2 },
      { reportId: 'c', reportName: 'C', category: undefined, order: undefined }
    ]);
    expect(console.warn).toHaveBeenCalledTimes(3);
  });
});
