// Portail : regroupement et filtre des rapports, navigation entre l'accueil et un rapport.

const mockEmbedded: { id: string }[] = [];

jest.mock('@microsoft/sp-http', () => ({ AadHttpClient: { configurations: { v1: {} } } }));
jest.mock('powerbi-client', () => ({
  models: {
    TokenType: { Aad: 0, Embed: 1 },
    Permissions: { Read: 0 },
    BackgroundType: { Transparent: 1 },
    LayoutType: { Custom: 2 },
    DisplayOption: { FitToPage: 0, FitToWidth: 1 },
    TraceType: { Fatal: 6 }
  },
  factories: {},
  service: {
    Service: class {
      public embed(_element: HTMLElement, config: { id: string }): unknown {
        mockEmbedded.push(config);
        return {
          on: () => undefined,
          updateSettings: () => Promise.resolve(),
          getActivePage: () => Promise.resolve(undefined)
        };
      }
      public reset(): void { /* rien à libérer */ }
    }
  }
}));

import * as React from 'react';
import * as ReactDom from 'react-dom';
import { act } from 'react-dom/test-utils';
import PowerBiPortal, { filterGroups, groupReports, IPortalColors, normalizeCssColor, normalizeImageUrl } from './PowerBiPortal';
import strings from '../loc/strings';
import { IEmbedConfig, IPowerBiService, IReportInfo, PowerBiServiceError } from '../models/IPowerBiModels';

const REPORTS: IReportInfo[] = [
  { reportId: 'r1', reportName: 'Indicateurs téléphoniques', category: 'Qualité de gestion', order: 2 },
  { reportId: 'r2', reportName: 'Suivi des Affiliations', category: 'Affiliation', order: 1 },
  { reportId: 'r3', reportName: 'Qualité des outils SI', category: 'Qualité de gestion', order: 1 },
  { reportId: 'r4', reportName: 'Rapport libre' }
];

describe('groupReports', () => {
  it('regroupe par thématique dans l\'ordre d\'apparition, trie par order, non classés à la fin', () => {
    const groups = groupReports(REPORTS, 'Autres');
    expect(groups.map(group => group.name)).toEqual(['Qualité de gestion', 'Affiliation', 'Autres']);
    expect(groups[0].reports.map(report => report.reportId)).toEqual(['r3', 'r1']);
    expect(groups[2].reports.map(report => report.reportId)).toEqual(['r4']);
  });

  it('conserve l\'ordre de la réponse quand order est absent', () => {
    const groups = groupReports([{ reportId: 'b', reportName: 'B' }, { reportId: 'a', reportName: 'A' }], 'Autres');
    expect(groups[0].reports.map(report => report.reportId)).toEqual(['b', 'a']);
  });
});

describe('filterGroups', () => {
  const groups = groupReports(REPORTS, 'Autres');

  it('filtre sans tenir compte des accents ni de la casse', () => {
    const result = filterGroups(groups, 'TELEPHON');
    expect(result).toHaveLength(1);
    expect(result[0].reports.map(report => report.reportId)).toEqual(['r1']);
  });

  it('garde tous les rapports d\'une thématique dont le nom correspond', () => {
    const result = filterGroups(groups, 'affiliation');
    expect(result.map(group => group.name)).toEqual(['Affiliation']);
  });

  it('renvoie tout pour un mot clé vide', () => {
    expect(filterGroups(groups, '  ')).toBe(groups);
  });
});

describe('normalizeCssColor', () => {
  afterEach(() => {
    delete (window as unknown as { CSS?: unknown }).CSS;
  });

  it('accepte une couleur reconnue par le navigateur et refuse les autres', () => {
    (window as unknown as { CSS: unknown }).CSS = { supports: (_property: string, value: string) => value !== 'pas-une-couleur' };
    expect(normalizeCssColor(' rgba(255, 255, 255, 0.1) ')).toBe('rgba(255, 255, 255, 0.1)');
    expect(normalizeCssColor('pas-une-couleur')).toBeUndefined();
  });

  it('refuse une valeur vide ou qui ajouterait d\'autres déclarations CSS', () => {
    expect(normalizeCssColor('')).toBeUndefined();
    expect(normalizeCssColor(undefined)).toBeUndefined();
    expect(normalizeCssColor('red; display: none')).toBeUndefined();
    expect(normalizeCssColor('red}</style>')).toBeUndefined();
  });
});

describe('normalizeImageUrl', () => {
  it('accepte https:// et un chemin commençant par /', () => {
    expect(normalizeImageUrl('https://contoso.sharepoint.com/SiteAssets/logo.png')).toBe('https://contoso.sharepoint.com/SiteAssets/logo.png');
    expect(normalizeImageUrl(' /sites/Testdev/SiteAssets/logo.png ')).toBe('/sites/Testdev/SiteAssets/logo.png');
  });

  it('accepte un logo chargé depuis le poste (data URL d\'image) et refuse les autres data URL', () => {
    expect(normalizeImageUrl('data:image/png;base64,iVBORw0KGgo=')).toBe('data:image/png;base64,iVBORw0KGgo=');
    expect(normalizeImageUrl('data:text/html;base64,PHNjcmlwdD4=')).toBeUndefined();
    expect(normalizeImageUrl('data:image/svg+xml;base64,PHN2Zz4=')).toBeUndefined();
  });

  it('refuse http://, javascript:, // et le texte libre', () => {
    expect(normalizeImageUrl('http://contoso.fr/logo.png')).toBeUndefined();
    // Chaîne construite pour ne pas déclencher la règle de lint no-script-url.
    expect(normalizeImageUrl(['javascript', 'alert(1)'].join(':'))).toBeUndefined();
    expect(normalizeImageUrl('//contoso.fr/logo.png')).toBeUndefined();
    expect(normalizeImageUrl('logo.png')).toBeUndefined();
  });
});

describe('PowerBiPortal', () => {
  let host: HTMLDivElement;

  beforeAll(() => {
    (window as unknown as { ResizeObserver: unknown }).ResizeObserver = class {
      public observe(): void { /* jsdom : pas de mise en page */ }
      public disconnect(): void { /* idem */ }
    };
  });

  beforeEach(() => {
    jest.useFakeTimers();
    mockEmbedded.length = 0;
    window.history.replaceState(null, '', '/');
    host = document.createElement('div');
    document.body.appendChild(host);
  });

  afterEach(() => {
    act(() => {
      ReactDom.unmountComponentAtNode(host);
    });
    host.remove();
    jest.useRealTimers();
  });

  async function flush(): Promise<void> {
    await act(async () => {
      await Promise.resolve();
      await Promise.resolve();
    });
    // MessageBar (Fluent UI) affiche son texte après un setTimeout(0).
    act(() => {
      jest.advanceTimersByTime(1);
    });
  }

  function service(reports: IReportInfo[] | PowerBiServiceError): IPowerBiService {
    return {
      getReports: () => (reports instanceof PowerBiServiceError ? Promise.reject(reports) : Promise.resolve(reports)),
      getEmbedConfig: (reportId: string): Promise<IEmbedConfig> => Promise.resolve({
        reportId: `embed-${reportId}`,
        embedUrl: 'https://app.powerbi.com/reportEmbed',
        embedToken: 'TOKEN',
        expiration: new Date(Date.now() + 60 * 60 * 1000)
      })
    };
  }

  function render(portalService: IPowerBiService | undefined, extra: { appName?: string; logoUrl?: string; colors?: IPortalColors } = {}): void {
    act(() => {
      ReactDom.render(
        <PowerBiPortal service={portalService} title="Portail de pilotage" description={'Ligne 1\nLigne 2'} isEditMode={false} {...extra} />,
        host
      );
    });
  }

  function click(text: string): void {
    const button = Array.from(host.querySelectorAll('button')).find(element => element.textContent === text);
    if (!button) {
      throw new Error(`Bouton « ${text} » introuvable`);
    }
    act(() => {
      button.click();
    });
  }

  it('affiche un message si l\'API n\'est pas configurée', async () => {
    render(undefined);
    await flush();
    expect(host.textContent).toContain(strings.portal.notConfiguredRead);
  });

  it('affiche le bandeau, le menu et la liste groupée sur l\'accueil', async () => {
    render(service(REPORTS));
    await flush();
    expect(host.textContent).toContain('Portail de pilotage');
    expect(host.textContent).toContain('Ligne 1\nLigne 2');
    expect(host.querySelector('nav')?.textContent).toContain('Qualité de gestion');
    expect(host.querySelectorAll('h3')).toHaveLength(3);
    expect(mockEmbedded).toHaveLength(0);
    // Thématiques de l'accueil repliées par défaut, dépliées au clic.
    expect(host.querySelectorAll('ul button')).toHaveLength(0);
    act(() => {
      (host.querySelector('h3 button') as HTMLButtonElement).click();
    });
    expect(Array.from(host.querySelectorAll('ul button')).map(element => element.textContent)).toEqual([
      'Qualité des outils SI',
      'Indicateurs téléphoniques'
    ]);
  });

  it('affiche le logo et le nom de l\'application dans l\'en-tête', async () => {
    render(service(REPORTS), { appName: 'Reporting MinJu', logoUrl: '/SiteAssets/logo.png' });
    await flush();
    expect(host.textContent).toContain('Reporting MinJu');
    expect(host.querySelector('img')?.getAttribute('src')).toBe('/SiteAssets/logo.png');
  });

  it('transmet les couleurs personnalisées par des variables CSS', async () => {
    render(service(REPORTS), { colors: { navBackground: '#123456', navHover: 'rgba(0, 0, 0, 0.2)' } });
    await flush();
    const portal = host.querySelector('[style]') as HTMLElement;
    expect(portal.style.getPropertyValue('--pbi-nav-bg')).toBe('#123456');
    expect(portal.style.getPropertyValue('--pbi-nav-hover')).toBe('rgba(0, 0, 0, 0.2)');
    expect(portal.style.getPropertyValue('--pbi-banner-bg')).toBe('');
  });

  it('masque et réaffiche le menu avec le bouton de l\'en-tête', async () => {
    render(service(REPORTS));
    await flush();
    act(() => {
      (host.querySelector(`button[aria-label="${strings.portal.hideMenu}"]`) as HTMLButtonElement).click();
    });
    expect(host.querySelector('nav')).toBeNull();
    act(() => {
      (host.querySelector(`button[aria-label="${strings.portal.showMenu}"]`) as HTMLButtonElement).click();
    });
    expect(host.querySelector('nav')).not.toBeNull();
  });

  it('ouvre un rapport au clic, le mémorise dans l\'URL et revient à l\'accueil', async () => {
    render(service(REPORTS));
    await flush();
    // Thématiques du menu repliées par défaut : le rapport n'apparaît qu'après avoir déplié la sienne.
    const navButtonByText = (text: string): HTMLButtonElement | undefined =>
      Array.from(host.querySelectorAll<HTMLButtonElement>('nav button')).find(element => element.textContent === text);
    expect(navButtonByText('Suivi des Affiliations')).toBeUndefined();
    act(() => {
      (navButtonByText('Affiliation') as HTMLButtonElement).click();
    });
    const navButton = navButtonByText('Suivi des Affiliations');
    act(() => {
      (navButton as HTMLButtonElement).click();
    });
    await flush();
    expect(mockEmbedded.map(config => config.id)).toEqual(['embed-r2']);
    expect(host.querySelector('h2')?.textContent).toBe('Suivi des Affiliations');
    expect(window.location.search).toBe('?rapport=r2');

    click(strings.portal.home);
    await flush();
    expect(window.location.search).toBe('');
    expect(host.textContent).toContain('Ligne 1');
  });

  it('ouvre directement le rapport indiqué dans l\'URL s\'il est autorisé', async () => {
    window.history.replaceState(null, '', '/?rapport=R3');
    render(service(REPORTS));
    await flush();
    await flush();
    expect(mockEmbedded.map(config => config.id)).toEqual(['embed-r3']);
    // Seule la thématique du rapport ouvert est dépliée dans le menu.
    const navTexts = Array.from(host.querySelectorAll('nav button')).map(element => element.textContent);
    expect(navTexts).toContain('Qualité des outils SI');
    expect(navTexts).not.toContain('Suivi des Affiliations');
  });

  it('ignore un rapport de l\'URL qui n\'est pas dans la liste', async () => {
    window.history.replaceState(null, '', '/?rapport=inconnu');
    render(service(REPORTS));
    await flush();
    expect(mockEmbedded).toHaveLength(0);
    expect(host.textContent).toContain('Portail de pilotage');
  });

  it('filtre la liste par mot clé', async () => {
    render(service(REPORTS));
    await flush();
    const input = host.querySelector('input') as HTMLInputElement;
    act(() => {
      const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
      setter?.call(input, 'outils');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await flush();
    const items = Array.from(host.querySelectorAll('ul button')).map(element => element.textContent);
    expect(items).toEqual(['Qualité des outils SI']);
  });

  it('affiche un message si aucun rapport n\'est autorisé', async () => {
    render(service([]));
    await flush();
    expect(host.textContent).toContain(strings.portal.empty);
    expect(host.querySelector('nav')).toBeNull();
  });

  it('affiche l\'erreur de chargement et permet de réessayer', async () => {
    let fail = true;
    const flaky: IPowerBiService = {
      ...service(REPORTS),
      getReports: () => (fail ? Promise.reject(new PowerBiServiceError('server', 'HTTP 503', { status: 503 })) : Promise.resolve(REPORTS))
    };
    render(flaky);
    await flush();
    expect(host.textContent).toContain(strings.errors.server);
    expect(host.textContent).toContain('HTTP 503');

    fail = false;
    click(strings.portal.retry);
    await flush();
    expect(host.querySelector('nav')?.textContent).toContain('Affiliation');
  });
});
