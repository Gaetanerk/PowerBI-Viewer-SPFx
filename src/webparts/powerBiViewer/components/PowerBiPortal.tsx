import * as React from 'react';
import { MessageBarButton } from '@fluentui/react/lib/Button';
import { Icon } from '@fluentui/react/lib/Icon';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import styles from './PowerBiPortal.module.scss';
import strings from '../loc/strings';
import PowerBiViewer from './PowerBiViewer';
import { IPowerBiService, IReportInfo, PowerBiServiceError } from '../models/IPowerBiModels';

/** Couleurs personnalisables (valeurs CSS déjà validées) ; undefined = couleur par défaut. */
export interface IPortalColors {
  bannerBackground?: string;
  navBackground?: string;
  navSelected?: string;
  navHover?: string;
}

/** Couleurs par défaut, relevées sur l'App Power BI du client. Reprises dans PowerBiPortal.module.scss. */
export const DEFAULT_COLORS: Required<IPortalColors> = {
  bannerBackground: '#401d68',
  navBackground: '#401d68',
  navSelected: '#26113e',
  navHover: 'rgba(255, 255, 255, 0.1)'
};

/** Variable CSS (lue par PowerBiPortal.module.scss) associée à chaque couleur. */
const COLOR_VARIABLES: Record<keyof IPortalColors, string> = {
  bannerBackground: '--pbi-banner-bg',
  navBackground: '--pbi-nav-bg',
  navSelected: '--pbi-nav-selected',
  navHover: '--pbi-nav-hover'
};

export interface IPowerBiPortalProps {
  /** undefined tant que la connexion à l'API n'est pas configurée. */
  service: IPowerBiService | undefined;
  /** Barre d'en-tête : nom de l'application et logo, facultatifs. */
  appName?: string;
  logoUrl?: string;
  /** Titre et texte du bandeau d'accueil (saisis dans le panneau de propriétés). */
  title: string;
  description: string;
  colors?: IPortalColors;
  /** Hauteur fixe du rapport en pixels ; undefined = hauteur automatique. */
  fixedHeight?: number;
  isEditMode: boolean;
  onConfigure?: () => void;
  /** Renseignée uniquement en mode simulation (builds de développement) : affichée dans un bandeau. */
  simulationUrl?: string;
}

export interface IReportGroup {
  /** Nom de la thématique ; chaîne vide pour les rapports non classés. */
  key: string;
  name: string;
  reports: IReportInfo[];
}

type ListState =
  | { status: 'loading' }
  | { status: 'ready'; reports: IReportInfo[] }
  | { status: 'error'; error: PowerBiServiceError };

/** Paramètre d'URL qui mémorise le rapport ouvert (lien partageable vers un rapport du portail). */
export const REPORT_URL_PARAM: string = 'rapport';
/** En dessous de cette largeur, le menu se replie et s'ouvre par-dessus le contenu. */
const NARROW_WIDTH: number = 720;

/**
 * Regroupe les rapports par thématique : thématiques dans l'ordre de leur première apparition dans la réponse,
 * rapports triés par `order` puis dans l'ordre de la réponse, rapports sans thématique à la fin.
 */
export function groupReports(reports: IReportInfo[], uncategorizedName: string): IReportGroup[] {
  const groups = new Map<string, IReportGroup>();
  const ranked = reports
    .map((report, index) => ({ report, index }))
    .sort((a, b) => {
      const orderA = a.report.order ?? Number.MAX_VALUE;
      const orderB = b.report.order ?? Number.MAX_VALUE;
      return orderA !== orderB ? orderA - orderB : a.index - b.index;
    });
  // Ordre des thématiques : première apparition dans la réponse, indépendamment du tri des rapports.
  reports.forEach(report => {
    const key = report.category || '';
    if (!groups.has(key) && key) {
      groups.set(key, { key, name: key, reports: [] });
    }
  });
  if (reports.some(report => !report.category)) {
    groups.set('', { key: '', name: uncategorizedName, reports: [] });
  }
  ranked.forEach(({ report }) => groups.get(report.category || '')?.reports.push(report));
  return Array.from(groups.values());
}

/**
 * Valide une couleur CSS saisie dans le panneau (#hex, rgb(), rgba(), hsl(), nom…). Retourne undefined si elle est
 * vide ou non reconnue par le navigateur ; les caractères qui permettraient d'ajouter d'autres déclarations sont refusés.
 */
export function normalizeCssColor(value: string | undefined): string | undefined {
  const trimmed = (value || '').trim();
  if (!trimmed || trimmed.length > 100 || /[;{}<>\\]/.test(trimmed)) {
    return undefined;
  }
  if (typeof CSS !== 'undefined' && typeof CSS.supports === 'function') {
    return CSS.supports('color', trimmed) ? trimmed : undefined;
  }
  return trimmed;
}

/**
 * Valide l'adresse du logo : https://… (image d'une bibliothèque SharePoint), chemin relatif au tenant commençant
 * par / (pas //), ou image chargée depuis le poste, enregistrée en data URL (cf. logoImage.ts).
 */
export function normalizeImageUrl(value: string | undefined): string | undefined {
  const trimmed = (value || '').trim();
  if (/^\/(?!\/)\S*$/.test(trimmed)) {
    return trimmed;
  }
  if (/^data:image\/(png|jpeg|gif|webp);base64,[A-Za-z0-9+/]+={0,2}$/.test(trimmed)) {
    return trimmed.length <= 500 * 1024 ? trimmed : undefined;
  }
  try {
    return new URL(trimmed).protocol === 'https:' ? trimmed : undefined;
  } catch {
    return undefined;
  }
}

function normalizeText(value: string): string {
  return value.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
}

/** Filtre par mot clé, sans tenir compte des accents ni de la casse : nom du rapport ou nom de la thématique. */
export function filterGroups(groups: IReportGroup[], keyword: string): IReportGroup[] {
  const needle = normalizeText(keyword.trim());
  if (!needle) {
    return groups;
  }
  return groups
    .map(group => (normalizeText(group.name).indexOf(needle) >= 0
      ? group
      : { ...group, reports: group.reports.filter(report => normalizeText(report.reportName).indexOf(needle) >= 0) }))
    .filter(group => group.reports.length > 0);
}

function readReportFromUrl(): string | undefined {
  try {
    return new URL(window.location.href).searchParams.get(REPORT_URL_PARAM) || undefined;
  } catch {
    return undefined;
  }
}

/** Met à jour le paramètre ?rapport= sans recharger la page ni ajouter d'entrée dans l'historique. */
function writeReportToUrl(reportId: string | undefined): void {
  try {
    const url = new URL(window.location.href);
    if (reportId) {
      url.searchParams.set(REPORT_URL_PARAM, reportId);
    } else {
      url.searchParams.delete(REPORT_URL_PARAM);
    }
    if (url.href !== window.location.href) {
      window.history.replaceState(window.history.state, '', url.href);
    }
  } catch {
    // Environnement sans History API : le lien direct n'est simplement pas mis à jour.
  }
}

function toServiceError(error: unknown): PowerBiServiceError {
  return error instanceof PowerBiServiceError
    ? error
    : new PowerBiServiceError('invalidResponse', error instanceof Error ? error.message : 'Erreur inattendue');
}

/** Icône de rapport Power BI (cadre gris et histogramme doré), comme dans la navigation d'une App Power BI. */
const ReportIcon: React.FC = () => (
  <svg className={styles.reportIcon} viewBox="0 0 20 20" aria-hidden="true" focusable="false">
    <rect x="1.5" y="1.5" width="17" height="17" rx="3" fill="#f4f4f4" stroke="#d1d1d1" />
    <rect x="5" y="9" width="2" height="6" fill="#b87c0e" />
    <rect x="9" y="5" width="2" height="10" fill="#b87c0e" />
    <rect x="13" y="7" width="2" height="8" fill="#b87c0e" />
  </svg>
);

/**
 * Icône du bouton de menu, comme dans l'en-tête d'une App Power BI : cadre arrondi, barre du volet à gauche et
 * flèche vers la gauche (menu ouvert : réduire) ou vers la droite (menu fermé : développer).
 */
const PanelIcon: React.FC<{ expanded: boolean }> = ({ expanded }) => (
  <svg
    className={styles.panelIcon}
    viewBox="0 0 20 20"
    aria-hidden="true"
    focusable="false"
    fill="none"
    stroke="currentColor"
    strokeWidth={1.4}
    strokeLinecap="round"
    strokeLinejoin="round"
  >
    <rect x="2.5" y="3.5" width="15" height="13" rx="2.5" />
    <path d="M6.5 7v6" />
    {expanded
      ? <path d="M14 10H9M11.25 7.5 8.75 10l2.5 2.5" />
      : <path d="M9 10h5M11.75 7.5 14.25 10l-2.5 2.5" />}
  </svg>
);

const PowerBiPortal: React.FC<IPowerBiPortalProps> = ({
  service, appName, logoUrl, title, description, colors, fixedHeight, isEditMode, onConfigure, simulationUrl
}) => {
  const rootRef = React.useRef<HTMLDivElement>(null);
  const [list, setList] = React.useState<ListState>({ status: 'loading' });
  const [reloadKey, setReloadKey] = React.useState(0);
  const [selectedId, setSelectedId] = React.useState<string | undefined>(undefined);
  const [keyword, setKeyword] = React.useState('');
  // Thématiques du menu latéral : repliées par défaut, dépliées au clic.
  const [expandedNav, setExpandedNav] = React.useState<Set<string>>(() => new Set());
  // Thématiques de la page d'accueil : repliées par défaut aussi (une recherche par mot clé les déplie toutes).
  const [expandedHome, setExpandedHome] = React.useState<Set<string>>(() => new Set());
  const [narrow, setNarrow] = React.useState(false);
  const narrowRef = React.useRef(false);
  const [menuOpen, setMenuOpen] = React.useState(true);
  const portalRef = React.useRef<HTMLDivElement>(null);
  const [fullscreen, setFullscreen] = React.useState(false);

  // Suit l'état réel du plein écran : il peut aussi être quitté par Échap ou par le navigateur.
  React.useEffect(() => {
    const onChange = (): void => setFullscreen(!!portalRef.current && document.fullscreenElement === portalRef.current);
    document.addEventListener('fullscreenchange', onChange);
    return () => document.removeEventListener('fullscreenchange', onChange);
  }, []);

  const toggleFullscreen = (): void => {
    const request = fullscreen ? document.exitFullscreen() : portalRef.current?.requestFullscreen();
    request?.catch(error => console.error('Plein écran indisponible', error));
  };

  // Largeur disponible : menu replié automatiquement sur les sections étroites et les petits écrans.
  React.useLayoutEffect(() => {
    const root = rootRef.current;
    if (!root) {
      return undefined;
    }
    const measure = (): void => {
      const isNarrow = root.clientWidth > 0 && root.clientWidth < NARROW_WIDTH;
      if (isNarrow !== narrowRef.current) {
        narrowRef.current = isNarrow;
        setNarrow(isNarrow);
        setMenuOpen(!isNarrow);
      }
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(root);
    return () => observer.disconnect();
  }, []);

  // Liste des rapports autorisés : rechargée si la configuration change ou sur « Réessayer ».
  React.useEffect(() => {
    if (!service) {
      return undefined;
    }
    let cancelled = false;
    setList({ status: 'loading' });
    service.getReports()
      .then(reports => {
        if (cancelled) {
          return;
        }
        setList({ status: 'ready', reports });
        // Lien direct ?rapport=… : ouvert uniquement s'il fait partie des rapports autorisés.
        const fromUrl = readReportFromUrl();
        const match = fromUrl && reports.find(report => report.reportId.toLowerCase() === fromUrl.toLowerCase());
        setSelectedId(match ? match.reportId : undefined);
      })
      .catch(error => {
        if (!cancelled) {
          setList({ status: 'error', error: toServiceError(error) });
        }
      });
    return () => {
      cancelled = true;
    };
  }, [service, reloadKey]);

  const reports = list.status === 'ready' ? list.reports : [];
  const groups = React.useMemo(() => groupReports(reports, strings.portal.uncategorized), [reports]);
  const visibleGroups = React.useMemo(() => filterGroups(groups, keyword), [groups, keyword]);
  const hasCategories = groups.some(group => group.key);
  const selected = reports.find(report => report.reportId === selectedId);
  const selectedGroupKey = selected ? selected.category || '' : undefined;

  // Rapport ouvert (lien direct, page d'accueil) : sa thématique est dépliée pour qu'il reste visible dans le menu.
  React.useEffect(() => {
    if (selectedGroupKey !== undefined) {
      setExpandedNav(previous => (previous.has(selectedGroupKey) ? previous : new Set(previous).add(selectedGroupKey)));
    }
  }, [selectedId, selectedGroupKey]);

  const select = (reportId: string | undefined): void => {
    setSelectedId(reportId);
    writeReportToUrl(reportId);
    if (narrow) {
      setMenuOpen(false);
    }
  };

  const toggle = (setter: React.Dispatch<React.SetStateAction<Set<string>>>, key: string): void => {
    setter(previous => {
      const next = new Set(previous);
      if (next.has(key)) {
        next.delete(key);
      } else {
        next.add(key);
      }
      return next;
    });
  };

  if (!service) {
    return (
      <div ref={rootRef}>
        {simulationUrl && <MessageBar messageBarType={MessageBarType.warning}>{strings.viewer.simulationNotice} ({simulationUrl})</MessageBar>}
        <MessageBar
          messageBarType={MessageBarType.info}
          actions={isEditMode && onConfigure ? <MessageBarButton onClick={onConfigure}>{strings.viewer.configureButton}</MessageBarButton> : undefined}
        >
          {isEditMode ? strings.portal.notConfiguredEdit : strings.portal.notConfiguredRead}
        </MessageBar>
      </div>
    );
  }

  const renderNav = (): JSX.Element => (
    <nav className={styles.nav} aria-label={title || strings.propertyPane.portalTitleDefault}>
      <button
        type="button"
        className={`${styles.navItem} ${styles.navHome} ${selected ? '' : styles.navSelected}`}
        aria-current={selected ? undefined : 'page'}
        onClick={() => select(undefined)}
      >
        {strings.portal.home}
      </button>
      {groups.map(group => {
        const expanded = expandedNav.has(group.key);
        const items = group.reports.map(report => (
          <button
            key={report.reportId}
            type="button"
            className={`${styles.navItem} ${hasCategories ? styles.navReport : ''} ${report.reportId === selectedId ? styles.navSelected : ''}`}
            aria-current={report.reportId === selectedId ? 'page' : undefined}
            title={report.reportName}
            onClick={() => select(report.reportId)}
          >
            <span className={styles.ellipsis}>{report.reportName}</span>
          </button>
        ));
        if (!hasCategories) {
          return <React.Fragment key={group.key}>{items}</React.Fragment>;
        }
        return (
          <div key={group.key}>
            <button
              type="button"
              className={`${styles.navItem} ${styles.navCategory}`}
              aria-expanded={expanded}
              onClick={() => toggle(setExpandedNav, group.key)}
            >
              <Icon iconName={expanded ? 'ChevronDown' : 'ChevronRight'} className={styles.chevron} />
              <span className={styles.ellipsis}>{group.name}</span>
            </button>
            {expanded && items}
          </div>
        );
      })}
    </nav>
  );

  const renderHome = (): JSX.Element => (
    <>
      {(title || description) && (
        <div className={styles.banner}>
          {title && <h2 className={styles.bannerTitle}>{title}</h2>}
          {description && <div className={styles.bannerText}>{description}</div>}
        </div>
      )}
      <div className={styles.toolbar}>
        <SearchBox
          className={styles.search}
          placeholder={strings.portal.filterPlaceholder}
          value={keyword}
          onChange={(_event, value) => setKeyword(value || '')}
          onClear={() => setKeyword('')}
        />
      </div>
      {visibleGroups.length === 0 && <p className={styles.emptyText}>{strings.portal.noMatch}</p>}
      {visibleGroups.map(group => {
        // Pendant une recherche, les thématiques repliées sont dépliées pour montrer les résultats.
        const expanded = !!keyword.trim() || expandedHome.has(group.key);
        return (
          <section key={group.key} className={styles.group}>
            {hasCategories && (
              <h3 className={styles.groupTitle}>
                <button type="button" className={styles.groupButton} aria-expanded={expanded} onClick={() => toggle(setExpandedHome, group.key)}>
                  <Icon iconName={expanded ? 'ChevronDown' : 'ChevronRight'} className={styles.chevron} />
                  {group.name}
                </button>
              </h3>
            )}
            {expanded && (
              <ul className={styles.reportList}>
                {group.reports.map(report => (
                  <li key={report.reportId}>
                    <button type="button" className={styles.reportItem} onClick={() => select(report.reportId)}>
                      <ReportIcon />
                      <span>{report.reportName}</span>
                    </button>
                  </li>
                ))}
              </ul>
            )}
          </section>
        );
      })}
    </>
  );

  let content: JSX.Element;
  if (list.status === 'loading') {
    content = <div className={styles.centered}><Spinner size={SpinnerSize.large} label={strings.portal.loadingList} /></div>;
  } else if (list.status === 'error') {
    const kind = list.error.kind;
    const message = kind === 'unauthorized' || kind === 'network' || kind === 'server' ? strings.errors[kind] : strings.portal.listError;
    const supportInfo = [
      list.error.status ? `HTTP ${list.error.status}` : '',
      list.error.code ? `code ${list.error.code}` : '',
      list.error.correlationId ? `référence ${list.error.correlationId}` : ''
    ].filter(Boolean).join(' · ');
    content = (
      <MessageBar
        messageBarType={MessageBarType.error}
        isMultiline
        actions={<MessageBarButton onClick={() => setReloadKey(key => key + 1)}>{strings.portal.retry}</MessageBarButton>}
      >
        {message}
        {supportInfo && <div className={styles.supportInfo}>{strings.viewer.errorDetails} : {supportInfo}</div>}
      </MessageBar>
    );
  } else if (reports.length === 0) {
    content = <MessageBar messageBarType={MessageBarType.info}>{strings.portal.empty}</MessageBar>;
  } else if (selected) {
    content = (
      <>
        <h2 className={styles.reportTitle}>{selected.reportName}</h2>
        <PowerBiViewer service={service} reportId={selected.reportId} fixedHeight={fixedHeight} isEditMode={isEditMode} />
      </>
    );
  } else {
    content = renderHome();
  }

  const showNav = list.status === 'ready' && reports.length > 0;

  // Couleurs personnalisées transmises au SCSS par des variables CSS (valeurs validées par normalizeCssColor).
  const colorStyle: Record<string, string> = {};
  (Object.keys(COLOR_VARIABLES) as (keyof IPortalColors)[]).forEach(key => {
    const value = colors?.[key];
    if (value) {
      colorStyle[COLOR_VARIABLES[key]] = value;
    }
  });

  return (
    <div ref={rootRef} className={styles.root}>
      {simulationUrl && <MessageBar messageBarType={MessageBarType.warning}>{strings.viewer.simulationNotice} ({simulationUrl})</MessageBar>}
      <div
        ref={portalRef}
        className={`${styles.portal} ${narrow ? styles.narrow : ''} ${fullscreen ? styles.fullscreen : ''}`}
        style={colorStyle as React.CSSProperties}
      >
        <div className={styles.header}>
          {showNav && (
            <button
              type="button"
              className={styles.menuButton}
              title={menuOpen ? strings.portal.hideMenu : strings.portal.showMenu}
              aria-label={menuOpen ? strings.portal.hideMenu : strings.portal.showMenu}
              aria-expanded={menuOpen}
              onClick={() => setMenuOpen(open => !open)}
            >
              <PanelIcon expanded={menuOpen} />
            </button>
          )}
          {logoUrl && <img className={styles.logo} src={logoUrl} alt="" />}
          {appName && <span className={`${styles.appName} ${styles.ellipsis}`}>{appName}</span>}
          {/* Masqué si le plein écran est bloqué (ex. iframe sans autorisation dans Teams). */}
          {document.fullscreenEnabled && (
            <button
              type="button"
              className={`${styles.menuButton} ${styles.fullscreenButton}`}
              title={fullscreen ? strings.portal.exitFullscreen : strings.portal.enterFullscreen}
              aria-label={fullscreen ? strings.portal.exitFullscreen : strings.portal.enterFullscreen}
              onClick={toggleFullscreen}
            >
              <Icon iconName={fullscreen ? 'BackToWindow' : 'FullScreen'} />
            </button>
          )}
        </div>
        <div className={styles.body}>
          {showNav && menuOpen && <aside className={styles.sidebar}>{renderNav()}</aside>}
          <div className={styles.content}>{content}</div>
        </div>
      </div>
    </div>
  );
};

export default PowerBiPortal;
