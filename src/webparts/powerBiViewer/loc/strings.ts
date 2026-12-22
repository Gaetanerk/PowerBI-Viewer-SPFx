import { PowerBiErrorKind } from '../models/IPowerBiModels';

/** Libellés de l'interface, en français (public cible francophone). */
const strings = {
  propertyPane: {
    description: 'Configurez le portail de rapports Power BI. Aucun jeton ni secret n\'est enregistré dans la page.',
    connectionGroup: 'Service de rapports',
    displayGroup: 'Affichage',
    mockModeLabel: 'Mode simulation (build de développement uniquement)',
    mockModeOn: 'Activé : simulateur local de l’API',
    mockModeOff: 'Désactivé',
    apiBaseUrlLabel: 'URL de l\'API d\'intégration Power BI',
    apiBaseUrlDescription: 'URL de base de l\'API, sans la route (ex. https://mon-service.azurewebsites.net).',
    apiBaseUrlSimulationDescription: 'Simulation : URL du simulateur local (vide = http://localhost:7071), lancé par tools/Start-BackendSimulator.ps1.',
    apiBaseUrlInvalid: 'Saisissez une URL HTTPS valide, sans paramètres.',
    apiResourceLabel: 'ID client de l\'API (Entra ID)',
    apiResourceDescription: 'Application (client) ID de l\'application Entra ID qui expose l\'API (page « Vue d\'ensemble »), ou son URI d\'ID d\'application (api://…).',
    apiResourceInvalid: 'Saisissez un GUID ou une URI commençant par api:// ou https://.',
    autoHeightLabel: 'Hauteur automatique',
    autoHeightOn: 'Adaptée au rapport et à l\'écran',
    autoHeightOff: 'Hauteur fixe',
    customHeightLabel: 'Hauteur (pixels)',
    headerGroup: 'En-tête',
    appNameLabel: 'Nom de l\'application',
    appNamePlaceholder: 'ex. Reporting MinJu',
    logoLabel: 'Logo',
    logoChooseButton: 'Choisir un logo',
    logoDescription: 'Image d\'une bibliothèque du site, ou fichier de votre poste (PNG, JPG, GIF, WebP ou SVG), affichée à gauche du nom.',
    logoError: 'Le logo n\'a pas pu être chargé. Choisissez une image PNG, JPG, GIF, WebP ou SVG de moins de 10 Mo.',
    bannerGroup: 'Bandeau d\'accueil',
    colorsGroup: 'Couleurs',
    bannerBackgroundLabel: 'Fond du bandeau d\'accueil',
    navBackgroundLabel: 'Fond du menu et de l\'en-tête',
    navSelectedLabel: 'Élément sélectionné du menu',
    navHoverLabel: 'Survol du menu',
    colorDescription: 'Couleur CSS : #hex, rgb(), rgba(), hsl() ou nom. Vide = couleur par défaut',
    colorInvalid: 'Couleur CSS non reconnue (ex. #401d68, rgb(64, 29, 104), rgba(255, 255, 255, 0.1)).',
    portalTitleLabel: 'Titre du bandeau d\'accueil',
    portalTitleDefault: 'Portail de pilotage',
    portalDescriptionLabel: 'Texte du bandeau d\'accueil',
    portalDescriptionHelp: 'Un retour à la ligne dans ce champ crée une nouvelle ligne dans le bandeau.'
  },
  portal: {
    home: 'Accueil',
    filterPlaceholder: 'Filtrer par mot clé',
    uncategorized: 'Autres rapports',
    loadingList: 'Chargement de la liste des rapports…',
    listError: 'La liste des rapports n\'a pas pu être chargée.',
    retry: 'Réessayer',
    empty: 'Aucun rapport n\'est disponible pour votre compte.',
    noMatch: 'Aucun rapport ne correspond à ce mot clé.',
    showMenu: 'Afficher le menu',
    hideMenu: 'Masquer le menu',
    enterFullscreen: 'Plein écran',
    exitFullscreen: 'Quitter le plein écran',
    notConfiguredEdit: 'Le portail n\'est pas configuré : renseignez l\'API dans les propriétés de la WebPart.',
    notConfiguredRead: 'Le portail n\'est pas encore configuré. Contactez le responsable de la page.'
  },
  viewer: {
    notConfiguredEdit: 'La visionneuse n\'est pas configurée : renseignez l\'API et l\'ID du rapport à afficher dans les propriétés de la WebPart.',
    configureButton: 'Configurer',
    notConfiguredRead: 'Aucun rapport n\'est encore configuré pour cet emplacement. Contactez le responsable de la page.',
    loading: 'Chargement du rapport…',
    errorDetails: 'Informations pour le support',
    simulationNotice: 'Mode simulation (build de développement) : données fournies par le simulateur local'
  },
  errors: {
    badRequest: 'La demande d\'affichage du rapport est invalide. Vérifiez la configuration de la visionneuse.',
    unauthorized: 'Votre identité n\'a pas pu être vérifiée par le service de rapports. Rechargez la page ; si le problème persiste, contactez l\'administrateur (autorisation d\'accès à l\'API à approuver).',
    forbidden: 'Vous n\'êtes pas autorisé à consulter ce rapport.',
    notFound: 'Le rapport demandé est introuvable ou n\'est plus disponible.',
    server: 'Le service de rapports est momentanément indisponible. Réessayez dans quelques instants en rechargeant la page.',
    network: 'Le service de rapports est inaccessible. Vérifiez votre connexion puis rechargez la page.',
    invalidResponse: 'Le service de rapports a renvoyé une réponse inattendue : le rapport ne peut pas être affiché.',
    embed: 'Le rapport Power BI ne peut pas être affiché.',
    tokenExpired: 'L\'autorisation d\'affichage du rapport a expiré et n\'a pas pu être renouvelée. Rechargez la page.'
  } as Record<PowerBiErrorKind, string>
};

export default strings;
