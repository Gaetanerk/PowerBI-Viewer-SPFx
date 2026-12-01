import * as React from 'react';
import * as ReactDom from 'react-dom';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  type IPropertyPaneField,
  PropertyPaneLabel,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import type { IFilePickerResult } from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';
import { FilePickerTabType } from '@pnp/spfx-property-controls/lib/propertyFields/filePicker/filePickerControls/FilePicker.types';

import strings from './loc/strings';
import propertyPaneStyles from './PropertyPane.module.scss';
import PowerBiPortal, { DEFAULT_COLORS, IPortalColors, IPowerBiPortalProps, normalizeCssColor, normalizeImageUrl } from './components/PowerBiPortal';
import { resizeImageToDataUrl } from './components/logoImage';
import { IPowerBiService } from './models/IPowerBiModels';
import { createAadTransport, normalizeApiBaseUrl, normalizeApiResource, PowerBiApiService } from './services/PowerBiApiService';
import { SIMULATION_DEFAULT_URL } from './services/apiConfig';

/** Propriétés enregistrées dans la page : uniquement de la configuration, jamais de jeton ni de secret. */
export interface IPowerBiViewerWebPartProps {
  apiBaseUrl: string;
  /** ID client (GUID) ou Application ID URI de l'application Entra ID qui expose l'API : audience du jeton. */
  apiResource: string;
  /** Barre d'en-tête : nom de l'application et logo (facultatifs). */
  appName?: string;
  /** Image d'une bibliothèque SharePoint (https://…) ou image chargée depuis le poste, réduite (data URL PNG). */
  logoUrl?: string;
  /** Nom du fichier d'origine, affiché sous l'aperçu du logo dans le panneau. */
  logoName?: string;
  /** Bandeau d'accueil du portail. */
  portalTitle?: string;
  portalDescription?: string;
  /** Couleurs CSS (#hex, rgb(), rgba(), hsl(), nom) ; vide = couleur par défaut. */
  bannerBackground?: string;
  navBackground?: string;
  navSelected?: string;
  navHover?: string;
  autoHeight: boolean;
  customHeight: number;
  /** Ignoré dans le package de production (cf. _createService). */
  mockMode?: boolean;
}

/** Champs de couleur du panneau ; la couleur par défaut (DEFAULT_COLORS) sert d'exemple dans chaque champ. */
/** Formats d'image proposés par le sélecteur de logo. */
const LOGO_EXTENSIONS: string[] = ['.png', '.jpg', '.jpeg', '.gif', '.webp', '.svg'];

const COLOR_FIELDS: { property: keyof IPortalColors; label: string }[] = [
  { property: 'bannerBackground', label: strings.propertyPane.bannerBackgroundLabel },
  { property: 'navBackground', label: strings.propertyPane.navBackgroundLabel },
  { property: 'navSelected', label: strings.propertyPane.navSelectedLabel },
  { property: 'navHover', label: strings.propertyPane.navHoverLabel }
];

export default class PowerBiViewerWebPart extends BaseClientSideWebPart<IPowerBiViewerWebPartProps> {
  private _serviceKey: string | undefined;
  private _servicePromise: Promise<IPowerBiService | undefined> = Promise.resolve(undefined);
  private _logoError: string | undefined;
  /** Sélecteur de fichiers PnP, chargé à l'ouverture du panneau : absent du bundle téléchargé par les lecteurs. */
  private _filePicker: typeof import('@pnp/spfx-property-controls/lib/PropertyFieldFilePicker') | undefined;

  public render(): void {
    const servicePromise = this._getService();
    servicePromise
      .then(service => {
        // Ignore un rendu devenu obsolète si la configuration a changé entre-temps.
        if (servicePromise !== this._servicePromise) {
          return;
        }
        const props: IPowerBiPortalProps = {
          service,
          appName: (this.properties.appName || '').trim(),
          logoUrl: normalizeImageUrl(this.properties.logoUrl),
          title: (this.properties.portalTitle || '').trim(),
          description: (this.properties.portalDescription || '').trim(),
          colors: {
            bannerBackground: normalizeCssColor(this.properties.bannerBackground),
            navBackground: normalizeCssColor(this.properties.navBackground),
            navSelected: normalizeCssColor(this.properties.navSelected),
            navHover: normalizeCssColor(this.properties.navHover)
          },
          fixedHeight: this.properties.autoHeight === false ? this.properties.customHeight : undefined,
          isEditMode: this.displayMode === DisplayMode.Edit,
          onConfigure: () => this.context.propertyPane.open(),
          simulationUrl: this._getSimulationUrl()
        };
        ReactDom.render(React.createElement(PowerBiPortal, props), this.domElement);
      })
      .catch(error => console.error('[PowerBiViewer] Initialisation du service impossible', error));
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  /** Logo actuel au format attendu par le sélecteur (aperçu et bouton de suppression), undefined sans logo. */
  private _getLogoPickerResult(): IFilePickerResult | undefined {
    const url = normalizeImageUrl(this.properties.logoUrl);
    if (!url) {
      return undefined;
    }
    const name = this.properties.logoName || 'logo.png';
    return {
      fileName: name,
      fileNameWithoutExtension: name.replace(/\.[^.]+$/, ''),
      fileAbsoluteUrl: url,
      downloadFileContent: () => fetch(url).then(response => response.blob()).then(blob => new File([blob], name))
    };
  }

  /** Choix (ou suppression, result = null) d'un logo dans le sélecteur. */
  private _onLogoSelected(result: IFilePickerResult | null): void {
    this._logoError = undefined;
    this._resolveLogo(result)
      .then(logo => {
        this.properties.logoUrl = logo ? logo.url : '';
        this.properties.logoName = logo ? logo.name : '';
      })
      .catch(() => {
        this._logoError = strings.propertyPane.logoError;
      })
      .then(() => {
        this.render();
        this.context.propertyPane.refresh();
      })
      .catch(() => undefined);
  }

  /**
   * Image d'une bibliothèque SharePoint ou lien : adresse conservée telle quelle.
   * Image chargée depuis le poste (pas d'adresse) : réduite et enregistrée dans la WebPart.
   */
  private async _resolveLogo(result: IFilePickerResult | null): Promise<{ url: string; name: string } | undefined> {
    if (!result) {
      return undefined;
    }
    if (result.fileAbsoluteUrl) {
      const url = normalizeImageUrl(result.fileAbsoluteUrl);
      if (!url) {
        throw new Error('Adresse du logo refusée');
      }
      return { url, name: result.fileName };
    }
    const file = await result.downloadFileContent();
    return { url: await resizeImageToDataUrl(file), name: result.fileName };
  }

  /** URL du simulateur local lorsque le mode simulation est actif (builds de développement uniquement). */
  private _getSimulationUrl(): string | undefined {
    return DEBUG && this.properties.mockMode
      ? normalizeApiBaseUrl(this.properties.apiBaseUrl) || SIMULATION_DEFAULT_URL
      : undefined;
  }

  /** Un seul service par configuration, pour ne pas recharger la liste et le rapport à chaque rendu. */
  private _getService(): Promise<IPowerBiService | undefined> {
    const baseUrl = normalizeApiBaseUrl(this.properties.apiBaseUrl);
    const resource = normalizeApiResource(this.properties.apiResource);
    const simulationUrl = this._getSimulationUrl();
    let key = '';
    if (simulationUrl) {
      key = `simulation|${simulationUrl}`;
    } else if (baseUrl && resource) {
      key = `${resource}|${baseUrl}`;
    }
    if (key !== this._serviceKey) {
      this._serviceKey = key;
      this._servicePromise = key
        ? this._createService(baseUrl, resource, simulationUrl)
        : Promise.resolve(undefined);
    }
    return this._servicePromise;
  }

  private _createService(
    baseUrl: string | undefined,
    resource: string | undefined,
    simulationUrl: string | undefined
  ): Promise<IPowerBiService | undefined> {
    // DEBUG vaut false dans un build --production : webpack supprime alors cette branche et le transport de
    // simulation n'est pas inclus dans le package. Ne pas transformer cette méthode en "async", sinon la
    // branche devient un état de machine à états et n'est plus éliminée.
    if (DEBUG && simulationUrl) {
      return import(/* webpackChunkName: 'simulation-transport' */ './services/SimulationTransport')
        .then(module => new PowerBiApiService(module.createSimulationTransport(), simulationUrl));
    }
    if (!baseUrl || !resource) {
      return Promise.resolve(undefined);
    }
    // Jeton délégué obtenu silencieusement pour l'utilisateur connecté à SharePoint, audience = ID client saisi.
    return this.context.aadHttpClientFactory
      .getClient(resource)
      .then(client => new PowerBiApiService(createAadTransport(client), baseUrl));
  }

  protected loadPropertyPaneResources(): Promise<void> {
    return import(/* webpackChunkName: 'logo-file-picker' */ '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker')
      .then(module => {
        this._filePicker = module;
      });
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const isMock = DEBUG && !!this.properties.mockMode;
    const connectionFields: IPropertyPaneField<unknown>[] = [];

    if (DEBUG) {
      connectionFields.push(PropertyPaneToggle('mockMode', {
        label: strings.propertyPane.mockModeLabel,
        onText: strings.propertyPane.mockModeOn,
        offText: strings.propertyPane.mockModeOff
      }));
    }
    connectionFields.push(
      PropertyPaneTextField('apiBaseUrl', {
        label: strings.propertyPane.apiBaseUrlLabel,
        description: isMock ? strings.propertyPane.apiBaseUrlSimulationDescription : strings.propertyPane.apiBaseUrlDescription,
        placeholder: isMock ? SIMULATION_DEFAULT_URL : 'https://',
        onGetErrorMessage: (value: string) => (!value || normalizeApiBaseUrl(value) ? '' : strings.propertyPane.apiBaseUrlInvalid),
        deferredValidationTime: 800
      })
    );
    if (!isMock) {
      connectionFields.push(PropertyPaneTextField('apiResource', {
        label: strings.propertyPane.apiResourceLabel,
        description: strings.propertyPane.apiResourceDescription,
        placeholder: '00000000-0000-0000-0000-000000000000',
        onGetErrorMessage: (value: string) => (!value || normalizeApiResource(value) ? '' : strings.propertyPane.apiResourceInvalid),
        deferredValidationTime: 800
      }));
    }

    const headerFields: IPropertyPaneField<unknown>[] = [
      PropertyPaneTextField('appName', {
        label: strings.propertyPane.appNameLabel,
        placeholder: strings.propertyPane.appNamePlaceholder
      })
    ];
    if (this._filePicker) {
      const hasLogo = !!normalizeImageUrl(this.properties.logoUrl);
      headerFields.push(this._filePicker.PropertyFieldFilePicker('logoPicker', {
        key: 'logoPicker',
        context: this.context,
        // Un seul logo : une fois choisi, seuls l'aperçu et la corbeille restent ; le bouton revient après suppression.
        label: hasLogo ? undefined : strings.propertyPane.logoLabel,
        buttonLabel: strings.propertyPane.logoChooseButton,
        buttonClassName: hasLogo ? propertyPaneStyles.hiddenButton : undefined,
        accepts: LOGO_EXTENSIONS,
        filePickerResult: this._getLogoPickerResult() as IFilePickerResult,
        onSave: result => this._onLogoSelected(result),
        // Le logo est enregistré par _onLogoSelected (logoUrl, logoName) : le résultat brut du sélecteur, qui
        // contient une fonction, n'est pas stocké dans les propriétés de la page.
        properties: {},
        onPropertyChange: () => undefined,
        // Onglets utiles : Site (bibliothèques SharePoint), Charger (poste), Lien, Ressources de l'organisation.
        // OneDrive et Récents sont masqués : une image personnelle ne serait pas visible des autres utilisateurs.
        hideRecentTab: true,
        hideOneDriveTab: true,
        hideStockImages: true,
        hideWebSearchTab: true,
        defaultSelectedTab: FilePickerTabType.SiteFilesTab,
        storeLastActiveTab: false
      }));
    }
    headerFields.push(PropertyPaneLabel('logoHelp', { text: this._logoError || strings.propertyPane.logoDescription }));

    const bannerFields: IPropertyPaneField<unknown>[] = [
      PropertyPaneTextField('portalTitle', {
        label: strings.propertyPane.portalTitleLabel,
        placeholder: strings.propertyPane.portalTitleDefault
      }),
      PropertyPaneTextField('portalDescription', {
        label: strings.propertyPane.portalDescriptionLabel,
        description: strings.propertyPane.portalDescriptionHelp,
        multiline: true,
        rows: 5
      })
    ];

    const colorFields: IPropertyPaneField<unknown>[] = COLOR_FIELDS.map(({ property, label }) => PropertyPaneTextField(property, {
      label,
      description: `${strings.propertyPane.colorDescription} ${DEFAULT_COLORS[property]}`,
      placeholder: DEFAULT_COLORS[property],
      onGetErrorMessage: (value: string) => (!value || normalizeCssColor(value) ? '' : strings.propertyPane.colorInvalid),
      deferredValidationTime: 500
    }));

    const displayFields: IPropertyPaneField<unknown>[] = [
      PropertyPaneToggle('autoHeight', {
        label: strings.propertyPane.autoHeightLabel,
        onText: strings.propertyPane.autoHeightOn,
        offText: strings.propertyPane.autoHeightOff
      })
    ];
    if (this.properties.autoHeight === false) {
      displayFields.push(PropertyPaneSlider('customHeight', {
        label: strings.propertyPane.customHeightLabel,
        min: 300,
        max: 2000,
        step: 50,
        showValue: true
      }));
    }

    return {
      pages: [
        {
          header: { description: strings.propertyPane.description },
          groups: [
            { groupName: strings.propertyPane.connectionGroup, groupFields: connectionFields },
            { groupName: strings.propertyPane.headerGroup, groupFields: headerFields },
            { groupName: strings.propertyPane.bannerGroup, groupFields: bannerFields },
            { groupName: strings.propertyPane.colorsGroup, groupFields: colorFields },
            { groupName: strings.propertyPane.displayGroup, groupFields: displayFields }
          ]
        }
      ]
    };
  }
}
