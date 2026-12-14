import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { SPHttpClient } from '@microsoft/sp-http';

import * as strings from 'MyInformationWebPartStrings';
import MyInformation from './components/MyInformation';
import { IMyInformationProps } from './components/IMyInformationProps';

export interface IMyInformationWebPartProps {
  description: string;
}

export default class MyInformationWebPart extends BaseClientSideWebPart<IMyInformationWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private readonly DEFAULT_LEAVER_REQUEST_URL = 'https://grp.dubai.gov.ae/';

  public render(): void {
    this._loadLeaverRequestUrl()
      .then((leaverRequestUrl) => {
        this._renderComponent(leaverRequestUrl);
      })
      .catch((error) => {
        console.error('MyInformation: Failed to load LeaverRequestURL from Site Settings', error);
        this._renderComponent(this.DEFAULT_LEAVER_REQUEST_URL);
      });
  }

  private _renderComponent(leaverRequestUrl?: string): void {
    const element: React.ReactElement<IMyInformationProps> = React.createElement(MyInformation, {
      description: this.properties.description,
      isDarkTheme: this._isDarkTheme,
      environmentMessage: this._environmentMessage,
      hasTeamsContext: !!this.context.sdks.microsoftTeams,
      userDisplayName: this.context.pageContext.user.displayName,
      context: this.context,
      leaverRequestUrl: leaverRequestUrl || this.DEFAULT_LEAVER_REQUEST_URL
    });

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });
  }



  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  // Helper function to get English site URL from current site URL
  private _getEnglishSiteUrl(): string {
    // Use web.absoluteUrl to get the current subsite, not the site collection root
    const currentUrl = this.context.pageContext.web.absoluteUrl;

    try {
      const url = new URL(currentUrl);
      const pathSegments = url.pathname.split('/').filter(segment => segment.length > 0);

      // Find the index of 'English' or 'Arabic' in the path
      const langIndex = pathSegments.findIndex(seg =>
        seg.toLowerCase() === 'english' || seg.toLowerCase() === 'arabic'
      );

      if (langIndex === -1) {
        // No language segment found, append /English
        return `${url.origin}/${pathSegments.join('/')}/English`;
      }

      // Replace the language segment with 'English' and keep everything after
      const englishSegments = [...pathSegments];
      englishSegments[langIndex] = 'English';

      return `${url.origin}/${englishSegments.join('/')}`;
    } catch (error) {
      console.error('[MyInformation] Error parsing URL:', error);
      // Fallback: replace /Arabic with /English
      return currentUrl.replace(/\/Arabic(\/|$)/i, '/English$1').replace(/\/arabic(\/|$)/i, '/English$1');
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }

  private async _loadLeaverRequestUrl(): Promise<string> {
    try {
      // Get English site URL from current site (handles subsites correctly)
      const englishSiteUrl = this._getEnglishSiteUrl();
      const filter = encodeURIComponent(`Key eq 'LeaveRequestURL'`);
      const apiUrl = `${englishSiteUrl}/_api/web/lists/getbytitle('Site Settings')/items?$select=Value&$filter=${filter}`;

      const res = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);
      if (!res.ok) {
        console.warn('MyInformation: Site Settings request failed', res.status, res.statusText);
        return this.DEFAULT_LEAVER_REQUEST_URL;
      }

      const data = await res.json();
      const rawValue: string | undefined = data?.value?.[0]?.Value;
      if (!rawValue || typeof rawValue !== 'string') return this.DEFAULT_LEAVER_REQUEST_URL;

      const segments = rawValue.split(',').map(segment => segment.trim()).filter(Boolean);
      const url = segments[0] || rawValue.trim();
      return url || this.DEFAULT_LEAVER_REQUEST_URL;
    } catch (error) {
      console.error('MyInformation: Error loading LeaverRequestURL', error);
      return this.DEFAULT_LEAVER_REQUEST_URL;
    }
  }
}
