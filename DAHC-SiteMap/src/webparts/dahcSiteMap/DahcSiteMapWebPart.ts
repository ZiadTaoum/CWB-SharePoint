import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneCheckbox,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'DahcSiteMapWebPartStrings';
import DahcSiteMap from './components/DahcSiteMap';
import { IDahcSiteMapProps } from './components/IDahcSiteMapProps';


export default class DahcSiteMapWebPart extends BaseClientSideWebPart<IDahcSiteMapProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<IDahcSiteMapProps> = React.createElement(
      DahcSiteMap,
      {
        context: this.context,
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        // The following props are required by IDahcSiteMapProps but were missing
        showNavigation: this.properties.showNavigation ?? true,
        showPages: this.properties.showPages ?? true,
        CustomHeader: this.properties.CustomHeader ?? "",
        hideEmptyLinks: this.properties.hideEmptyLinks ?? false,
        sortByOrder: this.properties.sortByOrder ?? false,
        customCss: this.properties.customCss ?? "",
        siteRoot: this.properties.siteRoot ?? ""

      }
    );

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
                , PropertyPaneTextField("CustomHeader", {
                  label: "Custom Header HTML",
                  multiline: true,
                  resizable: true,
                  description: "HTML to display as the header"
                }),
                PropertyPaneTextField("customCss", { label: "Custom CSS", multiline: true, resizable: true }),


              ]
            },
            {
              groupName: "Navigation Options",
              groupFields: [
                 PropertyPaneTextField("siteRoot", {
                  label: "Site Root (relative URL)",
                  description: "Relative URL of the site to start from (e.g. /sites/DubaiHealth/English). Leave blank for current site.",
                  value: this.properties.siteRoot || ""
                }),
                PropertyPaneCheckbox("showNavigation", {
                  text: "Show Navigation",
                  checked: true
                }),
                PropertyPaneCheckbox("hideEmptyLinks", {
                  text: "Hide Empty Links (#, /)",
                  checked: true
                }),
                PropertyPaneCheckbox("sortByOrder", {
                  text: "Sort Items By Order",
                  checked: true
                })
              ]
            },
            {
              groupName: "Pages Options",
              groupFields: [
                PropertyPaneCheckbox("showPages", {
                  text: "Show Site Pages Section",
                  checked: true
                })
              ]
            }
          ],


        }
      ]
    };
  }
}
