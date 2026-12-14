import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneToggle,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IDahcLatestSurveysListingProps } from './components/IDahcLatestSurveysListingProps';
import DahcLatestSurveysListing from './components/DahcLatestSurveysListing';
import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";

export interface IDahcLatestSurveysListingWebPartProps {
  viewAllUrl: string;       // property pane
  listName: string;
  selectedView?: string;
  enableShowFilter?: boolean;
}

export default class DahcLatestSurveysListingWebPart extends BaseClientSideWebPart<IDahcLatestSurveysListingWebPartProps> {

  private viewOptions: IPropertyPaneDropdownOption[] = [];
  private root?: Root;

  public async onInit(): Promise<void> {
    await this.loadViews();
    return super.onInit();
  }

  private async loadViews(): Promise<void> {
    // Normalize to always use the English site
    let siteUrl = this.context.pageContext.web.absoluteUrl;

    siteUrl = siteUrl.replace(/\/Arabic(\/|$)/i, '/English$1');

    if (!/\/English(\/|$)/i.test(siteUrl)) {
      siteUrl = `${siteUrl}/English`;
    }

    const sp = spfi(siteUrl).using(SPFx(this.context));

    try {
      const views = await sp.web.lists
        .getByTitle(this.properties.listName || 'Latest Survey')
        .views
        .select('Title')();

      this.viewOptions = views.map((v: { Title: string }) => ({
        key: v.Title,
        text: v.Title
      }));

      this.context.propertyPane.refresh();
    } catch (error) {
      console.error('❌ Failed to load views:', error);
    }
  }

  public render(): void {
    const element: React.ReactElement<IDahcLatestSurveysListingProps> = React.createElement(
      DahcLatestSurveysListing,
      {
        spHttpClient: this.context.spHttpClient,
        siteUrl: this.context.pageContext.web.absoluteUrl,
        listName: this.properties.listName || 'Latest Survey',
        viewAllUrl: this.properties.viewAllUrl || '#',
        context: this.context,
        selectedView: this.properties.selectedView,
        enableShowFilter: this.properties.enableShowFilter

      }
    );

    if (!this.root) {
      this.root = createRoot(this.domElement);
    }

    this.root.render(element);
  }

  protected onDispose(): void {
    this.root?.unmount();
    this.root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Latest Survey settings' },
          groups: [
            {
              groupName: 'Data',
              groupFields: [
                PropertyPaneTextField('listName', {
                  label: 'List Title',
                  description: 'Defaults to "Latest Survey"',
                }),
                PropertyPaneDropdown('selectedView', {
                  label: 'Select View (Optional)',
                  options: this.viewOptions
                }),
                PropertyPaneTextField('viewAllUrl', {
                  label: 'View All URL',
                  description: 'Target page for “View All”',
                }),
                PropertyPaneToggle('enableShowFilter', {
                  label: 'Filter by Show field (only show items where Show=true)',
                  onText: 'On',
                  offText: 'Off'
                }),
              ]
            }
          ]
        }
      ]
    };
  }
}
