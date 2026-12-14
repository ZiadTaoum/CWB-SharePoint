// src/webparts/latestSurveys/LatestSurveysWebPart.ts
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneToggle,
  PropertyPaneTextField,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import LatestSurveys from './components/LatestSurveys';
import { ILatestSurveysProps } from './components/ILatestSurveysProps';
import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";

export interface ILatestSurveysWebPartProps {
  viewAllUrl: string;       // property pane
  listName: string;         // property pane (default: Latest Survey)
  selectedView?: string;     // property pane - view name to use
  noItemsHtml?: string;      // property pane - custom empty state
  enableShowFilter?: boolean; // property pane - toggle to filter by Show=true
  numberOfItems?: number;    // property pane - number of items to display
}

export default class LatestSurveysWebPart
  extends BaseClientSideWebPart<ILatestSurveysWebPartProps> {

  private viewOptions: IPropertyPaneDropdownOption[] = [];
  private root: Root | undefined;

  public async onInit(): Promise<void> {
    await this.loadViews();
    return super.onInit();
  }

  private async loadViews(): Promise<void> {
    // Normalize language to always use English site
    let siteUrl = this.context.pageContext.web.absoluteUrl;

    // Replace /Arabic with /English
    siteUrl = siteUrl.replace(/\/Arabic(\/|$)/i, '/English$1');

    // If no English or Arabic found, add English to the path
    if (!/\/English(\/|$)/i.test(siteUrl)) {
      siteUrl = siteUrl + '/English';
    }

    const sp = spfi(siteUrl).using(SPFx(this.context));

    try {
      const views = await sp.web.lists
        .getByTitle(this.properties.listName || 'Latest Survey')
        .views
        .select("Title")();

      this.viewOptions = views.map((v: { Title: string }) => ({
        key: v.Title,
        text: v.Title
      }));

      this.context.propertyPane.refresh();
    } catch (e) {
      console.error("❌ Failed to load views:", e);
    }
  }

  public render(): void {
    const element: React.ReactElement<ILatestSurveysProps> = React.createElement(
      LatestSurveys,
        {
          spHttpClient: this.context.spHttpClient,
          siteUrl: this.context.pageContext.web.absoluteUrl,
          listName: this.properties.listName || 'Latest Survey',
          viewAllUrl: this.properties.viewAllUrl || '#',
          context: this.context,
          enableShowFilter: this.properties.enableShowFilter,
          selectedView: this.properties.selectedView,
          noItemsHtml: this.properties.noItemsHtml,
          numberOfItems: this.properties.numberOfItems || 4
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
                  description: 'Target page for "View All"',
                }),
                PropertyPaneToggle('enableShowFilter', {
                  label: 'Filter by Show field (only show items where Show=true)',
                  onText: 'On',
                  offText: 'Off'
                }),
                PropertyPaneTextField('noItemsHtml', {
                  label: 'No Items Found Template',
                  description: 'HTML snippet rendered when no surveys are found',
                  multiline: true,
                  rows: 4
                }),
                PropertyPaneSlider('numberOfItems', {
                  label: 'Number of Items to Display',
                  min: 1,
                  max: 20,
                  value: 4,
                  showValue: true,
                  step: 1
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
