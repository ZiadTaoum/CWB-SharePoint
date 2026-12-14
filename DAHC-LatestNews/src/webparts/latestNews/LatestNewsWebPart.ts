import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'DAHCLatestNewsWebPartStrings';
import LatestNews from './components/LatestNews';
import { ILatestNewsProps } from './components/ILatestNewsProps';
import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";


export default class LatestNewsWebPart extends BaseClientSideWebPart<ILatestNewsProps> {

  private viewOptions: IPropertyPaneDropdownOption[] = [];

  public async onInit(): Promise<void> {
    await this.loadViews(); // نحمل الفيوز
    return super.onInit();
  }

  private async loadViews(): Promise<void> {

  // ✅ Normalize language to always use English site
  let siteUrl = this.context.pageContext.web.absoluteUrl;

  // إذا الـ URL يحتوي /Arabic ببدّلها → /English
  siteUrl = siteUrl.replace(/\/Arabic(\/|$)/i, '/English$1');

  // إذا ما في ولا English ولا Arabic → منضيف English آخر المسار
  if (!/\/English(\/|$)/i.test(siteUrl)) {
    siteUrl = siteUrl + '/English';
  }

  const sp = spfi(siteUrl).using(SPFx(this.context));

  try {
    const views = await sp.web.lists
      .getByTitle(this.properties.listName)
      .views
      .select("Title")();

    this.viewOptions = views.map((v: any) => ({
      key: v.Title,
      text: v.Title
    }));

    this.context.propertyPane.refresh();

  } catch (e) {
    console.error("❌ Failed to load views:", e);
  }
}



  public render(): void {

    ReactDom.render(React.createElement(
      LatestNews,
      {
        siteUrl: this.context.pageContext.web.absoluteUrl,
        listName: this.properties.listName || 'LatestNews',
        spHttpClient: this.context.spHttpClient,
        selectedView: this.properties.selectedView,

        userId: this.context.pageContext.legacyPageContext.userId,
        context: this.context,
        viewAllButtonEnabled: this.properties.viewAllButtonEnabled !== undefined ? this.properties.viewAllButtonEnabled : true,
        viewAllButtonText: this.properties.viewAllButtonText || 'View All',
        viewAllButtonUrl: this.properties.viewAllButtonUrl || '../../SitePages/AllNews.aspx',
        viewAllButtonUrlArabic: this.properties.viewAllButtonUrlArabic || '',
        filterConditions: this.properties.filterConditions || '',
        noItemsHtml: this.properties.noItemsHtml, // ✅ 
        numberOfItems: (() => {
          const numItems = this.properties.numberOfItems;
          if (!numItems) return 0;
          if (typeof numItems === 'number') return numItems;
          const parsed = parseInt(String(numItems), 10);
          return isNaN(parsed) ? 0 : parsed;
        })() // 0 means no limit
      }
    ), this.domElement);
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
                PropertyPaneTextField('listName', {
                  label: 'List Name',
                  description: 'Name of the SharePoint list to display',
                  value: this.properties.listName || 'LatestNews'
                }),
                PropertyPaneDropdown('selectedView', {
                  label: 'Select View (Optional)',
                  options: this.viewOptions
                }),

                PropertyPaneToggle('viewAllButtonEnabled', {
                  label: 'Enable View All Button',
                  onText: 'Enabled',
                  offText: 'Disabled'
                }),
                PropertyPaneTextField('viewAllButtonText', {
                  label: 'View All Button Text',
                  description: 'Text displayed on the View All button',
                  value: this.properties.viewAllButtonText || 'View All'
                }),
                PropertyPaneTextField('viewAllButtonUrl', {
                  label: 'View All Button URL (English)',
                  description: 'URL to navigate to when View All button is clicked (English)',
                  value: this.properties.viewAllButtonUrl || '../../SitePages/AllNews.aspx'
                }),
                PropertyPaneTextField('viewAllButtonUrlArabic', {
                  label: 'View All Button URL (Arabic)',
                  description: 'URL to navigate to when View All button is clicked (Arabic)',
                  value: this.properties.viewAllButtonUrlArabic || ''
                }),
                PropertyPaneTextField('numberOfItems', {
                  label: 'Number of Items',
                  description: 'Maximum number of items to display (0 = no limit)',
                  value: this.properties.numberOfItems?.toString() || '0'
                })
              ]
            },
            {
              groupName: 'Filtering',
              groupFields: [
                PropertyPaneTextField('filterConditions', {
                  label: 'Filter Conditions',
                  description: 'Filter items (e.g., "Show=1" or "Status=Active"). One condition per line. Use operators: =, !=, contains, not contains, >, <, between',
                  multiline: true,
                  rows: 4
                })
              ]
            },
            {
              groupName: 'Html Config',
              groupFields: [
                PropertyPaneTextField('noItemsHtml', {
                  label: 'No Items Found Template',
                  description: '',
                  multiline: true,
                  rows: 4
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
