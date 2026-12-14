import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  PropertyPaneToggle,
  IPropertyPaneDropdownOption
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import { spfi, SPFI } from '@pnp/sp';
import { SPFx } from '@pnp/sp/presets/all';
import "@pnp/sp/webs";
import "@pnp/sp/lists";

import LatestNewsBanner from './components/LatestNewsBanner';
import { ILatestNewsBannerProps } from './components/ILatestNewsBannerProps';

export interface ILatestNewsBannerWebPartProps {
  isArabic: boolean;
  listTitle: string;
}

export default class LatestNewsBannerWebPart extends BaseClientSideWebPart<ILatestNewsBannerWebPartProps> {
  private _sp: SPFI;
  private _listOptions: IPropertyPaneDropdownOption[] = [];
  private _listsLoaded: boolean = false;

  public async onInit(): Promise<void> {
    this._sp = spfi().using(SPFx(this.context));
    await this._loadLists();
  }

  private async _loadLists(): Promise<void> {
    try {
      const lists = await this._sp.web.lists.select('Title').filter('Hidden eq false')();
      this._listOptions = lists.map(list => ({
        key: list.Title,
        text: list.Title
      }));
      this._listsLoaded = true;
      this.context.propertyPane.refresh();
    } catch (error) {
      console.error("Error loading lists:", error);
    }
  }

  public render(): void {
    const element: React.ReactElement<ILatestNewsBannerProps> = React.createElement(
      LatestNewsBanner,
      {
        sp: this._sp,
        isArabic: this.properties.isArabic,
        listTitle: this.properties.listTitle
      }
    );
    ReactDom.render(element, this.domElement);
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
            description: "Configure the News Banner"
          },
          groups: [
            {
              groupName: "Settings",
              groupFields: [
                PropertyPaneDropdown('listTitle', {
                  label: 'Select SharePoint List',
                  options: this._listOptions,
                  disabled: !this._listsLoaded
                }),
                PropertyPaneToggle('isArabic', {
                  label: 'Display Arabic Content',
                  onText: 'Arabic',
                  offText: 'English'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}