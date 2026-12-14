import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import {
  BaseClientSideWebPart
} from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';
import InternalOffers from './components/InternalOffers';
import { IInternalOffersProps } from './components/IInternalOffersProps';

import { spfi, SPFI } from '@pnp/sp';
import { SPFx } from "@pnp/sp/presets/all";

export interface IInternalOffersWebPartProps {
  listId: string;
}

export default class InternalOffersWebPart extends BaseClientSideWebPart<IInternalOffersWebPartProps> {
  private _sp: SPFI;
  private lists: { key: string, text: string }[] = [];

  public async onInit(): Promise<void> {
    await super.onInit();
    this._sp = spfi().using(SPFx(this.context));
    await this.loadLists();  // Load lists on init to have dropdown options ready
  }

  private async loadLists(): Promise<void> {
    const lists = await this._sp.web.lists
      .filter("BaseTemplate eq 100 and Hidden eq false")
      .select("Id", "Title")();

    this.lists = lists.map((list: { Id: string; Title: string }) => ({
      key: list.Id,
      text: list.Title
    }));
  }

  public render(): void {
    // If listId is not selected or invalid, show a friendly message instead of the React component
    if (!this.properties.listId || !/^[0-9a-fA-F-]{36}$/.test(this.properties.listId)) {
      this.domElement.innerHTML = `<div style="padding:20px; font-size:16px; color:#666;">
        Please select a valid SharePoint list in the web part properties.
      </div>`;
      return;
    }

    const element: React.ReactElement<IInternalOffersProps> = React.createElement(
      InternalOffers,
      {
        listId: this.properties.listId,
        context: this.context
      }
    );
    ReactDom.render(element, this.domElement);
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Configure Internal Offers" },
          groups: [
            {
              groupFields: [
                PropertyPaneDropdown('listId', {
                  label: "Select a SharePoint List",
                  options: this.lists
                })
              ]
            }
          ]
        }
      ]
    };
  }

  protected onPropertyPaneConfigurationStart(): void {
    // Reload lists each time property pane opens to get latest lists
    this.loadLists().then(() => this.context.propertyPane.refresh());
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
