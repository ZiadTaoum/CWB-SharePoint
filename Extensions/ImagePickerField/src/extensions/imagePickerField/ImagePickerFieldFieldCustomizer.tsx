import { Log } from '@microsoft/sp-core-library';
import {
  BaseFieldCustomizer,
  type IFieldCustomizerCellEventParameters
} from '@microsoft/sp-listview-extensibility';
import { SPHttpClient } from '@microsoft/sp-http';
import * as React from 'react';
import * as ReactDOM from 'react-dom';

import * as strings from 'ImagePickerFieldFieldCustomizerStrings';
import ImagePickerFieldHost, {
  type IImagePickerFieldHostProps,
  type IImagePickerItem
} from './components/ImagePickerFieldHost';

export interface IImagePickerFieldFieldCustomizerProperties {
  libraryTitle: string;
  maxItems?: number;
}

interface IImageLibraryItem {
  Id: number;
  FileLeafRef: string;
  FileRef: string;
  EncodedAbsThumbnailUrl?: string;
}

interface IImageLibraryResponse {
  value: IImageLibraryItem[];
}

const LOG_SOURCE: string = 'ImagePickerFieldFieldCustomizer';

export default class ImagePickerFieldFieldCustomizer
  extends BaseFieldCustomizer<IImagePickerFieldFieldCustomizerProperties> {

  private _cachedItems?: IImagePickerItem[];
  private _itemsPromise?: Promise<IImagePickerItem[]>;

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Activated ImagePickerFieldFieldCustomizer');

    if (!this.properties.libraryTitle) {
      Log.warn(LOG_SOURCE, strings.NoLibraryConfigured);
    }

    return Promise.resolve();
  }

  public onRenderCell(event: IFieldCustomizerCellEventParameters): void {
    const listItemId = event.listItem.getValueByName('ID') as number;

    const props: IImagePickerFieldHostProps = {
      currentValue: typeof event.fieldValue === 'string' ? event.fieldValue : undefined,
      loadItems: this._loadLibraryItems,
      onValueChange: async (newValue?: string): Promise<void> => {
        await this._saveFieldValue(listItemId, newValue);
      }
    };

    ReactDOM.render(<ImagePickerFieldHost {...props} />, event.domElement);
  }

  public onDisposeCell(event: IFieldCustomizerCellEventParameters): void {
    ReactDOM.unmountComponentAtNode(event.domElement);
    super.onDisposeCell(event);
  }

  private _loadLibraryItems = async (): Promise<IImagePickerItem[]> => {
    if (this._cachedItems) {
      return this._cachedItems;
    }

    if (!this.properties.libraryTitle) {
      throw new Error(strings.NoLibraryConfigured);
    }

    if (!this._itemsPromise) {
      this._itemsPromise = this._fetchLibraryItems();
    }

    return this._itemsPromise;
  };

  private async _fetchLibraryItems(): Promise<IImagePickerItem[]> {
    const top = this.properties.maxItems && this.properties.maxItems > 0 ? this.properties.maxItems : 200;
    const escapedTitle = this._escapeApostrophes(this.properties.libraryTitle);
    const baseUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
    const requestUrl =
      `${baseUrl}/_api/web/lists/getByTitle('${escapedTitle}')/items` +
      `?$select=Id,FileLeafRef,FileRef,EncodedAbsThumbnailUrl` +
      `&$orderby=Id desc&$top=${top}`;

    const response = await this.context.spHttpClient.get(requestUrl, SPHttpClient.configurations.v1);

    if (!response.ok) {
      throw new Error(strings.LoadImagesError);
    }

    const data: IImageLibraryResponse = await response.json();

    const items: IImagePickerItem[] = data.value.map((item) => ({
      id: item.Id,
      name: item.FileLeafRef,
      url: this._ensureAbsoluteUrl(item.FileRef),
      thumbnailUrl: item.EncodedAbsThumbnailUrl
    }));

    this._cachedItems = items;
    return items;
  }

  private async _saveFieldValue(listItemId: number, value?: string): Promise<void> {
    if (!listItemId) {
      throw new Error('Unable to determine list item Id.');
    }

    const listId = this.context.pageContext.list?.id?.toString();

    if (!listId) {
      throw new Error('Unable to determine list Id.');
    }

    const requestUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/items(${listItemId})`;

    const response = await this.context.spHttpClient.post(requestUrl, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata',
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      },
      body: JSON.stringify({
        [this.context.field.internalName]: value ?? null
      })
    });

    if (!response.ok) {
      throw new Error(strings.UpdateValueError);
    }
  }

  private _ensureAbsoluteUrl(fileRef: string): string {
    if (!fileRef) {
      return '';
    }

    if (/^https?:\/\//i.test(fileRef)) {
      return fileRef;
    }

    const siteUrl = this.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
    const needsLeadingSlash = fileRef.length > 0 && fileRef[0] !== '/';
    return `${siteUrl}${needsLeadingSlash ? '/' : ''}${fileRef}`;
  }

  private _escapeApostrophes(value: string): string {
    return value.replace(/'/g, `''`);
  }
}
