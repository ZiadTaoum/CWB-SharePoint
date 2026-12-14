import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
// import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { SPHttpClient } from '@microsoft/sp-http';

import MakeADifference from './components/MakeADifference';
import { IMakeADifferenceProps } from './components/IMakeADifferenceProps';

export interface IMakeADifferenceWebPartProps { }

/** Shape returned after normalizing Site Settings values */
interface IDonationSettings {
  DonateURL?: string;
  DonateButtonText?: string;
  DonateArabicButtonText?: string;
}

interface ISiteSettingItem {
  Key?: string;
  Value?: string;
}

export default class MakeADifferenceWebPart extends BaseClientSideWebPart<IMakeADifferenceWebPartProps> {
  // private _isDarkTheme: boolean = false;

  public render(): void {

    ReactDom.render(
      React.createElement('div', null, 'Loading donation settings...'),
      this.domElement
    );

    // 2) Fetch settings then render the component
    this._loadDonationSettings()
      .then((settings: IDonationSettings | null) => {
        const element: React.ReactElement<IMakeADifferenceProps> = React.createElement(
          MakeADifference,
          {
            donationUrl: settings?.DonateURL,
            buttonLabelEn: settings?.DonateButtonText,
            buttonLabelAr: settings?.DonateArabicButtonText
          }
        );
        ReactDom.render(element, this.domElement);
      })
      .catch((_err) => {
        // Fallback render with defaults if something failed
        const element: React.ReactElement<IMakeADifferenceProps> = React.createElement(
          MakeADifference,
          {
            donationUrl: undefined,
            buttonLabelEn: undefined,
            buttonLabelAr: undefined
          }
        );
        ReactDom.render(element, this.domElement);
      });
  }

  private async _loadDonationSettings(): Promise<IDonationSettings | null> {
    try {
      const tenantUrl = this.context.pageContext.site.absoluteUrl.replace(/\/$/, '');
      const englishSiteUrl = `${tenantUrl}/English`;

      // Fetch all items from Site Settings list (more reliable than OData OR filter)
      const apiUrl = `${englishSiteUrl}/_api/web/lists/getbytitle('Site Settings')/items?$select=Key,Value`;

      const res = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);
      if (!res.ok) {
        console.warn('MakeADifference: Failed to read Site Settings list', res.status, res.statusText);
        return {
          DonateURL: 'https://aljalilafoundation.ae/en/',
          DonateButtonText: 'Donate',
          DonateArabicButtonText: 'تبرع'
        };
      }

      const data = await res.json();
      const items: ISiteSettingItem[] = Array.isArray(data?.value) ? data.value : [];

      // Debug: Log all fetched items
      console.log('MakeADifference: Fetched items from Site Settings:', items.map(item => ({ Key: item.Key, Value: item.Value })));

      // Extract values for each key (case-insensitive matching as fallback)
      const donateURLItem = items.find(entry => entry.Key?.trim() === 'DonateURL') 
        || items.find(entry => entry.Key?.trim()?.toLowerCase() === 'donateurl');
      const donateButtonTextItem = items.find(entry => entry.Key?.trim() === 'DonateButtonText')
        || items.find(entry => entry.Key?.trim()?.toLowerCase() === 'donatebuttontext');
      const donateArabicButtonTextItem = items.find(entry => entry.Key?.trim() === 'DonateArabicButtonText')
        || items.find(entry => entry.Key?.trim()?.toLowerCase() === 'donatearabicbuttontext');

      // Debug: Log what we found
      console.log('MakeADifference: Found items:', {
        DonateURL: donateURLItem ? { Key: donateURLItem.Key, Value: donateURLItem.Value } : 'NOT FOUND',
        DonateButtonText: donateButtonTextItem ? { Key: donateButtonTextItem.Key, Value: donateButtonTextItem.Value } : 'NOT FOUND',
        DonateArabicButtonText: donateArabicButtonTextItem ? { Key: donateArabicButtonTextItem.Key, Value: donateArabicButtonTextItem.Value } : 'NOT FOUND'
      });

      const result = {
        DonateURL: donateURLItem?.Value?.trim() || 'https://aljalilafoundation.ae/en/',
        DonateButtonText: donateButtonTextItem?.Value?.trim() || 'Donate',
        DonateArabicButtonText: donateArabicButtonTextItem?.Value?.trim() || 'تبرع'
      };

      console.log('MakeADifference: Resolved settings:', result);
      return result;
    } catch (error) {
      console.error('MakeADifference: Error loading Site Settings entries', error);
      return {
        DonateURL: 'https://aljalilafoundation.ae/en/',
        DonateButtonText: 'Donate',
        DonateArabicButtonText: 'تبرع'
      };
    }
  }

  // protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
  //   if (!currentTheme) return;
  //   this._isDarkTheme = !!currentTheme.isInverted;
  // }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
