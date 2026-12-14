// src/webparts/latestSurveys/components/ILatestSurveysProps.ts
import { SPHttpClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ILatestSurveysProps {
  /** SPFx HTTP client for REST calls */
  spHttpClient: SPHttpClient;

  /** Site/web absolute URL, e.g. https://tenant.sharepoint.com/sites/DubaiHealth/English */
  siteUrl: string;

  /** SharePoint list title (defaults to "Latest Survey") */
  listName?: string;

  /** "View All" URL to open when the button/link is clicked */
  viewAllUrl?: string;

    context: WebPartContext;

  /** Filter conditions for surveys (optional) */
  /** Filter by Show field (only show items where Show=true) */
  enableShowFilter?: boolean;

  /** Selected view name to use for fetching items (optional) */
  selectedView?: string;

  /** Custom HTML to display when no items found */
  noItemsHtml?: string;

  /** Number of items to display */
  numberOfItems?: number;

}
