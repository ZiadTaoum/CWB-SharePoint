import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient } from '@microsoft/sp-http';

export interface IDahcLatestSurveysListingProps {
  /** SPFx HTTP client for REST calls */
  spHttpClient: SPHttpClient;

  /** Site/web absolute URL, e.g. https://tenant.sharepoint.com/sites/DubaiHealth/English */
  siteUrl: string;

  /** SharePoint list title (defaults to "Latest Survey") */
  listName?: string;

  /** “View All” URL to open when the button/link is clicked */
  viewAllUrl?: string;

  context: WebPartContext;

  /** Filter by Show field (only show items where Show=true) */
  enableShowFilter?: boolean;

  /** Selected view name to pull items from (optional) */
  selectedView?: string;

}
