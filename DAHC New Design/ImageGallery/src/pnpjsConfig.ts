import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/folders";
import "@pnp/sp/files";
import { WebPartContext } from '@microsoft/sp-webpart-base';

let _sp: SPFI | null = null;

/**
 * Initialize and return SPFI for the current site.
 * Always pass WebPartContext to ensure _sp is ready.
 */
export const getSP = (context?: WebPartContext): SPFI => {
  if (!_sp && context) {
    _sp = spfi().using(SPFx(context));
  }
  if (!_sp) {
    throw new Error("getSP: not initialized. Pass WebPartContext.");
  }
  return _sp;
};

/**
 * Get SPFI instance for the English site
 */
export const getSPForEnglishSite = (context: WebPartContext): SPFI => {
  const tenantUrl = context.pageContext.site.absoluteUrl; // "https://neweratechnology.sharepoint.com"
  const englishSiteUrl = `${tenantUrl}/English`;
  return spfi(englishSiteUrl).using(SPFx(context));
};