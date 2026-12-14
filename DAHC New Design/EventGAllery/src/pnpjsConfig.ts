import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/folders";
import "@pnp/sp/files";
import { WebPartContext } from '@microsoft/sp-webpart-base';

// SPFI instance for the current site
export const getSP = (context: WebPartContext): SPFI => {
  return spfi().using(SPFx(context));
};

// SPFI instance for the English site
export const getSPForEnglishSite = (context: WebPartContext): SPFI => {
  const englishSiteUrl = `${window.location.origin}/sites/DubaiHealth/English`;
  return spfi(englishSiteUrl).using(SPFx(context));
};
