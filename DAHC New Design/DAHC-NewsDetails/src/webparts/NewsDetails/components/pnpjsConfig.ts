import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import { WebPartContext } from '@microsoft/sp-webpart-base';

let _sp: SPFI | undefined;

// Default SPFI instance for the current web
export const getSP = (context?: WebPartContext): SPFI => {
  if (!_sp && context) {
    _sp = spfi().using(SPFx(context));
  }
  return _sp as SPFI;
};

// SPFI instance for the English site using an absolute URL
export const getSPForEnglishSite = (context: WebPartContext): SPFI => {
  const englishSiteUrl = `${window.location.origin}/sites/DubaiHealth/English`;
  return spfi(englishSiteUrl).using(SPFx(context));
};
