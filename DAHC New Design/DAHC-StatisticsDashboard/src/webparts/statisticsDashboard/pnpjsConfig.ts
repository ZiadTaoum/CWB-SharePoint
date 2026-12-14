import { WebPartContext } from "@microsoft/sp-webpart-base";
import { spfi, SPFI, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";

let _sp: SPFI | null = null;

export const getSP = (context?: WebPartContext, siteRoot?: string): SPFI => {
  if (context) {
    const baseUrl = siteRoot 
      ? `${window.location.protocol}//${window.location.host}${siteRoot}`
      : context.pageContext.web.absoluteUrl;

    _sp = spfi(baseUrl).using(SPFx(context));
  }
  return _sp!;
};
