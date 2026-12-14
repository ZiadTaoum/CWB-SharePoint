import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";
import { WebPartContext } from "@microsoft/sp-webpart-base";

/**
 * Returns SPFI instance for the given context and optional site URL.
 */
export const getSP = (context: WebPartContext, siteUrl?: string): SPFI => {
  const url = siteUrl && siteUrl.trim() !== "" ? context.pageContext.site.absoluteUrl + siteUrl : context.pageContext.site.absoluteUrl;
  return spfi(url).using(SPFx(context));
};

