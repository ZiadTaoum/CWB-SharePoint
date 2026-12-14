import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";
import { WebPartContext } from "@microsoft/sp-webpart-base";

/**
 * Returns SPFI instance for the given context and optional site URL.
 * Default siteUrl is 'https://neweratechnology.sharepoint.com/sites/DubaiHealth/English/' if not provided.
 */
export const getSP = (context: WebPartContext, siteUrl?: string): SPFI => {
  const trimmedSiteUrl = (siteUrl || '').trim();
  const pageContext = context.pageContext as unknown as {
    site?: { absoluteUrl?: string };
    web?: { absoluteUrl?: string };
  };
  const baseUrl =
    pageContext?.site?.absoluteUrl ||
    pageContext?.web?.absoluteUrl ||
    window.location.origin;
  const url = /^https?:\/\//i.test(trimmedSiteUrl)
    ? trimmedSiteUrl
    : trimmedSiteUrl !== ''
      ? baseUrl + trimmedSiteUrl
      : baseUrl;
  return spfi(url).using(SPFx(context));
};
