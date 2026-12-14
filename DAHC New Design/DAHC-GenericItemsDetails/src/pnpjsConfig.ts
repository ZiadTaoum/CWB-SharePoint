// src/pnpjsConfig.ts
import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";
import { WebPartContext } from "@microsoft/sp-webpart-base";

/**
 * Returns SPFI instance for the given context and optional site root path.
 * If siteRoot is provided, it gets appended to the current site URL.
 * This approach is truly dynamic and works with any domain.
 */
export const getSP = (context: WebPartContext, siteRoot?: string): SPFI => {
  const url = siteRoot && siteRoot.trim() !== "" ? context.pageContext.site.absoluteUrl + siteRoot : context.pageContext.site.absoluteUrl;
  return spfi(url).using(SPFx(context));
};

// Keep the old function for backward compatibility, but make it use the new getSP
export function getSPForEnglishSite(context: any, englishSegment = "English", webUrlOverride?: string): SPFI {
  if (webUrlOverride) return spfi(webUrlOverride).using(SPFx(context));
  
  // Use the new getSP function with the englishSegment as siteRoot
  const siteRoot = englishSegment && englishSegment.trim() !== "" ? `/${englishSegment}` : "";
  return getSP(context, siteRoot);
}
