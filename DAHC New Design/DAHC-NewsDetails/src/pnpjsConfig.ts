import { SPFI, spfi } from '@pnp/sp';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export function getSPForEnglishSite(context: WebPartContext): SPFI {
  // You may need to adjust the base URL for your English site
  const englishSiteUrl = context.pageContext.site.absoluteUrl.replace(/\/$/, '') + '/English';
  return spfi(englishSiteUrl).using(SPFx(context));
}

function SPFx(context: WebPartContext): import("@pnp/core").TimelinePipe {
    throw new Error('Function not implemented.');
}
