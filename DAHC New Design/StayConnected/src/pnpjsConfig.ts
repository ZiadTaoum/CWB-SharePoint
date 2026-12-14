import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";

export const getSP = (context: any, siteUrl?: string): SPFI => {
  if (siteUrl) {
    // Create new SP instance for the specific site
    return spfi(siteUrl).using(SPFx(context));
  } else {
    // Default to current site context
    return spfi().using(SPFx(context));
  }
};
