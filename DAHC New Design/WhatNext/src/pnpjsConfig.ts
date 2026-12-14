import { SPFI, spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/behaviors/spfx";
import { WebPartContext } from "@microsoft/sp-webpart-base";

let _sp: SPFI | null = null;

export const getSP = (context?: WebPartContext, siteUrl?: string): SPFI => {
  if (!_sp && context) {
    _sp = spfi().using(SPFx(context));
  }
  if (siteUrl && context) {
    // create new SPFI instance for a specific site
    return spfi(siteUrl).using(SPFx(context));
  }
  return _sp as SPFI;
};
