import { SPFI, spfi, SPFx } from "@pnp/sp";
import { WebPartContext } from "@microsoft/sp-webpart-base";

let _sp: SPFI;

export const initSP = (context: WebPartContext): void => {
  if (!_sp) {
    _sp = spfi().using(SPFx(context));
  }
};

export const getSP = (): SPFI => {
  if (!_sp) throw new Error("PnP SP is not initialized. Call initSP(context) first.");
  return _sp;
};
