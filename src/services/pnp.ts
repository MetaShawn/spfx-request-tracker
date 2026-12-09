import { spfi, SPFI, SPFx } from '@pnp/sp';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/site-users/web';
import '@pnp/sp/site-groups/web';

let _sp: SPFI | undefined;

export const initSP = (context: WebPartContext): SPFI => {
  _sp = spfi().using(SPFx(context));
  return _sp;
};

export const getSP = (): SPFI => {
  if (!_sp) throw new Error('PnPjs not initialised — call initSP in onInit');
  return _sp;
};