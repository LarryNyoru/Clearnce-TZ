import { WebPartContext } from '@microsoft/sp-webpart-base';

import { spfi, SPFI, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/profiles';
import '@pnp/sp/site-users';
import '@pnp/sp/files';
import '@pnp/sp/folders';

// Single instance of SPFI
let _sp: SPFI | undefined = undefined;

/**
 * Initialize the PnPjs SPFI instance with the WebPart context
 * This should be called once when the WebPart loads
 */
export const initializeSP = (context: WebPartContext): SPFI => {
  if (!_sp) {
    _sp = spfi().using(SPFx(context));
  }
  return _sp;
};

/**
 * Get the initialized SPFI instance
 * Throws an error if SP has not been initialized
 */
export const getSP = (): SPFI => {
  if (!_sp) {
    throw new Error('PnPjs SP has not been initialized. Call initializeSP first.');
  }
  return _sp;
};

/**
 * Reset the SP instance (useful for testing or re-initialization)
 */
export const resetSP = (): void => {
  _sp = undefined;
};
