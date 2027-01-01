import { createExternalAccess } from './externalAccess.js';
import { listenExternal } from './externalTransport.js';
export async function startExternalBridge(store, options={}) {
  return listenExternal({...options,access:createExternalAccess({store})});
}
