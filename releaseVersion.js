// Package release identity shared by CLI, MCP initialization and authority.
import { readFileSync } from 'node:fs';
export const PRODUCT_VERSION=(()=>{
 const pkg=JSON.parse(readFileSync(new URL('./package.json',import.meta.url),'utf8'));
 if(typeof pkg.version!=='string'||!/^[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9.-]+)?$/.test(pkg.version))throw Error('Missing or invalid connector package version.');
 return pkg.version;
})();
