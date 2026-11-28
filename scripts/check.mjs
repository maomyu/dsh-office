import { readFile, readdir } from 'node:fs/promises'
import { spawnSync } from 'node:child_process'
import { join } from 'node:path'
async function check(dir){for(const e of await readdir(dir,{withFileTypes:true})){const p=join(dir,e.name);if(e.isDirectory())await check(p);else if(p.endsWith('.js')||p.endsWith('.mjs')){const r=spawnSync(process.execPath,['--check',p],{encoding:'utf8'});if(r.status)throw new Error(r.stderr)}}}
await check('src');await check('scripts');await check('dist');const dist=await readFile('dist/client.js','utf8');if(!dist.includes('__ModuleLoader__'))throw new Error('Missing client loader');console.log('Source syntax and client bundle OK')
