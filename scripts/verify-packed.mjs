import { mkdtemp, writeFile, readFile, readdir, mkdir, symlink, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { spawnSync } from 'node:child_process'
import { pathToFileURL } from 'node:url'
import { createHash } from 'node:crypto'
import assert from 'node:assert/strict'
const root=resolve('.'), packagePath=join(root,'dsh-office-0.1.1.tgz'), dir=await mkdtemp(join(tmpdir(),'office-final-offline-'))
try {
  await writeFile(join(dir,'package.json'),JSON.stringify({private:true,type:'module'}))
  const install=spawnSync('npm',['install','--offline','--ignore-scripts','--omit=dev','--no-audit','--no-fund','--cache',join(dir,'empty-cache'),packagePath],{cwd:dir,encoding:'utf8',timeout:30000})
  assert.equal(install.status,0,install.stderr)
  const installed=join(dir,'node_modules/dsh-office'), manifest=JSON.parse(await readFile(join(installed,'package.json'),'utf8'))
  assert.equal(manifest.version,'0.1.1');assert.deepEqual(manifest.bundledDependencies,['@xmldom/xmldom'])
  async function sameTree(relative){for(const e of await readdir(join(root,relative),{withFileTypes:true})){const sub=join(relative,e.name);if(e.isDirectory())await sameTree(sub);else assert.deepEqual(await readFile(join(installed,sub)),await readFile(join(root,sub)),sub)}}
  await sameTree('src');await sameTree('dist')
  const {Workbook}=await import(pathToFileURL(join(installed,'src/workbook.js')).href), fixture=await readFile(join(root,'test/fixtures/scores.xlsx'))
  const wb=new Workbook(fixture);wb.apply(undefined,[{ref:'D4',value:85},{ref:'G3',value:'=RANK(F3,$F$3:$F$7)'},{ref:'H3',value:'20%'}]);const saved=wb.toBuffer(), view=new Workbook(saved).read()
  assert.equal(view.cells.F4.value,252);assert.equal(view.cells.G3.value,2);assert.equal(view.cells.H3.value,.2)
  await mkdir(join(root,'verification'),{recursive:true});await writeFile(join(root,'verification/final-roundtrip-0.1.1.xlsx'),saved)
  const peerDir=join(dir,'node_modules/@deepseek-ai');await mkdir(peerDir,{recursive:true})
  for(const peer of ['cordis','dsh-tools','dsh-sandbox'])await symlink(join(root,'.bench/rc3-deps/node_modules/@deepseek-ai',peer),join(peerDir,peer))
  assert.equal(typeof (await import(pathToFileURL(join(installed,'src/host.js')).href)).apply,'function')
  const result={version:manifest.version,sha256:createHash('sha256').update(await readFile(packagePath)).digest('hex'),offlineInstall:true,emptyNpmCache:true,bundled:manifest.bundledDependencies,sourceAndDistExact:true,realRc3HostImport:true,F4:view.cells.F4.value,G3:view.cells.G3.value,H3:view.cells.H3.value}
  await writeFile(join(root,'verification/offline-0.1.1.json'),JSON.stringify(result,null,2)+'\n');console.log(JSON.stringify(result))
} finally {await rm(dir,{recursive:true,force:true})}
