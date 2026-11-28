import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile, mkdtemp, rm, writeFile, stat, chmod, readdir } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { spawnSync } from 'node:child_process'
import { Workbook, versionOf } from '../src/workbook.js'
import { safeReadZip, writeZip } from '../src/archive.js'
import { parseXml, preflightXml, child, make, putText } from '../src/xml.js'
import { parseFormula, evaluateFormula, CalculationLimit } from '../src/formulas.js'
import { Editor } from '../src/editor.js'
import { RecoveryStore } from '../src/recovery.js'

const fixture = await readFile(new URL('./fixtures/scores.xlsx', import.meta.url))
const source = new URL('../src/workbook.js', import.meta.url).href
function formulaFixture(formulas) {
  const wb = new Workbook(fixture), sheet = wb.sheet()
  for (const [ref, formula, cache] of formulas) {
    const el = wb.ensureCell(sheet, ref); wb.setPayload(el, '=' + formula)
    wb.payload(el, putText(make(el.ownerDocument, 'v'), cache))
  }
  wb.dirty.add(sheet.part); return wb.toBuffer()
}
async function temp(t) { const dir = await mkdtemp(join(tmpdir(), 'office-review-')); t.after(() => rm(dir, { recursive:true, force:true })); return dir }
async function setup(t) {
  const dir = await temp(t), path = join(dir, 'test.xlsx'), historyDir = join(dir, 'history'); await writeFile(path, fixture)
  const fs = { resolve:async p=>p, stat:async p=>{const s=await stat(p);return { type:'file', size:s.size }}, processPath:p=>p, readByteRange:async p=>readFile(p) }
  const create = () => new Editor({ fs, historyDir, policy:{ resolve:()=>({mode:'workspace-write',workspaceRoot:dir}) } })
  return { dir,path,historyDir,fs,create,editor:create() }
}

test('unsupported existing Excel grammar preserves caches and dependent caches on unrelated save', () => {
  const formulas = [
    ['H3','VLOOKUP(A1,成绩!A:B,2,0)',11], ['H4','SUMIF(A:A,">0",A:A)',22],
    ['H5',"'[1]Sheet1'!A1*2",33], ['H6','SUM(A1:INDEX(A:A,3))',44],
    ['H7','SUM(1:3)',55], ['H8','SUM(成绩:说明!A1)',66], ['H9','[1]Sheet1!A1',77], ['I3','H3+1',12], ['I4','IFERROR(H5,0)',34],
  ]
  const wb = new Workbook(formulaFixture(formulas)); wb.apply(undefined,[{ref:'Z9',value:7}])
  const saved = new Workbook(wb.toBuffer()), view = saved.read()
  for (const [ref,formula,cache] of formulas) {
    assert.equal(view.cells[ref].value,cache,ref); assert.equal(view.cells[ref].issue.unsupported,true,ref)
    const el = saved.sheet().cells.get(ref)
    assert.equal(child(el,'f').textContent,formula); assert.equal(child(el,'v').textContent,String(cache)); assert.notEqual(el.getAttribute('t'),'e')
  }
})
test('new formula input rejects malformed grammar and canonicalizes separators outside literals', () => {
  for (const input of ['=1 2','=SUM(1 2)','=SUM(', '=1+']) assert.throws(()=>new Workbook(fixture).apply(undefined,[{ref:'H3',value:input}]),e=>e.code==='bad-formula')
  const wb = new Workbook(fixture); wb.apply(undefined,[{ref:'H3',value:'=IF(C3>0;"a;b";"x")'}])
  const again = new Workbook(wb.toBuffer()); assert.equal(again.read().cells.H3.formula,'IF(C3>0,"a;b","x")'); assert.equal(again.read().cells.H3.value,'a;b')
})
test('range budget reserves all cell work before allocation or dependency resolution', () => {
  let steps=0, lookups=0
  assert.throws(()=>evaluateFormula(parseFormula('SUM(B1:CW1000)'),{tick:cost=>{steps+=cost;if(steps>1000)throw new CalculationLimit()},cell:()=>{lookups++;return 1}}),e=>e.limit)
  assert.equal(lookups,0); assert.ok(steps>=100000)
  assert.throws(()=>evaluateFormula(parseFormula('CONCAT(A1:A100)'),{cell:()=> 'a'.repeat(32767)}),e=>e.code==='#VALUE!')
})
test('small workbook with many large repeated ranges stops within isolated resource limits', async t => {
  const dir=await temp(t), path=join(dir,'ranges.xlsx')
  const bytes=formulaFixture(Array.from({length:3000},(_,i)=>['A'+(i+20),'SUM(B1:CW1000)+'+i,123])); await writeFile(path,bytes)
  const script=`import {readFileSync} from 'node:fs'; import {Workbook} from ${JSON.stringify(source)}; const w=new Workbook(readFileSync(process.argv[1])); w.read(); w.apply(undefined,[{ref:'Z9',value:1}]); console.log(w.steps);`
  const run=spawnSync(process.execPath,['--max-old-space-size=192','--input-type=module','-e',script,path],{timeout:5000,encoding:'utf8',maxBuffer:4096})
  assert.equal(run.error,undefined); assert.equal(run.status,0,run.stderr); assert.ok(Number(run.stdout.trim())<1100000)
})
test('ZIP uses only the strict EOCD and rejects aliases, directory mismatch, and false size claims', () => {
  const original=writeZip([{name:'a',data:Buffer.from('hello')}]), comment=Buffer.alloc(22); comment.writeUInt32LE(0x06054b50)
  const shadow=Buffer.concat([original,comment]); shadow.writeUInt16LE(comment.length,original.length-2)
  assert.throws(()=>safeReadZip(shadow)) // An ambiguous, apparently terminal shadow must fail closed.
  shadow.writeUInt16LE(1,shadow.length-2)
  assert.equal(safeReadZip(shadow).length,1) // A nonterminal signature in a comment is not a directory.
  const pair=writeZip([{name:'a',data:Buffer.from('x')},{name:'b',data:Buffer.from('y')}]), sig=Buffer.from([0x50,0x4b,0x01,0x02]), first=pair.indexOf(sig), second=pair.indexOf(sig,first+4)
  pair.writeUInt32LE(pair.readUInt32LE(first+42),second+42); assert.throws(()=>safeReadZip(pair),/不一致|重复|重叠/u)
  const mismatch=Buffer.from(original); mismatch.writeUInt16LE(2,mismatch.length-14); assert.throws(()=>safeReadZip(mismatch))
  const declared=Buffer.from(original), central=declared.indexOf(sig); declared.writeUInt32LE(1,22); declared.writeUInt32LE(1,central+24); assert.throws(()=>safeReadZip(declared),/超过|大小/u)
})
test('XML limits apply before DOM and correctly skip quoted attributes, comments and CDATA', async t => {
  assert.doesNotThrow(()=>parseXml('<r a="x > y"><!-- <c/> --><![CDATA[<c/>]]><c/></r>'))
  assert.throws(()=>preflightXml('<r>'+'<c/>'.repeat(200001)+'</r>'),/20 万/u)
  assert.throws(()=>parseXml('<r>'.repeat(65)+'</r>'.repeat(65)),/64 层/u)
  assert.throws(()=>parseXml('<r '+Array.from({length:129},(_,i)=>`a${i}="x"`).join(' ')+'/>'),/属性过多/u)
  assert.throws(()=>parseXml('<!DOCTYPE r [<!ENTITY x "hi">]><r>&x;</r>'),/DTD/u)
  const dir=await temp(t), path=join(dir,'empty-cells.xlsx'), wb=new Workbook(fixture), part=wb.sheet().part
  const members=wb.members.map(m=>({name:m.name,data:m.name===part?Buffer.from('<worksheet><sheetData><row>'+'<c/>'.repeat(200001)+'</row></sheetData></worksheet>'):m.data})); await writeFile(path,writeZip(members))
  const script=`import {readFileSync} from 'node:fs'; import {Workbook} from ${JSON.stringify(source)}; try{new Workbook(readFileSync(process.argv[1]));process.exit(2)}catch(e){if(!e.message.includes('20 万'))throw e;console.log('preflight rejected')}`
  const run=spawnSync(process.execPath,['--max-old-space-size=96','--input-type=module','-e',script,path],{timeout:3000,encoding:'utf8',maxBuffer:4096})
  assert.equal(run.error,undefined); assert.equal(run.status,0,run.stderr); assert.match(run.stdout,/preflight rejected/u)
})
test('restart recovers one version-matched undo/redo step and refuses unrelated external content', async t => {
  const {editor,create,path,historyDir}=await setup(t), baseline=await readFile(path)
  const edited=await editor.command(path,{edits:[{ref:'D4',value:85}]}); const restarted=create()
  assert.equal((await restarted.read(path)).canUndo,true)
  const undone=await restarted.command(path,{op:'undo',expectedVersion:edited.version}); assert.deepEqual(await readFile(path),baseline)
  const again=create(); assert.equal((await again.read(path)).canRedo,true); await again.command(path,{op:'redo',expectedVersion:undone.version}); assert.equal((await again.read(path)).cells.D4.value,85)
  const external=new Workbook(baseline);external.apply(undefined,[{ref:'D4',value:91}]);await writeFile(path,external.toBuffer())
  await assert.rejects(()=>create().command(path,{op:'undo'}),e=>e.code==='no-history'); assert.equal(new Workbook(await readFile(path)).read().cells.D4.value,91)
  for(const name of await readdir(historyDir)) assert.equal((await stat(join(historyDir,name))).mode&0o777,0o600)
})
test('slow read and edit share a queue so old data cannot invalidate new undo', async t => {
  const {editor,path,fs}=await setup(t);let release,started;const ready=new Promise(r=>started=r),paused=new Promise(r=>release=r),normal=fs.readByteRange;let once=true
  fs.readByteRange=async p=>{const bytes=await normal(p);if(once){once=false;started();await paused}return bytes}
  const read=editor.read(path);await ready;let finished=false;const edit=editor.command(path,{edits:[{ref:'D4',value:85}]}).then(v=>{finished=true;return v})
  await new Promise(r=>setTimeout(r,10));assert.equal(finished,false);release();await read;await edit;assert.equal((await editor.read(path)).canUndo,true)
})
test('failed backup or atomic replace preserves source and saving preserves permission bits', async t => {
  const {editor,path,historyDir}=await setup(t);await chmod(path,0o666)
  const edited=await editor.command(path,{edits:[{ref:'D4',value:85}]});assert.equal((await stat(path)).mode&0o777,0o666)
  editor.replace=async()=>{throw Object.assign(new Error('simulated write failure'),{code:'EIO'})};const prior=await readFile(path)
  await assert.rejects(()=>editor.command(path,{edits:[{ref:'D4',value:99}],expectedVersion:edited.version}));assert.deepEqual(await readFile(path),prior)
  const fs=editor.fs,blocked=join(historyDir,'not-a-directory');await writeFile(blocked,'x');const bad=new Editor({fs,historyDir:blocked})
  await assert.rejects(()=>bad.command(path,{edits:[{ref:'D4',value:1}]}));assert.deepEqual(await readFile(path),prior)
})
test('damaged recovery bytes cannot be used for undo and failed writes do not install a pending undo', async t => {
  const {editor,create,path,historyDir}=await setup(t)
  const saved=await editor.command(path,{edits:[{ref:'D4',value:85}]}), after=await readFile(path)
  for (const name of await readdir(historyDir)) { const file=join(historyDir,name), data=await readFile(file), metaLength=data.readUInt32LE(8); data[12+metaLength+10]^=1; await writeFile(file,data) }
  assert.equal((await create().read(path)).canUndo,false)
  editor.replace=async()=>{throw new Error('failed replacement')}
  await assert.rejects(()=>editor.command(path,{edits:[{ref:'D4',value:99}],expectedVersion:saved.version}))
  assert.equal((await create().read(path)).canUndo,false);assert.deepEqual(await readFile(path),after)
})
test('recovery keeps previous records until the new workbook commit succeeds', async t => {
  const dir=await temp(t), store=new RecoveryStore(dir,{maxBytes:100}), path=join(dir,'a.xlsx')
  const first={before:Buffer.from('before'),after:Buffer.from('after'),sheet:'A'}
  const saved=await store.save(path,first,'undo',versionOf(first.after));await store.finish(saved)
  const pending=await store.save(path,{...first,after:Buffer.from('next')},'undo',versionOf(Buffer.from('next')))
  assert.equal((await readdir(dir)).length,2)
  assert.equal((await store.load(path,versionOf(first.after))).undo.length,1)
  await store.finish(pending);assert.equal((await readdir(dir)).length,1)
})
test('optional row and cell addresses are inferred without losing payloads on save', () => {
  const wb=new Workbook(fixture), part=wb.sheet().part
  const bytes=writeZip(wb.members.map(m=>({name:m.name,data:m.name===part?Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c><v>2</v></c><c><v>3</v></c></row></sheetData></worksheet>'):m.data})))
  const inferred=new Workbook(bytes);assert.equal(inferred.read().cells.B1.value,3);inferred.apply(undefined,[{ref:'C1',value:'=A1+B1'}]);assert.equal(new Workbook(inferred.toBuffer()).read().cells.C1.value,5)
})
test('unambiguous percent, grouped numbers and ISO dates are numeric; text escapes remain exact', () => {
  const wb=new Workbook(fixture);wb.apply(undefined,[{ref:'H3',value:'20%'},{ref:'H4',value:'1,234.50'},{ref:'H5',value:'2026-11-15'},{ref:'H6',value:"'20%"},{ref:'H7',value:'00123'},{ref:'H8',value:'2026-02-30'},{ref:'I3',value:'=H3*100'},{ref:'I5',value:'=H5+1'}]);const view=new Workbook(wb.toBuffer()).read()
  assert.equal(view.cells.H3.value,.2);assert.equal(view.cells.H3.display,'20%');assert.equal(view.cells.H4.value,1234.5);assert.equal(view.cells.H5.display,'2026-11-15');assert.equal(view.cells.I3.value,20);assert.equal(view.cells.I5.value,view.cells.H5.value+1);assert.equal(view.cells.H6.value,'20%');assert.equal(view.cells.H7.value,'00123');assert.equal(view.cells.H8.value,'2026-02-30')
})
