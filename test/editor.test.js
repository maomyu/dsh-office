import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdtemp, copyFile, stat, readFile, writeFile, rm, symlink } from 'node:fs/promises'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { Editor } from '../src/editor.js'

async function setup(t, mode='workspace-write') {
 const dir=await mkdtemp(join(tmpdir(),'dsh-office-test-')); t.after(()=>rm(dir,{recursive:true,force:true}))
 const path=join(dir,'成绩.xlsx'); await copyFile(new URL('./fixtures/scores.xlsx',import.meta.url),path)
 const fs={sandboxMode:mode,resolve:async p=>p,stat:async p=>{const s=await stat(p);return {type:s.isFile()?'file':'directory',size:s.size}},processPath:p=>p,readByteRange:async(p)=>readFile(p)}
 const editor=new Editor({fs,policy:{resolve:()=>({mode,workspaceRoot:dir})}})
 return {editor,path,dir}
}
test('manual and agent edits share durable writes, selection, undo and redo',async t=>{
 const {editor,path}=await setup(t); const before=await editor.read(path)
 await editor.select(path,{range:'C3:F4'}); assert.equal((await editor.selection()).selection.range,'C3:F4')
 const manual=await editor.command(path,{edits:[{ref:'D4',value:85}],expectedVersion:before.version}); assert.equal(manual.cells.F4.value,252)
 const agent=await editor.command(path,{edits:[{ref:'C3',value:100}],origin:'agent',expectedVersion:manual.version}); assert.equal(agent.cells.F3.value,271)
 const undo=await editor.command(path,{op:'undo',expectedVersion:agent.version}); assert.equal(undo.cells.F3.value,259); assert.equal(undo.cells.F4.value,252)
 const undo2=await editor.command(path,{op:'undo',expectedVersion:undo.version}); assert.equal(undo2.version,before.version)
 const redo=await editor.command(path,{op:'redo'}); assert.equal(redo.cells.F4.value,252)
 assert.equal((await editor.read(path,{knownVersion:redo.version})).unchanged,true)
})
test('concurrent commands with same version permit exactly one write',async t=>{
 const {editor,path}=await setup(t); const before=await editor.read(path)
 const results=await Promise.allSettled([85,90].map(value=>editor.command(path,{edits:[{ref:'D4',value}],expectedVersion:before.version})))
 assert.equal(results.filter(r=>r.status==='fulfilled').length,1); assert.equal(results.find(r=>r.status==='rejected').reason.code,'stale-version')
})
test('external changes invalidate undo and stale saves cannot overwrite them',async t=>{
 const {editor,path}=await setup(t); const changed=await editor.command(path,{edits:[{ref:'D4',value:85}]}); const external=Buffer.from(await readFile(new URL('./fixtures/scores.xlsx',import.meta.url))); await writeFile(path,external)
 await assert.rejects(()=>editor.command(path,{edits:[{ref:'D4',value:1}],expectedVersion:changed.version}),e=>e.code==='stale-version')
 await assert.rejects(()=>editor.command(path,{op:'undo'}),e=>e.code==='no-history')
 assert.deepEqual(await readFile(path),external)
})
test('read-only and symlink outside workspace cannot write',async t=>{
 const {editor,path}=await setup(t,'read-only'); await editor.read(path); await assert.rejects(()=>editor.command(path,{edits:[{ref:'D4',value:85}]}),e=>e.code==='FS_SANDBOX_DENIED')
 const a=await setup(t); const b=await setup(t); const link=join(a.dir,'outside.xlsx'); await symlink(b.path,link)
 await assert.rejects(()=>a.editor.command(link,{edits:[{ref:'D4',value:85}]}),e=>e.code==='FS_SANDBOX_DENIED')
})
