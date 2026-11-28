import test from 'node:test'
import assert from 'node:assert/strict'
import { createOfficeTool } from '../src/host.js'
test('rc.3 defineTool validates nested edit shapes and routes session policy/version',async()=>{
 let seen;const editor={command:async(path,options)=>{seen={path,options};return{version:'next',changes:[{ref:'D4',after:'85'}]}},selection:async()=>({selection:{range:'D4'},version:'old'})}
 const tool=createOfficeTool(editor,()=>true);const signal=new AbortController().signal;const session={id:'test'}
 assert.equal(JSON.parse(await tool.execute({op:'selection'},{signal})).version,'old')
 assert.equal(JSON.parse(await tool.execute({op:'edit',path:'/tmp/a.xlsx',version:'old',edits:[{ref:'D4',value:'85',style:{bold:true}}]},{signal,agent:{session}})).version,'next')
 assert.equal(seen.options.session,session);assert.equal(seen.options.expectedVersion,'old');assert.equal(seen.options.origin,'agent')
 const missing=JSON.parse(await tool.execute({op:'edit',path:'/tmp/a.xlsx',edits:[{ref:'D4',value:'85'}]},{}));assert.equal(missing.code,'version-required')
 await assert.rejects(()=>tool.execute({op:'edit',edits:[{ref:'D4',unexpected:1}]},{}))
 await assert.rejects(()=>tool.execute({},{}))
})
test('agentless callers cannot read active selection or write a workbook',async()=>{
 let touched=false;const tool=createOfficeTool({selection:async()=>{touched=true},command:async()=>{touched=true}})
 assert.equal(JSON.parse(await tool.execute({op:'selection'},{})).code,'OWNER_REQUIRED');assert.equal(JSON.parse(await tool.execute({op:'edit',path:'/tmp/a.xlsx',version:'v',edits:[{ref:'D4',value:'1'}]},{})).code,'OWNER_REQUIRED');assert.equal(touched,false)
})
