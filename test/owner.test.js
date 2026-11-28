import test from'node:test'
import assert from'node:assert/strict'
import{ownerGate}from'../src/owner.js'
test('owner scope persists through steps but non-owner steering narrows the whole turn',async()=>{
 let hook;const gate=ownerGate({on:(_name,fn)=>{hook=fn}}),agent={ctx:{}},turn={};assert.equal(gate({agent}),false)
 await hook({agent,turn},async()=>({kind:'enter',messages:[{source:{kind:'user'}}]}));assert.equal(gate({agent}),true)
 await hook({agent,turn},async()=>({kind:'enter',messages:[]}));assert.equal(gate({agent}),true)
 await hook({agent,turn},async()=>({kind:'enter',messages:[{source:{kind:'user',principal:{kind:'contact'}}}]}));assert.equal(gate({agent}),false)
 await hook({agent,turn:{}},async()=>({kind:'enter',messages:[{source:{kind:'retry'}}]}));assert.equal(gate({agent}),true)
 agent.ctx.invocation={peer:{principal:{kind:'contact'}}};assert.equal(gate({agent}),false);assert.equal(gate({}),false)
})
