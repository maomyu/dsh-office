import test from 'node:test'
import assert from 'node:assert/strict'
import { OwnerTurns, ownerGate } from '../src/owner.js'

// Source shapes verified against the installed DSH 0.2.2-rc.3 app.asar:
// session-controller/src/index.ts:483-491, typert-protocol/src/principal.ts:7-16,
// user-questions/src/index.ts:191-206; ds-bot im/index.js:373 -> channel.js:733.
const owner = { kind: 'user', rpcId: 'browser-request-1' }
const retry = { kind: 'retry', rpcId: 'browser-request-2' }
const im = { kind: 'user', rpcId: 'im:feishu:paired-sender-request' }
const reply = { kind: 'user-question-reply', callId: 'question-call-1', outcome: 'answered' }
const replyContent = (source, tool = 'ask_user_question') => [{ type: 'text', text: JSON.stringify({
  kind: 'answer_to_pending_question', tool, callId: source.callId, questions: [{ id: 'q' }], answers: [{ id: 'q', selected: ['ok'] }],
}) }]
const messages = (...sources) => sources.map(source => ({ source,
  ...(source.kind === 'user-question-reply' ? { content: replyContent(source) } : {}),
}))
const agent = () => ({ ctx: {}, session: { header: { origin: 'user' } } })

test('rc.3 owner user/retry sources work without a persisted principal', () => {
  const turns = new OwnerTurns(), a = agent()
  assert.equal(turns.allows(a), false)
  turns.note(a, 1, messages(owner)); assert.equal(turns.allows(a), true)
  turns.note(a, 1, []); assert.equal(turns.allows(a), true)
  turns.note(a, 2, messages(retry)); assert.equal(turns.allows(a), true)
})

test('paired IM injection cannot gain owner access despite omitted principal', () => {
  for (const sources of [[im], [owner, im], [im, owner], [{ ...im, principal: { kind: 'owner' } }]]) {
    const turns = new OwnerTurns(), a = agent()
    turns.note(a, 1, messages(...sources)); assert.equal(turns.allows(a), false)
    turns.note(a, 1, messages(retry)); assert.equal(turns.allows(a), false)
    turns.note(a, 2, messages(owner)); assert.equal(turns.allows(a), true)
  }
})

test('contact steering narrows the entire turn, regardless of message order', () => {
  for (const sources of [[owner, { ...owner, principal: { kind: 'contact' } }], [{ ...owner, principal: { kind: 'contact' } }, owner]]) {
    const turns = new OwnerTurns(), a = agent()
    turns.note(a, 1, messages(...sources)); assert.equal(turns.allows(a), false)
    turns.note(a, 1, messages({ ...owner, principal: { kind: 'owner' } })); assert.equal(turns.allows(a), false)
  }
})

test('late question reply continues only a previously trusted owner turn', () => {
  const turns = new OwnerTurns(), a = agent()
  turns.note(a, 1, messages(owner)); turns.note(a, 2, messages(reply))
  assert.equal(turns.allows(a), true)
  turns.note(a, 2, []); assert.equal(turns.allows(a), true)
  for (const first of [im, { ...owner, principal: { kind: 'contact' } }, { kind: 'schedule' }]) {
    const t = new OwnerTurns(), b = agent()
    t.note(b, 1, messages(first)); t.note(b, 2, messages(reply)); assert.equal(t.allows(b), false)
  }
  const fresh = new OwnerTurns(); fresh.note(a, 3, messages(reply)); assert.equal(fresh.allows(a), false)
})

test('question continuation does not override IM or contact evidence', () => {
  for (const contaminated of [im, { ...reply, principal: { kind: 'contact' } }]) {
    const turns = new OwnerTurns(), a = agent()
    turns.note(a, 1, messages(owner)); turns.note(a, 2, messages(reply, contaminated))
    assert.equal(turns.allows(a), false)
    turns.note(a, 3, messages(reply)); assert.equal(turns.allows(a), false)
  }
})

test('unknown kinds and incomplete question replies never inherit a previous owner turn', () => {
  for (const source of [{ kind: 'schedule' }, { kind: 'goal' }, { kind: 'webhook' }, { kind: 'bot' }, { kind: 'skill-invocation' }, { kind: 'user-question-reply' }, { ...reply, outcome: 'cancelled' }]) {
    const turns = new OwnerTurns(), a = agent()
    turns.note(a, 1, messages(owner)); turns.note(a, 2, messages(source)); assert.equal(turns.allows(a), false)
  }
})

test('delegated agents and explicit non-owner invocations cannot use owner tools', () => {
  const turns = new OwnerTurns(), a = agent()
  a.session.header.origin = 'subagent'; turns.note(a, 1, messages(owner)); assert.equal(turns.allows(a), false)
  const b = agent(); turns.note(b, 1, messages(owner))
  b.ctx.invocation = { peer: { principal: { kind: 'contact' } } }; assert.equal(turns.allows(b), false)
  assert.equal(turns.allows(undefined), false)
})

test('pre-step adapter revokes permission before rejected turns and accepts trusted replies', async () => {
  let hook
  const gate = ownerGate({ on: (name, callback) => { assert.equal(name, 'agent/pre-step'); hook = callback } }), a = agent()
  const enter = (turn, sources, kind = 'enter') => hook({ agent: a, turn }, async () => ({ kind, messages: messages(...sources) }))
  await enter(1, [owner]); assert.equal(gate({ agent: a }), true)
  await enter(2, [reply]); assert.equal(gate({ agent: a }), true)
  await enter(3, [], 'reject'); assert.equal(gate({ agent: a }), false)
  await enter(4, [reply]); assert.equal(gate({ agent: a }), false)
  await enter(5, [owner]); await enter(5, [im]); assert.equal(gate({ agent: a }), false)
  assert.equal(gate({}), false); assert.equal(ownerGate({})({ agent: a }), false)
})


test('DS Bot web and paired IM card replies cannot inherit or retain owner authority', () => {
  // Actual DS Bot parts.js:56-75/channel.js:743-761: same source as the native
  // service, but tool=ask_user, including when an IM sender answers an owner card.
  for (const nextTurn of [false, true]) {
    const turns = new OwnerTurns(), a = agent()
    turns.note(a, 1, messages(owner)); assert.equal(turns.allows(a), true)
    turns.note(a, nextTurn ? 2 : 1, [{ source: reply, content: replyContent(reply, 'ask_user') }])
    assert.equal(turns.allows(a), false)
    turns.note(a, nextTurn ? 2 : 1, messages(reply)); assert.equal(turns.allows(a), false)
    turns.note(a, 3, messages(owner)); assert.equal(turns.allows(a), true)
  }
})

test('missing, malformed and mismatched question envelopes fail closed', () => {
  for (const content of [undefined, [], [{ type: 'text', text: '{' }], replyContent({ ...reply, callId: 'different-call' }),
    [{ type: 'text', text: JSON.stringify({ kind: 'answer_to_pending_question', tool: 'ask_user_question', callId: reply.callId }) }],
    [...replyContent(reply), { type: 'text', text: 'extra' }]]) {
    const turns = new OwnerTurns(), a = agent()
    turns.note(a, 1, messages(owner)); turns.note(a, 2, [{ source: reply, content }])
    assert.equal(turns.allows(a), false)
  }
})
