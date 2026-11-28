/**
 * rc.3 records principal only for non-owner Remote callers. In-process
 * producers also omit it; this is provenance checking, not a sandbox against
 * installed plugins. ds-bot preserves its known IM origin in source.rpcId.
 */
const remoteInput = source => typeof source?.rpcId === 'string' && source.rpcId.startsWith('im:')
const delegated = agent => agent?.session?.header?.origin === 'subagent'
// rc.3 and DS Bot share the source kind, but only the native service emits
// ask_user_question. DS Bot's web/paired-IM cards emit ask_user with no origin.
// Validate the producer's complete envelope; answer strings cannot change it.
// This remains a contract among trusted in-process plugins, not isolation.
const nativeQuestionReply = message => {
  const source = message?.source
  if (source?.kind !== 'user-question-reply' || source.outcome !== 'answered'
    || typeof source.callId !== 'string' || source.callId.length === 0
    || message.content?.length !== 1 || message.content[0]?.type !== 'text') return false
  try {
    const reply = JSON.parse(message.content[0].text)
    return reply?.kind === 'answer_to_pending_question' && reply.tool === 'ask_user_question'
      && reply.callId === source.callId && Array.isArray(reply.questions) && Array.isArray(reply.answers)
  } catch { return false }
}

export class OwnerTurns {
  constructor() { this.turns = new WeakMap() }

  begin(agent, turn) {
    if (!agent || (typeof agent !== 'object' && typeof agent !== 'function')) return null
    const previous = this.turns.get(agent)
    if (previous?.turn === turn) return previous
    const state = {
      turn,
      owner: false,
      denied: false,
      // A timed question's late reply can start a new turn in rc.3. Only a
      // previously owner-authorized agent may continue; restart/unknown fails closed.
      continuationOwner: Boolean(previous?.owner && !previous.denied),
    }
    this.turns.set(agent, state)
    return state
  }

  note(agent, turn, messages) {
    const state = this.begin(agent, turn)
    if (!state) return
    if (delegated(agent)) state.denied = true
    for (const message of messages ?? []) {
      const source = message?.source
      if (remoteInput(source) || (source?.principal && source.principal.kind !== 'owner')) {
        state.denied = true
        continue
      }
      if (source?.kind === 'user-question-reply') {
        // Ambiguous Bot/unknown replies revoke even an already-authorized turn.
        // The owner can continue by sending a fresh message in the application.
        if (!nativeQuestionReply(message)) state.denied = true
        else if (state.continuationOwner) state.owner = true
      } else if (['user', 'retry'].includes(source?.kind)) state.owner = true
      // schedule, goal, webhook, bot and other sources never grant owner access.
    }
  }

  allows(agent) {
    const state = agent && this.turns.get(agent)
    const principal = agent?.ctx?.invocation?.peer?.principal
    return Boolean(state?.owner && !state.denied && !delegated(agent)
      && (!principal || principal.kind === 'owner'))
  }
}

export function ownerGate(ctx) {
  const owners = new OwnerTurns()
  if (typeof ctx?.on !== 'function') return () => false
  ctx.on('agent/pre-step', async ({ agent, turn }, next) => {
    // Rejected/non-enter steps in a new turn must also revoke old authority.
    owners.begin(agent, turn)
    const result = await next()
    if (result.kind === 'enter') owners.note(agent, turn, result.messages)
    return result
  })
  return exec => owners.allows(exec?.agent)
}
