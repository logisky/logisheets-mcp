/**
 * The follow log's format, and how a follower replays it.
 *
 * Follow mode broadcasts what the agent did to the workbook, one completed
 * tool call at a time, so LogiSheets desktop can apply the same edits and
 * show them as history (see follow.ts for the writing side). This file is the
 * contract between the two ends: the record shapes, the replay of one step,
 * and the check both ends compute to prove they still hold the same workbook.
 *
 * It must stay free of Node imports. The desktop follower is a browser page;
 * it replays with exactly these functions over its own engine client, so a
 * replay rule written twice cannot drift.
 */

/** Bumped when a record shape changes in a way an older follower misreads. */
export const FOLLOW_PROTOCOL = 1

/**
 * The slice of the engine client replay needs. Structural on purpose: the
 * Node runtime's client and the browser worker's both satisfy it.
 */
export interface FollowClient {
    handleTransaction(params: {transaction: FollowTransaction}): Promise<unknown>
    undo(): Promise<unknown>
    redo(): Promise<unknown>
    getHistory(): Promise<unknown>
    getHistoryChanges(params: {from: number; to: number}): Promise<unknown>
}

/**
 * A transaction as the engine takes it. Payloads are passed through
 * untouched; the follower never needs to understand them, only to apply them
 * in order.
 */
export interface FollowTransaction {
    payloads: readonly unknown[]
    undoable: boolean
    temp: boolean
    meta?: {
        author?: string
        label?: string
        description?: string
        at?: number
    }
    amend?: boolean
}

/** One thing a tool call did to the workbook, in the order it did it. */
export type FollowOp =
    | {op: 'tx'; tx: FollowTransaction}
    | {op: 'undo'}
    | {op: 'redo'}
    /** A craft's opaque state, replaced whole. Not a transaction: craft
     *  state is a side channel the engine neither records nor undoes. */
    | {op: 'craftState'; craftId: string; json: string}

/**
 * What both ends compute after a step to prove they agree: a digest of what
 * the step changed, read from the change records the engine keeps as it
 * executes — so the cost follows the size of the step, not the workbook.
 *
 * Counters are no use here (`getVersion`, the revision): one tool call may be
 * several undo steps in the agent's engine and is one amended step in the
 * follower's, so the counts differ by design. What must agree is what changed.
 */
export interface FollowCheck {
    /** Changed cells, lines, blocks and properties, in all. */
    changes: number
    /** FNV-1a over the canonical change list. */
    hash: string
}

/** One completed tool call that changed the workbook. */
export interface FollowStep {
    seq: number
    /** Milliseconds since the epoch, when the call finished. */
    at: number
    /** The tool's name as the agent called it. */
    tool: string
    /** The agent's one sentence on what the call was for. */
    intent?: string
    /** The call failed after some of its writes landed. They are in the
     *  agent's workbook, so they are replayed all the same. */
    failed?: true
    ops: FollowOp[]
    /** Absent when the step undid or redid: the history the change records
     *  come from moves backwards then, and there is nothing to compare. */
    check?: FollowCheck
}

/** The agent opened another workbook: start again from `base`. */
export interface FollowReset {
    seq: number
    at: number
    op: 'reset'
    /** File name of the new starting point in the session directory. A new,
     *  empty workbook is a file too: a log always begins with a reset. */
    base: string
}

/** Nothing more will be written, and why. */
export interface FollowEnd {
    seq: number
    at: number
    op: 'end'
    reason: 'shutdown' | 'review'
}

/** A periodic full copy, to restart a follower that lost step. */
export interface FollowSnapshot {
    seq: number
    at: number
    op: 'snapshot'
    /** File name in the session directory. Taken after step `seq - 1`. */
    file: string
}

export type FollowRecord = FollowStep | FollowReset | FollowEnd | FollowSnapshot

export function isFollowStep(r: FollowRecord): r is FollowStep {
    return !('op' in r)
}

/** The `session.json` header. */
export interface FollowSessionInfo {
    protocol: number
    session: string
    /** Who the steps are signed by: `ai:<host name>`. */
    author: string
    /** The logisheets-runtime version that produced the transactions. A
     *  follower on a different major.minor must not replay them. */
    engine: string
    server: string
    pid: number
    startedAt: number
}

// --- the check -------------------------------------------------------------

interface HistoryInfoLike {
    entries: ReadonlyArray<{step: {id: number}}>
    cursor: number
    head: number
}

function asHistory(v: unknown): HistoryInfoLike {
    if (
        typeof v !== 'object' ||
        v === null ||
        !Array.isArray((v as HistoryInfoLike).entries)
    ) {
        throw new Error(`could not read the history: ${JSON.stringify(v)}`)
    }
    return v as HistoryInfoLike
}

/**
 * The newest step id in effect: take it before a step, and the step's own
 * history entries are exactly those with a larger id afterwards.
 */
export async function historyMark(client: FollowClient): Promise<number> {
    const h = asHistory(await client.getHistory())
    let max = 0
    for (const e of h.entries.slice(0, h.cursor)) max = Math.max(max, e.step.id)
    return max
}

/**
 * The check for everything recorded since `mark` (see {@link historyMark}).
 * A step that recorded no history (a non-undoable write, say) yields an empty
 * check, which both ends agree on.
 */
export async function stepCheck(
    client: FollowClient,
    mark: number
): Promise<FollowCheck> {
    const h = asHistory(await client.getHistory())
    const fresh = h.entries
        .slice(0, h.cursor)
        .map((e) => e.step.id)
        .filter((id) => id > mark)
    if (fresh.length === 0) return {changes: 0, hash: fnv1a('')}
    const diff = (await client.getHistoryChanges({
        from: Math.min(...fresh),
        to: Math.max(...fresh),
    })) as Record<string, unknown>
    if (typeof diff.msg === 'string') {
        throw new Error(`could not read the step's changes: ${diff.msg}`)
    }
    let changes = 0
    for (const k of ['cells', 'lines', 'blocks', 'props']) {
        const list = diff[k]
        if (Array.isArray(list)) changes += list.length
    }
    return {changes, hash: fnv1a(canonical(diff))}
}

/**
 * Keys that number steps. Step ids and indices are local to each engine's
 * history — the follower folds a call's several steps into one — so they are
 * left out of what is compared.
 */
const STEP_KEYS: ReadonlySet<string> = new Set([
    'step',
    'steps',
    'stepIds',
    'writes',
    'viewedStep',
])

/** JSON with sorted keys and step numbering removed. */
function canonical(v: unknown): string {
    if (Array.isArray(v)) return `[${v.map(canonical).join(',')}]`
    if (typeof v === 'object' && v !== null) {
        const keys = Object.keys(v)
            .filter((k) => !STEP_KEYS.has(k))
            .sort()
        return `{${keys
            .map(
                (k) =>
                    `${JSON.stringify(k)}:${canonical((v as Record<string, unknown>)[k])}`
            )
            .join(',')}}`
    }
    return JSON.stringify(v) ?? 'null'
}

/** 64-bit FNV-1a, as hex. Portable (no crypto module), and a check, not a
 *  signature: it only has to notice that two engines disagree. */
function fnv1a(s: string): string {
    let h = 0xcbf29ce484222325n
    const prime = 0x100000001b3n
    const mask = 0xffffffffffffffffn
    for (let i = 0; i < s.length; i++) {
        h ^= BigInt(s.charCodeAt(i))
        h = (h * prime) & mask
    }
    return h.toString(16).padStart(16, '0')
}

// --- replay ----------------------------------------------------------------

export type ReplayOutcome =
    | {ok: true}
    /** The follower no longer holds what the agent holds. Stop replaying:
     *  every later step would build on the wrong state. */
    | {ok: false; reason: string}

function rejected(effect: unknown): string | undefined {
    if (typeof effect !== 'object' || effect === null) return undefined
    const e = effect as {
        msg?: unknown
        status?: {type?: unknown}
        errorMessage?: unknown
    }
    if (typeof e.msg === 'string') return e.msg
    if (e.status?.type === 'err') {
        return typeof e.errorMessage === 'string'
            ? e.errorMessage
            : 'the engine refused the transaction'
    }
    return undefined
}

/**
 * Apply one step to the follower's workbook, as one history step.
 *
 * The first transaction is signed with the step's author, tool and intent —
 * that is the line the history shows. Every later one is amended into it, so
 * one tool call is one step to browse, however many transactions it took.
 * `craftState` ops go to `setCraftState`, which the host supplies.
 */
export async function replayStep(
    client: FollowClient,
    step: FollowStep,
    author: string,
    setCraftState?: (craftId: string, json: string) => void | Promise<void>
): Promise<ReplayOutcome> {
    const mark = await historyMark(client)
    const meta: NonNullable<FollowTransaction['meta']> = {
        author,
        label: step.tool,
        ...(step.intent !== undefined ? {description: step.intent} : {}),
        at: step.at,
    }
    let signed = false
    for (const op of step.ops) {
        if (op.op === 'tx') {
            // A non-undoable write is never amended: amending would fold it
            // into an undo step it was kept out of. It is still a history
            // entry in the engine (one that undo skips), so it is named.
            const transaction: FollowTransaction = !op.tx.undoable
                ? {...op.tx, temp: false, amend: false, ...(signed ? {} : {meta})}
                : signed
                  ? {...op.tx, temp: false, amend: true}
                  : {...op.tx, temp: false, amend: false, meta}
            const why = rejected(await client.handleTransaction({transaction}))
            if (why !== undefined) {
                return {ok: false, reason: `step ${step.seq} (${step.tool}): ${why}`}
            }
            if (op.tx.undoable) signed = true
        } else if (op.op === 'undo' || op.op === 'redo') {
            const done = await (op.op === 'undo' ? client.undo() : client.redo())
            if (done !== true) {
                return {
                    ok: false,
                    reason: `step ${step.seq} (${step.tool}): ${op.op} had nothing to ${op.op}`,
                }
            }
            // A later write in the same step starts a step of its own: there
            // is no step of this call's left to amend into.
            signed = false
        } else {
            await setCraftState?.(op.craftId, op.json)
        }
    }
    if (step.check !== undefined) {
        const mine = await stepCheck(client, mark)
        if (mine.hash !== step.check.hash) {
            return {
                ok: false,
                reason: `step ${step.seq} (${step.tool}) changed ${mine.changes} things here and ${step.check.changes} in the agent's workbook`,
            }
        }
    }
    return {ok: true}
}

/**
 * Split newly read log text into complete records and the unfinished tail.
 * The writer appends whole lines, but a reader polling mid-write may see half
 * of one; that half is kept for the next read.
 */
export function parseFollowLog(text: string): {
    records: FollowRecord[]
    rest: string
} {
    const end = text.lastIndexOf('\n')
    if (end < 0) return {records: [], rest: text}
    const records = text
        .slice(0, end)
        .split('\n')
        .filter((l) => l.trim() !== '')
        .map((l) => JSON.parse(l) as FollowRecord)
    return {records, rest: text.slice(end + 1)}
}
