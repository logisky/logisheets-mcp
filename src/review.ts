/**
 * Review mode: the agent proposes, a person decides.
 *
 * Off, every write the agent makes lands in the workbook — the human gets a
 * finished file and the only way to check it is to read all of it. On, every
 * write goes onto the engine's review branch instead, as one step per tool
 * call, signed `ai` and carrying the one sentence the agent gave for it. The
 * cells keep the workbook as it was; the steps ride along in the saved
 * `.xlsx`, and LogiSheets reopens the file as a review the person accepts,
 * cuts back or throws away, step by step.
 *
 * Three rules make that hold, and each lives in one place:
 *
 *   - **No write slips past review.** The tool context's client is wrapped
 *     with logician's `reviewingClient`, which is the single chokepoint every
 *     tool write goes through — built-in, craft or future.
 *   - **Every step says why.** Mutating engine tools are offered an `intent`
 *     parameter; it is taken off the input before the tool sees it and
 *     written as the step's description.
 *   - **The agent never decides.** Nothing here commits or discards the
 *     branch. Dry runs (`preview_changes`, `goal_seek`) already cut back to
 *     exactly the steps they found.
 */

import {
    AI_AUTHOR,
    INTENT_PARAM,
    reviewingClient,
    takeIntent,
    toolId,
} from 'logisheets-logician'
import type {JSONSchema, Tool} from 'logisheets-logician'
import type {WorkbookClient} from './session.js'

type Client = Parameters<typeof reviewingClient>[0]

/** Read the review switch from the environment; off unless asked for. */
export function reviewModeFromEnv(
    env: Record<string, string | undefined> = process.env
): boolean {
    const raw = env.LOGISHEETS_MCP_REVIEW?.trim().toLowerCase()
    if (raw === undefined || raw === '') return false
    if (['1', 'true', 'on', 'yes'].includes(raw)) return true
    if (['0', 'false', 'off', 'no'].includes(raw)) return false
    throw new Error(
        `LOGISHEETS_MCP_REVIEW must be on or off (1/0, true/false), got "${raw}"`
    )
}

/**
 * Whether a tool's calls become review steps, and so are asked for an intent.
 *
 * The lifecycle tools are left out: opening and saving touch the file, not
 * the workbook, and leave no step to describe. So are the review tools:
 * dropping a step changes the review, it does not propose anything.
 */
export function makesSteps(t: Tool): boolean {
    return t.mutates && t.namespace !== 'workbook' && t.namespace !== 'review'
}

const INTENT_SCHEMA: JSONSchema = {
    type: 'string',
    description:
        'One sentence for the person who will review this change: what it ' +
        'is for, in the language the user writes in. E.g. "Fill in each ' +
        'store\'s Q3 sales and total them". Say what and why, not how.',
}

/** `schema` with the intent parameter added and required. */
export function withIntent(schema: Tool['inputSchema']): Tool['inputSchema'] {
    return {
        ...schema,
        properties: {...(schema.properties ?? {}), [INTENT_PARAM]: INTENT_SCHEMA},
        required: [...(schema.required ?? []), INTENT_PARAM],
    }
}

/**
 * Split a call's arguments into what the tool takes and the intent.
 *
 * An empty or missing intent is not an error — the call still runs, the step
 * just has no description. Refusing the write would lose the work to save a
 * sentence.
 */
export function splitIntent(args: unknown): {
    args: Record<string, unknown>
    intent?: string
} {
    const {input, intent} = takeIntent(args ?? {})
    return {args: (input ?? {}) as Record<string, unknown>, intent}
}

/** The name a step goes under: the tool's full id, as the review list expects. */
export function stepLabel(t: Tool): string {
    return toolId(t)
}

/**
 * How the agent signs its steps: `ai:<name>`, which LogiSheets shows as an AI
 * step under that name — so a reviewer can tell this agent's proposal from
 * Watson's (plain `ai`) and from another agent's.
 *
 * The name is `LOGISHEETS_MCP_AUTHOR` when set, else the one the host gave in
 * the MCP handshake (`clientInfo.title`, else `clientInfo.name`). With
 * neither, plain `ai`.
 */
export function agentAuthor(
    client: {name?: string; title?: string} | undefined,
    env: Record<string, string | undefined> = process.env
): string {
    const name = (
        env.LOGISHEETS_MCP_AUTHOR ??
        client?.title ??
        client?.name ??
        ''
    )
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 60)
    return name ? `ai:${name}` : AI_AUTHOR
}

/** Live steps on the open review branch; 0 when none is open. */
export async function liveSteps(client: WorkbookClient): Promise<number> {
    const open = await client.isInTempMode()
    if (typeof open !== 'boolean' || !open) return 0
    const steps = await client.getTempSteps()
    if (!Array.isArray(steps)) {
        throw new Error(
            `could not read the review: ${(steps as {msg?: string}).msg ?? String(steps)}`
        )
    }
    return steps.length
}

/**
 * The client one tool call runs with in review mode: every write goes onto
 * the review branch as `ai`, named after the tool and described by `intent`,
 * and all of a call's writes land in ONE step.
 *
 * A tool may send several transactions — `create_block` creates the sheet,
 * then the block — and the reviewer should not have to accept half of a call.
 * So every write after the call's first is amended into the step the call
 * made.
 *
 * "The step the call made" is checked, not assumed: a dry run inside the
 * call (`goal_seek` probing) writes and then cuts the branch back, and an
 * amend after that would fold the call's write into the PREVIOUS call's
 * step. So a write amends only while the branch holds more steps than it did
 * when the call began. `before` is that count.
 *
 * Steps are signed `author` (see {@link agentAuthor}). logician's tools sign
 * their writes plain `ai` themselves; that is replaced, but an author a
 * writer chose for itself (a craft's) is kept.
 */
export function stepClient(
    client: WorkbookClient,
    tool: Tool,
    intent: string | undefined,
    before: number,
    author: string = AI_AUTHOR
): WorkbookClient {
    const reviewing = reviewingClient(client as Client, {
        review: () => true,
        label: stepLabel(tool),
        description: intent,
    })
    const handleTransaction: Client['handleTransaction'] = async (
        params,
        bookId
    ) => {
        const amend = (await liveSteps(client)) > before
        const tx = params.transaction
        const signed =
            tx.meta?.author === undefined || tx.meta.author === AI_AUTHOR
        const transaction = {
            ...tx,
            ...(amend ? {amend: true} : {}),
            ...(signed ? {meta: {...tx.meta, author}} : {}),
        }
        return reviewing.handleTransaction({...params, transaction}, bookId)
    }
    return new Proxy(reviewing, {
        get(target, prop, receiver) {
            if (prop === 'handleTransaction') return handleTransaction
            return Reflect.get(target, prop, receiver)
        },
    }) as unknown as WorkbookClient
}

/** What the agent is told on top of the usual instructions. */
export const REVIEW_INSTRUCTIONS = [
    'REVIEW MODE IS ON. Nothing you write is applied. Every tool call that changes the workbook becomes one proposed step, signed by you, which a person will accept, cut back or throw away in LogiSheets. Reads see your proposal, so keep working exactly as you would otherwise.',
    '',
    'Give every write an `intent`: one sentence, in the user\'s language, saying what the change is for. It is the only thing the reviewer reads before deciding, so say what and why — "Add the Q3 rows from the email" — not which tool you called.',
    '',
    'Make each call one decision the reviewer can take or leave. Steps are accepted in order, and a person can keep the first five and drop the rest, so put the change they are most likely to want first.',
    '',
    'A file that comes back from review holds what is still pending, with the reviewer\'s notes. `open_workbook` says so; read them with `list_proposed_steps`, and answer each note — redo a step that was sent back (`withdraw_proposed_steps` takes it back with the steps after it; propose again) or add a follow-up. Anything the reviewer accepted is already part of the workbook.',
    '',
    '`save_workbook` writes the proposal into the file: the cells stay as they were, and LogiSheets reopens the file as a review. You cannot accept your own steps, and the file is not for Excel until someone has.',
].join('\n')
