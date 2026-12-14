/**
 * The second round of a review: the agent reads what the reviewer said.
 *
 * A proposal goes out in a file (`save_workbook` in review mode) and comes
 * back the same way: the person accepted some steps in LogiSheets, left notes
 * on others, and saved. Reopening the file reopens what is still pending,
 * notes included. These two tools are how the agent answers:
 *
 *   - `list_proposed_steps` shows each pending step with the reviewer's note.
 *   - `drop_proposed_step` takes a step out and replays the later ones on what
 *     is left (a rebase), so a step the reviewer sent back can be replaced
 *     rather than patched on top of.
 *
 * Nothing here accepts a step. That stays the person's.
 */

import type {Tool} from 'logisheets-logician'
import {isErrorMessage, type WorkbookSession} from './session.js'

/** One pending step, as the agent reads it. */
export interface ProposedStep {
    /** What `drop_proposed_step` takes. Stable while steps around it move. */
    id: number
    /** 1-based place in the review; steps are accepted in this order. */
    position: number
    author?: string
    /** The tool that made it. */
    tool?: string
    /** The sentence the proposer gave for it. */
    intent?: string
    /** The reviewer's note on it, if they left one. */
    note?: string
    /** What it changed, in a few words. */
    changed: string
}

export interface ProposedSteps {
    steps: ProposedStep[]
    notes: number
}

/** Steps an AI proposed — the only ones an agent may take back. */
export function isAiAuthor(author: string | undefined): boolean {
    return author === 'ai' || (author?.startsWith('ai:') ?? false)
}

type StepInfo = {
    id: number
    meta?: {author?: string; label?: string; description?: string}
    feedback?: string | null
    cellCount: number
    styleCount: number
    rowsInserted: number
    rowsRemoved: number
    colsInserted: number
    colsRemoved: number
    blockRowsInserted: number
    blockRowsRemoved: number
    blocksCreated: number
    blocksRemoved: number
    sheetsChanged: number
    sheetIdxs: readonly number[]
}

function changedText(s: StepInfo, sheetNames: readonly string[]): string {
    const parts: string[] = []
    const add = (n: number, what: string) => {
        if (n > 0) parts.push(`${n} ${what}`)
    }
    add(s.cellCount, 'cell(s) written')
    add(s.styleCount, 'cell(s) styled')
    add(s.rowsInserted + s.blockRowsInserted, 'row(s) inserted')
    add(s.rowsRemoved + s.blockRowsRemoved, 'row(s) removed')
    add(s.colsInserted, 'column(s) inserted')
    add(s.colsRemoved, 'column(s) removed')
    add(s.blocksCreated, 'block(s) created')
    add(s.blocksRemoved, 'block(s) removed')
    add(s.sheetsChanged, 'sheet(s) changed')
    const sheets = s.sheetIdxs
        .map((i) => sheetNames[i])
        .filter((n): n is string => n !== undefined)
    const what = parts.length > 0 ? parts.join(', ') : 'no visible change'
    return sheets.length > 0 ? `${what} on ${sheets.join(', ')}` : what
}

/** The pending steps of the open review, with the reviewer's notes. */
export async function readProposedSteps(
    session: WorkbookSession
): Promise<ProposedSteps> {
    const client = session.client
    const open = await client.isInTempMode()
    if (open !== true) return {steps: [], notes: 0}
    const raw = await client.getTempSteps()
    if (isErrorMessage(raw)) {
        throw new Error(`could not read the review: ${raw.msg}`)
    }
    const sheets = await client.getAllSheetInfo()
    const names = isErrorMessage(sheets) ? [] : sheets.map((s) => s.name)
    const steps = (raw as readonly StepInfo[]).map(
        (s, i): ProposedStep => ({
            id: s.id,
            position: i + 1,
            ...(s.meta?.author ? {author: s.meta.author} : {}),
            ...(s.meta?.label ? {tool: s.meta.label} : {}),
            ...(s.meta?.description ? {intent: s.meta.description} : {}),
            ...(s.feedback ? {note: s.feedback} : {}),
            changed: changedText(s, names),
        })
    )
    return {steps, notes: steps.filter((s) => s.note !== undefined).length}
}

/** The review as the agent reads it: one line per step, notes under it. */
export function proposedStepsText({steps, notes}: ProposedSteps): string {
    if (steps.length === 0) {
        return 'No proposed steps are pending: nothing is under review.'
    }
    const lines = [
        `${steps.length} proposed step(s) pending review` +
            (notes > 0 ? `, ${notes} with a note from the reviewer:` : ':'),
    ]
    for (const s of steps) {
        const who = s.author ? ` by ${s.author}` : ''
        const why = s.intent ? ` — "${s.intent}"` : ''
        lines.push(`${s.position}. [id ${s.id}]${who}${why} (${s.changed})`)
        if (s.note) lines.push(`   REVIEWER'S NOTE: "${s.note}"`)
    }
    return lines.join('\n')
}

const ANSWERING_NOTES = [
    'To answer a note: if the step is wrong, take it out with `drop_proposed_step` and propose the change again, with an `intent` that says what you changed in response. If it only needs adding to, leave it and propose a follow-up step. A step with no note is not a verdict — the reviewer may not have got to it yet.',
].join('\n')

function listProposedSteps(
    session: WorkbookSession
): Tool<Record<string, never>, ProposedSteps> {
    return {
        namespace: 'review',
        name: 'list_proposed_steps',
        description: [
            'List the steps proposed for review that nobody has accepted yet, oldest first, each with the sentence given for it and the reviewer\'s note if they left one.',
            '',
            'Call this after opening a file that comes back from review: the reviewer accepted what they wanted in LogiSheets, and what is still here is either waiting or sent back with a note saying what to change.',
            '',
            ANSWERING_NOTES,
        ].join('\n'),
        mutates: false,
        confirmation: 'never',
        inputSchema: {properties: {}},
        handler: async () => {
            const result = await readProposedSteps(session)
            return {data: result, display: proposedStepsText(result)}
        },
    }
}

export interface DropResult extends ProposedSteps {
    /** The steps taken out, oldest first: with `and_later`, the ones to
     *  propose again. */
    dropped: ProposedStep[]
}

function dropProposedStep(
    session: WorkbookSession
): Tool<{id: number; and_later?: boolean}, DropResult> {
    return {
        namespace: 'review',
        name: 'drop_proposed_step',
        description: [
            'Take a proposed step out of the review, by the `id` that `list_proposed_steps` gives. Use it to replace a step the reviewer sent back: drop it, then propose the change again. Only steps an AI proposed can be dropped; a person\'s own steps are theirs.',
            '',
            'By default only that step goes: the steps after it are replayed on what is left, keeping their ids and notes, as if it had never been proposed. Steps are recorded by position, so a later step that relied on it — rows added after rows it added, writes into a block it created — no longer fits; then nothing changes and the error names that step.',
            '',
            'With `and_later: true`, the step and every step after it are taken out instead. That always works; the result lists what was dropped, intents and notes included, so you can propose the later ones again after the replacement.',
        ].join('\n'),
        mutates: true,
        confirmation: 'never',
        inputSchema: {
            properties: {
                id: {
                    type: 'integer',
                    description:
                        'The step\'s id, from list_proposed_steps (not its position).',
                },
                and_later: {
                    type: 'boolean',
                    default: false,
                    description:
                        'Also take out every step after it, instead of replaying them.',
                },
            },
            required: ['id'],
        },
        handler: async ({id, and_later: andLater = false}) => {
            const {steps} = await readProposedSteps(session)
            const at = steps.findIndex((s) => s.id === id)
            if (at < 0) {
                throw new Error(
                    `no proposed step has id ${id}. ` +
                        (steps.length > 0
                            ? `The pending ids are ${steps.map((s) => s.id).join(', ')}.`
                            : 'Nothing is under review.')
                )
            }
            const dropped = andLater ? steps.slice(at) : [steps[at]!]
            const theirs = dropped.find((s) => !isAiAuthor(s.author))
            if (theirs !== undefined) {
                throw new Error(
                    `step ${theirs.id} was made by ${theirs.author ?? 'the person reviewing'}, not proposed by an AI; it is theirs to keep or drop.` +
                        (theirs.id !== id
                            ? ' Drop your steps one at a time instead.'
                            : '')
                )
            }
            const res = andLater
                ? await session.client.rollbackTempStatus({keep: at})
                : await session.client.dropTempStep({id})
            if (isErrorMessage(res)) {
                throw new Error(
                    `${res.msg}. To take it out together with every step after it, call drop_proposed_step with and_later: true and propose those again.`
                )
            }
            const after = await readProposedSteps(session)
            const what =
                dropped.length === 1
                    ? `Dropped step ${at + 1} (id ${id}).`
                    : `Dropped steps ${at + 1}–${at + dropped.length}: ` +
                      dropped
                          .map((s) => `[id ${s.id}]${s.intent ? ` "${s.intent}"` : ''}`)
                          .join(', ') +
                      '. Propose again the ones still wanted.'
            return {
                data: {...after, dropped},
                display: `${what}\n${proposedStepsText(after)}`,
            }
        },
    }
}

/** The review tools, bound to one session. */
export function createReviewTools(session: WorkbookSession): Tool[] {
    return [
        listProposedSteps(session) as Tool,
        dropProposedStep(session) as Tool,
    ]
}
