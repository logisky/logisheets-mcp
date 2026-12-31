/**
 * The second round of a review: the agent reads what the reviewer said.
 *
 * A proposal goes out in a file (`save_workbook` in review mode) and comes
 * back the same way: the person accepted some steps in LogiSheets, left notes
 * on others, and saved. Reopening the file reopens what is still pending,
 * notes included. These two tools are how the agent answers:
 *
 *   - `list_proposed_steps` shows each pending step with the reviewer's note.
 *   - `withdraw_proposed_steps` takes back a step and the ones after it, so a
 *     step the reviewer sent back can be redone rather than patched on top
 *     of. Like the reviewer's own decision, it is a cut, never a pick.
 *
 * Nothing here accepts a step. That stays the person's.
 */

import type {Tool} from 'logisheets-logician'
import {isErrorMessage, type WorkbookSession} from './session.js'

/** One pending step, as the agent reads it. */
export interface ProposedStep {
    /** What `withdraw_proposed_steps` takes. Stable while steps around it move. */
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
    'To answer a note: if the step is wrong, take it back with `withdraw_proposed_steps` (which also takes back the steps after it) and propose again, with an `intent` that says what you changed in response. If it only needs adding to, leave it and propose a follow-up step. A step with no note is not a verdict — the reviewer may not have got to it yet.',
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

export interface WithdrawResult extends ProposedSteps {
    /** The steps taken back, oldest first, to propose again as needed. */
    withdrawn: ProposedStep[]
}

/**
 * Take back proposed steps from step `from` on. A review is decided as a
 * prefix — the person keeps the steps up to some point, never a pick of
 * them, because a later step may build on an earlier one — so taking back is
 * the same cut, made by the proposer: by id, through `resumeFrom` (on a
 * pending step it keeps the branch up to that step), or a discard when it is
 * the first.
 */
function withdrawProposedSteps(
    session: WorkbookSession
): Tool<{from: number}, WithdrawResult> {
    return {
        namespace: 'review',
        name: 'withdraw_proposed_steps',
        description: [
            'Take back the proposed step `from` (its id from `list_proposed_steps`) and every step after it. Use it to redo a step the reviewer sent back: withdraw it, then propose it again, along with the later steps you still want.',
            '',
            'It always takes the steps after it too. Steps are decided in order — the reviewer keeps everything up to some point — and a later step may build on an earlier one, so a step is never taken out of the middle. The result lists what was withdrawn, with intents and notes, so you can propose them again.',
            '',
            'Only steps an AI proposed can be withdrawn; a person\'s own steps are theirs.',
        ].join('\n'),
        mutates: true,
        confirmation: 'never',
        inputSchema: {
            properties: {
                from: {
                    type: 'integer',
                    description:
                        'Id of the first step to take back, from list_proposed_steps (not its position).',
                },
            },
            required: ['from'],
        },
        handler: async ({from}) => {
            const {steps} = await readProposedSteps(session)
            const at = steps.findIndex((s) => s.id === from)
            if (at < 0) {
                throw new Error(
                    `no proposed step has id ${from}. ` +
                        (steps.length > 0
                            ? `The pending ids are ${steps.map((s) => s.id).join(', ')}.`
                            : 'Nothing is under review.')
                )
            }
            const withdrawn = steps.slice(at)
            const theirs = withdrawn.find((s) => !isAiAuthor(s.author))
            if (theirs !== undefined) {
                throw new Error(
                    `step ${theirs.id} was made by ${theirs.author ?? 'the person reviewing'}, not proposed by an AI, and taking back from step ${from} would take it too; it is theirs to keep or drop. Propose a follow-up step instead.`
                )
            }
            const res =
                at === 0
                    ? await session.client.cleanupTempStatus()
                    : await session.client.resumeFrom({step: steps[at - 1]!.id})
            if (isErrorMessage(res)) throw new Error(res.msg)
            const after = await readProposedSteps(session)
            const what =
                `Withdrew ${withdrawn.length} step(s): ` +
                withdrawn
                    .map((s) => `[id ${s.id}]${s.intent ? ` "${s.intent}"` : ''}`)
                    .join(', ') +
                '. Propose again the ones still wanted.'
            return {
                data: {...after, withdrawn},
                display: `${what}\n${proposedStepsText(after)}`,
            }
        },
    }
}

/** The review tools, bound to one session. */
export function createReviewTools(session: WorkbookSession): Tool[] {
    return [
        listProposedSteps(session) as Tool,
        withdrawProposedSteps(session) as Tool,
    ]
}
