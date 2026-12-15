/**
 * Review mode, end to end over the protocol: the agent's writes become
 * proposed steps that say why, the saved file carries them, and a person
 * opening it gets the review — not the agent's changes applied.
 */

import {mkdtemp, rm} from 'node:fs/promises'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import {Client} from '@modelcontextprotocol/sdk/client/index.js'
import {InMemoryTransport} from '@modelcontextprotocol/sdk/inMemory.js'
import {
    ToolListChangedNotificationSchema,
    type CallToolResult,
} from '@modelcontextprotocol/sdk/types.js'
import {afterEach, describe, expect, it} from 'vitest'
import {createServer, INSTRUCTIONS} from './server.js'
import {agentAuthor, REVIEW_INSTRUCTIONS, reviewModeFromEnv} from './review.js'
import type {WorkbookSession} from './session.js'

function text(result: unknown): string {
    return (result as CallToolResult).content
        .filter((c): c is {type: 'text'; text: string} => c.type === 'text')
        .map((c) => c.text)
        .join('\n')
}

const open: Array<{client: Client; session: WorkbookSession}> = []
const dirs: string[] = []

async function connect(review: boolean) {
    const created = createServer({mode: 'core', review, log: () => {}})
    const client = new Client({name: 'test-host', version: '0.0.0'})
    const [a, b] = InMemoryTransport.createLinkedPair()
    await Promise.all([created.server.connect(b), client.connect(a)])
    open.push({client, session: created.session})
    return {client, session: created.session}
}

async function scratch(): Promise<string> {
    const dir = await mkdtemp(join(tmpdir(), 'logisheets-mcp-review-'))
    dirs.push(dir)
    return dir
}

afterEach(async () => {
    for (const {client, session} of open.splice(0)) {
        await client.close()
        session.close()
    }
    for (const dir of dirs.splice(0)) {
        await rm(dir, {recursive: true, force: true})
    }
})

const LINES = {
    sheet: 'Budget',
    name: 'lines',
    position: {row: 0, col: 0},
    fields: [{name: 'item'}, {name: 'qty', field_type: 'number'}],
    initial_rows: [{key: 'widget', values: {qty: 3}}],
}

async function steps(session: WorkbookSession) {
    const s = await session.client.getTempSteps()
    if (!Array.isArray(s)) throw new Error(JSON.stringify(s))
    return s
}

async function blockNames(client: Client): Promise<string> {
    return text(await client.callTool({name: 'list_blocks', arguments: {}}))
}

describe('review mode', () => {
    it('is off unless asked for', async () => {
        expect(reviewModeFromEnv({})).toBe(false)
        expect(reviewModeFromEnv({LOGISHEETS_MCP_REVIEW: 'on'})).toBe(true)
        expect(reviewModeFromEnv({LOGISHEETS_MCP_REVIEW: '0'})).toBe(false)
        expect(() => reviewModeFromEnv({LOGISHEETS_MCP_REVIEW: 'maybe'})).toThrow(
            /LOGISHEETS_MCP_REVIEW/
        )

        const {client, session} = await connect(false)
        expect(client.getInstructions()).toBe(INSTRUCTIONS)
        const {tools} = await client.listTools()
        expect(
            tools.find((t) => t.name === 'create_block')?.inputSchema.properties
        ).not.toHaveProperty('intent')

        await client.callTool({name: 'create_block', arguments: LINES})
        expect(await session.client.isInTempMode()).toBe(false)
    })

    it('asks every write, and only writes, what it is for', async () => {
        const {client} = await connect(true)
        expect(client.getInstructions()).toBe(
            `${INSTRUCTIONS}\n\n${REVIEW_INSTRUCTIONS}`
        )
        const byName = new Map(
            (await client.listTools()).tools.map((t) => [t.name, t])
        )
        const create = byName.get('create_block')!.inputSchema
        expect(create.properties).toHaveProperty('intent')
        expect(create.required).toContain('intent')
        // The tool's own required parameters are still there.
        expect(create.required).toContain('name')
        // Reads leave no step, and opening or saving the file is not a
        // change to the workbook.
        for (const name of ['describe_block', 'open_workbook', 'save_workbook']) {
            expect(byName.get(name)!.inputSchema.properties ?? {}).not.toHaveProperty(
                'intent'
            )
        }
    })

    it('turns each write into a signed step that says why, and applies none', async () => {
        const {client, session} = await connect(true)
        const created = await client.callTool({
            name: 'create_block',
            arguments: {...LINES, intent: 'Track the budget lines'},
        })
        expect(created.isError).toBeFalsy()
        const added = await client.callTool({
            name: 'add_block_rows',
            arguments: {
                block: 'lines',
                rows: [{key: 'gizmo', values: {qty: 10}}],
                intent: 'Add the gizmo order from the email',
            },
        })
        expect(added.isError).toBeFalsy()

        const s = await steps(session)
        expect(s.map((x) => x.meta)).toEqual([
            {
                author: 'ai:test-host',
                label: 'build__create_block',
                description: 'Track the budget lines',
            },
            {
                author: 'ai:test-host',
                label: 'build__add_block_rows',
                description: 'Add the gizmo order from the email',
            },
        ])

        // The agent reads its own proposal and keeps building on it.
        const sum = await client.callTool({
            name: 'eval_formula',
            arguments: {
                expr: '=BLOCKREF("lines","widget","qty")+BLOCKREF("lines","gizmo","qty")',
            },
        })
        expect(text(sum)).toContain('13')

        // Throwing the review away leaves the workbook as it was: nothing
        // was applied.
        await session.client.cleanupTempStatus()
        expect(await blockNames(client)).not.toContain('lines')
    })

    it('signs as the agent the host names, not as Watson', () => {
        expect(agentAuthor({name: 'claude-ai'}, {})).toBe('ai:claude-ai')
        expect(agentAuthor({name: 'cursor', title: 'Cursor'}, {})).toBe('ai:Cursor')
        expect(
            agentAuthor({name: 'claude-ai'}, {LOGISHEETS_MCP_AUTHOR: ' Pricing  bot '})
        ).toBe('ai:Pricing bot')
        // Nobody said who it is: still an AI step, in Watson's colours.
        expect(agentAuthor(undefined, {})).toBe('ai')
        expect(agentAuthor({name: '  '}, {})).toBe('ai')
    })

    it('runs a write that gives no intent, with no description', async () => {
        const {client, session} = await connect(true)
        const r = await client.callTool({name: 'create_block', arguments: LINES})
        expect(r.isError).toBeFalsy()
        const [step] = await steps(session)
        expect(step?.meta.label).toBe('build__create_block')
        expect(step?.meta.description ?? undefined).toBeUndefined()
    })

    it('still checks the tool’s own arguments', async () => {
        const {client} = await connect(true)
        const r = await client.callTool({
            name: 'create_block',
            arguments: {...LINES, nmae: 'oops', intent: 'x'},
        })
        expect(r.isError).toBe(true)
        expect(text(r)).toMatch(/nmae/)
    })

    it('leaves no step behind for a dry run', async () => {
        const {client, session} = await connect(true)
        await client.callTool({
            name: 'create_block',
            arguments: {...LINES, intent: 'Track the budget lines'},
        })
        const preview = await client.callTool({
            name: 'preview_changes',
            arguments: {
                changes: [
                    {block: 'lines', row_key: 'widget', field: 'qty', value: 99},
                ],
            },
        })
        expect(preview.isError, text(preview)).toBeFalsy()
        expect(await steps(session)).toHaveLength(1)
    })

    it('saves the proposal into the file, which reopens as a review', async () => {
        const dir = await scratch()
        const path = join(dir, 'proposal.xlsx')
        const agent = await connect(true)
        await agent.client.callTool({
            name: 'create_block',
            arguments: {...LINES, intent: 'Track the budget lines'},
        })
        const saved = await agent.client.callTool({
            name: 'save_workbook',
            arguments: {path},
        })
        expect(saved.isError).toBeFalsy()
        expect(text(saved)).toMatch(/1 proposed step\(s\) saved for review/)
        expect(text(saved)).toContain('"proposedSteps":1')

        // Someone else opens the file: the step is there, still the agent's,
        // still saying why…
        const human = await connect(false)
        await human.client.callTool({name: 'open_workbook', arguments: {path}})
        expect(await human.session.client.isInTempMode()).toBe(true)
        expect((await steps(human.session)).map((s) => s.meta)).toEqual([
            {
                author: 'ai:test-host',
                label: 'build__create_block',
                description: 'Track the budget lines',
            },
        ])
        expect(await blockNames(human.client)).toContain('lines')

        // …and the cells under it are the workbook as it was.
        await human.session.client.cleanupTempStatus()
        expect(await blockNames(human.client)).not.toContain('lines')
    })

    it('will not export a proposal to Excel as if it were the workbook', async () => {
        const dir = await scratch()
        const {client} = await connect(true)
        await client.callTool({
            name: 'create_block',
            arguments: {...LINES, intent: 'Track the budget lines'},
        })
        const r = await client.callTool({
            name: 'save_workbook',
            arguments: {path: join(dir, 'x.xlsx'), resolve_block_refs: true},
        })
        expect(r.isError).toBe(true)
        expect(text(r)).toMatch(/1 proposed step\(s\).*Excel cannot show a review/s)
    })
})

describe('the second round: answering the reviewer', () => {
    /** An agent proposes three steps; a reviewer notes the second; saved. */
    async function sentBack(): Promise<string> {
        const path = join(await scratch(), 'reviewed.xlsx')
        const agent = await connect(true)
        await agent.client.callTool({
            name: 'create_block',
            arguments: {...LINES, intent: 'Track the budget lines'},
        })
        await agent.client.callTool({
            name: 'add_block_rows',
            arguments: {
                block: 'lines',
                rows: [{key: 'gizmo', values: {qty: 10}}],
                intent: 'Add the gizmo order',
            },
        })
        await agent.client.callTool({
            name: 'set_block_cells',
            arguments: {
                changes: [{block: 'lines', row_key: 'widget', field: 'qty', value: 5}],
                intent: 'Correct the widget count',
            },
        })
        // The reviewer, in LogiSheets.
        const gizmo = (await steps(agent.session))[1]!.id
        await agent.session.client.setStepFeedback({
            id: gizmo,
            feedback: 'The email says 20 gizmos, not 10',
        })
        await agent.client.callTool({name: 'save_workbook', arguments: {path}})
        return path
    }

    it('is offered only in review mode', async () => {
        const off = (await (await connect(false)).client.listTools()).tools
        expect(off.map((t) => t.name)).not.toContain('list_proposed_steps')
        const on = new Map(
            (await (await connect(true)).client.listTools()).tools.map((t) => [t.name, t])
        )
        // Neither is a proposal of its own, so neither asks for an intent.
        for (const name of ['list_proposed_steps', 'drop_proposed_step']) {
            expect(on.get(name)!.inputSchema.properties ?? {}).not.toHaveProperty(
                'intent'
            )
        }
    })

    it('says on opening that the file came back with notes, and shows them', async () => {
        const path = await sentBack()
        const agent = await connect(true)
        const opened = await agent.client.callTool({name: 'open_workbook', arguments: {path}})
        expect(text(opened)).toMatch(
            /3 proposed step\(s\) are still pending review, 1 with a note from the reviewer\. Read them with list_proposed_steps/
        )
        const listed = await agent.client.callTool({
            name: 'list_proposed_steps',
            arguments: {},
        })
        expect(text(listed)).toMatch(
            /2\. \[id \d+\] by ai:test-host — "Add the gizmo order" \(.*\)\n   REVIEWER'S NOTE: "The email says 20 gizmos, not 10"/
        )
        expect(text(listed)).toContain('"notes":1')

    })

    it('turns review mode on for a file that comes back with a review', async () => {
        const path = await sentBack()
        const agent = await connect(false)
        let changed = 0
        agent.client.setNotificationHandler(ToolListChangedNotificationSchema, () => {
            changed++
        })
        const names = async () =>
            (await agent.client.listTools()).tools.map((t) => t.name)
        expect(await names()).not.toContain('list_proposed_steps')

        // The result alone says what changed and carries the notes, for a
        // host that never refreshes its tool list.
        const r = await agent.client.callTool({name: 'open_workbook', arguments: {path}})
        expect(text(r)).toMatch(/REVIEW MODE IS NOW ON/)
        expect(text(r)).toContain(`REVIEWER'S NOTE: "The email says 20 gizmos, not 10"`)
        expect(text(r)).toContain('"reviewModeOn":true')
        await expect.poll(() => changed).toBe(1)
        const tools = (await agent.client.listTools()).tools
        expect(tools.map((t) => t.name)).toContain('drop_proposed_step')
        expect(
            tools.find((t) => t.name === 'add_block_rows')!.inputSchema.required
        ).toContain('intent')

        // Its writes are now more proposals, signed, instead of refusals.
        const added = await agent.client.callTool({
            name: 'add_block_rows',
            arguments: {
                block: 'lines',
                rows: [{key: 'bolt', values: {qty: 1}}],
                intent: 'Add the bolt order',
            },
        })
        expect(added.isError, text(added)).toBeFalsy()
        const last = (await steps(agent.session)).at(-1)!
        expect(last.meta).toMatchObject({
            author: 'ai:test-host',
            description: 'Add the bolt order',
        })

        // A fresh workbook goes back to the mode the server was started in.
        await agent.client.callTool({name: 'open_workbook', arguments: {}})
        expect(await names()).not.toContain('list_proposed_steps')
        await expect.poll(() => changed).toBe(2)
        const dropped = await agent.client.callTool({
            name: 'drop_proposed_step',
            arguments: {id: 1},
        })
        expect(text(dropped)).toMatch(/no review is open/)
    })

    it('replaces a step that was sent back, keeping the ones after it', async () => {
        const path = await sentBack()
        const agent = await connect(true)
        await agent.client.callTool({name: 'open_workbook', arguments: {path}})
        const [, gizmo, widget] = await steps(agent.session)

        const dropped = await agent.client.callTool({
            name: 'drop_proposed_step',
            arguments: {id: gizmo!.id},
        })
        expect(dropped.isError, text(dropped)).toBeFalsy()
        expect(text(dropped)).toMatch(/Dropped step 2/)
        const after = await steps(agent.session)
        expect(after.map((s) => s.id)).toEqual([after[0]!.id, widget!.id])
        const rows = text(
            await agent.client.callTool({
                name: 'describe_block',
                arguments: {block: 'lines'},
            })
        )
        expect(rows).not.toContain('gizmo')
        // The later step is still there, on what is left.
        expect(
            text(
                await agent.client.callTool({
                    name: 'eval_formula',
                    arguments: {expr: 'BLOCKREF("lines", "widget", "qty")'},
                })
            )
        ).toMatch(/\b5\b/)

        await agent.client.callTool({
            name: 'add_block_rows',
            arguments: {
                block: 'lines',
                rows: [{key: 'gizmo', values: {qty: 20}}],
                intent: '20 gizmos, as the email says',
            },
        })
        const last = (await steps(agent.session)).at(-1)!
        expect(last.meta?.description).toBe('20 gizmos, as the email says')
        expect(last.feedback ?? undefined).toBeUndefined()
    })

    it('will not drop a step another depends on, nor a person’s own step', async () => {
        const path = await sentBack()
        const agent = await connect(true)
        await agent.client.callTool({name: 'open_workbook', arguments: {path}})
        const before = (await steps(agent.session)).map((s) => s.id)

        const r = await agent.client.callTool({
            name: 'drop_proposed_step',
            arguments: {id: before[0]},
        })
        expect(r.isError).toBe(true)
        expect(text(r)).toMatch(new RegExp(`step ${before[1]} depends on step ${before[0]}`))
        expect((await steps(agent.session)).map((s) => s.id)).toEqual(before)

        // The reviewer typed something in themselves.
        await agent.session.client.handleTransaction({
            transaction: {
                payloads: [
                    {
                        type: 'cellInput',
                        value: {sheetIdx: 0, row: 9, col: 9, content: 'mine'},
                    },
                ],
                undoable: true,
                temp: true,
                meta: {author: 'jeremy'},
            },
        })
        const mine = (await steps(agent.session)).at(-1)!.id
        const refused = await agent.client.callTool({
            name: 'drop_proposed_step',
            arguments: {id: mine},
        })
        expect(refused.isError).toBe(true)
        expect(text(refused)).toMatch(/made by jeremy, not proposed by an AI/)

        const unknown = await agent.client.callTool({
            name: 'drop_proposed_step',
            arguments: {id: 9999},
        })
        expect(text(unknown)).toMatch(/no proposed step has id 9999/)
    })

    it('takes a step out with the ones after it when they rely on it', async () => {
        const path = await sentBack()
        const agent = await connect(true)
        await agent.client.callTool({name: 'open_workbook', arguments: {path}})
        await agent.client.callTool({
            name: 'add_block_rows',
            arguments: {
                block: 'lines',
                rows: [{key: 'sprocket', values: {qty: 4}}],
                intent: 'Add the sprocket order',
            },
        })
        const ids = (await steps(agent.session)).map((s) => s.id)

        // Sprocket went in after gizmo, by position: without gizmo it does
        // not fit, and the agent is told what to do instead.
        const alone = await agent.client.callTool({
            name: 'drop_proposed_step',
            arguments: {id: ids[1]},
        })
        expect(alone.isError).toBe(true)
        expect(text(alone)).toMatch(/and_later: true/)
        expect((await steps(agent.session)).map((s) => s.id)).toEqual(ids)

        const cut = await agent.client.callTool({
            name: 'drop_proposed_step',
            arguments: {id: ids[1], and_later: true},
        })
        expect(cut.isError, text(cut)).toBeFalsy()
        expect(text(cut)).toMatch(
            /Dropped steps 2–4: .*"Add the gizmo order".*"Correct the widget count".*"Add the sprocket order"/
        )
        // What was dropped comes back with its note, to answer when redoing.
        expect(text(cut)).toContain('The email says 20 gizmos, not 10')
        expect((await steps(agent.session)).map((s) => s.id)).toEqual([ids[0]])
    })
})
