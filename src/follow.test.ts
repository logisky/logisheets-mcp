/**
 * Follow mode, end to end: drive the real server over the protocol, then
 * replay its session log into a second engine that shares nothing with the
 * first, and require the two to hold the same workbook.
 *
 * Byte equality of the saved .xlsx is the bar. Anything weaker — "the values
 * look right" — would pass a follower that drifted in a style, a block's
 * schema or a chart, and a follower that is subtly wrong is worse than none:
 * the person watching trusts it.
 *
 * One difference is by design, and only that one is set aside: the engine
 * saves who created each block (its origin), and the follower signs a step
 * with the agent's name, tool and intent where the agent's own engine has just
 * `ai`. See `withoutOrigins`.
 */

import {mkdtemp, readFile, readdir, rm} from 'node:fs/promises'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import {inflateRawSync} from 'node:zlib'
import {Client} from '@modelcontextprotocol/sdk/client/index.js'
import {InMemoryTransport} from '@modelcontextprotocol/sdk/inMemory.js'
import type {CallToolResult} from '@modelcontextprotocol/sdk/types.js'
import {SpreadsheetRuntime, type Workbook} from 'logisheets-runtime'
import {afterEach, describe, expect, it} from 'vitest'
import {createServer} from './server.js'
import type {WorkbookSession} from './session.js'
import {followDirFromEnv, defaultFollowDir} from './follow.js'
import {
    isFollowStep,
    parseFollowLog,
    replayStep,
    type FollowClient,
    type FollowRecord,
    type FollowSessionInfo,
    type FollowStep,
} from './follow-replay.js'

const open: Array<{client: Client; session: WorkbookSession}> = []
const dirs: string[] = []
const runtimes: SpreadsheetRuntime[] = []

afterEach(async () => {
    for (const {client, session} of open.splice(0)) {
        await client.close()
        session.close()
    }
    for (const r of runtimes.splice(0)) r.closeAll()
    for (const dir of dirs.splice(0)) {
        await rm(dir, {recursive: true, force: true})
    }
})

async function scratch(): Promise<string> {
    const dir = await mkdtemp(join(tmpdir(), 'logisheets-mcp-follow-'))
    dirs.push(dir)
    return dir
}

async function connect(follow: string, mode: 'core' | 'full' = 'full') {
    const created = createServer({mode, follow, log: () => {}})
    const client = new Client({name: 'test-host', version: '0.0.0'})
    const [a, b] = InMemoryTransport.createLinkedPair()
    await Promise.all([created.server.connect(b), client.connect(a)])
    open.push({client, session: created.session})
    const call = async <T = unknown>(
        name: string,
        args: Record<string, unknown> = {}
    ): Promise<T> => {
        const r = (await client.callTool({name, arguments: args})) as CallToolResult
        const text = r.content
            .filter((c): c is {type: 'text'; text: string} => c.type === 'text')
            .map((c) => c.text)
            .join('\n')
        if (r.isError) throw new Error(`${name}: ${text}`)
        try {
            return JSON.parse(text.split('\n').pop() ?? '') as T
        } catch {
            return text as T
        }
    }
    const failing = async (name: string, args: Record<string, unknown>) => {
        const r = (await client.callTool({name, arguments: args})) as CallToolResult
        expect(r.isError).toBe(true)
    }
    return {...created, client, call, failing}
}

async function sessionDir(root: string): Promise<string> {
    const names = await readdir(root)
    expect(names).toHaveLength(1)
    return join(root, names[0]!)
}

async function records(dir: string): Promise<FollowRecord[]> {
    const {records, rest} = parseFollowLog(
        await readFile(join(dir, 'steps.jsonl'), 'utf8')
    )
    expect(rest).toBe('')
    return records
}

/**
 * A follower, as the desktop app will be one: start from nothing, read the
 * log, apply every record in order. Returns the follower's workbook and how
 * many history steps it holds.
 */
async function follow(dir: string) {
    const info = JSON.parse(
        await readFile(join(dir, 'session.json'), 'utf8')
    ) as FollowSessionInfo
    const runtime = new SpreadsheetRuntime()
    runtimes.push(runtime)
    // A log always begins with the workbook it started from.
    let wb: Workbook | undefined
    const craftStates = new Map<string, string>()
    for (const r of await records(dir)) {
        if (isFollowStep(r)) {
            if (wb === undefined) throw new Error(`step ${r.seq} before any reset`)
            const out = await replayStep(
                wb.client as unknown as FollowClient,
                r,
                info.author,
                (id, json) => void craftStates.set(id, json)
            )
            expect(out, JSON.stringify(out)).toEqual({ok: true})
        } else if (r.op === 'reset') {
            if (wb !== undefined) runtime.close(wb)
            wb = runtime.loadWorkbookFromBytes(await readFile(join(dir, r.base)), r.base)
        }
    }
    if (wb === undefined) throw new Error('the log has no reset')
    return {wb, info, craftStates}
}

/** Every part of a saved .xlsx, by name, in file order. */
function parts(xlsx: Uint8Array): Array<[string, Buffer]> {
    const b = Buffer.from(xlsx)
    const end = b.lastIndexOf(Buffer.from('PK\x05\x06', 'latin1'))
    if (end < 0) throw new Error('not a zip file')
    const out: Array<[string, Buffer]> = []
    let at = b.readUInt32LE(end + 16)
    for (let n = b.readUInt16LE(end + 10); n > 0; n--) {
        const method = b.readUInt16LE(at + 10)
        const size = b.readUInt32LE(at + 20)
        const nameLen = b.readUInt16LE(at + 28)
        const name = b.toString('utf8', at + 46, at + 46 + nameLen)
        const local = b.readUInt32LE(at + 42)
        const start =
            local + 30 + b.readUInt16LE(local + 26) + b.readUInt16LE(local + 28)
        const data = b.subarray(start, start + size)
        out.push([name, method === 0 ? data : inflateRawSync(data)])
        at += 46 + nameLen + b.readUInt16LE(at + 30) + b.readUInt16LE(at + 32)
    }
    return out
}

const ORIGIN = /<origin\b[^>]*?(?:\/>|>[\s\S]*?<\/origin>)/g
const HOST_DATA = 'logisheets/data.xml'

/** The parts of a saved .xlsx with the block origins taken out of the one
 *  part that holds them; everything else byte for byte. */
function withoutOrigins(xlsx: Uint8Array): Array<[string, string]> {
    return parts(xlsx).map(([name, data]) => [
        name,
        name === HOST_DATA
            ? data.toString('utf8').replace(ORIGIN, '')
            : data.toString('base64'),
    ])
}

/** The block origins a saved .xlsx holds, as written. */
function origins(xlsx: Uint8Array): string[] {
    const data = parts(xlsx).find(([name]) => name === HOST_DATA)?.[1]
    return data?.toString('utf8').match(ORIGIN) ?? []
}

async function historyEntries(client: unknown) {
    const h = (await (client as FollowClient).getHistory()) as {
        entries: Array<{step: {meta: {author?: string; label?: string; description?: string}}}>
        cursor: number
    }
    return h.entries.slice(0, h.cursor).map((e) => e.step.meta)
}

const SALES = {
    sheet: 'Sales',
    name: 'sales',
    position: {row: 0, col: 0},
    fields: [
        {name: 'region'},
        {name: 'q1', field_type: 'number'},
        {name: 'q2', field_type: 'number'},
        {name: 'total', field_type: 'number'},
    ],
    initial_rows: [{key: 'East', values: {q1: 10, q2: 12}}],
}

describe('follow mode', () => {
    it('is off unless asked for', () => {
        expect(followDirFromEnv({})).toBeUndefined()
        expect(followDirFromEnv({LOGISHEETS_MCP_FOLLOW: 'off'})).toBeUndefined()
        expect(followDirFromEnv({LOGISHEETS_MCP_FOLLOW: 'on'})).toBe(defaultFollowDir())
        expect(followDirFromEnv({LOGISHEETS_MCP_FOLLOW: '/x/y'})).toBe('/x/y')
    })

    it('cannot be combined with review mode', () => {
        expect(() => createServer({follow: '/tmp/x', review: true, log: () => {}})).toThrow(
            /cannot be combined/
        )
    })

    it('leaves nothing behind for a session that only reads', async () => {
        const root = await scratch()
        const {call} = await connect(root)
        await call('list_blocks')
        await call('describe_block', {name: 'nothing'}).catch(() => undefined)
        expect(await readdir(root)).toEqual([])
    })

    it('records the scratch cell a formula is evaluated in', async () => {
        // `eval_formula` computes in a hidden, non-undoable cell. That is a
        // write to the main line, so it is replayed — the follower must hold
        // what the agent holds. The engine keeps it in the history as a step
        // undo skips, so it is named like any other.
        const root = await scratch()
        const {call, session} = await connect(root)
        await call('eval_formula', {expr: '=1+2'})
        const dir = await sessionDir(root)
        const steps = (await records(dir)).filter(isFollowStep)
        expect(steps.map((s) => s.tool)).toEqual(['eval_formula'])
        const {wb} = await follow(dir)
        expect((await historyEntries(wb.client)).map((m) => m.label)).toEqual([
            'eval_formula',
        ])
        expect(Buffer.from(wb.save())).toEqual(Buffer.from(session.workbook.save()))
    })

    it('asks every write for its intent, and no read', async () => {
        const root = await scratch()
        const {client} = await connect(root, 'core')
        const {tools} = await client.listTools()
        const byName = new Map(tools.map((t) => [t.name, t]))
        expect(byName.get('create_block')?.inputSchema.required).toContain('intent')
        expect(byName.get('describe_block')?.inputSchema.properties).not.toHaveProperty(
            'intent'
        )
        expect(byName.get('save_workbook')?.inputSchema.properties).not.toHaveProperty(
            'intent'
        )
    })

    it('replays a working session into an identical workbook, one history step per call', async () => {
        const root = await scratch()
        const {call, failing, session} = await connect(root)

        await call('create_block', {...SALES, intent: 'Set up the sales table'})
        await call('add_block_rows', {
            block: 'sales',
            rows: [
                {key: 'West', values: {q1: 7, q2: 9}},
                {key: 'North', values: {q1: 3, q2: 4}},
            ],
            intent: 'Add the other regions',
        })
        await call('set_field_rule', {
            block: 'sales',
            field: 'total',
            value_formula: '=#FIELD("q1")+#FIELD("q2")',
            intent: 'Total each region',
        })
        await call('create_analysis_block', {source: 'sales', intent: 'Sum it up'})
        await call('set_block_cells', {
            changes: [{block: 'sales', row_key: 'West', field: 'q2', value: 11}],
            intent: 'Correct West Q2',
        })

        // A dry run writes to a temp branch and throws it away: nothing to
        // replay, and nothing may reach the log.
        const before = (await records(await sessionDir(root))).length
        await call('preview_changes', {
            changes: [{block: 'sales', row_key: 'East', field: 'q1', value: 99}],
        })
        expect((await records(await sessionDir(root))).length).toBe(before)

        // A refused write changes nothing and is not recorded either.
        await failing('add_block_rows', {
            block: 'no_such_block',
            rows: [{key: 'x'}],
            intent: 'This should fail',
        })
        expect((await records(await sessionDir(root))).length).toBe(before)

        const listed = await call<
            Array<{sheet_idx: number; blocks: Array<{block_id: number; name: string}>}>
        >('list_blocks')
        const group = listed.find((s) => s.blocks.some((b) => b.name === 'sales'))!
        await call('chart_from_block', {
            sheetIdx: group.sheet_idx,
            blockId: group.blocks.find((b) => b.name === 'sales')!.block_id,
            valueFields: ['q1', 'q2'],
            categoryField: 'region',
            chartType: 'col',
            title: 'By region',
            intent: 'Chart the quarters',
        })
        await call('set_cells', {
            sheetIdx: 0,
            cells: [{row: 0, col: 0, content: 'notes'}],
            intent: 'Leave a note',
        })
        // Undo and redo move the main line without a transaction.
        await call('undo', {intent: 'Take the note back'})
        await call('redo', {intent: 'Put it back after all'})
        await call('undo', {intent: 'No, drop it'})

        const dir = await sessionDir(root)
        const log = await records(dir)
        const steps = log.filter(isFollowStep)
        expect(steps.map((s) => s.tool)).toEqual([
            'create_block',
            'add_block_rows',
            'set_field_rule',
            'create_analysis_block',
            'set_block_cells',
            'chart_from_block',
            'set_cells',
            'undo',
            'redo',
            'undo',
        ])
        expect(steps[0]!.intent).toBe('Set up the sales table')
        // Every step that wrote carries a check; undo and redo cannot.
        for (const s of steps) {
            expect(s.check === undefined).toBe(['undo', 'redo'].includes(s.tool))
        }

        const {wb} = await follow(dir)
        const mine = wb.save()
        const agents = session.workbook.save()
        expect(withoutOrigins(mine)).toEqual(withoutOrigins(agents))
        // The agent's file says only that an AI made its blocks; the follower's
        // says which one, with what tool and why.
        expect(origins(agents)).toEqual(['<origin author="ai"/>', '<origin author="ai"/>'])
        const signed = origins(mine)
        expect(signed).toHaveLength(2)
        expect(signed[0]).toContain('author="ai:test-host" label="create_block"')
        expect(signed[0]).toContain('Set up the sales table')
        expect(signed[1]).toContain('author="ai:test-host" label="create_analysis_block"')

        // The follower's history is the agent's calls: one step each, signed
        // by the host and carrying the tool and the intent.
        const metas = await historyEntries(wb.client)
        expect(metas.map((m) => m.label)).toEqual([
            'create_block',
            'add_block_rows',
            'set_field_rule',
            'create_analysis_block',
            'set_block_cells',
            'chart_from_block',
        ])
        expect(metas[1]).toMatchObject({
            author: 'ai:test-host',
            description: 'Add the other regions',
        })
    })

    it('starts over from the opened file, which travels with the log', async () => {
        const root = await scratch()
        const files = await scratch()

        // A file made elsewhere, by a session that is not following.
        const maker = await connect(await scratch())
        await maker.call('create_block', {...SALES, intent: 'seed'})
        const path = join(files, 'seed.xlsx')
        await maker.call('save_workbook', {path})

        const {call, session} = await connect(root)
        await call('create_block', {
            ...SALES,
            name: 'scratch',
            sheet: 'Scratch',
            intent: 'Scratch work before opening the file',
        })
        await call('open_workbook', {path})
        await call('add_block_rows', {
            block: 'sales',
            rows: [{key: 'South', values: {q1: 1, q2: 2}}],
            intent: 'Add the south',
        })

        const dir = await sessionDir(root)
        const log = await records(dir)
        // The scratch workbook is logged as where the session began, before
        // its first step; the opened file is the second starting point.
        const resets = log.filter((r) => !isFollowStep(r) && r.op === 'reset')
        expect(resets.map((r) => (r as {base: string}).base)).toEqual([
            'base-1.xlsx',
            'base-2.xlsx',
        ])
        expect(log[0]).toMatchObject({op: 'reset', base: 'base-1.xlsx'})
        expect(await readFile(join(dir, 'base-2.xlsx'))).toEqual(await readFile(path))

        const {wb} = await follow(dir)
        expect(Buffer.from(wb.save())).toEqual(Buffer.from(session.workbook.save()))
        // History starts over with the file.
        expect((await historyEntries(wb.client)).map((m) => m.label)).toEqual([
            'add_block_rows',
        ])
    })

    it('notices when a follower no longer holds what the agent holds', async () => {
        const root = await scratch()
        const {call} = await connect(root)
        await call('create_block', {...SALES, intent: 'Set up'})
        await call('set_block_cells', {
            changes: [{block: 'sales', row_key: 'East', field: 'q1', value: 5}],
            intent: 'Fix East',
        })
        const dir = await sessionDir(root)
        const steps = (await records(dir)).filter(isFollowStep)

        // Tamper with the second step: the follower now writes 6 where the
        // agent wrote 5, and the check must catch it.
        const tampered = JSON.parse(
            JSON.stringify(steps[1]).replace('"input":"5"', '"input":"6"')
        ) as FollowStep
        expect(JSON.stringify(tampered)).not.toBe(JSON.stringify(steps[1]))

        const runtime = new SpreadsheetRuntime()
        runtimes.push(runtime)
        const wb = runtime.createWorkbook()
        const client = wb.client as unknown as FollowClient
        expect(await replayStep(client, steps[0]!, 'ai:x')).toEqual({ok: true})
        const out = await replayStep(client, tampered, 'ai:x')
        expect(out.ok).toBe(false)
    })

    it('writes the end of the session, and keeps reading complete lines only', async () => {
        const root = await scratch()
        const created = await connect(root)
        await created.call('create_block', {...SALES, intent: 'Set up'})
        await created.follow!.end('shutdown')
        const dir = await sessionDir(root)
        const log = await records(dir)
        expect(log.at(-1)).toMatchObject({op: 'end', reason: 'shutdown'})

        // A reader that polls mid-write sees half a line; it keeps it for
        // the next read instead of failing on it.
        const text = await readFile(join(dir, 'steps.jsonl'), 'utf8')
        const cut = parseFollowLog(text.slice(0, text.length - 5))
        expect(cut.records.length).toBe(log.length - 1)
        expect(cut.rest.length).toBeGreaterThan(0)

        // Nothing is written after the end.
        await created.call('add_block_rows', {
            block: 'sales',
            rows: [{key: 'X'}],
            intent: 'After the end',
        })
        expect(await records(dir)).toHaveLength(log.length)
    })
})
