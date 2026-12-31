/**
 * Installed crafts over MCP: the store reads what LogiSheets desktop
 * installed, `skills_use` puts a craft's tools on the list, and a craft tool
 * call is an ordinary tool call — it writes through the same client, so
 * follow mode records it, and its state reaches a follower.
 */

import {mkdir, mkdtemp, readFile, readdir, rm, writeFile} from 'node:fs/promises'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import {Client} from '@modelcontextprotocol/sdk/client/index.js'
import {InMemoryTransport} from '@modelcontextprotocol/sdk/inMemory.js'
import type {CallToolResult} from '@modelcontextprotocol/sdk/types.js'
import {SpreadsheetRuntime} from 'logisheets-runtime'
import {afterEach, describe, expect, it} from 'vitest'
import {craftsFromEnv, NodeCraftStore, preloadedCraftGuidance} from './crafts.js'
import {
    isFollowStep,
    parseFollowLog,
    replayStep,
    type FollowClient,
} from './follow-replay.js'
import {createServer, type CreateServerOptions} from './server.js'
import type {WorkbookSession} from './session.js'

const open: Array<{client: Client; session: WorkbookSession}> = []
const dirs: string[] = []

afterEach(async () => {
    for (const {client, session} of open.splice(0)) {
        await client.close()
        session.close()
    }
    for (const dir of dirs.splice(0)) await rm(dir, {recursive: true, force: true})
})

async function scratch(): Promise<string> {
    const dir = await mkdtemp(join(tmpdir(), 'logisheets-mcp-crafts-'))
    dirs.push(dir)
    return dir
}

const TOOLS_JS = `
export async function put(ctx, value) {
    await ctx.workbook.handleTransaction({
        transaction: {
            payloads: [{type: 'cellInput', value: {sheetIdx: 0, row: 0, col: 0, content: String(value)}}],
            undoable: true,
            temp: false,
        },
    })
    return {wrote: value}
}
export async function remember(ctx, note) {
    const before = ctx.craftState ? ctx.craftState.get() : undefined
    ctx.craftState && ctx.craftState.set(JSON.stringify({note}))
    return {before: before ?? null}
}
export async function probe(ctx) {
    return {db: ctx.dataConnections !== undefined}
}
`

const tool = (name: string, params: Record<string, object>, mutates: true | 'none') => ({
    name,
    description: `${name} things`,
    inputSchema: {type: 'object', properties: params, required: Object.keys(params)},
    paramOrder: Object.keys(params),
    entry: 'tools.js',
    export: name,
    mutates,
    confirmation: mutates === true ? 'always' : 'never',
})

/** Install a craft the way the desktop app lays one out. */
async function install(
    dir: string,
    craftId: string,
    extra: {requires?: string[]; noTools?: boolean} = {}
): Promise<void> {
    const root = join(dir, craftId)
    await mkdir(root, {recursive: true})
    await writeFile(join(root, 'tools.js'), TOOLS_JS)
    const manifest = {
        schemaVersion: 1,
        craftId,
        version: '1.0.0',
        label: `Craft ${craftId}`,
        ...(extra.requires ? {requires: extra.requires} : {}),
        ...(extra.noTools
            ? {}
            : {
                  skill: {description: `Use ${craftId} for demos`, guidance: 'Be kind.'},
                  tools: [
                      tool('put', {value: {type: 'number'}}, true),
                      tool('remember', {note: {type: 'string'}}, true),
                      tool('probe', {}, 'none'),
                  ],
              }),
    }
    await writeFile(
        join(root, 'record.json'),
        JSON.stringify({craftId, version: '1.0.0', manifest, installedAt: 0})
    )
}

async function connect(opts: CreateServerOptions) {
    const created = createServer({mode: 'core', log: () => {}, ...opts})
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
        return JSON.parse(text.split('\n').pop() ?? '') as T
    }
    const names = async () => (await client.listTools()).tools.map((t) => t.name)
    return {...created, client, call, names}
}

// SQLite comes with Node from 22.13.
const sqlite = await import('node:sqlite').catch(() => undefined)

describe('installed crafts', () => {
    it('are off unless asked for', async () => {
        expect(craftsFromEnv({})).toBeUndefined()
        expect(craftsFromEnv({LOGISHEETS_MCP_CRAFTS: 'on'})).toEqual([])
        expect(craftsFromEnv({LOGISHEETS_MCP_CRAFTS: 'a, b'})).toEqual(['a', 'b'])
        const {names} = await connect({})
        expect(await names()).not.toContain('skills_discover')
    })

    it('lists the crafts that have tools, and says what a craft needs that is missing', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        await install(dir, 'needs-db', {requires: ['dataConnections']})
        await install(dir, 'ui-only', {noTools: true})
        await mkdir(join(dir, '.staging-demo')) // an install in progress
        const store = new NodeCraftStore({dir})
        const listed = await store.list()
        expect(listed.map((c) => c.craftId)).toEqual(['demo', 'needs-db'])
        expect(listed[0]!.description).toBe('Use demo for demos')
        expect(listed[1]!.description).toMatch(/Needs dataConnections/)

        const withDb = new NodeCraftStore({dir, capabilities: new Set(['dataConnections'])})
        expect((await withDb.list())[1]!.description).toBe('Use needs-db for demos')
    })

    it('reads every desktop build\'s crafts, the first folder winning', async () => {
        // Each distribution is its own app with its own crafts folder.
        const base = await scratch()
        const zh = await scratch()
        await install(base, 'demo')
        await install(zh, 'demo', {requires: ['dataConnections']})
        await install(zh, 'zh-only')
        const store = new NodeCraftStore({dir: [base, zh]})
        expect((await store.list()).map((c) => c.craftId)).toEqual(['demo', 'zh-only'])
        expect((await store.get('demo'))?.requires).toBeUndefined()
        const mod = await store.load('zh-only', 'tools.js')
        expect(typeof mod.put).toBe('function')
    })

    it.skipIf(!sqlite)('gives a craft tool the user\'s connections to query', async () => {
        const dir = await scratch()
        const root = join(dir, 'db')
        await mkdir(root, {recursive: true})
        await writeFile(
            join(root, 'tools.js'),
            `export async function rows(ctx, sql) {
                const [c] = await ctx.dataConnections.list()
                return ctx.dataConnections.query(c.id, sql)
            }`
        )
        const manifest = {
            schemaVersion: 1, craftId: 'db', version: '1.0.0', label: 'DB',
            requires: ['dataConnections'],
            skill: {description: 'Query', guidance: ''},
            tools: [tool('rows', {sql: {type: 'string'}}, 'none')],
        }
        await writeFile(join(root, 'record.json'), JSON.stringify({craftId: 'db', version: '1.0.0', manifest, installedAt: 0}))
        const dbFile = join(dir, 'x.db')
        const db = new sqlite!.DatabaseSync(dbFile)
        db.exec("CREATE TABLE t (code TEXT, close REAL); INSERT INTO t VALUES ('600519', 1520.5)")
        db.close()
        const list = join(dir, 'data-connections.json')
        await writeFile(list, JSON.stringify({version: 1, connections: [
            {id: 'c', name: 'local', kind: 'sqlite', host: '', port: 0, database: dbFile, user: '', sslMode: 'disable', hasPassword: false},
        ]}))
        const {nodeDataConnections} = await import('./data-connections.js')
        const {call} = await connect({
            crafts: {store: new NodeCraftStore({dir, capabilities: new Set(['dataConnections'])}), preload: ['db']},
            dataConnections: nodeDataConnections({file: list}),
        })
        const r = await call<{rows: unknown[][]}>('db_rows', {sql: 'SELECT * FROM t'})
        expect(r.rows).toEqual([['600519', 1520.5]])
    })

    it('refuses ids and module paths that would leave the crafts directory', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        const store = new NodeCraftStore({dir})
        expect(await store.get('../demo')).toBeUndefined()
        await expect(store.load('demo', '../demo/tools.js')).rejects.toThrow(/invalid/)
        await expect(store.load('demo', '/etc/passwd')).rejects.toThrow(/invalid/)
        await expect(store.load('nope', 'tools.js')).rejects.toThrow(/not installed/)
    })

    it('loads a craft on request and runs its tools against the workbook', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        const {call, names, session} = await connect({crafts: {store: new NodeCraftStore({dir})}})

        expect(await names()).toEqual(expect.arrayContaining(['skills_discover', 'skills_use']))
        expect(await names()).not.toContain('demo_put')

        const found = await call<Array<{craftId: string}>>('skills_discover')
        expect(found.map((c) => c.craftId)).toEqual(['demo'])
        const used = await call<{tools: string[]; guidance: string}>('skills_use', {
            craftId: 'demo',
        })
        expect(used.guidance).toBe('Be kind.')
        expect(await names()).toEqual(
            expect.arrayContaining(['demo_put', 'demo_remember', 'demo_probe'])
        )
        // Loading twice is harmless.
        await call('skills_use', {craftId: 'demo'})

        expect(await call('demo_put', {value: 42})).toEqual({wrote: 42})
        const v = (await session.client.getValue({sheetIdx: 0, row: 0, col: 0})) as unknown
        expect(JSON.stringify(v)).toContain('42')

        // State is kept per craft for the open workbook.
        expect(await call('demo_remember', {note: 'a'})).toEqual({before: null})
        expect(await call('demo_remember', {note: 'b'})).toEqual({
            before: JSON.stringify({note: 'a'}),
        })
        await call('open_workbook')
        expect(await call('demo_remember', {note: 'c'})).toEqual({before: null})

        // No connections were given to this server.
        expect(await call('demo_probe')).toEqual({db: false})
    })

    it('names every tool the way it is listed, in descriptions and answers', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        const {call, client} = await connect({crafts: {store: new NodeCraftStore({dir})}})
        const listed = (await client.listTools()).tools
        const text = JSON.stringify(listed.filter((t) => t.name.startsWith('skills_')))
        expect(text).toContain('skills_use')
        expect(text).toContain('skills_discover')
        expect(text).not.toMatch(/skills__/)
        const used = await call<{tools: string[]}>('skills_use', {craftId: 'demo'})
        const now = (await client.listTools()).tools.map((t) => t.name)
        expect(used.tools).toEqual(['demo_put', 'demo_remember', 'demo_probe'])
        for (const t of used.tools) expect(now).toContain(t)
    })

    it('tells the agent the preloaded crafts\' guidance in its instructions', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        await install(dir, 'bare', {noTools: true})
        const store = new NodeCraftStore({dir})
        const guidance = await preloadedCraftGuidance(store, ['demo', 'bare', 'missing'])
        expect(guidance).toContain('Be kind.')
        expect(guidance).toContain('Craft demo')
        expect(guidance).not.toContain('bare')
        expect(await preloadedCraftGuidance(store, ['bare'])).toBeUndefined()
        expect(await preloadedCraftGuidance(store, 'all')).toBe(guidance)

        const {client} = await connect({crafts: {store, preload: ['demo'], ...(guidance ? {guidance} : {})}})
        const instructions = client.getInstructions() ?? ''
        expect(instructions).toContain('A real, Excel-compatible spreadsheet engine')
        expect(instructions).toContain('Be kind.')
    })

    it('loads the crafts asked for at start before the first listing', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        const {names} = await connect({
            crafts: {store: new NodeCraftStore({dir}), preload: ['demo', 'missing']},
        })
        expect(await names()).toContain('demo_put')
    })

    it('reads craft state from the opened file and saves it back, keeping the rest of the host data', async () => {
        const dir = await scratch()
        const files = await scratch()
        await install(dir, 'demo')
        // A file as LogiSheets saves it: the host envelope in AppData.
        const runtime = new SpreadsheetRuntime()
        const made = runtime.createWorkbook()
        const input = join(files, 'in.xlsx')
        await writeFile(
            input,
            made.save(
                JSON.stringify({
                    version: 1,
                    blockManager: '{"colours":1}',
                    craftInteractions: {radio: [1]},
                    craftStates: {demo: '{"note":"from the app"}', other: '{"kept":true}'},
                })
            )
        )

        const {call} = await connect({crafts: {store: new NodeCraftStore({dir}), preload: ['demo']}})
        await call('open_workbook', {path: input})
        expect(await call('demo_remember', {note: 'from the agent'})).toEqual({
            before: '{"note":"from the app"}',
        })
        const output = join(files, 'out.xlsx')
        await call('save_workbook', {path: output})

        const back = runtime.loadWorkbookFromBytes(await readFile(output), 'out.xlsx')
        const entries = (await back.client.getAppData()) as Array<{name: string; data: string}>
        expect(entries).toHaveLength(1)
        expect(JSON.parse(entries[0]!.data)).toEqual({
            version: 1,
            blockManager: '{"colours":1}',
            craftInteractions: {radio: [1]},
            craftStates: {
                demo: JSON.stringify({note: 'from the agent'}),
                other: '{"kept":true}',
            },
        })
        runtime.closeAll()
    })

    it('loads every craft in the folder when asked for all', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        await install(dir, 'other')
        const {names} = await connect({
            crafts: {store: new NodeCraftStore({dir}), preload: 'all'},
        })
        expect(await names()).toEqual(expect.arrayContaining(['demo_put', 'other_put']))
    })

    it('hands the server’s data connections to craft tools', async () => {
        const dir = await scratch()
        await install(dir, 'demo')
        const {call} = await connect({
            crafts: {store: new NodeCraftStore({dir}), preload: ['demo']},
            dataConnections: {
                list: async () => [],
                test: async () => ({ok: true}),
                query: async () => ({columns: [], rows: [], truncated: false}),
            },
        })
        expect(await call('demo_probe')).toEqual({db: true})
    })

    it('is followed like any other tool, craft state included', async () => {
        const dir = await scratch()
        const followDir = await scratch()
        await install(dir, 'demo')
        const {call, session} = await connect({
            follow: followDir,
            crafts: {store: new NodeCraftStore({dir}), preload: ['demo']},
        })
        await call('demo_put', {value: 7, intent: 'Write a seven'})
        await call('demo_remember', {note: 'hi', intent: 'Note it'})

        const [sessionDir] = await readdir(followDir)
        const {records} = parseFollowLog(
            await readFile(join(followDir, sessionDir!, 'steps.jsonl'), 'utf8')
        )
        const steps = records.filter(isFollowStep)
        expect(steps.map((s) => [s.tool, s.intent])).toEqual([
            ['demo_put', 'Write a seven'],
            ['demo_remember', 'Note it'],
        ])

        const runtime = new SpreadsheetRuntime()
        const wb = runtime.createWorkbook()
        const states = new Map<string, string>()
        for (const s of steps) {
            expect(
                await replayStep(wb.client as unknown as FollowClient, s, 'ai:x', (id, json) =>
                    void states.set(id, json)
                )
            ).toEqual({ok: true})
        }
        expect(states.get('demo')).toBe(JSON.stringify({note: 'hi'}))
        expect(Buffer.from(wb.save())).toEqual(Buffer.from(session.workbook.save()))
        runtime.closeAll()
    })
})
