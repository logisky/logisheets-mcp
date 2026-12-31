/**
 * The claim this server makes, tested: an agent can build structured memory,
 * offload the arithmetic to a real engine, read the results back, and hand a
 * human a real .xlsx.
 *
 * These tests drive the tools the way an agent does — by MCP name, with JSON
 * arguments — so they exercise the same path a host does, minus the transport.
 */

import {mkdtemp, rm, readFile, copyFile} from 'node:fs/promises'
import {tmpdir} from 'node:os'
import {inflateRawSync} from 'node:zlib'
import {fileURLToPath} from 'node:url'
import {join, resolve, dirname} from 'node:path'
import {Client} from '@modelcontextprotocol/sdk/client/index.js'
import {InMemoryTransport} from '@modelcontextprotocol/sdk/inMemory.js'
import type {CallToolResult} from '@modelcontextprotocol/sdk/types.js'
import {afterEach, beforeEach, describe, expect, it} from 'vitest'
import type {Tool, ToolContext} from 'logisheets-logician'
import {createServer} from './server.js'
import {WorkbookSession} from './session.js'

/** Call a tool by its MCP name, as the CallTool handler would. */
function makeCaller(session: WorkbookSession, tools: Map<string, Tool>) {
    const ctx: ToolContext = {
        workbook: session.client,
        signal: new AbortController().signal,
        confirm: async () => true,
        log: () => {},
    }
    return async function call<T = unknown>(
        name: string,
        args: Record<string, unknown> = {}
    ): Promise<T> {
        const tool = tools.get(name)
        if (tool === undefined) throw new Error(`no such tool: ${name}`)
        // ctx.workbook is read per call: `open_workbook` swaps the active
        // workbook, so a context captured once must not pin the old client.
        const result = await tool.handler(args, {
            ...ctx,
            workbook: session.client,
        })
        return result.data as T
    }
}

/** Every part of an .xlsx whose name starts with `prefix`, as name -> text. An
 *  .xlsx is a zip; reading the bytes is the only way to check what another
 *  spreadsheet would see. */
function xlsxParts(buf: Buffer, prefix: string): Map<string, string> {
    let i = 0
    const out = new Map<string, string>()
    while (i + 30 <= buf.length && buf.readUInt32LE(i) === 0x04034b50) {
        const method = buf.readUInt16LE(i + 8)
        const size = buf.readUInt32LE(i + 18)
        const nameLen = buf.readUInt16LE(i + 26)
        const extraLen = buf.readUInt16LE(i + 28)
        const name = buf.subarray(i + 30, i + 30 + nameLen).toString('utf8')
        const start = i + 30 + nameLen + extraLen
        const data = buf.subarray(start, start + size)
        // Skip the zip's directory entries (`xl/charts/`), which carry no
        // content and would otherwise be counted as parts.
        if (name.startsWith(prefix) && !name.endsWith('/')) {
            out.set(
                name,
                (method === 0 ? data : inflateRawSync(data)).toString('utf8')
            )
        }
        i = start + size
    }
    return out
}

/** Every worksheet part, concatenated. */
function worksheetXml(buf: Buffer): string {
    return [...xlsxParts(buf, 'xl/worksheets/sheet').values()].join('')
}

describe('logisheets-mcp agent loop', () => {
    let session: WorkbookSession
    let call: ReturnType<typeof makeCaller>
    let dir: string

    beforeEach(async () => {
        const created = createServer({mode: 'core'})
        session = created.session
        call = makeCaller(session, created.tools)
        dir = await mkdtemp(join(tmpdir(), 'logisheets-mcp-'))
    })

    afterEach(async () => {
        session.close()
        await rm(dir, {recursive: true, force: true})
    })

    /**
     * Reordering rows is presentation-only, and that is exactly the claim
     * worth pinning: after any move, every computed value must be untouched,
     * because formulas address rows by key rather than by position.
     *
     * The arithmetic is the risk. `MoveBlockLine`'s `to` is the index the row
     * lands on AFTER it has been lifted out, so anchors below the moved row
     * have already shifted up by one. Off by one here misplaces the row
     * silently, so every (row, destination) pair is checked against an
     * independent model of the resulting order.
     */
    it('moves a block row to any keyed destination without disturbing values', async () => {
        // Literal keys, so indexing stays a `number` under
        // noUncheckedIndexedAccess rather than `number | undefined`.
        const AMT = {a: 10, b: 20, c: 30, d: 40, e: 100} as const
        const KEYS = Object.keys(AMT) as Array<keyof typeof AMT>

        const build = async () => {
            await call('open_workbook')
            await call('create_block', {
                sheet: 'S',
                name: 't',
                position: {row: 0, col: 0},
                fields: [
                    {name: 'k'},
                    {name: 'amt', field_type: 'number'},
                    {name: 'share', field_type: 'number'},
                ],
                initial_rows: KEYS.map((k) => ({key: k, values: {amt: AMT[k]}})),
            })
            // Every row divides by the row keyed "e" — a same-block keyed ref,
            // which is what must survive the reorder.
            await call('set_field_rule', {
                block: 't',
                field: 'share',
                value_formula: '=#FIELD("amt")/#FIELD("amt","e")',
            })
        }
        const readBack = async () => {
            const d = await call<{
                rows: Array<{key: string; values: Record<string, unknown>}>
            }>('describe_block', {name: 't', include_rows: true})
            return {
                order: d.rows.map((r) => r.key),
                share: Object.fromEntries(
                    d.rows.map((r) => [r.key, r.values.share as number])
                ),
            }
        }
        /** Independent model of where the row should end up. */
        const expected = (
            key: (typeof KEYS)[number],
            anchor: {after?: string; before?: string}
        ): string[] => {
            const o: string[] = KEYS.filter((k) => k !== key)
            if (anchor.after !== undefined)
                o.splice(o.indexOf(anchor.after) + 1, 0, key)
            else if (anchor.before !== undefined)
                o.splice(o.indexOf(anchor.before), 0, key)
            else o.push(key)
            return o
        }

        for (const key of KEYS) {
            const destinations: Array<[Record<string, string>, string[]]> = [
                [{}, expected(key, {})],
            ]
            for (const other of KEYS.filter((k) => k !== key)) {
                destinations.push([
                    {after_key: other},
                    expected(key, {after: other}),
                ])
                destinations.push([
                    {before_key: other},
                    expected(key, {before: other}),
                ])
            }
            for (const [args, want] of destinations) {
                await build()
                await call('move_block_row', {block: 't', key, ...args})
                const {order, share} = await readBack()
                expect(order, `move ${key} ${JSON.stringify(args)}`).toEqual(want)
                for (const k of KEYS) {
                    expect(share[k], `share of ${k} after moving ${key}`).toBeCloseTo(
                        AMT[k] / AMT.e,
                        9
                    )
                }
            }
        }
    })

    it('refuses a move it cannot place, and no-ops one already in place', async () => {
        await call('open_workbook')
        await call('create_block', {
            sheet: 'S',
            name: 't',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: ['a', 'b', 'c'].map((k, i) => ({
                key: k,
                values: {v: i},
            })),
        })
        await expect(
            call('move_block_row', {block: 't', key: 'a', after_key: 'a'})
        ).rejects.toThrow(/relative to itself/)
        await expect(
            call('move_block_row', {
                block: 't',
                key: 'a',
                after_key: 'b',
                before_key: 'c',
            })
        ).rejects.toThrow(/not both/)
        await expect(
            call('move_block_row', {block: 't', key: 'nope', after_key: 'b'})
        ).rejects.toThrow(/not a row key/)
        // Already there: accepted, order untouched.
        const r = await call<{order: string[]}>('move_block_row', {
            block: 't',
            key: 'a',
            before_key: 'b',
        })
        expect(r.order).toEqual(['a', 'b', 'c'])
    })

    /**
     * Adopting a table should not require measuring it first. The region is
     * still pointed at, but which row holds the titles and which column
     * identifies a row are read out of the data — and reported back, because an
     * inference the caller cannot see is one they cannot correct.
     */
    it('infers the header row and the row key when adopting a table', async () => {
        const seed = async (rows: unknown[][], withHeader: boolean) => {
            await call('open_workbook')
            const cells: Array<{row: number; col: number; content: string}> = []
            if (withHeader) {
                ;['tag', 'city', 'amt'].forEach((h, col) =>
                    cells.push({row: 0, col, content: h})
                )
            }
            rows.forEach((r, i) =>
                r.forEach((v, col) =>
                    cells.push({
                        row: i + (withHeader ? 1 : 0),
                        col,
                        content: String(v),
                    })
                )
            )
            await call('set_cells', {sheetIdx: 0, cells})
        }
        type Adopted = {
            fields: string[]
            key_field: string
            header_row: number | null
        }
        const adopt = (name: string, extra: Record<string, unknown> = {}) =>
            call<Adopted>('convert_to_block', {
                sheet: 'Sheet1',
                name,
                position: {row: 1, col: 0},
                row_count: 3,
                col_count: 3,
                ...extra,
            })

        // Titles above numeric-bearing data: both the header and the key follow.
        await seed(
            [
                ['x', 'Beijing', 1],
                ['y', 'Shanghai', 2],
                ['z', 'Guangzhou', 3],
            ],
            true
        )
        let r = await adopt('t1')
        expect(r.header_row).toBe(0)
        expect(r.fields).toEqual(['tag', 'city', 'amt'])
        expect(r.key_field).toBe('tag')

        // A first column that repeats cannot address every row, so the key moves
        // on. BLOCKREF would resolve both 'x' rows to the first match.
        await seed(
            [
                ['x', 'Beijing', 1],
                ['x', 'Shanghai', 2],
                ['y', 'Guangzhou', 3],
            ],
            true
        )
        r = await adopt('t2')
        expect(r.key_field).toBe('city')

        // Stated wins, and a name that is not a field is refused rather than
        // silently ignored.
        await seed(
            [
                ['x', 'Beijing', 1],
                ['y', 'Shanghai', 2],
                ['z', 'Guangzhou', 3],
            ],
            true
        )
        r = await adopt('t3', {key_field: 'city'})
        expect(r.key_field).toBe('city')
        await seed(
            [
                ['x', 'Beijing', 1],
                ['y', 'Shanghai', 2],
                ['z', 'Guangzhou', 3],
            ],
            true
        )
        await expect(adopt('t4', {key_field: 'nope'})).rejects.toThrow(
            /not one of the fields/
        )

        // Every column repeating: there is no key in the data, so it says so
        // rather than pretending the first column will do.
        await seed(
            [
                ['x', 'Beijing', 1],
                ['x', 'Beijing', 1],
                ['x', 'Beijing', 1],
            ],
            true
        )
        r = await adopt('t5')
        expect(r.key_field).toBe('tag')

        // And the case that must NOT be guessed: all-text data under all-text
        // titles is genuinely ambiguous, so the fields are generated and the
        // caller is told what to pass.
        await seed(
            [
                ['x', 'Beijing', 'north'],
                ['y', 'Shanghai', 'east'],
                ['z', 'Guangzhou', 'south'],
            ],
            true
        )
        r = await adopt('t6')
        expect(r.header_row).toBeNull()
        expect(r.fields).toEqual(['field_1', 'field_2', 'field_3'])
    })

    it('exposes a small core surface with clean, unique names', () => {
        const {tools} = createServer({mode: 'core'})
        // The review tools are listed only while a review is open.
        const names = [...tools.entries()]
            .filter(([, t]) => t.namespace !== 'review')
            .map(([name]) => name)
        expect(names).toHaveLength(32)
        expect(new Set(names).size).toBe(names.length)
        // No namespace prefixes leaked into the model-facing names.
        expect(names.filter((n) => n.includes('__'))).toEqual([])
        // The loop from the design doc is all present.
        for (const n of [
            'open_workbook',
            'list_blocks',
            'create_block',
            'add_block_rows',
            'set_block_cells',
            'eval_formula',
            'describe_block',
            'save_workbook',
            'chart_from_block',
            'create_pivot',
            'list_names',
        ]) {
            expect(names).toContain(n)
        }
        // Reading a workbook's defined names is orientation; creating them is
        // reaching past blocks for a coordinate range with a label on it, so
        // those three stay behind the flag.
        for (const n of ['define_name', 'rename_name', 'delete_name']) {
            expect(names).not.toContain(n)
        }
        // Chart tools keep their namespace prefix: logician names them `list`,
        // `insert`, `update` and `delete` inside it, and bare, they would sit
        // next to `list_blocks`, `insert_rows` and `delete_rows` — which is
        // the ambiguity the flat namespace is supposed to avoid.
        for (const n of ['list', 'insert', 'update', 'delete', 'from_block']) {
            expect(names).not.toContain(n)
        }
    })

    it('opts into the full surface without losing the core', () => {
        const core = createServer({mode: 'core'}).tools
        const full = createServer({mode: 'full'}).tools
        expect(full.size).toBeGreaterThan(core.size)
        for (const name of core.keys()) expect(full.has(name)).toBe(true)
        // Browser-only tools stay out of `full` too.
        expect(full.has('register_radio_group')).toBe(false)
        expect(full.has('get_active_selection')).toBe(false)
        // …but the genuinely useful extras are in.
        expect(full.has('undo')).toBe(true)
        expect(full.has('list_violations')).toBe(true)
        expect(full.has('chart_suggest')).toBe(true)
    })

    it('does not hallucinate arithmetic: the engine computes it', async () => {
        // 8 * 7.5 + 100 — the kind of thing an agent gets wrong on its own.
        const v = await call<{type: string; value: unknown}>('eval_formula', {
            expr: '=8*7.5+100',
        })
        expect(v).toEqual({type: 'number', value: 160})

        // Precedence, which is where hand-arithmetic really breaks down.
        expect(await call('eval_formula', {expr: '10/2*5'})).toEqual({
            type: 'number',
            value: 25,
        })
    })

    it('builds structured memory and addresses it by (block, key, field)', async () => {
        await call('create_block', {
            sheet: 'Model',
            name: 'revenue',
            position: {row: 0, col: 0},
            fields: [
                {name: 'year'},
                {name: 'units', field_type: 'number'},
                {name: 'price', field_type: 'number'},
            ],
            initial_rows: [{key: '2024', values: {units: 100, price: 9.5}}],
        })

        await call('add_block_rows', {
            block: 'revenue',
            rows: [
                {key: '2025', values: {units: 140, price: 10}},
                {key: '2026', values: {units: 180, price: 11}},
            ],
        })

        // A formula written by semantic address — no A1 anywhere.
        await call('set_block_cells', {
            changes: [
                {
                    block: 'revenue',
                    row_key: '2025',
                    field: 'price',
                    value: '=10.5',
                },
            ],
        })

        const described = await call<{
            keys: string[]
            fields: Array<{name: string}>
            rows?: Array<{key: string; values: Record<string, unknown>}>
        }>('describe_block', {name: 'revenue', include_rows: true})

        expect(described.keys).toEqual(['2024', '2025', '2026'])
        expect(described.fields.map((f) => f.name)).toEqual([
            'year',
            'units',
            'price',
        ])
        const byKey = new Map(described.rows?.map((r) => [r.key, r.values]))
        expect(byKey.get('2024')?.units).toBe(100)
        expect(byKey.get('2025')?.price).toBe(10.5)
        expect(byKey.get('2026')?.units).toBe(180)
    })

    it('keeps semantic addresses stable across an edit that shifts rows', async () => {
        // The differentiator: an agent's own edits must not break its memory.
        await call('create_block', {
            sheet: 'Model',
            name: 'costs',
            position: {row: 0, col: 0},
            fields: [{name: 'item'}, {name: 'amount', field_type: 'number'}],
            initial_rows: [{key: 'rent', values: {amount: 1000}}],
        })
        await call('add_block_rows', {
            block: 'costs',
            rows: [{key: 'salary', values: {amount: 5000}}],
        })

        // Insert raw sheet rows above the block, moving every cell down.
        // create_block auto-created 'Model' as the second sheet -> sheetIdx 1.
        const {tools} = createServer({mode: 'full', session})
        const fullCall = makeCaller(session, tools)
        await fullCall('insert_rows', {sheetIdx: 1, start: 0, count: 3})

        // The same (block, key, field) address still resolves, unchanged.
        const after = await call<{
            rows?: Array<{key: string; values: Record<string, unknown>}>
        }>('describe_block', {name: 'costs', include_rows: true})
        const byKey = new Map(after.rows?.map((r) => [r.key, r.values]))
        expect(byKey.get('rent')?.amount).toBe(1000)
        expect(byKey.get('salary')?.amount).toBe(5000)
    })

    it('orients on an empty session without an explicit open', async () => {
        // No open_workbook call: the scratchpad exists on first touch.
        const groups = await call<
            Array<{sheet_name: string; blocks: unknown[]}>
        >('list_blocks')
        expect(groups.length).toBeGreaterThan(0)
        expect(groups[0]?.blocks).toEqual([])
    })

    it('hands back a real .xlsx that reopens with its formulas alive', async () => {
        await call('create_block', {
            sheet: 'Model',
            name: 'orders',
            position: {row: 0, col: 0},
            fields: [
                {name: 'id'},
                {name: 'qty', field_type: 'number'},
                {name: 'unit', field_type: 'number'},
            ],
            initial_rows: [{key: 'A-1', values: {qty: 4, unit: 2.5}}],
        })

        // A live formula, not a precomputed constant. Raw cells are addressed
        // by zero-based (sheetIdx, row, col); Sheet1 (idx 0) has no block, so
        // this range is entirely ordinary cells.
        await call('set_cells', {
            sheetIdx: 0,
            cells: [
                {row: 0, col: 0, content: '10'},
                {row: 1, col: 0, content: '20'},
                {row: 2, col: 0, content: '=SUM(A1:A2)'},
            ],
        })

        const out = join(dir, 'model.xlsx')
        const saved = await call<{path: string; bytes: number}>(
            'save_workbook',
            {path: out}
        )
        expect(saved.path).toBe(out)
        expect(saved.bytes).toBeGreaterThan(0)

        // It is a real zip container, i.e. something Excel will open.
        const bytes = await readFile(out)
        expect([...bytes.subarray(0, 4)]).toEqual([0x50, 0x4b, 0x03, 0x04])

        // And LogiSheets can reopen what it wrote — block structure intact.
        const reopened = await call<{sheets: string[]}>('open_workbook', {
            path: out,
        })
        expect(reopened.sheets).toContain('Model')
        const blocks = await call<
            Array<{sheet_name: string; blocks: Array<{name: string}>}>
        >('list_blocks')
        const names = blocks.flatMap((g) => g.blocks.map((b) => b.name))
        expect(names).toContain('orders')

        // The formula is still a formula — not baked down to 30 — so the human
        // can change an input in Excel and watch it recalculate.
        const cells = await call<{
            cells: Array<{ref: string; value: unknown; formula?: string}>
        }>('get_cells', {
            sheetIdx: 0,
            startRow: 0,
            startCol: 0,
            endRow: 2,
            endCol: 0,
        })
        const a3 = cells.cells.find((c) => c.ref === 'A3')
        expect(a3?.value).toBe(30)
        expect(a3?.formula).toContain('SUM')
    })

    it('keeps a field rule alive across save and reload', async () => {
        // A field rule is a TEMPLATE, not a one-off write: every row, including
        // rows added later, is computed from it. So the template itself has to
        // survive the file, or the workbook silently stops being live — values
        // still sitting there, new rows coming back blank.
        //
        // It regressed exactly that way: the engine wrote the template into an
        // XML attribute without escaping it, and `#FIELD("units")` — the
        // documented syntax, always quoted — terminated the attribute at its
        // first quote. It reloaded as `#FIELD(` and computed nothing.
        const rule = '=#FIELD("units")*#FIELD("price")'
        await call('create_block', {
            sheet: 'Model',
            name: 'revenue',
            position: {row: 0, col: 0},
            fields: [
                {name: 'year'},
                {name: 'units', field_type: 'number'},
                {name: 'price', field_type: 'number'},
                {name: 'total', field_type: 'number'},
            ],
            initial_rows: [{key: '2024', values: {units: 100, price: 9.5}}],
        })
        await call('set_field_rule', {
            block: 'revenue',
            field: 'total',
            value_formula: rule,
        })

        const out = join(dir, 'rule.xlsx')
        await call('save_workbook', {path: out})
        await call('open_workbook', {path: out})

        type Described = {
            fields: Array<{name: string; value_formula?: string | null}>
            rows?: Array<{key: string; values: Record<string, unknown>}>
        }

        // The template came back intact, quotes and all.
        const after = await call<Described>('describe_block', {
            name: 'revenue',
            include_rows: true,
        })
        const total = after.fields.find((f) => f.name === 'total')
        expect(total?.value_formula).toBe('#FIELD("units")*#FIELD("price")')

        // The proof that matters: a row added AFTER the reload still computes.
        await call('add_block_rows', {
            block: 'revenue',
            rows: [{key: '2025', values: {units: 200, price: 12}}],
        })
        const grown = await call<Described>('describe_block', {
            name: 'revenue',
            include_rows: true,
        })
        const byKey = new Map(grown.rows?.map((r) => [r.key, r.values]))
        expect(byKey.get('2024')?.total).toBe(950)
        expect(byKey.get('2025')?.total).toBe(2400)
    })

    it("works on a file the user brought without destroying it", async () => {
        // The scenario the product is sold on: open the human's real .xlsx, add
        // something, hand it back. A file a user brings has NO blocks, which is
        // exactly why this went wrong — `list_blocks` derived its suggested
        // position from blocks alone, so it said row 0, and `create_block`
        // silently overwrote the first row the agent was told to build on.
        // A real Excel-produced workbook, vendored from the LogiSheets test
        // corpus. It lives in this repo on purpose: reaching into a sibling
        // checkout made the suite pass only where the engine source happened
        // to be, so the publish workflow — which installs the engine from npm
        // — could not run it.
        const src = resolve(
            dirname(fileURLToPath(import.meta.url)),
            '..',
            'tests',
            'fixtures',
            'user-workbook.xlsx'
        )
        const work = join(dir, 'brought-by-user.xlsx')
        await copyFile(src, work)

        await call('open_workbook', {path: work})
        type Grid = {cells: Array<{ref: string; value: unknown}>}
        const before = await call<Grid>('get_cells', {
            sheetIdx: 0,
            startRow: 0,
            startCol: 0,
            endRow: 25,
            endCol: 5,
        })
        expect(before.cells.length).toBeGreaterThan(0)

        // The suggested position must clear the content, not just the blocks.
        const groups = await call<
            Array<{next_block_start: {row: number; col: number}}>
        >('list_blocks')
        const hint = groups[0]?.next_block_start
        expect(hint).toBeDefined()
        expect(hint!.row).toBeGreaterThan(0)

        // And landing on the data is refused however the agent got there.
        await expect(
            call('create_block', {
                sheet: 'Control',
                name: 'onto_data',
                position: {row: 0, col: 0},
                fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
                initial_rows: [{key: 'r1', values: {v: 1}}],
            })
        ).rejects.toThrow(/already hold data/)

        await call('create_block', {
            sheet: 'Control',
            name: 'analysis',
            position: hint,
            fields: [
                {name: 'metric'},
                {name: 'units', field_type: 'number'},
                {name: 'price', field_type: 'number'},
                {name: 'total', field_type: 'number'},
            ],
            initial_rows: [{key: 'q1', values: {units: 10, price: 2.5}}],
        })
        await call('set_field_rule', {
            block: 'analysis',
            field: 'total',
            value_formula: '=#FIELD("units")*#FIELD("price")',
        })

        await call('save_workbook', {path: work})
        await call('open_workbook', {path: work})

        // Their content came back exactly as it went in.
        const after = await call<Grid>('get_cells', {
            sheetIdx: 0,
            startRow: 0,
            startCol: 0,
            endRow: 25,
            endCol: 5,
        })
        expect(after.cells).toEqual(before.cells)

        // And the work the agent added computed and survived.
        const described = await call<{
            rows?: Array<{key: string; values: Record<string, unknown>}>
        }>('describe_block', {name: 'analysis', include_rows: true})
        expect(described.rows?.[0]?.values.total).toBe(25)
    })

    it('refuses duplicates that would break semantic addressing', async () => {
        // `(block, row_key, field)` IS the addressing scheme, so a duplicate at
        // any level makes some cell unreachable — and makes aggregates wrong
        // rather than merely odd. With two rows keyed "a", BLOCKREFS resolved
        // the first one twice and skipped the other: a block holding 1, 2 and
        // 99 summed to 4. Nothing complained.
        await call('create_block', {
            sheet: 'S',
            name: 'ledger',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [
                {key: 'a', values: {v: 1}},
                {key: 'b', values: {v: 2}},
            ],
        })

        // A second block under the same ref name would make every BLOCKREF to
        // it ambiguous, which surfaces as #VALUE! at evaluation time.
        await expect(
            call('create_block', {
                sheet: 'S',
                name: 'ledger',
                position: {row: 20, col: 0},
                fields: [{name: 'k'}, {name: 'v'}],
                initial_rows: [{key: 'x'}],
            })
        ).rejects.toThrow(/already exists/)

        await expect(
            call('create_block', {
                sheet: 'S',
                name: 'dup_fields',
                position: {row: 30, col: 0},
                fields: [{name: 'k'}, {name: 'v'}, {name: 'v'}],
                initial_rows: [{key: 'x'}],
            })
        ).rejects.toThrow(/field name/)

        await expect(
            call('create_block', {
                sheet: 'S',
                name: 'dup_keys',
                position: {row: 40, col: 0},
                fields: [{name: 'k'}, {name: 'v'}],
                initial_rows: [{key: 's'}, {key: 's'}],
            })
        ).rejects.toThrow(/row key/)

        // Appending a key the block already has, and repeating one in a batch.
        await expect(
            call('add_block_rows', {
                block: 'ledger',
                rows: [{key: 'a', values: {v: 99}}],
            })
        ).rejects.toThrow(/already has the row key/)
        await expect(
            call('add_block_rows', {
                block: 'ledger',
                rows: [{key: 'z'}, {key: 'z'}],
            })
        ).rejects.toThrow(/repeat the key/)

        // A genuinely new key still appends, and the total is the real total.
        await call('add_block_rows', {
            block: 'ledger',
            rows: [{key: 'c', values: {v: 3}}],
        })
        const total = await call<{value: unknown}>('eval_formula', {
            expr: '=SUM(BLOCKREFS("ledger","*","v"))',
        })
        expect(total.value).toBe(6)
    })

    it('can save block formulas as coordinates for Excel', async () => {
        // BLOCKREF is a LogiSheets function. Excel shows the saved numbers but
        // turns those cells into #NAME? the moment it recalculates, so a file
        // meant for Excel needs the coordinates instead. Both forms matter: the
        // named one is readable and reopens here intact, so neither is "the"
        // default for every purpose — the caller chooses.
        await call('create_block', {
            sheet: 'S',
            name: 't',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [
                {key: 'r1', values: {v: 10}},
                {key: 'r2', values: {v: 20}},
            ],
        })
        await call('set_cells', {
            sheetIdx: 0,
            cells: [
                {row: 5, col: 0, content: '=BLOCKREF("t","r2","v")'},
                {row: 5, col: 1, content: '=SUM(BLOCKREFS("t","*","v"))'},
            ],
        })

        const named = join(dir, 'named.xlsx')
        const excel = join(dir, 'excel.xlsx')
        await call('save_workbook', {path: named})
        await call('save_workbook', {path: excel, resolve_block_refs: true})

        const formulasIn = async (file: string): Promise<string[]> => {
            const xml = worksheetXml(await readFile(file))
            return [...xml.matchAll(/<f>(.*?)<\/f>/g)].map((m) =>
                (m[1] ?? '').replaceAll('&quot;', '"')
            )
        }

        // Default keeps the names.
        const kept = await formulasIn(named)
        expect(kept.some((f) => f.includes('BLOCKREF('))).toBe(true)
        expect(kept.some((f) => f.includes('BLOCKREFS('))).toBe(true)

        // Resolved leaves nothing Excel cannot evaluate: the single ref becomes
        // the cell it named, the scan becomes the range it covered.
        const resolved = await formulasIn(excel)
        expect(resolved.some((f) => f.includes('BLOCKREF'))).toBe(false)
        expect(resolved).toContain('B2')
        expect(resolved.some((f) => f.includes('B1:B2'))).toBe(true)
    })

    it('previews a change without committing it', async () => {
        // `preview_changes` is the what-if primitive: it runs the edits on the
        // engine's temp branch, reports every cell that would move, and discards
        // the branch. The discard was a silent no-op — the RPC was named
        // `cleanTempStatus` while the client interface said
        // `cleanupTempStatus`, so a client that forwards method names verbatim
        // called nothing at all and every "dry run" committed itself. A
        // sensitivity scan would have walked the model to the last probe value.
        await call('create_block', {
            sheet: 'S',
            name: 'assum',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [{key: 'rate', values: {v: 10}}],
        })
        await call('create_block', {
            sheet: 'S',
            name: 'out',
            position: {row: 5, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [{key: 'total'}],
        })
        await call('set_block_cells', {
            changes: [
                {
                    block: 'out',
                    row_key: 'total',
                    field: 'v',
                    value: '=BLOCKREF("assum","rate","v")*100',
                },
            ],
        })

        type Described = {rows?: Array<{key: string; values: Record<string, unknown>}>}
        const readTotal = async (): Promise<unknown> => {
            const d = await call<Described>('describe_block', {
                name: 'out',
                include_rows: true,
            })
            return d.rows?.[0]?.values.v
        }
        expect(await readTotal()).toBe(1000)

        const preview = await call<{
            diff: Array<{block: string | null; field: string | null; before: unknown; after: unknown}>
        }>('preview_changes', {
            changes: [{block: 'assum', row_key: 'rate', field: 'v', value: 25}],
        })

        // It reports the cascade, not just the cell written.
        const moved = preview.diff.find((d) => d.block === 'out' && d.field === 'v')
        expect(moved?.before).toBe(1000)
        expect(moved?.after).toBe(2500)

        // And the live workbook is untouched.
        expect(await readTotal()).toBe(1000)
    })

    it('runs a grid of scenarios in one call, watching only the answer', async () => {
        // A sensitivity table is the commonest thing anyone does to a model, and
        // doing it by mutating-and-reverting is both slow and unsafe: a failure
        // mid-scan leaves the model on the last probe. Scenarios run each
        // hypothetical on its own temp branch, and `watch` keeps the result to
        // the numbers asked for — a 4x4 grid over a model that cascades into
        // dozens of cells would otherwise be hundreds of diff rows to answer
        // sixteen questions.
        await call('create_block', {
            sheet: 'S',
            name: 'assum',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [
                {key: 'a', values: {v: 2}},
                {key: 'b', values: {v: 3}},
            ],
        })
        await call('create_block', {
            sheet: 'S',
            name: 'out',
            position: {row: 5, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [{key: 'product'}],
        })
        await call('set_block_cells', {
            changes: [
                {
                    block: 'out',
                    row_key: 'product',
                    field: 'v',
                    value: '=BLOCKREF("assum","a","v")*BLOCKREF("assum","b","v")',
                },
            ],
        })

        type Described = {rows?: Array<{key: string; values: Record<string, unknown>}>}
        const product = async (): Promise<unknown> => {
            const d = await call<Described>('describe_block', {
                name: 'out',
                include_rows: true,
            })
            return d.rows?.[0]?.values.v
        }
        expect(await product()).toBe(6)

        const grid = [4, 5].flatMap((a) =>
            [10, 20].map((b) => ({
                label: `a=${a},b=${b}`,
                changes: [
                    {block: 'assum', row_key: 'a', field: 'v', value: a},
                    {block: 'assum', row_key: 'b', field: 'v', value: b},
                ],
            }))
        )

        const res = await call<{
            watching?: Array<Record<string, unknown>>
            scenarios: Array<{
                label?: string
                values?: unknown[]
                diff?: unknown[]
            }>
        }>('preview_changes', {
            scenarios: grid,
            watch: [{block: 'out', row_key: 'product', field: 'v'}],
        })

        // One result per scenario, in order, each carrying just the watched
        // values — bare, with the targets named once at the top. Repeating the
        // target on every scenario cost more bytes on a 16-cell grid than all
        // sixteen answers put together.
        expect(res.scenarios).toHaveLength(4)
        expect(res.watching).toEqual([
            {block: 'out', row_key: 'product', field: 'v'},
        ])
        const byLabel = new Map(
            res.scenarios.map((x) => [x.label, x.values?.[0]])
        )
        expect(byLabel.get('a=4,b=10')).toBe(40)
        expect(byLabel.get('a=4,b=20')).toBe(80)
        expect(byLabel.get('a=5,b=10')).toBe(50)
        expect(byLabel.get('a=5,b=20')).toBe(100)
        // `watch` replaces the diff rather than adding to it.
        expect(res.scenarios[0]?.diff).toBeUndefined()

        // Scenarios are independent, not cumulative, and none of them stuck.
        expect(await product()).toBe(6)

        // The single-hypothetical shape still returns a diff, as it always did.
        const one = await call<{diff: Array<{after: unknown}>}>('preview_changes', {
            changes: [{block: 'assum', row_key: 'a', field: 'v', value: 7}],
        })
        expect(one.diff.some((d) => d.after === 21)).toBe(true)
        expect(await product()).toBe(6)
    })

    it('traces dependencies in both directions, and says how precise it is', async () => {
        // The engine's trace only resolved normal ranges: every block cell and
        // every BLOCKREF came back with no dependencies at all. "Nothing depends
        // on this assumption" is the most dangerous possible wrong answer to
        // give before an edit.
        await call('create_block', {
            sheet: 'S',
            name: 'assum',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [
                {key: 'rate', values: {v: 3}},
                {key: 'other', values: {v: 9}},
            ],
        })
        await call('create_block', {
            sheet: 'S',
            name: 'proj',
            position: {row: 6, col: 0},
            fields: [
                {name: 'k'},
                {name: 'base', field_type: 'number'},
                {name: 'scaled', field_type: 'number'},
            ],
            initial_rows: [{key: 'r1', values: {base: 10}}],
        })
        await call('set_field_rule', {
            block: 'proj',
            field: 'scaled',
            value_formula: '=#FIELD("base")*BLOCKREF("assum","rate","v")',
        })

        type Traced = {
            approximate?: boolean
            precedents?: Array<{block: string | null; field: string | null; ref: string; scope: string}>
            dependents?: Array<{block: string | null; row_key: string | null; field: string | null; scope: string}>
        }

        // Inside a block the graph is per-cell, so this is exact: no
        // approximation flag, and the sibling is named rather than located.
        const inside = await call<Traced>('trace', {
            target: {block: 'proj', row_key: 'r1', field: 'scaled'},
            direction: 'precedents',
        })
        const base = inside.precedents?.find((x) => x.field === 'base')
        expect(base?.block).toBe('proj')
        expect(base?.scope).toBe('cell')
        // ...and it sees the BLOCKREF too, at field granularity.
        expect(
            inside.precedents?.some((x) => x.block === 'assum' && x.scope === 'field')
        ).toBe(true)
        expect(inside.approximate).toBe(true)

        // The reverse direction is the one formula text cannot answer.
        const reverse = await call<Traced>('trace', {
            target: {block: 'assum', row_key: 'rate', field: 'v'},
            direction: 'dependents',
        })
        expect(
            reverse.dependents?.some(
                (d) => d.block === 'proj' && d.field === 'scaled'
            )
        ).toBe(true)
        // Block dependencies are tracked per field, not per row, so this is an
        // over-approximation and has to admit as much.
        expect(reverse.approximate).toBe(true)
        expect(reverse.dependents?.every((d) => d.scope === 'field')).toBe(true)

        // Ordinary cells stay exact and unflagged.
        await call('set_cells', {
            sheetIdx: 0,
            cells: [
                {row: 20, col: 0, content: '5'},
                {row: 21, col: 0, content: '=A21*2'},
            ],
        })
        const plain = await call<Traced>('trace', {
            target: {row: 21, col: 0},
        })
        expect(plain.precedents?.map((x) => x.ref)).toEqual(['A21'])
        expect(plain.approximate).toBeUndefined()
    })

    it('solves backwards for an input, without touching the model', async () => {
        // "What rate gives me this answer" is a question, not an edit. As a
        // conversation it is one round trip per bisection step — 60-odd calls for
        // one answer — so the search runs inside the engine on temp branches and
        // costs a single call.
        await call('create_block', {
            sheet: 'S',
            name: 'assum',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [{key: 'rate', values: {v: 2}}],
        })
        await call('set_cells', {
            sheetIdx: 0,
            cells: [
                // out = rate^2 + 1, monotonic for rate > 0, so rate = 3 gives 10.
                {
                    row: 10,
                    col: 0,
                    content: '=BLOCKREF("assum","rate","v")*BLOCKREF("assum","rate","v")+1',
                },
            ],
        })

        type Sought = {
            value: number | null
            achieved: number | null
            converged: boolean
            iterations: number
            note?: string
        }

        const solved = await call<Sought>('goal_seek', {
            set: {block: 'assum', row_key: 'rate', field: 'v'},
            target: {row: 10, col: 0},
            to: 10,
            between: [0, 10],
        })
        expect(solved.converged).toBe(true)
        expect(solved.value).toBeCloseTo(3, 6)
        expect(solved.achieved).toBeCloseTo(10, 6)
        // The whole search was internal, so this is many probes in one call.
        expect(solved.iterations).toBeGreaterThan(1)

        // A target the output never reaches must say so rather than return the
        // closest number it happened to end on.
        const impossible = await call<Sought>('goal_seek', {
            set: {block: 'assum', row_key: 'rate', field: 'v'},
            target: {row: 10, col: 0},
            to: -5,
            between: [0, 10],
        })
        expect(impossible.converged).toBe(false)
        expect(impossible.value).toBeNull()
        expect(impossible.note).toMatch(/does not cross/)

        // Nothing was committed by any of it.
        type Described = {rows?: Array<{values: Record<string, unknown>}>}
        const still = await call<Described>('describe_block', {
            name: 'assum',
            include_rows: true,
        })
        expect(still.rows?.[0]?.values.v).toBe(2)
    })

    it('reports each block\'s fields, so one call is enough to write a formula', async () => {
        // Knowing a block exists is useless without knowing what to reference.
        // list_blocks used to return only name/size/position, so an agent
        // arriving at an unfamiliar workbook needed one describe_block per block
        // before it could write a single BLOCKREF. The field names were already
        // in the data it had fetched — getAllBlocks returns the schema — and
        // were being discarded.
        await call('create_block', {
            sheet: 'S',
            name: 'items',
            position: {row: 0, col: 0},
            fields: [
                {name: 'sku'},
                {name: 'qty', field_type: 'number'},
                {name: 'price', field_type: 'number'},
                {name: 'total', field_type: 'number'},
            ],
            initial_rows: [
                {key: 'a', values: {qty: 2, price: 5}},
                {key: 'b', values: {qty: 3, price: 7}},
            ],
        })
        await call('set_field_rule', {
            block: 'items',
            field: 'total',
            value_formula: '=#FIELD("qty")*#FIELD("price")',
        })

        type Group = {
            blocks: Array<{
                name: string
                fields: string[]
                key_field: string | null
                derived_fields: string[]
                key_count: number
            }>
        }
        const groups = await call<Group[]>('list_blocks')
        const block = groups.flatMap((g) => g.blocks).find((b) => b.name === 'items')
        expect(block).toBeDefined()

        // Fields in column order — the third argument to BLOCKREF.
        expect(block!.fields).toEqual(['sku', 'qty', 'price', 'total'])
        // The key column, whose values BLOCKREF matches as its second argument.
        expect(block!.key_field).toBe('sku')
        // Rule-computed fields, which reject writes — knowing saves a failed call.
        expect(block!.derived_fields).toEqual(['total'])
        expect(block!.key_count).toBe(2)

        // Everything needed to write a working formula came from that one call.
        const evaluated = await call<{value: unknown}>('eval_formula', {
            expr: `=BLOCKREF("${block!.name}","b","${block!.derived_fields[0]}")`,
        })
        expect(evaluated.value).toBe(21)
    })

    it('carries rules along when a block or field is renamed', async () => {
        // A rename reaches cell formulas on its own, because BLOCKREF resolves
        // to stable ids at parse time. Field RULES are stored as text and
        // re-parsed for every row, so a rename they do not know about leaves
        // them naming something gone: the rows that already exist keep their
        // values and look right, and the next row added comes back #NAME?.
        const full = createServer({mode: 'full', log: () => {}})
        const host = new Client({name: 'rename-host', version: '0.0.0'})
        const [a, b] = InMemoryTransport.createLinkedPair()
        await Promise.all([full.server.connect(b), host.connect(a)])
        const run = async <T>(name: string, args: unknown = {}): Promise<T> => {
            const res = (await host.callTool({
                name,
                arguments: args as Record<string, unknown>,
            })) as CallToolResult
            const text = res.content
                .filter((c): c is {type: 'text'; text: string} => c.type === 'text')
                .map((c) => c.text)
                .join('\n')
            if (res.isError) throw new Error(text)
            for (const line of text.split('\n').reverse()) {
                const i = line.search(/[[{]/)
                if (i >= 0) {
                    try {
                        return JSON.parse(line.slice(i)) as T
                    } catch {
                        /* not the payload */
                    }
                }
            }
            return undefined as T
        }

        await run('open_workbook')
        await run('create_block', {
            sheet: 'S',
            name: 'src',
            position: {row: 0, col: 0},
            fields: [{name: 'k'}, {name: 'v', field_type: 'number'}],
            initial_rows: [{key: 'rate', values: {v: 3}}],
        })
        await run('create_block', {
            sheet: 'S',
            name: 'dst',
            position: {row: 5, col: 0},
            fields: [
                {name: 'k'},
                {name: 'n', field_type: 'number'},
                {name: 'scaled', field_type: 'number'},
            ],
            initial_rows: [{key: 'x', values: {n: 10}}],
        })
        // dst's rule names src by its ref name, in stored template text.
        await run('set_field_rule', {
            block: 'dst',
            field: 'scaled',
            value_formula: '=#FIELD("n")*BLOCKREF("src","rate","v")',
        })

        type Described = {
            fields: Array<{name: string; value_formula?: string | null}>
            rows?: Array<{key: string; values: Record<string, unknown>}>
        }
        const scaled = async (key: string): Promise<unknown> => {
            const d = await run<Described>('describe_block', {
                name: 'dst',
                include_rows: true,
            })
            return d.rows?.find((r) => r.key === key)?.values.scaled
        }
        expect(await scaled('x')).toBe(30)

        // Renaming the referenced block rewrites the other block's rule.
        const out = await run<{rules_rewritten: number}>('rename_block', {
            from: 'src',
            to: 'source',
        })
        expect(out.rules_rewritten).toBe(1)

        // The proof is a row added AFTER the rename: it has to re-parse the
        // template, so a dangling name shows up here and nowhere earlier.
        await run('add_block_rows', {block: 'dst', rows: [{key: 'z', values: {n: 50}}]})
        expect(await scaled('z')).toBe(150)

        // Renaming a field carries its own block's rules with it.
        await run('rename_field', {block: 'dst', from: 'n', to: 'units'})
        await run('add_block_rows', {block: 'dst', rows: [{key: 'w', values: {units: 4}}]})
        expect(await scaled('w')).toBe(12)

        // Refusals: a name already taken, and a field another block's rule reads
        // by name — rewriting that from text alone is not safe, so it says so.
        await expect(run('rename_block', {from: 'dst', to: 'source'})).rejects.toThrow(
            /already exists/
        )
        await expect(
            run('rename_field', {block: 'source', from: 'v', to: 'value'})
        ).rejects.toThrow(/mention that name/)

        await host.close()
        full.session.close()
    })

    it('adopts a table that is already in ordinary cells', async () => {
        // The scenario the product is sold on, from the other end: the workbook
        // arrives with data and no blocks. `create_block` is the wrong tool —
        // it refuses to write over data, correctly — so without a conversion
        // route an agent handed a legacy file can only address it by coordinate.
        // Converting keeps every value and is a one-time cost: the block and its
        // schema survive save and reload.
        await call('set_cells', {
            sheetIdx: 0,
            cells: [
                {row: 0, col: 0, content: '2024 ledger'},
                {row: 2, col: 0, content: 'order'},
                {row: 2, col: 1, content: 'qty'},
                {row: 2, col: 2, content: 'price'},
                {row: 3, col: 0, content: 'SO-1'},
                {row: 3, col: 1, content: 10},
                {row: 3, col: 2, content: 5},
                {row: 4, col: 0, content: 'SO-2'},
                {row: 4, col: 1, content: 20},
                {row: 4, col: 2, content: 7},
            ],
        })
        type Grid = {cells: Array<{ref: string; value: unknown}>}
        const before = await call<Grid>('get_cells', {
            sheetIdx: 0,
            startRow: 0,
            startCol: 0,
            endRow: 5,
            endCol: 2,
        })

        const sheets = await call<{sheets: string[]}>('list_blocks').then(
            async () => (await call<Array<{sheet_name: string}>>('list_blocks'))[0]
        )
        const out = await call<{fields: string[]}>('convert_to_block', {
            sheet: sheets!.sheet_name,
            name: 'sales',
            position: {row: 3, col: 0},
            row_count: 2,
            col_count: 3,
            header_row: 2,
        })
        // Field names come from the header, which is what makes it readable.
        expect(out.fields).toEqual(['order', 'qty', 'price'])

        // Nothing moved and nothing was rewritten.
        const after = await call<Grid>('get_cells', {
            sheetIdx: 0,
            startRow: 0,
            startCol: 0,
            endRow: 5,
            endCol: 2,
        })
        expect(after.cells).toEqual(before.cells)

        // And it is addressable by name now.
        const total = await call<{value: unknown}>('eval_formula', {
            expr: '=SUM(BLOCKREFS("sales","*","qty"))',
        })
        expect(total.value).toBe(30)
        const one = await call<{value: unknown}>('eval_formula', {
            expr: '=BLOCKREF("sales","SO-2","price")',
        })
        expect(one.value).toBe(7)

        // Refusals: a region that already belongs to a block, and a region with
        // nothing in it — field names no longer have to be supplied, they are
        // read from the header row or generated, but there must be data to
        // adopt.
        await expect(
            call('convert_to_block', {
                sheet: sheets!.sheet_name,
                name: 'again',
                position: {row: 3, col: 0},
                row_count: 2,
                col_count: 3,
                header_row: 2,
            })
        ).rejects.toThrow(/overlaps the existing block/)
        await expect(
            call('convert_to_block', {
                sheet: sheets!.sheet_name,
                name: 'nameless',
                position: {row: 20, col: 0},
                row_count: 1,
                col_count: 2,
            })
        ).rejects.toThrow(/nothing in the region/)
    })

    it('rejects a range straddling a block boundary without dying', async () => {
        // A `Range` is wholly normal or wholly one block's, so B1:B10 with B1
        // inside a block has no representation. The engine used to panic here,
        // which killed the session — an agent writing an over-wide SUM is
        // routine, so it has to degrade to an ordinary bad-formula outcome.
        await call('create_block', {
            sheet: 'Model',
            name: 'items',
            position: {row: 0, col: 0},
            fields: [{name: 'id'}, {name: 'qty', field_type: 'number'}],
            initial_rows: [{key: 'x', values: {qty: 4}}],
        })
        await call('set_cells', {
            sheetIdx: 1,
            cells: [{row: 0, col: 4, content: '=SUM(B1:B10)*2'}],
        })

        // Session still alive and computing.
        expect(await call('eval_formula', {expr: '=6*7'})).toEqual({
            type: 'number',
            value: 42,
        })
        // And the block is intact.
        const d = await call<{keys: string[]}>('describe_block', {
            name: 'items',
        })
        expect(d.keys).toEqual(['x'])
    })

    it('exports base64 for hosts with no shared filesystem', async () => {
        await call('set_cells', {
            sheetIdx: 0,
            cells: [{row: 0, col: 0, content: 'hello'}],
        })
        const exported = await call<{base64: string; bytes: number}>(
            'export_xlsx'
        )
        expect(exported.bytes).toBeGreaterThan(0)
        const decoded = Buffer.from(exported.base64, 'base64')
        expect(decoded.length).toBe(exported.bytes)
        expect([...decoded.subarray(0, 4)]).toEqual([0x50, 0x4b, 0x03, 0x04])

        // Round-trips back in through the same door.
        const reopened = await call<{source: string}>('open_workbook', {
            xlsx_base64: exported.base64,
        })
        expect(reopened.source).toBe('bytes')
    })

    /**
     * A block's description is the only thing in the file that says what the
     * records *mean* — the schema says what shape they are. It has to survive
     * being written on creation, being rewritten afterwards, and above all a
     * round trip through .xlsx, because the whole point is the session after
     * this one.
     */
    it('carries a block description through save and reopen', async () => {
        const written =
            'One row per region. amt is USD thousands, not dollars. ' +
            'Do not edit `share` — a field rule maintains it.'
        await call('create_block', {
            sheet: 'Rev',
            name: 'rev',
            description: written,
            position: {row: 0, col: 0},
            fields: [{name: 'region'}, {name: 'amt', field_type: 'number'}],
            initial_rows: [
                {key: 'North', values: {amt: 100}},
                {key: 'South', values: {amt: 80}},
            ],
        })

        const described = await call<{description: string | null}>(
            'describe_block',
            {name: 'rev'}
        )
        expect(described.description).toBe(written)

        // The other half: a block adopted with `convert_to_block`, or one whose
        // purpose only became clear later, has no inline description to set.
        const rewritten = 'Quarterly revenue by region, USD thousands.'
        await call('set_block_description', {
            name: 'rev',
            description: rewritten,
        })
        expect(
            (await call<{description: string | null}>('describe_block', {
                name: 'rev',
            })).description
        ).toBe(rewritten)

        // And it is in the file, not just in this session.
        const file = join(dir, 'described.xlsx')
        await call('save_workbook', {path: file})
        await call('open_workbook', {path: file})
        expect(
            (await call<{description: string | null}>('describe_block', {
                name: 'rev',
            })).description
        ).toBe(rewritten)
    })

    /**
     * A total the engine derives, not one the model computes. The distinction
     * the test has to catch is that the summary is a *recipe*, not a number: it
     * has to be addressable like any other block cell, and it has to still be
     * right after the source grows — which a constant the model wrote down
     * would not be.
     */
    it('totals a block with a block, addressable and still right after a new row', async () => {
        await call('create_block', {
            sheet: 'Sales',
            name: 'sales',
            position: {row: 0, col: 0},
            fields: [
                {name: 'id'},
                {name: 'region'},
                {name: 'amount', field_type: 'number'},
                {name: 'margin', field_type: 'number'},
            ],
            initial_rows: [
                {key: 'o1', values: {region: 'East', amount: 100, margin: 0.4}},
                {key: 'o2', values: {region: 'West', amount: 80, margin: 0.2}},
            ],
        })

        // Defaults: SUM every field the source declares as a number, and
        // nothing else. That is right for `amount` and wrong for `margin`.
        const made = await call<{block: string; aggregated: string[]}>(
            'create_analysis_block',
            {source: 'sales'}
        )
        expect(made.block).toBe('sales_analysis')
        expect(made.aggregated).toEqual(['SUM of amount', 'SUM of margin'])

        // The relationship is readable from both ends, which is what lets a
        // later session tell a total apart from another table of numbers —
        // and know not to add it to the source.
        expect(
            (await call<{analyzes: string}>('describe_block', {
                name: 'sales_analysis',
            })).analyzes
        ).toBe('sales')
        expect(
            (await call<{analyzed_by: string[]}>('describe_block', {
                name: 'sales',
            })).analyzed_by
        ).toEqual(['sales_analysis'])

        // Addressable by name, which is the whole reason it is a block rather
        // than a number in the model's reply.
        const total = await call<{type: string; value: number}>('eval_formula', {
            expr: '=BLOCKREF("sales_analysis","TOTAL","amount")',
        })
        expect(total.value).toBe(180)

        // Adjusted rather than rebuilt: a rate wants AVERAGE, and the ref name
        // survives the fix, so the formula above keeps resolving.
        const edited = await call<{aggregated: string[]}>(
            'edit_analysis_block',
            {
                name: 'sales_analysis',
                aggregates: [
                    {field: 'amount', func: 'SUM'},
                    {field: 'margin', func: 'AVERAGE'},
                ],
                label: 'ALL',
            }
        )
        expect(edited.aggregated).toEqual(['SUM of amount', 'AVERAGE of margin'])
        expect(
            (await call<{keys: string[]}>('describe_block', {
                name: 'sales_analysis',
            })).keys
        ).toEqual(['ALL'])
        expect(
            (await call<{value: number}>('eval_formula', {
                expr: '=BLOCKREF("sales_analysis","ALL","margin")',
            })).value
        ).toBeCloseTo(0.3)

        // The claim that separates this from arithmetic done in context: a row
        // added afterwards is in the total with nobody recomputing anything.
        await call('add_block_rows', {
            block: 'sales',
            rows: [{key: 'o3', values: {region: 'East', amount: 20, margin: 0.6}}],
        })
        expect(
            (await call<{value: number}>('eval_formula', {
                expr: '=BLOCKREF("sales_analysis","ALL","amount")',
            })).value
        ).toBe(200)
    })

    /**
     * A pivot has a failure mode nothing else here has, and it is the one worth
     * testing: its numbers are live but its shape is not, so a group that
     * appears in the source after it was built is simply absent — correct
     * numbers, incomplete table, nothing that looks wrong. The engine has to
     * say so, and the agent has to be able to fix it.
     */
    it('cross-tabulates a block, and says so when its shape falls behind', async () => {
        await call('create_block', {
            sheet: 'Sales',
            name: 'sales',
            position: {row: 0, col: 0},
            fields: [
                {name: 'id'},
                {name: 'region'},
                {name: 'quarter'},
                {name: 'amount', field_type: 'number'},
            ],
            initial_rows: [
                {key: 'o1', values: {region: 'East', quarter: 'Q1', amount: 100}},
                {key: 'o2', values: {region: 'West', quarter: 'Q1', amount: 80}},
                {key: 'o3', values: {region: 'East', quarter: 'Q2', amount: 140}},
                {key: 'o4', values: {region: 'West', quarter: 'Q2', amount: 60}},
            ],
        })

        const made = await call<{
            block: string
            rows: string[]
            columns: string[]
            unassigned_records: number
        }>('create_pivot', {
            source: 'sales',
            rows: 'region',
            columns: 'quarter',
            measure: 'amount',
            name: 'by_region',
            row_total: 'Total',
        })
        expect(made.rows).toEqual(['East', 'West'])
        expect(made.columns).toEqual(['Q1', 'Q2', 'Total'])
        expect(made.unassigned_records).toBe(0)

        // One cell of the cross-tab, by name. This is what lets a number from a
        // pivot be quoted or fed forward instead of only looked at.
        expect(
            (await call<{value: number}>('eval_formula', {
                expr: '=BLOCKREF("by_region","East","Q2")',
            })).value
        ).toBe(140)
        expect(
            (await call<{value: number}>('eval_formula', {
                expr: '=BLOCKREF("by_region","East","Total")',
            })).value
        ).toBe(240)

        // A region nobody had sold in yet. No formula can add a row, so the
        // pivot's shape is now behind its source.
        await call('add_block_rows', {
            block: 'sales',
            rows: [
                {key: 'o5', values: {region: 'North', quarter: 'Q1', amount: 55}},
            ],
        })
        const stale = await call<{pivot_is_stale?: string; keys: string[]}>(
            'describe_block',
            {name: 'by_region'}
        )
        // The engine names the missing group rather than merely flagging that
        // something is off — an agent that has to diff two tables to find out
        // will not bother.
        expect(stale.pivot_is_stale).toMatch(/North/)
        expect(stale.keys).toEqual(['East', 'West'])

        const refreshed = await call<{changed: boolean; added_rows: string[]}>(
            'refresh_pivot',
            {name: 'by_region'}
        )
        expect(refreshed.changed).toBe(true)
        expect(refreshed.added_rows).toEqual(['North'])
        const after = await call<{
            pivot_is_stale?: string
            keys: string[]
            fields: Array<{name: string}>
        }>('describe_block', {name: 'by_region'})
        expect(after.pivot_is_stale).toBeUndefined()
        expect(after.keys).toEqual(['East', 'North', 'West'])

        // A refresh must not disturb the headings. This is not cosmetic: if the
        // key column takes the first measure's name the block has two fields
        // called `Q1`, and the lookup below resolves against the key column and
        // answers "North" — a call that looks right returning the wrong thing,
        // which is the one failure the whole named-addressing idea exists to
        // rule out.
        expect(after.fields.map((f) => f.name)).toEqual([
            'region',
            'Q1',
            'Q2',
            'Total',
        ])
        expect(
            (await call<{value: number}>('eval_formula', {
                expr: '=BLOCKREF("by_region","North","Q1")',
            })).value
        ).toBe(55)

        // Cheap and honest when there is nothing to do, so it is safe to call
        // before reading one.
        expect(
            (await call<{changed: boolean}>('refresh_pivot', {name: 'by_region'}))
                .changed
        ).toBe(false)

        // Reshaped in place: cross-tab to a filtered group-by, keeping the ref
        // name so anything pointing at it survives.
        const reshaped = await call<{rows: string[]; columns: string[]}>(
            'edit_pivot',
            {
                name: 'by_region',
                columns: null,
                filters: [{field: 'amount', criteria: '>70'}],
            }
        )
        expect(reshaped.columns).not.toContain('Q2')
        // The filter is part of the recipe, so `describe_block` reports it —
        // a number read off a filtered pivot without knowing it is filtered is
        // the wrong number.
        expect(
            (await call<{pivot: string}>('describe_block', {name: 'by_region'}))
                .pivot
        ).toMatch(/amount >70/)
    })

    /**
     * Defined names are the half of a stranger's workbook that nothing else on
     * the surface can explain: `=SUM(Sales)` is unreadable without asking what
     * `Sales` covers. `list_names` is in the core surface for exactly that, and
     * the three that write are behind the flag — so this drives both halves.
     */
    it('reads the defined names a workbook came with, and can maintain them', async () => {
        const {session: s, tools} = createServer({mode: 'full', log: () => {}})
        const run = makeCaller(s, tools)
        try {
            await run('set_cells', {
                sheetIdx: 0,
                cells: [
                    {row: 0, col: 1, content: '10'},
                    {row: 1, col: 1, content: '14'},
                    {row: 2, col: 1, content: '19'},
                ],
            })
            await run('define_name', {
                name: 'Sales',
                refersTo: 'Sheet1!$B$1:$B$3',
            })
            // A name can stand for a constant as well as a range, which is how
            // an assumption gets one place to live.
            await run('define_name', {name: 'TaxRate', refersTo: '0.08'})

            // The orientation half: what a formula's names actually cover.
            const listed = await run<{
                names: Array<{name: string; refersTo: string}>
            }>('list_names')
            expect(
                listed.names.map((n) => [n.name, n.refersTo])
            ).toEqual([
                ['Sales', 'Sheet1!$B$1:$B$3'],
                ['TaxRate', '0.08'],
            ])

            // Usable as a reference, which is the only reason to read them.
            expect(
                (await run<{value: number}>('eval_formula', {
                    expr: '=SUM(Sales)',
                })).value
            ).toBe(43)
            expect(
                (await run<{value: number}>('eval_formula', {
                    expr: '=TaxRate*100',
                })).value
            ).toBe(8)

            // A rename carries the formulas with it — nothing to rewrite, which
            // is the same guarantee blocks give and the reason renaming is safe
            // to offer at all.
            await run('set_cells', {
                sheetIdx: 0,
                cells: [{row: 0, col: 3, content: '=SUM(Sales)'}],
            })
            await run('rename_name', {oldName: 'Sales', newName: 'Revenue'})
            const cell = await run<{
                cells: Array<{formula?: string; value: unknown}>
            }>('get_cells', {
                sheetIdx: 0,
                startRow: 0,
                startCol: 3,
                endRow: 0,
                endCol: 3,
            })
            expect(cell.cells[0]!.formula).toContain('Revenue')
            expect(cell.cells[0]!.value).toBe(43)

            // And they are in the file, not just in this session — otherwise
            // reading them back on a later pass would be reading nothing.
            const file = join(dir, 'named.xlsx')
            await run('save_workbook', {path: file})
            await run('open_workbook', {path: file})
            expect(
                (await run<{names: Array<{name: string}>}>('list_names')).names.map(
                    (n) => n.name
                )
            ).toEqual(['Revenue', 'TaxRate'])

            await run('delete_name', {name: 'TaxRate'})
            expect(
                (await run<{names: Array<{name: string}>}>('list_names')).names.map(
                    (n) => n.name
                )
            ).toEqual(['Revenue'])
        } finally {
            s.close()
        }
    })

    /**
     * The claim charting makes here is not "the agent produced a picture" — it
     * is that the workbook holds a chart that reads its values from the cells,
     * so the human changing an assumption in Excel gets a redrawn chart rather
     * than a stale image. That is only true if the saved .xlsx contains a real
     * `c:chartSpace` whose series are *references*, so that is what is checked.
     */
    it('charts a block by field name, live against the cells', async () => {
        await call('create_block', {
            sheet: 'Rev',
            name: 'rev',
            position: {row: 0, col: 0},
            fields: [
                {name: 'region'},
                {name: 'q1', field_type: 'number'},
                {name: 'q2', field_type: 'number'},
            ],
            initial_rows: [
                {key: 'North', values: {q1: 100, q2: 130}},
                {key: 'South', values: {q1: 80, q2: 95}},
                {key: 'East', values: {q1: 140, q2: 150}},
            ],
        })

        // The chart tools address a sheet by index, and `create_block` made the
        // sheet — so the index comes from the workbook, not from a guess.
        const groups = await call<
            Array<{sheet_idx: number; blocks: Array<{block_id: number}>}>
        >('list_blocks')
        const group = groups.find((g) => g.blocks.length > 0)
        expect(group).toBeDefined()
        const sheetIdx = group!.sheet_idx
        const blockId = group!.blocks[0]!.block_id

        const made = await call<{chart_id: string; bound_to_block: number}>(
            'chart_from_block',
            {
                sheetIdx,
                blockId,
                valueFields: ['q1', 'q2'],
                categoryField: 'region',
                chartType: 'col',
                title: 'Revenue by region',
            }
        )
        expect(made.bound_to_block).toBe(blockId)

        const listed = await call<{
            charts: Array<{
                chart_id: string
                type: string
                title: string
                series: Array<{name: string; value_ref: string}>
            }>
        }>('chart_list', {sheetIdx})
        expect(listed.charts).toHaveLength(1)
        expect(listed.charts[0]!.chart_id).toBe(made.chart_id)
        expect(listed.charts[0]!.type).toBe('col')
        expect(listed.charts[0]!.series.map((x) => x.name)).toEqual(['q1', 'q2'])
        // References, not values — this is the whole point.
        for (const ser of listed.charts[0]!.series) {
            expect(ser.value_ref).toMatch(/^Rev!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+$/)
        }

        // Correctable in place, without losing the chart.
        await call('chart_update', {
            sheetIdx,
            chartId: made.chart_id,
            chartType: 'line',
            title: 'Revenue by region, quarterly',
            legendPos: 'bottom',
        })
        const after = await call<{
            charts: Array<{type: string; title: string}>
        }>('chart_list', {sheetIdx})
        expect(after.charts).toHaveLength(1)
        expect(after.charts[0]!.type).toBe('line')
        expect(after.charts[0]!.title).toBe('Revenue by region, quarterly')

        // In the file Excel opens: a real chart part, with the series as
        // references into the sheet rather than baked-in numbers.
        const file = join(dir, 'charted.xlsx')
        await call('save_workbook', {path: file})
        const parts = xlsxParts(await readFile(file), 'xl/charts/')
        expect(parts.size).toBe(1)
        const chartXml = [...parts.values()][0]!
        expect(chartXml).toContain('c:chartSpace')
        expect(chartXml).toContain('Revenue by region, quarterly')
        expect(chartXml).toContain('<c:f>Rev!$B$1:$B$3</c:f>')
        expect(chartXml).toContain('<c:f>Rev!$C$1:$C$3</c:f>')

        // The claim that separates `chart_from_block` from charting a range:
        // the series is bound to the field, so a record added later is in the
        // chart without anyone re-pointing it.
        await call('add_block_rows', {
            block: 'rev',
            rows: [{key: 'West', values: {q1: 60, q2: 75}}],
        })
        const grown = await call<{
            charts: Array<{series: Array<{value_ref: string; point_count: number}>}>
        }>('chart_list', {sheetIdx})
        expect(grown.charts[0]!.series.map((x) => x.value_ref)).toEqual([
            'Rev!$B$1:$B$4',
            'Rev!$C$1:$C$4',
        ])
        expect(grown.charts[0]!.series.map((x) => x.point_count)).toEqual([4, 4])
    })

    /**
     * `chart_insert` is the raw-range counterpart, for the same data that would
     * reach for `set_cells`, and `chart_delete` is what makes a first guess
     * non-permanent: `chart_update` cannot move a chart to another sheet, so
     * without delete a chart placed wrongly stays in the deliverable.
     */
    it('inserts a chart over raw cells and can take it back out', async () => {
        await call('set_cells', {
            sheetIdx: 0,
            cells: [
                {row: 0, col: 0, content: 'Jan'},
                {row: 1, col: 0, content: 'Feb'},
                {row: 2, col: 0, content: 'Mar'},
                {row: 0, col: 1, content: '10'},
                {row: 1, col: 1, content: '14'},
                {row: 2, col: 1, content: '19'},
            ],
        })

        const made = await call<{chart_id: string}>('chart_insert', {
            sheetIdx: 0,
            chartType: 'line',
            series: [{name: 'Units', valueRef: 'B1:B3'}],
            categoriesRef: 'A1:A3',
            title: 'Units by month',
        })
        expect(
            (await call<{charts: unknown[]}>('chart_list', {sheetIdx: 0})).charts
        ).toHaveLength(1)

        await call('chart_delete', {sheetIdx: 0, chartId: made.chart_id})
        expect(
            (await call<{charts: unknown[]}>('chart_list', {sheetIdx: 0})).charts
        ).toHaveLength(0)

        // Gone from the file too, not merely hidden from the listing.
        const file = join(dir, 'uncharted.xlsx')
        await call('save_workbook', {path: file})
        expect(xlsxParts(await readFile(file), 'xl/charts/').size).toBe(0)
    })

    it('reports a bad tool argument as a usable error, not a crash', async () => {
        await expect(
            call('describe_block', {name: 'does_not_exist'})
        ).rejects.toThrow(/does_not_exist/)
    })
})
