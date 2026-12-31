import {afterEach, describe, expect, it} from 'vitest'
import {mkdtemp, readFile, rm} from 'node:fs/promises'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import type {WorkbookClient} from 'logisheets-logician'
import {ScratchPool} from './scratch.js'

const pools: ScratchPool[] = []
afterEach(async () => {
    await Promise.all(pools.splice(0).map((p) => p.closeAll()))
})

async function pool(limit: number, folder = tmpdir()): Promise<ScratchPool> {
    const p = new ScratchPool({limit, folder: () => folder})
    pools.push(p)
    return p
}

async function put(wb: WorkbookClient, row: number, col: number, content: string) {
    const r = await wb.handleTransaction({
        transaction: {
            payloads: [{type: 'cellInput', value: {sheetIdx: 0, row, col, content}}],
            undoable: false,
            temp: false,
        },
    })
    expect(r).not.toHaveProperty('msg')
}

async function value(wb: WorkbookClient, row: number, col: number) {
    const c = (await wb.getCell({sheetIdx: 0, row, col})) as {value?: unknown}
    return c.value
}

describe('scratch workbooks', () => {
    it('each runs its own engine: two workbooks, no shared state', async () => {
        const p = await pool(2)
        const [a, b] = await Promise.all([p.open(), p.open()])
        await put(a.workbook, 0, 0, '2')
        await put(a.workbook, 0, 1, '=A1*21')
        await put(b.workbook, 0, 0, '5')
        expect(await value(a.workbook, 0, 1)).toEqual({type: 'number', value: 42})
        expect(await value(b.workbook, 0, 0)).toEqual({type: 'number', value: 5})
        expect(await value(b.workbook, 0, 1)).toBe('empty')
        await a.close()
        await b.close()
        expect(p.size).toBe(0)
    }, 60_000)

    it('waits for an engine when all are in use', async () => {
        const p = await pool(1)
        const a = await p.open()
        let opened = false
        const second = p.open().then((w) => {
            opened = true
            return w
        })
        await new Promise((r) => setTimeout(r, 300))
        expect(opened).toBe(false)
        await a.close()
        const b = await second
        expect(opened).toBe(true)
        await b.close()
    }, 60_000)

    it('saves next to the workbook, reopens from bytes or the path, and refuses paths that leave the folder', async () => {
        const dir = await mkdtemp(join(tmpdir(), 'scratch-'))
        try {
            const p = await pool(1, dir)
            const a = await p.open()
            await put(a.workbook, 0, 0, '7')
            await put(a.workbook, 1, 0, '=A1+1')
            const saved = await a.save('trials/t001.xlsx')
            expect(saved.path).toBe(join(dir, 'trials', 't001.xlsx'))
            const bytes = await readFile(saved.path)
            expect(bytes.length).toBe(saved.bytes)
            for (const bad of ['../x.xlsx', '/tmp/x.xlsx', 'trials/x.csv', 'a//b.xlsx', '']) {
                await expect(a.save(bad)).rejects.toThrow()
            }
            await a.close()

            const b = await p.open(new Uint8Array(bytes))
            expect(await value(b.workbook, 1, 0)).toEqual({type: 'number', value: 8})
            await b.close()

            // ...and by the path it was saved to, under the same rules.
            const c = await p.openFile('trials/t001.xlsx')
            expect(await value(c.workbook, 1, 0)).toEqual({type: 'number', value: 8})
            await c.close()
            await expect(p.openFile('trials/none.xlsx')).rejects.toThrow(/no "trials\/none.xlsx"/)
            for (const bad of ['../x.xlsx', '/tmp/x.xlsx', 'trials/x.csv']) {
                await expect(p.openFile(bad)).rejects.toThrow()
            }
        } finally {
            await rm(dir, {recursive: true, force: true})
        }
    }, 60_000)

    it('rejects calls after close, and frees the engine', async () => {
        const p = await pool(1)
        const a = await p.open()
        await a.close()
        await expect(value(a.workbook, 0, 0)).rejects.toThrow(/closed/)
        const b = await p.open()
        await b.close()
    }, 60_000)

    it('refuses bytes that are not a workbook without holding an engine', async () => {
        const p = await pool(1)
        await expect(p.open(new Uint8Array([1, 2, 3]))).rejects.toThrow(/could not open/)
        expect(p.size).toBe(0)
    }, 60_000)
})
