/**
 * The host's AppData entry survives a round trip through the MCP server.
 *
 * The engine stores only the AppData a save is handed, so a save that passes
 * none strips whatever LogiSheets kept in the file. These cover the entry
 * shapes LogiSheets reads (src/core/app-data.ts there).
 */

import {mkdtemp, readFile, rm, writeFile} from 'node:fs/promises'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import {SpreadsheetRuntime} from 'logisheets-runtime'
import {afterEach, describe, expect, it} from 'vitest'
import {WorkbookSession} from './session.js'

const dirs: string[] = []
const runtime = new SpreadsheetRuntime()

afterEach(async () => {
    for (const dir of dirs.splice(0)) await rm(dir, {recursive: true, force: true})
})

/** Write a file with `appData`, open it in a session, save it, read it back. */
async function roundTrip(
    appData: string,
    edit?: (s: WorkbookSession) => void,
    resolveBlockRefs = false
): Promise<Array<{name: string; data: string}>> {
    const dir = await mkdtemp(join(tmpdir(), 'logisheets-mcp-appdata-'))
    dirs.push(dir)
    const input = join(dir, 'in.xlsx')
    const made = runtime.createWorkbook()
    await writeFile(input, made.save(appData))
    runtime.close(made)

    const session = new WorkbookSession()
    try {
        await session.run(() => session.open({path: input}))
        edit?.(session)
        const output = join(dir, 'out.xlsx')
        await session.run(() => session.saveTo(output, {resolveBlockRefs}))
        const back = runtime.loadWorkbookFromBytes(await readFile(output), 'out.xlsx')
        const entries = (await back.client.getAppData()) as Array<{name: string; data: string}>
        runtime.close(back)
        return entries
    } finally {
        session.close()
    }
}

describe('host AppData through MCP', () => {
    it('keeps an envelope as it came when nothing changed', async () => {
        const env = {version: 1, blockManager: '{"a":1}', craftInteractions: {x: 1}}
        const [entry] = await roundTrip(JSON.stringify(env))
        expect(JSON.parse(entry!.data)).toEqual({...env, craftStates: {}})
    })

    it('loads craft states and writes changes back', async () => {
        const env = {version: 1, blockManager: '', craftStates: {a: '1', b: '2'}}
        const [entry] = await roundTrip(JSON.stringify(env), (s) => {
            expect(Object.fromEntries(s.craftStates)).toEqual({a: '1', b: '2'})
            s.craftStates.set('a', '9')
        })
        expect(JSON.parse(entry!.data).craftStates).toEqual({a: '9', b: '2'})
    })

    it('wraps a legacy entry, which is the BlockManager payload itself', async () => {
        const [entry] = await roundTrip('{"legacy":true}', (s) => s.craftStates.set('c', '1'))
        expect(JSON.parse(entry!.data)).toEqual({
            version: 1,
            blockManager: '{"legacy":true}',
            craftStates: {c: '1'},
        })
    })

    it('leaves an entry it cannot read alone', async () => {
        const [entry] = await roundTrip('not json at all')
        expect(entry!.data).toBe('not json at all')
    })

    it('leaves host data out of the Excel save', async () => {
        // resolve_block_refs makes a one-way export for another spreadsheet;
        // what LogiSheets keeps for itself does not go with it.
        const env = {version: 1, blockManager: '{"a":1}', craftStates: {a: '1'}}
        const [entry] = await roundTrip(JSON.stringify(env), undefined, true)
        expect(entry?.data ?? '').toBe('')
    })

    it('writes nothing of its own into a file that had nothing', async () => {
        const [entry] = await roundTrip('')
        expect(entry?.data ?? '').toBe('')
    })
})
