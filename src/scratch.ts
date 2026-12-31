/**
 * Scratch workbooks: workbooks a craft tool opens for itself, each in an
 * engine of its own.
 *
 * A trial computed in formulas (factor-lab's evaluate_factor) holds a few
 * hundred thousand cells and up to ~3 GB of engine memory. The engine is
 * wasm32, so one instance holds at most 4 GB: two such workbooks cannot share
 * an engine, and none can share the session's. Each scratch workbook
 * therefore gets a worker thread with its own copy of the engine, and the
 * pool caps how many run at once.
 *
 * None of this touches the session: scratch workbooks are not in its history,
 * not recorded for followers, and not in the file `save_workbook` writes. A
 * tool that wants one kept saves it as its own file (`save`).
 */

import {Worker} from 'node:worker_threads'
import {createRequire} from 'node:module'
import {pathToFileURL} from 'node:url'
import {mkdir, readFile, writeFile} from 'node:fs/promises'
import {dirname, isAbsolute, resolve, sep} from 'node:path'
import type {
    ScratchWorkbook,
    ScratchWorkbooks,
    WorkbookClient,
} from 'logisheets-logician'

/**
 * The worker: one workbook in one engine, driven by messages. Inline so the
 * same code runs from `src` (tests) and `dist`; the runtime's location comes
 * from the parent, which resolved it.
 */
const WORKER = `
const {parentPort, workerData} = require('node:worker_threads')
;(async () => {
    const {SpreadsheetRuntime} = await import(workerData.runtime)
    const rt = new SpreadsheetRuntime()
    let wb
    try {
        wb = workerData.bytes
            ? rt.loadWorkbookFromBytes(new Uint8Array(workerData.bytes), 'scratch.xlsx')
            : rt.createWorkbook()
    } catch (e) {
        parentPort.postMessage({ready: false, error: String(e && e.message || e)})
        return
    }
    parentPort.postMessage({ready: true})
    parentPort.on('message', async ({id, method, args}) => {
        try {
            if (method === '__bytes') {
                const bytes = wb.save()
                parentPort.postMessage({id, value: bytes}, [bytes.buffer])
                return
            }
            const value = await wb.client[method](...args)
            parentPort.postMessage({id, value})
        } catch (e) {
            parentPort.postMessage({id, error: String(e && e.message || e)})
        }
    })
})()
`

export interface ScratchPoolOptions {
    /** How many scratch engines may run at once. Each can take ~3 GB. */
    limit?: number
    /** Folder `save` paths are relative to. Asked at each save, since the
     *  session's workbook can be saved somewhere new at any time. */
    folder: () => string
}

/** Default engine count: two, which a 3-year trial fits in on a 16 GB machine. */
export const DEFAULT_SCRATCH_LIMIT = 2

export class ScratchPool implements ScratchWorkbooks {
    private readonly limit: number
    private running = 0
    private readonly waiting: (() => void)[] = []
    private readonly runtime: string
    private readonly open_ = new Set<Worker>()

    constructor(private readonly opts: ScratchPoolOptions) {
        this.limit = Math.max(1, opts.limit ?? DEFAULT_SCRATCH_LIMIT)
        // Not import.meta.resolve: vitest's module transform lacks it.
        this.runtime = pathToFileURL(
            createRequire(import.meta.url).resolve('logisheets-runtime')
        ).href
    }

    /** Engines in use. */
    get size(): number {
        return this.running
    }

    /** Open a workbook an earlier `save` wrote, by the same relative path. */
    async openFile(relPath: string): Promise<ScratchWorkbook> {
        const path = this.target(relPath)
        let data: Uint8Array
        try {
            data = await readFile(path)
        } catch {
            throw new Error(`there is no "${relPath}" in the workbook's folder`)
        }
        return this.open(data)
    }

    async open(from?: Uint8Array): Promise<ScratchWorkbook> {
        await this.acquire()
        let worker: Worker | undefined
        try {
            worker = new Worker(WORKER, {
                eval: true,
                workerData: {runtime: this.runtime, bytes: from},
            })
            const w = worker
            await new Promise<void>((ok, fail) => {
                const onMessage = (m: {ready: boolean; error?: string}) => {
                    w.off('error', onError)
                    if (m.ready) ok()
                    else fail(new Error(`could not open the scratch workbook: ${m.error}`))
                }
                const onError = (e: Error) => {
                    w.off('message', onMessage)
                    fail(e)
                }
                w.once('message', onMessage)
                w.once('error', onError)
            })
            this.open_.add(w)
            return this.handle(w)
        } catch (e) {
            void worker?.terminate()
            this.release()
            throw e
        }
    }

    /** Stop every engine, as when the server shuts down. */
    async closeAll(): Promise<void> {
        await Promise.all([...this.open_].map((w) => w.terminate()))
        this.open_.clear()
    }

    private handle(worker: Worker): ScratchWorkbook {
        let next = 0
        let closed: string | undefined
        const pending = new Map<
            number,
            {ok: (v: unknown) => void; fail: (e: Error) => void}
        >()
        const failAll = (why: string) => {
            closed ??= why
            for (const p of pending.values()) p.fail(new Error(why))
            pending.clear()
        }
        worker.on('message', (m: {id: number; value?: unknown; error?: string}) => {
            const p = pending.get(m.id)
            if (p === undefined) return
            pending.delete(m.id)
            if (m.error !== undefined) p.fail(new Error(m.error))
            else p.ok(m.value)
        })
        worker.on('error', (e) => failAll(`the scratch engine failed: ${e.message}`))
        worker.on('exit', () => {
            if (this.open_.delete(worker)) this.release()
            failAll('the scratch workbook is closed')
        })
        const call = (method: string, args: unknown[]): Promise<unknown> => {
            if (closed !== undefined) return Promise.reject(new Error(closed))
            const id = next++
            return new Promise((ok, fail) => {
                pending.set(id, {ok, fail})
                worker.postMessage({id, method, args})
            })
        }
        // Every client method is async and takes and returns plain data, so
        // one forwarding function stands in for all of them. `then` must stay
        // undefined: a proxy that answered it would look like a promise.
        const workbook = new Proxy(
            {},
            {
                get: (_, prop) =>
                    typeof prop === 'string' && prop !== 'then'
                        ? (...args: unknown[]) => call(prop, args)
                        : undefined,
            }
        ) as WorkbookClient
        const bytes = async () => (await call('__bytes', [])) as Uint8Array
        return {
            workbook,
            bytes,
            save: async (relPath: string) => {
                const path = this.target(relPath)
                const data = await bytes()
                await mkdir(dirname(path), {recursive: true})
                await writeFile(path, data)
                return {path, bytes: data.length}
            },
            close: async () => {
                if (closed !== undefined) return
                closed = 'the scratch workbook is closed'
                await worker.terminate()
            },
        }
    }

    /** `relPath` under the folder, refusing anything that would leave it. */
    private target(relPath: string): string {
        const parts = relPath.split(/[\\/]/)
        if (
            relPath === '' ||
            isAbsolute(relPath) ||
            parts.some((p) => p === '' || p === '.' || p === '..') ||
            !relPath.toLowerCase().endsWith('.xlsx')
        ) {
            throw new Error(
                `a scratch workbook is saved to and opened from a relative .xlsx path inside the workbook's folder, like "trials/t017.xlsx"; got "${relPath}"`
            )
        }
        const folder = resolve(this.opts.folder())
        const path = resolve(folder, relPath)
        if (!path.startsWith(folder + sep)) {
            throw new Error(`"${relPath}" is outside the workbook's folder`)
        }
        return path
    }

    private async acquire(): Promise<void> {
        if (this.running < this.limit) {
            this.running++
            return
        }
        await new Promise<void>((go) => this.waiting.push(go))
    }

    private release(): void {
        const next = this.waiting.shift()
        if (next !== undefined) next()
        else this.running--
    }
}
