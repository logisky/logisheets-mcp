/**
 * The session's workbook — the thing that makes this server *memory* rather
 * than a calculator.
 *
 * One MCP session owns one active workbook, held here and persistent across
 * tool calls. Every tool operates on it, so state the agent built in step 3 is
 * still there in step 30. (Multiple named workbooks per session is a later
 * feature; a single active one keeps the tool surface small and the agent's
 * mental model simple.)
 */

import {resolve} from 'node:path'
import {readFile, stat} from 'node:fs/promises'
import {SpreadsheetRuntime, Workbook} from 'logisheets-runtime'
import {liveSteps} from './review.js'

/** The async engine client, as logician's tool handlers consume it. */
export type WorkbookClient = Workbook['client']

export interface OpenResult {
    /** Where the workbook came from. */
    source: 'new' | 'file' | 'bytes'
    /** Absolute path, when opened from (or destined for) a file. */
    path?: string
    /** Sheet names in order. */
    sheets: string[]
    /** Set when opening this file turned review mode on: it holds a review,
     *  and the server was not started in review mode. */
    reviewModeOn?: boolean
}

export interface SaveResult {
    path: string
    bytes: number
}

/** The AppData entry LogiSheets reads and writes (src/core/app-data.ts). */
export const HOST_APP_DATA_NAME = 'logisheets'

interface HostData {
    /** A readable entry, `craftStates` taken out. */
    envelope?: Record<string, unknown>
    /** An entry that is not JSON, kept verbatim. */
    raw?: string
}

export class WorkbookSession {
    private readonly runtime = new SpreadsheetRuntime()
    private active: Workbook | undefined
    /** Tail of the serialization chain — see {@link run}. */
    private lane: Promise<unknown> = Promise.resolve()
    /** Where {@link saveTo} last wrote, so the workbook resource can be named
     *  after the file the human is actually being handed. */
    private lastSaved: string | undefined
    /**
     * Review mode as the server was started: `--review` /
     * LOGISHEETS_MCP_REVIEW. Set by `createServer`.
     */
    public reviewRequested = false
    /**
     * Whether the agent's writes are proposals on the review branch now (see
     * review.ts): when asked for at startup, and whenever the open workbook
     * came with a review of its own — such a file refuses every direct write
     * until someone decides it, so the agent's work can only be more
     * proposals. Follows each {@link open}.
     */
    public review = false
    /** Called when {@link review} changes, so the server can tell the host
     *  its tool list changed. */
    public onReviewChange: ((on: boolean) => void) | undefined
    /**
     * Called when {@link open} replaced the workbook, with the bytes it
     * started from (`undefined` for a new, empty one). Follow mode logs it as
     * the point a follower starts over from. Not called when the open handed
     * back the workbook already active — nothing started over.
     */
    public onOpen: ((base: Uint8Array | undefined) => Promise<void>) | undefined
    /**
     * Each craft's state for the open workbook (`ctx.craftState`), by craft
     * id. Read from the file on {@link open}, written back on every save.
     */
    public readonly craftStates = new Map<string, string>()
    /**
     * The host's AppData entry the open file came with, minus the craft
     * states (held above). Kept so a save writes it back: the engine stores
     * only the AppData a save is given, so saving with none would strip
     * what LogiSheets put there (block colours, craft widgets, craft state)
     * from a file the agent merely edited.
     */
    private hostData: HostData = {}

    /**
     * Run `fn` after everything already queued on this session, and before
     * anything queued later. One workbook, one lane.
     *
     * Tool handlers are read-then-write against shared state: `create_block`
     * asks whether its sheet exists and creates it if not; it asks the engine
     * for a free block id and then claims it. Those are two awaits with a gap
     * in between, and MCP does not promise to serialize requests — JSON-RPC
     * allows pipelining and the SDK dispatches concurrently. Three
     * `create_block` calls in flight at once therefore each saw the sheet
     * missing, each tried to create it, and two failed.
     *
     * Serializing costs nothing here. The engine is a single synchronous WASM
     * instance, so concurrent handlers never bought throughput — they only
     * interleaved. Reads are queued too: a read overlapping a half-applied
     * transaction would report state that never existed.
     *
     * Not reentrant. Wrap once, at the dispatch boundary; a handler that called
     * back into `run` would wait on itself forever.
     */
    public run<T>(fn: () => Promise<T>): Promise<T> {
        // Run `fn` whether or not its predecessor settled cleanly, then keep the
        // lane resolved so one failed tool call can't poison the queue.
        const result = this.lane.then(fn, fn)
        this.lane = result.then(
            () => undefined,
            () => undefined
        )
        return result
    }

    /**
     * The active workbook, created empty on first touch.
     *
     * Lazy creation is deliberate: an agent that dives straight into
     * `create_block` shouldn't fail because it skipped `open_workbook`. The
     * scratchpad simply exists as soon as anything reaches for it.
     */
    public get workbook(): Workbook {
        if (this.active === undefined) {
            this.active = this.runtime.createWorkbook()
        }
        return this.active
    }

    public get client(): WorkbookClient {
        return this.workbook.client
    }

    /**
     * The file this workbook belongs to: where it was last saved, else where it
     * was opened from. Undefined for a scratch workbook that has never been
     * written.
     */
    public get path(): string | undefined {
        return this.lastSaved ?? this.workbook.path
    }

    /** True once a workbook exists — i.e. anything has touched the session. */
    public get isOpen(): boolean {
        return this.active !== undefined
    }

    /**
     * Replace the active workbook.
     *
     * `path` loads a real `.xlsx` from disk; `xlsxBase64` loads one from bytes
     * (for hosts with no shared filesystem); neither starts an empty workbook.
     */
    public async open(opts: {
        path?: string
        xlsxBase64?: string
        name?: string
    }): Promise<OpenResult> {
        if (opts.path !== undefined && opts.xlsxBase64 !== undefined) {
            throw new Error('pass either path or xlsx_base64, not both')
        }

        let next: Workbook
        let source: OpenResult['source']
        let base: Uint8Array | undefined
        if (opts.path !== undefined) {
            next = await this.runtime.loadWorkbook(opts.path)
            source = 'file'
            // Read again rather than trust the engine to hand the bytes back:
            // a follower must start from exactly what was loaded. Only when
            // someone is listening — it costs a second read of the file.
            if (this.onOpen !== undefined) {
                base = await readFile(resolve(opts.path))
            }
        } else if (opts.xlsxBase64 !== undefined) {
            const bytes = Buffer.from(opts.xlsxBase64, 'base64')
            if (bytes.length === 0) {
                throw new Error('xlsx_base64 decoded to zero bytes')
            }
            next = this.runtime.loadWorkbookFromBytes(
                bytes,
                opts.name ?? 'workbook.xlsx'
            )
            source = 'bytes'
            base = bytes
        } else {
            next = this.runtime.createWorkbook()
            source = 'new'
        }

        // Release the workbook being displaced. The runtime dedups loads by
        // path, so re-opening the current file hands back the same handle —
        // closing it then would release the workbook we just "opened".
        const previous = this.active
        this.active = next
        this.lastSaved = undefined
        if (previous !== undefined && previous !== next) {
            this.runtime.close(previous)
        }

        const pending = await liveSteps(next.client)
        const review = this.reviewRequested || pending > 0
        const switched = review !== this.review
        this.review = review
        if (switched) this.onReviewChange?.(review)
        // Re-opening the active file hands back the same handle, edits and
        // all, so its host data stays as it is too.
        if (previous !== next) {
            this.loadHostData(await next.client.getAppData())
            await this.onOpen?.(base)
        }
        return {
            source,
            path: next.path,
            sheets: await this.sheetNames(),
            ...(switched && review ? {reviewModeOn: true} : {}),
        }
    }

    /** Sheet names of the active workbook, in order. */
    public async sheetNames(): Promise<string[]> {
        const infos = await this.workbook.client.getAllSheetInfo()
        if (isErrorMessage(infos)) {
            throw new Error(`getAllSheetInfo failed: ${infos.msg}`)
        }
        return infos.map((s) => s.name)
    }

    /**
     * Write the workbook to `path`, defaulting to where it was opened from.
     * Returns the absolute path actually written and the file size.
     */
    public async saveTo(
        path?: string,
        opts: {resolveBlockRefs?: boolean} = {}
    ): Promise<SaveResult> {
        // `this.path`, not `workbook.path`: a second bare save should go back to
        // wherever the last one went, even for a workbook that started empty.
        const target = path ?? this.path
        if (target === undefined) {
            throw new Error(
                'no path given, and this workbook was not opened from a file — ' +
                    'pass an explicit path'
            )
        }
        const absolute = resolve(target)
        const resolveBlockRefs = opts.resolveBlockRefs ?? false
        await this.workbook.saveAs(
            absolute,
            this.appData(resolveBlockRefs),
            resolveBlockRefs
        )
        this.lastSaved = absolute
        // Size from disk rather than a second `save()` — serializing a whole
        // workbook twice just to report a number is not worth it.
        return {path: absolute, bytes: (await stat(absolute)).size}
    }

    /** Serialize the workbook to base64 `.xlsx` for transports with no shared disk. */
    public exportBase64(resolveBlockRefs = false): {base64: string; bytes: number} {
        const data = this.workbook.save(this.appData(resolveBlockRefs), resolveBlockRefs)
        return {
            base64: Buffer.from(data).toString('base64'),
            bytes: data.length,
        }
    }

    /**
     * How many steps are waiting for review: the agent's proposal, plus any
     * the opened file already carried. 0 when no review is open.
     */
    public pendingSteps(): Promise<number> {
        return liveSteps(this.client)
    }

    /**
     * The AppData string to save the workbook with: the host entry the file
     * came with, with the current craft states. In the shape LogiSheets
     * writes and reads (src/core/app-data.ts in LogiSheets): an envelope
     * `{version, blockManager, craftInteractions, craftStates}`.
     *
     * `forExcel` is the Excel save (`resolve_block_refs`): a one-way export
     * for another spreadsheet, so it carries no host data. That is a choice
     * about what the file is for, not a compatibility need — Excel ignores
     * LogiSheets' own part, which the engine writes either way.
     */
    public appData(forExcel = false): string {
        if (forExcel) return ''
        const {envelope, raw} = this.hostData
        if (this.craftStates.size === 0 && envelope === undefined) {
            // Nothing of ours to add: hand back what came in, unread.
            return raw ?? ''
        }
        // Sorted, so the same state saves to the same bytes.
        const craftStates = Object.fromEntries(
            [...this.craftStates.entries()].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
        )
        return JSON.stringify({version: 1, ...envelope, craftStates})
    }

    /** Take the host entry out of a freshly opened file's AppData. */
    private loadHostData(entries: unknown): void {
        this.hostData = {}
        this.craftStates.clear()
        if (!Array.isArray(entries)) return // an ErrorMessage: no host data
        const entry = (entries as Array<{name?: unknown; data?: unknown}>).find(
            (e) => e.name === HOST_APP_DATA_NAME
        )
        const data = entry?.data
        if (typeof data !== 'string' || data.trim() === '') return
        let parsed: unknown
        try {
            parsed = JSON.parse(data)
        } catch {
            // Not ours to read; still not ours to delete.
            this.hostData = {raw: data}
            return
        }
        if (
            parsed !== null &&
            typeof parsed === 'object' &&
            typeof (parsed as {version?: unknown}).version === 'number'
        ) {
            const {craftStates, ...rest} = parsed as Record<string, unknown>
            this.hostData = {envelope: rest}
            if (craftStates !== null && typeof craftStates === 'object') {
                for (const [id, json] of Object.entries(craftStates)) {
                    if (typeof json === 'string') this.craftStates.set(id, json)
                }
            }
            return
        }
        // Written before the envelope existed: the whole entry is the
        // BlockManager's payload. Saved back as an envelope, which is what
        // LogiSheets itself would do.
        this.hostData = {envelope: {version: 1, blockManager: data}}
    }

    /** Release every engine resource this session holds. */
    public close(): void {
        this.runtime.closeAll()
        this.active = undefined
        this.lastSaved = undefined
        this.hostData = {}
        this.craftStates.clear()
    }
}

/** Local copy of the engine's error-shape guard (avoids a direct engine dep). */
export function isErrorMessage(v: unknown): v is {msg: string; ty: number} {
    return (
        typeof v === 'object' &&
        v !== null &&
        'msg' in v &&
        typeof (v as {msg: unknown}).msg === 'string'
    )
}
