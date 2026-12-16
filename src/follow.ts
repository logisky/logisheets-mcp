/**
 * Follow mode: broadcast each completed tool call's edits, so LogiSheets
 * desktop can replay them and the person watching sees the agent work.
 *
 * The agent's workbook lives here, in this process; the desktop app only ever
 * watches. After every tool call that changed the workbook, the transactions
 * it applied are appended as one line to a session log, together with the
 * agent's one sentence on why. The desktop app reads the log as it grows and
 * applies the same transactions to its own copy, so its history panel holds
 * the agent's steps — something reloading a saved .xlsx could never give,
 * since plain history is not part of the file.
 *
 * The log is a directory per session:
 *
 *   <dir>/<session>/session.json   who, which engine, which process
 *   <dir>/<session>/steps.jsonl    one record per line, append only
 *   <dir>/<session>/base-<n>.xlsx  where the workbook started over
 *   <dir>/<session>/snap-<n>.xlsx  periodic full copies
 *
 * A file rather than a socket: the agent's host spawns this process and owns
 * its stdio, the desktop's web page cannot open a socket, and a log outlives
 * both — a follower can start late, restart, or replay the whole session
 * after it ended. Record shapes and replay live in follow-replay.ts.
 *
 * What is recorded is what reached the workbook's main line, and nothing else:
 *
 *   - transactions the engine accepted, not ones it refused;
 *   - not temp-branch writes — only dry runs (`preview_changes`, `goal_seek`)
 *     write there in follow mode, and they discard what they wrote;
 *   - undo and redo, which are not transactions but move the main line.
 *
 * Follow mode and review mode exclude each other: a review is decided by a
 * person editing the workbook, and a follower cannot edit.
 */

import {randomUUID} from 'node:crypto'
import {appendFile, mkdir, readdir, rm, stat, writeFile} from 'node:fs/promises'
import {readdirSync, readFileSync} from 'node:fs'
import {createRequire} from 'node:module'
import {homedir} from 'node:os'
import {basename, dirname, join} from 'node:path'
import {
    FOLLOW_PROTOCOL,
    historyMark,
    stepCheck,
    type FollowClient,
    type FollowOp,
    type FollowRecord,
    type FollowSessionInfo,
    type FollowStep,
    type FollowTransaction,
} from './follow-replay.js'
import type {WorkbookClient} from './session.js'

/** Take a full copy every this many steps, for a follower to restart from. */
export const SNAPSHOT_EVERY = 50
/** Sessions kept when cleaning up: the newest this many… */
export const KEEP_SESSIONS = 20
/** …and any younger than this. */
export const KEEP_MS = 30 * 24 * 60 * 60 * 1000

/**
 * The desktop app's data directory. Each distribution is its own app with
 * its own directory (the Chinese build is `com.logisheets.desktop.zh`, see
 * crafts.config.json); this is the base one, where every build of the app
 * looks for sessions to follow.
 */
export function desktopAppDataDir(
    platform: NodeJS.Platform = process.platform,
    env: Record<string, string | undefined> = process.env
): string {
    const id = 'com.logisheets.desktop'
    if (platform === 'darwin') {
        return join(homedir(), 'Library', 'Application Support', id)
    }
    if (platform === 'win32') {
        return join(env.APPDATA ?? join(homedir(), 'AppData', 'Roaming'), id)
    }
    return join(env.XDG_DATA_HOME ?? join(homedir(), '.local', 'share'), id)
}

/**
 * The data directory of every LogiSheets desktop build on this machine: the
 * base one first, then `com.logisheets.desktop.<dist>` ones, sorted. The base
 * one is listed even when it does not exist.
 */
export function desktopAppDataDirs(
    platform: NodeJS.Platform = process.platform,
    env: Record<string, string | undefined> = process.env
): string[] {
    const base = desktopAppDataDir(platform, env)
    const parent = dirname(base)
    const prefix = `${basename(base)}.`
    let others: string[] = []
    try {
        others = readdirSync(parent)
            .filter((n) => n.startsWith(prefix) && n.length > prefix.length)
            .sort()
            .map((n) => join(parent, n))
    } catch {
        // no data directory at all
    }
    return [base, ...others]
}

/** Where session logs go unless told otherwise. */
export function defaultFollowDir(): string {
    return join(desktopAppDataDir(), 'follow')
}

/**
 * Read the follow switch from the environment: `on` for the default
 * directory, a path for another, off when unset.
 */
export function followDirFromEnv(
    env: Record<string, string | undefined> = process.env
): string | undefined {
    const raw = env.LOGISHEETS_MCP_FOLLOW?.trim()
    if (raw === undefined || raw === '') return undefined
    const lower = raw.toLowerCase()
    if (['0', 'false', 'off', 'no'].includes(lower)) return undefined
    if (['1', 'true', 'on', 'yes'].includes(lower)) return defaultFollowDir()
    return raw
}

/**
 * The version of the engine that produced the transactions. Read from the
 * installed logisheets-runtime package: a follower replays them with its own
 * engine, and must refuse when the two differ in a way that changes what a
 * transaction means.
 */
export function engineVersion(): string {
    const require = createRequire(import.meta.url)
    let dir = dirname(require.resolve('logisheets-runtime'))
    for (;;) {
        try {
            const pkg = JSON.parse(
                readFileSync(join(dir, 'package.json'), 'utf8')
            ) as {name?: string; version?: string}
            if (pkg.name === 'logisheets-runtime' && pkg.version) {
                return pkg.version
            }
        } catch {
            // no package.json at this level; keep climbing
        }
        const up = dirname(dir)
        if (up === dir) return 'unknown'
        dir = up
    }
}

type Rpc = (...args: unknown[]) => Promise<unknown>

function isRejected(effect: unknown): boolean {
    if (typeof effect !== 'object' || effect === null) return true
    const e = effect as {msg?: unknown; status?: {type?: unknown}}
    return typeof e.msg === 'string' || e.status?.type === 'err'
}

/**
 * The session log on disk. Created lazily: a session that never changes the
 * workbook leaves nothing behind.
 */
export class FollowLog {
    public readonly session = randomUUID()
    private seq = 0
    private bases = 0
    private steps = 0
    private ready: Promise<void> | undefined
    private stopped = false

    public constructor(
        public readonly root: string,
        private readonly header: () => Omit<
            FollowSessionInfo,
            'protocol' | 'session' | 'startedAt'
        >,
        private readonly now: () => number = Date.now
    ) {}

    public get dir(): string {
        return join(this.root, this.session)
    }

    /** True once the log no longer takes records. */
    public get closed(): boolean {
        return this.stopped
    }

    private init(): Promise<void> {
        this.ready ??= (async () => {
            await mkdir(this.dir, {recursive: true})
            const info: FollowSessionInfo = {
                protocol: FOLLOW_PROTOCOL,
                session: this.session,
                startedAt: this.now(),
                ...this.header(),
            }
            await writeFile(
                join(this.dir, 'session.json'),
                `${JSON.stringify(info, null, 2)}\n`
            )
            await writeFile(join(this.dir, 'steps.jsonl'), '')
        })()
        return this.ready
    }

    /**
     * Append one record. A record is one `appendFile` of one line, so a
     * reader sees it whole or (mid-write) without its newline yet — which
     * the reader treats as not there.
     */
    private async append(record: FollowRecord): Promise<void> {
        await this.init()
        await appendFile(
            join(this.dir, 'steps.jsonl'),
            `${JSON.stringify(record)}\n`
        )
    }

    /**
     * The workbook started over: an opened file, or a new empty one, as the
     * bytes it starts from. Always a file: a follower cannot be trusted to
     * make an empty workbook identical to this engine's.
     */
    public async reset(base: Uint8Array): Promise<void> {
        if (this.stopped) return
        this.starting = undefined
        await this.init()
        const file = `base-${++this.bases}.xlsx`
        await writeFile(join(this.dir, file), base)
        await this.append({seq: ++this.seq, at: this.now(), op: 'reset', base: file})
    }

    /** True until a base is logged: {@link prime} must then be told the
     *  workbook's bytes before each call. */
    public get needsBase(): boolean {
        return this.bases === 0 && !this.stopped
    }

    /**
     * Where the workbook stands before a call, for a log that has no base
     * yet — the scratch workbook the agent wrote into without opening one.
     * Kept in memory; logged as a reset only before the first step, so a
     * session that changes nothing still leaves nothing behind.
     */
    public prime(base: Uint8Array): void {
        if (this.needsBase) this.starting = base
    }

    private starting: Uint8Array | undefined

    /** Record one completed tool call, then a snapshot when one is due. */
    public async step(
        step: Omit<FollowStep, 'seq' | 'at'>,
        snapshot: () => Uint8Array
    ): Promise<void> {
        if (this.stopped) return
        if (this.starting !== undefined) await this.reset(this.starting)
        await this.append({seq: ++this.seq, at: this.now(), ...step})
        if (++this.steps % SNAPSHOT_EVERY === 0) {
            const seq = ++this.seq
            const file = `snap-${seq}.xlsx`
            await writeFile(join(this.dir, file), snapshot())
            await this.append({seq, at: this.now(), op: 'snapshot', file})
        }
    }

    /** No more records. Writes the end marker only if the log exists. */
    public async end(reason: 'shutdown' | 'review'): Promise<void> {
        if (this.stopped) return
        this.stopped = true
        if (this.ready === undefined) return
        await this.ready
        await appendFile(
            join(this.dir, 'steps.jsonl'),
            `${JSON.stringify({seq: ++this.seq, at: this.now(), op: 'end', reason})}\n`
        )
    }

    /**
     * Drop old sessions: keep the newest {@link KEEP_SESSIONS}, and any
     * younger than {@link KEEP_MS}. Never this session's own directory.
     */
    public async prune(): Promise<void> {
        let names: string[]
        try {
            names = await readdir(this.root)
        } catch {
            return
        }
        const dated: Array<{name: string; mtime: number}> = []
        for (const name of names) {
            if (name === this.session) continue
            try {
                const s = await stat(join(this.root, name, 'session.json'))
                dated.push({name, mtime: s.mtimeMs})
            } catch {
                // not a session directory; leave it alone
            }
        }
        dated.sort((a, b) => b.mtime - a.mtime)
        const cutoff = this.now() - KEEP_MS
        for (const {name, mtime} of dated.slice(KEEP_SESSIONS)) {
            if (mtime < cutoff) {
                await rm(join(this.root, name), {recursive: true, force: true})
            }
        }
    }
}

/**
 * Records what one tool call does to the workbook.
 *
 * `wrap` hands the tool a client that applies every call as usual and keeps a
 * note of the ones that changed the main line; `finish` turns the notes into
 * one log record. One recorder serves the whole session, one call at a time —
 * calls are serialized by the session's lane, so there is never a second call
 * in flight to mix notes with.
 */
export class StepRecorder {
    private ops: FollowOp[] = []
    private mark = 0

    public constructor(public readonly log: FollowLog) {}

    /** Start a call: forget the last one's notes and remember where the
     *  history stood, for the check. */
    public async begin(client: WorkbookClient): Promise<void> {
        this.ops = []
        this.mark = await historyMark(client as unknown as FollowClient)
    }

    /** The client the tool runs with. */
    public wrap(client: WorkbookClient): WorkbookClient {
        const record = (tx: FollowTransaction, effect: unknown): void => {
            if (tx.temp || isRejected(effect)) return
            // A plain copy: the log must hold the transaction as it was sent,
            // not an object the engine or the caller might still touch.
            this.ops.push({op: 'tx', tx: JSON.parse(JSON.stringify(tx)) as FollowTransaction})
        }
        const handle =
            (method: 'handleTransaction' | 'handleTransactionWithoutEvents') =>
            async (params: {transaction: FollowTransaction}, ...rest: unknown[]) => {
                const fn = (client as unknown as Record<string, Rpc>)[method]!
                const effect: unknown = await fn.call(client, params, ...rest)
                record(params.transaction, effect)
                return effect
            }
        const move = (op: 'undo' | 'redo') => async (...args: unknown[]) => {
            const fn = (client as unknown as Record<string, Rpc>)[op]!
            const done: unknown = await fn.call(client, ...args)
            if (done === true) this.ops.push({op})
            return done
        }
        const overrides: Record<string, unknown> = {
            handleTransaction: handle('handleTransaction'),
            handleTransactionWithoutEvents: handle('handleTransactionWithoutEvents'),
            undo: move('undo'),
            redo: move('redo'),
        }
        // The Node client is itself a Proxy where every property is an RPC,
        // so this one must not `Reflect.get` through it blindly: properties
        // are looked up by name and bound, nothing more.
        return new Proxy(client as object, {
            get(target, prop, receiver) {
                if (typeof prop === 'string' && prop in overrides) {
                    return overrides[prop]
                }
                const v: unknown = Reflect.get(target, prop, receiver)
                return typeof v === 'function' ? v.bind(target) : v
            },
        }) as WorkbookClient
    }

    /** A craft replaced its state during this call. */
    public craftState(craftId: string, json: string): void {
        this.ops.push({op: 'craftState', craftId, json})
    }

    /**
     * End a call: write its record if it changed anything. A call that failed
     * after some writes landed is recorded too — those writes are in the
     * workbook, and the follower must hold what the agent holds.
     */
    public async finish(
        client: WorkbookClient,
        call: {tool: string; intent?: string; failed: boolean},
        snapshot: () => Uint8Array
    ): Promise<void> {
        const ops = this.ops
        this.ops = []
        if (ops.length === 0) return
        const moved = ops.some((o) => o.op === 'undo' || o.op === 'redo')
        const check = moved
            ? undefined
            : await stepCheck(client as unknown as FollowClient, this.mark)
        await this.log.step(
            {
                tool: call.tool,
                ...(call.intent !== undefined && call.intent !== ''
                    ? {intent: call.intent}
                    : {}),
                ...(call.failed ? {failed: true as const} : {}),
                ops,
                ...(check !== undefined ? {check} : {}),
            },
            snapshot
        )
    }
}
