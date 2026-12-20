/**
 * Installed crafts, read from where LogiSheets desktop keeps them.
 *
 * The desktop app installs a craft package into
 * `<app-data>/crafts/<craftId>/` — the package files plus a `record.json`
 * holding the manifest (packages/desktop/src-tauri/src/crafts.rs). This store
 * reads that directory, so a craft the user installed in the app is a craft
 * the agent can use here, with no second install step. It never writes: the
 * app owns the directory.
 *
 * Only crafts with tools are offered (a UI-only craft has nothing to call),
 * and only the tools module is ever loaded — a craft's page and runtime need
 * a browser.
 */

import {readFile, readdir} from 'node:fs/promises'
import {join, resolve, sep} from 'node:path'
import type {
    CraftManifest,
    InstalledCraftStore,
    InstalledCraftSummary,
} from 'logisheets-logician'
import {desktopAppDataDir, desktopAppDataDirs} from './follow.js'

/** `<app-data>/crafts` of the base LogiSheets desktop build. */
export function defaultCraftsDir(): string {
    return join(desktopAppDataDir(), 'crafts')
}

/** `<app-data>/crafts` of every desktop build here (each distribution
 *  installs its own), base build first. */
export function defaultCraftsDirs(): string[] {
    return desktopAppDataDirs().map((d) => join(d, 'crafts'))
}

/** What the record.json the desktop app writes holds. */
interface InstalledCraftRecord {
    craftId: string
    version: string
    manifest: CraftManifest
}

// Same rules as the desktop app's own checks (crafts.rs): an id is one path
// segment, and a package path never climbs out of its craft's directory.
const VALID_ID = /^[A-Za-z0-9][A-Za-z0-9._-]*$/

function validPath(p: string): boolean {
    return (
        p.length > 0 &&
        !p.startsWith('/') &&
        !p.includes('\\') &&
        p.split('/').every((s) => s !== '' && s !== '.' && s !== '..')
    )
}

export interface NodeCraftStoreOptions {
    /**
     * Where crafts are installed: one sub-folder per craft. Defaults to the
     * crafts directory of every desktop build on this machine; a craft in
     * more than one is taken from the first.
     */
    dir?: string | readonly string[]
    /**
     * Host capabilities this server provides (e.g. `dataConnections`). A
     * craft that requires one it lacks is still listed — the model should
     * know it exists — but its description says what is missing.
     */
    capabilities?: ReadonlySet<string>
}

export class NodeCraftStore implements InstalledCraftStore {
    readonly dirs: readonly string[]
    private readonly capabilities: ReadonlySet<string>
    private readonly modules = new Map<string, Promise<Record<string, unknown>>>()

    constructor(opts: NodeCraftStoreOptions = {}) {
        const dir = opts.dir ?? defaultCraftsDirs()
        this.dirs = (typeof dir === 'string' ? [dir] : dir).map((d) => resolve(d))
        this.capabilities = opts.capabilities ?? new Set()
    }

    /** The craft's record and the folder it is installed in. */
    private async record(
        craftId: string
    ): Promise<(InstalledCraftRecord & {root: string}) | undefined> {
        if (!VALID_ID.test(craftId)) return undefined
        for (const dir of this.dirs) {
            const root = join(dir, craftId)
            try {
                const text = await readFile(join(root, 'record.json'), 'utf8')
                const rec = JSON.parse(text) as InstalledCraftRecord
                if (rec.manifest?.craftId === craftId) return {...rec, root}
            } catch {
                // not installed here
            }
        }
        return undefined
    }

    /** Capabilities `manifest` needs that this server does not provide. */
    missing(manifest: CraftManifest): string[] {
        return (manifest.requires ?? []).filter((c) => !this.capabilities.has(c))
    }

    async list(): Promise<InstalledCraftSummary[]> {
        const all = new Set<string>()
        for (const dir of this.dirs) {
            try {
                for (const name of await readdir(dir)) all.add(name)
            } catch {
                // no desktop app here, or nothing installed yet
            }
        }
        const out: InstalledCraftSummary[] = []
        // Sorted, so the model sees the same list every time.
        for (const name of [...all].sort()) {
            // `.staging-<id>` is an install in progress.
            if (name.startsWith('.')) continue
            const m = (await this.record(name))?.manifest
            if (m?.skill === undefined || !(m.tools?.length ?? 0)) continue
            const missing = this.missing(m)
            const when = m.skill.description
            out.push({
                craftId: m.craftId,
                label: m.label,
                description:
                    missing.length === 0
                        ? when
                        : `${when} (Needs ${missing.join(', ')}, which this server does not provide: its tools will say so instead of working.)`,
            })
        }
        return out
    }

    async get(craftId: string): Promise<CraftManifest | undefined> {
        return (await this.record(craftId))?.manifest
    }

    async load(craftId: string, entry: string): Promise<Record<string, unknown>> {
        if (!VALID_ID.test(craftId) || !validPath(entry)) {
            throw new Error(`craft "${craftId}": invalid module path "${entry}"`)
        }
        const rec = await this.record(craftId)
        if (rec === undefined) throw new Error(`craft "${craftId}" is not installed`)
        // Keyed by version: reinstalling a craft while the server runs must
        // not keep serving the old module.
        const key = `${craftId}@${rec.version}/${entry}`
        let mod = this.modules.get(key)
        if (mod === undefined) {
            mod = this.importModule(rec.root, craftId, entry)
            // A failed import is not cached, so fixing the install is enough.
            mod.catch(() => this.modules.delete(key))
            this.modules.set(key, mod)
        }
        return mod
    }

    private async importModule(
        root: string,
        craftId: string,
        entry: string
    ): Promise<Record<string, unknown>> {
        const file = resolve(root, entry)
        if (!file.startsWith(root + sep)) {
            throw new Error(`craft "${craftId}": "${entry}" is outside the craft`)
        }
        // Imported from its text, as the app does with a blob: a craft's tools
        // module is self-contained by construction (craftsmith bundles it with
        // no bare imports), and the installed directory has no package.json,
        // so importing the file by path would leave Node guessing whether it
        // is ESM.
        const text = await readFile(file, 'utf8')
        const url = `data:text/javascript;base64,${Buffer.from(text).toString('base64')}`
        return (await import(url)) as Record<string, unknown>
    }
}

/** The MCP name of a craft tool, or of `skills__use`: prefixed by its
 *  namespace with one underscore (`factor-lab_load_dataset`). */
export function craftToolName(t: {namespace: string; name: string}): string {
    return `${t.namespace}_${t.name}`
}

/**
 * What the server's instructions say about the crafts loaded at start: each
 * one's guidance, which is how its tools are meant to be used.
 *
 * Without it the guidance reaches the agent only as `skills_use`'s answer,
 * and an agent whose tools are already listed has no reason to call that.
 * Read before the server starts, since instructions go out in the MCP
 * handshake. A craft that is not installed, or has no guidance, is left out.
 */
export async function preloadedCraftGuidance(
    store: InstalledCraftStore,
    preload: readonly string[] | 'all'
): Promise<string | undefined> {
    const ids =
        preload === 'all' ? (await store.list()).map((c) => c.craftId) : preload
    const parts: string[] = []
    for (const craftId of ids) {
        const m = await store.get(craftId).catch(() => undefined)
        const guidance = m?.skill?.guidance?.trim()
        if (m === undefined || !guidance) continue
        parts.push(`## ${m.label} (craft \`${craftId}\`)\n\n${guidance}`)
    }
    if (parts.length === 0) return undefined
    return [
        '# Crafts loaded at start',
        '',
        "Their tools are listed with the craft's id as a prefix. Each craft's guidance below is how its tools are meant to be used: follow it. `skills_use` with the craft's id gives it again.",
        '',
        parts.join('\n\n'),
    ].join('\n')
}

/** `LOGISHEETS_MCP_CRAFTS`: unset or `off` → none; `on` → discovery only;
 *  otherwise a comma-separated list of craft ids to load at start (`all`
 *  for every one; the caller resolves it). */
export function craftsFromEnv(
    env: NodeJS.ProcessEnv = process.env
): string[] | undefined {
    const v = env.LOGISHEETS_MCP_CRAFTS?.trim()
    if (v === undefined || v === '' || v === 'off') return undefined
    if (v === 'on') return []
    return parseCraftList(v)
}

export function parseCraftList(v: string): string[] {
    return v
        .split(',')
        .map((s) => s.trim())
        .filter((s) => s !== '')
}
