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
import {desktopAppDataDir} from './follow.js'

/** `<app-data>/crafts` of LogiSheets desktop on this machine. */
export function defaultCraftsDir(): string {
    return join(desktopAppDataDir(), 'crafts')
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
    /** Defaults to the desktop app's crafts directory. */
    dir?: string
    /**
     * Host capabilities this server provides (e.g. `dataConnections`). A
     * craft that requires one it lacks is still listed — the model should
     * know it exists — but its description says what is missing.
     */
    capabilities?: ReadonlySet<string>
}

export class NodeCraftStore implements InstalledCraftStore {
    readonly dir: string
    private readonly capabilities: ReadonlySet<string>
    private readonly modules = new Map<string, Promise<Record<string, unknown>>>()

    constructor(opts: NodeCraftStoreOptions = {}) {
        this.dir = resolve(opts.dir ?? defaultCraftsDir())
        this.capabilities = opts.capabilities ?? new Set()
    }

    private async record(craftId: string): Promise<InstalledCraftRecord | undefined> {
        if (!VALID_ID.test(craftId)) return undefined
        try {
            const text = await readFile(join(this.dir, craftId, 'record.json'), 'utf8')
            const rec = JSON.parse(text) as InstalledCraftRecord
            return rec.manifest?.craftId === craftId ? rec : undefined
        } catch {
            return undefined
        }
    }

    /** Capabilities `manifest` needs that this server does not provide. */
    missing(manifest: CraftManifest): string[] {
        return (manifest.requires ?? []).filter((c) => !this.capabilities.has(c))
    }

    async list(): Promise<InstalledCraftSummary[]> {
        let names: string[]
        try {
            names = await readdir(this.dir)
        } catch {
            return [] // no desktop app here, or nothing installed yet
        }
        const out: InstalledCraftSummary[] = []
        // Sorted, so the model sees the same list every time.
        for (const name of names.sort()) {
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
            mod = this.importModule(craftId, entry)
            // A failed import is not cached, so fixing the install is enough.
            mod.catch(() => this.modules.delete(key))
            this.modules.set(key, mod)
        }
        return mod
    }

    private async importModule(
        craftId: string,
        entry: string
    ): Promise<Record<string, unknown>> {
        const root = join(this.dir, craftId)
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
