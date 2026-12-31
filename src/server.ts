/**
 * The MCP shell: logician tools in, MCP protocol out.
 *
 * We use the SDK's low-level `Server` rather than `McpServer` on purpose.
 * `McpServer.registerTool` wants Zod schemas, while logician tools already
 * carry hand-written JSON Schema — which is what MCP puts on the wire anyway.
 * Going low-level passes those straight through instead of round-tripping them
 * through a Zod translation layer.
 */

import {readFileSync} from 'node:fs'
import {dirname, join} from 'node:path'
import {fileURLToPath} from 'node:url'
import {Server} from '@modelcontextprotocol/sdk/server/index.js'
import {
    CallToolRequestSchema,
    ListResourcesRequestSchema,
    ListToolsRequestSchema,
    ReadResourceRequestSchema,
} from '@modelcontextprotocol/sdk/types.js'
import type {
    CallToolResult,
    Tool as McpTool,
} from '@modelcontextprotocol/sdk/types.js'
import {makeCraftSkillTools, ToolRegistry} from 'logisheets-logician'
import type {
    CraftStateAccess,
    InstalledCraftStore,
    Tool,
    ToolContext,
    ToolDataConnections,
} from 'logisheets-logician'
import {WorkbookSession} from './session.js'
import {DEFAULT_SCRATCH_LIMIT, ScratchPool} from './scratch.js'
import {craftToolName} from './crafts.js'
import {mcpName, selectTools, toolModeFromEnv, type ToolMode} from './surface.js'
import {validateToolInput} from './validate.js'
import {
    TOOLS_YIELDING_WORKBOOK,
    WORKBOOK_URI,
    XLSX_MIME,
} from './lifecycle.js'
import {
    makesSteps,
    REVIEW_INSTRUCTIONS,
    reviewModeFromEnv,
    agentAuthor,
    liveSteps,
    splitIntent,
    stepClient,
    withIntent,
} from './review.js'
import {
    engineVersion,
    followDirFromEnv,
    FollowLog,
    StepRecorder,
} from './follow.js'

export const SERVER_NAME = 'logisheets'

/**
 * The server's version, read from the package rather than restated here.
 *
 * It goes out in the MCP `initialize` handshake and in `--version`, so a second
 * copy is a copy that drifts — this one sat at `0.1.0` while the package went
 * to 0.4.x, telling every host the wrong thing.
 *
 * Both `src/server.ts` under vitest and the built `dist/server.js` sit one
 * directory below the package root, so the same relative path finds
 * package.json either way. npm always ships it, so a read that fails means a
 * broken install and should say so at startup rather than later.
 */
function readVersion(): string {
    const path = join(
        dirname(fileURLToPath(import.meta.url)),
        '..',
        'package.json'
    )
    let raw: string
    try {
        raw = readFileSync(path, 'utf8')
    } catch (err) {
        throw new Error(
            `cannot read ${path} for the server version: ${
                err instanceof Error ? err.message : String(err)
            }`
        )
    }
    const {version} = JSON.parse(raw) as {version?: unknown}
    if (typeof version !== 'string' || version === '') {
        throw new Error(`${path} has no usable "version"`)
    }
    return version
}

export const SERVER_VERSION = readVersion()

/**
 * How the agent should approach this server. Sent as MCP `instructions`, so a
 * host can put it in front of the model before it starts guessing.
 */
export const INSTRUCTIONS = [
    'A real, Excel-compatible spreadsheet engine you can compute in and remember in.',
    '',
    'Four things it is for:',
    '  1. Arithmetic you should not do yourself. Write a formula and let the engine evaluate it — `eval_formula` for a one-off, or store the formula in a cell so it keeps recalculating.',
    '  2. Structured memory that survives the whole task. A *block* is a named table; you address its cells by (block name, row key, field name), never by A1 coordinates. Inserting rows never breaks a reference, so you can keep building without tracking where anything sits.',
    '  3. Summaries the engine derives, not ones you compute. `create_analysis_block` adds a totals row under a table; `create_pivot` cross-tabulates it into one number per group. You declare the recipe — which fields, which function — and the engine generates every formula, so the summary survives a field being renamed and follows rows being added. Do not read a table into your context to add it up; the answer you would write down is a constant, and it is wrong as soon as the next row lands.',
    '  4. Charts that stay live. `chart_from_block` plots a block by field name and the chart follows the data — rows added later appear on their own. Never draw a picture of the numbers; make the workbook hold the chart, so it redraws when the human changes an assumption in Excel.',
    '',
    'Everything derived is still a block, so a total or one cell of a pivot is addressable with BLOCKREF and can feed the next calculation. One caveat, and it matters: a pivot\'s numbers are live but its shape is not — rows and columns for values that appear later do not add themselves. `describe_block` says when a pivot has fallen behind; `refresh_pivot` fixes it. A stale pivot shows correct numbers with whole groups missing, which is not something you can spot by looking.',
    '',
    'The loop: `list_blocks` to see what you have, `create_block` to open a structured workspace, `add_block_rows` / `set_block_cells` to fill it, formulas for the math, `describe_block` to read results back, `save_workbook` to hand the human a real .xlsx.',
    '',
    'Prefer blocks over raw cells. `get_cells` / `set_cells` exist for data that genuinely has no structure.',
    '',
    'Write down what a block is for — a sentence on `create_block`, or `set_block_description` afterwards. `describe_block` gives it back, so it is what the next session (yours or someone else\'s) reads instead of guessing the meaning from column names.',
].join('\n')

export interface CreateServerOptions {
    /** Reuse an existing session (tests, embedding). Defaults to a fresh one. */
    session?: WorkbookSession
    /** Override the tool surface; defaults to `LOGISHEETS_MCP_TOOLS` or `core`. */
    mode?: ToolMode
    /**
     * Put every write on the review branch instead of the workbook, for a
     * person to accept in LogiSheets. Defaults to `LOGISHEETS_MCP_REVIEW`,
     * else off. See review.ts.
     */
    review?: boolean
    /**
     * Broadcast every completed tool call's edits to a session log under this
     * directory, for LogiSheets desktop to replay (see follow.ts). Defaults to
     * `LOGISHEETS_MCP_FOLLOW`, else off. Cannot be combined with `review`.
     */
    follow?: string
    /**
     * Offer installed crafts' tools. `skills_discover` lists what `store`
     * holds and `skills_use` loads one craft's tools into the list; the ids
     * in `preload` (or every listed craft, for `'all'`) are loaded before the
     * first listing. Off when absent.
     */
    crafts?: {
        store: InstalledCraftStore
        preload?: readonly string[] | 'all'
        /**
         * Added to the instructions: the preloaded crafts' guidance, from
         * {@link preloadedCraftGuidance} (async, so the caller reads it before
         * the server starts).
         */
        guidance?: string
    }
    /**
     * The user's database connections, for craft tools that query them.
     * Absent means this server has no `dataConnections` capability.
     */
    dataConnections?: ToolDataConnections
    /**
     * How many scratch workbooks craft tools may have open at once, each in
     * an engine of its own (see scratch.ts). Defaults to
     * {@link DEFAULT_SCRATCH_LIMIT}; LOGISHEETS_MCP_SCRATCH_ENGINES in the CLI.
     */
    scratchEngines?: number
    /**
     * Where tool progress lines go. Defaults to stderr — on the stdio
     * transport, stdout carries JSON-RPC frames and writing anything else
     * there corrupts the stream.
     */
    log?: (msg: string) => void
}

export interface CreatedServer {
    server: Server
    session: WorkbookSession
    /** Every tool the server can expose, by MCP name. The review tools
     *  among them are listed only while review mode is on. */
    tools: Map<string, Tool>
    /** The session log, when following is on. */
    follow?: FollowLog
    /** Craft tools' scratch workbooks. `closeAll` on shutdown. */
    scratch: ScratchPool
}

/** Translate a logician tool into its MCP wire description. */
function toMcpTool(t: Tool, askIntent: boolean, name: string): McpTool {
    // In review and follow mode a write is a step someone will read, so the
    // model is asked to say what it is for.
    const declared =
        askIntent && makesSteps(t) ? withIntent(t.inputSchema) : t.inputSchema
    // logician declares `required` readonly; the wire type wants it mutable.
    const {required, ...schema} = declared
    return {
        // logician namespaces tools (`build__create_block`) to keep crafts from
        // colliding. MCP hosts already prefix by server, so the namespace would
        // just be noise in the model's context — `mcpName` drops it, except
        // where the bare name would be ambiguous. Names are asserted unique
        // below.
        name,
        description: t.description,
        // Spread first: a tool's own `type` must not shadow 'object', which is
        // what MCP requires at the top level of a tool's input schema.
        inputSchema: {
            ...schema,
            type: 'object',
            ...(required !== undefined ? {required: [...required]} : {}),
        },
        annotations: {
            readOnlyHint: !t.mutates,
            // logician's 'destructive' policy marks the tools that discard data
            // (clear a block, delete rows/sheets) rather than merely write.
            destructiveHint: t.confirmation === 'destructive',
        },
    }
}

/**
 * Build the server. Nothing is started — hand the result to a transport.
 */
export function createServer(opts: CreateServerOptions = {}): CreatedServer {
    const session = opts.session ?? new WorkbookSession()
    // Scratch files go next to the workbook they belong to.
    const scratch = new ScratchPool({
        limit: opts.scratchEngines ?? DEFAULT_SCRATCH_LIMIT,
        folder: () =>
            session.path !== undefined ? dirname(session.path) : process.cwd(),
    })
    const mode = opts.mode ?? toolModeFromEnv()
    const review = opts.review ?? reviewModeFromEnv()
    const followDir = opts.follow ?? followDirFromEnv()
    if (followDir !== undefined && review) {
        throw new Error(
            'follow mode and review mode cannot be combined: a review is decided by editing the workbook, and a follower only watches'
        )
    }
    // The lifecycle tools read it off the session: saving a review is a
    // different promise to the human than saving a finished workbook. It can
    // also come on later, when an opened file holds a review (see
    // WorkbookSession.review), so everything below reads it from there.
    session.reviewRequested = review
    session.review = review
    const log = opts.log ?? ((msg: string) => process.stderr.write(`${msg}\n`))

    const tools = new Map<string, Tool>()
    for (const t of selectTools(session, mode)) {
        const name = mcpName(t)
        if (tools.has(name)) {
            throw new Error(
                `two tools share the MCP name "${name}" — namespaces differ but names must be unique`
            )
        }
        tools.set(name, t)
    }

    const server = new Server(
        {name: SERVER_NAME, version: SERVER_VERSION},
        {
            // The list changes when review mode comes on with an opened file:
            // writes gain `intent`, and the review tools appear.
            capabilities: {tools: {listChanged: true}, resources: {}},
            instructions: [
                INSTRUCTIONS,
                ...(review ? [REVIEW_INSTRUCTIONS] : []),
                ...(opts.crafts?.guidance ? [opts.crafts.guidance] : []),
            ].join('\n\n'),
        }
    )

    // The workbook as a resource. This is how the finished file reaches the
    // human: `save_workbook` returns a link, and a host that wants the bytes
    // reads them here — outside the model's context, so a 200 KB workbook costs
    // the conversation nothing.
    session.onReviewChange = () => {
        // A host that does not follow list changes still learns of the switch
        // from open_workbook's result; this is for the ones that do.
        void server.sendToolListChanged().catch(() => undefined)
    }

    // Craft state, per craft, belongs to the open workbook: the session
    // reads it from the file and writes it back on save.
    const craftStates = session.craftStates

    // Follow mode: one recorder for the session, writing one log.
    let recorder: StepRecorder | undefined
    let followLog: FollowLog | undefined
    if (followDir !== undefined) {
        followLog = new FollowLog(followDir, () => ({
            author: agentAuthor(server.getClientVersion()),
            engine: engineVersion(),
            server: SERVER_VERSION,
            pid: process.pid,
        }))
        recorder = new StepRecorder(followLog)
        const followed = followLog
        void followed.prune().catch(() => undefined)
        session.onOpen = async (base) => {
            // An opened file can carry a review, which switches review mode
            // on by itself; from then on writes are proposals the follower
            // could not replay, so the broadcast stops there.
            if (session.review) {
                await followed.end('review')
                return
            }
            // A new workbook is logged as its bytes too (see FollowLog.reset).
            await followed.reset(base ?? session.workbook.save(session.appData()))
        }
    }
    const following = (): boolean =>
        recorder !== undefined && !recorder.log.closed && !session.review
    // Asked for while the server is in follow mode at all, even once the log
    // has ended: the agent's copy of the tool list still carries `intent`,
    // and refusing it would turn every later write into an error.
    const askIntent = (): boolean => session.review || recorder !== undefined

    server.setRequestHandler(ListResourcesRequestSchema, async () => {
        if (!session.isOpen) return {resources: []}
        return {
            resources: [
                {
                    uri: WORKBOOK_URI,
                    name: session.path ?? 'workbook.xlsx',
                    title: 'The active workbook',
                    description:
                        'The workbook this session is working in, serialized as a real .xlsx.',
                    mimeType: XLSX_MIME,
                    // Marked for the human: it is a file to open, not text to
                    // reason over.
                    annotations: {audience: ['user']},
                },
            ],
        }
    })

    server.setRequestHandler(ReadResourceRequestSchema, async (request) => {
        if (request.params.uri !== WORKBOOK_URI) {
            throw new Error(`unknown resource: ${request.params.uri}`)
        }
        // Serialize through the same lane as the tools, so a read can't observe
        // a half-applied transaction.
        const {base64, bytes} = await session.run(async () =>
            session.exportBase64()
        )
        return {
            contents: [
                {
                    uri: WORKBOOK_URI,
                    mimeType: XLSX_MIME,
                    blob: base64,
                    _meta: {bytes},
                },
            ],
        }
    })

    // Crafts. Their tools join the list as the agent loads them, so the
    // list changes mid-session; hosts that follow list changes see them at
    // once, and `skills_use` names them for the ones that do not.
    const craftState = (craftId: string): CraftStateAccess => ({
        get: () => craftStates.get(craftId),
        set: (json) => {
            craftStates.set(craftId, json)
            // A follower holds craft state too: it is what a craft's page
            // shows when the person opens it.
            if (following()) recorder?.craftState(craftId, json)
        },
    })
    let craftsReady: Promise<void> = Promise.resolve()
    if (opts.crafts !== undefined) {
        const registry = new CraftRegistry((t) => {
            // Prefixed by the craft, so a craft tool can never shadow a core
            // one, and the agent can tell whose tool it is calling.
            const name = craftToolName(t)
            if (tools.has(name)) {
                log(`crafts: "${name}" is already a tool; not loading it again`)
                return
            }
            tools.set(name, t)
            void server.sendToolListChanged().catch(() => undefined)
        })
        registry.registerMany(
            makeCraftSkillTools(opts.crafts.store, registry, {
                craftState,
                // So the names in its descriptions and answers are the ones
                // listed here.
                toolName: craftToolName,
            })
        )
        const use = registry.get('skills__use')
        const wanted = opts.crafts.preload ?? []
        const store = opts.crafts.store
        if (use !== undefined && wanted.length > 0) {
            craftsReady = (async () => {
                const preload =
                    wanted === 'all'
                        ? (await store.list()).map((c) => c.craftId)
                        : wanted
                for (const craftId of preload) {
                    try {
                        await use.handler(
                            {craftId},
                            {
                                workbook: session.client,
                                signal: new AbortController().signal,
                                confirm: async () => true,
                                log,
                            }
                        )
                    } catch (err) {
                        log(
                            `crafts: could not load "${craftId}": ${
                                err instanceof Error ? err.message : String(err)
                            }`
                        )
                    }
                }
            })()
        }
    }

    server.setRequestHandler(ListToolsRequestSchema, async () => {
        await craftsReady
        return {
            tools: [...tools.entries()]
                .filter(([, t]) => session.review || t.namespace !== 'review')
                .map(([name, t]) => toMcpTool(t, askIntent(), name)),
        }
    })

    server.setRequestHandler(
        CallToolRequestSchema,
        async (request, extra): Promise<CallToolResult> => {
            await craftsReady
            const tool = tools.get(request.params.name)
            if (tool === undefined) {
                return {
                    content: [
                        {type: 'text', text: `unknown tool: ${request.params.name}`},
                    ],
                    isError: true,
                }
            }

            // Check arguments against the tool's declared schema first. Nothing
            // else does — the SDK passes `arguments` through untouched — so a
            // wrong parameter name would otherwise surface as whatever
            // TypeError the handler happens to throw, naming neither the tool
            // nor the parameter the agent got wrong.
            // The intent is ours, not the tool's: take it off before the
            // tool's own schema judges the rest.
            if (tool.namespace === 'review' && !session.review) {
                return {
                    content: [
                        {
                            type: 'text',
                            text: `${request.params.name}: no review is open — the workbook holds no proposed steps.`,
                        },
                    ],
                    isError: true,
                }
            }
            const steps = session.review && makesSteps(tool)
            const follow = following()
            const {args, intent} =
                steps || (askIntent() && makesSteps(tool))
                    ? splitIntent(request.params.arguments)
                : {args: request.params.arguments ?? {}, intent: undefined}
            const invalid = validateToolInput(tool, args)
            if (invalid !== undefined) {
                return {
                    content: [{type: 'text', text: invalid}],
                    isError: true,
                }
            }

            const ctx: ToolContext = {
                // In review mode, the one place a write is routed onto the
                // branch — every tool write passes through this client.
                // Filled in inside the lane, where the step count it starts
                // from cannot move under it.
                workbook: session.client,
                signal: extra.signal,
                // The MCP host owns approval: it decided to dispatch this call,
                // and a server-side prompt has nobody to ask. Mutating tools
                // are flagged via annotations so the host can gate them there.
                confirm: async () => true,
                log,
                ...(opts.dataConnections !== undefined
                    ? {dataConnections: opts.dataConnections}
                    : {}),
                scratchWorkbooks: scratch,
            }

            try {
                // One workbook, one lane. Handlers read state and then write it
                // across an await, and the host may have several calls in
                // flight, so without this they interleave and lose. See
                // WorkbookSession.run.
                const result = await session.run(async () => {
                    if (steps) {
                        ctx.workbook = stepClient(
                            session.client,
                            tool,
                            intent,
                            await liveSteps(session.client),
                            agentAuthor(server.getClientVersion())
                        )
                    }
                    // Lifecycle tools are not recorded as steps: opening a
                    // file is logged as a fresh start by the session itself,
                    // and saving changes nothing.
                    if (!follow || recorder === undefined || tool.namespace === 'workbook') {
                        return tool.handler(args, ctx)
                    }
                    const rec = recorder
                    if (rec.log.needsBase) {
                        rec.log.prime(session.workbook.save(session.appData()))
                    }
                    await rec.begin(session.client)
                    ctx.workbook = rec.wrap(session.client)
                    let failed = true
                    try {
                        const r = await tool.handler(args, ctx)
                        failed = r.canceled === true
                        return r
                    } finally {
                        // Inside the lane, before the result goes back: by the
                        // time the agent hears the call is done, the step is
                        // in the log.
                        await rec
                            .finish(
                                session.client,
                                {tool: request.params.name, intent, failed},
                                () => session.workbook.save(session.appData())
                            )
                            .catch((err: unknown) =>
                                log(
                                    `follow: could not record ${request.params.name}: ${
                                        err instanceof Error ? err.message : String(err)
                                    }`
                                )
                            )
                    }
                })
                if (result.canceled === true) {
                    return {
                        content: [{type: 'text', text: 'canceled'}],
                        isError: true,
                    }
                }
                const content: CallToolResult['content'] = []
                if (result.display !== undefined && result.display !== '') {
                    content.push({type: 'text', text: result.display})
                }
                if (result.data !== undefined) {
                    content.push({
                        type: 'text',
                        text: JSON.stringify(result.data),
                    })
                }
                if (content.length === 0) {
                    content.push({type: 'text', text: 'ok'})
                }
                // Hand back a reference to the file, not the file. The host can
                // turn this into a download for the human; the model just sees a
                // short link.
                if (TOOLS_YIELDING_WORKBOOK.has(tool.name)) {
                    content.push({
                        type: 'resource_link',
                        uri: WORKBOOK_URI,
                        name: session.path ?? 'workbook.xlsx',
                        mimeType: XLSX_MIME,
                        description:
                            'The saved workbook. Read this resource to get the .xlsx bytes.',
                        annotations: {audience: ['user']},
                    })
                }
                return {content}
            } catch (err) {
                // Tool failures are results, not protocol errors: the agent
                // should see the message and get a chance to correct itself.
                return {
                    content: [
                        {
                            type: 'text',
                            text: err instanceof Error ? err.message : String(err),
                        },
                    ],
                    isError: true,
                }
            }
        }
    )

    return {
        server,
        session,
        tools,
        scratch,
        ...(followLog ? {follow: followLog} : {}),
    }
}

/** A logician registry that also hands each tool to the server's list. */
class CraftRegistry extends ToolRegistry {
    constructor(private readonly onRegister: (t: Tool) => void) {
        super()
    }

    override register(tool: Tool): void {
        super.register(tool)
        this.onRegister(tool)
    }
}
