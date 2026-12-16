/**
 * logisheets-mcp — a real, Excel-compatible spreadsheet engine as an MCP server.
 *
 * Library entry point, for embedding the server in another host (an HTTP
 * transport, an agent framework, a test). The stdio binary lives in ./cli.ts.
 */

export {
    createServer,
    INSTRUCTIONS,
    SERVER_NAME,
    SERVER_VERSION,
    type CreatedServer,
    type CreateServerOptions,
} from './server.js'
export {
    selectTools,
    toolModeFromEnv,
    type ToolMode,
} from './surface.js'
export {
    WorkbookSession,
    type OpenResult,
    type SaveResult,
    type WorkbookClient,
} from './session.js'
export {createLifecycleTools, type OpenWorkbookInput} from './lifecycle.js'
export {REVIEW_INSTRUCTIONS, reviewModeFromEnv} from './review.js'
export {
    defaultFollowDir,
    FollowLog,
    followDirFromEnv,
    StepRecorder,
} from './follow.js'
// The replay side has no Node imports, so a follower in a webview can use it.
export * from './follow-replay.js'
export {
    craftsFromEnv,
    defaultCraftsDir,
    NodeCraftStore,
    type NodeCraftStoreOptions,
} from './crafts.js'
