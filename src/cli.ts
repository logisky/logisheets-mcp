#!/usr/bin/env node
/**
 * stdio entry point — what an MCP host (Claude Desktop, Cursor, Cline) spawns.
 *
 * stdout is the JSON-RPC channel and must carry nothing else, so every
 * diagnostic in this process goes to stderr.
 */

import {StdioServerTransport} from '@modelcontextprotocol/sdk/server/stdio.js'
import {createServer, SERVER_VERSION} from './server.js'
import {toolModeFromEnv} from './surface.js'
import {reviewModeFromEnv} from './review.js'
import {defaultFollowDir, followDirFromEnv} from './follow.js'
import {craftsFromEnv, NodeCraftStore, parseCraftList, preloadedCraftGuidance} from './crafts.js'
import {dataConnectionsFromEnv, nodeDataConnections} from './data-connections.js'

async function main(): Promise<void> {
    const argv = process.argv.slice(2)
    if (argv.includes('--help') || argv.includes('-h')) {
        process.stderr.write(
            [
                'logisheets-mcp — a real spreadsheet engine as an MCP server (stdio).',
                '',
                'Options:',
                '  --review                         propose every change for review instead of applying it',
                '                                   (a file that already holds a review turns this on by itself)',
                '  --follow[=<dir>]                 log each completed tool call\'s edits for LogiSheets desktop',
                '                                   to replay as you work (default dir: the desktop app\'s data',
                '                                   directory). Cannot be combined with --review.',
                '  --crafts[=all|<id>,<id>…]        offer the crafts installed in LogiSheets desktop: skills_discover',
                '                                   lists them, skills_use loads one\'s tools; the ids given are',
                '                                   loaded at start, or every one of them with `all`',
                '  --crafts-dir=<dir>               read crafts from this folder (one sub-folder per craft, each',
                '                                   with record.json) instead of the desktop app\'s; turns',
                '                                   --crafts on by itself',
                '  --data-connections=<file>        give crafts the database connections listed in this file',
                '                                   instead of the ones saved in LogiSheets desktop (crafts',
                '                                   get those by default; queries are always read-only)',
                '  --no-data-connections            give crafts no database connections',
                '',
                'Environment:',
                '  LOGISHEETS_MCP_TOOLS=core|full   tool surface (default: core)',
                '  LOGISHEETS_MCP_REVIEW=on|off     same as --review (default: off)',
                '  LOGISHEETS_MCP_AUTHOR=<name>     who steps are signed by (default: the host\'s name)',
                '  LOGISHEETS_MCP_FOLLOW=on|<dir>   same as --follow (default: off)',
                '  LOGISHEETS_MCP_CRAFTS=on|all|<ids>  same as --crafts (default: off)',
                '  LOGISHEETS_MCP_CRAFTS_DIR=<dir>  same as --crafts-dir',
                '  LOGISHEETS_MCP_DATA_CONNECTIONS=on|off|<file>  same as --data-connections (default: on)',
                '',
                'Configure your MCP host to run this command; it speaks MCP on stdio,',
                'not something you interact with directly in a terminal.',
                '',
            ].join('\n')
        )
        return
    }
    if (argv.includes('--version') || argv.includes('-v')) {
        process.stderr.write(`${SERVER_VERSION}\n`)
        return
    }

    const review = argv.includes('--review') || reviewModeFromEnv()
    const followArg = argv.find((a) => a === '--follow' || a.startsWith('--follow='))
    const follow =
        followArg === undefined
            ? followDirFromEnv()
            : followArg === '--follow'
              ? defaultFollowDir()
              : followArg.slice('--follow='.length)
    const craftsArg = argv.find((a) => a === '--crafts' || a.startsWith('--crafts='))
    const craftsDir =
        argv.find((a) => a.startsWith('--crafts-dir='))?.slice('--crafts-dir='.length) ??
        (process.env.LOGISHEETS_MCP_CRAFTS_DIR?.trim() || undefined)
    const asked =
        craftsArg === undefined
            ? craftsFromEnv()
            : craftsArg === '--crafts'
              ? []
              : parseCraftList(craftsArg.slice('--crafts='.length))
    // Naming a folder of crafts is asking for them: without this the folder
    // would be read by nothing, silently.
    const preload: readonly string[] | 'all' | undefined =
        asked?.length === 1 && asked[0] === 'all'
            ? 'all'
            : (asked ?? (craftsDir !== undefined ? [] : undefined))
    // Only craft tools query databases, so connections come with crafts.
    // They are the ones the user saved in the desktop app, read-only.
    const dcArg = argv.find(
        (a) => a === '--no-data-connections' || a.startsWith('--data-connections=')
    )
    // undefined = every desktop build's own list.
    const dcFile =
        preload === undefined || dcArg === '--no-data-connections'
            ? false
            : dcArg !== undefined
              ? dcArg.slice('--data-connections='.length)
              : dataConnectionsFromEnv()
    const capabilities = new Set<string>(dcFile !== false ? ['dataConnections'] : [])
    const engines = Number(process.env.LOGISHEETS_MCP_SCRATCH_ENGINES)
    const craftStore =
        preload !== undefined
            ? // A craft that needs a capability this server lacks is still
              // listed, with that said.
              new NodeCraftStore({
                  ...(craftsDir !== undefined ? {dir: craftsDir} : {}),
                  capabilities,
              })
            : undefined
    // Read now: instructions go out in the handshake, before the crafts load.
    const guidance =
        craftStore !== undefined && preload !== undefined
            ? await preloadedCraftGuidance(craftStore, preload)
            : undefined
    const {server, session, tools, scratch, follow: followLog} = createServer({
        review,
        ...(Number.isInteger(engines) && engines > 0 ? {scratchEngines: engines} : {}),
        ...(follow !== undefined ? {follow} : {}),
        ...(craftStore !== undefined && preload !== undefined
            ? {
                  crafts: {
                      store: craftStore,
                      preload,
                      ...(guidance !== undefined ? {guidance} : {}),
                  },
              }
            : {}),
        ...(dcFile !== false
            ? {dataConnections: nodeDataConnections(dcFile !== undefined ? {file: dcFile} : {})}
            : {}),
    })
    process.stderr.write(
        `logisheets-mcp ${SERVER_VERSION}: ${tools.size} tools (${toolModeFromEnv()} surface${
            review ? ', review mode' : ''
        }${follow !== undefined ? `, following into ${follow}` : ''}${
            preload !== undefined ? ', crafts on: their tools come on top' : ''
        }${
            dcFile === false
                ? ''
                : `, data connections from ${dcFile ?? 'LogiSheets desktop'}`
        })\n`
    )

    let closing = false
    const shutdown = (): void => {
        if (closing) return
        closing = true
        // Tell a follower the session is over, then let go of the engine.
        void (followLog?.end('shutdown') ?? Promise.resolve())
            .catch(() => undefined)
            .finally(async () => {
                await scratch.closeAll().catch(() => undefined)
                session.close()
                process.exit(0)
            })
    }
    process.on('SIGINT', shutdown)
    process.on('SIGTERM', shutdown)

    // Hosts usually end a server by closing its stdin, not by a signal.
    server.onclose = shutdown
    await server.connect(new StdioServerTransport())
}

main().catch((err: unknown) => {
    process.stderr.write(
        `logisheets-mcp failed to start: ${
            err instanceof Error ? (err.stack ?? err.message) : String(err)
        }\n`
    )
    process.exit(1)
})
