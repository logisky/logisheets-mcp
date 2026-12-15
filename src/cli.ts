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
                '',
                'Environment:',
                '  LOGISHEETS_MCP_TOOLS=core|full   tool surface (default: core)',
                '  LOGISHEETS_MCP_REVIEW=on|off     same as --review (default: off)',
                '  LOGISHEETS_MCP_AUTHOR=<name>     who proposed steps are signed by (default: the host\'s name)',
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
    const {server, session, tools} = createServer({review})
    process.stderr.write(
        `logisheets-mcp ${SERVER_VERSION}: ${tools.size} tools (${toolModeFromEnv()} surface${
            review ? ', review mode' : ''
        })\n`
    )

    const shutdown = (): void => {
        session.close()
        process.exit(0)
    }
    process.on('SIGINT', shutdown)
    process.on('SIGTERM', shutdown)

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
