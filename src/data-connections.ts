/**
 * The user's database connections, for craft tools run by this server
 * (`ctx.dataConnections`): the Node counterpart of the desktop app's
 * src-tauri/src/db.rs.
 *
 * Same connections, same answers:
 *
 * - The connections are the ones saved in LogiSheets desktop: their metadata
 *   in `<app-data>/data-connections.json`, each password in the OS keychain
 *   under service `logisheets.data-connections`, account = connection id.
 *   This side only reads both; connections are managed in the app.
 * - A query opens one connection, runs one statement read-only with a row cap
 *   and a deadline, maps every value to a cell, rolls back and disconnects.
 * - The cell mapping is db.rs's, rule for rule — a craft must compute the
 *   same thing whether Watson ran it in the app or an agent ran it here. When
 *   a rule changes on one side it changes on both; the live tests in
 *   data-connections.test.ts carry db.rs's own expectations.
 *
 * Drivers load on first use, so a server that never queries never loads
 * them: pg + pg-cursor, mysql2, node:sqlite (Node 22.13+), @napi-rs/keyring.
 */

import {readFile} from 'node:fs/promises'
import {join} from 'node:path'
import type {ToolDataConnections} from 'logisheets-logician'
import {desktopAppDataDirs} from './follow.js'

export const KEYCHAIN_SERVICE = 'logisheets.data-connections'

const DEFAULT_MAX_ROWS = 10_000
const MAX_MAX_ROWS = 100_000
const DEFAULT_TIMEOUT_MS = 30_000
const MAX_TIMEOUT_MS = 600_000
const TEST_TIMEOUT_MS = 10_000

const MAX_SAFE = BigInt(Number.MAX_SAFE_INTEGER)

// The contract's shapes, read off the tool interface (logisheets-core's
// craft/data-connections.ts defines them).
type DataConnectionInfo = Awaited<ReturnType<ToolDataConnections['list']>>[number]
type DataConnectionTestResult = Awaited<ReturnType<ToolDataConnections['test']>>
type DataQueryResult = Awaited<ReturnType<ToolDataConnections['query']>>
type DataQueryOptions = NonNullable<Parameters<ToolDataConnections['query']>[2]>
type DataColumn = DataQueryResult['columns'][number]
type DataColumnType = DataColumn['type']
export type DataCellValue = DataQueryResult['rows'][number][number]

/** Where LogiSheets desktop keeps the connection list: one per desktop
 *  build installed here, since each distribution is its own app. */
export function defaultDataConnectionsFiles(): string[] {
    return desktopAppDataDirs().map((d) => join(d, 'data-connections.json'))
}

/**
 * `LOGISHEETS_MCP_DATA_CONNECTIONS`: `off` turns them off, a path names
 * another connection list; unset or `on` is the desktop app's (undefined).
 */
export function dataConnectionsFromEnv(
    env: Record<string, string | undefined> = process.env
): string | false | undefined {
    const raw = env.LOGISHEETS_MCP_DATA_CONNECTIONS?.trim()
    if (raw === undefined || raw === '') return undefined
    const lower = raw.toLowerCase()
    if (['0', 'false', 'off', 'no'].includes(lower)) return false
    if (['1', 'true', 'on', 'yes'].includes(lower)) return undefined
    return raw
}

// --- value mapping (db.rs: "Value mapping") --------------------------------

/** An integer: a number while exact, else its decimal text. */
export function intCell(i: bigint): DataCellValue {
    return i >= -MAX_SAFE && i <= MAX_SAFE ? Number(i) : i.toString()
}

/** Rust's `f64::to_string` for the values JSON cannot carry. */
export function floatCell(f: number): DataCellValue {
    if (Number.isFinite(f)) return f
    return Number.isNaN(f) ? 'NaN' : f > 0 ? 'inf' : '-inf'
}

export function bytesCell(b: Uint8Array): DataCellValue {
    return `base64:${Buffer.from(b).toString('base64')}`
}

/**
 * Fractional seconds as chrono's `%.f` prints them: none when zero, else the
 * fewest of 3, 6 or 9 digits that hold the value exactly. Servers print
 * their own way (`.25`, `.250000`), so the digits are re-cut here.
 */
function fraction(frac: string | undefined): string {
    const digits = (frac ?? '').replace(/0+$/, '')
    if (digits === '') return ''
    const width = digits.length <= 3 ? 3 : digits.length <= 6 ? 6 : 9
    return `.${digits.padEnd(width, '0').slice(0, 9)}`
}

const TIME = /^(\d{2}:\d{2}:\d{2})(?:\.(\d+))?$/
const STAMP = /^(\d{4,}-\d{2}-\d{2})[ T](\d{2}:\d{2}:\d{2})(?:\.(\d+))?(Z|[+-]\d{2}(?::?\d{2})?)?$/

/** `HH:MM:SS[.f]`. Anything else (MySQL's `-01:00:00`, `838:59:59`) is
 *  passed through as the server wrote it. */
export function timeCell(text: string): DataCellValue {
    const m = TIME.exec(text)
    return m ? `${m[1]}${fraction(m[2])}` : text
}

/** A timestamp without a zone: the wall clock as stored. */
export function naiveDatetimeCell(text: string): DataCellValue {
    const m = STAMP.exec(text)
    return m ? `${m[1]}T${m[2]}${fraction(m[3])}` : text
}

/** A timestamp with a zone, converted to UTC, `Z` suffix. The connection
 *  runs in UTC, so the server's offset is normally already `+00`. */
export function utcDatetimeCell(text: string): DataCellValue {
    const m = STAMP.exec(text)
    if (!m) return text
    const offset = m[4]
    if (offset === undefined || /^(Z|[+-]00(:?00)?)$/.test(offset)) {
        return `${m[1]}T${m[2]}${fraction(m[3])}Z`
    }
    const at = new Date(`${m[1]}T${m[2]}${offset.length === 3 ? `${offset}:00` : offset}`)
    if (Number.isNaN(at.getTime())) return text
    const iso = at.toISOString() // whole milliseconds; keep the server's digits
    return `${iso.slice(0, 19)}${fraction(m[3])}Z`
}

/** JSON as serde_json prints a `Value`: compact, keys sorted (its default
 *  map is a BTreeMap). */
export function jsonCell(text: string): DataCellValue {
    const sort = (v: unknown): unknown =>
        Array.isArray(v)
            ? v.map(sort)
            : v !== null && typeof v === 'object'
              ? Object.fromEntries(
                    Object.keys(v)
                        .sort()
                        .map((k) => [k, sort((v as Record<string, unknown>)[k])])
                )
              : v
    try {
        return JSON.stringify(sort(JSON.parse(text)))
    } catch {
        return text
    }
}

function unsupported(column: string, ty: string): Error {
    return new Error(
        `column "${column}" has type ${ty}, which has no cell mapping; cast it to text in the query`
    )
}

// --- Postgres ---------------------------------------------------------------

const PG_BUILTIN = new Set([
    'bool', 'int2', 'int4', 'int8', 'float4', 'float8', 'numeric', 'oid',
    'date', 'time', 'timestamp', 'timestamptz', 'text', 'varchar', 'bpchar',
    'char', 'name', 'citext', 'unknown', 'uuid', 'json', 'jsonb', 'bytea',
])

/** sqlx's name for a Postgres type: upper case for the ones it knows. */
export function pgTypeName(typname: string): string {
    return PG_BUILTIN.has(typname) ? typname.toUpperCase() : typname
}

export function pgColumnType(name: string): DataColumnType {
    switch (name) {
        case 'BOOL':
            return 'boolean'
        case 'INT2': case 'INT4': case 'INT8': case 'FLOAT4': case 'FLOAT8': case 'NUMERIC': case 'OID':
            return 'number'
        case 'DATE':
            return 'date'
        case 'TIME':
            return 'time'
        case 'TIMESTAMP': case 'TIMESTAMPTZ':
            return 'datetime'
        default:
            return 'text'
    }
}

/** One Postgres value, from its text form, by its base type's name. */
export function pgCell(
    text: string | null,
    base: string,
    isEnum: boolean,
    column: string
): DataCellValue {
    if (text === null) return null
    switch (base) {
        case 'BOOL':
            return text === 't'
        case 'INT2': case 'INT4': case 'INT8': case 'OID':
            return intCell(BigInt(text))
        case 'FLOAT4': case 'FLOAT8':
            return floatCell(text === 'Infinity' ? Infinity : text === '-Infinity' ? -Infinity : Number(text))
        case 'NUMERIC':
            return text // plain notation already, scale kept
        case 'DATE':
            return text
        case 'TIME':
            return timeCell(text)
        case 'TIMESTAMP':
            return naiveDatetimeCell(text)
        case 'TIMESTAMPTZ':
            return utcDatetimeCell(text)
        case 'TEXT': case 'VARCHAR': case 'BPCHAR': case 'CHAR': case 'NAME': case 'CITEXT': case 'UNKNOWN': case 'UUID':
            return text
        case 'JSON': case 'JSONB':
            return jsonCell(text)
        case 'BYTEA':
            return bytesCell(Buffer.from(text.replace(/^\\x/, ''), 'hex'))
        default:
            if (isEnum) return text
            throw unsupported(column, base)
    }
}

interface PgTypeRow {
    oid: number
    typname: string
    typtype: string
    typbasetype: number
}

type PgClient = import('pg').Client

/** Each column's own type name and, through domains, its base type. */
async function pgTypes(
    client: PgClient,
    oids: readonly number[]
): Promise<Map<number, {name: string; base: string; isEnum: boolean}>> {
    const rows = new Map<number, PgTypeRow>()
    let want = [...new Set(oids)]
    while (want.length > 0) {
        const r = await client.query<PgTypeRow>(
            'SELECT oid::int8::float8 AS oid, typname, typtype, typbasetype::int8::float8 AS typbasetype FROM pg_type WHERE oid = ANY($1::oid[])',
            [want]
        )
        for (const t of r.rows) rows.set(Number(t.oid), {...t, oid: Number(t.oid), typbasetype: Number(t.typbasetype)})
        want = r.rows
            .filter((t) => t.typtype === 'd' && !rows.has(Number(t.typbasetype)))
            .map((t) => Number(t.typbasetype))
    }
    const out = new Map<number, {name: string; base: string; isEnum: boolean}>()
    for (const oid of oids) {
        let t = rows.get(oid)
        const name = t ? pgTypeName(t.typname) : `OID ${oid}`
        while (t && t.typtype === 'd') t = rows.get(t.typbasetype)
        out.set(oid, {
            name,
            base: t ? pgTypeName(t.typname) : name,
            isEnum: t?.typtype === 'e',
        })
    }
    return out
}

/** Every value as the server's text: the mapping above does the rest. */
const RAW_TEXT = {getTypeParser: () => (v: string) => v} as unknown as import('pg').CustomTypesConfig

async function connectPg(
    c: DataConnectionInfo,
    password: string | undefined,
    abort: Abort
): Promise<PgClient> {
    const {default: pg} = await import('pg')
    const open = async (ssl: boolean): Promise<PgClient> => {
        const client = new pg.Client({
            host: c.host,
            port: c.port || 5432,
            user: c.user,
            database: c.database,
            ...(password !== undefined ? {password} : {}),
            application_name: 'LogiSheets',
            ssl: ssl ? {rejectUnauthorized: false} : false,
            types: RAW_TEXT,
        })
        abort.on(() => void client.end().catch(() => undefined))
        await client.connect()
        return client
    }
    if (c.sslMode === 'disable') return open(false)
    if (c.sslMode === 'require') return open(true)
    // `prefer`: encrypted when the server offers it, plain when it does not.
    try {
        return await open(true)
    } catch (e) {
        if (/does not support SSL/i.test(String(e))) return open(false)
        throw e
    }
}

async function runPg(
    c: DataConnectionInfo,
    password: string | undefined,
    req: Request,
    abort: Abort
): Promise<DataQueryResult> {
    const client = await connectPg(c, password, abort)
    try {
        await client.query("SET TIME ZONE 'UTC'")
        await client.query('BEGIN READ ONLY')
        await client.query(`SET LOCAL statement_timeout = ${req.timeoutMs}`)
        const {default: Cursor} = await import('pg-cursor')
        const cursor = client.query(
            new Cursor(req.sql, req.params as unknown[], {rowMode: 'array', types: RAW_TEXT})
        )
        const {rows, fields} = await new Promise<{
            rows: (string | null)[][]
            fields: {name: string; dataTypeID: number}[]
        }>((resolve, reject) =>
            cursor.read(req.maxRows + 1, (err, rows, result) =>
                err
                    ? reject(err)
                    : resolve({
                          rows: rows as unknown as (string | null)[][],
                          fields: result.fields,
                      })
            )
        )
        await cursor.close()
        const types = await pgTypes(client, fields.map((f) => f.dataTypeID))
        const columns: DataColumn[] = fields.map((f) => {
            const t = types.get(f.dataTypeID)!
            return {name: f.name, type: pgColumnType(t.base), dbType: t.name}
        })
        const truncated = rows.length > req.maxRows
        const cells = rows.slice(0, req.maxRows).map((row) =>
            row.map((v, i) => {
                const t = types.get(fields[i]!.dataTypeID)!
                return pgCell(v, t.base, t.isEnum, fields[i]!.name)
            })
        )
        await client.query('ROLLBACK').catch(() => undefined)
        return {columns, rows: cells, truncated}
    } finally {
        await client.end().catch(() => undefined)
    }
}

// --- MySQL ------------------------------------------------------------------

const MY = {
    DECIMAL: 0x00, TINY: 0x01, SHORT: 0x02, LONG: 0x03, FLOAT: 0x04, DOUBLE: 0x05,
    NULL: 0x06, TIMESTAMP: 0x07, LONGLONG: 0x08, INT24: 0x09, DATE: 0x0a, TIME: 0x0b,
    DATETIME: 0x0c, YEAR: 0x0d, NEWDATE: 0x0e, VARCHAR: 0x0f, BIT: 0x10, JSON: 0xf5,
    NEWDECIMAL: 0xf6, ENUM: 0xf7, SET: 0xf8, TINY_BLOB: 0xf9, MEDIUM_BLOB: 0xfa,
    LONG_BLOB: 0xfb, BLOB: 0xfc, VAR_STRING: 0xfd, STRING: 0xfe, GEOMETRY: 0xff,
} as const
const FLAG_UNSIGNED = 32
const FLAG_ENUM = 256
const FLAG_SET = 2048
/** Character set 63 is `binary`: a BLOB/BINARY rather than TEXT/CHAR. */
const BINARY_CHARSET = 63

export interface MysqlField {
    name: string
    columnType: number
    flags: number
    characterSet: number
    columnLength: number
}

/** sqlx's name for a MySQL column type. */
export function mysqlTypeName(f: MysqlField): string {
    const unsigned = (f.flags & FLAG_UNSIGNED) !== 0 ? ' UNSIGNED' : ''
    const binary = f.characterSet === BINARY_CHARSET
    switch (f.columnType) {
        case MY.TINY:
            return f.columnLength === 1 && !unsigned ? 'BOOLEAN' : `TINYINT${unsigned}`
        case MY.SHORT: return `SMALLINT${unsigned}`
        case MY.INT24: return `MEDIUMINT${unsigned}`
        case MY.LONG: return `INT${unsigned}`
        case MY.LONGLONG: return `BIGINT${unsigned}`
        case MY.FLOAT: return 'FLOAT'
        case MY.DOUBLE: return 'DOUBLE'
        case MY.DECIMAL: case MY.NEWDECIMAL: return 'DECIMAL'
        case MY.YEAR: return 'YEAR'
        case MY.DATE: case MY.NEWDATE: return 'DATE'
        case MY.TIME: return 'TIME'
        case MY.DATETIME: return 'DATETIME'
        case MY.TIMESTAMP: return 'TIMESTAMP'
        case MY.NULL: return 'NULL'
        case MY.BIT: return 'BIT'
        case MY.JSON: return 'JSON'
        case MY.GEOMETRY: return 'GEOMETRY'
        case MY.ENUM: return 'ENUM'
        case MY.SET: return 'SET'
        case MY.TINY_BLOB: return binary ? 'TINYBLOB' : 'TINYTEXT'
        case MY.MEDIUM_BLOB: return binary ? 'MEDIUMBLOB' : 'MEDIUMTEXT'
        case MY.LONG_BLOB: return binary ? 'LONGBLOB' : 'LONGTEXT'
        case MY.BLOB: return binary ? 'BLOB' : 'TEXT'
        case MY.VARCHAR: case MY.VAR_STRING:
            if ((f.flags & FLAG_ENUM) !== 0) return 'ENUM'
            if ((f.flags & FLAG_SET) !== 0) return 'SET'
            return binary ? 'VARBINARY' : 'VARCHAR'
        case MY.STRING:
            if ((f.flags & FLAG_ENUM) !== 0) return 'ENUM'
            if ((f.flags & FLAG_SET) !== 0) return 'SET'
            return binary ? 'BINARY' : 'CHAR'
        default:
            return `TYPE ${f.columnType}`
    }
}

export function mysqlColumnType(name: string): DataColumnType {
    switch (name) {
        case 'BOOLEAN': return 'boolean'
        case 'DATE': return 'date'
        case 'TIME': return 'time'
        case 'DATETIME': case 'TIMESTAMP': return 'datetime'
        case 'FLOAT': case 'DOUBLE': case 'DECIMAL': case 'YEAR': return 'number'
        default: return name.includes('INT') ? 'number' : 'text'
    }
}

const MYSQL_TEXT = new Set([
    'CHAR', 'VARCHAR', 'TINYTEXT', 'TEXT', 'MEDIUMTEXT', 'LONGTEXT', 'ENUM', 'SET', 'JSON',
])
const MYSQL_BYTES = new Set([
    'BINARY', 'VARBINARY', 'TINYBLOB', 'BLOB', 'MEDIUMBLOB', 'LONGBLOB',
])

/** One MySQL value, from the raw bytes of the text protocol. */
export function mysqlCell(raw: Buffer | null, ty: string, column: string): DataCellValue {
    if (raw === null) return null
    if (MYSQL_BYTES.has(ty)) return bytesCell(raw)
    const text = raw.toString('utf8')
    if (MYSQL_TEXT.has(ty)) return text
    switch (ty) {
        case 'BOOLEAN':
            return BigInt(text) !== 0n
        case 'FLOAT': case 'DOUBLE':
            return floatCell(Number(text))
        case 'DECIMAL':
            return text
        case 'YEAR':
            return intCell(BigInt(text))
        case 'DATE':
            return text
        case 'TIME':
            return timeCell(text)
        case 'DATETIME':
            return naiveDatetimeCell(text)
        case 'TIMESTAMP':
            // The session's time_zone is UTC, as sqlx sets it.
            return utcDatetimeCell(`${text}Z`)
        default:
            if (ty.includes('INT')) return intCell(BigInt(text))
            throw unsupported(column, ty)
    }
}

type MysqlConnection = import('mysql2').Connection

async function connectMysql(
    c: DataConnectionInfo,
    password: string | undefined,
    abort: Abort
): Promise<MysqlConnection> {
    const mysql = await import('mysql2')
    const open = (ssl: boolean) =>
        new Promise<MysqlConnection>((resolve, reject) => {
            const conn = mysql.createConnection({
                host: c.host,
                port: c.port || 3306,
                user: c.user,
                database: c.database,
                ...(password !== undefined ? {password} : {}),
                // On a plain connection, MySQL 8's default login
                // (caching_sha2_password) needs the server's RSA key; sqlx
                // fetches it, so the app's connections work this way too.
                ...(ssl ? {ssl: {rejectUnauthorized: false}} : {allowPublicKeyRetrieval: true}),
                timezone: 'Z',
                // Raw bytes: the mapping above reads them by column type.
                typeCast: (field) => field.buffer(),
            })
            abort.on(() => conn.destroy())
            conn.connect((err) => (err ? reject(err) : resolve(conn)))
        })
    if (c.sslMode === 'disable') return open(false)
    if (c.sslMode === 'require') return open(true)
    try {
        return await open(true)
    } catch (e) {
        if (/does not support secure connection|HANDSHAKE_NO_SSL_SUPPORT/i.test(String(e))) {
            return open(false)
        }
        throw e
    }
}

function mysqlRun(conn: MysqlConnection, sql: string): Promise<void> {
    return new Promise((resolve, reject) => conn.query(sql, (err) => (err ? reject(err) : resolve())))
}

async function runMysql(
    c: DataConnectionInfo,
    password: string | undefined,
    req: Request,
    abort: Abort
): Promise<DataQueryResult> {
    const conn = await connectMysql(c, password, abort)
    try {
        // MySQL and MariaDB name the server-side deadline differently and each
        // rejects the other's; whichever fails, the client deadline holds.
        await mysqlRun(conn, `SET SESSION max_execution_time = ${req.timeoutMs}`).catch(() => undefined)
        await mysqlRun(conn, `SET SESSION max_statement_time = ${req.timeoutMs / 1000}`).catch(() => undefined)
        await mysqlRun(conn, "SET time_zone = '+00:00'")
        // DDL commits implicitly and would run OUTSIDE the transaction below,
        // so the session itself is read-only too.
        await mysqlRun(conn, 'SET SESSION TRANSACTION READ ONLY')
        await mysqlRun(conn, 'START TRANSACTION READ ONLY')
        const {fields, rows, truncated} = await new Promise<{
            fields: MysqlField[]
            rows: (Buffer | null)[][]
            truncated: boolean
        }>((resolve, reject) => {
            let fields: MysqlField[] = []
            const rows: (Buffer | null)[][] = []
            let truncated = false
            let settled = false
            const q = conn.query({sql: req.sql, values: req.params, rowsAsArray: true})
            q.on('error', (err) => {
                if (!settled) {
                    settled = true
                    reject(err)
                }
            })
            q.on('fields', (f) => {
                fields = (f as unknown as MysqlField[]).map((x) => ({
                    name: x.name,
                    columnType: x.columnType,
                    flags: Number(x.flags),
                    characterSet: x.characterSet,
                    columnLength: x.columnLength,
                }))
            })
            q.on('result', (row) => {
                if (settled) return
                if (rows.length === req.maxRows) {
                    // One past the cap says it truncated; stop reading.
                    truncated = true
                    settled = true
                    conn.destroy()
                    resolve({fields, rows, truncated})
                    return
                }
                rows.push(row as unknown as (Buffer | null)[])
            })
            q.on('end', () => {
                if (!settled) {
                    settled = true
                    resolve({fields, rows, truncated})
                }
            })
        })
        const names = fields.map(mysqlTypeName)
        const columns: DataColumn[] = fields.map((f, i) => ({
            name: f.name,
            type: mysqlColumnType(names[i]!),
            dbType: names[i]!,
        }))
        const cells = rows.map((row) => row.map((v, i) => mysqlCell(v, names[i]!, fields[i]!.name)))
        if (!truncated) await mysqlRun(conn, 'ROLLBACK').catch(() => undefined)
        return {columns, rows: cells, truncated}
    } finally {
        conn.destroy()
    }
}

// --- SQLite -----------------------------------------------------------------

/** The column type from the DECLARED type, by SQLite's affinity rules with
 *  BOOL/DATE/TIME names recognised; undefined for an expression. */
export function sqliteColumnType(declared: string | null | undefined): DataColumnType | undefined {
    const d = (declared ?? '').toUpperCase()
    if (d === '' || d === 'NULL') return undefined
    if (d.includes('BOOL')) return 'boolean'
    if (d.includes('DATETIME') || d.includes('TIMESTAMP')) return 'datetime'
    if (d.includes('DATE')) return 'date'
    if (d.includes('TIME')) return 'time'
    if (['INT', 'REAL', 'FLOA', 'DOUB', 'NUMERIC', 'DECIMAL'].some((k) => d.includes(k))) {
        return 'number'
    }
    return 'text'
}

/** A value by its RUNTIME storage class: SQLite lets any column hold
 *  anything. Integers arrive as bigint, reals as number. */
export function sqliteCell(v: unknown, declared: DataColumnType | undefined): DataCellValue {
    if (v === null || v === undefined) return null
    if (typeof v === 'bigint') return declared === 'boolean' ? v !== 0n : intCell(v)
    if (typeof v === 'number') return floatCell(v)
    if (v instanceof Uint8Array) return bytesCell(v)
    return String(v)
}

function sqliteParam(p: DataCellValue): null | bigint | number | string {
    if (typeof p === 'boolean') return p ? 1n : 0n
    if (typeof p === 'number' && Number.isInteger(p)) return BigInt(p)
    return p
}

async function runSqlite(c: DataConnectionInfo, req: Request): Promise<DataQueryResult> {
    let sqlite: typeof import('node:sqlite')
    try {
        sqlite = await import('node:sqlite')
    } catch {
        throw new Error(`SQLite connections need Node 22.13 or later; this is ${process.version}`)
    }
    // A read-only handle, so nothing can write whatever the SQL says;
    // query_only on top makes the error say so plainly.
    const db = new sqlite.DatabaseSync(c.database, {readOnly: true})
    try {
        db.exec('PRAGMA query_only = ON')
        const stmt = db.prepare(req.sql)
        stmt.setReadBigInts(true)
        const meta = stmt.columns()
        const declared = meta.map((m) => sqliteColumnType(m.type))
        const columns: DataColumn[] = meta.map((m, i) => ({
            name: m.name,
            type: declared[i] ?? 'text',
            dbType: (m.type ?? 'NULL').toUpperCase(),
        }))
        const rows: DataCellValue[][] = []
        let truncated = false
        stmt.setReturnArrays?.(true)
        for (const row of stmt.iterate(...req.params.map(sqliteParam))) {
            if (rows.length === req.maxRows) {
                truncated = true
                break
            }
            const values = Array.isArray(row) ? row : Object.values(row as object)
            rows.push(values.map((v, i) => sqliteCell(v, declared[i])))
        }
        // An expression column has no declared type: infer it from the first
        // non-NULL value.
        columns.forEach((col, i) => {
            if (declared[i] !== undefined) return
            const first = rows.map((r) => r[i]).find((v) => v !== null)
            if (typeof first === 'number') col.type = 'number'
        })
        return {columns, rows, truncated}
    } finally {
        db.close()
    }
}

// --- running a query --------------------------------------------------------

interface Request {
    sql: string
    params: DataCellValue[]
    maxRows: number
    timeoutMs: number
}

/** Cleanup to run when the deadline passes: drops the connection mid-flight. */
class Abort {
    private fns: (() => void)[] = []
    fired = false
    on(fn: () => void): void {
        if (this.fired) fn()
        else this.fns.push(fn)
    }
    fire(): void {
        this.fired = true
        for (const fn of this.fns) fn()
    }
}

/** Run one statement read-only. The deadline covers connecting too. */
export async function runQuery(
    c: DataConnectionInfo,
    password: string | undefined,
    req: Request
): Promise<DataQueryResult> {
    const abort = new Abort()
    let timer: NodeJS.Timeout | undefined
    const deadline = new Promise<never>((_, reject) => {
        timer = setTimeout(() => {
            abort.fire()
            reject(new Error(`query timed out after ${req.timeoutMs} ms`))
        }, req.timeoutMs)
    })
    const work =
        c.kind === 'postgres'
            ? runPg(c, password, req, abort)
            : c.kind === 'mysql'
              ? runMysql(c, password, req, abort)
              : runSqlite(c, req)
    try {
        return await Promise.race([work, deadline])
    } catch (e) {
        // The driver's own message, as db.rs gives the database's.
        throw new Error(e instanceof Error ? e.message : String(e))
    } finally {
        clearTimeout(timer)
        work.catch(() => undefined)
    }
}

// --- the connections --------------------------------------------------------

export interface NodeDataConnectionsOptions {
    /** The connection list(s). Defaults to every desktop build's; a
     *  connection id found twice is taken from the first. */
    file?: string | readonly string[]
    /** A connection's password; defaults to the OS keychain. */
    password?: (connId: string) => Promise<string | undefined>
}

async function keychainPassword(connId: string): Promise<string | undefined> {
    const {Entry} = await import('@napi-rs/keyring')
    try {
        return new Entry(KEYCHAIN_SERVICE, connId).getPassword() ?? undefined
    } catch (e) {
        throw new Error(`keychain: ${e instanceof Error ? e.message : String(e)}`)
    }
}

/**
 * The desktop app's saved connections, read-only. The list is read again on
 * every call, so a connection added in the app is usable at once.
 */
export function nodeDataConnections(
    opts: NodeDataConnectionsOptions = {}
): ToolDataConnections {
    const file = opts.file ?? defaultDataConnectionsFiles()
    const files = typeof file === 'string' ? [file] : file
    // One keychain service for every build, so a password saved in either
    // app is found here.
    const password = opts.password ?? keychainPassword

    const list = async (): Promise<DataConnectionInfo[]> => {
        const out: DataConnectionInfo[] = []
        const seen = new Set<string>()
        for (const f of files) {
            let parsed: {connections?: DataConnectionInfo[]}
            try {
                parsed = JSON.parse(await readFile(f, 'utf8'))
            } catch {
                continue // that build is not installed, or has no connections
            }
            for (const c of parsed.connections ?? []) {
                if (seen.has(c.id)) continue
                seen.add(c.id)
                out.push(c)
            }
        }
        return out
    }
    const find = async (connId: string): Promise<DataConnectionInfo> => {
        const c = (await list()).find((x) => x.id === connId)
        if (c === undefined) throw new Error(`no data connection with id ${connId}`)
        return c
    }
    const secret = (c: DataConnectionInfo) =>
        c.kind === 'sqlite' || !c.hasPassword ? Promise.resolve(undefined) : password(c.id)

    return {
        list,
        async test(connId: string): Promise<DataConnectionTestResult> {
            try {
                const c = await find(connId)
                await runQuery(c, await secret(c), {
                    sql: 'SELECT 1',
                    params: [],
                    maxRows: 1,
                    timeoutMs: TEST_TIMEOUT_MS,
                })
                return {ok: true}
            } catch (e) {
                return {ok: false, error: e instanceof Error ? e.message : String(e)}
            }
        },
        async query(connId: string, sql: string, q: DataQueryOptions = {}): Promise<DataQueryResult> {
            const c = await find(connId)
            for (const p of q.params ?? []) {
                if (!(p === null || ['string', 'number', 'boolean'].includes(typeof p))) {
                    throw new Error('parameters must be strings, numbers, booleans or null')
                }
            }
            const clamp = (v: number | undefined, d: number, max: number) =>
                Math.min(Math.max(Math.trunc(v ?? d), 1), max)
            return runQuery(c, await secret(c), {
                sql,
                params: q.params ?? [],
                maxRows: clamp(q.maxRows, DEFAULT_MAX_ROWS, MAX_MAX_ROWS),
                timeoutMs: clamp(q.timeoutMs, DEFAULT_TIMEOUT_MS, MAX_TIMEOUT_MS),
            })
        },
    }
}
