import {mkdtempSync, existsSync, writeFileSync} from 'node:fs'
import {tmpdir} from 'node:os'
import {join} from 'node:path'
import {describe, expect, it} from 'vitest'
import {
    bytesCell,
    floatCell,
    intCell,
    jsonCell,
    mysqlColumnType,
    naiveDatetimeCell,
    nodeDataConnections,
    pgColumnType,
    sqliteColumnType,
    timeCell,
    utcDatetimeCell,
} from './data-connections.js'

// SQLite comes with Node from 22.13; older ones get an error saying so.
const sqlite = await import('node:sqlite').catch(() => undefined)

// These are db.rs's own expectations (src-tauri/src/db/tests.rs): a craft
// must get the same cells from the app and from this server.

describe('value mapping', () => {
    it('keeps integers numbers while exact', () => {
        const max = BigInt(Number.MAX_SAFE_INTEGER)
        expect(intCell(42n)).toBe(42)
        expect(intCell(max)).toBe(Number.MAX_SAFE_INTEGER)
        expect(intCell(-max)).toBe(-Number.MAX_SAFE_INTEGER)
        expect(intCell(max + 1n)).toBe('9007199254740992')
        expect(intCell(-(2n ** 63n))).toBe('-9223372036854775808')
        expect(intCell(2n ** 64n - 1n)).toBe('18446744073709551615')
    })

    it('floats', () => {
        expect(floatCell(1.5)).toBe(1.5)
        expect(floatCell(NaN)).toBe('NaN')
        expect(floatCell(Infinity)).toBe('inf')
    })

    it('dates and times', () => {
        expect(timeCell('07:05:03')).toBe('07:05:03')
        expect(timeCell('07:05:03.25')).toBe('07:05:03.250')
        expect(timeCell('07:05:03.250000')).toBe('07:05:03.250')
        expect(timeCell('07:05:03.000001')).toBe('07:05:03.000001')
        expect(naiveDatetimeCell('2026-03-09 23:30:00')).toBe('2026-03-09T23:30:00')
        // 23:30 at +08:00 is 15:30 UTC.
        expect(utcDatetimeCell('2026-03-09 23:30:00+08')).toBe('2026-03-09T15:30:00Z')
        expect(utcDatetimeCell('2026-03-09 15:30:00.5+00')).toBe('2026-03-09T15:30:00.500Z')
    })

    it('tags bytes as base64', () => {
        expect(bytesCell(new Uint8Array([1, 2, 255]))).toBe('base64:AQL/')
    })

    it('prints JSON as serde_json does', () => {
        expect(jsonCell('{"b": 1, "a": [1, {"d": 2, "c": null}]}')).toBe(
            '{"a":[1,{"c":null,"d":2}],"b":1}'
        )
    })

    it('column types', () => {
        expect(pgColumnType('NUMERIC')).toBe('number')
        expect(pgColumnType('INT8')).toBe('number')
        expect(pgColumnType('TIMESTAMPTZ')).toBe('datetime')
        expect(pgColumnType('BOOL')).toBe('boolean')
        expect(pgColumnType('UUID')).toBe('text')
        expect(mysqlColumnType('BIGINT UNSIGNED')).toBe('number')
        expect(mysqlColumnType('BOOLEAN')).toBe('boolean')
        expect(mysqlColumnType('DECIMAL')).toBe('number')
        expect(mysqlColumnType('TIMESTAMP')).toBe('datetime')
        expect(mysqlColumnType('VARCHAR')).toBe('text')
        expect(sqliteColumnType('INTEGER')).toBe('number')
        expect(sqliteColumnType('varchar(20)')).toBe('text')
        expect(sqliteColumnType('DECIMAL(10,2)')).toBe('number')
        expect(sqliteColumnType('BOOLEAN')).toBe('boolean')
        expect(sqliteColumnType('DATETIME')).toBe('datetime')
        expect(sqliteColumnType('DATE')).toBe('date')
        expect(sqliteColumnType('NULL')).toBeUndefined()
    })
})

// --- saved connections, SQLite end to end ----------------------------------

function tempDir(): string {
    return mkdtempSync(join(tmpdir(), 'logisheets-mcp-db-'))
}

function seeded(): {conns: ReturnType<typeof nodeDataConnections>; dir: string} {
    const dir = tempDir()
    const dbPath = join(dir, 'seed.db')
    const db = new sqlite!.DatabaseSync(dbPath)
    db.exec(`CREATE TABLE t (
        id INTEGER, name TEXT, price DECIMAL(10,2), active BOOLEAN,
        born DATE, big INTEGER, note TEXT, data BLOB
    );
    INSERT INTO t VALUES (1, 'ann', 9.5, 1, '2001-02-03', 1152921504606846976, '', x'0102');
    INSERT INTO t VALUES (2, 'bob', NULL, 0, NULL, 5, NULL, NULL);
    INSERT INTO t VALUES (3, 'cy', 3, 1, '1999-12-31', -1, 'x', NULL);`)
    db.close()
    const file = join(dir, 'data-connections.json')
    // As the desktop app writes it (pretty, camelCase, no password).
    writeFileSync(
        file,
        JSON.stringify(
            {
                version: 1,
                connections: [
                    {id: 's', name: 'seed', kind: 'sqlite', host: '', port: 0, database: dbPath,
                     user: '', sslMode: 'disable', hasPassword: false},
                    {id: 'gone', name: 'gone', kind: 'sqlite', host: '', port: 0,
                     database: join(dir, 'missing.db'), user: '', sslMode: 'disable', hasPassword: false},
                ],
            },
            null,
            2
        )
    )
    const conns = nodeDataConnections({
        file,
        password: () => Promise.reject(new Error('no keychain in tests')),
    })
    return {conns, dir}
}

describe.skipIf(!sqlite)('sqlite', () => {
    it('lists the saved connections; none without a file', async () => {
        const {conns} = seeded()
        expect((await conns.list()).map((c) => c.id)).toEqual(['s', 'gone'])
        const none = nodeDataConnections({file: join(tempDir(), 'nope.json')})
        expect(await none.list()).toEqual([])
    })

    it('maps types', async () => {
        const {conns} = seeded()
        const r = await conns.query('s', 'SELECT * FROM t ORDER BY id')
        expect(r.truncated).toBe(false)
        expect(r.columns.map((c) => c.type)).toEqual([
            'number', 'text', 'number', 'boolean', 'date', 'number', 'text', 'text',
        ])
        expect(r.columns[1]!.name).toBe('name')
        expect(r.rows[0]).toEqual([
            1, 'ann', 9.5, true, '2001-02-03', '1152921504606846976', '', 'base64:AQI=',
        ])
        // NULL stays NULL; it is not "".
        expect(r.rows[1]![2]).toBeNull()
        expect(r.rows[1]![3]).toBe(false)
        expect(r.rows[1]![6]).toBeNull()
        expect(r.rows[2]![5]).toBe(-1)
    })

    it('infers expression columns from their values', async () => {
        const {conns} = seeded()
        const r = await conns.query('s', 'SELECT count(*) AS n, upper(name) AS u FROM t')
        expect(r.columns.map((c) => c.type)).toEqual(['number', 'text'])
        expect(r.rows[0]![0]).toBe(3)
    })

    it('reports truncation at the row cap', async () => {
        const {conns} = seeded()
        const r = await conns.query('s', 'SELECT id FROM t ORDER BY id', {maxRows: 2})
        expect(r.rows).toHaveLength(2)
        expect(r.truncated).toBe(true)
        const all = await conns.query('s', 'SELECT id FROM t', {maxRows: 3})
        expect(all.rows).toHaveLength(3)
        expect(all.truncated).toBe(false)
    })

    it('binds params', async () => {
        const {conns} = seeded()
        const r = await conns.query('s', 'SELECT name FROM t WHERE id >= ? AND name <> ?', {
            params: [2, 'cy'],
        })
        expect(r.rows).toEqual([['bob']])
    })

    it('keeps the columns of an empty result', async () => {
        const {conns} = seeded()
        const r = await conns.query('s', 'SELECT id, name FROM t WHERE id > 99')
        expect(r.rows).toEqual([])
        expect(r.columns.map((c) => c.name)).toEqual(['id', 'name'])
    })

    it('is read-only', async () => {
        const {conns} = seeded()
        for (const sql of ['DELETE FROM t', 'INSERT INTO t (id) VALUES (9)', 'CREATE TABLE u (x)']) {
            await expect(conns.query('s', sql), sql).rejects.toThrow()
        }
        const r = await conns.query('s', 'SELECT count(*) FROM t')
        expect(r.rows[0]![0]).toBe(3)
    })

    it('errors on a missing file rather than creating one', async () => {
        const {conns, dir} = seeded()
        await expect(conns.query('gone', 'SELECT 1')).rejects.toThrow()
        expect(existsSync(join(dir, 'missing.db'))).toBe(false)
        expect((await conns.test('gone')).ok).toBe(false)
        expect(await conns.test('s')).toEqual({ok: true})
    })

    it('says which connection is unknown, and what the SQL got wrong', async () => {
        const {conns} = seeded()
        await expect(conns.query('nope', 'SELECT 1')).rejects.toThrow(
            'no data connection with id nope'
        )
        await expect(conns.query('s', 'SELECT nope FROM t')).rejects.toThrow(/nope/)
    })
})

// --- live servers -----------------------------------------------------------
//
// Skipped unless a server is named. With Docker:
//
//   docker run -d --rm -e POSTGRES_PASSWORD=pw -e POSTGRES_USER=reader \
//       -e POSTGRES_DB=sales -p 55432:5432 postgres:16-alpine
//   docker run -d --rm -e MYSQL_ROOT_PASSWORD=pw -e MYSQL_DATABASE=sales \
//       -p 53306:3306 mysql:8.4
//   LOGISHEETS_TEST_PG=127.0.0.1:55432:reader:pw:sales \
//   LOGISHEETS_TEST_MYSQL=127.0.0.1:53306:root:pw:sales npx vitest run src/data-connections

function live(variable: string, kind: 'postgres' | 'mysql') {
    const spec = process.env[variable]
    if (!spec) return undefined
    const [host, port, user, pw, database] = spec.split(':')
    const dir = tempDir()
    const file = join(dir, 'data-connections.json')
    writeFileSync(
        file,
        JSON.stringify({
            version: 1,
            connections: [
                {id: 'live', name: 'live', kind, host, port: Number(port), database, user,
                 sslMode: 'disable', hasPassword: true},
            ],
        })
    )
    return {
        conns: nodeDataConnections({file, password: async () => pw}),
        wrong: nodeDataConnections({file, password: async () => 'wrong'}),
    }
}

const pg = live('LOGISHEETS_TEST_PG', 'postgres')
const my = live('LOGISHEETS_TEST_MYSQL', 'mysql')

describe.skipIf(!pg)('postgres (live)', () => {
    it('maps every type as db.rs does', async () => {
        const {conns, wrong} = pg!
        const sql = `SELECT 1::int4 AS i, 9007199254740993::int8 AS big, 12345678901234567890.0100::numeric AS d,
                      0.1::float4 AS f, true AS b, NULL::text AS n, ''::text AS e,
                      DATE '2001-02-03' AS day, TIME '07:05:03.25' AS t,
                      TIMESTAMP '2026-03-09 23:30:00' AS naive,
                      TIMESTAMPTZ '2026-03-09 23:30:00+08' AS tz,
                      '6f1c2b8e-8c4b-4bfe-9a4e-7c1d6b0e5a11'::uuid AS u, '{"a":1}'::jsonb AS j,
                      '\\x01ff'::bytea AS bin, $1::int8 + 1 AS p, $2 AS nul`
        const r = await conns.query('live', sql, {params: [41, null]})
        expect(r.rows[0]).toEqual([
            1, '9007199254740993', '12345678901234567890.0100', 0.1, true, null, '',
            '2001-02-03', '07:05:03.250', '2026-03-09T23:30:00', '2026-03-09T15:30:00Z',
            '6f1c2b8e-8c4b-4bfe-9a4e-7c1d6b0e5a11', '{"a":1}', 'base64:Af8=', 42, null,
        ])
        expect(r.columns.map((c) => c.type)).toEqual([
            'number', 'number', 'number', 'number', 'boolean', 'text', 'text', 'date', 'time',
            'datetime', 'datetime', 'text', 'text', 'text', 'number', 'text',
        ])

        await expect(conns.query('live', 'CREATE TABLE nope (x int)')).rejects.toThrow(/read-only/)
        await expect(conns.query('live', 'SELECT 1; SELECT 2')).rejects.toThrow()
        const capped = await conns.query('live', 'SELECT generate_series(1, 5)', {maxRows: 3})
        expect(capped.truncated).toBe(true)
        expect(capped.rows).toHaveLength(3)
        await expect(
            conns.query('live', 'SELECT pg_sleep(5)', {timeoutMs: 500})
        ).rejects.toThrow()
        await expect(wrong.query('live', 'SELECT 1')).rejects.toThrow()
        expect(await conns.test('live')).toEqual({ok: true})
    }, 30_000)
})

describe.skipIf(!my)('mysql (live)', () => {
    it('maps every type as db.rs does', async () => {
        const {conns} = my!
        const sql = `SELECT CAST(1 AS SIGNED) AS i, CAST(18446744073709551615 AS UNSIGNED) AS big,
                      CAST('12345678901234567890.0100' AS DECIMAL(30,4)) AS d, NULL AS n, '' AS e,
                      DATE '2001-02-03' AS day, TIMESTAMP '2026-03-09 23:30:00' AS ts,
                      ? + 1 AS p`
        const r = await conns.query('live', sql, {params: [41]})
        expect(r.rows[0]).toEqual([
            1, '18446744073709551615', '12345678901234567890.0100', null, '',
            '2001-02-03', '2026-03-09T23:30:00', 42,
        ])

        for (const bad of ['CREATE TABLE nope (x int)', 'DROP DATABASE sales']) {
            await expect(conns.query('live', bad), bad).rejects.toThrow()
        }
        const r2 = await conns.query(
            'live',
            "SELECT count(*) FROM information_schema.tables WHERE table_name = 'nope'"
        )
        expect(r2.rows[0]![0]).toBe(0)
        await expect(conns.query('live', 'SELECT SLEEP(5)', {timeoutMs: 500})).rejects.toThrow()
        const capped = await conns.query(
            'live',
            'SELECT 1 UNION ALL SELECT 2 UNION ALL SELECT 3',
            {maxRows: 2}
        )
        expect(capped).toMatchObject({truncated: true})
        expect(capped.rows).toEqual([[1], [2]])
    }, 30_000)
})
