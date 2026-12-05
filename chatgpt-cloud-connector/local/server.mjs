// Local HTTP transport for the existing handoff protocol; Node.js 22.13+.
import { createServer } from 'node:http';
import { DatabaseSync } from 'node:sqlite';
import { randomBytes } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { homedir } from 'node:os';
import { pathToFileURL } from 'node:url';
import worker from '../cloudflare/chatgpt-handoff-worker.js';

export function createRelay({ database = ':memory:', token }) {
  if (!token || token.length < 32) throw new Error('Relay token must have at least 32 characters');
  const sqlite = new DatabaseSync(database);
  sqlite.exec('PRAGMA journal_mode=WAL; PRAGMA busy_timeout=5000;');
  sqlite.exec(readFileSync(new URL('../cloudflare/schema.sql', import.meta.url), 'utf8'));
  sqlite.exec('CREATE TABLE IF NOT EXISTS chatgpt_handoff_results (id TEXT PRIMARY KEY, answer TEXT NOT NULL, created_at INTEGER NOT NULL); CREATE TABLE IF NOT EXISTS chatgpt_handoff_progress (id TEXT PRIMARY KEY, partial_answer TEXT NOT NULL, progress TEXT NOT NULL, updated_at INTEGER NOT NULL);');
  function prepare(sql) {
    const stmt = sqlite.prepare(sql);
    const bind = (...args) => {
      const execute = () => ({ meta: { changes: Number(stmt.run(...args).changes) } });
      return {
      execute, run: async () => execute(),
      first: () => stmt.get(...args) ?? null,
      all: () => ({ results: stmt.all(...args) })
    }; };
    return { ...bind(), bind };
  }
  const DB = {
    prepare,
    batch(statements) {
      sqlite.exec('BEGIN IMMEDIATE');
      try {
        const results = statements.map(stmt => stmt.execute());
        sqlite.exec('COMMIT');
        return results;
      } catch (error) { sqlite.exec('ROLLBACK'); throw error; }
    }
  };
  // Serialize requests so intermediate awaits cannot interleave a claim or write.
  let queue = Promise.resolve();
  const server = createServer(async (req, res) => {
    try {
      if (!/^127\.0\.0\.1:\d+$/.test(req.headers.host || '')) {
        res.writeHead(403).end(); return;
      }
      const chunks = [];
      let length = 0;
      for await (const chunk of req) {
        length += chunk.length;
        if (length > 16 * 1024 * 1024) { res.writeHead(413).end(); return; }
        chunks.push(chunk);
      }
      const request = new Request('http://' + req.headers.host + req.url, {
        method: req.method, headers: req.headers,
        ...(length ? { body: Buffer.concat(chunks) } : {})
      });
      const operation = queue.then(() => worker.fetch(request, { DB, RELAY_TOKEN: token, LOCAL_RELAY: true }));
      queue = operation.catch(() => {});
      const result = await operation;
      const headers = Object.fromEntries(result.headers);
      if (req.method === 'OPTIONS' && result.ok) headers['Access-Control-Allow-Private-Network'] = 'true';
      res.writeHead(result.status, headers);
      res.end(Buffer.from(await result.arrayBuffer()));
    } catch (error) {
      console.error('Local relay error:', error.message);
      if (!res.headersSent) res.writeHead(500, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: 'Local relay request failed' }));
    }
  });
  server.on('close', () => sqlite.close());
  return server;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const dir = join(process.env.LOCALAPPDATA || homedir(), 'ResearchTools', 'ChatGPTRelay');
  mkdirSync(dir, { recursive: true, mode: 0o700 });
  const tokenPath = join(dir, 'relay-token.txt');
  let token;
  try { token = readFileSync(tokenPath, 'utf8').trim(); }
  catch (error) {
    if (error.code !== 'ENOENT') throw error;
    token = randomBytes(32).toString('hex');
    writeFileSync(tokenPath, token, { mode: 0o600, flag: 'wx' });
  }
  const server = createRelay({ token, database: join(dir, 'relay.sqlite') });
  server.listen(18083, '127.0.0.1', () => {
    console.log('Research Tools relay: http://127.0.0.1:18083');
    console.log('Pairing token file: ' + tokenPath);
  });
}
