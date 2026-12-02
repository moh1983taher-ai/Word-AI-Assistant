const corsHeaders = (origin) => ({
  "Access-Control-Allow-Origin": origin || "null",
  "Access-Control-Allow-Methods": "GET,POST,OPTIONS",
  "Access-Control-Allow-Headers": "Authorization,Content-Type",
  "Access-Control-Max-Age": "86400",
  "Vary": "Origin"
});

function allowedOrigin(origin) {
  if (!origin) return false;
  return origin === "https://moh1983taher-ai.github.io" ||
    origin === "https://localhost:3000" ||
    origin === "https://word.office.com" ||
    /^https:\/\/([a-z0-9-]+\.)*officeapps\.live\.com$/i.test(origin) ||
    /^https:\/\/([a-z0-9-]+\.)*office\.com$/i.test(origin);
}

function json(data, status, origin) {
  return new Response(JSON.stringify(data), {
    status: status || 200,
    headers: { "Content-Type": "application/json; charset=utf-8", ...corsHeaders(origin) }
  });
}

function authorized(request, env) {
  const header = request.headers.get("Authorization") || "";
  const supplied = header.startsWith("Bearer ") ? header.slice(7) : "";
  return Boolean(env.RELAY_TOKEN && supplied && supplied === env.RELAY_TOKEN);
}

async function ensureSchema(db) {
  await db.prepare(`CREATE TABLE IF NOT EXISTS chatgpt_handoff_jobs (
    id TEXT PRIMARY KEY, prompt TEXT NOT NULL, state TEXT NOT NULL,
    created_at INTEGER NOT NULL, updated_at INTEGER NOT NULL, error TEXT
  )`).run();
  await db.prepare(`CREATE TABLE IF NOT EXISTS chatgpt_handoff_extension (
    id INTEGER PRIMARY KEY CHECK (id = 1), last_seen INTEGER NOT NULL
  )`).run();
}

export default {
  async fetch(request, env) {
    const origin = request.headers.get("Origin") || "";
    if (request.method === "OPTIONS") {
      if (!allowedOrigin(origin)) return new Response(null, { status: 403 });
      return new Response(null, { headers: corsHeaders(origin) });
    }
    if (!allowedOrigin(origin) && !origin.startsWith("chrome-extension://")) {
      return json({ error: "Origin not allowed" }, 403, origin);
    }
    if (!authorized(request, env)) return json({ error: "Unauthorized" }, 401, origin);
    if (!env.DB || !env.RELAY_TOKEN) return json({ error: "Worker is not configured" }, 500, origin);
    await ensureSchema(env.DB);

    const url = new URL(request.url);
    const path = url.pathname;
    const now = Date.now();

    if (request.method === "GET" && path === "/v1/status") {
      const row = await env.DB.prepare("SELECT last_seen FROM chatgpt_handoff_extension WHERE id = 1").first();
      const lastSeen = Number(row && row.last_seen || 0);
      return json({ extensionSeen: lastSeen > 0 && now - lastSeen < 90000, lastSeen }, 200, origin);
    }

    if (request.method === "GET" && path === "/v1/next") {
      await env.DB.prepare("INSERT INTO chatgpt_handoff_extension (id,last_seen) VALUES (1,?) ON CONFLICT(id) DO UPDATE SET last_seen=excluded.last_seen").bind(now).run();
      const job = await env.DB.prepare("SELECT id,prompt FROM chatgpt_handoff_jobs WHERE state='queued' ORDER BY created_at LIMIT 1").first();
      if (!job) return json({ job: null }, 200, origin);
      await env.DB.prepare("UPDATE chatgpt_handoff_jobs SET state='delivered',updated_at=? WHERE id=? AND state='queued'").bind(now, job.id).run();
      return json({ job: { id: job.id, prompt: job.prompt } }, 200, origin);
    }

    if (request.method === "POST" && path === "/v1/jobs") {
      const body = await request.json().catch(() => ({}));
      const prompt = String(body.prompt || "").trim();
      if (!prompt) return json({ error: "Prompt is required" }, 400, origin);
      if (prompt.length > 20000) return json({ error: "Prompt is too long" }, 413, origin);
      const id = crypto.randomUUID();
      await env.DB.prepare("INSERT INTO chatgpt_handoff_jobs (id,prompt,state,created_at,updated_at) VALUES (?,?, 'queued', ?, ?)").bind(id, prompt, now, now).run();
      return json({ jobId: id, state: "queued" }, 202, origin);
    }

    const readyMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/ready$/i);
    if (request.method === "POST" && readyMatch) {
      const result = await env.DB.prepare("UPDATE chatgpt_handoff_jobs SET state='prompt_ready',updated_at=? WHERE id=? AND state='delivered'").bind(now, readyMatch[1]).run();
      return json({ ready: Number(result.meta && result.meta.changes || 0) > 0 }, 200, origin);
    }

    const jobMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)$/i);
    if (request.method === "GET" && jobMatch) {
      const job = await env.DB.prepare("SELECT id,state,created_at,updated_at,error FROM chatgpt_handoff_jobs WHERE id=?").bind(jobMatch[1]).first();
      if (!job) return json({ error: "Job not found" }, 404, origin);
      return json(job, 200, origin);
    }

    return json({ error: "Not found" }, 404, origin);
  }
};