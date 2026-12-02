const corsHeaders = (origin) => ({
  "Access-Control-Allow-Origin": origin || "null",
  "Access-Control-Allow-Methods": "GET,POST,OPTIONS",
  "Access-Control-Allow-Headers": "Authorization,Content-Type",
  "Access-Control-Max-Age": "86400",
  "Vary": "Origin"
});

function isExtensionOrigin(origin) {
  return /^chrome-extension:\/\/[a-p]{32}$/i.test(origin);
}

function allowedOrigin(origin) {
  if (!origin) return false;
  return origin === "https://moh1983taher-ai.github.io" ||
    origin === "https://localhost:3000" ||
    origin === "https://word.office.com" ||
    origin === "https://word.cloud.microsoft" ||
    /^https:\/\/([a-z0-9-]+\.)*cloud\.microsoft$/i.test(origin) ||
    /^https:\/\/([a-z0-9-]+\.)*officeapps\.live\.com$/i.test(origin) ||
    /^https:\/\/([a-z0-9-]+\.)*office\.com$/i.test(origin) ||
    isExtensionOrigin(origin);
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

// Keep the presence record separate from the legacy extension heartbeat table.
// This also lets existing D1 databases upgrade without a manual ALTER TABLE.
let presenceTableReady = false;
let resultsTableReady = false;
let progressTableReady = false;
async function ensureResultsTable(db) {
  if (resultsTableReady) return;
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_results (" +
    "id TEXT PRIMARY KEY, " +
    "answer TEXT NOT NULL, " +
    "created_at INTEGER NOT NULL)"
  ).run();
  resultsTableReady = true;
}

async function ensureProgressTable(db) {
  if (progressTableReady) return;
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_progress (" +
    "id TEXT PRIMARY KEY, " +
    "partial_answer TEXT NOT NULL, " +
    "progress TEXT NOT NULL, " +
    "updated_at INTEGER NOT NULL)"
  ).run();
  progressTableReady = true;
}

async function ensurePresenceTable(db) {
  if (presenceTableReady) return;
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_presence (" +
    "id INTEGER PRIMARY KEY CHECK (id = 1), " +
    "last_seen INTEGER NOT NULL, " +
    "composer_ready INTEGER NOT NULL DEFAULT 0)"
  ).run();
  presenceTableReady = true;
}

async function recordPresence(db, now, composerReady) {
  await ensurePresenceTable(db);
  await db.prepare(
    "INSERT INTO chatgpt_handoff_presence (id,last_seen,composer_ready) VALUES (1,?,?) " +
    "ON CONFLICT(id) DO UPDATE SET last_seen=excluded.last_seen,composer_ready=excluded.composer_ready"
  ).bind(now, composerReady ? 1 : 0).run();
}

export default {
  async fetch(request, env) {
    const origin = request.headers.get("Origin") || "";
    if (request.method === "OPTIONS") {
      if (!allowedOrigin(origin)) return new Response(null, { status: 403 });
      return new Response(null, { headers: corsHeaders(origin) });
    }
    // Requests from the Chrome extension service worker may arrive without
    // an Origin header. Such requests are still protected by the Bearer token
    // check below. When a browser Origin is present, keep enforcing the allowlist.
    if (origin && !allowedOrigin(origin)) {
      return json({ error: "Origin not allowed: " + origin }, 403, origin);
    }
    if (!env.DB || !env.RELAY_TOKEN) {
      return json({ error: "Worker is not configured" }, 500, origin);
    }
    if (!authorized(request, env)) return json({ error: "Unauthorized" }, 401, origin);

    const url = new URL(request.url);
    const path = url.pathname;
    const now = Date.now();

    if (request.method === "GET" && path === "/v1/status") {
      await ensurePresenceTable(env.DB);
      const row = await env.DB.prepare(
        "SELECT last_seen,composer_ready FROM chatgpt_handoff_presence WHERE id = 1"
      ).first();
      const lastSeen = Number(row && row.last_seen || 0);
      const extensionSeen = lastSeen > 0 && now - lastSeen < 90000;
      return json({
        extensionSeen,
        composerReady: extensionSeen && Number(row && row.composer_ready || 0) === 1,
        lastSeen
      }, 200, origin);
    }

    if (request.method === "POST" && path === "/v1/heartbeat") {
      const body = await request.json().catch(() => ({}));
      const composerReady = body.composerReady === true;
      await recordPresence(env.DB, now, composerReady);
      return json({ ok: true, composerReady, lastSeen: now }, 200, origin);
    }

    if (request.method === "GET" && path === "/v1/next") {
      await recordPresence(env.DB, now, true);
      // Retain the legacy heartbeat row for compatibility with older builds.
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_extension (id,last_seen) VALUES (1,?) " +
        "ON CONFLICT(id) DO UPDATE SET last_seen=excluded.last_seen"
      ).bind(now).run();
      const job = await env.DB.prepare(
        "SELECT id,prompt FROM chatgpt_handoff_jobs WHERE state='queued' ORDER BY created_at LIMIT 1"
      ).first();
      if (!job) return json({ job: null }, 200, origin);
      await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='delivered',updated_at=? WHERE id=? AND state='queued'"
      ).bind(now, job.id).run();
      return json({ job: { id: job.id, prompt: job.prompt } }, 200, origin);
    }

    if (request.method === "POST" && path === "/v1/jobs") {
      const body = await request.json().catch(() => ({}));
      const prompt = String(body.prompt || "").trim();
      if (!prompt) return json({ error: "Prompt is required" }, 400, origin);
      if (prompt.length > 20000) return json({ error: "Prompt is too long" }, 413, origin);
      const id = crypto.randomUUID();
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_jobs (id,prompt,state,created_at,updated_at) VALUES (?,?, 'queued', ?, ?)"
      ).bind(id, prompt, now, now).run();
      return json({ jobId: id, state: "queued" }, 202, origin);
    }

    const readyMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/ready$/i);
    if (request.method === "POST" && readyMatch) {
      const result = await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='prompt_ready',updated_at=? WHERE id=? AND state='delivered'"
      ).bind(now, readyMatch[1]).run();
      return json({ ready: Number(result.meta && result.meta.changes || 0) > 0 }, 200, origin);
    }

    const failMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/fail$/i);
    if (request.method === "POST" && failMatch) {
      const body = await request.json().catch(() => ({}));
      const error = String(body.error || "تعذر إكمال طلب ChatGPT.").slice(0, 500);
      const result = await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='failed',error=?,updated_at=? WHERE id=? AND state IN ('delivered','prompt_ready')"
      ).bind(error, now, failMatch[1]).run();
      return json({ failed: Number(result.meta && result.meta.changes || 0) > 0 }, 200, origin);
    }

    const progressMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/progress$/i);
    if (request.method === "POST" && progressMatch) {
      const body = await request.json().catch(() => ({}));
      const partialAnswer = String(body.partialAnswer || "").trim();
      const progress = String(body.progress || "ChatGPT ينشئ الإجابة...").slice(0, 300);
      if (!partialAnswer) return json({ error: "Partial answer is required" }, 400, origin);
      if (partialAnswer.length > 200000) return json({ error: "Partial answer is too long" }, 413, origin);
      const job = await env.DB.prepare(
        "SELECT state FROM chatgpt_handoff_jobs WHERE id=?"
      ).bind(progressMatch[1]).first();
      if (!job) return json({ error: "Job not found" }, 404, origin);
      if (job.state === "completed") return json({ updated: false, completed: true }, 200, origin);
      if (job.state !== "prompt_ready" && job.state !== "delivered") {
        return json({ error: "Job is not accepting progress" }, 409, origin);
      }
      await ensureProgressTable(env.DB);
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_progress (id,partial_answer,progress,updated_at) VALUES (?,?,?,?) " +
        "ON CONFLICT(id) DO UPDATE SET partial_answer=excluded.partial_answer,progress=excluded.progress,updated_at=excluded.updated_at"
      ).bind(progressMatch[1], partialAnswer, progress, now).run();
      return json({ updated: true }, 200, origin);
    }

    const resultMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/result$/i);
    if (request.method === "POST" && resultMatch) {
      const body = await request.json().catch(() => ({}));
      const answer = String(body.answer || "").trim();
      if (!answer) return json({ error: "ChatGPT returned an empty answer" }, 400, origin);
      if (answer.length > 200000) return json({ error: "ChatGPT answer is too long" }, 413, origin);
      const job = await env.DB.prepare(
        "SELECT state FROM chatgpt_handoff_jobs WHERE id=?"
      ).bind(resultMatch[1]).first();
      if (!job) return json({ error: "Job not found" }, 404, origin);
      if (job.state !== "prompt_ready" && job.state !== "delivered") {
        return json({ error: "Job is not waiting for a ChatGPT answer" }, 409, origin);
      }
      await ensureResultsTable(env.DB);
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_results (id,answer,created_at) VALUES (?,?,?) " +
        "ON CONFLICT(id) DO UPDATE SET answer=excluded.answer,created_at=excluded.created_at"
      ).bind(resultMatch[1], answer, now).run();
      await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='completed',error=NULL,updated_at=? WHERE id=?"
      ).bind(now, resultMatch[1]).run();
      return json({ completed: true }, 200, origin);
    }

    const jobMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)$/i);
    if (request.method === "GET" && jobMatch) {
      const job = await env.DB.prepare(
        "SELECT id,state,created_at,updated_at,error FROM chatgpt_handoff_jobs WHERE id=?"
      ).bind(jobMatch[1]).first();
      if (!job) return json({ error: "Job not found" }, 404, origin);

      await ensureProgressTable(env.DB);
      const progressRow = await env.DB.prepare(
        "SELECT partial_answer,progress FROM chatgpt_handoff_progress WHERE id=?"
      ).bind(jobMatch[1]).first();
      const partialAnswer = String(progressRow && progressRow.partial_answer || "");
      const progress = String(progressRow && progressRow.progress ||
        (job.state === "completed" ? "اكتملت إجابة ChatGPT." : "ChatGPT ينشئ الإجابة..."));

      if (job.state === "completed") {
        await ensureResultsTable(env.DB);
        const result = await env.DB.prepare(
          "SELECT answer FROM chatgpt_handoff_results WHERE id=?"
        ).bind(jobMatch[1]).first();
        const answer = String(result && result.answer || partialAnswer);
        return json({ ...job, answer, partialAnswer: answer, progress: "اكتملت إجابة ChatGPT." }, 200, origin);
      }
      return json({ ...job, partialAnswer, progress }, 200, origin);
    }

    return json({ error: "Not found" }, 404, origin);
  }
};
