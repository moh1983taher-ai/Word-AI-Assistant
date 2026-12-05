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
let readinessTableReady = false;
const READINESS_TTL_MS = 20000;
const READY_PROOF_TTL_MS = 10000;
const QUEUED_JOB_TTL_MS = 60000;
const SESSION_NOT_READY = "CHATGPT_SESSION_NOT_READY";
const OFFLINE_JOB_MESSAGE = "لم يستلم موصل Chrome الطلب في الوقت المحدد؛ أُلغي قبل الإرسال. افتح جلسة ChatGPT ثم أعد الطلب.";
let resultsTableReady = false;
let progressTableReady = false;
let sessionTablesReady = false;
let attachmentTablesReady = false;
// D1's documented maximum string/row size is 2 MB; keep a small margin
// for the remaining job columns so the complete prompt is stored atomically.
const MAX_JOB_PROMPT_BYTES = 1990000;
async function ensureReadinessTable(db) {
  if (readinessTableReady) return;
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_readiness (" +
    "id TEXT PRIMARY KEY, word_chat_id TEXT NOT NULL, created_at INTEGER NOT NULL, " +
    "expires_at INTEGER NOT NULL, confirmed_at INTEGER NOT NULL DEFAULT 0, " +
    "consumed_at INTEGER NOT NULL DEFAULT 0)"
  ).run();
  readinessTableReady = true;
}

async function pendingReadiness(db, now) {
  await ensureReadinessTable(db);
  const rows = await db.prepare(
    "SELECT id FROM chatgpt_handoff_readiness WHERE expires_at>? AND confirmed_at=0 AND consumed_at=0 ORDER BY created_at LIMIT 8"
  ).bind(now).all();
  return (rows.results || []).map(row => row.id);
}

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


async function ensureAttachmentTables(db) {
  if (attachmentTablesReady) return;
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_attachment_meta (" +
    "job_id TEXT PRIMARY KEY, " +
    "file_name TEXT NOT NULL, " +
    "mime_type TEXT NOT NULL, " +
    "chunk_count INTEGER NOT NULL, " +
    "char_count INTEGER NOT NULL, " +
    "created_at INTEGER NOT NULL)"
  ).run();
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_attachment_chunks (" +
    "job_id TEXT NOT NULL, " +
    "chunk_index INTEGER NOT NULL, " +
    "chunk_text TEXT NOT NULL, " +
    "PRIMARY KEY(job_id,chunk_index))"
  ).run();
  attachmentTablesReady = true;
}

function splitAttachmentContent(value, maxLength) {
  const source = String(value || "");
  const limit = Math.max(1000, Number(maxLength) || 12000);
  const chunks = [];
  let cursor = 0;
  while (cursor < source.length) {
    let end = Math.min(source.length, cursor + limit);
    const last = source.charCodeAt(end - 1);
    if (end < source.length && last >= 0xD800 && last <= 0xDBFF) end--;
    if (end <= cursor) end = Math.min(source.length, cursor + limit + 1);
    chunks.push(source.slice(cursor, end));
    cursor = end;
  }
  return chunks.length ? chunks : [""];
}

async function deleteJobAttachment(db, jobId) {
  await ensureAttachmentTables(db);
  await db.batch([
    db.prepare(
      "DELETE FROM chatgpt_handoff_attachment_chunks WHERE job_id=?"
    ).bind(jobId),
    db.prepare(
      "DELETE FROM chatgpt_handoff_attachment_meta WHERE job_id=?"
    ).bind(jobId)
  ]);
}

function normalizeAttachment(value) {
  if (!value || typeof value !== "object") return null;
  const content = String(value.content || "");
  if (!content) throw new Error("Text attachment content is required");
  const fileName = String(value.fileName || "word-document.txt").trim();
  if (!/^[\w .()\-ء-ي]+\.txt$/i.test(fileName)) {
    throw new Error("Only safe .txt attachment names are supported");
  }
  const mimeType = String(value.mimeType || "text/plain").trim().toLowerCase();
  if (mimeType !== "text/plain") throw new Error("Only text/plain attachments are supported");
  return { fileName, mimeType, content };
}

async function ensureSessionTables(db) {
  if (sessionTablesReady) return;
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_job_context (" +
    "job_id TEXT PRIMARY KEY, " +
    "word_chat_id TEXT NOT NULL)"
  ).run();
  await db.prepare(
    "CREATE TABLE IF NOT EXISTS chatgpt_handoff_sessions (" +
    "word_chat_id TEXT PRIMARY KEY, " +
    "conversation_url TEXT NOT NULL, " +
    "updated_at INTEGER NOT NULL)"
  ).run();
  sessionTablesReady = true;
}

function normalizeConversationUrl(value) {
  try {
    const parsed = new URL(String(value || ""));
    const host = parsed.hostname.toLowerCase();
    if (host !== "chatgpt.com" && host !== "www.chatgpt.com" && host !== "chat.openai.com") return "";
    const match = parsed.pathname.match(/^\/(?:[a-zA-Z0-9_-]+\/)*c\/[a-zA-Z0-9-]+\/?$/);
    return match ? parsed.origin + match[0].replace(/\/$/, "") : "";
  } catch (_) {
    return "";
  }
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

    const sessionMatch = path.match(/^\/v1\/sessions\/([^/]+)$/);
    if (request.method === "GET" && sessionMatch) {
      let wordChatId = "";
      try { wordChatId = decodeURIComponent(sessionMatch[1]).trim(); }
      catch (_) { return json({ error: "Invalid Word chat ID" }, 400, origin); }
      if (!wordChatId || wordChatId.length > 128) {
        return json({ error: "Invalid Word chat ID" }, 400, origin);
      }
      await ensureSessionTables(env.DB);
      const row = await env.DB.prepare(
        "SELECT conversation_url,updated_at FROM chatgpt_handoff_sessions WHERE word_chat_id=?"
      ).bind(wordChatId).first();
      return json({
        wordChatId,
        conversationUrl: String(row && row.conversation_url || ""),
        updatedAt: Number(row && row.updated_at || 0)
      }, 200, origin);
    }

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

    // A heartbeat is only a diagnostic hint. Each submission needs a
    // newly created, short-lived, single-use challenge confirmed by a live
    // ChatGPT renderer AFTER the extension has received its identifier.
    if (request.method === "POST" && path === "/v1/readiness") {
      const body = await request.json().catch(() => ({}));
      const wordChatId = String(body.wordChatId || "").trim();
      if (!wordChatId || wordChatId.length > 128) {
        return json({ error: "Invalid Word chat ID" }, 400, origin);
      }
      await ensureReadinessTable(env.DB);
      await env.DB.prepare("DELETE FROM chatgpt_handoff_readiness WHERE expires_at<=?").bind(now).run();
      const id = crypto.randomUUID();
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_readiness (id,word_chat_id,created_at,expires_at) VALUES (?,?,?,?)"
      ).bind(id, wordChatId, now, now + READINESS_TTL_MS).run();
      return json({ readinessId: id }, 201, origin);
    }

    if (request.method === "POST" && path === "/v1/readiness/confirm") {
      if (origin && !isExtensionOrigin(origin)) return json({ error: "Extension confirmation required" }, 403, origin);
      const body = await request.json().catch(() => ({}));
      const ids = Array.isArray(body.readinessIds)
        ? [...new Set(body.readinessIds.filter(id => typeof id === "string" && /^[a-f0-9-]{36}$/i.test(id)))].slice(0, 8)
        : [];
      if (body.composerReady !== true || !ids.length) return json({ confirmed: false }, 200, origin);
      await ensureReadinessTable(env.DB);
      await env.DB.batch(ids.map(id => env.DB.prepare(
        "UPDATE chatgpt_handoff_readiness SET confirmed_at=? WHERE id=? AND expires_at>? AND confirmed_at=0 AND consumed_at=0"
      ).bind(now, id, now)));
      return json({ confirmed: true }, 200, origin);
    }

    const readinessMatch = path.match(/^\/v1\/readiness\/([a-f0-9-]{36})$/i);
    if (request.method === "GET" && readinessMatch) {
      await ensureReadinessTable(env.DB);
      const row = await env.DB.prepare(
        "SELECT expires_at,confirmed_at,consumed_at FROM chatgpt_handoff_readiness WHERE id=?"
      ).bind(readinessMatch[1]).first();
      const confirmedAt = Number(row && row.confirmed_at || 0);
      const ready = Boolean(row && row.expires_at > now && !row.consumed_at &&
        confirmedAt > 0 && now - confirmedAt < READY_PROOF_TTL_MS);
      return json({
        ready,
        expired: !row || row.expires_at <= now || Boolean(row.consumed_at) ||
          (confirmedAt > 0 && now - confirmedAt >= READY_PROOF_TTL_MS)
      }, 200, origin);
    }

    if (request.method === "GET" && path === "/v1/next") {
      // New connectors probe the live composer before any job is admitted.
      // Return the challenge without claiming a queued job in the same call.
      if (url.searchParams.get("readiness") === "1") {
        const readinessIds = await pendingReadiness(env.DB, now);
        if (readinessIds.length) return json({ job: null, readinessIds }, 200, origin);
      }
      if (!env.LOCAL_RELAY) {
      await recordPresence(env.DB, now, true);
      // Retain the legacy heartbeat row for compatibility with older builds.
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_extension (id,last_seen) VALUES (1,?) " +
        "ON CONFLICT(id) DO UPDATE SET last_seen=excluded.last_seen"
      ).bind(now).run();
      }

      await ensureSessionTables(env.DB);
      const job = await env.DB.prepare(
        "SELECT id,prompt FROM chatgpt_handoff_jobs WHERE state='queued' AND updated_at>? ORDER BY created_at LIMIT 1"
      ).bind(now - QUEUED_JOB_TTL_MS).first();
      if (!job) return json({ job: null }, 200, origin);

      // Old builds could leave queued jobs without a Word chat context. Retire
      // those orphan jobs instead of handing them to the extension as usable work.
      const context = await env.DB.prepare(
        "SELECT word_chat_id FROM chatgpt_handoff_job_context WHERE job_id=?"
      ).bind(job.id).first();
      const wordChatId = String(context && context.word_chat_id || "").trim();
      if (!wordChatId) {
        await env.DB.prepare(
          "UPDATE chatgpt_handoff_jobs SET state='failed',error=?,updated_at=? WHERE id=? AND state='queued'"
        ).bind(
          "الطلب قديم أو وصل بلا معرّف محادثة Word. أعد إرسال السؤال من أدوات الباحث بعد تحديثها.",
          now,
          job.id
        ).run();
        return json({ job: null }, 200, origin);
      }

      // Multiple ChatGPT tabs may poll at nearly the same time. Only the poller
      // that actually changes the row from queued to delivered owns this job.
      const claim = await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='delivered',updated_at=? WHERE id=? AND state='queued' AND updated_at>?"
      ).bind(now, job.id, now - QUEUED_JOB_TTL_MS).run();
      if (Number(claim.meta && claim.meta.changes || 0) !== 1) {
        return json({ job: null }, 200, origin);
      }

      let conversationUrl = "";
      const session = await env.DB.prepare(
        "SELECT conversation_url FROM chatgpt_handoff_sessions WHERE word_chat_id=?"
      ).bind(wordChatId).first();
      conversationUrl = String(session && session.conversation_url || "");
      await ensureAttachmentTables(env.DB);
      const attachmentMeta = await env.DB.prepare(
        "SELECT file_name,mime_type,chunk_count,char_count FROM chatgpt_handoff_attachment_meta WHERE job_id=?"
      ).bind(job.id).first();
      const attachment = attachmentMeta ? {
        fileName: String(attachmentMeta.file_name || "word-document.txt"),
        mimeType: String(attachmentMeta.mime_type || "text/plain"),
        chunkCount: Number(attachmentMeta.chunk_count || 0),
        charCount: Number(attachmentMeta.char_count || 0)
      } : null;
      return json({
        job: { id: job.id, prompt: job.prompt, wordChatId, conversationUrl, attachment }
      }, 200, origin);
    }

    if (request.method === "POST" && path === "/v1/jobs") {
      const body = await request.json().catch(() => ({}));
      const prompt = String(body.prompt || "").trim();
      if (!prompt) return json({ error: "Prompt is required" }, 400, origin);
      const promptBytes = new TextEncoder().encode(prompt).byteLength;
      if (promptBytes > MAX_JOB_PROMPT_BYTES) {
        return json({
          error: "يتجاوز نص الطلب حد التخزين الآمن لوسيط D1 (1.99 ميغابايت). لم يُقسَّم المستند ولم يُقتطع؛ خفّض حجم المستند المطلوب معالجته."
        }, 413, origin);
      }
      const wordChatId = String(body.wordChatId || "").trim();
      if (!wordChatId) {
        return json({ error: "Word chat ID is required; the request was not queued." }, 400, origin);
      }
      if (wordChatId.length > 128) return json({ error: "Word chat ID is too long" }, 400, origin);

      const attachment = normalizeAttachment(body.attachment);
      await ensureReadinessTable(env.DB);
      // Consume the proof atomically. No legacy heartbeat, expired proof,
      // or proof from another Word chat can create an executable job.
      const admission = await env.DB.prepare(
        "UPDATE chatgpt_handoff_readiness SET consumed_at=? WHERE id=? AND word_chat_id=? AND expires_at>? AND confirmed_at>? AND consumed_at=0"
      ).bind(now, String(body.readinessId || ""), wordChatId, now, now - READY_PROOF_TTL_MS).run();
      if (Number(admission.meta && admission.meta.changes || 0) !== 1) {
        return json({ code: SESSION_NOT_READY,
          error: "لم تؤكد جلسة ChatGPT الحالية جاهزيتها؛ لم يُدرج الطلب في قائمة الانتظار." }, 409, origin);
      }
      const id = crypto.randomUUID();
      await ensureSessionTables(env.DB);
      if (attachment) {
        await ensureAttachmentTables(env.DB);
        const chunks = splitAttachmentContent(attachment.content, 12000);
        // Store the TXT in small D1 rows. The job remains invisible to pollers
        // until every chunk and its metadata have been written successfully.
        try {
          for (let offset = 0; offset < chunks.length; offset += 40) {
            const statements = chunks.slice(offset, offset + 40).map((chunk, index) =>
              env.DB.prepare(
                "INSERT INTO chatgpt_handoff_attachment_chunks (job_id,chunk_index,chunk_text) VALUES (?,?,?)"
              ).bind(id, offset + index, chunk)
            );
            await env.DB.batch(statements);
          }
          await env.DB.batch([
            env.DB.prepare(
              "INSERT INTO chatgpt_handoff_jobs (id,prompt,state,created_at,updated_at) VALUES (?,?, 'queued', ?, ?)"
            ).bind(id, prompt, now, now),
            env.DB.prepare(
              "INSERT INTO chatgpt_handoff_job_context (job_id,word_chat_id) VALUES (?,?)"
            ).bind(id, wordChatId),
            env.DB.prepare(
              "INSERT INTO chatgpt_handoff_attachment_meta (job_id,file_name,mime_type,chunk_count,char_count,created_at) VALUES (?,?,?,?,?,?)"
            ).bind(id, attachment.fileName, attachment.mimeType, chunks.length, attachment.content.length, now)
          ]);
        } catch (error) {
          await env.DB.prepare(
            "DELETE FROM chatgpt_handoff_attachment_chunks WHERE job_id=?"
          ).bind(id).run().catch(() => {});
          throw error;
        }
      } else {
        // D1 batch is atomic: the job cannot become visible to pollers unless its
        // Word chat context is committed in the same transaction.
        try {
          await env.DB.batch([
            env.DB.prepare(
              "INSERT INTO chatgpt_handoff_jobs (id,prompt,state,created_at,updated_at) VALUES (?,?, 'queued', ?, ?)"
            ).bind(id, prompt, now, now),
            env.DB.prepare(
              "INSERT INTO chatgpt_handoff_job_context (job_id,word_chat_id) VALUES (?,?)"
            ).bind(id, wordChatId)
          ]);
        } catch (error) {
          console.error("Unable to queue complete ChatGPT handoff prompt:", error);
          return json({
            error: "تعذر حفظ الرسالة كاملة في وسيط ChatGPT؛ لم يُقسَّم المستند ولم يُقتطع. أعد المحاولة بعد التحقق من اتصال الوسيط."
          }, 503, origin);
        }
      }
      return json({
        jobId: id,
        state: "queued",
        wordChatId,
        attachment: attachment ? {
          fileName: attachment.fileName,
          chunkCount: splitAttachmentContent(attachment.content, 12000).length,
          charCount: attachment.content.length
        } : null
      }, 202, origin);
    }

    const readyMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/ready$/i);
    if (request.method === "POST" && readyMatch) {
      const result = await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='prompt_ready',updated_at=? WHERE id=? AND state='delivered'"
      ).bind(now, readyMatch[1]).run();
      return json({ ready: Number(result.meta && result.meta.changes || 0) > 0 }, 200, origin);
    }

    const requeueMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/requeue$/i);
    if (request.method === "POST" && requeueMatch) {
      const result = await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='queued',updated_at=? WHERE id=? AND state='delivered'"
      ).bind(now, requeueMatch[1]).run();
      return json({ requeued: Number(result.meta && result.meta.changes || 0) > 0 }, 200, origin);
    }

    const claimMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/claim$/i);
    if (request.method === "POST" && claimMatch) {
      const result = await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='delivered',updated_at=? WHERE id=? AND state='queued' AND updated_at>?"
      ).bind(now, claimMatch[1], now - QUEUED_JOB_TTL_MS).run();
      return json({ claimed: Number(result.meta && result.meta.changes || 0) > 0 }, 200, origin);
    }

    const failMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/fail$/i);
    if (request.method === "POST" && failMatch) {
      const body = await request.json().catch(() => ({}));
      const error = String(body.error || "تعذر إكمال طلب ChatGPT.").slice(0, 500);
      const result = await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='failed',error=?,updated_at=? WHERE id=? AND state IN ('delivered','prompt_ready')"
      ).bind(error, now, failMatch[1]).run();
      const failed = Number(result.meta && result.meta.changes || 0) > 0;
      if (failed) await deleteJobAttachment(env.DB, failMatch[1]);
      return json({ failed }, 200, origin);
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
      await ensureSessionTables(env.DB);
      const context = await env.DB.prepare(
        "SELECT word_chat_id FROM chatgpt_handoff_job_context WHERE job_id=?"
      ).bind(resultMatch[1]).first();
      const wordChatId = String(context && context.word_chat_id || "");
      const conversationUrl = normalizeConversationUrl(body.conversationUrl);
      // Never mark a Word request complete unless its ChatGPT thread can be
      // persisted. Otherwise a later follow-up could silently enter another chat.
      if (!wordChatId) {
        return json({ error: "Word chat context is missing; refusing to complete an unbound request." }, 409, origin);
      }
      if (!conversationUrl) {
        return json({ error: "A valid ChatGPT conversation URL is required to save this Word chat session." }, 422, origin);
      }

      await ensureResultsTable(env.DB);
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_results (id,answer,created_at) VALUES (?,?,?) " +
        "ON CONFLICT(id) DO UPDATE SET answer=excluded.answer,created_at=excluded.created_at"
      ).bind(resultMatch[1], answer, now).run();
      await env.DB.prepare(
        "INSERT INTO chatgpt_handoff_sessions (word_chat_id,conversation_url,updated_at) VALUES (?,?,?) " +
        "ON CONFLICT(word_chat_id) DO UPDATE SET conversation_url=excluded.conversation_url,updated_at=excluded.updated_at"
      ).bind(wordChatId, conversationUrl, now).run();
      await env.DB.prepare(
        "UPDATE chatgpt_handoff_jobs SET state='completed',error=NULL,updated_at=? WHERE id=?"
      ).bind(now, resultMatch[1]).run();
      // The TXT has already been uploaded to the active ChatGPT conversation.
      // Remove the relay's temporary copy as soon as the answer is safely stored.
      await deleteJobAttachment(env.DB, resultMatch[1]);
      return json({ completed: true }, 200, origin);
    }

    const attachmentChunkMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)\/attachment\/(\d+)$/i);
    if (request.method === "GET" && attachmentChunkMatch) {
      await ensureAttachmentTables(env.DB);
      const jobId = attachmentChunkMatch[1];
      const chunkIndex = Number(attachmentChunkMatch[2]);
      const job = await env.DB.prepare(
        "SELECT state FROM chatgpt_handoff_jobs WHERE id=?"
      ).bind(jobId).first();
      if (!job) return json({ error: "Job not found" }, 404, origin);
      if (job.state !== "delivered" && job.state !== "prompt_ready") {
        return json({ error: "Attachment is not available for this job state" }, 409, origin);
      }
      const meta = await env.DB.prepare(
        "SELECT file_name,mime_type,chunk_count FROM chatgpt_handoff_attachment_meta WHERE job_id=?"
      ).bind(jobId).first();
      if (!meta) return json({ error: "Attachment not found" }, 404, origin);
      if (!Number.isInteger(chunkIndex) || chunkIndex < 0 || chunkIndex >= Number(meta.chunk_count)) {
        return json({ error: "Attachment chunk index is out of range" }, 404, origin);
      }
      const chunk = await env.DB.prepare(
        "SELECT chunk_text FROM chatgpt_handoff_attachment_chunks WHERE job_id=? AND chunk_index=?"
      ).bind(jobId, chunkIndex).first();
      if (!chunk) return json({ error: "Attachment chunk not found" }, 404, origin);
      return json({
        fileName: String(meta.file_name),
        mimeType: String(meta.mime_type),
        chunkIndex,
        chunkCount: Number(meta.chunk_count),
        content: String(chunk.chunk_text || "")
      }, 200, origin);
    }

    const jobMatch = path.match(/^\/v1\/jobs\/([a-f0-9-]+)$/i);
    if (request.method === "GET" && jobMatch) {
      const loadJob = () => env.DB.prepare(
        "SELECT id,state,created_at,updated_at,error FROM chatgpt_handoff_jobs WHERE id=?"
      ).bind(jobMatch[1]).first();
      let job = await loadJob();
      if (!job) return json({ error: "Job not found" }, 404, origin);
      if (job.state === "queued" && Number(job.updated_at) <= now - QUEUED_JOB_TTL_MS) {
        const expired = await env.DB.prepare(
          "UPDATE chatgpt_handoff_jobs SET state='failed',error=?,updated_at=? WHERE id=? AND state='queued' AND updated_at<=?"
        ).bind(OFFLINE_JOB_MESSAGE, now, jobMatch[1], now - QUEUED_JOB_TTL_MS).run();
        if (Number(expired.meta && expired.meta.changes || 0) > 0) await deleteJobAttachment(env.DB, jobMatch[1]);
        job = await loadJob();
        if (!job) return json({ error: "Job not found" }, 404, origin);
      }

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
        await ensureSessionTables(env.DB);
        const context = await env.DB.prepare(
          "SELECT word_chat_id FROM chatgpt_handoff_job_context WHERE job_id=?"
        ).bind(jobMatch[1]).first();
        const wordChatId = String(context && context.word_chat_id || "");
        const session = wordChatId ? await env.DB.prepare(
          "SELECT conversation_url FROM chatgpt_handoff_sessions WHERE word_chat_id=?"
        ).bind(wordChatId).first() : null;
        return json({
          ...job,
          answer,
          partialAnswer: answer,
          progress: "اكتملت إجابة ChatGPT.",
          conversationUrl: String(session && session.conversation_url || "")
        }, 200, origin);
      }
      return json({ ...job, partialAnswer, progress }, 200, origin);
    }

    return json({ error: "Not found" }, 404, origin);
  }
};
