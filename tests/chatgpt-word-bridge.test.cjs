"use strict";

const assert = require("node:assert/strict");
const path = require("node:path");

const bridgePath = path.join(__dirname, "..", "src", "taskpane", "chatgpt-word-bridge.js");
const projectUrl = "https://chatgpt.com/g/g-p-6b11965f8ef08191b04fd62fae494acb/project";
const originalWindow = global.window;
const originalFetch = global.fetch;
const originalSetTimeout = global.setTimeout;
const originalClearTimeout = global.clearTimeout;

const storage = new Map([
  ["CHATGPT_HANDOFF_RELAY_URL_V1", "https://research-tools-test.workers.dev"],
  ["CHATGPT_HANDOFF_RELAY_TOKEN_V1", "t".repeat(40)]
]);

global.window = {
  localStorage: {
    getItem(key) { return storage.has(key) ? storage.get(key) : null; },
    setItem(key, value) { storage.set(key, String(value)); }
  }
};

// The bridge's retry delays are not relevant to these deterministic tests.
global.setTimeout = function (callback) {
  callback();
  return 1;
};
global.clearTimeout = function () {};

delete require.cache[require.resolve(bridgePath)];
require(bridgePath);
const bridge = global.window.ChatGPTWordBridge;

function response(data, ok) {
  return {
    ok: ok !== false,
    status: ok === false ? 503 : 200,
    async json() { return data; }
  };
}

function installFetch(handler) {
  const calls = [];
  global.fetch = async function (url, init) {
    const parsed = new URL(url);
    const options = init || {};
    calls.push({
      url: String(url),
      path: parsed.pathname,
      method: String(options.method || "GET").toUpperCase(),
      body: options.body ? JSON.parse(options.body) : null
    });
    return handler(calls[calls.length - 1], calls);
  };
  return calls;
}

async function main() {
  const sessionCalls = installFetch(call => {
    assert.equal(call.path, "/v1/sessions/word-chat-session");
    return response({
      wordChatId: "word-chat-session",
      conversationUrl: "https://chatgpt.com/c/saved-thread",
      updatedAt: 123
    });
  });
  const savedSession = await bridge.getSession("word-chat-session");
  assert.equal(savedSession.wordChatId, "word-chat-session");
  assert.equal(savedSession.conversationUrl, "https://chatgpt.com/c/saved-thread");
  assert.equal(sessionCalls.length, 1);

  const legacySessionCalls = installFetch(() => response({ error: "Not found" }, false));
  const legacySession = await bridge.getSession("word-chat-legacy-worker");
  assert.equal(legacySession.conversationUrl, "",
    "an older Worker must force safe re-attachment rather than fail Word tools");
  assert.equal(legacySessionCalls.length, 1);

  // A missing ChatGPT tab is detected before a job is enqueued.
  const offlineCalls = installFetch(call => {
    assert.equal(call.path, "/v1/status");
    return response({ extensionSeen: false, composerReady: false, lastSeen: 0 });
  });
  await assert.rejects(
    () => bridge.preparePrompt("اختبر اتصال الجلسة.", { wordChatId: "word-chat-offline" }),
    error => {
      assert.equal(error.code, "CHATGPT_SESSION_NOT_READY");
      assert.equal(error.helpUrl, projectUrl);
      assert.equal(error.sessionStatus.extensionSeen, false);
      assert.match(error.message, /لم أرسل السؤال/);
      assert.ok(error.message.includes(projectUrl));
      assert.ok(error.message.includes('target="_blank"'));
      assert.ok(error.message.includes("فتح مشروع مساعد Word في ChatGPT"));
      return true;
    }
  );
  assert.equal(offlineCalls.length, 4, "the bridge should briefly allow a newly opened ChatGPT tab to report presence");
  assert.ok(offlineCalls.every(call => call.path === "/v1/status"));
  assert.equal(offlineCalls.some(call => call.path === "/v1/jobs"), false,
    "an offline session must not receive a queued Word request");

  // A detected page without a ready composer is also rejected before enqueue.
  const notReadyCalls = installFetch(call => {
    assert.equal(call.path, "/v1/status");
    return response({ extensionSeen: true, composerReady: false, lastSeen: Date.now() });
  });
  await assert.rejects(
    () => bridge.preparePrompt("لا ترسل قبل جاهزية مربع الكتابة.", { wordChatId: "word-chat-not-ready" }),
    error => {
      assert.equal(error.code, "CHATGPT_SESSION_NOT_READY");
      assert.equal(error.sessionStatus.extensionSeen, true);
      assert.equal(error.sessionStatus.composerReady, false);
      assert.match(error.message, /مربع كتابة الرسالة غير جاهز/);
      assert.ok(error.message.includes(projectUrl));
      return true;
    }
  );
  assert.equal(notReadyCalls.length, 4);
  assert.equal(notReadyCalls.some(call => call.path === "/v1/jobs"), false);

  // With a live composer, the readiness check must precede job creation and
  // the original Word session ID must still be attached to the job.
  const readyCalls = installFetch(call => {
    if (call.path === "/v1/status") {
      return response({ extensionSeen: true, composerReady: true, lastSeen: Date.now() });
    }
    if (call.path === "/v1/jobs" && call.method === "POST") {
      assert.equal(call.body.prompt, "أجب عن السؤال.");
      assert.equal(call.body.wordChatId, "word-chat-ready");
      return response({ jobId: "job-ready-1", wordChatId: "word-chat-ready" });
    }
    if (call.path === "/v1/jobs/job-ready-1") {
      return response({ state: "completed", answer: "وصلت الإجابة بنجاح.", conversationUrl: "https://chatgpt.com/c/word-chat-ready" });
    }
    throw new Error("Unexpected request: " + call.method + " " + call.path);
  });

  const progress = [];
  const result = await bridge.preparePrompt("أجب عن السؤال.", {
    wordChatId: "word-chat-ready",
    onProgress: update => progress.push(update)
  });
  assert.equal(result.ready, true);
  assert.equal(result.answer, "وصلت الإجابة بنجاح.");
  assert.equal(result.conversationUrl, "https://chatgpt.com/c/word-chat-ready");
  assert.equal(readyCalls[0].path, "/v1/status");
  assert.equal(readyCalls[1].path, "/v1/jobs");
  assert.ok(progress.some(update => update.state === "completed"));

  // A transient polling error must not create another job or resubmit.
  let polls = 0;
  const reconnectCalls = installFetch(call => {
    if (call.path === "/v1/status") return response({ extensionSeen: true, composerReady: true });
    if (call.path === "/v1/jobs") return response({ jobId: "job-reconnect", wordChatId: "word-chat-reconnect" });
    if (call.path === "/v1/jobs/job-reconnect") {
      polls++;
      if (polls === 1) throw new Error("temporary network interruption");
      if (polls === 2) return response({ error: "temporary service unavailable" }, false);
      if (polls === 3) return response({ state: "prompt_ready", partialAnswer: "نص ظاهر" });
      return response({ state: "completed", answer: "الإجابة النهائية", conversationUrl: "https://chatgpt.com/c/reconnect" });
    }
    throw new Error("Unexpected request " + call.path);
  });
  const updates = [];
  const recovered = await bridge.preparePrompt("سؤال تجريبي", {
    wordChatId: "word-chat-reconnect", onProgress: update => updates.push(update)
  });
  assert.equal(recovered.answer, "الإجابة النهائية");
  assert.equal(reconnectCalls.filter(call => call.method === "POST").length, 1);
  assert.ok(updates.some(update => update.state === "reconnecting"));
  assert.ok(updates.some(update => update.answer === "نص ظاهر"));
  // A final answer must never silently become a partial fragment.
  installFetch(call => {
    if (call.path === "/v1/status") return response({ extensionSeen: true, composerReady: true });
    if (call.path === "/v1/jobs") return response({ jobId: "job-incomplete", wordChatId: "word-chat-incomplete" });
    return response({ state: "completed", partialAnswer: "جزء غير مكتمل" });
  });
  await assert.rejects(() => bridge.preparePrompt("اختبار", { wordChatId: "word-chat-incomplete" }),
    /لم يستلم نص الإجابة/);

  console.log("ChatGPT session readiness checks passed.");
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
}).finally(() => {
  if (originalWindow === undefined) delete global.window;
  else global.window = originalWindow;
  if (originalFetch === undefined) delete global.fetch;
  else global.fetch = originalFetch;
  global.setTimeout = originalSetTimeout;
  global.clearTimeout = originalClearTimeout;
});
