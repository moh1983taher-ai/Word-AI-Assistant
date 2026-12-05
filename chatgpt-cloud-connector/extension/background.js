const DEFAULT_RELAY = "https://chatgpt-handoff-relay.example.workers.dev";

async function settings() {
  const saved = await chrome.storage.local.get(["relayUrl", "relayToken"]);
  return {
    relayUrl: String(saved.relayUrl || DEFAULT_RELAY).replace(/\/$/, ""),
    relayToken: String(saved.relayToken || "").trim()
  };
}

async function relay(path, init) {
  const config = await settings();
  if (!config.relayToken) throw new Error("أدخل رمز الربط في إعدادات إضافة ChatGPT.");
  if (!config.relayUrl || config.relayUrl.includes(".example.workers.dev")) {
    throw new Error("عنوان Worker غير محفوظ في إعدادات إضافة ChatGPT.");
  }
  let response;
  try {
    response = await fetch(config.relayUrl + path, {
      ...init,
      headers: {
        ...(init && init.headers || {}),
        "Authorization": "Bearer " + config.relayToken,
        ...(init && init.body ? { "Content-Type": "application/json" } : {})
      },
      cache: "no-store"
    });
  } catch (error) {
    const failure = new Error("تعذر الوصول إلى Worker: " + (error && error.message ? error.message : String(error)));
    failure.transient = true;
    throw failure;
  }
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const failure = new Error(data.error || ("Worker أعاد HTTP " + response.status));
    failure.status = response.status;
    failure.transient = response.status === 408 || response.status === 429 || response.status >= 500;
    throw failure;
  }
  return data;
}

function pause(ms) { return new Promise(resolve => setTimeout(resolve, ms)); }

// Retry read-only operations and reconcile ambiguous acknowledgements before
// replaying writes. Never retry a browser submission or a queue claim blindly.
async function retryRead(path) {
  for (let attempt = 0; ; attempt++) {
    try { return await relay(path, { method: "GET" }); }
    catch (error) {
      if (!error.transient || attempt >= 3) throw error;
      await pause(500 * Math.pow(2, attempt));
    }
  }
}

async function acknowledgedWrite(jobId, action, body, expectedState, field) {
  const path = "/v1/jobs/" + encodeURIComponent(jobId);
  let failure;
  for (let attempt = 0; attempt < 4; attempt++) {
    try {
      const result = await relay(path + "/" + action, {
        method: "POST", body: JSON.stringify(body)
      });
      if (result[field] === true) return result;
      failure = new Error("لم يؤكد العامل السحابي العملية: " + action);
    } catch (error) {
      failure = error;
      if (!error.transient && error.status !== 409) throw error;
    }
    const current = await retryRead(path);
    if (current.state === expectedState) {
      // For a completed response, confirm that it is the very same answer.
      if (action !== "result" || String(current.answer || "").trim() === body.answer) {
        return { [field]: true };
      }
      throw new Error("اكتمل الطلب بإجابة مختلفة؛ لم أستبدلها.");
    }
    if (current.state === "failed" || current.state === "completed") throw failure;
    if (attempt < 3) await pause(500 * Math.pow(2, attempt));
  }
  throw failure;
}

function respondWith(promise, sendResponse) {
  promise.then(
    data => sendResponse({ ok: true, ...data }),
    error => sendResponse({ ok: false, error: error && error.message ? error.message : String(error) })
  );
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (!message || !message.type) return;

  if (message.type === "CHATGPT_HANDOFF_DIAGNOSTIC") {
    respondWith(relay("/v1/status", { method: "GET" }).then(data => ({
      workerReachable: true,
      extensionSeen: data.extensionSeen === true,
      composerReady: data.composerReady === true,
      lastSeen: Number(data.lastSeen || 0)
    })), sendResponse);
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_HEARTBEAT") {
    respondWith(relay("/v1/heartbeat", {
      method: "POST",
      body: JSON.stringify({ composerReady: message.composerReady === true })
    }), sendResponse);
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_NEXT") {
    respondWith(relay("/v1/next?readiness=1", { method: "GET" }).then(async data => {
      if (Array.isArray(data.readinessIds) && data.readinessIds.length) {
        // Obtain a new DOM acknowledgement from this exact renderer AFTER
        // receiving the challenge. Never confirm from a cached heartbeat.
        if (sender.tab && Number.isInteger(sender.tab.id) && chrome.tabs) {
          const tab = await chrome.tabs.get(sender.tab.id).catch(() => null);
          const live = tab ? await wakeTab(tab) : null;
          if (live && live.response.composerReady === true) {
            await relay("/v1/readiness/confirm", {
              method: "POST",
              body: JSON.stringify({ readinessIds: data.readinessIds, composerReady: true })
            });
          }
        }
        return { job: null };
      }
      // Only a tab that actually received a Word job is protected here.
      // Protection is best effort; never lose a claimed job if it fails.
      if (data.job && sender.tab && Number.isInteger(sender.tab.id)) {
        protectHandoffTab(sender.tab.id).catch(logBackgroundError);
      }
      return { job: data.job || null };
    }), sendResponse);
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_ATTACHMENT_CHUNK") {
    const jobId = String(message.jobId || "");
    const chunkIndex = Number(message.chunkIndex);
    if (!jobId || !Number.isInteger(chunkIndex) || chunkIndex < 0) {
      sendResponse({ ok: false, error: "معرّف الطلب أو رقم جزء الملف غير صالح." });
      return false;
    }
    respondWith(
      retryRead("/v1/jobs/" + encodeURIComponent(jobId) + "/attachment/" + chunkIndex).then(data => ({
        fileName: String(data.fileName || ""),
        mimeType: String(data.mimeType || "text/plain"),
        chunkIndex: Number(data.chunkIndex),
        chunkCount: Number(data.chunkCount),
        content: String(data.content || "")
      })),
      sendResponse
    );
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_READY") {
    const jobId = String(message.jobId || "");
    if (!jobId) {
      sendResponse({ ok: false, error: "معرّف الطلب مفقود." });
      return false;
    }
    respondWith(acknowledgedWrite(jobId, "ready", {}, "prompt_ready", "ready")
      .then(data => ({ ready: data.ready === true })), sendResponse);
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_REQUEUE" || message.type === "CHATGPT_HANDOFF_CLAIM") {
    const jobId = String(message.jobId || "");
    if (!jobId) {
      sendResponse({ ok: false, error: "معرّف الطلب مفقود." });
      return false;
    }
    const action = message.type === "CHATGPT_HANDOFF_REQUEUE" ? "requeue" : "claim";
    const field = action === "requeue" ? "requeued" : "claimed";
    respondWith(relay("/v1/jobs/" + encodeURIComponent(jobId) + "/" + action, {
      method: "POST",
      body: JSON.stringify({})
    }).then(data => ({ [field]: data[field] === true })), sendResponse);
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_FAIL") {
    const jobId = String(message.jobId || "");
    if (!jobId) {
      sendResponse({ ok: false, error: "معرّف الطلب مفقود." });
      return false;
    }
    respondWith(relay("/v1/jobs/" + encodeURIComponent(jobId) + "/fail", {
      method: "POST",
      body: JSON.stringify({ error: String(message.error || "تعذر إكمال طلب ChatGPT.") })
    }).then(data => ({ failed: data.failed === true })), sendResponse);
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_PROGRESS") {
    const jobId = String(message.jobId || "");
    const partialAnswer = String(message.partialAnswer || "").trim();
    if (!jobId || !partialAnswer) {
      sendResponse({ ok: false, error: "معرّف الطلب أو نص الإجابة الجزئية مفقود." });
      return false;
    }
    respondWith(relay("/v1/jobs/" + encodeURIComponent(jobId) + "/progress", {
      method: "POST",
      body: JSON.stringify({
        partialAnswer,
        progress: String(message.progress || "ChatGPT ينشئ الإجابة...")
      })
    }).then(data => ({ updated: data.updated === true })), sendResponse);
    return true;
  }

  if (message.type === "CHATGPT_HANDOFF_RESULT") {
    const jobId = String(message.jobId || "");
    const answer = String(message.answer || "").trim();
    if (!jobId || !answer) {
      sendResponse({ ok: false, error: "معرّف الطلب أو نص الإجابة مفقود." });
      return false;
    }
    respondWith(acknowledgedWrite(jobId, "result", {
      answer,
      conversationUrl: String(message.conversationUrl || "")
    }, "completed", "completed").then(data => ({ completed: data.completed === true })), sendResponse);
    return true;
  }
});


// The renderer's timers are not reliable when Chrome is covered by Word or
// the tab is hidden. Wake the existing content script from the extension
// service worker. It still owns the DOM and uses its original single-job lock.
// Never claim a job in the service worker before a live renderer can process it.
const CHATGPT_TAB_PATTERNS = ["https://chatgpt.com/*", "https://chat.openai.com/*"];
const HANDOFF_WAKE_ALARM = "researchtools-chatgpt-handoff-wake";
const PROTECTED_TAB_KEY = "researchtoolsHandoffProtectedTabs";
const FAST_WAKE_MS = 5000;
let wakeInFlight = false;
let fastWakeTimer = null;
let protectionQueue = Promise.resolve();
let lastBackgroundState = "";

function logBackgroundError(error) {
  console.warn("Research Tools background handoff:", String(error && error.message || error));
}

function isChatGPTTabUrl(value) {
  try {
    const url = new URL(String(value || ""));
    return url.protocol === "https:" &&
      (url.hostname === "chatgpt.com" || url.hostname === "chat.openai.com");
  } catch (_) { return false; }
}

function updateProtection(task) {
  const operation = protectionQueue.catch(() => {}).then(task);
  protectionQueue = operation.catch(() => {});
  return operation;
}

function protectHandoffTab(tabId, onlyIfNone = false) {
  if (!chrome.tabs || !chrome.storage.session || !Number.isInteger(tabId)) return Promise.resolve();
  return updateProtection(async () => {
    const saved = await chrome.storage.session.get(PROTECTED_TAB_KEY);
    const protectedIds = Array.isArray(saved[PROTECTED_TAB_KEY]) ? saved[PROTECTED_TAB_KEY] : [];
    if (protectedIds.includes(tabId) || (onlyIfNone && protectedIds.length)) return;
    const tab = await chrome.tabs.get(tabId);
    if (!isChatGPTTabUrl(tab.url) || tab.discarded || tab.frozen ||
        tab.autoDiscardable !== true) return;
    // Remember only changes made by this extension. Leave the user's own
    // auto-discard setting untouched and restore ours when leaving ChatGPT.
    await chrome.storage.session.set({ [PROTECTED_TAB_KEY]: [...protectedIds, tabId] });
    try {
      await chrome.tabs.update(tabId, { autoDiscardable: false });
    } catch (error) {
      await chrome.storage.session.set({ [PROTECTED_TAB_KEY]: protectedIds });
      throw error;
    }
  });
}

function releaseHandoffTab(tabId, removed) {
  if (!chrome.storage.session) return Promise.resolve();
  return updateProtection(async () => {
    const saved = await chrome.storage.session.get(PROTECTED_TAB_KEY);
    const protectedIds = Array.isArray(saved[PROTECTED_TAB_KEY]) ? saved[PROTECTED_TAB_KEY] : [];
    if (!protectedIds.includes(tabId)) return;
    if (!removed) {
      try { await chrome.tabs.update(tabId, { autoDiscardable: true }); }
      catch (error) { logBackgroundError(error); }
    }
    await chrome.storage.session.set({ [PROTECTED_TAB_KEY]: protectedIds.filter(id => id !== tabId) });
  });
}

async function wakeTab(tab) {
  if (!Number.isInteger(tab.id) || tab.discarded || tab.frozen || !isChatGPTTabUrl(tab.url)) return null;
  let timeout;
  try {
    // A renderer can disappear or be suspended after tabs.query; do not let
    // an unresponsive tab prevent the scheduler from checking other tabs.
    const response = await Promise.race([
      chrome.tabs.sendMessage(tab.id, { type: "CHATGPT_HANDOFF_BACKGROUND_WAKE" }, { frameId: 0 }),
      new Promise(resolve => { timeout = setTimeout(() => resolve(null), 3000); })
    ]);
    return response && response.received === true ? { tab, response } : null;
  } catch (_) { return null; }
  finally { if (timeout !== undefined) clearTimeout(timeout); }
}

async function wakeChatGPTTabs() {
  if (wakeInFlight) return;
  wakeInFlight = true;
  try {
    const config = await settings();
    if (!config.relayToken || config.relayUrl.includes(".example.workers.dev")) {
      stopFastWake();
      return;
    }
    const tabs = await chrome.tabs.query({ url: CHATGPT_TAB_PATTERNS });
    if (!tabs.length) {
      stopFastWake();
      return;
    }
    // Wake every live ChatGPT renderer so a running answer can also finish
    // in the background. The existing per-origin lock and atomic relay claim
    // decide which renderer may handle the next request.
    const replies = (await Promise.all(tabs.map(wakeTab))).filter(Boolean);
    const ready = replies.filter(item => item.response.composerReady === true);
    // Keep at least one available Word handoff tab from automatic discard.
    // Prefer the dedicated project and then an already active tab, without
    // activating it or focusing its window.
    ready.sort((a, b) =>
      Number(/\/g\/g-p-/.test(b.tab.url || "")) - Number(/\/g\/g-p-/.test(a.tab.url || "")) ||
      Number(Boolean(b.tab.active)) - Number(Boolean(a.tab.active))
    );
    if (ready.length) await protectHandoffTab(ready[0].tab.id, true).catch(logBackgroundError);
    const state = JSON.stringify({
      tabs: tabs.length, ready: ready.length, responding: replies.length,
      frozen: tabs.filter(tab => tab.frozen).length,
      discarded: tabs.filter(tab => tab.discarded).length
    });
    if (state !== lastBackgroundState) {
      lastBackgroundState = state;
      console.info("Research Tools background handoff status", JSON.parse(state));
    }
    // This short timer is only an optimization while the service worker is
    // alive. The alarm below is the durable wake-up if Chrome suspends it.
    if (replies.length) startFastWake();
    else stopFastWake();
  } catch (error) {
    logBackgroundError(error);
  } finally { wakeInFlight = false; }
}

function startFastWake() {
  if (fastWakeTimer === null) fastWakeTimer = setInterval(() => {
    wakeChatGPTTabs();
  }, FAST_WAKE_MS);
}
function stopFastWake() {
  if (fastWakeTimer !== null) clearInterval(fastWakeTimer);
  fastWakeTimer = null;
}

async function ensureWakeAlarm() {
  const alarm = await chrome.alarms.get(HANDOFF_WAKE_ALARM);
  if (!alarm) await chrome.alarms.create(HANDOFF_WAKE_ALARM, { periodInMinutes: 0.5 });
}
function startBackgroundHandoff() {
  ensureWakeAlarm().catch(logBackgroundError);
  wakeChatGPTTabs();
}

// Register the listeners synchronously at service-worker startup. Recreate
// the alarm if Chrome clears it, and immediately wake after a page loads.
if (chrome.alarms && chrome.tabs && chrome.storage.session) {
  chrome.alarms.onAlarm.addListener(alarm => {
    if (alarm.name === HANDOFF_WAKE_ALARM) wakeChatGPTTabs();
  });
  chrome.runtime.onInstalled.addListener(startBackgroundHandoff);
  chrome.runtime.onStartup.addListener(startBackgroundHandoff);
  chrome.tabs.onUpdated.addListener((tabId, changeInfo, tab) => {
    if (changeInfo.status === "complete" || changeInfo.frozen === false) {
      if (isChatGPTTabUrl(tab.url)) wakeChatGPTTabs();
      else if (changeInfo.status === "complete") releaseHandoffTab(tabId, false).catch(logBackgroundError);
    }
    if (changeInfo.url && !isChatGPTTabUrl(changeInfo.url)) {
      releaseHandoffTab(tabId, false).catch(logBackgroundError);
    }
  });
  chrome.tabs.onRemoved.addListener(tabId => {
    releaseHandoffTab(tabId, true).catch(logBackgroundError);
  });
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === "local" && (changes.relayUrl || changes.relayToken)) startBackgroundHandoff();
  });
  startBackgroundHandoff();
}
