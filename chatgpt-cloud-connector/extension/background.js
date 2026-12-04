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
    respondWith(relay("/v1/next", { method: "GET" }).then(data => ({ job: data.job || null })), sendResponse);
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
