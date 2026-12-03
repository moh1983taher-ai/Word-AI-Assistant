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
    throw new Error("تعذر الوصول إلى Worker: " + (error && error.message ? error.message : String(error)));
  }
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    throw new Error(data.error || ("Worker أعاد HTTP " + response.status));
  }
  return data;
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
      relay("/v1/jobs/" + encodeURIComponent(jobId) + "/attachment/" + chunkIndex, {
        method: "GET"
      }).then(data => ({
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
    respondWith(relay("/v1/jobs/" + encodeURIComponent(jobId) + "/ready", {
      method: "POST", body: JSON.stringify({})
    }).then(data => ({ ready: data.ready === true })), sendResponse);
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
    respondWith(relay("/v1/jobs/" + encodeURIComponent(jobId) + "/result", {
      method: "POST",
      body: JSON.stringify({
        answer,
        conversationUrl: String(message.conversationUrl || "")
      })
    }).then(data => ({ completed: data.completed === true })), sendResponse);
    return true;
  }
});
