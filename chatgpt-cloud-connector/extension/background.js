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
  const response = await fetch(config.relayUrl + path, {
    ...init,
    headers: {
      ...(init && init.headers || {}),
      "Authorization": "Bearer " + config.relayToken,
      ...(init && init.body ? { "Content-Type": "application/json" } : {})
    },
    cache: "no-store"
  });
  const data = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(data.error || ("Relay HTTP " + response.status));
  return data;
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (!message || !message.type) return;
  if (message.type === "CHATGPT_HANDOFF_NEXT") {
    relay("/v1/next", { method: "GET" })
      .then(data => sendResponse({ ok: true, job: data.job || null }))
      .catch(error => sendResponse({ ok: false, error: error.message }));
    return true;
  }
  if (message.type === "CHATGPT_HANDOFF_READY") {
    relay("/v1/jobs/" + encodeURIComponent(message.jobId) + "/ready", {
      method: "POST", body: JSON.stringify({})
    }).then(data => sendResponse({ ok: true, ready: data.ready === true }))
      .catch(error => sendResponse({ ok: false, error: error.message }));
    return true;
  }
});