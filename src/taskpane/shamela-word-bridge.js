/* Cloudflare relay adapter for direct Shamela searches from the Word task pane. */
(function attachShamelaWordBridge(root) {
  "use strict";
  if (root.ShamelaWordBridge) return;

  const BASE_URL = "https://shamela-relay.moh1983taher.workers.dev";
  const SIGN_IN_URL = "https://shamela.ws/ai";
  const TOKEN_KEY = "SHAMELA_RELAY_TOKEN_V1";
  const POLL_INTERVAL_MS = 1200;
  const MAX_WAIT_MS = 30 * 60 * 1000;

  function getToken() {
    let token = "";
    try { token = String(root.localStorage.getItem(TOKEN_KEY) || "").trim(); }
    catch (_) { /* The task pane may restrict local storage. */ }
    if (token) return token;
    const entered = root.prompt(
      "أدخل رمز الربط RELAY_TOKEN المحفوظ في Cloudflare. سيُحفظ محليًا في أدوات الباحث."
    );
    token = String(entered || "").trim();
    if (!token) throw new Error("لم يُدخل رمز ربط الشاملة.");
    try { root.localStorage.setItem(TOKEN_KEY, token); }
    catch (_) { throw new Error("تعذر حفظ رمز الربط محليًا في أدوات الباحث."); }
    return token;
  }

  async function request(path, options) {
    const token = getToken();
    const settings = options || {};
    const headers = new Headers(settings.headers || {});
    headers.set("Authorization", "Bearer " + token);
    if (settings.body && !headers.has("Content-Type")) headers.set("Content-Type", "application/json");
    const response = await fetch(BASE_URL + path, Object.assign({
      method: "GET", mode: "cors", credentials: "omit", cache: "no-store", headers
    }, settings, { headers }));
    const data = await response.json().catch(function () { return {}; });
    if (!response.ok) {
      const error = new Error(data.error || data.message || ("وسيط الشاملة HTTP " + response.status));
      error.status = response.status;
      error.data = data;
      throw error;
    }
    return data;
  }

  function sleep(ms) {
    return new Promise(function (resolve) { setTimeout(resolve, ms); });
  }

  async function getStatus() {
    const status = await request("/v1/extension/status", { method: "GET" });
    return {
      extensionSeen: status.extensionSeen === true,
      shamelaAuthenticated: status.shamelaAuthenticated === true,
      limits: status.limits || null,
      checkedAt: status.checkedAt || null
    };
  }

  async function askShamela(query, options) {
    const text = String(query || "").trim();
    if (!text) throw new Error("اكتب السؤال أولًا.");
    if (text.length > 11500) throw new Error("السؤال وسياقه أطول من الحد المسموح للشاملة.");
    const settings = options || {};
    const accepted = await request("/v1/jobs", {
      method: "POST",
      body: JSON.stringify({ query: text, threadId: String(settings.threadId || "").trim() || null })
    });
    if (!accepted.jobId) throw new Error("لم يُرجع وسيط الشاملة معرّف الطلب.");

    const startedAt = Date.now();
    let lastSnapshot = "";
    while (Date.now() - startedAt < MAX_WAIT_MS) {
      await sleep(POLL_INTERVAL_MS);
      const job = await request("/v1/jobs/" + encodeURIComponent(accepted.jobId), { method: "GET" });
      const partialAnswer = typeof job.partialAnswer === "string" ? job.partialAnswer : "";
      const sources = Array.isArray(job.sources) ? job.sources : [];
      const snapshot = [job.state || "", job.progress || "", partialAnswer.length, sources.length, job.error || ""].join("|");
      if (snapshot !== lastSnapshot) {
        lastSnapshot = snapshot;
        if (typeof settings.onProgress === "function") {
          settings.onProgress({
            state: job.state || "running",
            progress: String(job.progress || "الشاملة تنفذ البحث..."),
            answer: partialAnswer,
            sources: sources
          });
        }
      }
      if (job.state === "completed") {
        const result = job.result || {};
        return {
          answer: String(result.answer || partialAnswer),
          sources: Array.isArray(result.sources) ? result.sources : sources,
          sourceAudit: result.sourceAudit || null,
          runId: String(result.runId || ""),
          terminal: String(result.terminal || "run_completed"),
          threadId: String(result.threadId || job.threadId || "").trim() || null
        };
      }
      if (job.state === "failed") {
        const error = new Error(String(job.error || "تعذر إكمال طلب الشاملة."));
        error.partialAnswer = partialAnswer;
        error.sources = sources;
        error.threadId = String(job.threadId || "").trim() || null;
        throw error;
      }
    }
    throw new Error("تجاوز البحث الوقت المتوقع. بقي الطلب محفوظًا في وسيط الشاملة.");
  }

  root.ShamelaWordBridge = Object.freeze({
    baseUrl: BASE_URL,
    signInUrl: SIGN_IN_URL,
    getStatus: getStatus,
    askShamela: askShamela
  });
})(typeof window !== "undefined" ? window : globalThis);
