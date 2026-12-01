/* Cloudflare relay adapter for direct Shamela searches from the Word task pane. */
(function attachShamelaWordBridge(root) {
  "use strict";
  if (root.ShamelaWordBridge) return;

  const BASE_URL = "https://shamela-relay.moh1983taher.workers.dev";
  const SIGN_IN_URL = "https://shamela.ws/ai";
  const TOKEN_KEY = "SHAMELA_RELAY_TOKEN_V1";
  const POLL_INTERVAL_MS = 1200;
  const MAX_WAIT_MS = 30 * 60 * 1000;

  function readSavedToken() {
    try { return String(root.localStorage.getItem(TOKEN_KEY) || "").trim(); }
    catch (_) { return ""; }
  }

  function saveToken(token) {
    try {
      root.localStorage.setItem(TOKEN_KEY, token);
      return true;
    } catch (_) {
      return false;
    }
  }

  function askForToken() {
    return new Promise(function (resolve, reject) {
      if (!root.document || !root.document.body) {
        reject(new Error("تعذر فتح نافذة إدخال رمز الربط داخل أدوات الباحث."));
        return;
      }

      const existing = root.document.getElementById("shamela-relay-token-dialog");
      if (existing) {
        const field = existing.querySelector("input");
        if (field) field.focus();
        return;
      }

      const overlay = root.document.createElement("div");
      overlay.id = "shamela-relay-token-dialog";
      overlay.dir = "rtl";
      overlay.style.cssText = [
        "position:fixed","inset:0","z-index:2147483647",
        "display:flex","align-items:center","justify-content:center",
        "padding:18px","background:rgba(15,23,42,.52)"
      ].join(";");

      const panel = root.document.createElement("div");
      panel.style.cssText = [
        "width:min(420px,100%)","box-sizing:border-box","padding:22px",
        "border-radius:14px","background:#fff","color:#172033",
        "box-shadow:0 18px 60px rgba(0,0,0,.28)",
        "font:14px/1.6 Segoe UI,Tahoma,Arial,sans-serif"
      ].join(";");

      const title = root.document.createElement("div");
      title.textContent = "ربط الشاملة المباشرة";
      title.style.cssText = "font-size:17px;font-weight:700;margin-bottom:8px";

      const help = root.document.createElement("div");
      help.textContent = "الصق رمز RELAY_TOKEN المحفوظ في إعدادات Cloudflare. سيُحفظ محليًا في أدوات الباحث.";
      help.style.cssText = "margin-bottom:14px;color:#475569";

      const input = root.document.createElement("input");
      input.type = "password";
      input.autocomplete = "off";
      input.spellcheck = false;
      input.placeholder = "الصق الرمز السري هنا";
      input.style.cssText = [
        "display:block","width:100%","box-sizing:border-box","padding:11px 12px",
        "border:1px solid #cbd5e1","border-radius:8px","font:14px Segoe UI,Tahoma,Arial"
      ].join(";");

      const error = root.document.createElement("div");
      error.setAttribute("role", "alert");
      error.style.cssText = "min-height:20px;margin-top:7px;color:#b42318;font-size:12px";

      const actions = root.document.createElement("div");
      actions.style.cssText = "display:flex;gap:8px;justify-content:flex-start;margin-top:14px";

      const save = root.document.createElement("button");
      save.type = "button";
      save.textContent = "حفظ ومتابعة";
      save.style.cssText = "padding:9px 16px;border:0;border-radius:8px;background:#2563eb;color:white;font-weight:600;cursor:pointer";

      const cancel = root.document.createElement("button");
      cancel.type = "button";
      cancel.textContent = "إلغاء";
      cancel.style.cssText = "padding:9px 16px;border:1px solid #cbd5e1;border-radius:8px;background:#fff;color:#334155;cursor:pointer";

      function close() {
        if (overlay.parentNode) overlay.parentNode.removeChild(overlay);
      }
      function submit() {
        const token = String(input.value || "").trim();
        if (token.length < 32) {
          error.textContent = "الرمز غير مكتمل؛ أدخل الرمز السري كاملًا.";
          input.focus();
          return;
        }
        if (!saveToken(token)) {
          error.textContent = "تعذر حفظ الرمز في مساحة تخزين أدوات الباحث.";
          return;
        }
        close();
        resolve(token);
      }

      save.addEventListener("click", submit);
      cancel.addEventListener("click", function () {
        close();
        reject(new Error("أُلغي إدخال رمز ربط الشاملة."));
      });
      input.addEventListener("keydown", function (event) {
        if (event.key === "Enter") submit();
        if (event.key === "Escape") cancel.click();
      });
      panel.appendChild(title);
      panel.appendChild(help);
      panel.appendChild(input);
      panel.appendChild(error);
      actions.appendChild(save);
      actions.appendChild(cancel);
      panel.appendChild(actions);
      overlay.appendChild(panel);
      root.document.body.appendChild(overlay);
      input.focus();
    });
  }

  async function getToken(forceRefresh) {
    if (forceRefresh) {
      try { root.localStorage.removeItem(TOKEN_KEY); } catch (_) {}
    }
    const saved = readSavedToken();
    if (saved) return saved;
    return askForToken();
  }

  async function request(path, options) {
    const settings = options || {};
    let token = await getToken(false);

    async function send(currentToken) {
      const headers = new Headers(settings.headers || {});
      headers.set("Authorization", "Bearer " + currentToken);
      if (settings.body && !headers.has("Content-Type")) {
        headers.set("Content-Type", "application/json");
      }
      const response = await fetch(BASE_URL + path, Object.assign({
        method: "GET",
        mode: "cors",
        credentials: "omit",
        cache: "no-store",
        headers
      }, settings, { headers }));
      const data = await response.json().catch(function () { return {}; });
      return { response: response, data: data };
    }

    let outcome = await send(token);
    if (outcome.response.status === 401) {
      token = await getToken(true);
      outcome = await send(token);
    }
    if (!outcome.response.ok) {
      const error = new Error(
        outcome.data.error || outcome.data.message ||
        ("وسيط الشاملة HTTP " + outcome.response.status)
      );
      error.status = outcome.response.status;
      error.data = outcome.data;
      throw error;
    }
    return outcome.data;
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
      body: JSON.stringify({
        query: text,
        threadId: String(settings.threadId || "").trim() || null
      })
    });
    if (!accepted.jobId) throw new Error("لم يُرجع وسيط الشاملة معرّف الطلب.");

    const startedAt = Date.now();
    let lastSnapshot = "";
    while (Date.now() - startedAt < MAX_WAIT_MS) {
      await sleep(POLL_INTERVAL_MS);
      const job = await request("/v1/jobs/" + encodeURIComponent(accepted.jobId), { method: "GET" });
      const partialAnswer = typeof job.partialAnswer === "string" ? job.partialAnswer : "";
      const sources = Array.isArray(job.sources) ? job.sources : [];
      const snapshot = [job.state || "", job.progress || "", partialAnswer.length,
        sources.length, job.error || ""].join("|");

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
