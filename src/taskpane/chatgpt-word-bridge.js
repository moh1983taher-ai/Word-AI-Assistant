/* Automatic send-and-return bridge to the signed-in ChatGPT browser tab. */
(function attachChatGPTWordBridge(root) {
  "use strict";
  if (root.ChatGPTWordBridge) return;

  const BASE_URL_KEY = "CHATGPT_HANDOFF_RELAY_URL_V1";
  const TOKEN_KEY = "CHATGPT_HANDOFF_RELAY_TOKEN_V1";
  const POLL_INTERVAL_MS = 1500;
  const MAX_PROMPT_CHARS = 120000;
  // Keep Word's deadline slightly longer than the extension's response timeout.
  // Large single-message Word prompts may require a longer model response.
  const MAX_WAIT_MS = 960000;

  function savedToken() {
    try { return String(root.localStorage.getItem(TOKEN_KEY) || "").trim(); }
    catch (_) { return ""; }
  }
  function savedBaseUrl() {
    try {
      const value = String(root.localStorage.getItem(BASE_URL_KEY) || "").trim();
      return value.endsWith("/") ? value.slice(0, -1) : value;
    } catch (_) { return ""; }
  }
  function saveCredentials(baseUrl, secret) {
    try {
      root.localStorage.setItem(BASE_URL_KEY, baseUrl);
      root.localStorage.setItem(TOKEN_KEY, secret);
      return true;
    } catch (_) { return false; }
  }

  function askForToken() {
    return new Promise((resolve, reject) => {
      const overlay = document.createElement("div");
      overlay.dir = "rtl";
      overlay.style.cssText = "position:fixed;inset:0;z-index:2147483647;display:flex;align-items:center;justify-content:center;padding:18px;background:#0f172a88";
      const panel = document.createElement("div");
      panel.style.cssText = "width:min(420px,100%);box-sizing:border-box;padding:22px;border-radius:14px;background:#fff;color:#172033;font:14px/1.7 Segoe UI,Tahoma,sans-serif";
      const title = document.createElement("strong");
      title.textContent = "ربط ChatGPT بأدوات الباحث";
      const help = document.createElement("p");
      help.textContent = "أدخل عنوان Worker ورمز RELAY_TOKEN من إعدادات Cloudflare. لا تدخل كلمة مرور حساب ChatGPT.";
      const urlInput = document.createElement("input");
      urlInput.type = "url";
      urlInput.placeholder = "https://اسم-العامل.workers.dev";
      urlInput.value = savedBaseUrl();
      urlInput.style.cssText = "width:100%;box-sizing:border-box;padding:10px;border:1px solid #cbd5e1;border-radius:8px;margin-bottom:8px";
      const input = document.createElement("input");
      input.type = "password";
      input.autocomplete = "off";
      input.placeholder = "رمز الربط السري";
      input.style.cssText = "width:100%;box-sizing:border-box;padding:10px;border:1px solid #cbd5e1;border-radius:8px";
      const status = document.createElement("div");
      status.style.cssText = "color:#b42318;min-height:22px";
      const save = document.createElement("button");
      save.textContent = "حفظ ومتابعة";
      const cancel = document.createElement("button");
      cancel.textContent = "إلغاء";
      [save,cancel].forEach(b => b.style.cssText = "margin:8px 6px 0 0;padding:9px 14px;border:0;border-radius:8px;cursor:pointer");
      save.addEventListener("click", () => {
        const rawUrl = urlInput.value.trim();
        let parsed;
        try { parsed = new URL(rawUrl); } catch (_) { status.textContent = "أدخل عنوان Worker صحيحًا."; return; }
        if (parsed.protocol !== "https:") { status.textContent = "يجب أن يبدأ عنوان Worker بـ https://."; return; }
        const baseUrl = parsed.href.endsWith("/") ? parsed.href.slice(0, -1) : parsed.href;
        const secret = input.value.trim();
        if (secret.length < 32) { status.textContent = "الرمز غير مكتمل."; return; }
        if (!saveCredentials(baseUrl, secret)) { status.textContent = "تعذر حفظ بيانات الربط."; return; }
        overlay.remove();
        resolve(secret);
      });
      cancel.addEventListener("click", () => { overlay.remove(); reject(new Error("أُلغي الربط.")); });
      panel.append(title,help,urlInput,input,status,save,cancel);
      overlay.appendChild(panel);
      document.body.appendChild(overlay);
      input.focus();
    });
  }

  async function token() {
    return (savedToken() && savedBaseUrl()) ? savedToken() : askForToken();
  }
  async function request(path, init) {
    const secret = await token();
    const baseUrl = savedBaseUrl();
    if (!baseUrl) throw new Error("أدخل عنوان Cloudflare Worker في نافذة الربط.");
    const response = await fetch(baseUrl + path, {
      method: "GET",
      mode: "cors",
      credentials: "omit",
      cache: "no-store",
      ...init,
      headers: {
        ...(init && init.headers || {}),
        "Authorization": "Bearer " + secret,
        ...(init && init.body ? { "Content-Type": "application/json" } : {})
      }
    });
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(data.error || ("موصل ChatGPT HTTP " + response.status));
    return data;
  }

  function sleep(ms) { return new Promise(resolve => setTimeout(resolve, ms)); }

  async function getStatus() {
    let status = null;
    // Give a newly opened ChatGPT tab time to send its first heartbeat.
    for (let attempt = 0; attempt < 4; attempt += 1) {
      status = await request("/v1/status");
      if (status.extensionSeen === true && status.composerReady === true) break;
      if (attempt < 3) await sleep(750);
    }
    return {
      extensionSeen: Boolean(status && status.extensionSeen === true),
      composerReady: Boolean(status && status.composerReady === true),
      lastSeen: status && status.lastSeen ? status.lastSeen : 0
    };
  }

  async function preparePrompt(prompt, options) {
    const settings = options || {};
    const onProgress = typeof settings.onProgress === "function" ? settings.onProgress : null;
    const text = String(prompt || "").trim();
    if (!text) throw new Error("اكتب السؤال أولًا.");
    // Send only the request prepared by the caller. Do not append a global
    // connected-app instruction to unrelated tasks such as document editing.
    if (text.length > MAX_PROMPT_CHARS) {
      throw new Error(
        "يتجاوز الطلب سعة الإرسال في رسالة واحدة (" +
        MAX_PROMPT_CHARS.toLocaleString("en-US") +
        " حرف). لم يُقسَّم المحتوى أو يُرسل على أجزاء."
      );
    }
    const wordChatId = String(settings.wordChatId || "").trim();
    if (!wordChatId) {
      throw new Error("تعذر تحديد محادثة Word المرتبطة بهذا السؤال؛ لم يُرسل الطلب. أعد تحميل أدوات الباحث ثم أعد المحاولة.");
    }
    if (wordChatId.length > 128) throw new Error("معرّف محادثة Word أطول من الحد المسموح.");
    let attachment = null;
    if (settings.attachment) {
      const supplied = settings.attachment;
      const fileName = String(supplied.fileName || "word-document.txt").trim();
      const content = String(supplied.content || "");
      const mimeType = String(supplied.mimeType || "text/plain").trim().toLowerCase();
      if (!content) throw new Error("ملف المستند النصي المرفق فارغ.");
      if (!/^[\w .()\-\u0600-\u06FF]+\.txt$/i.test(fileName)) {
        throw new Error("اسم مرفق المستند يجب أن ينتهي بامتداد TXT.");
      }
      if (mimeType !== "text/plain") {
        throw new Error("يدعم الموصل في هذه المرحلة إرفاق الملفات النصية TXT فقط.");
      }
      attachment = { fileName, mimeType, content };
    }
    const accepted = await request("/v1/jobs", {
      method: "POST",
      body: JSON.stringify({ prompt: text, wordChatId, attachment })
    });
    if (!accepted.jobId) throw new Error("لم يُرجع وسيط ChatGPT معرّف الطلب.");
    if (String(accepted.wordChatId || "").trim() !== wordChatId) {
      throw new Error("لم يؤكد العامل السحابي حفظ معرّف محادثة Word؛ أوقف الموصل الطلب ولم يرسله إلى ChatGPT.");
    }
    const started = Date.now();
    let lastPartialAnswer = "";
    let lastProgress = "";
    let lastState = "";
    while (Date.now() - started < MAX_WAIT_MS) {
      await sleep(POLL_INTERVAL_MS);
      const job = await request("/v1/jobs/" + encodeURIComponent(accepted.jobId));
      const partialAnswer = String(job.partialAnswer || "");
      const progress = String(job.progress || "ChatGPT ينشئ الإجابة...");
      const state = String(job.state || "running");

      if (onProgress &&
          (partialAnswer !== lastPartialAnswer || progress !== lastProgress || state !== lastState)) {
        lastPartialAnswer = partialAnswer;
        lastProgress = progress;
        lastState = state;
        onProgress({ state, progress, answer: partialAnswer });
      }

      if (state === "completed") {
        const answer = String(job.answer || partialAnswer || "").trim();
        if (!answer) throw new Error("أكمل ChatGPT الطلب، لكن العامل لم يستلم نص الإجابة.");
        if (onProgress) onProgress({ state, progress: "اكتملت إجابة ChatGPT.", answer });
        return { ready: true, jobId: accepted.jobId, answer };
      }
      if (state === "failed") {
        const error = new Error(job.error || "تعذر إرسال السؤال أو استلام إجابة ChatGPT.");
        error.partialAnswer = partialAnswer;
        error.progress = progress;
        throw error;
      }
    }
    const error = new Error("انتهت مهلة انتظار إجابة ChatGPT. تحقق من بقاء تبويب ChatGPT مفتوحًا.");
    error.partialAnswer = lastPartialAnswer;
    error.progress = lastProgress;
    throw error;
  }

  root.ChatGPTWordBridge = Object.freeze({ getStatus, preparePrompt });
})(typeof window !== "undefined" ? window : globalThis);