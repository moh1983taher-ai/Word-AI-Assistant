/* Automatic send-and-return bridge to the signed-in ChatGPT browser tab. */
(function attachChatGPTWordBridge(root) {
  "use strict";
  if (root.ChatGPTWordBridge) return;

  const BASE_URL_KEY = "CHATGPT_HANDOFF_RELAY_URL_V2";
  const TOKEN_KEY = "CHATGPT_HANDOFF_RELAY_TOKEN_V2";
  const POLL_INTERVAL_MS = 1500;
  const CHATGPT_PROJECT_URL = "https://chatgpt.com/g/g-p-6b11965f8ef08191b04fd62fae494acb/project";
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
      help.textContent = "أدخل عنوان الموصل المحلي ورمز الربط المحفوظ في ملف relay-token.txt. لا تدخل كلمة مرور حساب ChatGPT.";
      const urlInput = document.createElement("input");
      urlInput.type = "url";
      urlInput.placeholder = "http://127.0.0.1:18083";
      urlInput.value = savedBaseUrl() || "http://127.0.0.1:18083";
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
        if (parsed.protocol !== "https:" && parsed.origin !== "http://127.0.0.1:18083") { status.textContent = "استخدم عنوان الموصل المحلي أو عنوان HTTPS."; return; }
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
    let response;
    try {
      response = await fetch(baseUrl + path, {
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
    } catch (error) {
      const failure = new Error("تعذر الاتصال بموصل ChatGPT: " + String(error && error.message || error));
      failure.transient = true;
      throw failure;
    }
    const data = await response.json().catch(() => ({}));
    if (!response.ok) {
      const failure = new Error(data.error || ("موصل ChatGPT HTTP " + response.status));
      failure.transient = response.status === 408 || response.status === 429 || response.status >= 500;
      failure.code = data.code || "";
      failure.status = response.status;
      throw failure;
    }
    return data;
  }

  function sleep(ms) { return new Promise(resolve => setTimeout(resolve, ms)); }

  async function getSession(wordChatId) {
    const id = String(wordChatId || "").trim();
    if (!id || id.length > 128) throw new Error("معرّف محادثة Word غير صالح للتحقق من سياق المستند.");
    try {
      const session = await request("/v1/sessions/" + encodeURIComponent(id));
      return {
        wordChatId: id,
        conversationUrl: String(session && session.conversationUrl || "")
      };
    } catch (error) {
      // Older Worker deployments do not expose the session lookup endpoint.
      // In that case, return an unknown session so callers re-attach the file
      // rather than risk reusing stale context.
      if (/not found|http 404/i.test(String(error && error.message || error))) {
        return { wordChatId: id, conversationUrl: "" };
      }
      throw error;
    }
  }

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

  async function verifyLiveSession(wordChatId, onProgress) {
    // Send only an opaque challenge, never the question or document before
    // the exact request has been confirmed by the browser renderer.
    if (onProgress) onProgress({ state: "checking", progress: "يتحقق الموصل من جاهزية جلسة ChatGPT الآن..." });
    const check = await request("/v1/readiness", {
      method: "POST", body: JSON.stringify({ wordChatId })
    });
    const readinessId = String(check.readinessId || "");
    if (!readinessId) throw createSessionNotReadyError(null);
    const started = Date.now();
    for (let attempt = 0; attempt < 24 && Date.now() - started < 18000; attempt++) {
      const current = await request("/v1/readiness/" + encodeURIComponent(readinessId));
      if (current.ready === true) return readinessId;
      if (current.expired === true) break;
      await sleep(750);
    }
    throw createSessionNotReadyError(null);
  }

  function createSessionNotReadyError(status) {
    const extensionSeen = Boolean(status && status.extensionSeen);
    const composerReady = Boolean(status && status.composerReady);
    const message = extensionSeen
      ? "رصدت أدوات الباحث صفحة ChatGPT، لكن مربع كتابة الرسالة غير جاهز بعد؛ لذلك لم أرسل السؤال ولم أضعه في قائمة الانتظار. افتح مشروع مساعد Word، وانتظر ظهور مربع الكتابة، وتأكد من تسجيل الدخول وتفعيل إضافة Chrome، ثم أعد إرسال الطلب."
      : "لم تؤكد جلسة ChatGPT جاهزيتها الآن؛ قد يكون Chrome مغلقًا أو التبويب غير متصل. لذلك لم أرسل السؤال ولم أضعه في قائمة الانتظار. افتح مشروع مساعد Word في ChatGPT، وتأكد من تسجيل الدخول وتفعيل إضافة Chrome، ثم أعد إرسال الطلب.";
    const link = '<a href="' + CHATGPT_PROJECT_URL +
      '" target="_blank" rel="noopener noreferrer">فتح مشروع مساعد Word في ChatGPT</a>';
    const error = new Error(message + "\n\n" + link + "\n" + CHATGPT_PROJECT_URL);
    error.code = "CHATGPT_SESSION_NOT_READY";
    error.helpUrl = CHATGPT_PROJECT_URL;
    error.sessionStatus = {
      extensionSeen: extensionSeen,
      composerReady: composerReady,
      lastSeen: Number(status && status.lastSeen || 0)
    };
    return error;
  }

  async function preparePrompt(prompt, options) {
    const settings = options || {};
    const onProgress = typeof settings.onProgress === "function" ? settings.onProgress : null;
    const text = String(prompt || "").trim();
    if (!text) throw new Error("اكتب السؤال أولًا.");
    // Send only the request prepared by the caller. Do not append a global
    // connected-app instruction to unrelated tasks such as document editing.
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
    const readinessId = await verifyLiveSession(wordChatId, onProgress);
    let accepted;
    try {
      accepted = await request("/v1/jobs", {
        method: "POST",
        body: JSON.stringify({ prompt: text, wordChatId, attachment, readinessId })
      });
    } catch (error) {
      if (error.code === "CHATGPT_SESSION_NOT_READY") throw createSessionNotReadyError(null);
      throw error;
    }
    if (!accepted.jobId) throw new Error("لم يُرجع وسيط ChatGPT معرّف الطلب.");
    if (String(accepted.wordChatId || "").trim() !== wordChatId) {
      throw new Error("لم يؤكد العامل السحابي حفظ معرّف محادثة Word؛ أوقف الموصل الطلب ولم يرسله إلى ChatGPT.");
    }
    const started = Date.now();
    let lastPartialAnswer = "";
    let lastProgress = "";
    let lastState = "";
    let consecutiveFailures = 0;
    while (Date.now() - started < MAX_WAIT_MS) {
      await sleep(consecutiveFailures
        ? Math.min(8000, POLL_INTERVAL_MS * Math.pow(2, consecutiveFailures))
        : POLL_INTERVAL_MS);
      let job;
      try {
        job = await request("/v1/jobs/" + encodeURIComponent(accepted.jobId));
        consecutiveFailures = 0;
      } catch (error) {
        if (!error.transient) throw error;
        consecutiveFailures += 1;
        if (onProgress && consecutiveFailures === 1) onProgress({
          state: "reconnecting",
          progress: "انقطع الاتصال مؤقتًا؛ يستأنف الموصل استقبال الطلب نفسه دون إعادة إرساله.",
          answer: lastPartialAnswer
        });
        // Keep polling this job until its original deadline, not a new job.
        continue;
      }
      const partialAnswer = String(job.partialAnswer || "");
      const state = String(job.state || "running");
      const defaultProgress = {
        queued: "ينتظر الطلب استلام موصل Chrome...",
        delivered: "يجهز الموصل المحادثة والسؤال والمرفق...",
        prompt_ready: "يتابع الموصل إرسال السؤال واستقبال الإجابة..."
      };
      const progress = String(job.progress && job.progress !== "ChatGPT ينشئ الإجابة..."
        ? job.progress : (defaultProgress[state] || "ChatGPT ينشئ الإجابة..."));

      if (onProgress &&
          (partialAnswer !== lastPartialAnswer || progress !== lastProgress || state !== lastState)) {
        lastPartialAnswer = partialAnswer;
        lastProgress = progress;
        lastState = state;
        onProgress({ state, progress, answer: partialAnswer });
      }

      if (state === "completed") {
        const answer = String(job.answer || "").trim();
        if (!answer) throw new Error("أكمل ChatGPT الطلب، لكن العامل لم يستلم نص الإجابة.");
        if (onProgress) onProgress({ state, progress: "اكتملت إجابة ChatGPT.", answer });
        return {
          ready: true,
          jobId: accepted.jobId,
          answer,
          conversationUrl: String(job.conversationUrl || "")
        };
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

  root.ChatGPTWordBridge = Object.freeze({ getStatus, getSession, preparePrompt });
})(typeof window !== "undefined" ? window : globalThis);