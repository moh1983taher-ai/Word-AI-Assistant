(function () {
  "use strict";
  if (window.__researchToolsChatGptHandoff) return;
  window.__researchToolsChatGptHandoff = true;

  const COMPOSER_SELECTORS = [
    "#prompt-textarea",
    '[data-testid="prompt-textarea"]',
    "form textarea",
    'form [contenteditable="true"]',
    '[data-testid="composer"] textarea',
    '[data-testid="composer"] [contenteditable="true"]',
    '[role="textbox"][contenteditable="true"]',
    '[contenteditable="true"][data-placeholder]',
    'textarea[placeholder]'
  ];
  const SEND_SELECTORS = [
    'button[data-testid="send-button"]',
    'button[aria-label="Send prompt"]',
    'button[aria-label="Send message"]',
    'button[aria-label="إرسال"]',
    'form button[type="submit"]',
    'button[aria-label*="Send"]',
    'button[aria-label*="إرسال"]'
  ];
  const ASSISTANT_SELECTOR = '[data-message-author-role="assistant"]';
  const RESPONSE_TIMEOUT_MS = 360000;
  let busy = false;
  let heartbeatBusy = false;
  let lastReportedError = "";

  function isVisible(element) {
    if (!element) return false;
    const style = window.getComputedStyle(element);
    const rect = element.getBoundingClientRect();
    return style.display !== "none" &&
      style.visibility !== "hidden" &&
      Number(style.opacity) !== 0 &&
      rect.width > 0 && rect.height > 0;
  }

  function isEditable(element) {
    if (!element || element.getAttribute("aria-disabled") === "true") return false;
    if (element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement) {
      return !element.disabled && !element.readOnly && element.type !== "hidden";
    }
    return element.isContentEditable ||
      element.getAttribute("contenteditable") === "true" ||
      element.getAttribute("contenteditable") === "plaintext-only";
  }

  function findComposer() {
    for (const selector of COMPOSER_SELECTORS) {
      for (const element of document.querySelectorAll(selector)) {
        if (isEditable(element) && isVisible(element)) return element;
      }
    }
    return null;
  }

  function fillComposer(element, prompt) {
    if (!element || !prompt) throw new Error("لم يُعثر على مربع كتابة صالح في ChatGPT.");
    element.focus();

    if (element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement) {
      const prototype = element instanceof HTMLTextAreaElement
        ? HTMLTextAreaElement.prototype
        : HTMLInputElement.prototype;
      const descriptor = Object.getOwnPropertyDescriptor(prototype, "value");
      if (!descriptor || typeof descriptor.set !== "function") {
        throw new Error("تعذر تحديث قيمة مربع الكتابة في ChatGPT.");
      }
      descriptor.set.call(element, prompt);
    } else {
      try {
        document.execCommand("selectAll", false, null);
        document.execCommand("insertText", false, prompt);
      } catch (_) {}
      const current = String(element.innerText || element.textContent || "");
      if (!current.includes(prompt)) {
        element.replaceChildren(document.createTextNode(prompt));
      }
    }

    element.dispatchEvent(new InputEvent("input", {
      bubbles: true, inputType: "insertText", data: prompt
    }));
    element.dispatchEvent(new Event("change", { bubbles: true }));

    const visibleText = element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement
      ? element.value
      : (element.innerText || element.textContent);
    if (!String(visibleText || "").includes(prompt)) {
      throw new Error("لم يثبت نص السؤال داخل مربع كتابة ChatGPT.");
    }
  }

  function findSendButton(composer) {
    const form = composer && composer.closest("form");
    for (const selector of SEND_SELECTORS) {
      for (const button of document.querySelectorAll(selector)) {
        if (!isVisible(button) || button.disabled ||
            button.getAttribute("aria-disabled") === "true") continue;
        if (form && button.closest("form") && button.closest("form") !== form) continue;
        return button;
      }
    }
    return null;
  }

  function waitForSendButton(composer, timeoutMs) {
    const started = Date.now();
    return new Promise((resolve, reject) => {
      const timer = setInterval(() => {
        const button = findSendButton(composer);
        if (button) {
          clearInterval(timer);
          resolve(button);
        } else if (Date.now() - started > timeoutMs) {
          clearInterval(timer);
          reject(new Error("لم يظهر زر إرسال ChatGPT بعد إدراج السؤال."));
        }
      }, 250);
    });
  }

  function assistantNodes() {
    return Array.from(document.querySelectorAll(ASSISTANT_SELECTOR));
  }

  function readAssistantText(node) {
    if (!node) return "";
    const clone = node.cloneNode(true);
    clone.querySelectorAll("button,svg,[role='toolbar'],[data-testid*='actions']").forEach(el => el.remove());
    const text = String(clone.innerText || clone.textContent || "").replace(/\u00a0/g, " ").trim();
    if (!text) return "";

    const links = [];
    clone.querySelectorAll("a[href]").forEach(anchor => {
      const href = String(anchor.href || "").trim();
      const label = String(anchor.innerText || anchor.textContent || "").trim();
      if (/^https?:\/\//i.test(href) && !links.some(item => item.href === href)) {
        links.push({ href, label });
      }
    });
    const usefulLinks = links.slice(0, 30)
      .filter(item => item.href && !text.includes(item.href));
    return text + (usefulLinks.length
      ? "\n\nروابط وإحالات من الإجابة:\n" +
        usefulLinks.map(item => "- " + (item.label || item.href) + ": " + item.href).join("\n")
      : "");
  }

  function snapshotAssistantMessages() {
    const nodes = assistantNodes();
    const users = Array.from(document.querySelectorAll('[data-message-author-role="user"]'));
    return {
      nodes: new Set(nodes),
      users: new Set(users),
      textByNode: new Map(nodes.map(node => [node, readAssistantText(node)]))
    };
  }

  function latestNewAssistantAnswer(snapshot) {
    const users = Array.from(document.querySelectorAll('[data-message-author-role="user"]'));
    let latestSubmittedUser = null;
    for (let i = users.length - 1; i >= 0; i -= 1) {
      if (!snapshot.users || !snapshot.users.has(users[i])) {
        latestSubmittedUser = users[i];
        break;
      }
    }

    // Prefer the assistant message that follows the newly submitted user turn.
    // This avoids relying exclusively on whether ChatGPT reuses an existing
    // assistant node or replaces it while streaming.
    if (latestSubmittedUser) {
      const allMessages = Array.from(document.querySelectorAll("[data-message-author-role]"));
      const userIndex = allMessages.indexOf(latestSubmittedUser);
      for (let i = allMessages.length - 1; i > userIndex; i -= 1) {
        const node = allMessages[i];
        if (node.getAttribute("data-message-author-role") !== "assistant") continue;
        const text = readAssistantText(node);
        if (text) return { node, text };
      }
    }

    // Fallback for ChatGPT layouts that do not expose the user turn marker.
    const nodes = assistantNodes();
    for (let i = nodes.length - 1; i >= 0; i -= 1) {
      const node = nodes[i];
      const text = readAssistantText(node);
      const changed = !snapshot.nodes.has(node) ||
        snapshot.textByNode.get(node) !== text;
      if (changed && text.length > 0) return { node, text };
    }
    return null;
  }

  function isGenerating(composer) {
    const scopes = [];
    const activeForm = composer && composer.closest("form");
    const activeComposer = composer && composer.closest('[data-testid="composer"]');
    const currentComposer = document.querySelector('[data-testid="composer"]');
    [activeForm, activeComposer, currentComposer, document].forEach(scope => {
      if (scope && !scopes.includes(scope)) scopes.push(scope);
    });
    const selectors = [
      'button[data-testid="stop-button"]',
      '[data-testid="stop-button"]',
      'button[aria-label*="Stop"]',
      'button[aria-label*="إيقاف"]'
    ];
    return scopes.some(scope => selectors.some(selector =>
      Array.from(scope.querySelectorAll(selector)).some(isVisible)
    ));
  }

  function waitForAssistantResponse(snapshot, composer, onProgress) {
    return new Promise((resolve, reject) => {
      let lastNode = null;
      let lastText = "";
      let stableSince = 0;
      let settled = false;
      let captureNoticeShown = false;
      const started = Date.now();

      const cleanup = () => {
        observer.disconnect();
        clearInterval(fallbackTimer);
        clearTimeout(timeoutTimer);
      };
      const finish = (error, answer) => {
        if (settled) return;
        settled = true;
        cleanup();
        if (error) reject(error);
        else resolve(answer);
      };
      const check = () => {
        const latest = latestNewAssistantAnswer(snapshot);
        if (!latest) return;
        if (!captureNoticeShown) {
          captureNoticeShown = true;
          showNotice("رصدت الإضافة رد ChatGPT، وتتحقق الآن من اكتماله…", false);
        }
        if (latest.node !== lastNode || latest.text !== lastText) {
          lastNode = latest.node;
          lastText = latest.text;
          stableSince = Date.now();
          if (typeof onProgress === "function") onProgress(latest.text);
          return;
        }

        const generationActive = isGenerating(composer);
        const stableFor = stableSince ? Date.now() - stableSince : 0;
        // Normal completion needs a short quiet period. If ChatGPT leaves a
        // stale stop indicator in its page, a longer quiet period is a safe
        // fallback so the handoff cannot hang until the global timeout.
        const requiredQuietMs = generationActive ? 15000 : 3500;
        if (stableFor >= requiredQuietMs) {
          const answer = latest.text.trim();
          if (answer) {
            console.info("Research Tools ChatGPT response captured", {
              characters: answer.length,
              stableFor,
              generationActive,
              elapsed: Date.now() - started
            });
            finish(null, answer);
          }
        }
      };
      const observer = new MutationObserver(check);
      observer.observe(document.body, { subtree: true, childList: true, characterData: true });
      const fallbackTimer = setInterval(check, 750);
      const timeoutTimer = setTimeout(() => {
        const latest = latestNewAssistantAnswer(snapshot);
        const detail = latest
          ? "تم رصد نص الإجابة، لكنه ظل يتغير ولم يستقر بما يكفي لإرساله."
          : "لم تجد الإضافة رسالة المساعد التالية للسؤال في بنية صفحة ChatGPT.";
        finish(new Error("انتهت مهلة انتظار إجابة ChatGPT. " + detail));
      }, RESPONSE_TIMEOUT_MS);
      check();
    });
  }

  function showNotice(message, isError) {
    const old = document.getElementById("research-tools-chatgpt-handoff-notice");
    if (old) old.remove();
    const notice = document.createElement("div");
    notice.id = "research-tools-chatgpt-handoff-notice";
    notice.textContent = message;
    notice.dir = "rtl";
    notice.setAttribute("role", "status");
    notice.style.cssText =
      "position:fixed;z-index:2147483647;bottom:18px;right:18px;max-width:440px;" +
      "padding:12px 16px;border-radius:10px;" +
      "background:" + (isError ? "#9f2d2d" : "#145b55") + ";" +
      "color:#fff;font:14px/1.6 Segoe UI,Tahoma,sans-serif;" +
      "box-shadow:0 6px 24px #0003";
    document.body.appendChild(notice);
    setTimeout(() => notice.remove(), isError ? 20000 : 9000);
  }

  function reportError(error) {
    const message = error && error.message ? error.message : String(error || "خطأ غير معروف");
    if (message === lastReportedError) return;
    lastReportedError = message;
    console.warn("Research Tools ChatGPT handoff:", message);
    showNotice("تعذر إرسال السؤال أو استلام الإجابة: " + message, true);
  }

  async function sendRuntimeMessage(message) {
    const response = await chrome.runtime.sendMessage(message);
    if (!response || response.ok !== true) {
      throw new Error(response && response.error
        ? response.error
        : "لم تستجب إضافة ChatGPT لطلب أدوات الباحث.");
    }
    return response;
  }

  function createProgressReporter(jobId) {
    let latestAnswer = "";
    let lastSentAnswer = "";
    let timer = null;
    let inFlight = false;
    const flush = async () => {
      timer = null;
      if (inFlight || !latestAnswer || latestAnswer === lastSentAnswer) return;
      const answer = latestAnswer;
      inFlight = true;
      try {
        await sendRuntimeMessage({
          type: "CHATGPT_HANDOFF_PROGRESS",
          jobId,
          partialAnswer: answer,
          progress: "وصلت إجابة ChatGPT إلى أدوات الباحث..."
        });
        lastSentAnswer = answer;
      } catch (error) {
        console.warn("Research Tools ChatGPT progress relay:", error);
      } finally {
        inFlight = false;
        if (latestAnswer && latestAnswer !== lastSentAnswer && !timer) {
          timer = setTimeout(flush, 650);
        }
      }
    };
    return function queue(answer) {
      const text = String(answer || "").trim();
      if (!text || text === latestAnswer || text === lastSentAnswer) return;
      latestAnswer = text;
      if (!timer && !inFlight) timer = setTimeout(flush, 650);
    };
  }

  async function heartbeat() {
    if (heartbeatBusy) return;
    heartbeatBusy = true;
    try {
      const composer = findComposer();
      await sendRuntimeMessage({
        type: "CHATGPT_HANDOFF_HEARTBEAT",
        composerReady: Boolean(composer)
      });
      if (composer) lastReportedError = "";
    } catch (error) {
      reportError(error);
    } finally {
      heartbeatBusy = false;
    }
  }

  async function processJob(job, composer) {
    const jobId = String(job && job.id || "");
    if (!jobId) throw new Error("استلمت الإضافة طلبًا بلا معرّف.");
    let shouldFail = true;
    try {
      const prompt = String(job.prompt || "").trim();
      if (!prompt) throw new Error("وصل سؤال فارغ من أدوات الباحث.");

      const before = snapshotAssistantMessages();
      fillComposer(composer, prompt);

      const ready = await sendRuntimeMessage({
        type: "CHATGPT_HANDOFF_READY", jobId
      });
      if (!ready.ready) throw new Error("لم يؤكد العامل السحابي تجهيز الطلب.");

      const sendButton = await waitForSendButton(composer, 10000);
      sendButton.click();
      showNotice("أُرسل السؤال تلقائيًا إلى ChatGPT. أنتظر اكتمال الإجابة…", false);

      const reportProgress = createProgressReporter(jobId);
      const answer = await waitForAssistantResponse(before, composer, reportProgress);
      const stored = await sendRuntimeMessage({
        type: "CHATGPT_HANDOFF_RESULT",
        jobId,
        answer
      });
      if (!stored.completed) throw new Error("وصل رد ChatGPT، لكن تعذر إعادته إلى أدوات الباحث.");
      shouldFail = false;
      lastReportedError = "";
      showNotice("اكتملت إجابة ChatGPT ووصلت إلى محادثة أدوات الباحث.", false);
    } catch (error) {
      if (shouldFail) {
        try {
          await sendRuntimeMessage({
            type: "CHATGPT_HANDOFF_FAIL",
            jobId,
            error: error && error.message ? error.message : String(error)
          });
        } catch (_) {}
      }
      throw error;
    }
  }

  async function poll() {
    if (busy) return;
    const composer = findComposer();
    if (!composer) return;

    busy = true;
    try {
      const response = await sendRuntimeMessage({ type: "CHATGPT_HANDOFF_NEXT" });
      if (response.job) await processJob(response.job, composer);
    } catch (error) {
      reportError(error);
    } finally {
      busy = false;
    }
  }

  // Presence is reported even when the ChatGPT composer is temporarily absent.
  setInterval(heartbeat, 12000);
  setInterval(poll, 1800);
  heartbeat();
  poll();
})();
