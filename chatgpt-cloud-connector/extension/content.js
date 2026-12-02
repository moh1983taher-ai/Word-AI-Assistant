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

  let busy = false;
  let heartbeatBusy = false;
  let lastReportedError = "";

  function isVisible(element) {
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
      const candidates = document.querySelectorAll(selector);
      for (const element of candidates) {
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
      // Use the browser editing command first so the site's editor receives a
      // normal editing operation; use a DOM fallback for editors that reject it.
      try {
        document.execCommand("selectAll", false, null);
        document.execCommand("insertText", false, prompt);
      } catch (_) {
        // The fallback below handles editors that do not support execCommand.
      }
      if (!String(element.textContent || "").includes(prompt)) {
        element.replaceChildren(document.createTextNode(prompt));
      }
    }

    element.dispatchEvent(new InputEvent("input", {
      bubbles: true, inputType: "insertText", data: prompt
    }));
    element.dispatchEvent(new Event("change", { bubbles: true }));

    const visibleText = element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement
      ? element.value
      : element.textContent;
    if (!String(visibleText || "").includes(prompt)) {
      throw new Error("لم يثبت نص السؤال داخل مربع كتابة ChatGPT.");
    }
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
      "position:fixed;z-index:2147483647;bottom:18px;right:18px;max-width:420px;" +
      "padding:12px 16px;border-radius:10px;" +
      "background:" + (isError ? "#9f2d2d" : "#145b55") + ";" +
      "color:#fff;font:14px/1.6 Segoe UI,Tahoma,sans-serif;" +
      "box-shadow:0 6px 24px #0003";
    document.body.appendChild(notice);
    setTimeout(() => notice.remove(), isError ? 15000 : 10000);
  }

  function reportError(error) {
    const message = error && error.message ? error.message : String(error || "خطأ غير معروف");
    if (message === lastReportedError) return;
    lastReportedError = message;
    console.warn("Research Tools ChatGPT handoff:", message);
    showNotice("تعذر تجهيز الطلب في ChatGPT: " + message, true);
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

  async function poll() {
    if (busy) return;
    const composer = findComposer();
    if (!composer) return;

    busy = true;
    let claimedJobId = "";
    try {
      const response = await sendRuntimeMessage({ type: "CHATGPT_HANDOFF_NEXT" });
      if (!response.job) return;

      claimedJobId = String(response.job.id || "");
      if (!claimedJobId) throw new Error("استلمت الإضافة طلبًا بلا معرّف.");
      fillComposer(composer, String(response.job.prompt || ""));

      const ready = await sendRuntimeMessage({
        type: "CHATGPT_HANDOFF_READY", jobId: claimedJobId
      });
      if (!ready.ready) throw new Error("لم يؤكد العامل السحابي تجهيز الطلب.");
      claimedJobId = "";
      lastReportedError = "";
      showNotice(
        "تم تجهيز الطلب من أدوات الباحث. راجع النص، واختر التطبيق المطلوب من @ إن لزم، ثم اضغط إرسال بنفسك.",
        false
      );
    } catch (error) {
      if (claimedJobId) {
        try {
          await sendRuntimeMessage({
            type: "CHATGPT_HANDOFF_FAIL",
            jobId: claimedJobId,
            error: error && error.message ? error.message : String(error)
          });
        } catch (_) {
          // Preserve the original failure; the relay may be unavailable too.
        }
      }
      reportError(error);
    } finally {
      busy = false;
    }
  }

  // Presence is reported even when the ChatGPT composer is temporarily absent.
  // Polling for queued prompts remains gated on a real, visible editable composer.
  setInterval(heartbeat, 12000);
  setInterval(poll, 1800);
  heartbeat();
  poll();
})();
