(function () {
  "use strict";
  if (window.__researchToolsChatGptHandoff) return;
  window.__researchToolsChatGptHandoff = true;

  function findComposer() {
    return document.querySelector("#prompt-textarea") ||
      document.querySelector("textarea[data-testid*='prompt']") ||
      document.querySelector("div[contenteditable='true'][data-testid*='composer']") ||
      document.querySelector("div[contenteditable='true'].ProseMirror") ||
      document.querySelector("div[contenteditable='true']");
  }

  function fillComposer(element, prompt) {
    element.focus();
    if (element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement) {
      const setter = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(element), "value").set;
      setter.call(element, prompt);
    } else {
      element.replaceChildren(document.createTextNode(prompt));
    }
    element.dispatchEvent(new InputEvent("input", {
      bubbles: true, inputType: "insertText", data: prompt
    }));
    element.dispatchEvent(new Event("change", { bubbles: true }));
  }

  let busy = false;
  async function poll() {
    if (busy || document.visibilityState !== "visible") return;
    const composer = findComposer();
    if (!composer || composer.getAttribute("aria-disabled") === "true") return;
    busy = true;
    try {
      const response = await chrome.runtime.sendMessage({ type: "CHATGPT_HANDOFF_NEXT" });
      if (!response || !response.ok || !response.job) return;
      fillComposer(composer, response.job.prompt);
      const ready = await chrome.runtime.sendMessage({
        type: "CHATGPT_HANDOFF_READY", jobId: response.job.id
      });
      if (ready && ready.ok && ready.ready) showNotice();
    } catch (error) {
      console.warn("Research Tools ChatGPT handoff:", error);
    } finally {
      busy = false;
    }
  }

  function showNotice() {
    const old = document.getElementById("research-tools-chatgpt-handoff-notice");
    if (old) old.remove();
    const notice = document.createElement("div");
    notice.id = "research-tools-chatgpt-handoff-notice";
    notice.textContent = "تم تجهيز الطلب من أدوات الباحث. راجع النص، واختر التطبيق المطلوب من @ إن لزم، ثم اضغط إرسال بنفسك.";
    notice.dir = "rtl";
    notice.style.cssText = "position:fixed;z-index:2147483647;bottom:18px;right:18px;max-width:380px;padding:12px 16px;border-radius:10px;background:#145b55;color:#fff;font:14px/1.6 Segoe UI,Tahoma,sans-serif;box-shadow:0 6px 24px #0003";
    document.body.appendChild(notice);
    setTimeout(() => notice.remove(), 10000);
  }

  setInterval(poll, 1800);
  poll();
})();