(function () {
  "use strict";
  if (window.__researchToolsChatGptHandoff) return;
  window.__researchToolsChatGptHandoff = true;

  const CONNECTOR_BUILD = "2027.01.02.194";
  console.info("Research Tools ChatGPT connector build", CONNECTOR_BUILD);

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
    '#composer-submit-button',
    'button[data-testid="send-button"]',
    'button[aria-label="Send prompt"]',
    'button[aria-label="Send message"]',
    'button[aria-label="إرسال"]',
    'button[aria-label="إرسال الرسالة"]',
    'button[aria-label="إرسال المطالبة"]',
    'form button[type="submit"]',
    'button[aria-label*="Send"]',
    'button[aria-label*="إرسال"]'
  ];
  const ASSISTANT_SELECTOR = '[data-message-author-role="assistant"]';
  const TURN_SELECTOR = '[data-testid^="conversation-turn-"]';
  const FALLBACK_MESSAGE_SELECTORS = [
    'main [data-message-id]',
    'main .markdown',
    'main [class*="markdown"]',
    'main [class*="prose"]',
    'main article',
    'main [role="article"]'
  ];
  const RESPONSE_TIMEOUT_MS = 900000;
  // New Word conversations are opened inside the researcher's dedicated ChatGPT project.
  const WORD_ASSISTANT_PROJECT_URL = "https://chatgpt.com/g/g-p-6b11965f8ef08191b04fd62fae494acb/project";
  let busy = false;
  let heartbeatBusy = false;
  let lastReportedError = "";
  let navigationPending = false;
  let lastHeartbeatAt = 0;
  let lastBackgroundWakeAt = 0;
  const backgroundChecks = new Set();

  function wakePendingChecks() {
    for (const check of Array.from(backgroundChecks)) {
      try { check(); } catch (_) {}
    }
  }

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

  function composerTextAttachmentLabels(composer) {
    const current = findComposer() || (composer && composer.isConnected !== false ? composer : null);
    if (!current) return [];
    const selectors = [
      '[data-testid*="file" i]', '[data-testid*="attachment" i]',
      '[data-testid*="paste" i]', '[data-testid*="upload" i]',
      '[aria-label*=".txt" i]', '[title*=".txt" i]',
      '[aria-label*="pasted text" i]', '[title*="pasted text" i]',
      '[aria-label*="show in text field" i]', '[title*="show in text field" i]',
      '[aria-label*="النص الملصق"]', '[title*="النص الملصق"]',
      '[aria-label*="إظهار في حقل النص"]', '[title*="إظهار في حقل النص"]'
    ].join(",");
    const labels = new Set();
    const seen = new Set();
    let scope = current.closest("form") || current.closest('[data-testid="composer"]') || current.parentElement;
    // The native pasted-text card may sit beside the form, but not in an
    // earlier user/assistant turn. Ignore the editor and its ancestor text.
    while (scope && scope !== document.body && scope !== document.documentElement &&
           true) {
      for (const node of scope.querySelectorAll(selectors + ',span,div,p,small,label,button,[role="button"]')) {
        if (seen.has(node)) continue;
        seen.add(node);
        if (node === current || node.contains(current) || current.contains(node) ||
            node.closest('[data-message-author-role], [data-testid^="conversation-turn-"], [contenteditable="true"]') ||
            !isVisible(node)) continue;
        const visibleText = String(node.innerText || node.textContent || "").replace(/\s+/g, " ").trim();
        const semanticMatch = node.matches(selectors);
        // Localized native cards can expose only a visible caption, without
        // attachment-specific attributes. Match the caption, not arbitrary
        // ancestor text or the pasted payload.
        if (!semanticMatch && !/^(?:pasted text|نص ملصق|النص الملصق)$/i.test(visibleText)) continue;
        const label = [
          node.getAttribute("aria-label"), node.getAttribute("title"),
          node.getAttribute("data-testid"),
          visibleText.slice(0, 300)
        ].filter(Boolean).join(" ").replace(/\s+/g, " ").trim();
        if (/\.txt(?:\b|$)|text file|pasted[-_\s]+text|show in text field|ملف نصي|ملف txt|النص الملصق|نص ملصق|إظهار في حقل النص/i.test(label)) {
          labels.add(label);
        }
      }
      if (scope.matches('main, [role=main]') || scope.querySelector('[data-message-author-role]')) break;
      scope = scope.parentElement;
    }
    return Array.from(labels);
  }

  function nativeTextReady(composer, existingLabels) {
    const current = findComposer() || (composer && composer.isConnected !== false ? composer : null);
    if (!current) return null;
    const form = current.closest("form") || current.closest('[data-testid="composer"]');
    const formText = String(form && form.innerText || "");
    if (/failed to upload|upload failed|تعذر رفع الملف|فشل رفع الملف|uploading|upload in progress|جار(?:ٍ|ي) الرفع|جاري الرفع/i.test(formText)) return null;
    if (form && Array.from(form.querySelectorAll(
      '[role="progressbar"],[data-state="uploading"],[data-status="uploading"]'
    )).some(isVisible)) return null;
    const labels = composerTextAttachmentLabels(current).filter(label => !existingLabels.has(label));
    return labels.length && findSendButton(current) ? {
      mode: "native_text", labels, draft: normalizedMessage(composerDraft(current))
    } : null;
  }

  function insertComposerText(element, prompt) {
    if (element instanceof HTMLTextAreaElement || element instanceof HTMLInputElement) {
      const prototype = element instanceof HTMLTextAreaElement
        ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
      const descriptor = Object.getOwnPropertyDescriptor(prototype, "value");
      if (!descriptor || typeof descriptor.set !== "function") {
        throw new Error("تعذر تحديث قيمة مربع الكتابة في ChatGPT.");
      }
      descriptor.set.call(element, prompt);
    } else {
      // execCommand depends on the active editor selection. Never select
      // the entire page or depend on the browser window having OS focus.
      // In an unfocused renderer use the targeted DOM/input fallback.
      if (document.hasFocus()) {
        try {
          element.focus({ preventScroll: true });
          const selection = window.getSelection();
          const range = document.createRange();
          range.selectNodeContents(element);
          selection.removeAllRanges();
          selection.addRange(range);
          document.execCommand("insertText", false, prompt);
        } catch (_) {}
      }
      if (normalizedMessage(composerDraft(element)) !== normalizedMessage(prompt)) {
        element.replaceChildren(document.createTextNode(prompt));
      }
    }
    element.dispatchEvent(new InputEvent("input", {
      bubbles: true, inputType: "insertText", data: prompt
    }));
    element.dispatchEvent(new Event("change", { bubbles: true }));
  }

  async function fillComposer(element, prompt) {
    if (!element || !prompt) throw new Error("لم يُعثر على مربع كتابة صالح في ChatGPT.");
    const existingTextFiles = new Set(composerTextAttachmentLabels(element));
    const expected = normalizedMessage(prompt);
    let result = null;
    function inspect() {
      const current = findComposer() || (element.isConnected !== false ? element : null);
      if (!current) return false;
      if (normalizedMessage(composerDraft(current)) === expected) {
        result = { mode: "text" };
        return true;
      }
      // ChatGPT may convert a very long pasted text into its own .txt attachment.
      // No File object, upload input or system clipboard is involved.
      result = nativeTextReady(current, existingTextFiles);
      return Boolean(result);
    }

    // Use the actual text-paste pathway for Word context and long prompts.
    // Dispatching a synthetic paste does not perform the browser's default
    // insertion, so retain direct text insertion only if the page ignores it.
    const backgroundPage = typeof document !== "undefined" &&
      (document.hidden || (typeof document.hasFocus === "function" && !document.hasFocus()));
    if (prompt.includes("<WORD_DOCUMENT_CONTEXT>") || prompt.length > 10000 || backgroundPage) {
      // DOM focus is local to this page; never call window.focus or activate
      // the tab/window. A synthetic text paste avoids the OS clipboard.
      element.focus({ preventScroll: true });
      const clipboard = new DataTransfer();
      clipboard.setData("text/plain", prompt);
      const event = new ClipboardEvent("paste", {
        bubbles: true, cancelable: true, composed: true, clipboardData: clipboard
      });
      const handled = !element.dispatchEvent(event) || event.defaultPrevented;
      // React can consume a paste without cancelling its DOM event.
      // Do not infer rejection from defaultPrevented or a short timer.
      if (await waitForCondition(inspect, 120000)) return result;
      const current = findComposer() || (element.isConnected !== false ? element : null);
      // Do not insert again after a handled paste or partial insertion.
      if (handled || !current || composerDraft(current) ||
          composerTextAttachmentLabels(current).some(label => !existingTextFiles.has(label))) {
        const diagnostic = {
          handled,
          editorFound: Boolean(current),
          draftLength: composerDraft(current).length,
          attachmentCount: composerTextAttachmentLabels(current).length,
          newAttachmentCount: composerTextAttachmentLabels(current).filter(label => !existingTextFiles.has(label)).length,
          sendButtonFound: Boolean(findSendButton(current))
        };
        console.warn("Research Tools paste readiness", diagnostic);
        throw new Error("تعذر تجهيز النص الملصق؛ المرفقات المكتشفة: " +
          diagnostic.attachmentCount + "، الجديدة: " + diagnostic.newAttachmentCount +
          "، زر الإرسال: " + (diagnostic.sendButtonFound ? "مكتشف" : "غير مكتشف") + ".");
      }
      element = current;
    }
    insertComposerText(element, prompt);
    if (await waitForCondition(inspect, 120000)) return result;
    throw new Error("لم يؤكد ChatGPT إدراج الرسالة كاملة أو تحويل النص تلقائيًا؛ لم يُرسل الطلب.");
  }

  function findSendButton(composer) {
    composer = findComposer() || (composer && composer.isConnected !== false ? composer : null);
    if (!composer) return null;
    const form = composer.closest("form");
    for (const selector of SEND_SELECTORS) {
      for (const button of document.querySelectorAll(selector)) {
        if (!isVisible(button) || button.disabled ||
            button.getAttribute("aria-disabled") === "true" ||
            /stop|voice.mode|dictat|microphone|إيقاف|وضع الصوت|إملاء/i.test([button.id, button.getAttribute("data-testid"),
              button.getAttribute("aria-label")].filter(Boolean).join(" "))) continue;
        if (form && button.closest("form") && button.closest("form") !== form) continue;
        return button;
      }
    }
    return null;
  }

  async function waitForSendButton(composer, timeoutMs) {
    let button = null;
    if (await waitForCondition(() => Boolean(button = findSendButton(composer)), timeoutMs)) {
      return button;
    }
    throw new Error("لم يظهر زر إرسال ChatGPT بعد إدراج السؤال.");
  }

  function hasReasoningUiMarker(node) {
    let current = node;
    let depth = 0;
    while (current && current.nodeType === Node.ELEMENT_NODE && depth < 7) {
      const marker = [
        current.getAttribute("data-testid"),
        current.getAttribute("data-state"),
        current.getAttribute("data-status"),
        current.getAttribute("aria-label"),
        typeof current.className === "string" ? current.className : ""
      ].filter(Boolean).join(" ");
      if (/(?:reasoning|analysis|thought(?:s)?|thinking)(?:[-_\s]|$)|(?:التفكير|الاستدلال)/i.test(marker)) {
        return true;
      }
      current = current.parentElement;
      depth += 1;
    }
    return false;
  }

  function assistantNodes() {
    const roleNodes = Array.from(document.querySelectorAll(ASSISTANT_SELECTOR))
      .filter(node => !hasReasoningUiMarker(node));
    const roleSet = new Set(roleNodes);
    const fallbackNodes = [];

    const turns = Array.from(document.querySelectorAll(TURN_SELECTOR));
    for (const turn of turns) {
      const ownRole = turn.getAttribute("data-message-author-role");
      const nestedRoles = Array.from(turn.querySelectorAll("[data-message-author-role]"));
      if (ownRole === "user" || nestedRoles.some(node =>
        node.getAttribute("data-message-author-role") === "user")) continue;
      if (ownRole === "assistant" || nestedRoles.some(node =>
        node.getAttribute("data-message-author-role") === "assistant")) continue;
      if (!hasReasoningUiMarker(turn)) fallbackNodes.push(turn);
    }

    if (!roleNodes.length && !fallbackNodes.length) {
      for (const selector of FALLBACK_MESSAGE_SELECTORS) {
        for (const node of document.querySelectorAll(selector)) {
          if (node !== document.querySelector("main") &&
              !fallbackNodes.includes(node) &&
              !hasReasoningUiMarker(node)) {
            fallbackNodes.push(node);
          }
        }
        if (fallbackNodes.length) break;
      }
    }

    const combined = roleNodes.concat(fallbackNodes.filter(node => !roleSet.has(node)));
    return Array.from(new Set(combined)).sort((left, right) => {
      if (left === right) return 0;
      const position = left.compareDocumentPosition(right);
      return position & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1;
    });
  }

  function getCaptureSelectorCounts() {
    const count = selector => {
      try { return document.querySelectorAll(selector).length; }
      catch (_) { return 0; }
    };
    return {
      assistantRole: count(ASSISTANT_SELECTOR),
      conversationTurns: count(TURN_SELECTOR),
      mainArticles: count("main article"),
      messageIds: count("main [data-message-id]"),
      markdown: count('main .markdown, main [class*="markdown"]'),
      prose: count('main [class*="prose"]')
    };
  }

  // Rebuild Markdown from ChatGPT's rendered DOM so Word can preserve
  // headings, emphasis, lists, tables, code blocks, links, and paragraph breaks.
  const BLOCK_TEXT_TAGS = new Set([
    "ADDRESS", "ARTICLE", "ASIDE", "BLOCKQUOTE", "DD", "DL", "DIV", "DT",
    "FIGCAPTION", "FIGURE", "FOOTER", "HEADER", "MAIN", "P", "SECTION"
  ]);

  function normalizeCapturedText(value) {
    return String(value || "")
      .replace(/\u00a0/g, " ")
      .replace(/\r\n?/g, "\n")
      .split("\n")
      .map(line => line.replace(/[ \t]+$/g, ""))
      .join("\n")
      .replace(/\n[ \t]*\n(?:[ \t]*\n)+/g, "\n\n")
      .trim();
  }

  function inlineMarkup(value) {
    return normalizeCapturedText(value).replace(/\s*\n+\s*/g, " ").trim();
  }

  function extractTableMarkdown(table) {
    const rowNodes = Array.from(table.querySelectorAll("tr"));
    const rows = rowNodes.map(row =>
      Array.from(row.children)
        .filter(cell => /^(TD|TH)$/.test(cell.tagName))
        .map(cell => inlineMarkup(extractStructuredText(cell)))
    ).filter(row => row.length);
    if (!rows.length) return "";

    const firstRowHasHeader = Array.from(rowNodes[0].children)
      .some(cell => cell.tagName === "TH");
    if (!firstRowHasHeader) {
      return "\n\n" + rows.map(row => row.join(" | ")).join("\n") + "\n\n";
    }

    const width = Math.max(...rows.map(row => row.length));
    const formatRow = row => "| " +
      Array.from({ length: width }, (_, index) =>
        String(row[index] || "").replace(/\|/g, "\\|")
      ).join(" | ") + " |";
    const lines = [
      formatRow(rows[0]),
      "| " + Array(width).fill("---").join(" | ") + " |",
      ...rows.slice(1).map(formatRow)
    ];
    return "\n\n" + lines.join("\n") + "\n\n";
  }

  function extractStructuredText(node) {
    if (!node) return "";
    if (node.nodeType === Node.TEXT_NODE) {
      return String(node.nodeValue || "").replace(/\u00a0/g, " ");
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return "";

    const tag = String(node.tagName || "").toUpperCase();
    if (/^(BUTTON|SVG|SCRIPT|STYLE|NOSCRIPT|INPUT|TEXTAREA)$/.test(tag) ||
        node.hasAttribute("hidden") ||
        node.getAttribute("aria-hidden") === "true" ||
        node.getAttribute("role") === "toolbar" ||
        (node.getAttribute("data-testid") || "").includes("actions")) {
      return "";
    }
    if (tag === "BR") return "\n";
    if (tag === "HR") return "\n\n";
    if (tag === "PRE") {
      const code = String(node.textContent || "").replace(/\u00a0/g, " ").replace(/\n+$/g, "");
      const fence = String.fromCharCode(96).repeat(3);
      return "\n\n" + fence + "\n" + code + "\n" + fence + "\n\n";
    }
    if (tag === "TABLE") return extractTableMarkdown(node);

    const children = Array.from(node.childNodes || []);
    const childText = children.map(extractStructuredText).join("");

    if (/^H[1-6]$/.test(tag)) {
      const level = Number(tag.slice(1));
      const heading = inlineMarkup(childText);
      return heading ? "\n\n" + "#".repeat(level) + " " + heading + "\n\n" : "";
    }
    if (tag === "STRONG" || tag === "B") {
      const value = inlineMarkup(childText);
      return value ? "**" + value + "**" : "";
    }
    if (tag === "EM" || tag === "I") {
      const value = inlineMarkup(childText);
      return value ? "*" + value + "*" : "";
    }
    if (tag === "DEL" || tag === "S") {
      const value = inlineMarkup(childText);
      return value ? "~~" + value + "~~" : "";
    }
    if (tag === "CODE") {
      const value = inlineMarkup(childText);
      const tick = String.fromCharCode(96);
      return value ? tick + value.split(tick).join("\\" + tick) + tick : "";
    }
    if (tag === "A") {
      const href = String(node.href || node.getAttribute("href") || "").trim();
      const label = inlineMarkup(childText);
      if (/^https?:\/\//i.test(href)) {
        return label && label !== href ? "[" + label + "](<" + href + ">)" : href;
      }
      return childText;
    }
    if (tag === "BLOCKQUOTE") {
      const quote = normalizeCapturedText(childText);
      return quote
        ? "\n\n" + quote.split("\n").map(line => "> " + line).join("\n") + "\n\n"
        : "";
    }
    if (tag === "LI") {
      const parent = node.parentElement;
      const ordered = Boolean(parent && parent.tagName === "OL");
      const siblings = ordered
        ? Array.from(parent.children).filter(item => item.tagName === "LI")
        : [];
      const prefix = ordered ? (siblings.indexOf(node) + 1) + ". " : "- ";
      const itemText = normalizeCapturedText(childText).replace(/^\n+|\n+$/g, "");
      return itemText ? "\n" + prefix + itemText.replace(/\n/g, "\n  ") + "\n" : "";
    }
    if (tag === "UL" || tag === "OL") {
      const list = normalizeCapturedText(childText);
      return list ? "\n\n" + list + "\n\n" : "";
    }
    return BLOCK_TEXT_TAGS.has(tag) ? "\n\n" + childText + "\n\n" : childText;
  }

  function readAssistantText(node) {
    if (!node) return "";
    const clone = node.cloneNode(true);
    clone.querySelectorAll(
      "button,svg,[role='toolbar'],[data-testid*='actions'],[data-testid*='reasoning' i],[data-testid*='analysis' i],[data-testid*='thought' i],[data-state='thinking'],[data-state='reasoning'],script,style,noscript,input,textarea,[hidden],[aria-hidden='true']"
    ).forEach(el => el.remove());

    const structured = normalizeCapturedText(extractStructuredText(clone));
    const fallback = normalizeCapturedText(clone.innerText || clone.textContent || "");
    const text = structured || fallback;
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
        usefulLinks.map(item => "- [" + (item.label || item.href) + "](" + item.href + ")").join("\n")
      : "");
  }

  function snapshotAssistantMessages() {
    const nodes = assistantNodes();
    const users = Array.from(document.querySelectorAll('[data-message-author-role="user"]'));
    return {
      nodes: new Set(nodes),
      users: new Set(users),
      userIds: new Set(users.map(node => node.getAttribute("data-message-id")).filter(Boolean)),
      userCount: users.length,
      textByNode: new Map(nodes.map(node => [node, readAssistantText(node)]))
    };
  }

  function normalizedMessage(value) {
    return String(value || "").replace(/\s+/g, " ").trim();
  }

  function submittedUser(snapshot, expectedPrompt) {
    const users = Array.from(document.querySelectorAll('[data-message-author-role="user"]'));
    const expected = normalizedMessage(expectedPrompt);
    for (let i = users.length - 1; i >= 0; i--) {
      const node = users[i];
      const id = node.getAttribute("data-message-id");
      if (snapshot.users.has(node) || (id && snapshot.userIds && snapshot.userIds.has(id))) continue;
      // Without a stable ID, require a new position to avoid treating a
      // rerendered old turn as the newly submitted message.
      if (!id && i < snapshot.userCount) continue;
      const actual = normalizedMessage(node.innerText || node.textContent);
      if (!expected || actual.includes(expected)) return node;
    }
    return null;
  }

  function composerDraft(composer) {
    return String(composer && (typeof composer.value === "string" ? composer.value :
      (composer.innerText || composer.textContent)) || "").trim();
  }

  function confirmedSubmission(snapshot, composer, expectedPrompt) {
    if (submittedUser(snapshot, expectedPrompt)) return true;
    // Very long native pasted-text attachments may not expose their text in
    // the submitted user bubble. Require actual generation and a cleared draft.
    const current = findComposer();
    return Boolean(current && !composerDraft(current) && isGenerating(current) &&
      (String(expectedPrompt || "").length > 20000 ||
       !document.querySelector('[data-message-author-role="user"]')));
  }

  function publicAnswerText(node) {
    if (!node || hasReasoningUiMarker(node)) return "";
    const selector = '.markdown, [data-testid="assistant-message-content"]';
    const bodies = Array.from(node.querySelectorAll(selector));
    if (node.matches(selector)) bodies.unshift(node);
    const visible = bodies.filter(body => isVisible(body) && !hasReasoningUiMarker(body));
    return visible.filter(body => !visible.some(other => other !== body && other.contains(body)))
      .map(readAssistantText).filter(Boolean).join("\n\n");
  }

  function publicStreamingText(node) {
    const text = publicAnswerText(node);
    if (!text || /^\s*(?:<\/?(?:TOOL_CALL|WORD_|READY|FINAL)|\{|\[|`{3}|~~~)/i.test(text)) return "";
    return text;
  }

  function hasAnswerActions(node) {
    const turn = node && node.closest(TURN_SELECTOR);
    // Hover-only controls can have opacity zero even when the answer is final.
    return Boolean(turn && turn.querySelector(
      'button[data-testid="copy-turn-action-button"],button[data-testid="good-response-turn-action-button"],button[data-testid="bad-response-turn-action-button"]'
    ));
  }

  function completionQuietMs(hasActions, idleComposer, explicitBody) {
    if (hasActions) return 5000;
    // Without action controls require an idle composer and a public answer.
    return idleComposer && explicitBody ? 30000 : Infinity;
  }

  function latestNewAssistantAnswer(snapshot, expectedPrompt) {
    const users = Array.from(document.querySelectorAll('[data-message-author-role="user"]'));
    const latestSubmittedUser = submittedUser(snapshot, expectedPrompt);

    // Prefer the assistant message that follows the newly submitted user turn.
    // This avoids relying exclusively on whether ChatGPT reuses an existing
    // assistant node or replaces it while streaming.
    if (latestSubmittedUser) {
      if (users[users.length - 1] !== latestSubmittedUser) return null;
      const allMessages = Array.from(document.querySelectorAll("[data-message-author-role]"));
      const userIndex = allMessages.indexOf(latestSubmittedUser);
      for (let i = allMessages.length - 1; i > userIndex; i -= 1) {
        const node = allMessages[i];
        if (node.getAttribute("data-message-author-role") === "user") return null;
        if (node.getAttribute("data-message-author-role") !== "assistant" || hasReasoningUiMarker(node)) continue;
        const text = publicAnswerText(node);
        if (text) return { node, text, explicitBody: true };
        if (hasAnswerActions(node)) {
          const fallback = readAssistantText(node);
          if (fallback) return { node, text: fallback, explicitBody: false };
        }
      }
    }

    // Never fall back to an older assistant turn when the new user is visible.
    if (latestSubmittedUser || (users.length && String(expectedPrompt || "").length <= 20000)) return null;

    // Fallback for layouts without explicit assistant-role markers. Skip the
    // newly submitted user turn itself, then accept the following new turn.
    const nodes = assistantNodes();
    const normalizedPrompt = String(expectedPrompt || "").replace(/\s+/g, " ").trim();
    for (let i = nodes.length - 1; i >= 0; i -= 1) {
      const node = nodes[i];
      const publicText = publicAnswerText(node);
      if (!publicText && !hasAnswerActions(node)) continue;
      const text = publicText || readAssistantText(node);
      const normalizedText = text.replace(/\s+/g, " ").trim();
      if (normalizedPrompt &&
          (normalizedText === normalizedPrompt ||
           normalizedText.startsWith(normalizedPrompt + " "))) continue;
      const changed = !snapshot.nodes.has(node) ||
        snapshot.textByNode.get(node) !== text;
      if (changed && text.length > 0) return { node, text, explicitBody: Boolean(publicText) };
    }
    return null;
  }

  function isGenerating(composer) {
    composer = findComposer() || composer;
    const scopes = [];
    const activeForm = composer && composer.closest("form");
    const activeComposer = composer && composer.closest('[data-testid="composer"]');
    const currentComposer = document.querySelector('[data-testid="composer"]');
    const main = document.querySelector("main");
    [activeForm, activeComposer, currentComposer, main].forEach(scope => {
      if (scope && !scopes.includes(scope)) scopes.push(scope);
    });

    // Prefer explicit generation markers. A page-wide aria-busy flag can
    // belong to an unrelated control and must not block delivery indefinitely.
    const streamingSelectors = [
      'button[data-testid="stop-button"]',
      '[data-testid*="stop-button" i]',
      'button[aria-label*="Stop" i]',
      'button[aria-label*="إيقاف"]',
      'button[title*="Stop" i]',
      '[data-is-streaming="true"]',
      '[data-message-status="in_progress"]',
      '[data-state="streaming"]',
      '[data-message-status="in-progress"]',
      '[data-state="thinking"]',
      '[data-state="reasoning"]'
    ];
    if (scopes.some(scope => streamingSelectors.some(selector =>
      Array.from(scope.querySelectorAll(selector)).some(isVisible)
    ))) return true;

    // Treat aria-busy as a generation signal only when attached to the
    // assistant message, message container, or active composer form.
    const busySelectors = [
      '[data-message-author-role="assistant"][aria-busy="true"]',
      '[data-testid*="message" i][aria-busy="true"]',
      'form[aria-busy="true"]'
    ];
    return scopes.some(scope => busySelectors.some(selector =>
      Array.from(scope.querySelectorAll(selector)).some(isVisible)
    ));
  }

  function waitForAssistantResponse(snapshot, composer, onProgress, expectedPrompt, timeoutMs) {
    return new Promise((resolve, reject) => {
      let lastNode = null;
      let lastText = "";
      let stableSince = 0;
      let settled = false;
      let captureNoticeShown = false;
      let generationObserved = false;
      let lastCheckAt = 0;
      const started = Date.now();

      const cleanup = () => {
        observer.disconnect();
        backgroundChecks.delete(check);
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
        if (settled || Date.now() - lastCheckAt < 200) return;
        lastCheckAt = Date.now();
        const generationActive = isGenerating(composer);
        const latest = latestNewAssistantAnswer(snapshot, expectedPrompt);
        if (generationActive) {
          generationObserved = true;
          // Stream only visible answer content, never internal UI or JSON.
          if (latest && typeof onProgress === "function" &&
              submittedUser(snapshot, expectedPrompt)) {
            const visible = publicStreamingText(latest.node);
            if (visible) onProgress(visible);
          }
          stableSince = 0;
          return;
        }

        if (!latest || hasReasoningUiMarker(latest.node)) {
          stableSince = 0;
          return;
        }

        if (!captureNoticeShown) {
          captureNoticeShown = true;
          showNotice("انتهى التوليد؛ أتحقق الآن من اكتمال الإجابة النهائية…", false);
        }

        if (latest.node !== lastNode || latest.text !== lastText) {
          lastNode = latest.node;
          lastText = latest.text;
          stableSince = Date.now();
          return;
        }

        if (!stableSince) stableSince = Date.now();
        const stableFor = Date.now() - stableSince;
        // A visible stop/streaming signal must disappear before the answer
        // can be accepted. Fast responses use a longer fallback quiet window.
        const currentComposer = findComposer();
        const requiredQuietMs = completionQuietMs(hasAnswerActions(latest.node), Boolean(currentComposer && !composerDraft(currentComposer)), latest.explicitBody);
        if (stableFor >= requiredQuietMs) {
          const answer = latest.text.trim();
          if (answer) {
            const visible = publicStreamingText(latest.node);
            if (visible && typeof onProgress === "function") onProgress(visible);
            console.info("Research Tools ChatGPT final response captured", {
              characters: answer.length,
              stableFor,
              generationObserved,
              elapsed: Date.now() - started
            });
            finish(null, answer);
          }
        }
      };
      const observer = new MutationObserver(check);
      observer.observe(document.body, { subtree: true, childList: true, characterData: true, attributes: true });
      const fallbackTimer = setInterval(check, 500);
      backgroundChecks.add(check);
      const timeoutTimer = setTimeout(() => {
        const latest = latestNewAssistantAnswer(snapshot, expectedPrompt);
        const detail = latest
          ? "لم تظهر علامة اكتمال مستقرة بعد انتهاء التوليد؛ لم تُرسل المقاطع المرحلية بوصفها إجابة."
          : "لم تجد الإضافة رسالة المساعد التالية للسؤال في بنية صفحة ChatGPT.";
        finish(new Error("انتهت مهلة انتظار الإجابة النهائية من ChatGPT. " + detail));
      }, Math.max(RESPONSE_TIMEOUT_MS, Number(timeoutMs) || RESPONSE_TIMEOUT_MS));
      check();
    });
  }

  function showNotice(message, isError) {
    const old = document.getElementById("research-tools-chatgpt-handoff-notice");
    if (old) old.remove();
    const notice = document.createElement("div");
    notice.id = "research-tools-chatgpt-handoff-notice";
    notice.textContent = message + " | " + CONNECTOR_BUILD;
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

  function showCaptureDiagnostic(report) {
    const old = document.getElementById("research-tools-chatgpt-capture-diagnostic");
    if (old) old.remove();

    const overlay = document.createElement("div");
    overlay.id = "research-tools-chatgpt-capture-diagnostic";
    overlay.dir = "rtl";
    overlay.style.cssText =
      "position:fixed;inset:0;z-index:2147483647;display:flex;align-items:center;" +
      "justify-content:center;padding:18px;background:rgba(15,23,42,.55)";

    const panel = document.createElement("section");
    panel.style.cssText =
      "width:min(620px,100%);max-height:82vh;overflow:auto;box-sizing:border-box;" +
      "padding:20px;border-radius:14px;background:#fff;color:#172033;" +
      "box-shadow:0 18px 60px #0005;font:14px/1.7 Segoe UI,Tahoma,sans-serif";

    const title = document.createElement("h2");
    title.textContent = "اختبار التقاط إجابة ChatGPT";
    title.style.cssText = "margin:0 0 12px;font-size:18px";

    const summary = document.createElement("div");
    summary.style.cssText = "font-weight:700;margin-bottom:10px";
    summary.textContent = report.turnAnswerLength > 0
      ? "نجح التقاط إجابة آخر سؤال من صفحة ChatGPT."
      : (report.latestAnswerLength > 0
        ? "النص موجود، لكن تعذّر ربطه بآخر سؤال."
        : "فشل التقاط نص الإجابة من محدد رسائل المساعد.");

    const details = document.createElement("pre");
    details.style.cssText =
      "white-space:pre-wrap;overflow-wrap:anywhere;background:#f1f5f9;" +
      "padding:12px;border-radius:8px;font:13px/1.7 Segoe UI,Tahoma,sans-serif";
    details.textContent = [
      "إصدار الموصل العامل: " + CONNECTOR_BUILD,
      "عناصر الإجابة المكتشفة: " + report.assistantCount,
      "العناصر المرئية: " + report.visibleAssistantCount,
      "محددات الواجهة: " + JSON.stringify(report.selectorCounts || {}),
      "طول آخر إجابة قابلة للقراءة: " + report.latestAnswerLength + " حرفًا",
      "طول الإجابة المرتبطة بآخر سؤال: " + report.turnAnswerLength + " حرفًا",
      "اتصال Cloudflare Worker: " + (report.workerReachable ? "نجح" : "فشل"),
      "الإضافة معروفة لدى العامل: " + (report.extensionSeen ? "نعم" : "لا"),
      "مربع كتابة ChatGPT: " + (report.composerReady ? "جاهز" : "غير مكتشف"),
      "حالة الصفحة: " + document.visibilityState,
      "تركيز نافذة ChatGPT: " + (document.hasFocus() ? "نعم" : "لا"),
      "آخر تنبيه مستقل من الموصل: " + (lastBackgroundWakeAt
        ? Math.round((Date.now() - lastBackgroundWakeAt) / 1000) + " ثانية مضت"
        : "لم يصل بعد"),
      report.workerError ? "تفصيل الاتصال: " + report.workerError : ""
    ].filter(Boolean).join("\n");

    const previewTitle = document.createElement("div");
    previewTitle.textContent = "عينة النص الذي التقطته الإضافة:";
    previewTitle.style.cssText = "font-weight:600;margin:12px 0 6px";

    const preview = document.createElement("pre");
    preview.style.cssText =
      "white-space:pre-wrap;overflow-wrap:anywhere;max-height:180px;overflow:auto;" +
      "padding:12px;border:1px solid #cbd5e1;border-radius:8px;" +
      "font:13px/1.7 Segoe UI,Tahoma,sans-serif";
    preview.textContent = report.preview || "لا يوجد نص ملتقط.";

    const close = document.createElement("button");
    close.type = "button";
    close.textContent = "إغلاق";
    close.style.cssText =
      "margin-top:14px;padding:9px 18px;border:0;border-radius:8px;" +
      "background:#145b55;color:#fff;cursor:pointer;font:600 14px Segoe UI,Tahoma,sans-serif";
    close.addEventListener("click", () => overlay.remove());

    panel.append(title, summary, details, previewTitle, preview, close);
    overlay.appendChild(panel);
    overlay.addEventListener("click", event => {
      if (event.target === overlay) overlay.remove();
    });
    document.body.appendChild(overlay);
  }

  async function runCaptureDiagnostic(button) {
    if (button) {
      button.disabled = true;
      button.textContent = "يفحص الالتقاط...";
    }
    try {
      const nodes = assistantNodes();
      const visibleNodes = nodes.filter(isVisible);
      let latestAnswer = "";
      for (let i = visibleNodes.length - 1; i >= 0; i -= 1) {
        latestAnswer = readAssistantText(visibleNodes[i]);
        if (latestAnswer) break;
      }

      // Use the exact same turn-aware resolver as the live handoff, with an
      // empty baseline so the latest visible user turn is treated as submitted.
      const turnMatch = latestNewAssistantAnswer({
        nodes: new Set(),
        users: new Set(),
        textByNode: new Map()
      });
      const selectorCounts = getCaptureSelectorCounts();
      let worker = null;
      let workerError = "";
      try {
        worker = await sendRuntimeMessage({ type: "CHATGPT_HANDOFF_DIAGNOSTIC" });
      } catch (error) {
        workerError = error && error.message ? error.message : String(error);
      }

      showCaptureDiagnostic({
        assistantCount: nodes.length,
        visibleAssistantCount: visibleNodes.length,
        selectorCounts,
        latestAnswerLength: latestAnswer.length,
        turnAnswerLength: turnMatch && turnMatch.text ? turnMatch.text.length : 0,
        preview: String(turnMatch && turnMatch.text || latestAnswer).slice(0, 1200),
        workerReachable: Boolean(worker && worker.workerReachable),
        extensionSeen: Boolean(worker && worker.extensionSeen),
        composerReady: Boolean(worker && worker.composerReady),
        workerError
      });
    } catch (error) {
      showCaptureDiagnostic({
        assistantCount: 0, visibleAssistantCount: 0, latestAnswerLength: 0,
        turnAnswerLength: 0, preview: "",
        selectorCounts: getCaptureSelectorCounts(),
        workerReachable: false, extensionSeen: false, composerReady: false,
        workerError: error && error.message ? error.message : String(error)
      });
    } finally {
      if (button) {
        button.disabled = false;
        button.textContent = "اختبار التقاط الرد | " + CONNECTOR_BUILD;
      }
    }
  }

  function installCaptureDiagnosticButton() {
    if (!document.body || document.getElementById("research-tools-chatgpt-capture-test")) return;
    const button = document.createElement("button");
    button.id = "research-tools-chatgpt-capture-test";
    button.type = "button";
    button.textContent = "اختبار التقاط الرد | " + CONNECTOR_BUILD;
    button.title = "يفحص هل تستطيع الإضافة قراءة آخر إجابة ظاهرة والاتصال بالعامل السحابي";
    button.style.cssText =
      "position:fixed;left:18px;bottom:78px;z-index:2147483000;" +
      "padding:10px 14px;border:0;border-radius:9px;background:#155e75;color:#fff;" +
      "box-shadow:0 4px 16px #0003;cursor:pointer;font:600 13px Segoe UI,Tahoma,sans-serif";
    button.addEventListener("click", () => runCaptureDiagnostic(button));
    document.body.appendChild(button);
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
    let stopped = false;
    let failures = 0;
    const flush = async () => {
      timer = null;
      if (stopped || inFlight || !latestAnswer || latestAnswer === lastSentAnswer) return;
      const answer = latestAnswer;
      inFlight = true;
      try {
        await sendRuntimeMessage({
          type: "CHATGPT_HANDOFF_PROGRESS",
          jobId,
          partialAnswer: answer,
          progress: "يستقبل الموصل نص إجابة ChatGPT..."
        });
        lastSentAnswer = answer;
        failures = 0;
      } catch (error) {
        failures++;
        console.warn("Research Tools ChatGPT progress relay:", error);
      } finally {
        inFlight = false;
        if (!stopped && latestAnswer && latestAnswer !== lastSentAnswer && !timer && failures < 4) {
          timer = setTimeout(flush, failures ? 1000 * failures : 650);
        }
      }
    };
    const queue = function (answer) {
      if (stopped) return;
      const text = String(answer || "").trim();
      if (!text || text === latestAnswer || text === lastSentAnswer) return;
      latestAnswer = text;
      failures = 0;
      if (!timer && !inFlight) timer = setTimeout(flush, 650);
    };
    queue.stop = () => {
      stopped = true;
      if (timer) clearTimeout(timer);
      timer = null;
    };
    return queue;
  }

  async function heartbeat() {
    // Keep the relay presence fresh even while this ChatGPT tab is in the background.
    if (heartbeatBusy) return;
    if (Date.now() - lastHeartbeatAt < 10000) return;
    heartbeatBusy = true;
    try {
      const composer = findComposer();
      await sendRuntimeMessage({
        type: "CHATGPT_HANDOFF_HEARTBEAT",
        composerReady: Boolean(composer)
      });
      lastHeartbeatAt = Date.now();
      if (composer) lastReportedError = "";
    } catch (error) {
      reportError(error);
    } finally {
      heartbeatBusy = false;
    }
  }

  function conversationPath(value) {
    try {
      const parsed = new URL(value || window.location.href);
      const host = parsed.hostname.toLowerCase();
      if (host !== "chatgpt.com" && host !== "www.chatgpt.com" && host !== "chat.openai.com") return "";
      const match = parsed.pathname.match(/^\/(?:[a-zA-Z0-9_-]+\/)*c\/[a-zA-Z0-9-]+\/?$/);
      return match ? match[0].replace(/\/$/, "") : "";
    } catch (_) {
      return "";
    }
  }

  function projectPath(value) {
    try {
      const parsed = new URL(value || window.location.href);
      const host = parsed.hostname.toLowerCase();
      if (host !== "chatgpt.com" && host !== "www.chatgpt.com" && host !== "chat.openai.com") return "";
      const match = parsed.pathname.match(/^\/g\/(g-p-[a-zA-Z0-9-]+)\/project\/?$/);
      return match ? "/g/" + match[1] + "/project" : "";
    } catch (_) {
      return "";
    }
  }

  function currentConversationUrl() {
    const path = conversationPath(window.location.href);
    return path ? window.location.origin + path : "";
  }

  function findConversationLink(targetPath) {
    return Array.from(document.querySelectorAll("a[href]")).find(anchor => {
      if (!isVisible(anchor)) return false;
      try {
        const path = new URL(anchor.href, window.location.origin).pathname.replace(/\/$/, "");
        return path === targetPath.replace(/\/$/, "");
      } catch (_) {
        return false;
      }
    }) || null;
  }

  function waitForCondition(predicate, timeoutMs) {
    return new Promise(resolve => {
      const started = Date.now();
      let settled = false;
      let lastCheckAt = 0;
      const finish = ready => {
        if (settled) return;
        settled = true;
        observer.disconnect();
        backgroundChecks.delete(check);
        clearInterval(timer);
        resolve(ready);
      };
      const check = () => {
        if (settled) return;
        const now = Date.now();
        if (now - lastCheckAt < 100) return;
        lastCheckAt = now;
        let ready = false;
        try { ready = Boolean(predicate()); } catch (error) { console.warn("Research Tools readiness check failed", error); }
        if (ready || now - started >= timeoutMs) finish(ready);
      };
      // DOM updates, background messages and a fallback timer can all make
      // progress; no phase depends solely on a throttled renderer interval.
      const observer = new MutationObserver(check);
      observer.observe(document.documentElement, {
        subtree: true, childList: true, characterData: true, attributes: true
      });
      const timer = setInterval(check, 250);
      backgroundChecks.add(check);
      check();
    });
  }

  async function downloadTextAttachment(job) {
    const attachment = job && job.attachment;
    const jobId = String(job && job.id || "");
    if (!attachment || !jobId) return null;
    const fileName = String(attachment.fileName || "word-document.txt");
    const chunkCount = Number(attachment.chunkCount || 0);
    const expectedChars = Number(attachment.charCount || 0);
    if (!/\.txt$/i.test(fileName) || !Number.isInteger(chunkCount) || chunkCount < 1) {
      throw new Error("بيانات ملف المستند النصي غير مكتملة؛ أوقف الموصل الإرسال.");
    }

    const chunks = new Array(chunkCount);
    let receivedChars = 0;
    for (let offset = 0; offset < chunkCount; offset += 8) {
      const indices = Array.from(
        { length: Math.min(8, chunkCount - offset) },
        (_, index) => offset + index
      );
      const results = await Promise.all(indices.map(index =>
        sendRuntimeMessage({
          type: "CHATGPT_HANDOFF_ATTACHMENT_CHUNK",
          jobId,
          chunkIndex: index
        })
      ));
      results.forEach((result, resultIndex) => {
        const index = indices[resultIndex];
        if (Number(result.chunkIndex) !== index ||
            Number(result.chunkCount) !== chunkCount ||
            String(result.fileName || "") !== fileName) {
          throw new Error("تعذر التحقق من تسلسل أجزاء ملف المستند؛ لم يُرفق الملف.");
        }
        const chunk = String(result.content || "");
        if (!chunk && expectedChars > 0) {
          throw new Error("وصل جزء فارغ من ملف المستند؛ لم يُرفق الملف.");
        }
        chunks[index] = chunk;
        receivedChars += chunk.length;
      });
    }
    if (expectedChars && receivedChars !== expectedChars) {
      throw new Error("لم يكتمل نقل ملف المستند النصي؛ المتوقع " +
        expectedChars + " حرفًا، ووصل " + receivedChars + ". أُوقف الإرسال دون اقتطاع.");
    }
    return {
      fileName,
      mimeType: String(attachment.mimeType || "text/plain"),
      content: chunks.join("")
    };
  }

  function acceptsTextFile(input) {
    const accept = String(input.getAttribute("accept") || "").trim().toLowerCase();
    if (!accept) return true;
    return accept.split(",").map(value => value.trim()).some(value =>
      value === ".txt" || value === "text/plain" || value === "text/*" || value === "*/*" || value === "*"
    );
  }

  function findTextFileInput(composer) {
    const current = findComposer() || (composer && composer.isConnected !== false ? composer : null);
    const form = current && (current.closest("form") || current.closest('[data-testid="composer"]'));
    const inputs = Array.from(document.querySelectorAll('input[type="file"]'))
      .filter(input => !input.disabled && input.isConnected !== false && acceptsTextFile(input) &&
        !input.closest('[data-message-author-role]'));
    // Upload inputs are often intentionally hidden. Prefer the actual composer
    // input or a known upload-files control, not an unrelated image/profile picker.
    const ranked = inputs.map(input => {
      const identity = [input.id, input.name, input.getAttribute("data-testid")].filter(Boolean).join(" ");
      if (/avatar|profile|image.only|photo.only/i.test(identity)) return { input, score: 0 };
      const inComposer = Boolean(form && form.contains(input));
      const known = /(?:^|[\s_-])(?:upload-files|file-upload|file-input|composer-file|attachment-input)(?:$|[\s_-])/i.test(identity);
      const explicitText = Boolean(String(input.getAttribute("accept") || "").trim());
      return { input, score: inComposer ? 4 : known ? 3 : explicitText ? 2 : 1 };
    }).filter(item => item.score > 0);
    if (!ranked.length) return null;
    const best = Math.max(...ranked.map(item => item.score));
    const matches = ranked.filter(item => item.score === best);
    return matches.length === 1 ? matches[0].input : null;
  }

  function findAttachmentButton(composer) {
    const current = findComposer() || composer;
    const form = current && (current.closest("form") || current.closest('[data-testid="composer"]'));
    const selectors = [
      '#composer-plus-btn',
      'button[data-testid*="composer-plus"]',
      'button[data-testid*="attach"]',
      'button[aria-label*="Attach" i]',
      'button[aria-label*="Add files" i]',
      'button[aria-label*="إرفاق"]',
      'button[aria-label*="إضافة الصور"]',
      'button[aria-label*="إضافة الملفات"]',
      'button[aria-label="إضافة"]'
    ];
    for (const selector of selectors) {
      const buttons = Array.from((form || document).querySelectorAll(selector));
      const button = buttons.find(node => isVisible(node) && !node.disabled);
      if (button) return button;
    }
    return null;
  }

  async function ensureTextFileInput(composer) {
    let input = findTextFileInput(composer);
    if (input) return input;
    const attachmentButton = findAttachmentButton(composer);
    if (!attachmentButton) return null;
    // Some releases mount their hidden upload input only when the plus menu
    // opens. Do not click a native file-picker action: it can block automation.
    if (attachmentButton.getAttribute("aria-expanded") !== "true") attachmentButton.click();
    await waitForCondition(() => Boolean(findTextFileInput(composer)), 2500);
    input = findTextFileInput(composer);
    // Close only the menu that we can identify as expanded; otherwise focus
    // the editor before using the alternative paste route.
    const currentButton = findAttachmentButton(composer);
    if (currentButton && currentButton.getAttribute("aria-expanded") === "true") currentButton.click();
    return input && input.isConnected !== false ? input : findTextFileInput(composer);
  }

  function pasteFileIntoComposer(composer, transfer) {
    const current = findComposer() || (composer && composer.isConnected !== false ? composer : null);
    if (!current) throw new Error("تعذر العثور على مربع كتابة ChatGPT لإرفاق الملف.");
    current.focus();
    const event = new ClipboardEvent("paste", {
      bubbles: true, cancelable: true, composed: true, clipboardData: transfer
    });
    if (!event.clipboardData || !event.clipboardData.files || !event.clipboardData.files.length) {
      throw new Error("لم يسمح المتصفح بتمرير ملف TXT عبر واجهة لصق الملفات.");
    }
    // A real File is supplied to the page's normal paste handler. This does
    // not write to the system clipboard or call a private ChatGPT API.
    current.dispatchEvent(event);
  }

  // React may replace the editor, form and attachment card during upload.
  // Inspect the live composer, and match the actual filename (including the
  // shortened suffix used by compact attachment cards), not unrelated controls.
  function findAttachedTextFile(composer, fileName) {
    if (!composer) return null;
    const filename = String(fileName || "").toLowerCase();
    const suffix = filename.match(/([a-f0-9]{8,})\.txt$/i);
    const matchesName = value => {
      const label = String(value || "").toLowerCase();
      if (label.includes(filename)) return true;
      if (!suffix) return false;
      const shortened = label.match(/(?:…|\.{2,}|^|\s)([a-f0-9]{8,})\.txt\b/i);
      return Boolean(shortened && suffix[1].endsWith(shortened[1]));
    };
    const seen = new Set();
    let scope = composer.closest("form") || composer.closest('[data-testid="composer"]') || composer.parentElement;
    // The card can be a sibling of the editor's form in the newer layout.
    // Never scan the conversation history or mistake the protocol text for a card.
    while (scope && scope !== document.body && scope !== document.documentElement &&
           !scope.matches("main, [role=main]")) {
      for (const node of scope.querySelectorAll(
        '[data-testid*="file" i],[data-testid*="attachment" i],[title],[aria-label],span,div'
      )) {
        if (seen.has(node)) continue;
        seen.add(node);
        if (node === composer || node.contains(composer) || composer.contains(node) ||
            node.closest('[data-message-author-role], [contenteditable="true"]') ||
            node.matches('input, textarea, button') || !isVisible(node)) continue;
        const label = String(node.innerText || node.textContent || "").trim();
        if (matchesName(node.getAttribute("title")) ||
            matchesName(node.getAttribute("aria-label")) ||
            (label.length <= 180 && matchesName(label))) {
          return node;
        }
      }
      // Stop at the smallest common composer shell, or before the history.
      if (scope.querySelector('[data-message-author-role]')) break;
      scope = scope.parentElement;
    }
    return null;
  }

  function attachedFileReady(composer, fileName) {
    const current = findComposer() || (composer && composer.isConnected !== false ? composer : null);
    const card = findAttachedTextFile(current, fileName);
    if (!card || !findSendButton(current)) return false;
    const form = current.closest("form") || current.closest('[data-testid="composer"]');
    const cardScope = card.closest('[data-testid*="attachment" i], [data-testid*="file" i]') || card.parentElement || card;
    const uploadState = String(cardScope.innerText || "") + " " +
      String(cardScope.getAttribute("aria-label") || "");
    if (/uploading|upload in progress|failed to upload|upload failed|جار(?:ٍ|ي) الرفع|جاري الرفع|تعذر رفع الملف|فشل رفع الملف/i.test(uploadState)) return false;
    const progressSelector = '[role="progressbar"],[data-state="uploading"],[data-status="uploading"]';
    if (cardScope.matches(progressSelector) ||
        Array.from(cardScope.querySelectorAll(progressSelector)).some(isVisible)) return false;
    if (form && Array.from(form.querySelectorAll(progressSelector)).some(isVisible)) return false;
    return true;
  }

  async function attachTextFile(composer, attachment) {
    if (!attachment || !attachment.content) {
      throw new Error("محتوى ملف TXT المخصص للمستند غير متاح.");
    }
    if (String(attachment.mimeType || "text/plain").toLowerCase() !== "text/plain" ||
        !/\.txt$/i.test(String(attachment.fileName || ""))) {
      throw new Error("لم يقبل الموصل إلا ملف TXT نصيًا لمحتوى المستند.");
    }

    // A previous attempt may already have left this exact version in the
    // composer. Reuse it only when the actual filename is verified.
    if (attachedFileReady(composer, attachment.fileName)) return;
    const input = await ensureTextFileInput(composer);
    if (input && input.files && input.files.length) {
      throw new Error("يوجد ملف آخر مرفق في مربع ChatGPT. أزله أولًا حتى لا يختلط بمستند Word الحالي.");
    }

    const file = new File([attachment.content], attachment.fileName, {
      type: "text/plain",
      lastModified: Date.now()
    });
    const transfer = new DataTransfer();
    transfer.items.add(file);
    let route = "file-input";
    let assigned = false;
    if (input && input.isConnected !== false) {
      try {
        input.files = transfer.files;
        assigned = Boolean(input.files && input.files.length === 1 &&
          input.files[0].name === file.name);
      } catch (_) {
        // No change/input event has fired yet; the paste alternative is safe.
      }
    }
    if (assigned) {
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
    } else {
      route = "composer-paste";
      showNotice("لم يتوفر حقل رفع مناسب؛ يجري إرفاق ملف المستند عبر مربع الكتابة…", false);
      pasteFileIntoComposer(composer, transfer);
    }
    // Do not try another upload route after dispatch: a slow upload might
    // otherwise create two attachments. The actual file card is authoritative.
    console.info("Research Tools attachment route", { route, fileName: file.name });

    let readySince = 0;
    const ready = await waitForCondition(() => {
      if (!attachedFileReady(composer, attachment.fileName)) {
        readySince = 0;
        return false;
      }
      if (!readySince) readySince = Date.now();
      return Date.now() - readySince >= 750;
    }, 120000);

    if (!ready) {
      throw new Error("لم يؤكد ChatGPT اكتمال إرفاق ملف " + attachment.fileName +
        " عبر " + (route === "composer-paste" ? "لصق الملف في مربع الكتابة" : "حقل رفع الملفات") +
        ". لم أرسل السؤال حتى لا يعمل النموذج على مستند ناقص.");
    }
  }

  async function requeueJobForNavigation(jobId) {
    const response = await sendRuntimeMessage({
      type: "CHATGPT_HANDOFF_REQUEUE",
      jobId
    });
    if (!response.requeued) {
      throw new Error("تعذر إعادة الطلب إلى قائمة الانتظار قبل تبديل محادثة ChatGPT.");
    }
  }

  async function ensureWordChatConversation(job, composer) {
    const jobId = String(job && job.id || "");
    const wordChatId = String(job && job.wordChatId || "").trim();
    if (!wordChatId) {
      throw new Error("لم يصل معرّف محادثة Word إلى الإضافة؛ أوقفت الإرسال حتى لا يدخل السؤال في محادثة ChatGPT غير مرتبطة.");
    }

    const savedUrl = String(job && job.conversationUrl || "").trim();
    const targetPath = savedUrl ? conversationPath(savedUrl) : "";
    if (savedUrl && !targetPath) {
      throw new Error("رابط محادثة ChatGPT المحفوظ غير صالح؛ لم يُرسل السؤال إلى محادثة أخرى.");
    }

    if (targetPath) {
      if (conversationPath(window.location.href) === targetPath) return composer;

      const conversationLink = findConversationLink(targetPath);
      if (conversationLink) {
        // This is an in-page ChatGPT route change. Keep the job claimed while
        // switching so another tab cannot pick it up from the queue.
        conversationLink.click();
        const switched = await waitForCondition(() =>
          conversationPath(window.location.href) === targetPath && Boolean(findComposer()), 15000
        );
        if (!switched) {
          throw new Error("تعذر فتح محادثة ChatGPT المرتبطة بهذه المحادثة في Word. لم أرسل السؤال في أي محادثة أخرى.");
        }
        return findComposer() || composer;
      }

      // The conversation is not in the sidebar, so perform a full navigation.
      // Requeue only for this case; the existing claim lock covers background wake-ups.
      await requeueJobForNavigation(jobId);
      navigationPending = true;
      window.location.assign(savedUrl);
      return null;
    }

    // A new Word chat starts inside the dedicated project so it inherits
    // that project's persistent instructions. Existing saved sessions above
    // continue in their original ChatGPT conversations.
    const targetProjectPath = projectPath(WORD_ASSISTANT_PROJECT_URL);
    if (!targetProjectPath) {
      throw new Error("رابط مشروع مساعد Word غير صالح؛ لم يُرسل الطلب إلى محادثة خارج المشروع.");
    }
    if (projectPath(window.location.href) === targetProjectPath && findComposer()) {
      return composer;
    }

    // Requeue before full navigation. After the project page loads, the same
    // request is reclaimed and sent into a new chat within that project.
    await requeueJobForNavigation(jobId);
    navigationPending = true;
    window.location.assign(WORD_ASSISTANT_PROJECT_URL);
    return null;
  }

  function draftRemovalButtons(composer) {
    const result = new Set();
    let scope = composer.closest("form") || composer.closest('[data-testid="composer"]') || composer.parentElement;
    while (scope && scope !== document.body && scope !== document.documentElement &&
           !scope.matches("main, [role=main]")) {
      for (const button of scope.querySelectorAll("button")) {
        if (!isVisible(button) || button.disabled ||
            button.closest('[data-message-author-role], [contenteditable="true"]')) continue;
        const label = [button.getAttribute("aria-label"), button.getAttribute("title"),
          button.getAttribute("data-testid")].filter(Boolean).join(" ");
        if (/remove[-_ ]?(?:file|attachment|upload|pasted[-_ ]?text)|delete[-_ ]?(?:file|attachment)|إزالة (?:الملف|المرفق|النص الملصق)|حذف (?:الملف|المرفق|النص الملصق)/i.test(label)) result.add(button);
      }
      if (scope.querySelector('[data-message-author-role]')) break;
      scope = scope.parentElement;
    }
    return Array.from(result);
  }

  async function clearComposerDraft() {
    const clicked = new WeakSet();
    let clearedEditor = null;
    let stableSince = 0;
    const clean = await waitForCondition(() => {
      const current = findComposer();
      if (!current || isGenerating(current)) { stableSince = 0; return false; }
      const buttons = draftRemovalButtons(current);
      const pending = buttons.find(button => !clicked.has(button));
      if (pending) {
        clicked.add(pending);
        pending.click();
        stableSince = 0;
        return false;
      }
      if (composerDraft(current)) {
        if (clearedEditor !== current) {
          clearedEditor = current;
          insertComposerText(current, "");
        }
        stableSince = 0;
        return false;
      }
      if (buttons.length || composerTextAttachmentLabels(current).length) {
        stableSince = 0;
        return false;
      }
      if (!stableSince) stableSince = Date.now();
      return Date.now() - stableSince >= 750;
    }, 15000);
    if (!clean) throw new Error("تعذر تنظيف المسودة السابقة بأمان؛ لم يُرسل الطلب الجديد.");
  }

  async function processJob(job, composer) {
    const jobId = String(job && job.id || "");
    if (!jobId) throw new Error("استلمت الإضافة طلبًا بلا معرّف.");
    let shouldFail = true;
    let reportProgress = null;
    try {
      const prompt = String(job.prompt || "").trim();
      if (!prompt) throw new Error("وصل سؤال فارغ من أدوات الباحث.");

      composer = await ensureWordChatConversation(job, composer);
      if (!composer) return; // A full-page navigation will reload and reclaim the queued job.
      // Wait until the target conversation is idle. Never overwrite another
      // generation. Clear unsent drafts only after the target chat is idle.
      if (!await waitForCondition(() => Boolean(findComposer()) && !isGenerating(findComposer()), 30000)) {
        throw new Error("محادثة ChatGPT مشغولة بتوليد إجابة أخرى؛ لم يُرسل الطلب.");
      }
      composer = findComposer();
      await clearComposerDraft();
      composer = findComposer();
      if (!composer) throw new Error("تعذر العثور على مربع الكتابة بعد تنظيف المسودة.");
      const before = snapshotAssistantMessages();
      const insertion = await fillComposer(composer, prompt);
      let attachment = null;
      if (job.attachment) {
        showNotice("يُنقل ملف المستند النصي إلى ChatGPT على أجزاء، ثم يُرفق كاملًا قبل الإرسال…", false);
        attachment = await downloadTextAttachment(job);
        await attachTextFile(composer, attachment);
        composer = findComposer();
        if (!composer) throw new Error("تعذر العثور على مربع الكتابة بعد إرفاق المستند.");
        showNotice("تم إرفاق المستند؛ يجري إرسال الطلب…", false);
      }

      const ready = await sendRuntimeMessage({
        type: "CHATGPT_HANDOFF_READY", jobId
      });
      if (!ready.ready) throw new Error("لم يؤكد العامل السحابي تجهيز الطلب.");

      // Wait for the live editor, attachment and enabled send control together.
      // React can replace any of them while converting a long paste.
      let sendButton = null;
      let stableSince = 0;
      const readyToSend = await waitForCondition(() => {
        const liveComposer = findComposer();
        const liveDraft = liveComposer && normalizedMessage(composerDraft(liveComposer));
        let valid = Boolean(liveComposer);
        if (valid && insertion.mode === "native_text") {
          const labels = composerTextAttachmentLabels(liveComposer);
          valid = liveDraft === insertion.draft &&
            insertion.labels.some(label => labels.includes(label)) &&
            Boolean(nativeTextReady(liveComposer, new Set()));
        } else if (valid) {
          valid = liveDraft === normalizedMessage(prompt);
        }
        if (valid && attachment) valid = attachedFileReady(liveComposer, attachment.fileName);
        const candidate = valid ? findSendButton(liveComposer) : null;
        if (!candidate || candidate.isConnected === false) {
          sendButton = null;
          stableSince = 0;
          return false;
        }
        if (candidate !== sendButton) {
          sendButton = candidate;
          stableSince = Date.now();
          return false;
        }
        return Date.now() - stableSince >= 750;
      }, 120000);
      if (!readyToSend || !sendButton || sendButton.isConnected === false) {
        throw new Error("لم يستقر النص والمرفق وزر الإرسال خلال مهلة التجهيز؛ لم يُرسل الطلب.");
      }
      // For native pasted-text cards the displayed user bubble may omit the
      // payload. Match the newly created user turn rather than its hidden text.
      const expectedReplyPrompt = insertion.mode === "native_text" ? "" : prompt;
      sendButton.click();
      const submitted = await waitForCondition(
        () => confirmedSubmission(before, composer, expectedReplyPrompt), 20000
      );
      if (!submitted) {
        throw new Error("لم يؤكد ChatGPT ظهور السؤال بعد الضغط على إرسال. لم أكرر الإرسال تفاديًا لتكرار الطلب؛ تحقق من المحادثة.");
      }
      showNotice("أُرسل السؤال تلقائيًا إلى ChatGPT. أنتظر اكتمال الإجابة…", false);

      reportProgress = createProgressReporter(jobId);
      const answer = await waitForAssistantResponse(
        before,
        composer,
        reportProgress,
        expectedReplyPrompt,
        attachment || prompt.length > 20000 ? 900000 : RESPONSE_TIMEOUT_MS
      );
      reportProgress.stop();
      const conversationReady = await waitForCondition(
        () => Boolean(currentConversationUrl()),
        45000
      );
      const conversationUrl = currentConversationUrl();
      if (!conversationReady || !conversationUrl) {
        throw new Error("وصلت الإجابة، لكن ChatGPT لم يُظهر رابط المحادثة بعد؛ لم أحفظ الطلب على جلسة غير مؤكدة.");
      }
      if (job.conversationUrl && conversationPath(job.conversationUrl) !== conversationPath(conversationUrl)) {
        throw new Error("تغيرت المحادثة أثناء استقبال الإجابة؛ لم أربطها بمحادثة Word الخاطئة.");
      }
      const stored = await sendRuntimeMessage({
        type: "CHATGPT_HANDOFF_RESULT",
        jobId,
        answer,
        conversationUrl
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
    } finally {
      if (reportProgress) reportProgress.stop();
    }
  }

  async function poll() {
    // Background tabs may process jobs; the Worker atomically allows only one tab to claim each job.
    if (busy || navigationPending) return;
    const composer = findComposer();
    if (!composer || isGenerating(composer)) return;

    busy = true;
    try {
      const claimAndProcess = async () => {
        const current = findComposer();
        if (!current || isGenerating(current)) return;
        const response = await sendRuntimeMessage({ type: "CHATGPT_HANDOFF_NEXT" });
        if (response.job) await processJob(response.job, current);
      };
      // Serialize all ChatGPT tabs of this origin while a job is being handled.
      // The relay's atomic claim remains the fallback for older browsers.
      if (navigator.locks && typeof navigator.locks.request === "function") {
        await navigator.locks.request("researchtools-chatgpt-handoff", { ifAvailable: true },
          lock => lock ? claimAndProcess() : undefined);
      } else {
        await claimAndProcess();
      }
    } catch (error) {
      reportError(error);
    } finally {
      busy = false;
    }
  }

  // A visible one-click test confirms DOM capture separately from job delivery.
  installCaptureDiagnosticButton();

  // The service worker can wake an unfocused/hidden renderer independently
  // of its timers. Acknowledge immediately; the DOM work continues under
  // the existing per-tab busy flag and per-origin lock.
  chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
    if (!message || message.type !== "CHATGPT_HANDOFF_BACKGROUND_WAKE") return;
    lastBackgroundWakeAt = Date.now();
    const composer = findComposer();
    sendResponse({
      received: true,
      composerReady: Boolean(composer),
      busy: busy || navigationPending,
      visibility: document.visibilityState,
      focused: document.hasFocus()
    });
    wakePendingChecks();
    heartbeat();
    poll();
  });

  // Refresh presence and pending checks after a visibility change or resume.
  function resumeHandoff() {
    wakePendingChecks();
    heartbeat();
    poll();
  }
  document.addEventListener("visibilitychange", resumeHandoff);
  document.addEventListener("resume", resumeHandoff);
  window.addEventListener("pageshow", resumeHandoff);
  setInterval(heartbeat, 12000);
  setInterval(poll, 1800);
  heartbeat();
  poll();
})();
