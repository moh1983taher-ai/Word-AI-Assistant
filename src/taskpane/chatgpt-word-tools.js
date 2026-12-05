/* Model-directed ChatGPT Word tools. All editing is delegated to the independent workspace engine. */
(function attachChatGPTWordTools(root) {
  "use strict";
  if (root.ChatGPTWordTools) return;

  const MAX_TOOL_STEPS = 4;
  const TOOL_CATALOG = Object.freeze([
    Object.freeze({
      name: "read_document",
      description: "قراءة نص المستند أو النص المحدد لفهمه أو تحليله. أداة قراءة فقط.",
      arguments: { scope: { type: "string", enum: ["auto", "selection", "document"] } }
    }),
    Object.freeze({
      name: "inspect_structure",
      description: "فحص فقرات المستند كاملة ومعرّفاتها وترتيبها والعناصر التي يجب حمايتها.",
      arguments: {}
    }),
    Object.freeze({
      name: "prepare_document_revision",
      description: "إعداد معاينة مستقلة موحدة لتحرير مستند Word. تدعم التصحيح وإعادة الصياغة والإضافة والحذف والنقل وإعادة ترتيب الفقرات في خطة واحدة بحسب طلب الباحث. لا تُطبق التعديلات مباشرة.",
      arguments: { scope: { type: "string", enum: ["auto", "selection", "document"] } }
    })
  ]);

  // Previous project instructions may still name the former text/structure tools.
  // These names are accepted only at the tool-protocol boundary; all of them now
  // execute the same independent workspace engine and no legacy editor code.
  const TOOL_ALIASES = Object.freeze({
    prepare_text_revision: "prepare_document_revision",
    prepare_structure_revision: "prepare_document_revision",
    prepare_combined_revision: "prepare_document_revision"
  });

  function report(options, message) {
    const callback = options && options.onProgress;
    if (typeof callback !== "function") return;
    try { callback({ progress: String(message || "") }); } catch (_) {}
  }

  function requireServices() {
    const workspace = root.ChatGPTWordWorkspace;
    const bridge = root.ChatGPTWordBridge;
    if (!workspace || typeof workspace.capture !== "function" ||
        typeof workspace.prepareRevision !== "function" ||
        typeof workspace.sendContextPrompt !== "function" ||
        typeof workspace.buildReadResult !== "function" ||
        typeof workspace.buildStructureResult !== "function") {
      throw new Error("محرك مساحة عمل Word المستقل غير محمّل؛ أعد تحميل أدوات الباحث.");
    }
    if (!bridge || typeof bridge.preparePrompt !== "function" || typeof bridge.getSession !== "function") {
      throw new Error("موصل ChatGPT غير جاهز؛ تحقق من اتصال الإضافة.");
    }
    return { workspace: workspace, bridge: bridge };
  }

  function safeScope(value) {
    const scope = String(value || "auto").trim().toLowerCase();
    return ["auto", "selection", "document"].includes(scope) ? scope : "auto";
  }

  function stripFence(value) {
    const tick = String.fromCharCode(96).repeat(3);
    return String(value || "").trim()
      .replace(/^\uFEFF/, "")
      .replace(new RegExp("^" + tick + "(?:json)?\\s*", "i"), "")
      .replace(new RegExp("\\s*" + tick + "\\s*$"), "")
      .replace(/^~~~(?:json)?\s*/i, "")
      .replace(/\s*~~~\s*$/, "")
      .trim();
  }

  function responseObject(value) {
    const source = stripFence(value);
    function attempt(candidate) {
      try {
        const parsed = JSON.parse(candidate);
        return parsed && typeof parsed === "object" && !Array.isArray(parsed)
          ? { parsed, json: candidate } : null;
      } catch (_) { return null; }
    }
    const whole = attempt(source);
    if (whole) return whole;

    // ChatGPT sometimes introduces the protocol reply with ordinary prose.
    // Accept a complete, standalone JSON object at the end of the response,
    // including a Markdown-fenced object. Do not execute inline JSON examples.
    const terminal = source.replace(/\s*(?:\x60{3}|~~~)\s*$/, "").trim();
    const starts = /(?:^|\n)[ \t]*(\{\s*"(?:status|type|versionId|paragraphs|deletedParagraphIds|name|arguments|answer|question)"\s*:)/g;
    let match;
    while ((match = starts.exec(terminal)) !== null) {
      const offset = match.index + match[0].indexOf("{");
      const candidate = attempt(terminal.slice(offset));
      if (candidate) return candidate;
    }
    return null;
  }

  function parseAgentResponse(value) {
    const source = String(value || "").trim();
    if (!source) throw new Error("لم يرجع ChatGPT استجابة لاختيار أدوات Word.");

    // An explicitly final answer may discuss or quote protocol examples.
    const explicitFinal = source.match(/^<FINAL>([\s\S]*?)<\/FINAL>\s*$/i);
    if (explicitFinal) return { type: "final", answer: explicitFinal[1].trim() };

    const toolMatch = source.match(/<TOOL_CALL>\s*([\s\S]*?)\s*<\/TOOL_CALL>/i);
    if (toolMatch) {
      const parsed = JSON.parse(stripFence(toolMatch[1]));
      if (!parsed || typeof parsed !== "object" || !String(parsed.name || "") ||
          !parsed.arguments || typeof parsed.arguments !== "object" ||
          Array.isArray(parsed.arguments)) {
        throw new Error("صيغة استدعاء أداة Word غير مكتملة.");
      }
      return { type: "tool_call", name: String(parsed.name), arguments: parsed.arguments };
    }

    const finalMatch = source.match(/<FINAL>([\s\S]*?)<\/FINAL>/i);
    if (finalMatch) return { type: "final", answer: finalMatch[1].trim() };

    const object = responseObject(source);
    if (object) {
      const { parsed, json } = object;
      if (parsed.type === "tool_call" && parsed.name &&
          parsed.arguments && typeof parsed.arguments === "object" &&
          !Array.isArray(parsed.arguments)) {
        return { type: "tool_call", name: String(parsed.name), arguments: parsed.arguments };
      }
      if (parsed.status === "ready" && typeof parsed.versionId === "string" &&
          Array.isArray(parsed.paragraphs) && Array.isArray(parsed.deletedParagraphIds)) {
        return { type: "revision_plan", versionId: parsed.versionId, answer: json };
      }
      if (String(parsed.status || "").toLowerCase() === "context_missing") {
        return { type: "context_missing" };
      }
      if (parsed.status === "clarify" && typeof parsed.question === "string" && parsed.question.trim()) {
        return { type: "final", answer: parsed.question.trim() };
      }
      if (parsed.type === "final" && typeof parsed.answer === "string") {
        return { type: "final", answer: parsed.answer.trim() };
      }
    }
    return { type: "final", answer: source };
  }

  function initialResearcherPrompt(instruction) {
    // The project instructions already define the Word role and tool protocol.
    // Send the researcher's message without appending a second set of directions.
    return String(instruction || "").trim();
  }

  const WORD_CONTEXT_CACHE_KEY = "RESEARCHTOOLS_WORD_CONTEXT_CACHE_V1";

  function contextStorage() {
    try { return root.localStorage || null; } catch (_) { return null; }
  }

  function readContextCache() {
    const storage = contextStorage();
    if (!storage) return {};
    try {
      const parsed = JSON.parse(storage.getItem(WORD_CONTEXT_CACHE_KEY) || "{}");
      return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed : {};
    } catch (_) { return {}; }
  }

  function writeContextCache(cache) {
    const storage = contextStorage();
    if (!storage) return false;
    try {
      const entries = Object.entries(cache || {})
        .sort((left, right) => Number(right[1] && right[1].updatedAt || 0) -
          Number(left[1] && left[1].updatedAt || 0))
        .slice(0, 40);
      const retained = {};
      entries.forEach(entry => { retained[entry[0]] = entry[1]; });
      storage.setItem(WORD_CONTEXT_CACHE_KEY, JSON.stringify(retained));
      return true;
    } catch (_) { return false; }
  }

  async function prepareContextDelivery(captured, wordChatId, bridge, workspace) {
    const context = await workspace.buildDocumentContext(captured);
    const session = await bridge.getSession(wordChatId);
    const conversationUrl = String(session && session.conversationUrl || "").trim();
    const cache = readContextCache();
    const previous = cache[wordChatId] || null;
    const sameConversation = Boolean(conversationUrl && previous &&
      String(previous.conversationUrl || "") === conversationUrl);
    const reusable = Boolean(sameConversation && previous.versionId === context.versionId &&
      previous.transport === "inline");
    const delivery = reusable ? "reused" :
      (sameConversation && previous.versionId ? "updated" : "inline");
    const replacesVersionId = delivery === "updated" ? String(previous.versionId) : "";
    const prompt = workspace.buildDocumentContextReference(
      context, delivery, replacesVersionId
    );
    return {
      context,
      conversationUrl,
      delivery,
      prompt,
      attachment: null,
      cacheRecord: {
        transport: "inline",
        versionId: context.versionId,
        fileName: context.fileName,
        scope: context.scope,
        paragraphCount: context.paragraphCount
      }
    };
  }

  function forceContextText(delivery, workspace) {
    if (!delivery || !delivery.context) {
      throw new Error("لا يمكن إعادة إرسال سياق مستند Word؛ بيانات النسخة الحالية غير متاحة.");
    }
    const context = delivery.context;
    return Object.assign({}, delivery, {
      delivery: "inline",
      prompt: workspace.buildDocumentContextReference(context, "inline"),
      attachment: null
    });
  }

  async function confirmContextDelivery(delivery, response, wordChatId, bridge) {
    if (!delivery || !delivery.cacheRecord) return false;
    let conversationUrl = String(response && response.conversationUrl || "").trim();
    if (!conversationUrl) {
      const session = await bridge.getSession(wordChatId);
      conversationUrl = String(session && session.conversationUrl || "").trim();
    }
    // Without a confirmed conversation URL, never mark a file as reusable.
    if (!conversationUrl || (delivery.delivery === "reused" &&
        delivery.conversationUrl !== conversationUrl)) return false;
    const cache = readContextCache();
    cache[wordChatId] = Object.assign({}, delivery.cacheRecord, {
      conversationUrl,
      updatedAt: Date.now()
    });
    return writeContextCache(cache);
  }

  function compactToolResult(toolName, toolResult) {
    const result = toolResult && toolResult.result && typeof toolResult.result === "object"
      ? toolResult.result : {};
    if (toolName === "read_document") {
      return {
        ok: result.ok === true,
        scope: result.scope || "",
        paragraphCount: Number(result.paragraphCount) || 0,
        characters: Number(result.characters) || 0
      };
    }
    if (toolName === "inspect_structure") {
      return {
        ok: result.ok === true,
        scope: result.scope || "document",
        paragraphCount: Array.isArray(result.paragraphs) ? result.paragraphs.length : 0
      };
    }
    return result;
  }

  function resultPrompt(toolName, toolResult, contextDelivery) {
    const result = {
      type: "word_tool_result",
      tool: String(toolName || ""),
      result: compactToolResult(toolName, toolResult)
    };
    const parts = [
      "<WORD_TOOL_RESULT>",
      JSON.stringify(result)
    ];
    if (contextDelivery && contextDelivery.prompt) parts.push(contextDelivery.prompt);
    parts.push("</WORD_TOOL_RESULT>");
    return parts.join("\n");
  }

  async function executeTool(name, args, instruction, session, services) {
    const workspace = services.workspace;
    const options = session.options;
    const scope = safeScope(args && args.scope);

    if (name === "read_document" || name === "inspect_structure") {
      const captureScope = name === "inspect_structure" ? "document" : scope;
      const captured = await workspace.capture({ scope: captureScope });
      session.capture = captured;
      const contextDelivery = await prepareContextDelivery(
        captured, options.wordChatId, services.bridge, workspace
      );
      const wrappedResult = name === "read_document"
        ? workspace.buildReadResult(captured)
        : workspace.buildStructureResult(captured);
      const result = wrappedResult && wrappedResult.result !== undefined
        ? wrappedResult.result : wrappedResult;
      return { result, contextDelivery };
    }

    if (name === "prepare_document_revision") {
      let captured = session.capture;
      if (!captured || (scope === "document" && captured.targetType !== "document") ||
          (scope === "selection" && captured.targetType !== "selection")) {
        report(options, "يلتقط محرك التحرير المستقل فقرات Word وبنية OOXML للتحقق من مواضعها...");
        captured = await workspace.capture({ scope: scope });
        session.capture = captured;
      }
      const contextDelivery = await prepareContextDelivery(
        captured, options.wordChatId, services.bridge, workspace
      );
      report(options, "يعد ChatGPT خطة التحرير الموحدة قبل أي تغيير في المستند...");
      return {
        terminal: true,
        revision: await workspace.prepareRevision(instruction, captured, {
          wordChatId: options.wordChatId,
          onProgress: options.onProgress,
          contextDelivery,
          onContextConfirmed: (delivery, response) =>
            confirmContextDelivery(delivery, response, options.wordChatId, services.bridge),
          onContextMissing: delivery =>
            forceContextText(delivery, workspace)
        })
      };
    }

    throw new Error("اختار ChatGPT أداة غير مسجلة في مسار Word المستقل: " + name);
  }

  async function assist(instruction, options) {
    const text = String(instruction || "").trim();
    const settings = options || {};
    const wordChatId = String(settings.wordChatId || "").trim();
    if (!text) throw new Error("اكتب السؤال أولًا.");
    if (!wordChatId) throw new Error("تعذر تحديد محادثة Word المرتبطة بهذا الطلب.");

    const services = requireServices();
    const session = {
      options: Object.assign({}, settings, { wordChatId: wordChatId }),
      capture: null
    };
    const executed = new Set();
    let prompt = initialResearcherPrompt(text);
    let pendingContextDelivery = null;
    let contextRecoveryRequested = false;
    let directPlanRecoveryRequested = false;

    // For an already delivered, unchanged document, send only the version
    // reference with the researcher's question. The model still chooses
    // whether the context is relevant. Never send a document preemptively.
    const previous = readContextCache()[wordChatId];
    if (previous && typeof services.workspace.prepareRevisionFromAnswer === "function") {
      try {
        const captured = await services.workspace.capture({ scope: "auto" });
        const delivery = await prepareContextDelivery(captured, wordChatId, services.bridge, services.workspace);
        if (delivery.delivery === "reused") {
          session.capture = captured;
          pendingContextDelivery = Object.assign({}, delivery, { initialReference: true });
          prompt += "\n\n" + delivery.prompt;
          pendingContextDelivery.retryPrompt = prompt;
        }
      } catch (_) {
        // A knowledge question must not fail just because Word capture failed.
        // If a Word tool is needed, it will request the actual scope.
      }
    }

    for (let step = 0; step < MAX_TOOL_STEPS; step += 1) {
      report(settings, step === 0
        ? "يفهم ChatGPT الطلب ويختار أدوات Word اللازمة..."
        : "يفحص ChatGPT نتيجة أداة Word ويقرر الخطوة التالية...");
      let outcome = await services.workspace.sendContextPrompt(
        services.bridge, prompt, pendingContextDelivery, { wordChatId, onProgress: settings.onProgress }
      );
      let answer = String(outcome && outcome.answer || "").trim();
      let decision = parseAgentResponse(answer);
      if (decision.type === "context_missing") {
        if (!pendingContextDelivery) {
          // No current reference was delivered (for example after a document
          // change or a new chat). Let the model choose the tool and scope;
          // do not upload an unrequested or stale document automatically.
          if (contextRecoveryRequested) {
            throw new Error("طلب ChatGPT سياق المستند مجددًا دون تحديد أداة Word أو نطاق القراءة.");
          }
          contextRecoveryRequested = true;
          report(settings, "يحتاج ChatGPT إلى سياق المستند؛ يستعيد الموصل طلب الأداة المناسبة...");
          prompt = text + "\n\nلا يوجد مرجع مؤكد للمستند في الطلب الحالي. استدعِ أداة Word المناسبة للمهمة وحدد نطاقها.";
          continue;
        }
        if (pendingContextDelivery.delivery !== "reused") {
          throw new Error("لم يتمكن ChatGPT من الوصول إلى سياق Word المشار إليه؛ لم يُعد استخدام نسخة غير مؤكدة.");
        }
        report(settings, "تعذر الوصول إلى السياق السابق؛ يعيد الموصل إرسال النسخة المعتمدة نصيًا...");
        const previousDelivery = pendingContextDelivery;
        const refreshedDelivery = forceContextText(previousDelivery, services.workspace);
        const retryPrompt = previousDelivery.retryPrompt &&
          previousDelivery.retryPrompt.includes(previousDelivery.prompt)
          ? previousDelivery.retryPrompt.replace(previousDelivery.prompt, refreshedDelivery.prompt)
          : refreshedDelivery.prompt;
        pendingContextDelivery = Object.assign({}, refreshedDelivery, { retryPrompt });
        outcome = await services.workspace.sendContextPrompt(
          services.bridge, retryPrompt, pendingContextDelivery, { wordChatId, onProgress: settings.onProgress }
        );
        answer = String(outcome && outcome.answer || "").trim();
        decision = parseAgentResponse(answer);
        if (decision.type === "context_missing") {
          throw new Error("أُعيد إرسال سياق Word نصيًا، لكن ChatGPT لم يتمكن من قراءته.");
        }
      }
      if (decision.type === "revision_plan") {
        // A direct editing plan is itself a request to prepare a Word preview.
        // It need not follow a tool call or a reference sent in THIS turn.
        // Independently confirm the bridge conversation and the live snapshot.
        const actualUrl = String(outcome && outcome.conversationUrl || "").trim();
        if (!actualUrl) {
          throw new Error("لم يؤكد الموصل محادثة خطة التحرير المباشرة.");
        }
        const linkedSession = await services.bridge.getSession(wordChatId);
        const linkedUrl = String(linkedSession && linkedSession.conversationUrl || "").trim();
        if (!linkedUrl || linkedUrl !== actualUrl ||
            (pendingContextDelivery && pendingContextDelivery.conversationUrl &&
              pendingContextDelivery.conversationUrl !== actualUrl)) {
          throw new Error("خطة التحرير المباشرة لا تطابق محادثة Word المرتبطة؛ لم يُعدّ أي تعديل.");
        }

        // If the model refers to an earlier delivered version, its scope
        // belongs to that version, not to the incidental selection left in
        // Word after the previous application. Never apply against old text.
        const cached = readContextCache()[wordChatId];
        const sameCachedChat = cached && cached.conversationUrl === actualUrl;
        const scope = pendingContextDelivery && pendingContextDelivery.context.versionId === decision.versionId
          ? pendingContextDelivery.context.scope
          : sameCachedChat && cached.versionId === decision.versionId
            ? cached.scope
            : session.capture ? session.capture.targetType
              : pendingContextDelivery ? pendingContextDelivery.context.scope : "auto";

        let fresh = await services.workspace.capture({ scope: safeScope(scope) });
        let freshContext = await services.workspace.buildDocumentContext(fresh);

        // A missing reference cache is not proof of stale content. If auto
        // selected a subset, also check whether the direct plan genuinely
        // identifies the current whole document; a matching hash is required.
        if (freshContext.versionId !== decision.versionId &&
            safeScope(scope) === "auto" && fresh.targetType === "selection") {
          const whole = await services.workspace.capture({ scope: "document" });
          const wholeContext = await services.workspace.buildDocumentContext(whole);
          if (wholeContext.versionId === decision.versionId) {
            fresh = whole;
            freshContext = wholeContext;
          }
        }

        if (freshContext.versionId === decision.versionId) {
          const prepared = await services.workspace.prepareRevisionFromAnswer(
            text, fresh, decision.answer, freshContext.versionId,
            { wordChatId, conversationUrl: actualUrl, onProgress: settings.onProgress }
          );
          // Rebuild a reference from the actual current snapshot, even if the
          // earlier cache was absent or the initial request sent no reference.
          const verifiedDelivery = await prepareContextDelivery(
            fresh, wordChatId, services.bridge, services.workspace
          );
          if (verifiedDelivery.conversationUrl !== actualUrl) {
            throw new Error("تغيرت المحادثة أثناء إعداد معاينة التحرير المباشرة.");
          }
          await confirmContextDelivery(verifiedDelivery, outcome, wordChatId, services.bridge);
          return prepared;
        }

        // The plan was generated for another version (commonly after applying
        // the first plan). Refresh the context on this same conversation and
        // preserve the researcher's current instruction, without requiring
        // a new TOOL_CALL. Never substitute the new hash into the old plan.
        if (directPlanRecoveryRequested) {
          throw new Error("لم تطابق خطة التحرير المباشرة نسخة المستند الحالية بعد إعادة إرسالها؛ لم يُعدّ أي تعديل.");
        }
        directPlanRecoveryRequested = true;
        report(settings, "تغيرت نسخة المستند؛ يستقبل ChatGPT السياق الحالي لإعادة إعداد الخطة...");
        const currentDelivery = await prepareContextDelivery(
          fresh, wordChatId, services.bridge, services.workspace
        );
        if (currentDelivery.conversationUrl !== actualUrl) {
          throw new Error("تغيرت المحادثة قبل تحديث سياق المستند؛ لم يُعدّ أي تعديل.");
        }
        pendingContextDelivery = currentDelivery.delivery === "reused"
          ? forceContextText(currentDelivery, services.workspace) : currentDelivery;
        session.capture = fresh;
        prompt = text + "\n\n" +
          "خطة التحرير السابقة لا تطابق بصمة المستند الحالي. اعتمد السياق النصي التالي، ونفّذ الطلب الأخير بإرجاع خطة التحرير مباشرة بمعرّف النسخة الوارد فيه." +
          "\n" + pendingContextDelivery.prompt;
        pendingContextDelivery.retryPrompt = prompt;
        continue;
      }
      if (pendingContextDelivery) {
        if (!pendingContextDelivery.initialReference || decision.type !== "tool_call") {
          await confirmContextDelivery(
            pendingContextDelivery, outcome, wordChatId, services.bridge
          );
        }
        pendingContextDelivery = null;
      }
      if (!answer) throw new Error("لم يرجع ChatGPT نتيجة لاختيار أدوات Word.");
      if (decision.type === "final") {
        return {
          ready: true,
          answer: decision.answer || "لم يقدم ChatGPT إجابة.",
          documentRevision: null
        };
      }

      const toolName = TOOL_ALIASES[decision.name] || decision.name;
      if (!TOOL_CATALOG.some(item => item.name === toolName)) {
        throw new Error("اختار ChatGPT أداة غير موجودة في سجل Word المستقل: " + decision.name);
      }
      const signature = toolName + "|" + JSON.stringify(decision.arguments || {});
      if (executed.has(signature)) {
        throw new Error("كرر ChatGPT استدعاء أداة Word بالمدخلات نفسها؛ أوقف النظام التكرار.");
      }
      executed.add(signature);

      const toolResult = await executeTool(
        toolName, decision.arguments || {}, text, session, services
      );
      if (toolResult.terminal) return toolResult.revision;
      pendingContextDelivery = toolResult.contextDelivery || null;
      prompt = resultPrompt(toolName, toolResult, pendingContextDelivery);
      if (pendingContextDelivery) pendingContextDelivery.retryPrompt = prompt;
    }

    throw new Error("بلغ اختيار أدوات Word الحد الآمن للخطوات دون إكمال المهمة؛ لم تُجر أي تغييرات.");
  }

  root.ChatGPTWordTools = Object.freeze({
    tools: TOOL_CATALOG,
    aliases: TOOL_ALIASES,
    assist: assist,
    initialResearcherPrompt: initialResearcherPrompt,
    parseAgentResponse: parseAgentResponse
  });
  if (typeof module !== "undefined" && module.exports) module.exports = root.ChatGPTWordTools;
})(typeof window !== "undefined" ? window : globalThis);
