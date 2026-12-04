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
        typeof workspace.buildReadResult !== "function" ||
        typeof workspace.buildStructureResult !== "function") {
      throw new Error("محرك مساحة عمل Word المستقل غير محمّل؛ أعد تحميل أدوات الباحث.");
    }
    if (!bridge || typeof bridge.preparePrompt !== "function") {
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

  function parseAgentResponse(value) {
    const source = String(value || "").trim();
    if (!source) throw new Error("لم يرجع ChatGPT استجابة لاختيار أدوات Word.");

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

    const unwrapped = stripFence(source);
    try {
      const parsed = JSON.parse(unwrapped);
      if (parsed && parsed.type === "tool_call" && parsed.name &&
          parsed.arguments && typeof parsed.arguments === "object" &&
          !Array.isArray(parsed.arguments)) {
        return { type: "tool_call", name: String(parsed.name), arguments: parsed.arguments };
      }
      if (parsed && parsed.type === "final" && typeof parsed.answer === "string") {
        return { type: "final", answer: parsed.answer.trim() };
      }
    } catch (_) {
      // A normal answer is allowed when no tool call was requested.
    }
    return { type: "final", answer: source };
  }

  function initialResearcherPrompt(instruction) {
    // The project instructions already define the Word role and tool protocol.
    // Send the researcher's message without appending a second set of directions.
    return String(instruction || "").trim();
  }

  function resultPrompt(toolName, toolResult) {
    // The Word chat is persistent. Return only the tool result; continuation
    // rules and the original request remain available in the project context.
    return [
      "<WORD_TOOL_RESULT>",
      JSON.stringify({
        type: "word_tool_result",
        tool: String(toolName || ""),
        result: toolResult && toolResult.result !== undefined ? toolResult.result : null
      }),
      "</WORD_TOOL_RESULT>"
    ].join("\n");
  }

  async function executeTool(name, args, instruction, session, services) {
    const workspace = services.workspace;
    const options = session.options;
    const scope = safeScope(args && args.scope);

    if (name === "read_document") {
      const captured = await workspace.capture({ scope: scope });
      session.capture = captured;
      return workspace.buildReadResult(captured);
    }

    if (name === "inspect_structure") {
      const captured = await workspace.capture({ scope: "document" });
      session.capture = captured;
      return workspace.buildStructureResult(captured);
    }

    if (name === "prepare_document_revision") {
      let captured = session.capture;
      if (!captured || (scope === "document" && captured.targetType !== "document") ||
          (scope === "selection" && captured.targetType !== "selection")) {
        report(options, "يلتقط محرك التحرير المستقل فقرات Word وبنية OOXML للتحقق من مواضعها...");
        captured = await workspace.capture({ scope: scope });
        session.capture = captured;
      }
      report(options, "يعد ChatGPT خطة التحرير الموحدة قبل أي تغيير في المستند...");
      return {
        terminal: true,
        revision: await workspace.prepareRevision(instruction, captured, {
          wordChatId: options.wordChatId,
          onProgress: options.onProgress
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

    for (let step = 0; step < MAX_TOOL_STEPS; step += 1) {
      report(settings, step === 0
        ? "يفهم ChatGPT الطلب ويختار أدوات Word اللازمة..."
        : "يفحص ChatGPT نتيجة أداة Word ويقرر الخطوة التالية...");
      const outcome = await services.bridge.preparePrompt(prompt, {
        wordChatId: wordChatId,
        onProgress: settings.onProgress
      });
      const answer = String(outcome && outcome.answer || "").trim();
      if (!answer) throw new Error("لم يرجع ChatGPT نتيجة لاختيار أدوات Word.");

      const decision = parseAgentResponse(answer);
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
      prompt = resultPrompt(toolName, toolResult);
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
