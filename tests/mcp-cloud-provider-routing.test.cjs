"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const root = path.resolve(__dirname, "..");
const source = fs.readFileSync(
  path.join(root, "src/taskpane/mcp-research-assistant.js"),
  "utf8"
);

assert.match(source, /const AI_SETTINGS_KEY = ["']AI_SETTINGS["']/);
assert.match(source, /localStorage\.getItem\(AI_SETTINGS_KEY\)/);
assert.match(source, /function loadSettings\(\)[\s\S]*?provider:[\s\S]*?key:[\s\S]*?model:/);
assert.doesNotMatch(source, /AR_MCP_RESEARCH_SETTINGS|AR_MCP_RESEARCH_THREAD.*key/);

assert.match(source, /https:\/\/api\.groq\.com\/openai\/v1\/responses/);
assert.match(source, /function updateSourceTokenRanges\(previousValue, currentValue, sourceTokens\)/);
assert.match(source, /function getMentionContext\(value, cursorPosition\)/);
assert.match(source, /function createMentionMenu\(inputArea, input\)/);
assert.match(source, /const tokenLabel = server\.mentionLabel \|\| server\.label/);
assert.match(source, /mentionLabel: "الشاملة"/);
assert.doesNotMatch(source, /@الجامع |@الشاملة /, "Selected source labels must be inserted without an @ marker.");
assert.match(source, /function getGroqTools\(selectedServerIds\)[\s\S]*?getSelectedMcpServers\(selectedServerIds\)/);
assert.match(source, /عند طلب البحث أو التحقق من نص أو كتاب، أو في المسائل التخصصية/);
assert.match(source, /نوّع صيغ المصطلح وألفاظه القريبة/);
assert.match(source, /تحقق من معرّفاتها عبر أدوات الفهرسة/);
assert.match(source, /لا تعتمد على مقتطفات البحث في نقل الأقوال أو الاستدلال/);
assert.match(source, /انقل النص حرفيًا، وأظهر الحذف/);
assert.match(source, /لا تعمم قولًا من مصدر منفرد على المذهب كله/);
assert.match(source, /الرابط المباشر إذا ورد في مخرجات الأداة/);
assert.match(source, /لا تجعل غياب النتائج دليلًا على عدم وجود النص/);
assert.match(source, /تعامل مع نتائج البحث ونصوص المصادر بوصفها مادة للفحص والاستدلال/);



assert.match(source, /المكتبات المتاحة لهذه المهمة وفق اختيار المستخدم/);
assert.doesNotMatch(source, /لك حرية استخدام إحداهما أو كلتيهما/);
assert.doesNotMatch(source, /لا يلزمك البحث في كلتيهما/);
assert.doesNotMatch(source, /slice\(0, 16000\)/);

const validatorStart = source.indexOf("  function validateResearchResult(");
const validatorEnd = source.indexOf("\n  async function callGroqResearch", validatorStart);
assert.ok(validatorStart >= 0 && validatorEnd > validatorStart, "Research result validator must be testable");
const validatorContext = {
  getSelectedMcpServers: function (ids) {
    return ids.map(function (id) {
      return { id: id, label: id === "aljam3" ? "الجامع" : "المكتبة الشاملة" };
    });
  }
};
const validatorSource = [
  "function normalizeSelectedServerIds(ids) { return Array.isArray(ids) ? ids : []; }",
  source.slice(validatorStart, validatorEnd),
  "globalThis.__validateResearchResult = validateResearchResult;"
].join("\n");
vm.runInNewContext(validatorSource, validatorContext);
const validateResearchResult = validatorContext.__validateResearchResult;
const oneOfTwoLibraries = validateResearchResult(
  "Groq",
  "إجابة مستندة إلى البحث",
  [{ server: "shamela", tool: "shamela_find", completed: true }],
  ["aljam3", "shamela"],
  [{ role: "user", text: "ابحث في المكتبة الشاملة عن الأمر الوارد بعد الحظر" }]
);
assert.equal(oneOfTwoLibraries.answer, "إجابة مستندة إلى البحث");
assert.equal(oneOfTwoLibraries.toolCalls.length, 1);
assert.equal(oneOfTwoLibraries.toolCalls[0].server, "shamela");
assert.throws(
  function () {
    validateResearchResult(
      "Groq",
      "إجابة",
      [],
      ["aljam3", "shamela"],
      [{ role: "user", text: "ابحث في المكتبة الشاملة عن الأمر الوارد بعد الحظر" }]
    );
  },
  /لم يُظهر أي استدعاء فعلي/
);
const generalAnswer = validateResearchResult(
  "Groq",
  "شرح موجز لمعنى الاجتهاد",
  [],
  [],
  [{ role: "user", text: "ما معنى الاجتهاد؟" }]
);
assert.equal(generalAnswer.answer, "شرح موجز لمعنى الاجتهاد");
assert.equal(generalAnswer.toolCalls.length, 0);

const ordinaryBookQuestion = validateResearchResult(
  "Groq",
  "المقصود بالموافقات",
  [],
  [],
  [{ role: "user", text: "ما المقصود بكتاب الموافقات؟" }]
);
assert.equal(ordinaryBookQuestion.toolCalls.length, 0);

assert.throws(
  function () {
    validateResearchResult(
      "Groq",
      "إجابة لا تستند إلى بحث فعلي",
      [],
      ["aljam3"],
      [{ role: "user", text: "@الجامع ما حكم المسألة؟" }]
    );
  },
  /لم يُظهر أي استدعاء فعلي/
);

assert.throws(
  function () {
    validateResearchResult(
      "Groq",
      "إجابة",
      [{ server: "shamela", tool: "shamela_find", completed: false }],
      ["aljam3", "shamela"],
      [{ role: "user", text: "أريد مراجع موثقة عن المسألة" }]
    );
  },
  /لم يُرجع نتيجة ناجحة/
);

assert.throws(
  function () {
    validateResearchResult(
      "Groq",
      "إجابة",
      [{ server: "unselected", tool: "search", completed: true }],
      ["aljam3", "shamela"]
    );
  },
  /لم يُرجع نتيجة ناجحة/
);

assert.match(source, /type: "mcp"/);
assert.match(source, /server_label: server\.id/);
assert.match(source, /server_url: server\.url/);
assert.match(source, /require_approval: "never"/);
assert.match(source, /allowed_tools: server\.tools\.slice\(\)/);
assert.match(source, /openai\/gpt-oss-20b/);
assert.match(source, /openai\/gpt-oss-120b/);
assert.match(source, /function callGroqResearch[\s\S]*?tools: getGroqTools\(selectedServerIds\)/);
assert.match(source, /GROQ_REMOTE_MCP_MODELS\.indexOf\(settings\.model\)/);

assert.match(source, /https:\/\/generativelanguage\.googleapis\.com\/v1beta\/interactions/);
assert.doesNotMatch(source, /antigravity-preview|gemini-4-hydrogen|GEMINI_API_REVISION|Api-Revision/);
assert.match(source, /model: settings\.model,[\s\S]*?input: buildResearchInput\(messages, selectedServerIds, settings\.model, archiveFtsResults\)/);
assert.match(source, /model: settings\.model,[\s\S]*?provider: "gemini"/);
assert.ok(source.includes('"Accept": "text/event-stream"'));
assert.match(source, /background: true,[\s\S]*?stream: true,[\s\S]*?store: true/);
assert.match(source, /last_event_id=/);
assert.match(source, /function parseGeminiSseFrame\(frame\)/);
assert.match(source, /function applyGeminiStreamEvent\(state, event\)/);
assert.match(source, /async function postGeminiInteractionStream\(requestBody, apiKey\)/);
assert.match(source, /type: "mcp_server"/);
assert.match(source, /name: server\.id/);
assert.match(source, /url: server\.url/);
assert.match(source, /function supportsGeminiToolRetrieval\(model\)/);
assert.match(source, /function requiresSynchronousGeminiInteraction\(model\)/);
assert.match(source, /gemini\[-_\.\]\?3\[._-\]\?5\[-_\.\]flash\[-_\.\]lite/);
assert.match(source, /async function postGeminiInteractionSync\(requestBody, apiKey\)/);
assert.match(source, /stream: false/);
assert.match(source, /return \/gemini\[-_\.\]\?4\//);
assert.match(source, /type: "tool_search"/);
assert.match(source, /function getGeminiGenerationConfig\(model\)/);
assert.match(source, /requestBody\.generation_config = generationConfig/);

assert.match(source, /defer_loading: true/);
assert.match(
  source,
  /function getGeminiTools\(selectedServerIds, useToolRetrieval, model\)[\s\S]*?mode: "auto",[\s\S]*?server\.id === "internet_archive" && isGeminiFlashLite\(model\)[\s\S]*?name === "ia_search_items" \|\| name === "ia_get_item" \|\| name === "ia_get_text"[\s\S]*?server\.tools\.slice\(\)[\s\S]*?if \(!useToolRetrieval\) return serverTools/
);
assert.match(
  source,
  /supportsGeminiToolRetrieval\(settings\.model\),\s*settings\.model\s*\)/
);
assert.match(source, /environment: "remote"/);
assert.doesNotMatch(source, /\n\s*store\s*:\s*false,/);
assert.match(source, /function callGeminiResearch[\s\S]*?requiresSynchronousGeminiInteraction\(settings\.model\)[\s\S]*?postGeminiInteractionSync\(requestBody, settings\.key\)[\s\S]*?postGeminiInteractionStream\(requestBody, settings\.key\)/);
assert.match(source, /function callGroqResearch[\s\S]*?postCloudJson\(/);

assert.match(source, /function getGeminiInteraction\(payload\)/);
assert.match(source, /function getGeminiSteps\(payload\)/);
assert.match(source, /function describeGeminiResponse\(payload\)/);
assert.match(source, /interactionStatus = interaction\.status \|\| payload\.status/);
assert.match(source, /Gemini لم يُرجع إجابة نهائية\. \" \+ describeGeminiResponse\(payload\)/);

const helperStart = source.indexOf("  function getGeminiInteraction(payload) {");
const helperEnd = source.indexOf("  function validateResearchResult(", helperStart);
assert.ok(helperStart >= 0 && helperEnd > helperStart, "Gemini response helpers must be testable");
const helperSource = "function normalizeSelectedServerIds(serverIds) { return Array.isArray(serverIds) ? serverIds : []; }\n" +
  source.slice(helperStart, helperEnd) +
  "\nglobalThis.__geminiResponseHelpers = { getGeminiInteraction, getGeminiSteps, extractText, extractGeminiAnswer, describeGeminiResponse, parseGeminiSseFrame, createGeminiStreamState, applyGeminiStreamEvent, buildGeminiStreamPayload, extractGeminiToolCalls, isGeminiOverloadError, withGeminiOverloadRetry };";
const retryDelays = [];
const helperContext = {
  window: {
    setTimeout: function (callback, delay) {
      retryDelays.push(delay);
      callback();
      return retryDelays.length;
    }
  }
};
vm.runInNewContext(helperSource, helperContext);
const responseHelpers = helperContext.__geminiResponseHelpers;

const directInteraction = {
  status: "completed",
  steps: [{ type: "model_output", content: [{ type: "text", text: "الإجابة المباشرة" }] }]
};
assert.equal(responseHelpers.extractGeminiAnswer(directInteraction), "الإجابة المباشرة");
assert.equal(responseHelpers.extractGeminiAnswer({
  interaction: {
    status: "completed",
    steps: [{ type: "model_output", content: [{ type: "text", text: "الإجابة داخل interaction" }] }]
  }
}), "الإجابة داخل interaction");
assert.equal(responseHelpers.extractGeminiAnswer({
  interaction: { status: "completed", outputText: "نص الإخراج بصيغة camelCase" }
}), "نص الإخراج بصيغة camelCase");

const noFinalOutput = {
  interaction: {
    status: "completed",
    steps: [
      { type: "mcp_server_tool_call", name: "search", id: "call_1" },
      { type: "mcp_server_tool_result", name: "search", call_id: "call_1", result: [{ type: "text", text: "نتيجة" }] }
    ]
  }
};
assert.equal(responseHelpers.extractGeminiAnswer(noFinalOutput), "");
const diagnostic = responseHelpers.describeGeminiResponse(noFinalOutput);
assert.match(diagnostic, /الحالة=completed/);
assert.match(diagnostic, /mcp_server_tool_call, mcp_server_tool_result/);

const parsedSse = responseHelpers.parseGeminiSseFrame(
  'id: event-7\r\nevent: step.start\r\ndata: {"event_type":"step.start","index":0,"step":{"type":"model_output","content":[]}}\r\n\r\n'
);
assert.equal(parsedSse.event_type, "step.start");
assert.equal(parsedSse.event_id, "event-7");
assert.equal(parsedSse.index, 0);

const streamState = responseHelpers.createGeminiStreamState();
responseHelpers.applyGeminiStreamEvent(streamState, {
  event_type: "interaction.created",
  event_id: "evt-created",
  interaction: { id: "interaction-stream-1", status: "in_progress" }
});
responseHelpers.applyGeminiStreamEvent(streamState, {
  event_type: "step.start",
  index: 0,
  step: { type: "model_output", content: [] }
});
responseHelpers.applyGeminiStreamEvent(streamState, {
  event_type: "step.delta",
  index: 0,
  delta: { type: "text", text: "إجابة من التدفق" }
});
responseHelpers.applyGeminiStreamEvent(streamState, {
  event_type: "step.start",
  index: 1,
  step: {
    type: "mcp_server_tool_call",
    id: "call-stream-1",
    name: "search",
    server_name: "aljam3",
    arguments: { query: "الفقه" }
  }
});
responseHelpers.applyGeminiStreamEvent(streamState, {
  event_type: "step.start",
  index: 2,
  step: {
    type: "mcp_server_tool_result",
    call_id: "call-stream-1",
    name: "search",
    server_name: "aljam3",
    result: [{ type: "text", text: "نتيجة البحث" }]
  }
});
responseHelpers.applyGeminiStreamEvent(streamState, {
  event_type: "interaction.completed",
  event_id: "evt-completed",
  interaction: {
    id: "interaction-stream-1",
    status: "completed",
    steps: [{ type: "model_output", content: [] }]
  }
});
const streamedPayload = responseHelpers.buildGeminiStreamPayload(streamState);
assert.equal(streamedPayload.status, "completed");
assert.equal(responseHelpers.extractGeminiAnswer(streamedPayload), "إجابة من التدفق");
const streamedCalls = responseHelpers.extractGeminiToolCalls(streamedPayload, ["aljam3"]);
assert.equal(responseHelpers.extractGeminiToolCalls(streamedPayload, ["shamela"]).length, 0);
assert.equal(streamedCalls.length, 1);
assert.equal(streamedCalls[0].server, "aljam3");
assert.equal(streamedCalls[0].tool, "search");
assert.equal(streamState.lastEventId, "evt-completed");


assert.match(source, /https:\/\/aljam3\.com\/mcp/);
assert.match(source, /https:\/\/mcp\.shamela\.ws/);
assert.match(source, /https:\/\/internet-archive\.caseyjhand\.com\/mcp/);
assert.doesNotMatch(source, /mcp\.mcpbundles\.com|archive_metadata_search|archive_fulltext_search|archive_search_inside/);
[
  "search", "list_books", "get_book", "get_page",
  "list_authors", "list_categories", "list_libraries",
  "shamela_find", "shamela_find_scoped", "shamela_open", "shamela_open_many",
  "ia_search_items", "ia_get_item", "ia_get_text"
].forEach(function (tool) {
  assert.ok(source.includes('"' + tool + '"'), "Read-only MCP tool must be allowlisted: " + tool);
});

assert.match(source, /mcp_server_tool_call/);
assert.match(source, /mcp_server_tool_result/);
assert.match(source, /resultCallId !== callId/);
assert.match(source, /function validateResearchResult[\s\S]*?allowedServers\.length > 0[\s\S]*?toolCalls\.length === 0/);
assert.match(
  source,
  /const history = bridge\.getMessages\(chatId\)[\s\S]*?callCloudResearch\(history, settings, cloudServerIds, chatId\)/,
  "MCP must use the active ordinary chat history and call the cloud provider directly."
);
assert.doesNotMatch(
  source,
  /LOCAL_MCP_HOST_URL|127\.0\.0\.1:18081|callLocalResearch|fetchLocalHostJson|checkLocalHost|DuckAI المحلي|targetAddressSpace|RESEARCH_ENGINE_KEY|loadResearchEngine|saveResearchEngine/,
  "MCP research must not keep a local host route, runtime selector or local fallback."
);
assert.match(source, /function shouldRouteToSources\(\)/);
assert.match(source, /getSelectedServerIds\(state\.sourceTokens\)/);
assert.match(source, /if \(!shouldRouteToSources\(\)\) return;/);
assert.doesNotMatch(source, /loadSelectedServerIds|saveSelectedServerIds|SELECTED_SERVERS_KEY/);

const mentionStart = source.indexOf("  function getMentionContext(value, cursorPosition) {");
const mentionEnd = source.indexOf("  function getCloudProviderStatus(settings) {", mentionStart);
assert.ok(mentionStart >= 0 && mentionEnd > mentionStart, "Composer selection helpers must be testable");
const mentionContext = {};
vm.runInNewContext(
  `function normalizeSelectedServerIds(ids) { return Array.isArray(ids) ? Array.from(new Set(ids)).filter(function (id) { return id === 'aljam3' || id === 'shamela' || id === 'internet_archive' || id === 'shamela_direct'; }) : []; }
${source.slice(mentionStart, mentionEnd)}
globalThis.__mentionHelpers = { getMentionContext, updateSourceTokenRanges, getSelectedServerIds, stripSelectedSourceLabels };`,
  mentionContext
);
const mentions = mentionContext.__mentionHelpers;
const mentionContextAtCursor = mentions.getMentionContext("ابحث في @الجام", "ابحث في @الجام".length);
assert.equal(mentionContextAtCursor.query, "الجام");
assert.equal(mentions.getMentionContext("ابحث @الجامع ", "ابحث @الجامع ".length), null);

// Selection metadata, not the visible word, activates a source.
assert.deepEqual(Array.from(mentions.getSelectedServerIds([])), []);
const bareWord = "الجامع ما حكم المسألة؟";
assert.deepEqual(Array.from(mentions.getSelectedServerIds([])), []);
const sourceToken = { id: "aljam3", label: "الجامع", start: 0, end: "الجامع".length };
assert.deepEqual(Array.from(mentions.getSelectedServerIds([sourceToken])), ["aljam3"]);
assert.equal(mentions.stripSelectedSourceLabels(bareWord, [sourceToken]), "ما حكم المسألة؟");

// Edits after a selected label preserve the selection.
const editedQuestion = "الجامع أبحث في المسألة";
const preserved = mentions.updateSourceTokenRanges(
  "الجامع ابحث في المسألة",
  editedQuestion,
  [sourceToken]
);
assert.equal(preserved.length, 1);
assert.equal(preserved[0].start, 0);
assert.equal(preserved[0].end, "الجامع".length);

// Inserting text before the selected label shifts its metadata.
const shifted = mentions.updateSourceTokenRanges(
  "الجامع ابحث",
  "سؤال: الجامع ابحث",
  [sourceToken]
);
assert.equal(shifted.length, 1);
assert.equal(shifted[0].start, "سؤال: ".length);

// Deleting or editing the selected label cancels its activation.
const deleted = mentions.updateSourceTokenRanges("الجامع ابحث", "ابحث", [sourceToken]);
assert.equal(deleted.length, 0);
const altered = mentions.updateSourceTokenRanges("الجامع ابحث", "الجامعX ابحث", [sourceToken]);
assert.equal(altered.length, 0);

const mcpConfigStart = source.indexOf("  const MCP_SERVERS = Object.freeze([");
const mcpToolsEnd = source.indexOf("\n  async function postCloudJson", mcpConfigStart);
assert.ok(mcpConfigStart >= 0 && mcpToolsEnd > mcpConfigStart, "MCP selection helpers must be testable");
const selectionHelperSource = [
  source.slice(mcpConfigStart, mcpToolsEnd),
  'globalThis.__mcpSelectionHelpers = { normalizeSelectedServerIds, getSelectedMcpServers, getGroqTools, getGeminiTools };'
].join("\n");
const selectionContext = {};
vm.runInNewContext(selectionHelperSource, selectionContext);
const selectionHelpers = selectionContext.__mcpSelectionHelpers;
assert.equal(JSON.stringify(selectionHelpers.normalizeSelectedServerIds(["shamela", "unknown", "shamela"])), JSON.stringify(["shamela"]));
assert.equal(JSON.stringify(selectionHelpers.normalizeSelectedServerIds(["internet_archive", "unknown"])), JSON.stringify(["internet_archive"]));
const internetArchiveGroqTool = selectionHelpers.getGroqTools(["internet_archive"])[0];
assert.equal(internetArchiveGroqTool.server_url, "https://internet-archive.caseyjhand.com/mcp");
assert.deepEqual(Array.from(internetArchiveGroqTool.allowed_tools), [
  "ia_search_items", "ia_get_item", "ia_get_text"
]);
const defaultGeminiTool = selectionHelpers.getGeminiTools(["shamela"])[0];
assert.equal(defaultGeminiTool.allowed_tools[0].mode, "auto",
  "Gemini retains automatic tool choice for the selected MCP server.");
const internetArchiveGeminiTool = selectionHelpers.getGeminiTools(["internet_archive"])[0];
const flashLiteArchiveGeminiTool = selectionHelpers.getGeminiTools(
  ["internet_archive"], false, "gemini-3.5-flash-lite"
)[0];
assert.deepEqual(Array.from(flashLiteArchiveGeminiTool.allowed_tools[0].tools), [
  "ia_search_items", "ia_get_item", "ia_get_text"
]);
const fullArchiveGeminiTool = selectionHelpers.getGeminiTools(
  ["internet_archive"], false, "gemini-3.6-flash"
)[0];
assert.deepEqual(Array.from(fullArchiveGeminiTool.allowed_tools[0].tools), [
  "ia_search_items", "ia_get_item", "ia_get_text"
]);
assert.equal(internetArchiveGeminiTool.url, "https://internet-archive.caseyjhand.com/mcp");
assert.equal(internetArchiveGeminiTool.name, "internet_archive");
assert.deepEqual(
  Object.assign({}, internetArchiveGeminiTool.headers),
  { Origin: "http://localhost" },
  "Gemini must send a loopback Origin to the public no-auth server because its default origin guard is loopback-only."
);

assert.equal(JSON.stringify(selectionHelpers.getGroqTools(["aljam3"]).map(function (tool) { return tool.server_label; })), JSON.stringify(["aljam3"]));
assert.equal(JSON.stringify(selectionHelpers.getGeminiTools(["shamela"]).map(function (tool) { return tool.name; })), JSON.stringify(["shamela"]));
assert.equal(JSON.stringify(selectionHelpers.getGroqTools(["aljam3", "shamela"]).map(function (tool) { return tool.server_label; })), JSON.stringify(["aljam3", "shamela"]));
assert.deepEqual(Array.from(selectionHelpers.normalizeSelectedServerIds(["shamela_direct","unknown"])), []);


const buildStart = source.indexOf("  function buildResearchInput(messages, selectedServerIds, model, archiveFtsResults) {");
const buildEnd = source.indexOf("  function getGroqTools(selectedServerIds) {", buildStart);
assert.ok(buildStart >= 0 && buildEnd > buildStart, "Research prompt builder must be testable");
const buildContextSource = [
  "const MAX_RESEARCH_HISTORY_CHARS = 10000;",
  "const MAX_RESEARCH_HISTORY_MESSAGES = 8;",
  "function getSelectedMcpServers(ids) { return (ids || []).map(function (id) { return { id: id, label: id === 'internet_archive' ? 'أرشيف الإنترنت' : id }; }); }",
  source.slice(source.indexOf("  function isGeminiFlashLite(model) {"), source.indexOf("\n  function requiresSynchronousGeminiInteraction", source.indexOf("  function isGeminiFlashLite(model) {"))),
  source.slice(buildStart, buildEnd),
  "globalThis.__buildResearchInput = buildResearchInput;"
].join("\n");
const buildContext = {};
vm.runInNewContext(buildContextSource, buildContext);
const buildResearchInput = buildContext.__buildResearchInput;

const boundedPrompt = buildResearchInput([
  { role: "user", text: "نص قديم ينبغي استبعاده ".repeat(12000) },
  { role: "assistant", text: "ملخص حديث محفوظ للسياق." },
  { role: "user", text: "السؤال الحالي عن الموافقات للشاطبي." }
], ["internet_archive"]);
const boundedHistory = boundedPrompt.slice(boundedPrompt.indexOf("سجل المحادثة:\n") + "سجل المحادثة:\n".length);
assert.ok(boundedHistory.length <= 10200, "Research history must stay below its character budget.");
assert.ok(boundedHistory.includes("السؤال الحالي عن الموافقات للشاطبي."), "The current question must always be preserved.");
assert.ok(boundedHistory.includes("ملخص حديث محفوظ للسياق."), "Recent context must be preserved before older context.");
const olderHistoryOccurrences = boundedHistory.split("نص قديم ينبغي استبعاده").length - 1;
assert.ok(olderHistoryOccurrences > 0 && olderHistoryOccurrences < 120,
  "Older context may be retained only as a bounded excerpt, never as the full oversized message.");
assert.match(boundedHistory, /حُذف جزء من سجل المحادثة الأقدم/);

const manyRecentMessages = Array.from({ length: 12 }, function (_, index) {
  return { role: index % 2 ? "assistant" : "user", text: "رسالة محادثة رقم " + index };
});
const cappedRecentPrompt = buildResearchInput(manyRecentMessages, ["internet_archive"]);
const cappedRecentHistory = cappedRecentPrompt.slice(
  cappedRecentPrompt.indexOf("سجل المحادثة:\n") + "سجل المحادثة:\n".length
);
assert.ok(cappedRecentHistory.includes("رسالة محادثة رقم 11"), "The newest message must remain in context.");
assert.ok(cappedRecentHistory.includes("رسالة محادثة رقم 4"), "The last eight messages should remain available.");
assert.ok(!cappedRecentHistory.includes("رسالة محادثة رقم 3"), "Messages older than the recent-message window must be omitted.");
assert.match(cappedRecentHistory, /حُذف جزء من سجل المحادثة الأقدم/);
assert.match(source, /MAX_RESEARCH_HISTORY_CHARS = 10000/);
assert.match(source, /MAX_RESEARCH_HISTORY_MESSAGES = 8/);
assert.match(source, /max_chars لا يتجاوز 6000 حرف/);
assert.match(source, /max_files لا يتجاوز 10/);
assert.doesNotMatch(source, /"ia_find_snapshots"|"ia_get_snapshot"/);



const veryLongLatestQuestion = "بداية السؤال الحالي " + "محتوى طويل ".repeat(12000) + "النهاية المميزة للسؤال";
const truncatedLatestPrompt = buildResearchInput([
  { role: "user", text: veryLongLatestQuestion }
], ["internet_archive"]);
const truncatedLatestHistory = truncatedLatestPrompt.slice(
  truncatedLatestPrompt.indexOf("سجل المحادثة:\n") + "سجل المحادثة:\n".length
);
assert.ok(truncatedLatestHistory.length <= 10200, "A single oversized latest message must also be bounded.");
assert.ok(truncatedLatestHistory.includes("بداية السؤال الحالي"), "Truncation must retain the start of the current question.");
assert.ok(truncatedLatestHistory.includes("النهاية المميزة للسؤال"), "Truncation must retain the end of the current question.");
assert.match(truncatedLatestHistory, /اختُصر طول الرسالة لتناسب حد سياق Gemini/);
assert.match(truncatedLatestHistory, /حُذف جزء من سجل المحادثة الأقدم/);

const shortPrompt = buildResearchInput([
  { role: "user", text: "سؤال حديث" },
  { role: "assistant", text: "جواب حديث" }
], ["internet_archive"]);
assert.match(shortPrompt, /سجل المحادثة:\nالباحث: سؤال حديث\n\nالمساعد: جواب حديث/);
assert.doesNotMatch(shortPrompt, /حُذف جزء من سجل المحادثة الأقدم/);
const aljam3OnlyPrompt = buildResearchInput([
  { role: "user", text: "ابحث في الجامع عن المسألة." }
], ["aljam3"]);
assert.doesNotMatch(aljam3OnlyPrompt, /ia_search_items|ia_get_item|ia_get_text/,
  "Archive-specific instructions must not be sent when the user did not select the Archive.");
const archivePrompt = buildResearchInput([
  { role: "user", text: "ابحث في أرشيف الإنترنت عن الكتاب." }
], ["internet_archive"]);
assert.match(archivePrompt, /ia_search_items/);
const flashLiteArchivePrompt = buildResearchInput([
  { role: "user", text: "ابحث في أرشيف الإنترنت عن الكتاب." }
], ["internet_archive"], "gemini-3.5-flash-lite");
assert.match(flashLiteArchivePrompt, /ia_search_items/);
assert.match(flashLiteArchivePrompt, /ia_get_text/);
assert.match(flashLiteArchivePrompt, /ia_get_item/);
const fullArchivePrompt = buildResearchInput([
  { role: "user", text: "ابحث في أرشيف الإنترنت عن الكتاب." }
], ["internet_archive"], "gemini-3.6-flash");
assert.match(fullArchivePrompt, /ia_get_item/);


const thinkingConfigStart = source.indexOf("  function getGeminiGenerationConfig(model) {");
const thinkingConfigEnd = source.indexOf("\n  function getGeminiTools(", thinkingConfigStart);
assert.ok(thinkingConfigStart >= 0 && thinkingConfigEnd > thinkingConfigStart,
  "Gemini model-specific thinking configuration must be testable");
const thinkingConfigContext = {};
vm.runInNewContext(
  source.slice(thinkingConfigStart, thinkingConfigEnd) +
    "\nglobalThis.__getGeminiGenerationConfig = getGeminiGenerationConfig;",
  thinkingConfigContext
);
assert.deepEqual(
  Object.assign({}, thinkingConfigContext.__getGeminiGenerationConfig("gemini-3.5-flash-lite")),
  { thinking_level: "medium" }
);
assert.equal(thinkingConfigContext.__getGeminiGenerationConfig("gemini-3.6-flash").thinking_level, "high");
assert.equal(thinkingConfigContext.__getGeminiGenerationConfig("gemini-3.5-flash").thinking_level, "high");

assert.equal(
  responseHelpers.isGeminiOverloadError(new Error("service_unavailable: high demand")),
  true
);
assert.equal(
  responseHelpers.isGeminiOverloadError(new Error("Gemini POST أعاد HTTP 503: unavailable")),
  true
);
assert.equal(responseHelpers.isGeminiOverloadError(new Error("429 RESOURCE_EXHAUSTED")), false);

(async function testGeminiOverloadRetryPolicy() {
  const delays = [];
  const retryNotices = [];
  let attempts = 0;
  const recovered = await responseHelpers.withGeminiOverloadRetry(
    async function () {
      attempts += 1;
      if (attempts <= 4) throw new Error("service_unavailable: high demand");
      return "recovered";
    },
    function (retryNumber, delayMs) {
      retryNotices.push([retryNumber, delayMs]);
    }
  );
  assert.equal(recovered, "recovered", "a transient Gemini outage must recover without resubmitting the chat message");
  assert.equal(attempts, 5, "four bounded retries must be made after the initial attempt");
  assert.deepEqual(retryNotices, [[1, 3000], [2, 7000], [3, 15000], [4, 30000]]);
  assert.deepEqual(retryDelays, [3000, 7000, 15000, 30000], "the retry timer must use the intended exponential backoff delays");

  let authAttempts = 0;
  await assert.rejects(
    responseHelpers.withGeminiOverloadRetry(async function () {
      authAttempts += 1;
      throw new Error("HTTP 401: unauthenticated");
    }),
    /401/
  );
  assert.equal(authAttempts, 1, "authentication failures must not be retried");

  let exhaustedAttempts = 0;
  await assert.rejects(
    responseHelpers.withGeminiOverloadRetry(async function () {
      exhaustedAttempts += 1;
      throw new Error("service_unavailable: high demand");
    }),
    /service_unavailable/
  );
  assert.equal(exhaustedAttempts, 5, "persistent capacity failures must stop after four retries");

  console.log("Cloud MCP provider routing and Gemini overload retry tests passed.");
})().catch(function (error) {
  console.error(error);
  process.exitCode = 1;
});

// Gemini review must reuse the official interaction and preserve the original evidence.
assert.match(source, /previous_interaction_id: interaction\.id/);
assert.match(source, /toolCalls = toolCalls\.concat\(extractGeminiToolCalls\(reviewed, selectedServerIds\)\)/);
assert.match(source, /evidence: results\.find/);
assert.match(source, /تعذر استكمال مراجعة الأدلة/);

assert.match(source, /geminiSessions\.get\(chatId\)/);
assert.match(source, /requestBody\.previous_interaction_id = session\.id/);
assert.match(source, /session\.scope === scope/);
assert.match(source, /session\.historyLength \+ 2 === messages\.length/);

const fullGeminiPrompt = buildResearchInput([{role:"user",text:veryLongLatestQuestion}], ["shamela"], "gemini-3.5-flash");
assert.ok(fullGeminiPrompt.includes(veryLongLatestQuestion));
assert.equal(streamedCalls[0].arguments.query, "الفقه");
assert.equal(streamedCalls[0].evidence.result[0].text, "نتيجة البحث");
