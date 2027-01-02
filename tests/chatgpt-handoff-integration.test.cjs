"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");

const root = path.resolve(__dirname, "..");
const read = file => fs.readFileSync(path.join(root, file), "utf8");
const manifest = JSON.parse(read("chatgpt-cloud-connector/extension/manifest.json"));
const contentScript = read("chatgpt-cloud-connector/extension/content.js");
const background = read("chatgpt-cloud-connector/extension/background.js");
const bridge = read("src/taskpane/chatgpt-word-bridge.js");
const routing = read("src/taskpane/mcp-research-assistant.js");
const worker = read("chatgpt-cloud-connector/cloudflare/chatgpt-handoff-worker.js");
const workerSchema = read("chatgpt-cloud-connector/cloudflare/schema.sql");
const webpack = read("webpack.config.js");
const readme = read("chatgpt-cloud-connector/README-AR.md");
const taskpane = read("src/taskpane/taskpane.js");
const revision = read("src/taskpane/document-revision.js");
const workspace = read("src/taskpane/chatgpt-word-workspace.js");
const wordTools = read("src/taskpane/chatgpt-word-tools.js");


const has = (source, fragment) => assert.ok(
  source.includes(fragment),
  "Expected source to include: " + fragment
);
const lacks = (source, fragment) => assert.ok(
  !source.includes(fragment),
  "Expected source not to include: " + fragment
);

assert.deepEqual(manifest.content_scripts[0].matches, [
  "https://chatgpt.com/*",
  "https://chat.openai.com/*"
]);
assert.equal(manifest.version, "0.4.19");
assert.ok(manifest.permissions.includes("alarms"));
assert.ok(!manifest.permissions.includes("debugger"));
assert.ok(!manifest.permissions.includes("clipboardWrite"));
has(background, 'periodInMinutes: 0.5');
has(background, 'autoDiscardable: false');
has(background, "CHATGPT_HANDOFF_BACKGROUND_WAKE");
has(contentScript, "CHATGPT_HANDOFF_BACKGROUND_WAKE");
has(contentScript, "backgroundChecks.add(check)");
lacks(background, "chrome.windows.update(");
lacks(background, "active: true");
lacks(contentScript, 'document.execCommand("selectAll"');
has(contentScript, "TURN_SELECTOR");
has(contentScript, "FALLBACK_MESSAGE_SELECTORS");
has(contentScript, "getCaptureSelectorCounts");
has(contentScript, "latestNewAssistantAnswer(snapshot, expectedPrompt)");
has(contentScript, "normalizedText === normalizedPrompt");
has(contentScript, ".replace(/\\s+/g, \" \").trim()");
has(contentScript, "conversationTurns: count(TURN_SELECTOR)");
has(contentScript, "attachment || prompt.length > 20000 ? 900000 : RESPONSE_TIMEOUT_MS");
has(contentScript, "waitForAssistantResponse(");
has(contentScript, "اختبار التقاط الرد");
has(contentScript, "runCaptureDiagnostic");
has(contentScript, "latestNewAssistantAnswer");
has(contentScript, "CHATGPT_HANDOFF_DIAGNOSTIC");
has(contentScript, "طول الإجابة المرتبطة بآخر سؤال");
has(background, "CHATGPT_HANDOFF_DIAGNOSTIC");
has(background, 'relay("/v1/status"');
has(contentScript, "latestSubmittedUser");
has(contentScript, "data-message-author-role=\"user\"");
has(contentScript, "انتهى التوليد؛ أتحقق الآن من اكتمال الإجابة النهائية");
has(contentScript, "requiredQuietMs = completionQuietMs(");
has(contentScript, "لم تظهر علامة اكتمال مستقرة بعد انتهاء التوليد");

has(manifest.background.service_worker, "background.js");
assert.ok(manifest.host_permissions.includes("http://127.0.0.1/*"));
assert.equal(manifest.optional_host_permissions, undefined);

has(routing, 'id: "chatgpt_handoff"');
has(routing, "window.ChatGPTWordTools");
has(routing, "wordTools.assist(question");
has(wordTools, 'name: "prepare_document_revision"');
has(wordTools, 'prepare_text_revision: "prepare_document_revision"');
has(wordTools, 'prepare_structure_revision: "prepare_document_revision"');
has(wordTools, 'prepare_combined_revision: "prepare_document_revision"');
has(wordTools, "function parseAgentResponse(value)");
has(wordTools, "MAX_TOOL_STEPS");
has(wordTools, "documentRevision: null");
has(workspace, 'const ENGINE = "chatgpt-word-workspace-v1"');
has(workspace, "async function capture(options)");
has(workspace, "function validatePlan(value, captured)");
has(workspace, "async function prepareRevision(instruction, captured, options)");
has(workspace, "async function applyRevision(revision)");
lacks(workspace, "DocumentRevision");
lacks(workspace, "DocumentRevisionPreflight");
lacks(workspace, "ChatGPTWordEditor");
lacks(routing, "revisionEngine.isStructuralRequest(question)");
lacks(routing, "revisionEngine.isRequest(question)");
has(routing, "documentRevision: chatgptOutcome.value && chatgptOutcome.value.documentRevision");
has(taskpane, "documentRevision: details.documentRevision");
has(webpack, "chatgpt-word-workspace.js");
lacks(webpack, "chatgpt-word-editor.js");
lacks(bridge, "استخدم تلقائيًا التطبيقات المتصلة بهذا الحساب");
lacks(bridge, "const routedPrompt");
has(bridge, 'body: JSON.stringify({ prompt: text, wordChatId, attachment, readinessId })');
lacks(bridge, 'MAX_PROMPT_CHARS');
has(revision, "أضف|اضف|إضافة|أدرج|احذف|حذف|استبدل|استبدال");
has(revision, "function isStructuralRequest(value)");
has(revision, "function applyStructure(revision)");
lacks(routing, "structural: isStructuralRequest");
has(workspace, "paragraphId");
has(workspace, "newParagraphId");
has(workspace, "deletedParagraphIds");
has(wordTools, "prepare_text_revision");
has(wordTools, "prepare_structure_revision");
lacks(wordTools, 'name: "apply_revision"');
lacks(wordTools, "ChatGPTWordEditor");
lacks(wordTools, "DocumentRevision.");
has(taskpane, "معاينة ترتيب الفقرات");
lacks(revision, 'fileName: "word-document-paragraphs.txt"');
has(revision, "usesInlineStructureData: true");
lacks(revision, "capture.paragraphs.length > 220");
lacks(revision, "totalCharacters > 42000");
lacks(workspace, "attachment: request.attachment || null");
has(bridge, "settings.attachment");
has(bridge, "attachment = { fileName, mimeType, content }");
has(worker, "chatgpt_handoff_attachment_meta");
has(worker, "chatgpt_handoff_attachment_chunks");
has(workerSchema, "chatgpt_handoff_attachment_meta");
has(workerSchema, "chatgpt_handoff_attachment_chunks");
has(worker, "deleteJobAttachment(env.DB, resultMatch[1])");
has(worker, "deleteJobAttachment(env.DB, failMatch[1])");
has(worker, "splitAttachmentContent(attachment.content, 12000)");
has(worker, "attachmentChunkMatch[2]");
has(background, "CHATGPT_HANDOFF_ATTACHMENT_CHUNK");
has(background, '/attachment/" + chunkIndex');
has(contentScript, "downloadTextAttachment(job)");
has(contentScript, "attachTextFile(composer, attachment)");

has(contentScript, "'#composer-submit-button'");
has(contentScript, "attachedFileReady(composer, attachment.fileName)");
// Exercise the live-DOM predicates in isolation with a re-rendered composer,
// a compact filename card and unrelated busy controls.
{
  const vm = require("node:vm");
  const source = contentScript.slice(contentScript.indexOf("  function findAttachedTextFile("),
    contentScript.indexOf("  async function attachTextFile("));
  const filename = "word-document-context-c98398ddcbda90c8aa6c2945.txt";
  let current, nodes, progress = false, enabled = true;
  const form = {
    querySelectorAll(selector) {
      return selector.includes("progressbar") ? [] : nodes;
    },
    querySelector() { return null; },
    matches() { return false; },
    parentElement: null
  };
  current = {
    closest(selector) { return selector === "form" ? form : null; },
    contains() { return false; },
    isConnected: true
  };
  const makeCard = label => ({
    innerText: label, textContent: label, parentElement: null,
    getAttribute(name) { return name === "aria-label" ? null : null; },
    contains() { return false; },
    closest(selector) { return selector.includes("data-message-author-role") ? null : this; },
    matches() { return false; },
    querySelectorAll(selector) {
      return progress && selector.includes("progressbar") ? [{}] : [];
    }
  });
  const unrelated = makeCard("Add files");
  const stale = { isConnected: false, closest() { throw Error("Detached composer"); } };
  const context = {
    document: { body: {}, documentElement: {} },
    findComposer: () => current, isVisible: () => true,
    findSendButton: () => enabled ? {} : null
  };
  vm.runInNewContext(source + "\nthis.ready = attachedFileReady;", context);
  nodes = [unrelated];
  assert.equal(context.ready(stale, filename), false);
  nodes.push(makeCard("...8aa6c2945.txt"));
  assert.equal(context.ready(stale, filename), true);
  progress = true;
  assert.equal(context.ready(stale, filename), false);
  progress = false;
  enabled = false;
  assert.equal(context.ready(stale, filename), false);
  enabled = true;
  nodes = [makeCard("...deadbeef.txt")];
  assert.equal(context.ready(stale, filename), false);
  nodes = [makeCard(filename)];
  assert.equal(context.ready(stale, filename), true);
}

has(contentScript, "confirmedSubmission(before, composer, expectedReplyPrompt)");
has(contentScript, 'navigator.locks.request("researchtools-chatgpt-handoff"');
has(contentScript, "reportProgress.stop()");
has(background, 'acknowledgedWrite(jobId, "result"');
has(background, 'acknowledgedWrite(jobId, "ready"');
has(bridge, 'state: "reconnecting"');
has(wordTools, "prepareRevisionFromAnswer");
has(routing, "onProgress: onChatGPTProgress");

{
  const vm = require("node:vm");
  const source = contentScript.slice(contentScript.indexOf("  function normalizedMessage("),
    contentScript.indexOf("  function isGenerating("));
  const makeNode = (role, id, text) => ({
    innerText: text, textContent: text,
    matches() { return false; },
    closest() { return null; },
    querySelectorAll() { return this.hasBody === false ? [] : [{innerText: text, textContent: text}]; },
    getAttribute(name) { return name === "data-message-author-role" ? role :
      name === "data-message-id" ? id : null; }
  });
  const oldUser = makeNode("user", "old-id", "أعد صياغة المستند.");
  const oldReply = makeNode("assistant", "old-reply", "إجابة قديمة");
  let messages = [oldUser, oldReply];
  const snapshot = {
    users: new Set([oldUser]), userIds: new Set(["old-id"]), userCount: 1,
    nodes: new Set([oldReply]), textByNode: new Map([[oldReply, oldReply.innerText]])
  };
  const ctx = {
    document: {
      querySelectorAll(selector) {
        return selector.includes('="user"') ? messages.filter(n => n.getAttribute("data-message-author-role") === "user") : messages;
      }
    },
    TURN_SELECTOR: '[data-testid^="conversation-turn-"]',
    hasReasoningUiMarker: () => false,
    isVisible: () => true,
    readAssistantText: node => node.innerText,
    assistantNodes: () => messages.filter(n => n.getAttribute("data-message-author-role") === "assistant")
  };
  vm.runInNewContext(source + "\nthis.find = latestNewAssistantAnswer; this.submitted = submittedUser; this.quiet = completionQuietMs;", ctx);
  assert.equal(ctx.quiet(true, false, false), 5000);
  assert.equal(ctx.quiet(false, true, true), 30000);
  assert.equal(ctx.quiet(false, false, true), Infinity);
  assert.equal(ctx.quiet(false, true, false), Infinity);
  assert.equal(ctx.submitted(snapshot, oldUser.innerText), null);
  messages = [makeNode("user", "old-id", oldUser.innerText), oldReply];
  assert.equal(ctx.submitted(snapshot, oldUser.innerText), null);
  const newUser = makeNode("user", "new-id", oldUser.innerText);
  messages.push(newUser);
  assert.equal(ctx.find(snapshot, oldUser.innerText), null);
  const newReply = makeNode("assistant", "new-reply", "الإجابة الصحيحة");
  const intermediate = makeNode("assistant", "progress", "استرجعت مخطوطات");
  intermediate.hasBody = false;
  messages.push(intermediate);
  assert.equal(ctx.find(snapshot, oldUser.innerText), null, "Progress without answer content must not be captured");
  messages.push(newReply);
  assert.equal(ctx.find(snapshot, oldUser.innerText).text, "الإجابة الصحيحة");
  messages.push(makeNode("user", "unrelated", "سؤال آخر"), makeNode("assistant", "unrelated-reply", "إجابة أخرى"));
  assert.equal(ctx.find(snapshot, oldUser.innerText), null);
}

has(contentScript, "input.files = transfer.files");

{
  // Exercise input discovery with text wildcard, hidden controls, ambiguous
  // inputs, and a live composer after a UI rerender.
  const vm = require("node:vm");
  const source = contentScript.slice(contentScript.indexOf("  function acceptsTextFile("),
    contentScript.indexOf("  // React may replace the editor"));
  const fileInput = (accept, id, scoped = false, disabled = false) => ({
    id, scoped, disabled, isConnected: true, name: "",
    getAttribute: name => name === "accept" ? accept : null,
    closest: () => null
  });
  const image = fileInput("image/*", "upload-image");
  const wildcard = fileInput("image/*, text/*, .pdf", "upload-files", true);
  const generic = fileInput("", "avatar-upload");
  const disabled = fileInput(".txt", "disabled", true, true);
  let inputs = [image, wildcard, generic, disabled];
  let pasted = null;
  const form = { contains: input => input.scoped, querySelectorAll: () => [] };
  const editor = { closest: () => form, focus() {}, dispatchEvent(event) { pasted = event; } };
  const context = {
    document: { querySelectorAll: () => inputs },
    findComposer: () => editor, isVisible: () => true,
    waitForCondition: async predicate => Boolean(predicate()),
    ClipboardEvent: class { constructor(type, options) { this.type = type; Object.assign(this, options); } }
  };
  vm.runInNewContext(source + "\nthis.find = findTextFileInput; this.paste = pasteFileIntoComposer;", context);
  assert.equal(context.find(editor), wildcard);
  inputs = [image, generic, disabled];
  assert.equal(context.find(editor), null);
  inputs = [fileInput("text/plain", "one", true), fileInput(".txt", "two", true)];
  assert.equal(context.find(editor), null, "Do not select an ambiguous upload input");
  inputs = [fileInput("*/*", "upload-files"), image];
  assert.equal(context.find(editor), inputs[0]);
  const transfer = { files: [{ name: "word-document.txt" }] };
  context.paste(editor, transfer);
  assert.equal(pasted.type, "paste");
  assert.equal(pasted.clipboardData, transfer);
  assert.throws(() => context.paste(editor, { files: [] }), /لم يسمح المتصفح/);
}
has(contentScript, "pasteFileIntoComposer(composer, transfer)");
has(contentScript, "input.files[0].name === file.name");

has(readme, "22,000 كلمة لكل رسالة");


has(routing, "### إجابة ChatGPT");
has(routing, "ينتظر عودة الإجابة إلى أدوات الباحث");
has(webpack, "chatgpt-word-bridge.js");

has(bridge, "CHATGPT_HANDOFF_RELAY_TOKEN_V2");
has(bridge, 'credentials: "omit"');
has(bridge, "/v1/jobs");
has(bridge, "const MAX_WAIT_MS = 960000");
has(bridge, "const CHATGPT_PROJECT_URL = \"https://chatgpt.com/g/g-p-6b11965f8ef08191b04fd62fae494acb/project\"");
has(bridge, "const readinessId = await verifyLiveSession(wordChatId, onProgress);");
has(bridge, 'request("/v1/readiness"');
has(background, 'relay("/v1/next?readiness=1"');
has(background, 'relay("/v1/readiness/confirm"');
has(worker, "chatgpt_handoff_readiness");
has(workerSchema, "chatgpt_handoff_readiness");
has(worker, "consumed_at=0");
has(worker, "QUEUED_JOB_TTL_MS");
has(bridge, "CHATGPT_SESSION_NOT_READY");
has(bridge, "لم أرسل السؤال ولم أضعه في قائمة الانتظار");
has(bridge, 'target="_blank" rel="noopener noreferrer"');
const preparePromptStart = bridge.indexOf("async function preparePrompt");
const sessionCheckBlock = bridge.slice(
  preparePromptStart,
  bridge.indexOf("const started = Date.now()", preparePromptStart)
);
assert.ok(
  sessionCheckBlock.indexOf("await verifyLiveSession(wordChatId, onProgress)") >= 0 &&
    sessionCheckBlock.indexOf("await verifyLiveSession(wordChatId, onProgress)") < sessionCheckBlock.indexOf('await request("/v1/jobs"'),
  "A fresh ChatGPT readiness confirmation must precede relay job creation."
);
has(taskpane, "function formatAIMessage");
has(taskpane, "marked.parse(");
has(taskpane, 'msg.documentRevision.engine === "chatgpt-word-workspace-v1"');
has(taskpane, "window.ChatGPTWordWorkspace.applyRevision(msg.documentRevision)");
has(taskpane, "window.DocumentRevision.applyWorkspace(msg.documentRevision)");
has(bridge, 'if (state === "completed")');
has(bridge, "job.answer");
has(bridge, "onProgress");
has(bridge, "partialAnswer");
has(bridge, 'if (state === "failed")');
has(background, "CHATGPT_HANDOFF_PROGRESS");
has(background, "/progress");
has(contentScript, "createProgressReporter(jobId)");
has(contentScript, "CHATGPT_HANDOFF_PROGRESS");
has(contentScript, "reportProgress");
has(routing, "onChatGPTProgress");
has(routing, "chatgptPartialAnswer");
has(worker, "chatgpt_handoff_progress");
has(worker, "/progress");
has(worker, "partialAnswer, progress");

has(background, "CHATGPT_HANDOFF_NEXT");
has(background, "CHATGPT_HANDOFF_HEARTBEAT");
has(background, "CHATGPT_HANDOFF_FAIL");
has(background, "CHATGPT_HANDOFF_RESULT");
// The action-specific endpoint is now assembled by acknowledgedWrite.
// Exercise the actual runtime listener below rather than requiring a literal URL.
async function testResultAcknowledgement() {
  const vm = require("node:vm");
  const calls = [];
  let listener;
  let scenario = "lost-ack";
  let posts = 0;
  const answer = "الإجابة النهائية";
  const conversationUrl = "https://chatgpt.com/c/confirmed";
  const reply = (data, status = 200) => ({ ok: status < 400, status, json: async () => data });
  const sandbox = {
    chrome: {
      storage: { local: { get: async () => ({ relayUrl: "http://127.0.0.1:18083", relayToken: "test-token" }) } },
      runtime: { onMessage: { addListener: fn => { listener = fn; } } }
    },
    setTimeout: fn => { fn(); return 1; },
    fetch: async (url, init) => {
      const endpoint = new URL(url).pathname;
      calls.push({ endpoint, method: init.method, body: init.body ? JSON.parse(init.body) : null });
      if (init.method === "POST") {
        posts++;
        assert.equal(endpoint, "/v1/jobs/job-1/result");
        assert.deepEqual(JSON.parse(init.body), { answer, conversationUrl });
        if (posts === 1) throw Error("temporary network failure");
        return reply({ completed: true });
      }
      assert.equal(endpoint, "/v1/jobs/job-1");
      return reply(scenario === "retry" ? { state: "prompt_ready" } :
        { state: "completed", answer: scenario === "mismatch" ? "إجابة مختلفة" : answer, conversationUrl });
    }
  };
  vm.runInNewContext(background, sandbox);
  const send = () => new Promise(resolve => {
    assert.equal(listener({ type: "CHATGPT_HANDOFF_RESULT", jobId: "job-1", answer, conversationUrl }, {}, resolve), true);
  });
  const recovered = await send();
  assert.equal(recovered.ok, true);
  assert.equal(recovered.completed, true);
  assert.equal(posts, 1, "A stored answer must not be sent twice after losing its acknowledgement");
  assert.equal(calls.length, 2);
  scenario = "retry"; posts = 0; calls.length = 0;
  assert.equal((await send()).completed, true);
  assert.equal(posts, 2, "Retry only when the original result was not stored");
  scenario = "mismatch"; posts = 0; calls.length = 0;
  const refused = await send();
  assert.equal(refused.ok, false);
  assert.match(refused.error, /إجابة مختلفة/);
  assert.equal(posts, 1);
}

has(contentScript, "CHATGPT_HANDOFF_HEARTBEAT");
has(contentScript, "composerReady: Boolean(composer)");
has(contentScript, "await fillComposer(composer, prompt)");
has(contentScript, "function composerTextAttachmentLabels(composer)");
has(contentScript, "ChatGPT may convert a very long pasted text into its own .txt attachment");
has(worker, "const MAX_JOB_PROMPT_BYTES = 1990000");
has(worker, "new TextEncoder().encode(prompt).byteLength");
has(contentScript, "sendButton.click()");
has(contentScript, "prompt.length > 20000 ? 900000 : RESPONSE_TIMEOUT_MS");
has(contentScript, "waitForAssistantResponse(");
has(contentScript, 'function isGenerating(composer)');
has(contentScript, "const streamingSelectors = [");
has(contentScript, "const busySelectors = [");
has(contentScript, "A page-wide aria-busy flag can");
has(contentScript, "        45000");
const generationBlock = contentScript.slice(
  contentScript.indexOf("function isGenerating(composer)"),
  contentScript.indexOf("function waitForAssistantResponse")
);
lacks(generationBlock, `      '[aria-busy="true"]',`);
has(generationBlock, '[data-message-author-role="assistant"][aria-busy="true"]');
has(contentScript, 'composer.closest("form")');
has(contentScript, "const requiredQuietMs = completionQuietMs(");
has(contentScript, "لم تظهر علامة اكتمال مستقرة بعد انتهاء التوليد");
lacks(contentScript, "function isGenerating()");
has(contentScript, 'data-message-author-role="assistant"');
has(contentScript, "CHATGPT_HANDOFF_RESULT");
has(contentScript, "لم يُعثر على مربع كتابة صالح");
lacks(contentScript, "اضغط إرسال بنفسك");

has(worker, "/v1/heartbeat");
has(worker, "chatgpt_handoff_presence");
has(worker, "composer_ready");
has(worker, "/fail");
has(worker, "/result");
has(worker, "chatgpt_handoff_results");
has(worker, "state='completed'");
has(worker, "partialAnswer: answer");

has(readme, "ولا يرسل أي مقطع مرحلي من التفكير بوصفه إجابة");
has(readme, "محرك مساحة عمل مستقلًا خاصًا بمسار ChatGPT");
has(readme, "ولا يستدعي `DocumentRevision`");
has(readme, "لا يعيد الموصل إرسال سجل الأدوات مع كل طلب");
lacks(readme, "لا يقرأ إجابات ChatGPT أو يستخرجها آليًا");
lacks(readme, "انسخ الإجابة والصقها");

has(contentScript, "const BLOCK_TEXT_TAGS = new Set");
has(contentScript, "function normalizeCapturedText(value)");
has(contentScript, "function extractStructuredText(node)");
has(contentScript, 'if (tag === "BR") return "\\n";');
has(contentScript, 'if (tag === "LI") {');
has(contentScript, "normalizeCapturedText(extractStructuredText(clone))");
has(contentScript, 'usefulLinks.map(item => "- [" + (item.label || item.href) + "](" + item.href + ")").join("\\n")');

has(contentScript, "function inlineMarkup(value)");
has(contentScript, "function extractTableMarkdown(table)");
has(contentScript, 'if (/^H[1-6]$/.test(tag))');
has(contentScript, 'return value ? "**" + value + "**" : ""');
has(contentScript, 'return value ? "*" + value + "*" : ""');
has(contentScript, 'return value ? "~~" + value + "~~" : ""');
has(contentScript, 'return heading ? "\\n\\n" + "#".repeat(level) + " " + heading + "\\n\\n" : ""');
has(contentScript, 'Array(width).fill("---").join(" | ")');
has(contentScript, 'return label && label !== href ? "[" + label + "](<" + href + ">)" : href');

// Thinking-mode safety: only the visible public answer body is emitted while generating.
has(contentScript, "function hasReasoningUiMarker(node)");
has(contentScript, "generationObserved = true");
has(contentScript, "stableSince = 0");
has(contentScript, "Stream only visible answer content, never internal UI or JSON.");
has(contentScript, "hasReasoningUiMarker(node)) continue");
has(contentScript, "[data-testid*='reasoning' i]");
has(contentScript, "const requiredQuietMs = completionQuietMs(");

// Each Word chat is paired with one persistent ChatGPT conversation.
has(bridge, "settings.wordChatId");
has(bridge, "async function getSession(wordChatId)");
has(bridge, "conversationUrl: String(job.conversationUrl || \"\")");
has(worker, 'const sessionMatch = path.match(/^\\/v1\\/sessions\\/([^/]+)$/)');
has(worker, "conversationUrl: String(session && session.conversation_url || \"\")");
has(workspace, 'format: "researchtools-word-context-v1"');
has(workspace, "async function buildDocumentContext(captured)");
has(workspace, "function buildDocumentContextReference(context, delivery, replacesVersionId)");
has(wordTools, "WORD_CONTEXT_CACHE_KEY");
has(wordTools, "prepareContextDelivery");
has(wordTools, "confirmContextDelivery");
has(wordTools, "services.workspace.sendContextPrompt(");
has(workspace, "const MAX_PASTE_WORDS = 22000;");
has(workspace, "function textContextMessages(prompt, delivery)");
has(workspace, "context_part_received");
has(contentScript, 'clipboard.setData("text/plain", prompt)');
has(contentScript, 'insertion.mode === "native_text"');
has(wordTools, 'const delivery = reusable ? "reused"');

has(bridge, "تعذر تحديد محادثة Word المرتبطة بهذا السؤال");
has(bridge, "لم يؤكد العامل السحابي حفظ معرّف محادثة Word");
has(bridge, "accepted.wordChatId");
has(bridge, "wordChatId, attachment, readinessId })");
has(routing, "wordChatId: chatId");
has(worker, "chatgpt_handoff_job_context");
has(worker, "chatgpt_handoff_sessions");
has(worker, "Number(claim.meta && claim.meta.changes || 0) !== 1");
has(worker, "A valid ChatGPT conversation URL is required");
has(worker, "Word chat ID is required; the request was not queued.");
has(worker, "await env.DB.batch([");
has(worker, "Old builds could leave queued jobs without a Word chat context.");
lacks(contentScript, 'document.visibilityState !== "visible"');
has(contentScript, "if (heartbeatBusy) return;");
has(contentScript, "if (busy || navigationPending) return;");
has(contentScript, "لم يصل معرّف محادثة Word إلى الإضافة");
has(contentScript, "const conversationReady = await waitForCondition(");
const sessionRoutingBlock = contentScript.slice(
  contentScript.indexOf("async function ensureWordChatConversation"),
  contentScript.indexOf("async function processJob")
);
assert.ok(
  sessionRoutingBlock.indexOf("conversationLink.click()") <
    sessionRoutingBlock.indexOf("await requeueJobForNavigation(jobId)"),
  "SPA conversation switching must keep the job claimed; requeue is reserved for full navigation."
);
const newSessionBlock = sessionRoutingBlock.slice(
  sessionRoutingBlock.indexOf("A new Word chat starts inside the dedicated project")
);
assert.ok(
  newSessionBlock.indexOf("await requeueJobForNavigation(jobId)") <
    newSessionBlock.indexOf("window.location.assign(WORD_ASSISTANT_PROJECT_URL)"),
  "A new Word chat must requeue before opening the dedicated ChatGPT project."
);
has(contentScript, 'const WORD_ASSISTANT_PROJECT_URL = "https://chatgpt.com/g/g-p-6b11965f8ef08191b04fd62fae494acb/project"');
has(contentScript, "function projectPath(value)");
has(contentScript, 'projectPath(window.location.href) === targetProjectPath');
lacks(newSessionBlock, 'window.location.origin + "/"');
has(worker, "conversation_url");
has(worker, "wordChatId, conversationUrl");
has(worker, "normalizeConversationUrl(body.conversationUrl)");
has(contentScript, "function ensureWordChatConversation(job, composer)");
has(contentScript, "function currentConversationUrl()");
has(contentScript, "const conversationUrl = currentConversationUrl();");
has(contentScript, "A new Word chat starts inside the dedicated project");
has(contentScript, "window.location.assign(savedUrl)");
has(contentScript, "CHATGPT_HANDOFF_REQUEUE");
lacks(contentScript, "CHATGPT_HANDOFF_CLAIM");
has(background, "CHATGPT_HANDOFF_REQUEUE");
has(background, "CHATGPT_HANDOFF_CLAIM");
has(background, '"/" + action');
has(worker, "/requeue");
has(worker, "/claim");

async function testNativeTextPaste() {
  const vm = require("node:vm");
  const source = contentScript.slice(contentScript.indexOf("  async function fillComposer("),
    contentScript.indexOf("  function findSendButton("));
  const prompt = "<WORD_DOCUMENT_CONTEXT>\n" + "نص ".repeat(12000) + "\n</WORD_DOCUMENT_CONTEXT>";
  let draft = "", labels = [], behavior = "text", fallbackCalls = 0, pasted = null;
  const editor = {
    isConnected: true, focus() {},
    dispatchEvent(event) {
      pasted = event.clipboardData;
      if (behavior === "text") draft = pasted.getData("text/plain");
      if (behavior === "card") labels = ["Pasted text.txt"];
      if (behavior === "partial") draft = "جزء فقط";
      if (behavior === "ignored") return true;
      event.defaultPrevented = true;
      return false;
    }
  };
  class DataTransfer {
    constructor() { this.data = {}; this.files = []; }
    setData(type, value) { this.data[type] = value; }
    getData(type) { return this.data[type]; }
  }
  class ClipboardEvent {
    constructor(type, options) { this.type = type; Object.assign(this, options); }
  }
  const context = {
    DataTransfer, ClipboardEvent,
    document: { hidden: true, hasFocus: () => false },
    findComposer: () => editor,
    findSendButton: () => null,
    console: { warn() {} },
    composerDraft: () => draft,
    composerTextAttachmentLabels: () => labels,
    normalizedMessage: value => String(value || "").replace(/\s+/g, " ").trim(),
    nativeTextReady: (_, existing) => {
      const fresh = labels.filter(label => !existing.has(label));
      return fresh.length ? { mode: "native_text", labels: fresh, draft } : null;
    },
    insertComposerText: (_, value) => { fallbackCalls++; draft = value; },
    waitForCondition: async predicate => Boolean(predicate())
  };
  vm.runInNewContext(source + "\nthis.fill = fillComposer;", context);
  assert.equal((await context.fill(editor, prompt)).mode, "text");
  assert.equal(pasted.getData("text/plain"), prompt);
  assert.equal(pasted.files.length, 0);
  assert.equal(fallbackCalls, 0);
  // Even a short prompt uses text paste in an unfocused page.
  draft = "";
  assert.equal((await context.fill(editor, "سؤال قصير")).mode, "text");
  assert.equal(pasted.getData("text/plain"), "سؤال قصير");
  behavior = "card"; draft = ""; labels = [];
  assert.equal((await context.fill(editor, prompt)).mode, "native_text");
  assert.equal(fallbackCalls, 0);
  behavior = "ignored"; draft = ""; labels = [];
  assert.equal((await context.fill(editor, prompt)).mode, "text");
  assert.equal(fallbackCalls, 1);
  behavior = "partial"; draft = ""; labels = [];
  await assert.rejects(() => context.fill(editor, prompt), /تعذر تجهيز النص الملصق؛ المرفقات المكتشفة: 0، الجديدة: 0، زر الإرسال: غير مكتشف/);
  assert.equal(fallbackCalls, 1);
}

async function testBackgroundScheduler() {
  const vm = require("node:vm");
  const calls = [], saved = {}, listeners = {};
  const tabs = [
    { id: 1, url: "https://chatgpt.com/g/g-p-test/project", active: false, autoDiscardable: true },
    { id: 2, url: "https://chatgpt.com/c/frozen", frozen: true, autoDiscardable: true },
    { id: 3, url: "https://example.com/", active: true, autoDiscardable: true },
    { id: 4, url: "https://chatgpt.com/c/discarded", discarded: true, autoDiscardable: true },
    { id: 5, url: "https://chatgpt.com/c/other", autoDiscardable: false }
  ];
  let alarm = null, fastTimer = null;
  const event = name => ({ addListener: fn => { listeners[name] = fn; } });
  const sandbox = {
    URL, setTimeout, clearTimeout,
    setInterval(fn, ms) { assert.equal(ms, 5000); fastTimer = fn; return 123; },
    clearInterval() { fastTimer = null; },
    console: { info() {}, warn() {} },
    chrome: {
      storage: {
        local: { get: async () => ({ relayUrl: "http://127.0.0.1:18083", relayToken: "test-token" }) },
        session: {
          get: async key => ({ [key]: saved[key] }),
          set: async obj => Object.assign(saved, obj)
        },
        onChanged: event("storage")
      },
      runtime: { onMessage: event("message"), onInstalled: event("installed"), onStartup: event("startup") },
      alarms: {
        get: async () => alarm,
        create: async (name, info) => { alarm = { name, ...info }; },
        onAlarm: event("alarm")
      },
      tabs: {
        query: async () => tabs,
        get: async id => tabs.find(tab => tab.id === id),
        sendMessage: async (id, message, options) => {
          assert.equal(message.type, "CHATGPT_HANDOFF_BACKGROUND_WAKE");
          assert.equal(options.frameId, 0);
          calls.push({ type: "wake", id });
          return { received: true, composerReady: true, visibility: "hidden", focused: false };
        },
        update: async (id, options) => {
          calls.push({ type: "update", id, options });
          assert.deepEqual(Object.keys(options), ["autoDiscardable"]);
          Object.assign(tabs.find(tab => tab.id === id), options);
        },
        onUpdated: event("updated"), onRemoved: event("removed")
      }
    }
  };
  vm.runInNewContext(background + "\nthis.waiting = () => wakeInFlight; this.protection = () => protectionQueue;", sandbox);
  async function drain() {
    for (let i = 0; i < 100 && sandbox.waiting(); i++) await new Promise(resolve => setImmediate(resolve));
    await sandbox.protection();
    assert.equal(sandbox.waiting(), false);
  }
  await drain();
  assert.equal(alarm.periodInMinutes, 0.5);
  assert.ok(fastTimer);
  assert.deepEqual(calls.filter(c => c.type === "wake").map(c => c.id), [1, 5]);
  assert.equal(tabs[0].autoDiscardable, false);
  assert.equal(tabs[4].autoDiscardable, false, "Respect existing user setting");
  assert.deepEqual(calls.filter(c => c.type === "update").map(c => c.id), [1]);
  // Alarm wakes the hidden page even if its own interval has stopped.
  calls.length = 0;
  listeners.alarm(alarm);
  await drain();
  assert.deepEqual(calls.filter(c => c.type === "wake").map(c => c.id), [1, 5]);
  assert.equal(calls.filter(c => c.type === "update").length, 0);
  // No activation, focus, reload or discard. Restore only our own change
  // when the user navigates the protected tab away from ChatGPT.
  tabs[0].url = "https://example.com/next";
  listeners.updated(1, { url: tabs[0].url }, tabs[0]);
  await drain();
  assert.equal(tabs[0].autoDiscardable, true);
  assert.equal(tabs[4].autoDiscardable, false);
}

function testHiddenPageWakeAndWait() {
  const vm = require("node:vm");
  const source = contentScript.slice(contentScript.indexOf("  chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {"),
    contentScript.indexOf("  // Refresh presence and pending checks after a visibility change or resume."));
  let listener, heartbeatCalls = 0, polls = 0, checks = 0, reply;
  const sandbox = {
    chrome: { runtime: { onMessage: { addListener: fn => { listener = fn; } } } },
    document: { visibilityState: "hidden", hasFocus: () => false },
    Date, lastBackgroundWakeAt: 0, busy: false, navigationPending: false,
    findComposer: () => ({}), wakePendingChecks: () => { checks++; },
    heartbeat: () => { heartbeatCalls++; }, poll: () => { polls++; }
  };
  vm.runInNewContext(source, sandbox);
  listener({ type: "CHATGPT_HANDOFF_BACKGROUND_WAKE" }, {}, data => { reply = data; });
  assert.equal(reply.received, true);
  assert.equal(reply.composerReady, true);
  assert.equal(reply.focused, false);
  assert.equal(reply.visibility, "hidden");
  assert.equal(heartbeatCalls, 1);
  assert.equal(polls, 1);
  assert.equal(checks, 1);

  const waitSource = contentScript.slice(contentScript.indexOf("  function waitForCondition("),
    contentScript.indexOf("  async function downloadTextAttachment("));
  const pending = new Set();
  let time = 1000, ready = false, cleaned = false;
  const waitSandbox = {
    Date: { now: () => time },
    MutationObserver: class { observe() {} disconnect() { cleaned = true; } },
    document: { documentElement: {} },
    backgroundChecks: pending,
    setInterval: () => 1,
    clearInterval: () => {}
  };
  vm.runInNewContext(waitSource + "\nthis.wait = waitForCondition;", waitSandbox);
  const waiting = waitSandbox.wait(() => ready, 10000);
  assert.equal(pending.size, 1);
  // No renderer timer fires; an incoming background message drives the check.
  time += 5000;
  ready = true;
  pending.forEach(check => check());
  return waiting.then(result => {
    assert.equal(result, true);
    assert.equal(pending.size, 0);
    assert.equal(cleaned, true);
  });
}

async function testLiveReadinessConfirmation() {
  const vm = require("node:vm");
  const calls = [];
  let listener, tabExists = true, ready = true, responseReceived = true;
  const readinessIds = ["aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa"];
  const tab = { id: 1, url: "https://chatgpt.com/c/working", active: false, autoDiscardable: false };
  const sandbox = {
    URL, setTimeout, clearTimeout, console: { info() {}, warn() {} },
    chrome: {
      storage: { local: { get: async () => ({ relayUrl: "http://127.0.0.1:18083", relayToken: "test-token" }) } },
      runtime: { onMessage: { addListener: fn => { listener = fn; } } },
      tabs: {
        get: async () => { if (!tabExists) throw Error("Tab closed"); return tab; },
        sendMessage: async (id, message) => {
          assert.equal(id, 1);
          assert.equal(message.type, "CHATGPT_HANDOFF_BACKGROUND_WAKE");
          calls.push("live DOM check");
          if (!responseReceived) throw Error("No renderer");
          return { received: true, composerReady: ready, visibility: "hidden", focused: false };
        }
      }
    },
    fetch: async (url, init) => {
      const endpoint = new URL(url).pathname;
      calls.push(endpoint);
      const data = endpoint === "/v1/next" ? { job: null, readinessIds } : { confirmed: true };
      if (endpoint === "/v1/readiness/confirm") {
        assert.deepEqual(JSON.parse(init.body), { readinessIds, composerReady: true });
      }
      return { ok: true, status: 200, json: async () => data };
    }
  };
  vm.runInNewContext(background, sandbox);
  const poll = () => new Promise(resolve => {
    assert.equal(listener({ type: "CHATGPT_HANDOFF_NEXT" }, { tab }, resolve), true);
  });
  assert.equal((await poll()).job, null);
  assert.deepEqual(calls, ["/v1/next", "live DOM check", "/v1/readiness/confirm"]);
  calls.length = 0; tabExists = false;
  assert.equal((await poll()).job, null);
  assert.deepEqual(calls, ["/v1/next"]);
  calls.length = 0; tabExists = true; ready = false;
  assert.equal((await poll()).job, null);
  assert.deepEqual(calls, ["/v1/next", "live DOM check"]);
  calls.length = 0; ready = true; responseReceived = false;
  assert.equal((await poll()).job, null);
  assert.deepEqual(calls, ["/v1/next", "live DOM check"]);
}

async function testWorkerReadinessAdmission() {
  const vm = require("node:vm");
  const proofs = new Map(), jobs = new Map(), contexts = new Map();
  let time = 1700000000000, sequence = 0;
  let presence = { last_seen: time, composer_ready: 1 };
  const changed = count => ({ meta: { changes: count } });
  // Minimal D1 contract simulation: execute admission's conditional writes
  // atomically and fail on unexpected SQL instead of returning success blindly.
  const db = {
    prepare(sql) {
      let args = [];
      return {
        bind(...values) { args = values; return this; },
        async run() {
          if (sql.startsWith("CREATE TABLE")) return changed(0);
          if (sql.startsWith("DELETE FROM chatgpt_handoff_readiness")) {
            for (const [id, row] of proofs) if (row.expires_at <= args[0]) proofs.delete(id);
            return changed(0);
          }
          if (sql.startsWith("INSERT INTO chatgpt_handoff_readiness")) {
            const [id, word_chat_id, created_at, expires_at] = args;
            proofs.set(id, { id, word_chat_id, created_at, expires_at, confirmed_at: 0, consumed_at: 0 });
            return changed(1);
          }
          if (sql.startsWith("UPDATE chatgpt_handoff_readiness SET confirmed_at=")) {
            const [now, id, threshold] = args, row = proofs.get(id);
            if (!row || row.expires_at <= threshold || row.confirmed_at || row.consumed_at) return changed(0);
            row.confirmed_at = now; return changed(1);
          }
          if (sql.startsWith("UPDATE chatgpt_handoff_readiness SET consumed_at=")) {
            const [now, id, chat, expiry, confirmation] = args, row = proofs.get(id);
            if (!row || row.word_chat_id !== chat || row.expires_at <= expiry ||
                row.confirmed_at <= confirmation || row.consumed_at) return changed(0);
            row.consumed_at = now; return changed(1);
          }
          if (sql.startsWith("INSERT INTO chatgpt_handoff_jobs")) {
            const [id, prompt, created_at, updated_at] = args;
            jobs.set(id, { id, prompt, created_at, updated_at, state: "queued" });
            return changed(1);
          }
          if (sql.startsWith("INSERT INTO chatgpt_handoff_job_context")) {
            contexts.set(args[0], args[1]); return changed(1);
          }
          if (sql.startsWith("INSERT INTO chatgpt_handoff_presence")) {
            presence = { last_seen: args[0], composer_ready: args[1] }; return changed(1);
          }
          if (sql.startsWith("INSERT INTO chatgpt_handoff_extension")) return changed(1);
          if (sql.startsWith("UPDATE chatgpt_handoff_jobs SET state='failed'")) {
            const [error, now, id, cutoff] = args, job = jobs.get(id);
            if (!job || job.state !== "queued" || job.updated_at > cutoff) return changed(0);
            Object.assign(job, { error, updated_at: now, state: "failed" });
            return changed(1);
          }
          if (sql.startsWith("DELETE FROM chatgpt_handoff_attachment_")) return changed(0);
          throw Error("Unexpected run SQL: " + sql);
        },
        async first() {
          if (sql.startsWith("SELECT last_seen,composer_ready")) return { ...presence };
          if (sql.startsWith("SELECT expires_at,confirmed_at,consumed_at")) return proofs.get(args[0]) || null;
          if (sql.startsWith("SELECT id,prompt FROM chatgpt_handoff_jobs")) {
            assert.ok(sql.includes("updated_at>?"), "Expired queued jobs must never be selected");
            return [...jobs.values()].find(job => job.state === "queued" && job.updated_at > args[0]) || null;
          }
          if (sql.startsWith("SELECT id,state,created_at,updated_at,error")) return jobs.get(args[0]) || null;
          if (sql.startsWith("SELECT partial_answer,progress")) return null;
          throw Error("Unexpected first SQL: " + sql);
        },
        async all() {
          if (!sql.startsWith("SELECT id FROM chatgpt_handoff_readiness")) throw Error("Unexpected all SQL: " + sql);
          return { results: [...proofs.values()].filter(row =>
            row.expires_at > args[0] && !row.confirmed_at && !row.consumed_at).slice(0, 8) };
        }
      };
    },
    async batch(statements) { return Promise.all(statements.map(statement => statement.run())); }
  };
  const sandbox = {
    URL, Response, TextEncoder, console, Date: { now: () => time },
    crypto: { randomUUID: () => "00000000-0000-4000-8000-" + String(++sequence).padStart(12, "0") }
  };
  vm.runInNewContext(worker.replace("export default {", "this.worker = {"), sandbox);
  async function call(path, body, extension = false) {
    const headers = { Authorization: "Bearer test-token", Origin: extension ?
      "chrome-extension://" + "a".repeat(32) : "https://moh1983taher-ai.github.io" };
    const request = new Request("https://test.workers.dev" + path, {
      method: body === undefined ? "GET" : "POST", headers,
      ...(body === undefined ? {} : { body: JSON.stringify(body) })
    });
    const res = await sandbox.worker.fetch(request, { DB: db, RELAY_TOKEN: "test-token" });
    return { status: res.status, data: await res.json() };
  }
  assert.equal((await call("/v1/status")).data.composerReady, true);
  assert.equal((await call("/v1/jobs", { prompt: "نص خاص", wordChatId: "chat" })).status, 409);
  assert.equal(jobs.size, 0, "A stale heartbeat must never admit a job");
  const id = (await call("/v1/readiness", { wordChatId: "chat" })).data.readinessId;
  assert.equal((await call("/v1/readiness/" + id)).data.ready, false);
  assert.equal((await call("/v1/jobs", { prompt: "نص خاص", wordChatId: "chat", readinessId: id })).status, 409);
  assert.equal(jobs.size, 0);
  const challenge = await call("/v1/next?readiness=1", undefined, true);
  assert.deepEqual(challenge.data.readinessIds, [id]);
  assert.equal(challenge.data.job, null);
  assert.equal((await call("/v1/readiness/confirm", { readinessIds: [id], composerReady: true })).status, 403);
  await call("/v1/readiness/confirm", { readinessIds: [id], composerReady: false }, true);
  assert.equal((await call("/v1/readiness/" + id)).data.ready, false);
  await call("/v1/readiness/confirm", { readinessIds: [id], composerReady: true }, true);
  assert.equal((await call("/v1/readiness/" + id)).data.ready, true);
  assert.equal((await call("/v1/jobs", { prompt: "نص خاص", wordChatId: "other", readinessId: id })).status, 409);
  const accepted = await call("/v1/jobs", { prompt: "نص خاص", wordChatId: "chat", readinessId: id });
  assert.equal(accepted.status, 202);
  assert.equal(contexts.get(accepted.data.jobId), "chat");
  assert.equal((await call("/v1/jobs", { prompt: "مكرر", wordChatId: "chat", readinessId: id })).status, 409);
  assert.equal(jobs.size, 1, "The proof is single-use");
  const expiring = (await call("/v1/readiness", { wordChatId: "chat" })).data.readinessId;
  await call("/v1/readiness/confirm", { readinessIds: [expiring], composerReady: true }, true);
  time += 11000;
  assert.equal((await call("/v1/readiness/" + expiring)).data.expired, true);
  assert.equal((await call("/v1/jobs", { prompt: "متأخر", wordChatId: "chat", readinessId: expiring })).status, 409);
  time += 60000;
  assert.equal((await call("/v1/next?readiness=1", undefined, true)).data.job, null);
  assert.equal((await call("/v1/jobs/" + accepted.data.jobId)).data.state, "failed");
}

testNativeTextPaste().then(testResultAcknowledgement).then(testBackgroundScheduler).then(testHiddenPageWakeAndWait).then(testLiveReadinessConfirmation).then(testWorkerReadinessAdmission).then(() => {
  console.log("ChatGPT automatic send-and-reply integration tests passed.");
}).catch(error => {
  console.error(error);
  process.exitCode = 1;
});

// Old cloud credentials must never cause a request to a remote relay.
(async () => {
  const vm = require("node:vm");
  let calls = 0;
  const sandbox = {
    chrome: { storage: { local: { get: async () => ({relayUrl: "https://old.workers.dev", relayToken: "old-secret"}) } } },
    fetch: async () => { calls++; throw new Error("unexpected network"); }
  };
  vm.runInNewContext(background.slice(0, background.indexOf("function pause(")), sandbox);
  await assert.rejects(() => sandbox.relay("/v1/status"), /رمز الربط/);
  assert.equal(calls, 0);
})().catch(error => { console.error(error); process.exitCode = 1; });

has(contentScript, "completionQuietMs(hasAnswerActions(latest.node)");
has(contentScript, "const RESPONSE_TIMEOUT_MS = 900000");
lacks(contentScript, "generationObserved ? 2200 : 9000");
