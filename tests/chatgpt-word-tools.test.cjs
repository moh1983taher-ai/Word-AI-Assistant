"use strict";

const assert = require("node:assert/strict");
const path = require("node:path");

const storage = new Map();
global.localStorage = {
  getItem(key) { return storage.has(key) ? storage.get(key) : null; },
  setItem(key, value) { storage.set(key, String(value)); }
};

let currentText = "مادة خام من المستند.";
let conversationUrl = "https://chatgpt.com/c/word-thread-1";
let replyConversationUrl = "";
let autoSelection = false;
const captureCalls = [];
const revisionCalls = [];
const bridgeCalls = [];
const answers = [];

global.DocumentRevision = new Proxy({}, {
  get() { throw new Error("Legacy DocumentRevision was accessed by ChatGPT tools."); }
});
global.ChatGPTWordEditor = new Proxy({}, {
  get() { throw new Error("Legacy ChatGPTWordEditor was accessed."); }
});

const realWorkspace = require(path.join(__dirname, "..", "src", "taskpane", "chatgpt-word-workspace.js"));
global.ChatGPTWordWorkspace = {
  sendContextPrompt: realWorkspace.sendContextPrompt,
  capture: async options => {
    captureCalls.push(options);
    const paragraph = {
      id: "p00001", targetIndex: 0, text: currentText,
      locked: false, textLocked: false, deleteLocked: false, lockReason: ""
    };
    return {
      engine: "chatgpt-word-workspace-v1",
      id: "independent-capture-" + captureCalls.length,
      targetType: options.scope === "selection" || (options.scope === "auto" && autoSelection) ? "selection" : "document",
      targetStartIndex: 0,
      targetCount: 1,
      originalText: currentText,
      paragraphs: [paragraph],
      documentParagraphs: [paragraph]
    };
  },
  buildDocumentContext: async captured => {
    const versionId = "version-" + captured.targetType + "-" + captured.originalText.length + "-" +
      Buffer.from(captured.originalText).toString("hex").slice(0, 16);
    const fileName = "word-document-context-" + versionId + ".txt";
    const content = "<WORD_DOCUMENT_CONTEXT>\n" + JSON.stringify({
      format: "researchtools-word-context-v1",
      versionId,
      scope: captured.targetType,
      paragraphCount: captured.paragraphs.length,
      paragraphs: captured.paragraphs.map((p, index) => ({
        paragraphId: p.id, index, text: p.text,
        locked: p.locked, textLocked: p.textLocked,
        deleteLocked: p.deleteLocked, lockReason: p.lockReason
      }))
    }, null, 2) + "\n</WORD_DOCUMENT_CONTEXT>";
    return {
      format: "researchtools-word-context-v1", versionId, fileName,
      mimeType: "text/plain", content,
      scope: captured.targetType, paragraphCount: captured.paragraphs.length
    };
  },
  buildDocumentContextReference: (context, delivery, replacesVersionId) =>
    "<WORD_DOCUMENT_CONTEXT_REF>\n" + JSON.stringify({
      format: context.format, versionId: context.versionId,
      fileName: context.fileName, scope: context.scope,
      paragraphCount: context.paragraphCount, delivery,
      ...(replacesVersionId ? { replacesVersionId } : {})
    }) + "\n</WORD_DOCUMENT_CONTEXT_REF>",
  buildReadResult: captured => ({
    result: {
      ok: true, scope: captured.targetType,
      paragraphCount: captured.paragraphs.length,
      characters: captured.originalText.length,
      documentText: captured.originalText
    }
  }),
  buildStructureResult: captured => ({
    result: { ok: true, scope: captured.targetType, paragraphs: captured.paragraphs }
  }),
  prepareRevision: async (instruction, captured, options) => {
    revisionCalls.push({ instruction, captured, options });
    const response = await realWorkspace.sendContextPrompt(
      global.ChatGPTWordBridge, options.contextDelivery.prompt, options.contextDelivery,
      { wordChatId: options.wordChatId, onProgress: options.onProgress }
    );
    await options.onContextConfirmed(options.contextDelivery, response);
    return {
      ready: true,
      answer: "اكتملت معاينة التحرير المستقل.",
      documentRevision: { engine: "chatgpt-word-workspace-v1", id: captured.id, status: "ready" }
    };
  }
};

global.ChatGPTWordBridge = {
  getSession: async wordChatId => ({
    wordChatId, conversationUrl
  }),
  preparePrompt: async (prompt, options) => {
    bridgeCalls.push({ prompt, options });
    const answer = answers.shift();
    if (answer === undefined) throw new Error("Unexpected ChatGPT request.");
    return { ready: true, answer, conversationUrl: replyConversationUrl || conversationUrl };
  }
};

const tools = require(path.join(__dirname, "..", "src", "taskpane", "chatgpt-word-tools.js"));

async function main() {
  assert.deepEqual(tools.tools.slice(0,3).map(x => x.name), [
    "read_document", "inspect_structure", "prepare_document_revision"
  ]);
  assert.equal(tools.aliases.prepare_text_revision, "prepare_document_revision");
  assert.equal(tools.aliases.prepare_structure_revision, "prepare_document_revision");
  assert.equal(tools.aliases.prepare_combined_revision, "prepare_document_revision");

  const normal = tools.parseAgentResponse("<FINAL>هذا سؤال معرفي عادي.</FINAL>");
  assert.deepEqual(normal, { type: "final", answer: "هذا سؤال معرفي عادي." });
  // A real-world reply may contain a prose introduction before its control object.
  const mixedMissing = 'سأعيد صياغة المستند كاملًا بأسلوب أكاديمي رصين.\n\n{"status":"context_missing"}';
  assert.deepEqual(tools.parseAgentResponse(mixedMissing), { type: "context_missing" });
  assert.deepEqual(tools.parseAgentResponse('أحتاج الملف مجددًا.\n' + '~~~json\n{"status":"context_missing"}\n~~~'), { type: "context_missing" });
  const quotedExample = 'يعني الرمز {"status":"context_missing"} أن السياق غير متاح.';
  assert.equal(tools.parseAgentResponse(quotedExample).answer, quotedExample);
  const wrappedExample = '<FINAL>مثال:\n{"status":"context_missing"}\n</FINAL>';
  assert.equal(tools.parseAgentResponse(wrappedExample).type, "final");
  assert.deepEqual(tools.parseAgentResponse('أحتاج تحديد النطاق.\n{"status":"clarify","question":"أي فصل تقصد؟"}'),
    { type: "final", answer: "أي فصل تقصد؟" });
  const embeddedPlan = JSON.stringify({ status: "ready", versionId: "version-test",
    paragraphs: [{ paragraphId: "p00001", text: 'نص يحتوي على {قوس} و"اقتباس".' }], deletedParagraphIds: [] }, null, 2);
  const parsedPlan = tools.parseAgentResponse("أعددت خطة التحرير.\n\n" + embeddedPlan);
  assert.equal(parsedPlan.type, "revision_plan");
  assert.equal(parsedPlan.versionId, "version-test");
  assert.deepEqual(JSON.parse(parsedPlan.answer), JSON.parse(embeddedPlan));
  const initialMessage = tools.initialResearcherPrompt("أعد صياغة المستند");
  assert.equal(initialMessage, "أعد صياغة المستند");
  assert.ok(!initialMessage.includes("prepare_document_revision"));
  assert.ok(!initialMessage.includes("محررًا أكاديميًا"));

  const legacyToolCall = tools.parseAgentResponse(
    "<TOOL_CALL>{\"name\":\"prepare_combined_revision\",\"arguments\":{}}</TOOL_CALL>"
  );
  assert.equal(legacyToolCall.name, "prepare_combined_revision");

  // The first read sends the complete snapshot as inline text, not an uploaded file.
  answers.push(
    "<TOOL_CALL>{\"name\":\"read_document\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>",
    "<FINAL>اطلعت على المستند.</FINAL>"
  );
  const read = await tools.assist("اقرأ المستند ولخص موضوعه.", {
    wordChatId: "word-chat-reuse-1"
  });
  assert.equal(read.answer, "اطلعت على المستند.");
  assert.equal(captureCalls.length, 1);
  assert.equal(bridgeCalls.length, 2);
  assert.equal(bridgeCalls[0].prompt, "اقرأ المستند ولخص موضوعه.");
  assert.ok(bridgeCalls[1].prompt.includes("<WORD_TOOL_RESULT>"));
  assert.ok(bridgeCalls[1].prompt.includes("<WORD_DOCUMENT_CONTEXT_REF>"));
  assert.ok(bridgeCalls[1].prompt.includes("مادة خام من المستند."));
  assert.ok(bridgeCalls[1].prompt.includes("<WORD_DOCUMENT_CONTEXT>"));
  assert.ok(!bridgeCalls[1].prompt.includes("documentText"));
  assert.equal(bridgeCalls[1].options.attachment, null);

  // The same captured content in the same ChatGPT conversation is reused
  // without uploading the document again.
  answers.push(
    "<TOOL_CALL>{\"name\":\"prepare_document_revision\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>",
    JSON.stringify({
      status: "ready",
      paragraphs: [{ paragraphId: "p00001", text: "صياغة محررة." }],
      deletedParagraphIds: []
    })
  );
  const revised = await tools.assist("أعد صياغة المستند.", {
    wordChatId: "word-chat-reuse-1"
  });
  assert.equal(revised.documentRevision.engine, "chatgpt-word-workspace-v1");
  assert.equal(captureCalls.length, 2);
  assert.equal(revisionCalls.length, 1);
  assert.equal(revisionCalls[0].instruction, "أعد صياغة المستند.");
  assert.equal(revisionCalls[0].options.contextDelivery.delivery, "reused");
  assert.equal(revisionCalls[0].options.contextDelivery.attachment, null);
  assert.ok(bridgeCalls[3].prompt.includes('"delivery":"reused"'));
  assert.equal(bridgeCalls[3].options.attachment, null);

  // If a reused attachment is no longer available in the active model context,
  // the bridge retries once with the same version attached again.
  answers.push(
    "<TOOL_CALL>{\"name\":\"read_document\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>",
    JSON.stringify({ status: "context_missing" }),
    "<FINAL>استعدت سياق المستند.</FINAL>"
  );
  const recovered = await tools.assist("اقرأ المستند مرة أخرى.", {
    wordChatId: "word-chat-reuse-1"
  });
  assert.equal(recovered.answer, "استعدت سياق المستند.");
  assert.equal(bridgeCalls[5].options.attachment, null);
  assert.equal(bridgeCalls[6].options.attachment, null);
  assert.ok(bridgeCalls[6].prompt.includes("مادة خام من المستند."));
  assert.ok(bridgeCalls[6].prompt.includes('"delivery":"inline"'));
  assert.ok(bridgeCalls[6].prompt.includes("<WORD_TOOL_RESULT>"));
  assert.ok(bridgeCalls[6].prompt.includes('"tool":"read_document"'));

  // A changed Word snapshot produces a new version and explicitly supersedes
  // the previously attached one.
  currentText = "مادة خام من المستند بعد التعديل.";
  answers.push(
    "<TOOL_CALL>{\"name\":\"prepare_document_revision\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>",
    JSON.stringify({
      status: "ready",
      paragraphs: [{ paragraphId: "p00001", text: "صياغة محدثة." }],
      deletedParagraphIds: []
    })
  );
  await tools.assist("حرر النسخة الحالية.", { wordChatId: "word-chat-reuse-1" });
  const updatedDelivery = revisionCalls[1].options.contextDelivery;
  assert.equal(updatedDelivery.delivery, "updated");
  assert.ok(updatedDelivery.prompt.includes('"replacesVersionId"'));
  assert.equal(updatedDelivery.attachment, null);
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes("بعد التعديل"));

  // A different ChatGPT conversation must receive its own attachment even
  // when the Word text is unchanged.
  conversationUrl = "https://chatgpt.com/c/word-thread-2";
  answers.push(
    "<TOOL_CALL>{\"name\":\"prepare_document_revision\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>",
    JSON.stringify({
      status: "ready",
      paragraphs: [{ paragraphId: "p00001", text: "صياغة في محادثة جديدة." }],
      deletedParagraphIds: []
    })
  );
  await tools.assist("راجع المستند في المحادثة الجديدة.", { wordChatId: "word-chat-reuse-1" });
  const newThreadDelivery = revisionCalls[2].options.contextDelivery;
  assert.equal(newThreadDelivery.delivery, "inline");
  assert.equal(newThreadDelivery.attachment, null);
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes(currentText));
  assert.notEqual(newThreadDelivery.conversationUrl, updatedDelivery.conversationUrl);

  // A simple knowledge question does not capture or attach a Word document.
  const beforeKnowledgeCalls = bridgeCalls.length;
  answers.push("<FINAL>لا يحتاج هذا السؤال إلى قراءة المستند.</FINAL>");
  const knowledge = await tools.assist("ما المقصود بالاستصحاب؟", {
    wordChatId: "word-chat-independent-knowledge"
  });
  assert.equal(knowledge.answer, "لا يحتاج هذا السؤال إلى قراءة المستند.");
  assert.equal(knowledge.documentRevision, null);
  assert.equal(bridgeCalls.length, beforeKnowledgeCalls + 1);

  // New project instructions may return a version-bound plan directly from
  // a verified reference, without an extra prepare tool round trip.
  global.ChatGPTWordWorkspace.prepareRevisionFromAnswer = (instruction, captured, answer, versionId) => {
    const plan = JSON.parse(answer);
    assert.equal(plan.versionId, versionId);
    return { ready: true, answer: "معاينة مباشرة", documentRevision: { engine: captured.engine, status: "ready" } };
  };
  const cached = JSON.parse(storage.get("RESEARCHTOOLS_WORD_CONTEXT_CACHE_V1"))["word-chat-reuse-1"];
  const directPlan = JSON.stringify({
    status: "ready", versionId: cached.versionId,
    paragraphs: [{ paragraphId: "p00001", text: "تحرير مباشر" }], deletedParagraphIds: []
  });
  const callsBeforeDirect = bridgeCalls.length;
  answers.push(directPlan);
  const direct = await tools.assist("حرر النص مباشرة.", { wordChatId: "word-chat-reuse-1" });
  assert.equal(direct.answer, "معاينة مباشرة");
  assert.equal(bridgeCalls.length, callsBeforeDirect + 1);
  assert.ok(bridgeCalls[callsBeforeDirect].prompt.includes('"delivery":"reused"'));
  assert.equal(bridgeCalls[callsBeforeDirect].options.attachment, null);

  // The missing-context response reattaches the file once, retaining the question.
  const callsBeforeRetry = bridgeCalls.length;
  answers.push(mixedMissing, "أعددت الصياغة المطلوبة.\n\n" + directPlan);
  const directRecovered = await tools.assist("حرر النص مجددًا.", { wordChatId: "word-chat-reuse-1" });
  assert.equal(directRecovered.answer, "معاينة مباشرة");
  assert.equal(bridgeCalls.length, callsBeforeRetry + 2);
  assert.ok(bridgeCalls[callsBeforeRetry + 1].prompt.includes("حرر النص مجددًا."));
  assert.equal(bridgeCalls[callsBeforeRetry + 1].options.attachment, null);
  assert.ok(bridgeCalls[callsBeforeRetry + 1].prompt.includes("<WORD_DOCUMENT_CONTEXT>"));

  // A direct plan remains valid even when no current-turn reference was sent.
  const beforeLostCache = bridgeCalls.length;
  storage.delete("RESEARCHTOOLS_WORD_CONTEXT_CACHE_V1");
  answers.push(directPlan);
  const withoutCache = await tools.assist("حرر النص من السياق السابق.", { wordChatId: "word-chat-reuse-1" });
  assert.equal(withoutCache.answer, "معاينة مباشرة");
  assert.equal(bridgeCalls.length, beforeLostCache + 1);
  assert.equal(bridgeCalls[beforeLostCache].prompt, "حرر النص من السياق السابق.");

  // Word can retain a selection after applying the previous editing plan.
  // The earlier whole-document hash determines the intended scope.
  autoSelection = true;
  const beforeSelection = bridgeCalls.length;
  answers.push(directPlan);
  const afterSelection = await tools.assist("حرر المستند مرة أخرى.", { wordChatId: "word-chat-reuse-1" });
  assert.equal(afterSelection.answer, "معاينة مباشرة");
  assert.equal(bridgeCalls.length, beforeSelection + 1);
  assert.equal(captureCalls[captureCalls.length - 1].scope, "document");
  autoSelection = false;

  // After applying the first plan, the document version changes. ChatGPT
  // may immediately respond from its old context without requesting a tool.
  currentText = "النص الحالي بعد تنفيذ الخطة الأولى.";
  const liveCapture = await global.ChatGPTWordWorkspace.capture({ scope: "document" });
  const liveContext = await global.ChatGPTWordWorkspace.buildDocumentContext(liveCapture);
  const updatedPlan = directPlan.replace(cached.versionId, liveContext.versionId);
  const beforeStale = bridgeCalls.length;
  answers.push(directPlan, updatedPlan);
  const afterApply = await tools.assist("أضف تعديلًا آخر.", { wordChatId: "word-chat-reuse-1" });
  assert.equal(afterApply.answer, "معاينة مباشرة");
  assert.equal(bridgeCalls.length, beforeStale + 2);
  assert.equal(bridgeCalls[beforeStale].prompt, "أضف تعديلًا آخر.");
  assert.ok(bridgeCalls[beforeStale + 1].prompt.includes("أضف تعديلًا آخر."));
  assert.ok(bridgeCalls[beforeStale + 1].prompt.includes(currentText));
  assert.ok(bridgeCalls[beforeStale + 1].prompt.includes(liveContext.versionId));
  assert.ok(bridgeCalls[beforeStale + 1].prompt.includes('"delivery":"updated"'));
  assert.equal(bridgeCalls[beforeStale + 1].options.attachment, null);

  // The refreshed plan must match the new version, not an arbitrary hash.
  answers.push(updatedPlan.replace(liveContext.versionId, "wrong-version"),
    updatedPlan.replace(liveContext.versionId, "wrong-version"));
  await assert.rejects(() => tools.assist("اختبر نسخة قديمة.", { wordChatId: "word-chat-reuse-1" }),
    /لم تطابق خطة التحرير المباشرة نسخة المستند الحالية/);

  // No plan may be accepted from a different conversation.
  replyConversationUrl = "https://chatgpt.com/c/unrelated-thread";
  answers.push(updatedPlan);
  await assert.rejects(() => tools.assist("اختبر المحادثة.", { wordChatId: "word-chat-reuse-1" }),
    /محادثة/);
  replyConversationUrl = "";

  // A changed document must not be sent automatically in a knowledge request,
  // nor be represented by the old cached version reference.
  currentText = "مستند تغير بعد آخر طلب.";
  answers.push("<FINAL>إجابة معرفية.</FINAL>");
  const beforeChanged = bridgeCalls.length;
  await tools.assist("ما معنى الاستصحاب؟", { wordChatId: "word-chat-reuse-1" });
  assert.equal(bridgeCalls[beforeChanged].prompt, "ما معنى الاستصحاب؟");
  assert.equal(bridgeCalls[beforeChanged].options.attachment, null);

  // If the model requests missing context before any current reference,
  // recover by asking it to select a tool, rather than attaching silently.
  const beforeNoRef = bridgeCalls.length;
  answers.push(mixedMissing,
    '<TOOL_CALL>{"name":"read_document","arguments":{"scope":"document"}}</TOOL_CALL>',
    "<FINAL>قرأت المستند الحالي.</FINAL>");
  const noRef = await tools.assist("اقرأ المستند.", { wordChatId: "word-chat-new-context" });
  assert.equal(noRef.answer, "قرأت المستند الحالي.");
  assert.equal(bridgeCalls.length, beforeNoRef + 3);
  assert.equal(bridgeCalls[beforeNoRef + 1].options.attachment, null);
  assert.match(bridgeCalls[beforeNoRef + 1].prompt, /استدعِ أداة Word المناسبة/);
  assert.equal(bridgeCalls[beforeNoRef + 2].options.attachment, null);
  assert.ok(bridgeCalls[beforeNoRef + 2].prompt.includes(currentText));

  answers.push(mixedMissing, mixedMissing);
  await assert.rejects(() => tools.assist("راجع المستند.", { wordChatId: "word-chat-missing-twice" }),
    /دون تحديد أداة Word/);
  assert.equal(new Set(tools.tools.map(t=>t.name)).size,21);
  const wrapped='####\n\n\\<TOOL_CALL>\n{"name":"prepare_document_revision","arguments":{"scope":"auto"}}\n\\</TOOL_CALL>';
  assert.equal(tools.parseAgentResponse(wrapped).name,"prepare_document_revision");
  assert.equal(tools.parseAgentResponse("<FINAL>"+wrapped+"</FINAL>").type,"final");
  assert.equal(tools.parseAgentResponse("مثال فقط\n"+wrapped).type,"final");
  const ws=global.ChatGPTWordWorkspace;
  ws.engine=realWorkspace.engine;
  ws.prepareRevisionFromAnswer=realWorkspace.prepareRevisionFromAnswer;
  ws.prepareRevision=realWorkspace.prepareRevision;
  const quote="«نص تجريبي» [المرجع ٢/١٢٥]";
  const call=(name,args)=>JSON.stringify({type:"tool_call",name,arguments:args});
  answers.push(wrapped,call("insert_text",{text:quote}));
  const inserted=await tools.assist("انقل النص مع مرجعه",{wordChatId:"insert"});
  assert.equal(inserted.documentRevision.workspace.finalParagraphs[1].text,quote);
  assert.equal(inserted.documentRevision.applied,false);
  answers.push(wrapped,"<FINAL>"+wrapped+"</FINAL>");
  assert.equal((await tools.assist("اشرح",{wordChatId:"quoted"})).documentRevision,null);
  let xml="a";
  const range={font:{},text:"كلمة",load(){},getRange(){return this;},
    expandTo(){return this;},getOoxml(){return {value:xml};}};
  const body={...range,paragraphs:{load(){},items:[range]}};
  global.Word={run:fn=>fn({document:{body,getSelection:()=>range},sync:async()=>{}})};
  answers.push(call("search_document",{query:"كلمة"}),call("format_text",{bold:true}));
  const preview=await tools.assist("حدد الكلمة واجعلها عريضة",{wordChatId:"format"});
  assert.match(bridgeCalls.at(-2).prompt,/WORD_CAPABILITIES/);
  assert.match(bridgeCalls.at(-1).prompt,/كلمة/);
  assert.equal(range.font.bold,undefined);
  xml="b";
  await assert.rejects(()=>realWorkspace.applyRevision(preview.documentRevision),/تغير المستند/);
  assert.equal(range.font.bold,undefined);
  xml="a";
  await realWorkspace.applyRevision(preview.documentRevision);
  assert.equal(range.font.bold,true);
  await assert.rejects(()=>realWorkspace.applyRevision(preview.documentRevision),/صلاحية/);
  delete global.Word;
  process.stdout.write("Persistent Word document context reuse tests passed.\n");
}

main().catch(error => {
  process.stderr.write(String(error && error.stack || error) + "\n");
  process.exitCode = 1;
});
