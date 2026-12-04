"use strict";

const assert = require("node:assert/strict");
const path = require("node:path");

const captureCalls = [];
const revisionCalls = [];
const bridgeCalls = [];
let answers = [];

global.DocumentRevision = new Proxy({}, {
  get() { throw new Error("Legacy DocumentRevision was accessed by ChatGPT tools."); }
});
global.ChatGPTWordEditor = new Proxy({}, {
  get() { throw new Error("Legacy ChatGPTWordEditor was accessed."); }
});

global.ChatGPTWordWorkspace = {
  capture: async options => {
    captureCalls.push(options);
    return {
      engine: "chatgpt-word-workspace-v1",
      id: "independent-capture-" + captureCalls.length,
      targetType: options.scope === "selection" ? "selection" : "document",
      targetStartIndex: 0,
      targetCount: 1,
      originalText: "مادة خام من المستند.",
      paragraphs: [{ id: "p00001", targetIndex: 0, text: "مادة خام من المستند.", locked: false }],
      documentParagraphs: [{ id: "p00001", index: 0, text: "مادة خام من المستند." }]
    };
  },
  buildReadResult: captured => ({
    result: { ok: true, tool: "read_document", documentText: captured.originalText }
  }),
  buildStructureResult: captured => ({
    result: { ok: true, tool: "inspect_structure", paragraphs: captured.paragraphs }
  }),
  prepareRevision: async (instruction, captured, options) => {
    revisionCalls.push({ instruction, captured, options });
    return {
      ready: true,
      answer: "اكتملت معاينة التحرير المستقل.",
      documentRevision: { engine: "chatgpt-word-workspace-v1", id: captured.id, status: "ready" }
    };
  }
};

global.ChatGPTWordBridge = {
  preparePrompt: async (prompt, options) => {
    bridgeCalls.push({ prompt, options });
    const answer = answers.shift();
    if (answer === undefined) throw new Error("Unexpected ChatGPT request.");
    return { ready: true, answer };
  }
};

const tools = require(path.join(__dirname, "..", "src", "taskpane", "chatgpt-word-tools.js"));

async function main() {
  assert.deepEqual(tools.tools.map(x => x.name), [
    "read_document", "inspect_structure", "prepare_document_revision"
  ]);
  assert.equal(tools.aliases.prepare_text_revision, "prepare_document_revision");
  assert.equal(tools.aliases.prepare_structure_revision, "prepare_document_revision");
  assert.equal(tools.aliases.prepare_combined_revision, "prepare_document_revision");

  const normal = tools.parseAgentResponse("<FINAL>هذا سؤال معرفي عادي.</FINAL>");
  assert.deepEqual(normal, { type: "final", answer: "هذا سؤال معرفي عادي." });

  const initialMessage = tools.initialResearcherPrompt("أعد صياغة المستند");
  assert.equal(initialMessage, "أعد صياغة المستند");
  assert.ok(!initialMessage.includes("prepare_document_revision"));
  assert.ok(!initialMessage.includes("محررًا أكاديميًا"));


  const legacyToolCall = tools.parseAgentResponse(
    "<TOOL_CALL>{\"name\":\"prepare_combined_revision\",\"arguments\":{}}</TOOL_CALL>"
  );
  assert.equal(legacyToolCall.name, "prepare_combined_revision");

  answers = [
    "<TOOL_CALL>{\"name\":\"read_document\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>",
    "<TOOL_CALL>{\"name\":\"prepare_text_revision\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>"
  ];
  const revised = await tools.assist(
    "هذه مادة خام؛ أعد صياغتها، واحذف التكرار، وأضف ما يلزم، ورتبها أكاديميًا.",
    { wordChatId: "word-chat-independent-1" }
  );
  assert.equal(revised.ready, true);
  assert.equal(revised.documentRevision.engine, "chatgpt-word-workspace-v1");
  assert.equal(captureCalls.length, 1, "a captured document should be reused for the edit step");
  assert.equal(captureCalls[0].scope, "document");
  assert.equal(revisionCalls.length, 1);
  assert.equal(revisionCalls[0].instruction, "هذه مادة خام؛ أعد صياغتها، واحذف التكرار، وأضف ما يلزم، ورتبها أكاديميًا.");
  assert.equal(revisionCalls[0].options.wordChatId, "word-chat-independent-1");
  assert.equal(
    bridgeCalls[0].prompt,
    "هذه مادة خام؛ أعد صياغتها، واحذف التكرار، وأضف ما يلزم، ورتبها أكاديميًا.",
    "the first ChatGPT message must contain only the researcher's original request"
  );
  assert.ok(bridgeCalls[1].prompt.startsWith("<WORD_TOOL_RESULT>"));
  assert.ok(bridgeCalls[1].prompt.includes('"tool":"read_document"'));
  assert.ok(bridgeCalls[1].prompt.includes("مادة خام من المستند."));
  assert.ok(!bridgeCalls[1].prompt.includes("طلب الباحث الأصلي"));
  assert.ok(!bridgeCalls[1].prompt.includes("تابع من حيث انتهيت"));
  assert.ok(!bridgeCalls[1].prompt.includes("أعد صياغتها، واحذف التكرار"));

  answers = [
    "<TOOL_CALL>{\"name\":\"prepare_structure_revision\",\"arguments\":{}}</TOOL_CALL>"
  ];
  const structural = await tools.assist(
    "احذف الفقرة المكررة وأعد ترتيب المستند.",
    { wordChatId: "word-chat-independent-2" }
  );
  assert.equal(structural.documentRevision.engine, "chatgpt-word-workspace-v1");
  assert.equal(revisionCalls.length, 2, "all former editing tool names must resolve to the same new engine");
  assert.equal(captureCalls.length, 2);

  answers = ["<FINAL>لا يحتاج هذا السؤال إلى قراءة المستند.</FINAL>"];
  const knowledge = await tools.assist("ما المقصود بالاستصحاب؟", {
    wordChatId: "word-chat-independent-3"
  });
  assert.equal(knowledge.answer, "لا يحتاج هذا السؤال إلى قراءة المستند.");
  assert.equal(knowledge.documentRevision, null);
  assert.equal(revisionCalls.length, 2);

  process.stdout.write("Independent ChatGPT Word tool routing tests passed.\n");
}

main().catch(error => {
  process.stderr.write(String(error && error.stack || error) + "\n");
  process.exitCode = 1;
});
