"use strict";

const assert = require("node:assert/strict");
const path = require("node:path");

const captureCalls = [];
const bridgeCalls = [];
const editorCalls = [];
let answers = [];

global.DocumentRevision = {
  capture: async options => {
    captureCalls.push(options);
    return {
      id: "revision-tools-test",
      targetType: options.scope === "selection" ? "selection" : "document",
      originalText: "نص المستند المراد فحصه.",
      paragraphs: options.structural ? [
        {id:"p0001",index:0,text:"نص المستند المراد فحصه.",locked:false,lockReason:""}
      ] : [],
      notes: [],
      protectedParagraphCount: 0
    };
  }
};

global.ChatGPTWordEditor = {
  reviewText: async (instruction, captured, options) => {
    editorCalls.push({kind:"text",instruction,captured,options});
    return {ready:true,answer:"معاينة النص جاهزة.",documentRevision:{id:captured.id,mode:"rewrite"}};
  },
  reviewStructure: async (instruction, captured, options) => {
    editorCalls.push({kind:"structure",instruction,captured,options});
    return {ready:true,answer:"معاينة التنظيم جاهزة.",documentRevision:{id:captured.id,mode:"structure"}};
  },
  reviewCombined: async (instruction, captured, options) => {
    editorCalls.push({kind:"combined",instruction,captured,options});
    return {ready:true,answer:"معاينة التحرير المشترك جاهزة.",documentRevision:{id:captured.id,mode:"structure",planMode:"combined"}};
  }
};

global.ChatGPTWordBridge = {
  preparePrompt: async (prompt, options) => {
    bridgeCalls.push({prompt,options});
    const answer = answers.shift();
    if (answer === undefined) throw new Error("Unexpected model request.");
    return {ready:true,answer};
  }
};

const tools = require(path.join(__dirname,"..","src","taskpane","chatgpt-word-tools.js"));

async function main() {
  assert.ok(tools.tools.some(item => item.name === "prepare_combined_revision"));
  assert.ok(tools.tools.find(item => item.name === "prepare_text_revision")
    .description.includes("تحسين وضوح الحجة والترابط"));
  assert.ok(tools.tools.find(item => item.name === "prepare_structure_revision")
    .description.includes("لا تستخدمها لمجرد تحسين الترابط"));
  assert.ok(tools.tools.find(item => item.name === "prepare_combined_revision")
    .description.includes("لا تستخدم إلا إذا طلب الباحث صراحة"));
  assert.ok(!tools.tools.some(item => item.name === "apply_revision"),
    "there must be no model-accessible direct-apply tool");

  const plain = tools.parseAgentResponse("<FINAL>إجابة معرفية عادية.</FINAL>");
  assert.deepEqual(plain,{type:"final",answer:"إجابة معرفية عادية."});
  const fenced = tools.parseAgentResponse(
    "~~~\n<TOOL_CALL>\n{\"name\":\"read_document\",\"arguments\":{\"scope\":\"document\"}}\n</TOOL_CALL>\n~~~"
  );
  assert.equal(fenced.type,"tool_call");
  assert.equal(fenced.name,"read_document");
  assert.equal(fenced.arguments.scope,"document");

  // The model may inspect the document, then choose a text revision tool.
  answers = [
    "<TOOL_CALL>{\"name\":\"read_document\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>",
    "<TOOL_CALL>{\"name\":\"prepare_text_revision\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>"
  ];
  const textRevision = await tools.assist("اقرأ المستند، ثم صححه لغويًا.",{
    wordChatId:"word-chat-tools-1"
  });
  assert.equal(textRevision.ready,true);
  assert.equal(textRevision.documentRevision.mode,"rewrite");
  assert.equal(captureCalls.length,1,"the same captured document should be reused across tool calls");
  assert.equal(captureCalls[0].scope,"document");
  assert.equal(captureCalls[0].structural,false);
  assert.equal(editorCalls[0].kind,"text");
  assert.ok(bridgeCalls[1].prompt.includes("نص المستند المراد فحصه."));
  assert.equal(editorCalls[0].options.wordChatId,"word-chat-tools-1");
  assert.equal(bridgeCalls[0].prompt, "اقرأ المستند، ثم صححه لغويًا.",
    "the first message must contain the researcher's exact request, without a wrapper");
  assert.ok(!bridgeCalls[0].prompt.includes("تعليمات مشروع مساعد Word"));
  assert.ok(!bridgeCalls[0].prompt.includes('"name":"read_document"'),
    "the tool catalog must come from persistent project instructions, not every task prompt");

  // A compound request is routed by the model to one unified preview.
  answers = [
    "<TOOL_CALL>{\"name\":\"prepare_combined_revision\",\"arguments\":{}}</TOOL_CALL>",
    "<TOOL_CALL>{\"name\":\"prepare_combined_revision\",\"arguments\":{}}</TOOL_CALL>"
  ];
  const combined = await tools.assist(
    "أعد صياغة الفقرات التي تحتاج إلى تحسين، وأضف ما ينقص الموضوع، واحذف المكرر، ورتب المستند.",
    {wordChatId:"word-chat-tools-2"}
  );
  assert.equal(combined.documentRevision.planMode,"combined");
  assert.equal(editorCalls[1].kind,"combined");
  assert.equal(captureCalls[1].scope,"document");
  assert.equal(captureCalls[1].structural,true);
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes("راجع قرار اختيار أداة Word"));
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes("تحسين الترابط"));

  // Academic review and paragraph cohesion are text-only edits, not a
  // request to move, insert or delete paragraphs, even if the model first
  // guesses that the combined tool is appropriate.
  const academicInstruction =
    "راجع هذا البحث مراجعة أكاديمية شاملة، وصحح الأخطاء اللغوية والإملائية، وحسّن الصياغة، واضبط الترابط بين الفقرات، مع المحافظة على المعنى العلمي والنقول والتوثيقات.";
  answers = [
    "<TOOL_CALL>{\"name\":\"prepare_combined_revision\",\"arguments\":{}}</TOOL_CALL>",
    "<TOOL_CALL>{\"name\":\"prepare_text_revision\",\"arguments\":{\"scope\":\"document\"}}</TOOL_CALL>"
  ];
  const academicRevision = await tools.assist(academicInstruction, {
    wordChatId:"word-chat-academic-review"
  });
  assert.equal(academicRevision.ready,true);
  assert.equal(editorCalls[2].kind,"text",
    "academic review and cohesion improvements must use the text-only revision path");
  assert.equal(captureCalls[2].scope,"document");
  assert.equal(captureCalls[2].structural,false,
    "text-only academic review must not invoke the structural paragraph lock scan");
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes("تحسين الترابط بين الفقرات"));
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes("prepare_text_revision"));

  // If the model initially picks structure-only for a compound request,
  // it must review that choice before the host executes it.
  answers = [
    "<TOOL_CALL>{\"name\":\"prepare_structure_revision\",\"arguments\":{}}</TOOL_CALL>",
    "<TOOL_CALL>{\"name\":\"prepare_combined_revision\",\"arguments\":{}}</TOOL_CALL>"
  ];
  const correctedRoute = await tools.assist(
    "أعد صياغة الفقرات القائمة، وأضف فقرة جديدة، واحذف التكرار، وأعد ترتيب المستند.",
    {wordChatId:"word-chat-tools-4"}
  );
  assert.equal(correctedRoute.documentRevision.planMode,"combined");
  assert.equal(editorCalls[3].kind,"combined");
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes("راجع قرار اختيار أداة Word"));
  assert.ok(bridgeCalls[bridgeCalls.length - 1].prompt.includes("prepare_combined_revision"));

  // A normal question can finish without capturing or editing Word.
  answers = ["<FINAL>هذا سؤال لا يحتاج إلى قراءة المستند.</FINAL>"];
  const normal = await tools.assist("ما المقصود بالاستصحاب؟",{
    wordChatId:"word-chat-tools-3"
  });
  assert.equal(normal.answer,"هذا سؤال لا يحتاج إلى قراءة المستند.");
  assert.equal(normal.documentRevision,null);
  assert.equal(bridgeCalls[bridgeCalls.length - 1].prompt, "ما المقصود بالاستصحاب؟",
    "ordinary questions must also be passed to ChatGPT verbatim");

  process.stdout.write("ChatGPT model-directed Word tools tests passed.\\n");
}

main().catch(error=>{
  process.stderr.write(String(error && error.stack || error)+"\\n");
  process.exitCode=1;
});
