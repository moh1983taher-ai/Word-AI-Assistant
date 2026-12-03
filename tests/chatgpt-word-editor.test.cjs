"use strict";
const assert = require("node:assert/strict");
const path = require("node:path");

const revision = {
  isRequest: text => /صحح|أعد صياغ|أضف|احذف|أعد ترتيب/.test(text),
  isStructuralRequest: text => /أضف|أضِف|احذف|انقل|أعد ترتيب/.test(text),
  isCorrectionOnlyRequest: text => /صحح/.test(text) && !/صياغ/.test(text),
  getRecommendedChunkSize: () => 2600,
  splitText: (text, max) => {
    const value = String(text || "");
    const size = Math.max(1000, Number(max) || 2600);
    const chunks = [];
    for (let i=0;i<value.length;i+=size) chunks.push(value.slice(i,i+size));
    return chunks.length ? chunks : [value];
  },
  countParagraphsBefore: (text, offset) => (String(text).slice(0,offset).match(/\n/g)||[]).length,
  buildStructureRequest: (capture, instruction, options) => ({
    systemPrompt: "STRUCTURE PLAN",
    userPrompt: "STRUCTURE_PLAN:" + (options && options.allowRewrite ? "COMBINED:" : "") + instruction,
    attachment: {fileName:"word-document-paragraphs.txt",mimeType:"text/plain",content:"sample TXT content"},
    revision: {structural:true,allowRewrite:Boolean(options && options.allowRewrite)}
  }),
  parseStructureResponse: (answer, capture) => {
    const payload = JSON.parse(answer);
    if (payload.status === "clarify") return payload;
    return {
      ...payload,
      mode: "structure",
      text: payload.paragraphs.map(item => item.text || capture.paragraphs.find(p => p.id === item.paragraphId).text).join("\r\n"),
      insertedParagraphCount: payload.paragraphs.filter(item => item.newParagraphId).length,
      deletedParagraphCount: payload.deletedParagraphIds.length,
      movedParagraphCount: 1,
      movedParagraphIds: ["p0001"],
      structureChanged: true
    };
  },
  buildRequest: (instruction, text, options) => ({
    systemPrompt: "Return a structured JSON result.",
    userPrompt: "TARGET:" + (options.targetPartId || "body") + "\n" + text,
    revision: {
      structuredCorrection: Boolean(options.targetPartId) || /المستند/.test(instruction),
      targetType: options.targetPartId ? "note" : "document",
      targetPartId: options.targetPartId || "",
      userInstruction: instruction
    }
  }),
  parseResponse: (answer, originalText) => {
    const payload = JSON.parse(answer);
    if (payload.status === "clarify") return payload;
    if (payload.mode === "correction") {
      const edits = (payload.edits || []).map(edit => {
        const at = originalText.indexOf(edit.original);
        assert.ok(at >= 0);
        return { start: at, original: edit.original, replacement: edit.replacement, reason: edit.reason };
      });
      let text = originalText;
      edits.slice().reverse().forEach(edit => {
        text = text.slice(0,edit.start)+edit.replacement+text.slice(edit.start+edit.original.length);
      });
      return { status:"ready",mode:"correction",text,edits,rejected:[] };
    }
    return { status:"ready",mode:"rewrite",text:payload.text,edits:[],rejected:[] };
  },
  normalizeBatchLineBreaks: (oldText,newText) => {
    assert.equal((oldText.match(/\n/g)||[]).length,(newText.match(/\n/g)||[]).length);
    return newText;
  },
  diffText: (a,b) => a===b ? [] : [{start:0}],
  release: async () => { revision.released = true; },
  applyWorkspace: async () => ({ applied:true })
};

global.DocumentRevision = revision;
const calls = [];
global.ChatGPTWordBridge = {
  preparePrompt: async (prompt, options) => {
    calls.push({prompt,options});
    if (prompt.includes("STRUCTURE_PLAN:")) {
      return {answer:JSON.stringify({
        status:"ready",
        mode:prompt.includes("COMBINED:") ? "combined" : "structure",
        paragraphs:prompt.includes("COMBINED:")
          ? [
              {paragraphId:"p0002",text:"فقرة ثانية محررة."},
              {newParagraphId:"new1",text:"فقرة مضافة."},
              {paragraphId:"p0001"}
            ]
          : [
              {paragraphId:"p0002"},
              {newParagraphId:"new1",text:"فقرة مضافة."},
              {paragraphId:"p0001"}
            ],
        deletedParagraphIds:[]
      })};
    }
    const target = prompt.match(/TARGET:([^\n]+)/)?.[1] || "body";
    const textMatch = prompt.match(/TARGET:[^\n]+\n([\s\S]*?)\n\nأعد الاستجابة/);
    const text = textMatch ? textMatch[1] : "";
    return {answer:JSON.stringify({
      status:"ready",
      mode:"rewrite",
      text: target === "body"
        ? text.replace(/قديمة/g,"جديدة").replace(/قديم/g,"جديد")
        : text
    })};
  }
};

const editor = require(path.join(__dirname,"..","src","taskpane","chatgpt-word-editor.js"));

async function main() {
  const source = "فقرة أولى قديمة.\nفقرة ثانية قديمة.";
  const capture = {
    id:"revision-test-1",
    targetType:"document",
    originalText:source,
    protectedParagraphCount:0,
    notesSupported:true,
    notes:[
      {id:"footnote-1",kind:"footnote",index:1,label:"حاشية سفلية 1",referenceText:"1",originalText:"حاشية فيها خطا.",protected:false},
      {id:"endnote-1",kind:"endnote",index:1,label:"حاشية ختامية 1",referenceText:"2",originalText:"محفوظة.",protected:true,protectionReason:"تغييرات متعقبة"}
    ]
  };
  const progress = [];
  const result = await editor.review("أعد صياغة المستند الحالي",capture,{
    wordChatId:"word-chat-1",
    onProgress:update=>progress.push(update.progress)
  });
  assert.equal(result.ready,true);
  assert.ok(result.answer.includes("اكتملت مراجعة المستند"));
  assert.equal(result.documentRevision.originalText,source);
  assert.equal(result.documentRevision.text,"فقرة أولى جديدة.\nفقرة ثانية جديدة.");
  assert.equal(result.documentRevision.notes.length,2);
  assert.equal(result.documentRevision.notes[0].targetPartId,"footnote-1");
  assert.equal(result.documentRevision.notes[1].protected,true);
  assert.equal(calls.length,2);
  assert.ok(calls.every(call=>call.options.documentRevision===true));
  assert.ok(calls.every(call=>call.options.wordChatId==="word-chat-1"));
  assert.ok(progress.length >= 2);
  assert.equal(result.documentRevision.applied,false);
  assert.equal(revision.applied,undefined);

  const structuralCapture = {
    id:"structure-test-2",
    targetType:"document",
    originalText:"فقرة أولى.\nفقرة ثانية.",
    paragraphs:[
      {id:"p0001",index:0,text:"فقرة أولى.",locked:false},
      {id:"p0002",index:1,text:"فقرة ثانية.",locked:false}
    ],
    notes:[],
    notesSupported:true
  };
  const structural = await editor.reviewStructure("أعد ترتيب فقرات المستند وأضف فقرة جديدة",structuralCapture,{
    wordChatId:"word-chat-1",
    onProgress:update=>progress.push(update.progress)
  });
  assert.equal(structural.ready,true);
  assert.equal(structural.documentRevision.mode,"structure");
  assert.equal(structural.documentRevision.structureChanged,true);
  assert.equal(structural.documentRevision.insertedParagraphCount,1);
  assert.equal(structural.documentRevision.notes.length,0);
  assert.equal(structural.documentRevision.applied,false);
  assert.ok(calls[2].options.documentRevision===true);
  assert.equal(calls[2].options.wordChatId,"word-chat-1");
  assert.equal(calls[2].options.attachment.fileName,"word-document-paragraphs.txt");
  assert.equal(calls[2].options.attachment.mimeType,"text/plain");

  const combinedCapture = {
    ...structuralCapture,
    id:"structure-test-3",
    originalText:"فقرة أولى قديمة.\nفقرة ثانية قديمة.",
    paragraphs:[
      {id:"p0001",index:0,text:"فقرة أولى قديمة.",locked:false},
      {id:"p0002",index:1,text:"فقرة ثانية قديمة.",locked:false}
    ]
  };
  const combined = await editor.reviewCombined(
    "أعد صياغة بعض الفقرات وأضف فقرة جديدة ثم أعد ترتيب المستند",
    combinedCapture,
    {wordChatId:"word-chat-1",onProgress:update=>progress.push(update.progress)}
  );
  assert.equal(combined.ready,true);
  assert.equal(combined.documentRevision.mode,"structure");
  assert.equal(combined.documentRevision.planMode,"combined");
  assert.equal(combined.documentRevision.paragraphs[0].text,"فقرة ثانية محررة.");
  assert.ok(combined.answer.includes("معاينة موحدة"));
  assert.equal(calls[3].options.documentRevision,true);
  console.log("ChatGPT Word editor orchestration tests passed.");
}
main().catch(error=>{console.error(error);process.exitCode=1;});
