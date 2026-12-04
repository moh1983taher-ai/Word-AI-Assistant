"use strict";

const assert = require("node:assert/strict");
const path = require("node:path");

const workspace = require(path.join(__dirname, "..", "src", "taskpane", "chatgpt-word-workspace.js"));

function xml(textValue, extra) {
  return '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:r><w:t>' + String(textValue).replace(/&/g, "&amp;").replace(/</g, "&lt;") +
    '</w:t></w:r>' + (extra || "") + '</w:p>';
}

function mockParagraph(value, extra) {
  const item = {
    text: value,
    tableNestingLevel: 0,
    load() { return this; },
    getRange() {
      return {
        getOoxml() { return { value: xml(value, extra) }; },
        insertOoxml() {},
        insertText() {}
      };
    },
    delete() {},
    insertParagraph() {}
  };
  return item;
}

function collection(items) {
  return { items: items, load() { return this; } };
}

async function testCapture() {
  const paragraphs = [
    mockParagraph("عنوان البحث"),
    mockParagraph("الفقرة الأولى."),
    mockParagraph("الفقرة الثانية.")
  ];
  const selectionParagraphs = paragraphs.slice(1, 3);
  const selection = {
    text: "الفقرة الأولى.\rالفقرة الثانية.\r",
    paragraphs: collection(selectionParagraphs),
    load() { return this; }
  };
  global.Office = {
    context: {
      requirements: { isSetSupported: () => true }
    }
  };
  global.Word = {
    run: async callback => callback({
      document: {
        body: { paragraphs: collection(paragraphs) },
        getSelection: () => selection
      },
      sync: async () => {}
    })
  };

  const whole = await workspace.capture({ scope: "document" });
  assert.equal(whole.engine, "chatgpt-word-workspace-v1");
  assert.equal(whole.targetType, "document");
  assert.equal(whole.paragraphs.length, 3);
  assert.equal(whole.originalText, "عنوان البحث\rالفقرة الأولى.\rالفقرة الثانية.");

  const selected = await workspace.capture({ scope: "selection" });
  assert.equal(selected.targetType, "selection");
  assert.equal(selected.targetStartIndex, 1);
  assert.equal(selected.paragraphs.length, 2);
  assert.equal(selected.paragraphs[0].id, "p00002");
}

function sampleCapture() {
  const p1 = { id: "p00001", targetIndex: 0, text: "عنوان", ooxml: xml("عنوان"), locked: false, textLocked: false, deleteLocked: false, lockReason: "", tableNestingLevel: 0 };
  const p2 = { id: "p00002", targetIndex: 1, text: "فقرة أصلية", ooxml: xml("فقرة أصلية"), locked: false, textLocked: false, deleteLocked: false, lockReason: "", tableNestingLevel: 0 };
  const p3 = { id: "p00003", targetIndex: 2, text: "نص مكرر", ooxml: xml("نص مكرر"), locked: false, textLocked: false, deleteLocked: false, lockReason: "", tableNestingLevel: 0 };
  return {
    engine: "chatgpt-word-workspace-v1",
    targetType: "document",
    paragraphs: [p1, p2, p3],
    documentParagraphs: [p1, p2, p3],
    originalText: "عنوان\rفقرة أصلية\rنص مكرر",
    targetStartIndex: 0,
    targetCount: 3
  };
}

async function main() {
  await testCapture();

  const capture = sampleCapture();
  const plan = {
    status: "ready",
    paragraphs: [
      { paragraphId: "p00001", text: "عنوان محرر" },
      { newParagraphId: "new-intro", text: "مقدمة مضافة." },
      { paragraphId: "p00002" }
    ],
    deletedParagraphIds: ["p00003"]
  };
  const validated = workspace.validatePlan(JSON.stringify(plan), capture);
  assert.equal(validated.structureChanged, true);
  assert.equal(validated.insertedParagraphCount, 1);
  assert.equal(validated.deletedParagraphCount, 1);
  assert.equal(validated.textChangedParagraphCount, 1);
  assert.equal(validated.paragraphs[1].isNew, true);
  assert.deepEqual(validated.deletedParagraphs.map(x => x.paragraphId), ["p00003"]);

  const clarification = workspace.validatePlan(
    JSON.stringify({ status: "clarify", question: "أي القسمين تقصد؟" }),
    capture
  );
  assert.equal(clarification.status, "clarify");

  assert.throws(() => workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [{ paragraphId: "p00001" }, { paragraphId: "p00001" }, { paragraphId: "p00003" }],
    deletedParagraphIds: ["p00002"]
  }), capture), /تكرر معرّف الفقرة/);

  const lockedCapture = sampleCapture();
  lockedCapture.paragraphs[1].locked = true;
  assert.throws(() => workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [{ paragraphId: "p00002" }, { paragraphId: "p00001" }, { paragraphId: "p00003" }],
    deletedParagraphIds: []
  }), lockedCapture), /فقرة ثابتة الحماية/);

  const deleteLockedCapture = sampleCapture();
  deleteLockedCapture.paragraphs[2].deleteLocked = true;
  assert.throws(() => workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [{ paragraphId: "p00001" }, { paragraphId: "p00002" }],
    deletedParagraphIds: ["p00003"]
  }), deleteLockedCapture), /لا يجوز حذف الفقرة المقيدة/);

  const textLockedCapture = sampleCapture();
  textLockedCapture.paragraphs[1].textLocked = true;
  assert.throws(() => workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [
      { paragraphId: "p00001" },
      { paragraphId: "p00002", text: "صياغة مختلفة" },
      { paragraphId: "p00003" }
    ],
    deletedParagraphIds: []
  }), textLockedCapture), /فقرة محمية/);

  const xmlSource = xml("نص قديم");
  const rewritten = workspace.rewriteParagraphOoxml(xmlSource, "نص قديم", "نص جديد");
  assert.ok(rewritten.includes("نص جديد"));
  assert.ok(!rewritten.includes("نص قديم"));

  const multiRun = '<w:p><w:r><w:t>أول</w:t></w:r><w:r><w:t>ثان</w:t></w:r></w:p>';
  const split = workspace.rewriteParagraphOoxml(multiRun, "أولثان", "واحداثنان");
  assert.ok(split.includes("واحد"));
  assert.ok(split.includes("اثنان"));

  delete global.Word;
  delete global.Office;
  process.stdout.write("Independent ChatGPT Word workspace tests passed.\n");
}

main().catch(error => {
  process.stderr.write(String(error && error.stack || error) + "\n");
  process.exitCode = 1;
});
