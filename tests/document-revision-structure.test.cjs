"use strict";

const assert = require("node:assert/strict");
const revision = require("../src/taskpane/document-revision");

function capture(paragraphs) {
  const originalText = paragraphs.map(item => item.text).join("\r\n");
  return {
    id: "structural-test-1",
    targetType: "document",
    originalText,
    paragraphs: paragraphs.map((item, index) => ({
      id: "p" + String(index + 1).padStart(4, "0"),
      index,
      text: item.text,
      locked: Boolean(item.locked),
      lockReason: item.lockReason || ""
    }))
  };
}

function response(paragraphs, deletedParagraphIds) {
  return JSON.stringify({
    status: "ready",
    mode: "structure",
    paragraphs,
    deletedParagraphIds: deletedParagraphIds || []
  });
}

function expectRejected(payload, source, pattern) {
  assert.throws(
    () => revision.parseStructureResponse(payload, source),
    pattern
  );
}

function main() {
  assert.equal(revision.isStructuralRequest("انقل الفقرة الثالثة بعد الفقرة الأولى"), true);
  assert.equal(revision.isStructuralRequest("أضف فقرة تمهيدية إلى المستند"), true);
  assert.equal(revision.isStructuralRequest("صحح المستند لغويًا"), false);
  assert.equal(revision.isStructuralRequest("احذف النص المكرر من الفقرة"), false);
  assert.equal(revision.isStructuralRequest("أعد تنظيم المستند الحالي"), true);
  assert.equal(revision.isRequest("أعد ترتيب فقرات الفصل الثاني"), true);

  const source = capture([
    { text: "مقدمة الدراسة." },
    { text: "فقرة زائدة لا حاجة إليها." },
    { text: "مشكلة البحث وأهميتها." },
    { text: "فقرة ثابتة ذات تغييرات متعقبة.", locked: true, lockReason: "تغييرات متعقبة سابقة" }
  ]);

  const request = revision.buildStructureRequest(source, "احذف الفقرة الزائدة، وانقل فقرة المشكلة إلى المقدمة، وأضف فقرة عن أهداف الدراسة.");
  assert.equal(request.revision.structural, true);
  assert.ok(request.userPrompt.includes("p0001"));
  assert.ok(request.userPrompt.includes("p0004"));
  assert.ok(request.userPrompt.includes("فقرة محمية"));
  assert.ok(!request.userPrompt.includes("فقرة ثابتة ذات تغييرات متعقبة."));

  const parsed = revision.parseStructureResponse(response([
    { paragraphId: "p0003" },
    { newParagraphId: "new-intro", text: "تهدف هذه الدراسة إلى بيان المسألة وتحليل أبعادها." },
    { paragraphId: "p0001" },
    { paragraphId: "p0004" }
  ], ["p0002"]), source);

  assert.equal(parsed.mode, "structure");
  assert.equal(parsed.structureChanged, true);
  assert.equal(parsed.insertedParagraphCount, 1);
  assert.equal(parsed.deletedParagraphCount, 1);
  assert.equal(parsed.movedParagraphCount, 1);
  assert.deepEqual(parsed.deletedParagraphIds, ["p0002"]);
  assert.deepEqual(parsed.movedParagraphIds, ["p0001"]);
  assert.equal(parsed.text,
    "مشكلة البحث وأهميتها.\r\nتهدف هذه الدراسة إلى بيان المسألة وتحليل أبعادها.\r\nمقدمة الدراسة.\r\nفقرة ثابتة ذات تغييرات متعقبة.");

  const clarified = revision.parseStructureResponse(JSON.stringify({
    status: "clarify",
    question: "هل تريد حذف الفقرة أم نقلها؟"
  }), source);
  assert.equal(clarified.status, "clarify");

  expectRejected(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0003" },
    { paragraphId: "p0004" }
  ], []), source, /مصير الفقرة p0002/);

  expectRejected(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0003" }
  ], ["p0004", "p0002"]), source, /الفقرة المحمية p0004/);

  expectRejected(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0004" },
    { paragraphId: "p0003" }
  ], ["p0002"]), source, /عبر حدّ الفقرة المحمية/);

  expectRejected(response([
    { paragraphId: "p0001" },
    { newParagraphId: "new1", text: "فقرة جديدة\r\nتحتوي على سطر ثان." },
    { paragraphId: "p0003" },
    { paragraphId: "p0004" }
  ], ["p0002"]), source, /فواصل أو علامات محمية/);

  expectRejected(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0001" },
    { paragraphId: "p0003" },
    { paragraphId: "p0004" }
  ], ["p0002"]), source, /تكرر معرّف الفقرة/);

  const unchanged = revision.parseStructureResponse(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0002" },
    { paragraphId: "p0003" },
    { paragraphId: "p0004" }
  ], []), source);
  assert.equal(unchanged.structureChanged, false);
  assert.equal(unchanged.insertedParagraphCount, 0);
  assert.equal(unchanged.deletedParagraphCount, 0);
  assert.equal(unchanged.movedParagraphCount, 0);

  console.log("Structural paragraph planning tests passed.");
}

main();
