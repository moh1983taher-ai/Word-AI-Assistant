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

function response(paragraphs, deletedParagraphIds, mode) {
  return JSON.stringify({
    status: "ready",
    mode: mode || "structure",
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
  assert.equal(
    revision.isStructuralRequest("أكمل النص الذي في المستند واضف فقرات إليه وعدل فقرات المستند بالترتيب الحالي"),
    true,
    "the mixed add-and-edit instruction must use the structural paragraph-ID workflow, not one-to-one rewrite segments"
  );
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
  assert.ok(request.userPrompt.includes("فقرة ثابتة ذات تغييرات متعقبة."),
    "locked paragraph text should be available to the model as read-only context");
  const lockedPayload = JSON.parse(request.userPrompt.split("<<<BEGIN_PARAGRAPHS>>>")[1]
    .split("<<<END_PARAGRAPHS>>>")[0]);
  assert.equal(lockedPayload.paragraphs[3].locked, true);
  assert.equal(lockedPayload.paragraphs[3].lockReason, "تغييرات متعقبة سابقة");
  assert.equal(lockedPayload.paragraphs[3].text, "فقرة ثابتة ذات تغييرات متعقبة.");
  assert.match(request.systemPrompt, /لفهم السياق فقط/);
  assert.equal(request.attachment, null, "short documents should remain inline");

  expectRejected(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0002" },
    { paragraphId: "p0003" },
    { paragraphId: "p0004", text: "نص بديل غير مسموح" }
  ], []), source, /لا يجوز إعادة كتابة نص فقرة أصلية/);

  const allLocked = capture([
    { text: "فقرة محمية أولى ذات محتوى.", locked: true, lockReason: "إحالة حاشية" },
    { text: "فقرة محمية ثانية ذات محتوى.", locked: true, lockReason: "فقرة داخل جدول" }
  ]);
  const allLockedRequest = revision.buildStructureRequest(
    allLocked,
    "أضف فقرة توضيحية بعد الفقرة الأولى."
  );
  const allLockedPayload = JSON.parse(allLockedRequest.userPrompt.split("<<<BEGIN_PARAGRAPHS>>>")[1]
    .split("<<<END_PARAGRAPHS>>>")[0]);
  assert.equal(allLockedPayload.paragraphs[0].text, "فقرة محمية أولى ذات محتوى.");
  assert.equal(allLockedPayload.paragraphs[1].text, "فقرة محمية ثانية ذات محتوى.");
  const addAroundLocked = revision.parseStructureResponse(response([
    { paragraphId: "p0001" },
    { newParagraphId: "new-context", text: "توضيح جديد في الموضع الآمن." },
    { paragraphId: "p0002" }
  ], []), allLocked);
  assert.equal(addAroundLocked.insertedParagraphCount, 1,
    "new paragraphs may be added without rewriting locked paragraphs");

  const largeSource = capture(Array.from({length: 230}, (_, index) => ({
    text: "فقرة طويلة رقم " + (index + 1) + " تتضمن شرحًا بحثيًا متكررًا لاختبار المستندات التي تتجاوز السقف السابق. ".repeat(3)
  })));
  const largeRequest = revision.buildStructureRequest(
    largeSource,
    "أعد ترتيب فقرات المستند مع المحافظة على تماسك الموضوع."
  );
  assert.equal(largeRequest.revision.paragraphCount, 230);
  assert.ok(largeRequest.revision.sourceCharacterCount > 42000);
  assert.ok(largeRequest.attachment, "large documents must be sent as a TXT attachment");
  assert.equal(largeRequest.attachment.fileName, "word-document-paragraphs.txt");
  assert.equal(largeRequest.attachment.mimeType, "text/plain");
  const largeFile = JSON.parse(largeRequest.attachment.content);
  assert.equal(largeFile.paragraphs.length, 230);
  assert.equal(largeFile.paragraphs[229].paragraphId, "p0230");
  assert.ok(!largeRequest.userPrompt.includes("فقرة طويلة رقم"),
    "large source text must not be placed inside the prompt body");

  const manyParagraphs = capture(Array.from({length: 350}, (_, index) => ({
    text: "محتوى الفقرة رقم " + (index + 1)
  })));
  const manyPlanItems = manyParagraphs.paragraphs.map(item => ({
    paragraphId: item.id
  }));
  [manyPlanItems[0], manyPlanItems[1]] = [manyPlanItems[1], manyPlanItems[0]];
  const manyParsed = revision.parseStructureResponse(response(manyPlanItems, []), manyParagraphs);
  assert.equal(manyParsed.paragraphs.length, 350, "the structural planner must not reintroduce a paragraph-count ceiling");
  assert.deepEqual(manyParsed.movedParagraphIds, ["p0001"]);

  const combinedRequest = revision.buildStructureRequest(
    source,
    "أعد صياغة فقرة المشكلة، واحذف الفقرة الزائدة، وأضف فقرة للأهداف، وأعد ترتيب المقدمة.",
    { allowRewrite: true }
  );
  assert.equal(combinedRequest.revision.allowRewrite, true);
  assert.match(combinedRequest.systemPrompt, /يجوز إعادة صياغة نص الفقرة الأصلية غير المقفلة/);
  const parsed = revision.parseStructureResponse(response([
    { paragraphId: "p0003", text: "تتناول الدراسة مشكلة البحث وأهميتها في ضوء مستجدات الموضوع." },
    { newParagraphId: "new-intro", text: "تهدف هذه الدراسة إلى بيان المسألة وتحليل أبعادها." },
    { paragraphId: "p0001" },
    { paragraphId: "p0004" }
  ], ["p0002"], "combined"), source, { allowRewrite: true });

  assert.equal(parsed.mode, "structure");
  assert.equal(parsed.structureChanged, true);
  assert.equal(parsed.contentChanged, true);
  assert.equal(parsed.textChangedParagraphCount, 1);
  assert.deepEqual(parsed.textChangedParagraphIds, ["p0003"]);
  assert.equal(parsed.paragraphs[0].text, "تتناول الدراسة مشكلة البحث وأهميتها في ضوء مستجدات الموضوع.");
  assert.equal(parsed.insertedParagraphCount, 1);
  assert.equal(parsed.deletedParagraphCount, 1);
  assert.equal(parsed.movedParagraphCount, 1);
  assert.deepEqual(parsed.deletedParagraphIds, ["p0002"]);
  assert.deepEqual(parsed.movedParagraphIds, ["p0001"]);
  assert.equal(parsed.text,
    "تتناول الدراسة مشكلة البحث وأهميتها في ضوء مستجدات الموضوع.\r\nتهدف هذه الدراسة إلى بيان المسألة وتحليل أبعادها.\r\nمقدمة الدراسة.\r\nفقرة ثابتة ذات تغييرات متعقبة.");

  expectRejected(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0002", text: "محاولة تعديل فقرة محمية" },
    { paragraphId: "p0003" },
    { paragraphId: "p0004" }
  ], [], "combined"), source, { allowRewrite: true }), /الفقرة المحمية p0002/);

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
