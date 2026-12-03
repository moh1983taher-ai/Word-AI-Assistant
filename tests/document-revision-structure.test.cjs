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
      lockReason: item.lockReason || "",
      textLocked: Boolean(item.textLocked),
      textLockReason: item.textLockReason || "",
      deleteLocked: Boolean(item.deleteLocked),
      deleteLockReason: item.deleteLockReason || ""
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

function expectRejected(payload, source, pattern, requestOptions) {
  assert.throws(
    () => revision.parseStructureResponse(payload, source, requestOptions),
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
  assert.ok(request.userPrompt.includes("فقرة ثابتة ذات تغييرات متعقبة."),
    "locked paragraph text should be available to the model as read-only context");
  const lockedPayload = JSON.parse(request.userPrompt.split("<<<BEGIN_PARAGRAPHS>>>")[1]
    .split("<<<END_PARAGRAPHS>>>")[0]);
  assert.equal(lockedPayload.paragraphs[3].locked, true);
  assert.equal(lockedPayload.paragraphs[3].lockReason, "تغييرات متعقبة سابقة");
  assert.equal(lockedPayload.paragraphs[3].text, "فقرة ثابتة ذات تغييرات متعقبة.");
  assert.match(request.systemPrompt, /textLocked=true/);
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

  // Inline rich content can be moved intact, but its text and object must
  // not be rewritten or deleted. A spelling-proofing marker is not a lock.
  const richContent = capture([
    {
      text: "فقرة تحتوي على رابط.",
      textLocked: true,
      deleteLocked: true,
      textLockReason: "محتوى مضمّن يجب الحفاظ عليه",
      deleteLockReason: "محتوى مضمّن يجب الحفاظ عليه"
    },
    { text: "فقرة عادية." }
  ]);
  const richRequest = revision.buildStructureRequest(
    richContent,
    "انقل الفقرة الثانية قبل الأولى مع المحافظة على عناصرها."
  );
  const richPayload = JSON.parse(richRequest.userPrompt.split("<<<BEGIN_PARAGRAPHS>>>")[1]
    .split("<<<END_PARAGRAPHS>>>")[0]);
  assert.equal(richPayload.paragraphs[0].locked, false);
  assert.equal(richPayload.paragraphs[0].textLocked, true);
  assert.equal(richPayload.paragraphs[0].deleteLocked, true);
  assert.match(richRequest.systemPrompt, /textLocked=true/);
  assert.match(richRequest.systemPrompt, /deleteLocked=true/);

  const movedRichContent = revision.parseStructureResponse(response([
    { paragraphId: "p0002" },
    { paragraphId: "p0001" }
  ], []), richContent);
  assert.equal(movedRichContent.movedParagraphCount, 1,
    "a rich-content paragraph may move as a complete unchanged OOXML unit");
  expectRejected(response([
    { paragraphId: "p0002" },
    { paragraphId: "p0001", text: "فقرة الرابط بعد فقد عنصره." }
  ], []), richContent, /لا يجوز تعديل نص الفقرة المحمية/, {allowRewrite:true});
  expectRejected(response([
    { paragraphId: "p0002" }
  ], ["p0001"]), richContent, /رفض النظام حذف الفقرة المحمية/);

  const fixedAnchor = capture([
    {
      text: "فقرة مرتبطة بمرجع موضعي.",
      locked: true,
      textLocked: true,
      deleteLocked: true,
      lockReason: "مرجع أو عنصر مرتبط بموضع الفقرة"
    },
    { text: "فقرة أخرى." }
  ]);
  expectRejected(response([
    { paragraphId: "p0002" },
    { paragraphId: "p0001" }
  ], []), fixedAnchor, /لا يمكن نقل فقرة عبر حدّ الفقرة المحمية/);

  const largeSource = capture(Array.from({length: 230}, (_, index) => ({
    text: "فقرة طويلة رقم " + (index + 1) + " تتضمن شرحًا بحثيًا متكررًا لاختبار المستندات التي تتجاوز السقف السابق. ".repeat(3)
  })));
  const largeRequest = revision.buildStructureRequest(
    largeSource,
    "أعد ترتيب فقرات المستند مع المحافظة على تماسك الموضوع."
  );
  assert.equal(largeRequest.revision.paragraphCount, 230);
  assert.ok(largeRequest.revision.sourceCharacterCount > 42000);
  assert.equal(largeRequest.attachment, null,
    "large structural documents must not rely on ChatGPT file uploads");
  assert.equal(largeRequest.revision.usesInlineStructureData, true);
  const largeData = JSON.parse(largeRequest.userPrompt
    .split("<<<BEGIN_PARAGRAPHS>>>")[1]
    .split("<<<END_PARAGRAPHS>>>")[0]);
  assert.equal(largeData.paragraphs.length, 230);
  assert.equal(largeData.paragraphs[229].paragraphId, "p0230");
  assert.ok(largeRequest.userPrompt.includes("فقرة طويلة رقم 1"),
    "the entire large document must be included in one prompt");
  assert.ok(largeRequest.userPrompt.includes("فقرة طويلة رقم 230"),
    "the final paragraph must not be omitted");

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
  assert.equal(parsed.movedParagraphCount, 0);
  assert.deepEqual(parsed.deletedParagraphIds, ["p0002"]);
  assert.deepEqual(parsed.movedParagraphIds, [],
    "rewriting p0003 before p0001 does not require moving p0001 itself");
  assert.equal(parsed.text,
    "تتناول الدراسة مشكلة البحث وأهميتها في ضوء مستجدات الموضوع.\r\nتهدف هذه الدراسة إلى بيان المسألة وتحليل أبعادها.\r\nمقدمة الدراسة.\r\nفقرة ثابتة ذات تغييرات متعقبة.");

  expectRejected(response([
    { paragraphId: "p0001" },
    { paragraphId: "p0002" },
    { paragraphId: "p0003" },
    { paragraphId: "p0004", text: "محاولة تعديل فقرة محمية" }
  ], [], "combined"), source, /الفقرة المحمية p0004/, { allowRewrite: true });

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
