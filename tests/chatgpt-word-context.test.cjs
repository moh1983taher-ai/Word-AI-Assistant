"use strict";

const assert = require("node:assert/strict");
const path = require("node:path");

const contextApi = require(path.join(__dirname, "..", "src", "taskpane", "chatgpt-word-context.js"));

function installWordMock(selectionText, documentText) {
  global.Word = {
    run: async function (callback) {
      const selection = {
        text: selectionText,
        load: function () {}
      };
      const body = {
        text: documentText,
        load: function () {}
      };
      const context = {
        document: {
          getSelection: function () { return selection; },
          body: body
        },
        sync: async function () {}
      };
      return callback(context);
    }
  };
}

async function main() {
  installWordMock("هذه فقرة محددة من المستند.", "النص الكامل للمستند.");
  const selection = await contextApi.capture("اشرح هذه الفقرة");
  assert.equal(selection.type, "selection");
  assert.equal(selection.text, "هذه فقرة محددة من المستند.");
  const selectedPrompt = contextApi.buildPrompt("اشرح هذه الفقرة", selection);
  assert.ok(selectedPrompt.includes("<<<BEGIN_WORD_CONTEXT>>>"));
  assert.ok(selectedPrompt.includes("هذه فقرة محددة من المستند."));
  assert.ok(selectedPrompt.includes("طلب الباحث:"));

  installWordMock("نص محدد", "مقدمة المستند\nالفصل الأول\nالخاتمة");
  const document = await contextApi.capture("حلّل المستند الحالي");
  assert.equal(document.type, "document");
  assert.equal(document.text, "مقدمة المستند\nالفصل الأول\nالخاتمة");

  installWordMock("", "لا ينبغي إرفاق المستند تلقائيًا");
  const noContext = await contextApi.capture("ما معنى هذا المصطلح؟");
  assert.equal(noContext.type, "none");
  assert.equal(contextApi.buildPrompt("ما معنى هذا المصطلح؟", noContext), "ما معنى هذا المصطلح؟");

  assert.equal(contextApi.requestsWholeDocument("لخّص المستند كاملًا"), true);
  assert.equal(contextApi.requestsWholeDocument("لخّص المستند"), true);
  assert.equal(contextApi.requestsWholeDocument("حلّل المستند"), true);
  assert.equal(contextApi.requestsWholeDocument("اقرأ الملف المفتوح"), true);
  assert.equal(contextApi.requestsWholeDocument("ما الفرق بين مصطلحين؟"), false);

  installWordMock("", "س".repeat(contextApi.limits.maxContextChars + 1));
  await assert.rejects(
    () => contextApi.capture("حلل المستند الحالي"),
    /يتجاوز نص المستند الحالي الحد المسموح/
  );

  const oversizedPromptContext = {
    type: "selection",
    label: "النص المحدد في Word",
    text: "س".repeat(contextApi.limits.maxPromptChars),
    characters: contextApi.limits.maxPromptChars
  };
  assert.throws(
    () => contextApi.buildPrompt("اشرح", oversizedPromptContext),
    /تجاوز السؤال مع سياق Word الحد الآمن/
  );

  delete global.Word;
  console.log("ChatGPT Word context tests passed.");
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
