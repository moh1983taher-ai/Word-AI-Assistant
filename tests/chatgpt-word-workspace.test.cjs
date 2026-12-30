"use strict";

const assert = require("node:assert/strict");
const path = require("node:path");
const { webcrypto } = require("node:crypto");
if (!global.crypto) global.crypto = webcrypto;

const workspace = require(path.join(__dirname, "..", "src", "taskpane", "chatgpt-word-workspace.js"));

function xml(textValue, extra) {
  return '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:r><w:t>' + String(textValue).replace(/&/g, "&amp;").replace(/</g, "&lt;") +
    '</w:t></w:r>' + (extra || "") + '</w:p>';
}

function wrappedXml(value, extra) {
  return '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<w:body><w:p><w:r><w:t>' + String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;") +
    '</w:t></w:r>' + (extra || "") + '</w:p></w:body></w:document>';
}

function officePackageXml(value, extra, paragraphProperties, state) {
  const text = String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  let paragraphOpen = "<w:p";
  if (state && state.snapshotRsid) {
    paragraphOpen += ' w:rsidR="' + state.snapshotRsid +
      '" w14:paraId="' + String(state.snapshotParaId || state.snapshotRsid) +
      '" xmlns:w14="urn:word14"';
  }
  paragraphOpen += ">";
  const paragraph = paragraphOpen + (paragraphProperties || "") +
    "<w:r><w:t>" + text + "</w:t></w:r>" + (extra || "") + "</w:p>";
  return '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
      '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships></pkg:xmlData>' +
    '</pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
      '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<w:body>' + paragraph + '</w:body></w:document></pkg:xmlData>' +
    '</pkg:part>' +
  '</pkg:package>';
}

function mockParagraph(value, extra) {
  const item = {
    text: value,
    tableNestingLevel: 0,
    load() { return this; },
    getRange() {
      return {
        getOoxml() { return { value: wrappedXml(value, extra) }; },
        insertOoxml() {},
        insertText() {}
      };
    },
    delete() {},
    insertParagraph() {}
  };
  return item;
}

function mockParagraphWithXml(value, rawXml) {
  return {
    text: value,
    tableNestingLevel: 0,
    load() { return this; },
    getRange() {
      return {
        getOoxml() { return { value: rawXml }; },
        insertOoxml() {},
        insertText() {}
      };
    },
    delete() {},
    insertParagraph() {}
  };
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
        body: {
          paragraphs: collection(paragraphs),
          getRange() {
            return {
              text: "عنوان البحث\rالفقرة الأولى.\rالفقرة الثانية.\r",
              load() { return this; }
            };
          }
        },
        getSelection: () => selection
      },
      sync: async () => {}
    })
  };

  const whole = await workspace.capture({ scope: "document" });
  assert.equal(whole.engine, "chatgpt-word-workspace-v1");
  assert.equal(whole.targetType, "document");
  assert.equal(whole.paragraphs.length, 3);
  assert.ok(whole.paragraphs[0].ooxml.startsWith("<w:p"));
  assert.ok(whole.paragraphs[0].ooxml.includes("xmlns:w"));
  assert.equal(whole.originalText, "عنوان البحث\rالفقرة الأولى.\rالفقرة الثانية.");
  assert.equal(whole.paragraphs.every(p => p.positionVerified), true);
  assert.equal(whole.paragraphs[0].startOffset, 0);

  const selected = await workspace.capture({ scope: "selection" });
  assert.equal(selected.targetType, "selection");
  assert.equal(selected.targetStartIndex, 1);
  assert.equal(selected.paragraphs.length, 2);
  assert.equal(selected.paragraphs[0].id, "p00002");
}

async function testLocksUseOnlyMatchedParagraphXml() {
  const fullPackage =
    '<pkg:package><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
        '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>' +
          '<w:r><w:t>فقرة سليمة</w:t></w:r></w:p>' +
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>' +
      '</w:body><w:sectPr/></w:document></pkg:package>';
  const state = { items: [] };
  const paragraph = makeApplyParagraph("فقرة سليمة", state);
  paragraph.getOoxml = function () { return { value: fullPackage }; };
  state.items = [paragraph];
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  const body = {
    get paragraphs() { return collection(state.items); },
    getRange() {
      return {
        get text() { return state.items.map(item => item.text).join("\r") + "\r"; },
        load() { return this; }
      };
    }
  };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = {
    run: async callback => callback({
      document: { body, getSelection: () => selection },
      sync: async () => {}
    })
  };

  const captured = await workspace.capture({ scope: "document" });
  assert.equal(captured.paragraphs.length, 1);
  assert.equal(captured.paragraphs[0].locked, false);
  assert.equal(captured.paragraphs[0].textLocked, false);
  assert.equal(captured.paragraphs[0].deleteLocked, false);
  assert.equal(captured.paragraphs[0].lockReason, "");

  let packageGuardPrompt = "";
  let packageGuardAttachment = null;
  global.ChatGPTWordBridge = {
    preparePrompt: async (prompt, options) => {
      packageGuardPrompt = String(prompt || "");
      packageGuardAttachment = options && options.attachment;
      return {
        conversationUrl: "https://chatgpt.com/c/workspace-context-test",
        answer: JSON.stringify({
          status: "ready",
          paragraphs: [
            { paragraphId: captured.paragraphs[0].id, text: "صياغة جديدة." }
          ],
          deletedParagraphIds: []
        })
      };
    }
  };
  const packageGuardPrepared = await workspace.prepareRevision(
    "أعد صياغة الفقرة.",
    captured,
    { wordChatId: "multi-paragraph-package-guard" }
  );
  assert.ok(packageGuardPrompt.startsWith("<WORD_DOCUMENT_CONTEXT_REF>\n"));
  const contextReference = JSON.parse(packageGuardPrompt.match(/<WORD_DOCUMENT_CONTEXT_REF>\s*([\s\S]*?)\s*<\/WORD_DOCUMENT_CONTEXT_REF>/)[1]);
  assert.equal(contextReference.format, "researchtools-word-context-v1");
  assert.equal(contextReference.scope, "document");
  assert.equal(contextReference.paragraphCount, 1);
  assert.equal(contextReference.delivery, "inline");
  assert.equal(contextReference.transport, "inline");
  assert.ok(contextReference.versionId);
  assert.equal(packageGuardAttachment, null);
  const contextEnvelope = packageGuardPrompt.match(/<WORD_DOCUMENT_CONTEXT>\s*([\s\S]*?)\s*<\/WORD_DOCUMENT_CONTEXT>/)[1];
  const contextData = JSON.parse(contextEnvelope);
  assert.equal(contextData.format, "researchtools-word-context-v1");
  assert.equal(contextData.versionId, contextReference.versionId);
  assert.equal(contextData.paragraphs[0].paragraphId, captured.paragraphs[0].id);
  assert.equal(contextData.paragraphs[0].text, captured.paragraphs[0].text);
  assert.ok(!packageGuardPrompt.includes("نفّذ طلب الباحث على مستند Word"));
  assert.ok(!packageGuardPrompt.includes("محررًا أكاديميًا"));
  assert.ok(!packageGuardPrompt.includes("أعد صياغة الفقرة."));
  const packageGuardApplied = await workspace.applyRevision(packageGuardPrepared.documentRevision);
  assert.equal(packageGuardApplied.applied, true);
  assert.equal(state.items[0].text, "صياغة جديدة.");
  assert.equal(state.textReplacements.length, 1);

  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;

  const literalTabXml =
    '<pkg:package><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>قبل</w:t><w:tab/><w:t>بعد</w:t></w:r></w:p></w:body></w:document></pkg:package>';
  const tabParagraph = mockParagraphWithXml("قبل\\tبعد", literalTabXml);
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = {
    run: async callback => callback({
      document: {
        body: {
          paragraphs: collection([tabParagraph]),
          getRange() {
            return { text: "قبل\\tبعد\\r", load() { return this; } };
          }
        },
        getSelection: () => selection
      },
      sync: async () => {}
    })
  };
  const tabCaptured = await workspace.capture({ scope: "document" });
  assert.equal(tabCaptured.paragraphs[0].locked, false);
  assert.match(tabCaptured.paragraphs[0].lockReason, /حقل أو فاصل Word/);

  delete global.Word;
  delete global.Office;
}

async function testCaptureKeepsTextWhenOoxmlIsAmbiguous() {
  const first = mockParagraph("الفقرة الأولى.");
  const ambiguous = mockParagraphWithXml(
    "الفقرة ذات البنية الملتبسة.",
    '<pkg:package><w:p><w:r><w:t>مقطع بنيوي مختلف</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>مقطع آخر</w:t></w:r></w:p></pkg:package>'
  );
  const last = mockParagraph("الفقرة الأخيرة.");
  const paragraphs = [first, ambiguous, last];
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  const bodyText = paragraphs.map(p => p.text).join("\r") + "\r";
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = {
    run: async callback => callback({
      document: {
        body: {
          paragraphs: collection(paragraphs),
          getRange() {
            return { text: bodyText, load() { return this; } };
          }
        },
        getSelection: () => selection
      },
      sync: async () => {}
    })
  };

  const captured = await workspace.capture({ scope: "document" });
  assert.equal(captured.paragraphs.length, 3);
  assert.equal(captured.originalText, "الفقرة الأولى.\rالفقرة ذات البنية الملتبسة.\rالفقرة الأخيرة.");
  assert.equal(captured.paragraphs[1].text, "الفقرة ذات البنية الملتبسة.");
  assert.equal(captured.paragraphs[1].ooxml, "");
  assert.ok(captured.paragraphs[1].rawOoxml.includes("مقطع بنيوي مختلف"));
  assert.equal(captured.paragraphs[1].locked, false);
  assert.equal(captured.paragraphs[1].textLocked, false);
  assert.equal(captured.paragraphs[1].deleteLocked, false);
  assert.match(captured.paragraphs[1].lockReason, /تعذر تثبيت بنية الفقرة/);
  assert.equal(captured.paragraphs[0].locked, false);
  assert.equal(captured.paragraphs[2].locked, false);

  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: captured.paragraphs.map(p => ({ paragraphId: p.id })),
        deletedParagraphIds: []
      })
    })
  };
  const prepared = await workspace.prepareRevision(
    "راجع المستند.",
    captured,
    { wordChatId: "ambiguous-snapshot-test" }
  );
  assert.equal(
    prepared.documentRevision.workspace.documentParagraphs[1].rawOoxml,
    captured.documentParagraphs[1].rawOoxml
  );
  assert.equal(
    prepared.documentRevision.workspace.sourceParagraphs[1].rawOoxml,
    captured.paragraphs[1].rawOoxml
  );

  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;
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

function makeApplyParagraph(value, state, extra) {
  const paragraph = {
    currentText: value,
    currentFontColor: "#202020",
    extra: extra || "",
    tableNestingLevel: 0,
    load() { return this; },
    track() { return this; },
    getOoxml() {
      if (state) state.paragraphOoxmlCalls = (state.paragraphOoxmlCalls || 0) + 1;
      return {
        value: officePackageXml(
          paragraph.currentText,
          paragraph.extra,
          paragraph.paragraphProperties,
          state
        )
      };
    },
    getRange() {
      const font = {};
      Object.defineProperty(font, "color", {
        get() { return paragraph.currentFontColor; },
        set(value) {
          paragraph.currentFontColor = String(value);
          if (state) {
            state.fontColorUpdates = state.fontColorUpdates || [];
            state.fontColorUpdates.push({ text: paragraph.currentText, color: String(value) });
          }
        }
      });
      const range = {
        font,
        load() { return this; },
        getOoxml() {
          if (state) state.rangeOoxmlCalls = (state.rangeOoxmlCalls || 0) + 1;
          return {
            value: officePackageXml(
              paragraph.currentText,
              paragraph.extra,
              paragraph.paragraphProperties,
              state
            )
          };
        },
        insertText(nextText, location) {
          if (state) {
            state.textReplacements = state.textReplacements || [];
            state.textReplacements.push({ paragraph: paragraph.currentText, text: String(nextText), location });
          }
          if (location === "Replace") paragraph.currentText = String(nextText);
          return range;
        },
        insertOoxml(markup, location) {
          const packageText = String(markup || "");
          if (state) {
            state.insertedOoxml = state.insertedOoxml || [];
            state.insertedOoxml.push(packageText);
          }
          const found = Array.from(packageText.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g))
            .map(match => match[1].replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&"))
            .join("");
          if (location === "Replace") {
            paragraph.currentText = found;
            paragraph.extra = (packageText.match(/<w:(?:footnoteReference|endnoteReference)\b[^>]*\/?>/g) || []).join("");
            return paragraph.getRange();
          }
          const preservedFootnotes = (packageText.match(/<w:(?:footnoteReference|endnoteReference)\b[^>]*\/?>/g) || []).join("");
          const inserted = makeApplyParagraph(found, state, preservedFootnotes);
          const position = state.items.indexOf(paragraph) + (location === "After" ? 1 : 0);
          state.items.splice(position, 0, inserted);
          return inserted.getRange();
        },
        delete() {
          const index = state.items.indexOf(paragraph);
          if (index >= 0) state.items.splice(index, 1);
        }
      };
      Object.defineProperty(range, "text", { get() { return paragraph.currentText; } });
      return range;
    },
    insertParagraph(nextText, location) {
      const inserted = makeApplyParagraph(nextText, state);
      const position = state.items.indexOf(paragraph) + (location === "After" ? 1 : 0);
      state.items.splice(position, 0, inserted);
      return inserted;
    },
    delete() {
      const index = state.items.indexOf(paragraph);
      if (index >= 0) state.items.splice(index, 1);
    }
  };
  Object.defineProperty(paragraph, "text", { get() { return paragraph.currentText; } });
  return paragraph;
}

async function testRevisionTextIsMarkedRedOnly() {
  function installWord(state) {
    const paragraphs = {
      get items() { return state.items; },
      load() { return this; },
      track() { return this; }
    };
    const body = {
      paragraphs,
      getRange() {
        return {
          get text() { return state.items.map(item => item.text).join("\\r") + "\\r"; },
          load() { return this; }
        };
      }
    };
    const selection = { text: "", paragraphs: collection([]), load() { return this; } };
    global.Office = { context: { requirements: { isSetSupported: () => true } } };
    global.Word = {
      run: async callback => callback({
        document: { body, getSelection: () => selection },
        sync: async () => {}
      })
    };
  }

  const textState = { items: [] };
  textState.items = [
    makeApplyParagraph("فقرة ستعاد صياغتها.", textState),
    makeApplyParagraph("فقرة لم تتغير.", textState)
  ];
  textState.items[0].currentFontColor = "#008000";
  textState.items[1].currentFontColor = "#0000FF";
  installWord(textState);
  const captured = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: captured.paragraphs[0].id, text: "الصياغة الجديدة للفقرة." },
          { paragraphId: captured.paragraphs[1].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const prepared = await workspace.prepareRevision(
    "أعد صياغة الفقرة الأولى.",
    captured,
    { wordChatId: "red-rewrite-text-only-test" }
  );
  const applied = await workspace.applyRevision(prepared.documentRevision);
  assert.equal(applied.applied, true);
  assert.equal(textState.items[0].currentFontColor, "#FF0000");
  assert.equal(textState.items[1].currentFontColor, "#0000FF");
  assert.deepEqual(textState.fontColorUpdates, [
    { text: "الصياغة الجديدة للفقرة.", color: "#FF0000" }
  ]);

  const structureState = { items: [] };
  structureState.items = [
    makeApplyParagraph("مقدمة.", structureState),
    makeApplyParagraph("فقرة ستعاد صياغتها.", structureState),
    makeApplyParagraph("فقرة ثابتة.", structureState)
  ];
  structureState.items[0].currentFontColor = "#0066CC";
  structureState.items[1].currentFontColor = "#008000";
  structureState.items[2].currentFontColor = "#0000FF";
  installWord(structureState);
  const structureCapture = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: structureCapture.paragraphs[0].id },
          { paragraphId: structureCapture.paragraphs[1].id, text: "النص الجديد للفقرة الثانية." },
          { newParagraphId: "new-red-paragraph", text: "فقرة أضيفت حديثًا." },
          { paragraphId: structureCapture.paragraphs[2].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const structurePrepared = await workspace.prepareRevision(
    "أعد صياغة الفقرة الثانية وأضف فقرة جديدة بعدها.",
    structureCapture,
    { wordChatId: "red-rewrite-and-insert-test" }
  );
  const structureApplied = await workspace.applyRevision(structurePrepared.documentRevision);
  assert.equal(structureApplied.applied, true);
  assert.deepEqual(structureState.items.map(item => item.text), [
    "مقدمة.",
    "النص الجديد للفقرة الثانية.",
    "فقرة أضيفت حديثًا.",
    "فقرة ثابتة."
  ]);
  assert.deepEqual(structureState.items.map(item => item.currentFontColor), [
    "#0066CC",
    "#FF0000",
    "#FF0000",
    "#0000FF"
  ]);
  assert.deepEqual(structureState.fontColorUpdates.map(item => item.color), [
    "#FF0000",
    "#FF0000"
  ]);

  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;
}

async function testApplyAroundFixedFootnoteAnchor() {
  const state = { items: [] };
  state.items = [
    makeApplyParagraph("الفقرة الأولى.", state),
    makeApplyParagraph("فقرة ذات حاشية.", state, '<w:r><w:footnoteReference w:id="1"/></w:r>'),
    makeApplyParagraph("الفقرة الأخيرة.", state)
  ];
  const body = {};
  Object.defineProperty(body, "paragraphs", {
    get() {
      return {
        get items() { return state.items; },
        track() { state.collectionTracked = true; return this; },
        load() { return this; }
      };
    }
  });
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = {
    run: async callback => callback({
      document: { body: body, getSelection: () => selection },
      sync: async () => {}
    })
  };

  const captured = await workspace.capture({ scope: "document" });
  assert.equal(captured.paragraphs[1].locked, false);
  assert.equal(captured.paragraphs[1].textLocked, false);
  assert.equal(captured.paragraphs[1].deleteLocked, false);

  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: captured.paragraphs[0].id },
          { paragraphId: captured.paragraphs[1].id },
          { newParagraphId: "new-after-footnote", text: "فقرة أضيفت بعد موضع الحاشية." },
          { paragraphId: captured.paragraphs[2].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const prepared = await workspace.prepareRevision(
    "أضف فقرة توضيحية بعد الفقرة ذات الحاشية.",
    captured,
    { wordChatId: "workspace-apply-test" }
  );
  assert.equal(prepared.documentRevision.engine, "chatgpt-word-workspace-v1");
  const applied = await workspace.applyRevision(prepared.documentRevision);
  assert.equal(applied.applied, true);
  assert.equal(state.collectionTracked, true);
  assert.deepEqual(state.items.map(item => item.text), [
    "الفقرة الأولى.",
    "فقرة ذات حاشية.",
    "فقرة أضيفت بعد موضع الحاشية.",
    "الفقرة الأخيرة."
  ]);

  const protectedMoveState = { items: [] };
  protectedMoveState.items = [
    makeApplyParagraph("الفقرة الأولى.", protectedMoveState),
    makeApplyParagraph("فقرة ذات حاشية.", protectedMoveState, '<w:footnoteReference w:id="9"/>'),
    makeApplyParagraph("الفقرة الأخيرة.", protectedMoveState)
  ];
  const protectedMoveBody = {};
  Object.defineProperty(protectedMoveBody, "paragraphs", {
    get() {
      return {
        get items() { return protectedMoveState.items; },
        track() { protectedMoveState.collectionTracked = true; return this; },
        load() { return this; }
      };
    }
  });
  global.Word = {
    run: async callback => callback({
      document: { body: protectedMoveBody, getSelection: () => selection },
      sync: async () => {}
    })
  };
  const protectedMoveCapture = await workspace.capture({ scope: "document" });
  assert.equal(protectedMoveCapture.paragraphs[1].locked, false);
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: protectedMoveCapture.paragraphs[2].id },
          { paragraphId: protectedMoveCapture.paragraphs[1].id },
          { paragraphId: protectedMoveCapture.paragraphs[0].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const protectedMovePrepared = await workspace.prepareRevision(
    "أعد ترتيب الفقرات مع إبقاء فقرة الحاشية دون تعديل.",
    protectedMoveCapture,
    { wordChatId: "workspace-protected-move-test" }
  );
  assert.ok(protectedMovePrepared.documentRevision.movedParagraphIds.includes("p00002"));
  const protectedMoveApplied = await workspace.applyRevision(protectedMovePrepared.documentRevision);
  assert.equal(protectedMoveApplied.applied, true);
  assert.equal(protectedMoveState.collectionTracked, true);
  assert.ok(protectedMoveState.insertedOoxml && protectedMoveState.insertedOoxml.length > 0);
  protectedMoveState.insertedOoxml.forEach(markup => {
    assert.match(markup, /^<pkg:package\b/);
    assert.match(markup, /pkg:name="\/word\/document\.xml"/);
  });
  assert.deepEqual(protectedMoveState.items.map(item => item.text), [
    "الفقرة الأخيرة.",
    "فقرة ذات حاشية.",
    "الفقرة الأولى."
  ]);
  assert.match(
    protectedMoveState.items[1].extra,
    /footnoteReference/
  );

  const moveState = { items: [] };
  moveState.items = [
    makeApplyParagraph("المقدمة.", moveState),
    makeApplyParagraph("فقرة ستُحذف.", moveState),
    makeApplyParagraph("الخاتمة.", moveState)
  ];
  const moveBody = {};
  Object.defineProperty(moveBody, "paragraphs", {
    get() {
      return {
        get items() { return moveState.items; },
        track() { moveState.collectionTracked = true; return this; },
        load() { return this; }
      };
    }
  });
  global.Word = {
    run: async callback => callback({
      document: { body: moveBody, getSelection: () => selection },
      sync: async () => {}
    })
  };
  const moveCapture = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: moveCapture.paragraphs[2].id },
          { paragraphId: moveCapture.paragraphs[0].id }
        ],
        deletedParagraphIds: [moveCapture.paragraphs[1].id]
      })
    })
  };
  const movePrepared = await workspace.prepareRevision(
    "قدّم الخاتمة واحذف الفقرة المكررة.",
    moveCapture,
    { wordChatId: "workspace-move-test" }
  );
  assert.equal(movePrepared.documentRevision.movedParagraphCount, 1);
  assert.equal(movePrepared.documentRevision.deletedParagraphCount, 1);
  const moveApplied = await workspace.applyRevision(movePrepared.documentRevision);
  assert.equal(moveApplied.applied, true);
  assert.equal(moveState.collectionTracked, true);
  assert.deepEqual(moveState.items.map(item => item.text), ["الخاتمة.", "المقدمة."]);

  const deleteState = { items: [] };
  deleteState.items = [
    makeApplyParagraph("تبقى الأولى.", deleteState),
    makeApplyParagraph("تحذف الثانية.", deleteState),
    makeApplyParagraph("تبقى الثالثة.", deleteState)
  ];
  const deleteBody = {};
  Object.defineProperty(deleteBody, "paragraphs", {
    get() {
      return {
        get items() { return deleteState.items; },
        track() { deleteState.collectionTracked = true; return this; },
        load() { return this; }
      };
    }
  });
  global.Word = {
    run: async callback => callback({
      document: { body: deleteBody, getSelection: () => selection },
      sync: async () => {}
    })
  };
  const deleteCapture = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: deleteCapture.paragraphs[0].id },
          { paragraphId: deleteCapture.paragraphs[2].id }
        ],
        deletedParagraphIds: [deleteCapture.paragraphs[1].id]
      })
    })
  };
  const deletePrepared = await workspace.prepareRevision(
    "احذف الفقرة الثانية وحدها.",
    deleteCapture,
    { wordChatId: "workspace-delete-test" }
  );
  const deleteApplied = await workspace.applyRevision(deletePrepared.documentRevision);
  assert.equal(deleteApplied.applied, true);
  assert.equal(deleteState.collectionTracked, true);
  assert.deepEqual(deleteState.items.map(item => item.text), ["تبقى الأولى.", "تبقى الثالثة."]);

  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;
}


async function testSnapshotComparisonUsesStableWordMarkup() {
  const state = {
    items: [],
    snapshotRsid: "11111111",
    snapshotParaId: "11111111"
  };
  state.items = [
    makeApplyParagraph("المقدمة.", state),
    makeApplyParagraph("المتن.", state),
    makeApplyParagraph("الخاتمة.", state)
  ];
  const paragraphs = {
    get items() { return state.items; },
    load() { return this; },
    track() { state.collectionTracked = true; return this; }
  };
  const body = { paragraphs: paragraphs };
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = {
    run: async callback => callback({
      document: { body: body, getSelection: () => selection },
      sync: async () => {}
    })
  };

  const captured = await workspace.capture({ scope: "document" });
  state.snapshotRsid = "22222222";
  state.snapshotParaId = "22222222";
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: captured.paragraphs[2].id },
          { paragraphId: captured.paragraphs[1].id },
          { paragraphId: captured.paragraphs[0].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const prepared = await workspace.prepareRevision(
    "أعد ترتيب فقرات المستند.",
    captured,
    { wordChatId: "snapshot-word-metadata-test" }
  );
  const applied = await workspace.applyRevision(prepared.documentRevision);
  assert.equal(applied.applied, true);
  assert.deepEqual(state.items.map(item => item.text), [
    "الخاتمة.",
    "المتن.",
    "المقدمة."
  ]);

  const proofingState = { items: [] };
  proofingState.items = [
    makeApplyParagraph("فقرة مستقرة.", proofingState, '<w:proofErr w:type="spellStart"/>'),
    makeApplyParagraph("فقرة ثانية.", proofingState)
  ];
  const proofingParagraphs = {
    get items() { return proofingState.items; },
    load() { return this; }
  };
  const proofingBody = { paragraphs: proofingParagraphs };
  global.Word = {
    run: async callback => callback({
      document: { body: proofingBody, getSelection: () => selection },
      sync: async () => {}
    })
  };
  const proofingCapture = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: proofingCapture.paragraphs[0].id },
          { paragraphId: proofingCapture.paragraphs[1].id, text: "فقرة ثانية معدلة." }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const proofingPrepared = await workspace.prepareRevision(
    "عدّل الفقرة الثانية.",
    proofingCapture,
    { wordChatId: "snapshot-proofing-marker-test" }
  );
  proofingState.items[0].extra = '<w:proofErr w:type="spellEnd"/>';
  const proofingApplied = await workspace.applyRevision(proofingPrepared.documentRevision);
  assert.equal(proofingApplied.applied, true);
  assert.equal(proofingState.items[1].text, "فقرة ثانية معدلة.");
  assert.equal((proofingState.textReplacements || []).length, 1);
  assert.equal(proofingState.textReplacements[0].text, "فقرة ثانية معدلة.");

  const formattingState = { items: [] };
  formattingState.items = [
    makeApplyParagraph("عنوان أصلي.", formattingState),
    makeApplyParagraph("النص الأصلي.", formattingState)
  ];
  const formattingParagraphs = {
    get items() { return formattingState.items; },
    load() { return this; },
    track() { formattingState.collectionTracked = true; return this; }
  };
  const formattingBody = { paragraphs: formattingParagraphs };
  global.Word = {
    run: async callback => callback({
      document: { body: formattingBody, getSelection: () => selection },
      sync: async () => {}
    })
  };
  const formattingCapture = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: formattingCapture.paragraphs[0].id, text: "عنوان معدل." },
          { paragraphId: formattingCapture.paragraphs[1].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const formattingPrepared = await workspace.prepareRevision(
    "عدّل العنوان.",
    formattingCapture,
    { wordChatId: "snapshot-real-format-change-test" }
  );
  formattingState.items[0].paragraphProperties = '<w:pPr><w:jc w:val="center"/></w:pPr>';
  await assert.rejects(
    () => workspace.applyRevision(formattingPrepared.documentRevision),
    /تغير تنسيق أو بنية الفقرة p00001/
  );
  assert.deepEqual(formattingState.items.map(item => item.text), [
    "عنوان أصلي.",
    "النص الأصلي."
  ]);

  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;
}


async function testAmbiguousOoxmlEnvelopeDoesNotBlockApply() {
  function buildState() {
    const state = {
      items: [],
      envelopeMarker: "<!-- package snapshot one -->"
    };
    const ambiguous = makeApplyParagraph("فقرة ذات بنية ملتبسة.", state);
    const originalGetRange = ambiguous.getRange.bind(ambiguous);
    ambiguous.getRange = function () {
      const range = originalGetRange();
      range.getOoxml = function () {
        const packageXml =
          '<pkg:package xmlns:pkg="urn:package">' +
            '<pkg:part><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
              '<w:body>' +
                xml(ambiguous.currentText) +
                xml(ambiguous.currentText) +
              '</w:body></w:document></pkg:part>' +
            state.envelopeMarker +
          '</pkg:package>';
        return { value: packageXml };
      };
      return range;
    };
    ambiguous.getOoxml = function () {
      return ambiguous.getRange().getOoxml();
    };
    state.items = [
      ambiguous,
      makeApplyParagraph("فقرة قابلة للتعديل.", state)
    ];
    return state;
  }

  function installWord(state) {
    const paragraphs = {
      get items() { return state.items; },
      track() { return this; },
      load() { return this; }
    };
    const body = {
      paragraphs: paragraphs,
      getRange() {
        return {
          get text() { return state.items.map(item => item.text).join("\r") + "\r"; },
          load() { return this; }
        };
      }
    };
    const selection = { text: "", paragraphs: collection([]), load() { return this; } };
    global.Office = { context: { requirements: { isSetSupported: () => true } } };
    global.Word = {
      run: async callback => callback({
        document: { body: body, getSelection: () => selection },
        sync: async () => {}
      })
    };
  }

  const state = buildState();
  // Word can return a package containing neighbouring content while still
  // exposing the target paragraph's text separately. Text rewriting must
  // not depend on the package containing one paragraph only.
  const editable = state.items[1];
  editable.getOoxml = function () {
    const first = officePackageXml("فقرة مجاورة داخل الحزمة.", "", "", state);
    return {
      value: first.replace(
        "</w:body>",
        "<w:p><w:r><w:t>فقرة قابلة للتعديل.</w:t></w:r></w:p></w:body>"
      )
    };
  };
  installWord(state);
  const captured = await workspace.capture({ scope: "document" });
  assert.equal(captured.paragraphs[0].ooxml, "");
  assert.equal(captured.paragraphs[0].locked, false);
  // The paragraph-specific getOoxml behavior is tested separately.

  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: captured.paragraphs[0].id },
          { paragraphId: captured.paragraphs[1].id, text: "فقرة معدلة." }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const prepared = await workspace.prepareRevision(
    "عدّل الفقرة الثانية فقط.",
    captured,
    { wordChatId: "ambiguous-ooxml-envelope-test" }
  );
  state.envelopeMarker = "<!-- package snapshot two -->";
  const applied = await workspace.applyRevision(prepared.documentRevision);
  assert.equal(applied.applied, true);
  assert.equal(state.items[0].text, "فقرة ذات بنية ملتبسة.");
  assert.equal(state.items[1].text, "فقرة معدلة.");
  assert.equal((state.textReplacements || []).length, 1);
  assert.equal(state.textReplacements[0].text, "فقرة معدلة.");

  const changedTextState = buildState();
  installWord(changedTextState);
  const changedTextCapture = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: changedTextCapture.paragraphs[0].id },
          { paragraphId: changedTextCapture.paragraphs[1].id, text: "فقرة معدلة." }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const changedTextPrepared = await workspace.prepareRevision(
    "عدّل الفقرة الثانية فقط.",
    changedTextCapture,
    { wordChatId: "ambiguous-ooxml-real-text-change-test" }
  );
  changedTextState.items[0].currentText = "تغير نص الفقرة المحمية.";
  await assert.rejects(
    () => workspace.applyRevision(changedTextPrepared.documentRevision),
    /تغير نص الفقرة p00001/
  );
  assert.equal(changedTextState.items[1].text, "فقرة قابلة للتعديل.");

  const moveState = buildState();
  installWord(moveState);
  const moveCapture = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: moveCapture.paragraphs[1].id },
          { paragraphId: moveCapture.paragraphs[0].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const movePrepared = await workspace.prepareRevision(
    "بدّل ترتيب الفقرتين.",
    moveCapture,
    { wordChatId: "ambiguous-ooxml-move-protection-test" }
  );
  await assert.rejects(
    () => workspace.applyRevision(movePrepared.documentRevision),
    /تعذر نقل الفقرة p00001 لأن Word لم يوفر بنية OOXML فريدة يمكن تثبيتها/
  );
  assert.deepEqual(moveState.items.map(item => item.text), [
    "فقرة ذات بنية ملتبسة.",
    "فقرة قابلة للتعديل."
  ]);

  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;
}


async function testMoveParagraphFromMultiParagraphOoxmlPackage() {
  const state = { items: [] };
  state.items = [
    makeApplyParagraph("فقرة رابط قابلة للنقل.", state),
    makeApplyParagraph("المقدمة.", state),
    makeApplyParagraph("الخاتمة.", state)
  ];

  const targetPackage =
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/[Content_Types].xml" pkg:contentType="application/xml">' +
        '<pkg:xmlData><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
        '</Types></pkg:xmlData>' +
      '</pkg:part>' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
        '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rIdRoot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
        '</Relationships></pkg:xmlData>' +
      '</pkg:part>' +
      '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
        '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
          '<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/reference" TargetMode="External"/>' +
        '</Relationships></pkg:xmlData>' +
      '</pkg:part>' +
      '<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">' +
        '<pkg:xmlData><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="Heading 2"/></w:style>' +
        '</w:styles></pkg:xmlData>' +
      '</pkg:part>' +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          '<w:body>' +
            '<w:p><w:r><w:t>فقرة سابقة داخل الحزمة.</w:t></w:r></w:p>' +
            '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:hyperlink r:id="rIdLink"><w:r><w:t>فقرة رابط قابلة للنقل.</w:t></w:r></w:hyperlink></w:p>' +
            '<w:p><w:r><w:t>فقرة لاحقة داخل الحزمة.</w:t></w:r></w:p>' +
            '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>' +
          '</w:body></w:document></pkg:xmlData>' +
      '</pkg:part>' +
    '</pkg:package>';

  const movingParagraph = state.items[0];
  movingParagraph.getOoxml = function () {
    return { value: targetPackage };
  };

  const paragraphs = {
    get items() { return state.items; },
    load() { return this; },
    track() { return this; }
  };
  const body = {
    paragraphs,
    getRange() {
      return {
        get text() { return state.items.map(item => item.text).join("\r") + "\r"; },
        load() { return this; }
      };
    }
  };
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = {
    run: async callback => callback({
      document: { body, getSelection: () => selection },
      sync: async () => {}
    })
  };

  const captured = await workspace.capture({ scope: "document" });
  assert.equal(captured.paragraphs[0].text, "فقرة رابط قابلة للنقل.");
  assert.ok(captured.paragraphs[0].ooxml.includes("rIdLink"));
  assert.equal(captured.paragraphs[0].locked, false);
  assert.equal(captured.paragraphs[0].textLocked, false);
  assert.equal(captured.paragraphs[0].deleteLocked, false);

  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: captured.paragraphs[1].id },
          { paragraphId: captured.paragraphs[0].id },
          { paragraphId: captured.paragraphs[2].id }
        ],
        deletedParagraphIds: []
      })
    })
  };
  const prepared = await workspace.prepareRevision(
    "قدّم فقرة الرابط إلى بداية النطاق.",
    captured,
    { wordChatId: "multi-paragraph-ooxml-move-test" }
  );
  const applied = await workspace.applyRevision(prepared.documentRevision);
  assert.equal(applied.applied, true);
  assert.deepEqual(state.items.map(item => item.text), [
    "المقدمة.",
    "فقرة رابط قابلة للنقل.",
    "الخاتمة."
  ]);

  assert.equal(state.insertedOoxml.length, 1);
  const insertedPackage = state.insertedOoxml[0];
  assert.match(insertedPackage, /pkg:name="\/word\/document\.xml"/);
  assert.match(insertedPackage, /pkg:name="\/word\/styles\.xml"/);
  assert.match(insertedPackage, /pkg:name="\/word\/_rels\/document\.xml\.rels"/);
  assert.match(insertedPackage, /rIdLink/);
  assert.match(insertedPackage, /https:\/\/example\.com\/reference/);
  assert.match(insertedPackage, /w:pStyle w:val="Heading2"/);
  assert.doesNotMatch(insertedPackage, /<w:sectPr>/,
    "document-level section properties must not travel with an ordinary paragraph");
  assert.equal((insertedPackage.match(/<w:p\b/g) || []).length, 1);
  assert.ok(insertedPackage.includes("فقرة رابط قابلة للنقل."));
  assert.ok(!insertedPackage.includes("فقرة سابقة داخل الحزمة."));
  assert.ok(!insertedPackage.includes("فقرة لاحقة داخل الحزمة."));

  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;
}

async function testParagraphGetOoxmlIsPreferred() {
  const state = { items: [], paragraphOoxmlCalls: 0, rangeOoxmlCalls: 0 };
  const paragraph = makeApplyParagraph("فقرة الهدف.", state);
  const originalRange = paragraph.getRange.bind(paragraph);
  paragraph.getRange = function () {
    const range = originalRange();
    range.getOoxml = function () {
      state.rangeOoxmlCalls += 1;
      return {
        value: officePackageXml("فقرة مجاورة.", "", "", state).replace(
          "</w:body>",
          "<w:p><w:r><w:t>فقرة الهدف.</w:t></w:r></w:p></w:body>"
        )
      };
    };
    return range;
  };
  state.items = [paragraph];
  const paragraphs = {
    get items() { return state.items; },
    load() { return this; }
  };
  const body = {
    paragraphs,
    getRange() {
      return {
        text: "فقرة الهدف.",
        load() { return this; }
      };
    }
  };
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = {
    run: async callback => callback({
      document: { body, getSelection: () => selection },
      sync: async () => {}
    })
  };
  const captured = await workspace.capture({ scope: "document" });
  assert.equal(captured.paragraphs.length, 1);
  assert.equal(captured.paragraphs[0].text, "فقرة الهدف.");
  assert.equal(captured.paragraphs[0].locked, false);
  assert.equal(state.paragraphOoxmlCalls, 1);
  assert.equal(state.rangeOoxmlCalls, 0);
  delete global.Word;
  delete global.Office;
}

async function testReattachesMissingCachedContextOnce() {
  const captured = sampleCapture();
  const calls = [];
  let confirmed = false;
  global.ChatGPTWordBridge = {
    preparePrompt: async (prompt, options) => {
      calls.push({ prompt, options });
      if (calls.length === 1) {
        return { answer: JSON.stringify({ status: "context_missing" }) };
      }
      return {
        conversationUrl: "https://chatgpt.com/c/context-recovery",
        answer: JSON.stringify({
          status: "ready",
          paragraphs: captured.paragraphs.map(p => ({ paragraphId: p.id })),
          deletedParagraphIds: []
        })
      };
    }
  };
  const context = {
    format: "researchtools-word-context-v1",
    versionId: "context-version-1",
    fileName: "word-document-context-context-version-1.txt",
    mimeType: "text/plain",
    content: "<WORD_DOCUMENT_CONTEXT>\n{}\n</WORD_DOCUMENT_CONTEXT>"
  };
  const reused = {
    context,
    delivery: "reused",
    prompt: "<WORD_DOCUMENT_CONTEXT_REF>\n{}\n</WORD_DOCUMENT_CONTEXT_REF>",
    attachment: null
  };
  const result = await workspace.prepareRevision(
    "راجع المستند.",
    captured,
    {
      wordChatId: "context-recovery-test",
      contextDelivery: reused,
      onContextMissing: async delivery => Object.assign({}, delivery, {
        delivery: "inline",
        prompt: "<WORD_DOCUMENT_CONTEXT_REF>\n" +
          JSON.stringify({ delivery: "inline" }) +
          "\n</WORD_DOCUMENT_CONTEXT_REF>",
        attachment: null
      }),
      onContextConfirmed: async delivery => {
        confirmed = delivery.delivery === "inline";
      }
    }
  );
  assert.equal(result.ready, true);
  assert.equal(calls.length, 2);
  assert.equal(calls[0].options.attachment, null);
  assert.equal(calls[1].options.attachment, null);
  assert.ok(calls[1].prompt.includes(context.content));
  assert.equal(confirmed, true);
  delete global.ChatGPTWordBridge;
}


async function testEditorialAdvisoriesAllowChanges() {
  const state = { items: [] };
  state.items = [
    makeApplyParagraph("عنوان", state),
    makeApplyParagraph("نص ذو حاشية.", state, '<w:r><w:footnoteReference w:id="7"/></w:r>'),
    makeApplyParagraph("", state),
    makeApplyParagraph("نص ذو تعليق.", state, '<w:commentRangeStart w:id="2"/><w:commentRangeEnd w:id="2"/>'),
    makeApplyParagraph("خاتمة", state)
  ];
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  const body = {
    paragraphs: {
      get items() { return state.items; },
      track() { return this; },
      load() { return this; }
    },
    getRange() {
      return {
        get text() { return state.items.map(p => p.text).join("\r") + "\r"; },
        load() { return this; }
      };
    }
  };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = { run: async callback => callback({
    document: { body, getSelection: () => selection },
    sync: async () => {}
  }) };
  const captured = await workspace.capture({ scope: "document" });
  assert.equal(captured.paragraphs[1].deleteLocked, false);
  assert.match(captured.paragraphs[1].editWarning, /إحالة حاشية/);
  assert.equal(captured.paragraphs[2].deleteLocked, false);
  assert.equal(captured.paragraphs[2].editWarning, "");
  const file = await workspace.buildDocumentContext(captured);
  assert.ok(file.content.includes('"editWarning"'));
  global.ChatGPTWordBridge = {
    preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: "p00001" },
          { paragraphId: "p00004", text: "نص محرر." },
          { newParagraphId: "new-1", text: "فقرة جديدة." },
          { paragraphId: "p00005" }
        ],
        deletedParagraphIds: ["p00002", "p00003"]
      })
    })
  };
  const prepared = await workspace.prepareRevision(
    "احذف الفقرة ذات الحاشية والفقرة الفارغة، وحرر فقرة التعليق وأضف فقرة.",
    captured, { wordChatId: "advisory-apply-test" }
  );
  assert.equal(prepared.documentRevision.protectedParagraphCount, 0);
  assert.equal(prepared.documentRevision.editWarnings.length, 2);
  assert.match(prepared.answer, /p00002.*إحالة حاشية/);
  assert.match(prepared.answer, /p00004.*تعليق/);
  assert.equal(state.items.length, 5);
  const applied = await workspace.applyRevision(prepared.documentRevision);
  assert.equal(applied.applied, true);
  assert.deepEqual(state.items.map(p => p.text), ["عنوان", "نص محرر.", "فقرة جديدة.", "خاتمة"]);

  // Text-only edits must also bypass the former editorial lock.
  const second = await workspace.capture({ scope: "document" });
  global.ChatGPTWordBridge.preparePrompt = async () => ({
    answer: JSON.stringify({
      status: "ready",
      paragraphs: second.paragraphs.map(p => p.id === "p00002"
        ? { paragraphId: p.id, text: "صياغة نهائية." }
        : { paragraphId: p.id }),
      deletedParagraphIds: []
    })
  });
  const rewritten = await workspace.prepareRevision("أعد صياغة الفقرة الثانية.", second,
    { wordChatId: "advisory-text-test" });
  assert.equal(rewritten.documentRevision.structureChanged, false);
  assert.equal((await workspace.applyRevision(rewritten.documentRevision)).applied, true);
  assert.equal(state.items[1].text, "صياغة نهائية.");
  delete global.Word;
  delete global.Office;
  delete global.ChatGPTWordBridge;
}

async function testStructuralApplyVerifiesLayoutBeforeRemoval() {
  async function runCase(mode) {
    const state = { items: [], deletes: [], originalRangeReplacements: 0 };
    state.items = ["فقرة أ", "فقرة ب", "فقرة ج", "فقرة د"].map(value =>
      makeApplyParagraph(value, state));
    const originals = state.items.slice();
    let skippedNativeBatch = 0, importCalls = 0;
    originals.forEach(paragraph => {
      const del = paragraph.delete.bind(paragraph);
      paragraph.delete = () => { state.deletes.push(paragraph.currentText); del(); };
      const get = paragraph.getRange.bind(paragraph);
      paragraph.getRange = function(location) {
        const range = get(location);
        range.insertOoxml = function() {
          throw new Error("Do not import OOXML into the range of an original anchor");
        };
        return range;
      };
      const create = paragraph.insertParagraph.bind(paragraph);
      paragraph.insertParagraph = function(value, where) {
        if (mode === "native-batch-noop" && skippedNativeBatch++ < 2) return null;
        if (mode === "native-batch-partial" && skippedNativeBatch++ === 1) return null;
        const slot = create(value, where);
        if (mode === "native-batch-reordered" && skippedNativeBatch++ === 1) {
          const index = state.items.indexOf(slot);
          const adjacent = index - 1;
          [state.items[adjacent], state.items[index]] = [state.items[index], state.items[adjacent]];
        }
        const getSlotRange = slot.getRange.bind(slot);
        slot.getRange = function(location) {
          const range = getSlotRange(location);
          const insert = range.insertOoxml;
          range.insertOoxml = function(markup, where) {
            assert.equal(where, "Replace");
            importCalls++;
            const importedMarker = slot.currentText;
            assert.ok(importedMarker.startsWith("RESEARCHTOOLS_WORD_MOVE_"));
            if (mode === "unfilled-slot" || (mode === "retry-content" && location === "Whole")) return range;
            const inserted = insert.call(range, markup, where);
            if (mode === "extra-paragraph" || mode === "unsafe-extra") {
              state.items.splice(state.items.indexOf(slot) + 1, 0,
                makeApplyParagraph("", state, mode === "unsafe-extra" ? '<w:footnoteReference w:id="8"/>' : ""));
            }
            if (mode === "residual-marker") {
              state.items.splice(state.items.indexOf(slot) + 1, 0, makeApplyParagraph(importedMarker, state));
            }
            if (mode === "corruption") originals[2].currentText = "تغير غير مقصود";
            inserted.insertText = function() {
              state.originalRangeReplacements++;
              throw new Error("Returned OOXML range includes paragraph boundary");
            };
            return inserted;
          };
          return range;
        };
        return slot;
      };
    });
    const body = {
      get paragraphs() {
        return {
          get items() { return state.items; },
          track() { return this; },
          load() { return this; }
        };
      },
      getRange() {
        return {
          get text() { return state.items.map(p => p.text).join("\r") + "\r"; },
          load() { return this; }
        };
      }
    };
    const selection = { text: "", paragraphs: collection([]), load() { return this; } };
    global.Office = { context: { requirements: { isSetSupported: () => true } } };
    global.Word = { run: async callback => callback({
      document: { body, getSelection: () => selection },
      sync: async () => {}
    }) };
    const captured = await workspace.capture({ scope: "document" });
    global.ChatGPTWordBridge = { preparePrompt: async () => ({
      answer: JSON.stringify({
        status: "ready",
        paragraphs: [
          { paragraphId: captured.paragraphs[1].id },
          { paragraphId: captured.paragraphs[0].id, text: "فقرة أ بعد النقل والتحرير" },
          { newParagraphId: "new-1", text: "إضافة" },
          { paragraphId: captured.paragraphs[2].id }
        ],
        deletedParagraphIds: [captured.paragraphs[3].id]
      })
    }) };
    const prepared = await workspace.prepareRevision("انقل وحرر وأضف واحذف.", captured,
      { wordChatId: "staged-apply-" + mode });
    if (mode === "unsafe-extra" || mode === "corruption" || mode === "unfilled-slot") {
      await assert.rejects(() => workspace.applyRevision(prepared.documentRevision), failure => {
        assert.equal(failure.partialApply, true);
        assert.match(failure.message, /لم تُحذف الفقرات الأصلية/);
        assert.match(failure.message, /عدد الفقرات المتوقع.*الفعلي/);
        return true;
      });
      assert.deepEqual(state.deletes, []);
      assert.ok(originals.every(p => state.items.includes(p)));
      if (mode === "unfilled-slot") assert.ok(state.items.every(p => !p.text.includes("RESEARCHTOOLS_WORD_MOVE_")));
    } else {
      const applied = await workspace.applyRevision(prepared.documentRevision);
      assert.equal(applied.applied, true);
      assert.deepEqual(state.items.map(p => p.text),
        ["فقرة ب", "فقرة أ بعد النقل والتحرير", "إضافة", "فقرة ج"]);
      assert.deepEqual(state.deletes, ["فقرة د", "فقرة أ"]);
      assert.equal(state.items[1].currentFontColor, "#FF0000");
      assert.equal(state.items[2].currentFontColor, "#FF0000");
      assert.equal(importCalls, mode === "retry-content" ? 2 : 1);
      assert.ok(state.items.every(p => !p.text.includes("RESEARCHTOOLS_WORD_MOVE_")));
    }
    assert.equal(state.originalRangeReplacements, 0,
      "Never replace the OOXML insertion range itself");
    delete global.Word;
    delete global.Office;
    delete global.ChatGPTWordBridge;
  }
  for (const mode of ["normal", "extra-paragraph", "residual-marker", "retry-content",
    "native-batch-noop", "native-batch-partial", "native-batch-reordered", "unsafe-extra", "corruption", "unfilled-slot"]) await runCase(mode);
}

async function testRetainedTerminalEmptyParagraph() {
  async function runCase(mode) {
    const state = { items: [] };
    state.items = Array.from({ length: 88 }, (_, i) =>
      makeApplyParagraph(i === 87 ? "" : "فقرة " + (i + 1), state));
    const terminal = state.items[87];
    const remove = terminal.delete.bind(terminal);
    terminal.delete = () => {
      remove();
      // Reproduce Word retaining its final paragraph after deleting it.
      if (mode === "empty") state.items.push(makeApplyParagraph("", state));
      if (mode === "nonempty") state.items.push(makeApplyParagraph("نص غير مخطط له", state));
      if (mode === "internal") state.items.splice(10, 0, makeApplyParagraph("", state));
      if (mode === "multiple") state.items.push(makeApplyParagraph("", state), makeApplyParagraph("", state));
      if (mode === "changed") {
        state.items[0].currentText = "نص مختلف";
        state.items.push(makeApplyParagraph("", state));
      }
    };
    const body = {
      get paragraphs() {
        return {
          get items() { return state.items; },
          track() { return this; },
          load() { return this; }
        };
      },
      getRange() {
        return {
          get text() { return state.items.map(p => p.text).join("\r") + "\r"; },
          load() { return this; }
        };
      }
    };
    const selection = { text: "", paragraphs: collection([]), load() { return this; } };
    global.Office = { context: { requirements: { isSetSupported: () => true } } };
    global.Word = { run: async callback => callback({
      document: { body, getSelection: () => selection },
      sync: async () => {}
    }) };
    try {
      const captured = await workspace.capture({ scope: "document" });
      global.ChatGPTWordBridge = { preparePrompt: async () => ({
        answer: JSON.stringify({
          status: "ready",
          paragraphs: captured.paragraphs.slice(0, 87).map((p, index) =>
            index === 0 ? { paragraphId: p.id, text: "الفقرة الأولى المعدلة" } : { paragraphId: p.id }),
          deletedParagraphIds: [captured.paragraphs[87].id]
        })
      }) };
      const prepared = await workspace.prepareRevision("حرر الفقرة الأولى واحذف الفقرة الختامية.", captured,
        { wordChatId: "terminal-empty-" + mode });
      if (mode === "empty" || mode === "exact") {
        const result = await workspace.applyRevision(prepared.documentRevision);
        assert.equal(result.applied, true);
        assert.equal(result.terminalEmptyParagraphRetained, mode === "empty");
        assert.equal(state.items.length, mode === "empty" ? 88 : 87);
        assert.deepEqual(state.items.slice(0, 87).map(p => p.text),
          ["الفقرة الأولى المعدلة", ...Array.from({ length: 86 }, (_, i) => "فقرة " + (i + 2))]);
        assert.equal(state.items[0].currentFontColor, "#FF0000");
        if (mode === "empty") assert.equal(state.items[87].text, "");
      } else {
        await assert.rejects(() => workspace.applyRevision(prepared.documentRevision), failure => {
          assert.equal(failure.partialApply, true);
          assert.match(failure.message, /لم يطابق المستند الناتج خطة المعاينة كاملة/);
          return true;
        });
      }
    } finally {
      delete global.Word;
      delete global.Office;
      delete global.ChatGPTWordBridge;
    }
  }
  for (const mode of ["empty", "exact", "nonempty", "internal", "multiple", "changed"]) {
    await runCase(mode);
  }
}

async function testNativeTextMessagePartitioning() {
  const versionId = "test-version";
  const paragraphs = [
    { paragraphId: "p00001", index: 0, text: "فقرة أولى " + "نص ".repeat(12000) },
    { paragraphId: "p00002", index: 1, text: "فقرة ثانية " + "كلمة ".repeat(12000) },
    { paragraphId: "p00003", index: 2, text: "نص طويل " + "عبارة ".repeat(25000) + "خاتمة 😀" }
  ];
  const data = { format: "researchtools-word-context-v1", versionId,
    scope: "document", paragraphCount: paragraphs.length, paragraphs };
  const context = { versionId, content: "<WORD_DOCUMENT_CONTEXT>\n" +
    JSON.stringify(data, null, 2) + "\n</WORD_DOCUMENT_CONTEXT>" };
  const delivery = { context, delivery: "inline", conversationUrl: "https://chatgpt.com/c/text-test" };
  const prompt = "طلب الباحث: أعد صياغة المستند.";
  const messages = workspace.textContextMessages(prompt, delivery);
  assert.ok(messages.length > 2);
  assert.ok(messages.every(message => (message.match(/\S+/gu) || []).length <= 22000));
  assert.ok(messages.every(message => Buffer.byteLength(message) <= 1990000));
  assert.ok(messages[messages.length - 1].includes(prompt));
  const decoded = messages.map(message =>
    JSON.parse(message.match(/<WORD_DOCUMENT_CONTEXT>\s*([\s\S]*?)\s*<\/WORD_DOCUMENT_CONTEXT>/)[1]));
  decoded.forEach((part, index) => {
    assert.equal(part.partIndex, index + 1);
    assert.equal(part.partCount, decoded.length);
    assert.equal(part.versionId, versionId);
    assert.equal(part.paragraphCount, paragraphs.length);
  });
  const items = decoded.flatMap(part => part.paragraphs);
  for (const paragraph of paragraphs) {
    const pieces = items.filter(item => item.paragraphId === paragraph.paragraphId);
    assert.equal(pieces.map(item => item.text).join(""), paragraph.text);
    let offset = 0;
    for (const piece of pieces) {
      if (piece.textFragment) {
        assert.equal(piece.textOffset, offset);
        assert.equal(piece.textLength, paragraph.text.length);
      }
      offset += piece.text.length;
    }
  }
  assert.ok(items.some(item => item.textFragment));
  assert.ok(!items.filter(item => item.paragraphId !== "p00003").some(item => item.textFragment));
  const calls = [];
  const bridge = {
    preparePrompt: async (message, options) => {
      calls.push({ message, options });
      const part = JSON.parse(message.match(/<WORD_DOCUMENT_CONTEXT>\s*([\s\S]*?)\s*<\/WORD_DOCUMENT_CONTEXT>/)[1]);
      return { conversationUrl: delivery.conversationUrl,
        answer: part.partIndex < part.partCount
          ? JSON.stringify({ status: "context_part_received", versionId, part: part.partIndex })
          : "اكتمل النقل" };
    }
  };
  const response = await workspace.sendContextPrompt(bridge, prompt, delivery, { wordChatId: "test" });
  assert.equal(response.answer, "اكتمل النقل");
  assert.equal(calls.length, messages.length);
  assert.ok(calls.every(call => call.options.attachment === null));
  let attempts = 0;
  await assert.rejects(() => workspace.sendContextPrompt({
    preparePrompt: async () => {
      attempts++;
      return { conversationUrl: delivery.conversationUrl,
        answer: JSON.stringify({ status: "context_part_received", versionId: "wrong-version", part: 1 }) };
    }
  }, prompt, delivery, { wordChatId: "test" }), /لم يؤكد ChatGPT استلام الجزء/);
  assert.equal(attempts, 1);
  assert.deepEqual(workspace.textContextMessages(prompt, { ...delivery, delivery: "reused" }), [prompt]);
}

async function testOmittedParagraphsAndConflictRecovery() {
  const state = { items: [] };
  state.items = Array.from({ length: 88 }, (_, i) =>
    makeApplyParagraph("فقرة " + (i + 1), state,
      i === 55 ? '<w:r><w:footnoteReference w:id="7"/></w:r>' : ""));
  const retained = state.items[55];
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  const body = {
    get paragraphs() {
      return {
        get items() { return state.items; },
        track() { return this; },
        load() { return this; }
      };
    },
    getRange() {
      return {
        get text() { return state.items.map(p => p.text).join("\r") + "\r"; },
        load() { return this; }
      };
    }
  };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = { run: async callback => callback({
    document: { body, getSelection: () => selection },
    sync: async () => {}
  }) };
  try {
    const captured = await workspace.capture({ scope: "document" });
    const ctx = await workspace.buildDocumentContext(captured);
    const omittedId = "p00056";
    const deletedIds = [32, 33, 35, 37, 50, 55, 57, 88].map(n => "p" + String(n).padStart(5, "0"));
    const submitted = {
      status: "ready", versionId: ctx.versionId,
      paragraphs: captured.paragraphs
        .filter(p => p.id !== omittedId && !deletedIds.includes(p.id))
        .map(p => p.id === "p00007" ? { paragraphId: p.id, text: "نص محرر" } : { paragraphId: p.id })
        .concat(Array.from({ length: 38 }, (_, i) => ({ newParagraphId: "new-" + (i + 1), text: "إضافة " + (i + 1) }))),
      deletedParagraphIds: deletedIds
    };
    const plan = workspace.validatePlan(JSON.stringify(submitted), captured);
    assert.deepEqual(plan.retainedOmittedParagraphIds, [omittedId]);
    assert.equal(plan.paragraphs.length, 118);
    assert.equal(plan.insertedParagraphCount, 38);
    assert.equal(plan.deletedParagraphCount, 8);
    assert.equal(plan.movedParagraphCount, 0);
    assert.equal(plan.textChangedParagraphCount, 1);
    const restoredIndex = plan.paragraphs.findIndex(p => p.paragraphId === omittedId);
    assert.equal(plan.paragraphs[restoredIndex - 1].paragraphId, "p00054");
    assert.equal(plan.paragraphs[restoredIndex + 1].paragraphId, "p00058");
    assert.equal(plan.paragraphs[restoredIndex].text, "فقرة 56");
    assert.equal(plan.editWarnings.some(warning => warning.paragraphId === omittedId), false);
    const conversationUrl = "https://chatgpt.com/c/omission-test";
    let requests = [];
    global.ChatGPTWordBridge = {
      preparePrompt: async (prompt, options) => {
        requests.push({ prompt, options });
        return { answer: JSON.stringify(submitted), conversationUrl };
      }
    };
    const prepared = await workspace.prepareRevision("حرر المستند أكاديميًا.", captured,
      { wordChatId: "omission-test" });
    assert.equal(requests.length, 1);
    assert.deepEqual(prepared.documentRevision.retainedOmittedParagraphIds, [omittedId]);
    assert.match(prepared.answer, /فقرات لم يحدد ChatGPT مصيرها.*p00056/);
    const direct = await workspace.prepareRevisionFromAnswer("حرر المستند.", captured,
      JSON.stringify(submitted), ctx.versionId, { wordChatId: "omission-test", conversationUrl });
    assert.equal(requests.length, 1, "Omissions must not cause another ChatGPT request");
    assert.deepEqual(direct.documentRevision.workspace.finalParagraphs, prepared.documentRevision.workspace.finalParagraphs);
    const applied = await workspace.applyRevision(prepared.documentRevision);
    assert.equal(applied.applied, true);
    assert.equal(state.items.length, 118);
    assert.equal(state.items[restoredIndex], retained, "Retain the original Word paragraph, not a copied one");
    assert.equal(retained.text, "فقرة 56");
    assert.deepEqual(state.items.map(p => p.text), plan.paragraphs.map(p => p.text));

    // Explicit reordering always wins; omitted paragraphs remain anchored
    // to the stable source sequence, including omissions at either boundary.
    const short = { ...captured, paragraphs: captured.paragraphs.slice(0, 7) };
    const moved = workspace.validatePlan(JSON.stringify({
      status: "ready",
      paragraphs: [{ paragraphId: "p00006" }, { newParagraphId: "new-a", text: "إضافة" },
        { paragraphId: "p00002", text: "تعديل" }, { paragraphId: "p00004" }],
      deletedParagraphIds: ["p00003"]
    }), short);
    assert.deepEqual(moved.paragraphs.filter(p => !moved.retainedOmittedParagraphIds.includes(p.paragraphId))
      .map(p => p.paragraphId || p.newParagraphId), ["p00006", "new-a", "p00002", "p00004"]);
    assert.deepEqual(moved.retainedOmittedParagraphIds, ["p00001", "p00005", "p00007"]);
    assert.ok(moved.retainedOmittedParagraphIds.every(id => !moved.movedParagraphIds.includes(id)));
    const newOnly = workspace.validatePlan(JSON.stringify({
      status: "ready", paragraphs: [{ newParagraphId: "new-a", text: "إضافة" }],
      deletedParagraphIds: ["p00003"]
    }), short);
    assert.deepEqual(newOnly.paragraphs.map(p => p.paragraphId || p.newParagraphId),
      ["p00001", "p00002", "p00004", "p00005", "p00006", "p00007", "new-a"]);
    const sparse = workspace.validatePlan(JSON.stringify({
      status: "ready", paragraphs: [{ paragraphId: "p00002", text: "تعديل" }], deletedParagraphIds: []
    }), short);
    assert.equal(sparse.structureChanged, false);
    assert.equal(sparse.textChangedParagraphCount, 1);

    // Contradictory directions must be resolved by ChatGPT, not by guessing.
    const conflict = { ...submitted, deletedParagraphIds: deletedIds.concat(["p00007"]) };
    requests = [];
    global.ChatGPTWordBridge.preparePrompt = async (prompt, options) => {
      requests.push({ prompt, options });
      return { answer: JSON.stringify(requests.length === 1 ? conflict : submitted), conversationUrl };
    };
    const recovered = await workspace.prepareRevision("حرر المستند.", captured, { wordChatId: "conflict-test" });
    assert.equal(requests.length, 2);
    assert.match(requests[1].prompt, /تعارض.*p00007/);
    assert.ok(!requests[1].prompt.includes("<WORD_DOCUMENT_CONTEXT>"));
    assert.deepEqual(recovered.documentRevision.retainedOmittedParagraphIds, [omittedId]);
    requests = [];
    global.ChatGPTWordBridge.preparePrompt = async (prompt, options) => {
      requests.push({ prompt, options });
      return { answer: JSON.stringify(submitted), conversationUrl };
    };
    await workspace.prepareRevisionFromAnswer("حرر المستند.", captured, JSON.stringify(conflict), ctx.versionId,
      { wordChatId: "conflict-test", conversationUrl });
    assert.equal(requests.length, 1);
    assert.match(requests[0].prompt, /p00007/);
    global.ChatGPTWordBridge.preparePrompt = async () => ({
      answer: JSON.stringify(submitted), conversationUrl: "https://chatgpt.com/c/wrong"
    });
    await assert.rejects(() => workspace.prepareRevisionFromAnswer("حرر المستند.", captured,
      JSON.stringify(conflict), ctx.versionId, { wordChatId: "conflict-test", conversationUrl }), /تغيرت المحادثة/);
    global.ChatGPTWordBridge.preparePrompt = async () => ({
      answer: JSON.stringify({ ...submitted, versionId: "wrong-version" }), conversationUrl
    });
    await assert.rejects(() => workspace.prepareRevisionFromAnswer("حرر المستند.", captured,
      JSON.stringify(conflict), ctx.versionId, { wordChatId: "conflict-test", conversationUrl }), /لا تطابق نسخة المستند/);
    global.ChatGPTWordBridge.preparePrompt = async () => ({ answer: JSON.stringify(conflict), conversationUrl });
    await assert.rejects(() => workspace.prepareRevisionFromAnswer("حرر المستند.", captured,
      JSON.stringify(conflict), ctx.versionId, { wordChatId: "conflict-test", conversationUrl }), /تكرر معرّف الفقرة/);
  } finally {
    delete global.Word;
    delete global.Office;
    delete global.ChatGPTWordBridge;
  }
}

async function testLargeStructuralPlanWithMergeAndSplit() {
  const state = { items: [] };
  state.items = Array.from({ length: 120 }, (_, i) =>
    makeApplyParagraph("فقرة " + (i + 1) + " " + "نص طويل ".repeat(20) + "خاتمة", state));
  const originals = state.items.slice();
  let directImports = 0;
  // Simulate Word's unreliable insertion around an original paragraph.
  // Importing two moves directly on original ranges would leave 122 rather
  // than the expected 124 staged paragraphs, modifying adjacent originals.
  originals.forEach(paragraph => {
    const get = paragraph.getRange.bind(paragraph);
    paragraph.getRange = function(location) {
      const range = get(location);
      range.insertOoxml = function(markup, where) {
        directImports++;
        paragraph.currentText += " دمج غير مقصود";
        return range;
      };
      return range;
    };
  });
  const body = {
    get paragraphs() {
      return { get items() { return state.items; }, track() { return this; }, load() { return this; } };
    },
    getRange() {
      return { get text() { return state.items.map(p => p.text).join("\r") + "\r"; }, load() { return this; } };
    }
  };
  const selection = { text: "", paragraphs: collection([]), load() { return this; } };
  global.Office = { context: { requirements: { isSetSupported: () => true } } };
  global.Word = { run: async callback => callback({
    document: { body, getSelection: () => selection },
    sync: async () => {}
  }) };
  try {
    const captured = await workspace.capture({ scope: "document" });
    const mergedText = captured.paragraphs[0].text + " " + captured.paragraphs[1].text;
    const finalPlan = [
      { paragraphId: "p00001", text: mergedText },
      ...captured.paragraphs.slice(2, 112).map(p => ({ paragraphId: p.id })),
      { paragraphId: "p00115" }, { paragraphId: "p00116" },
      { paragraphId: "p00113" }, { paragraphId: "p00114" },
      ...captured.paragraphs.slice(116, 119).map(p => ({ paragraphId: p.id })),
      { paragraphId: "p00120", text: "الجزء الأول من الفقرة المقسمة" },
      { newParagraphId: "split-2", text: "الجزء الثاني من الفقرة المقسمة" },
      { newParagraphId: "new-1", text: "إضافة ختامية" }
    ];
    const submitted = { status: "ready", paragraphs: finalPlan, deletedParagraphIds: ["p00002"] };
    global.ChatGPTWordBridge = { preparePrompt: async () => ({ answer: JSON.stringify(submitted) }) };
    const plan = workspace.validatePlan(JSON.stringify(submitted), captured);
    assert.equal(plan.movedParagraphCount, 2);
    const prepared = await workspace.prepareRevision("ادمج فقرتين وقسم أخرى وأعد ترتيب المستند.", captured,
      { wordChatId: "large-structural-plan" });
    const result = await workspace.applyRevision(prepared.documentRevision);
    assert.equal(result.applied, true);
    assert.equal(directImports, 0);
    assert.equal(state.insertedOoxml.length, 2);
    assert.equal(state.items.length, 121);
    assert.deepEqual(state.items.map(p => p.text), plan.paragraphs.map(p => p.text));
    assert.equal(state.items[0].currentFontColor, "#FF0000");
    assert.equal(state.items[state.items.length - 2].currentFontColor, "#FF0000");
  } finally {
    delete global.Word;
    delete global.Office;
    delete global.ChatGPTWordBridge;
  }
}

async function testNativeInsertionExceptions() {
  function failure() {
    return Object.assign(new Error("GeneralException"), {
      code: "GeneralException", debugInfo: { errorLocation: "Paragraph.insertParagraph" }
    });
  }
  for (const mode of ["sync-before-write", "sync-partial", "sync-after-all", "sync-partial-after-gap",
    "sync-partial-corrupt", "sync-read-failure", "sync-range-failure", "sync-range-partial", "sync-range-recovery",
    "sync-range-only", "immediate-throw"]) {
    const state = { items: [], pending: [], paragraphCalls: 0, rangeCalls: 0, deletes: 0, failed: false, failRead: false };
    const originalTexts = ["المقدمة", "فقرة ب", "فقرة ج", "الخاتمة"];
    state.items = originalTexts.map(value => makeApplyParagraph(value, state));
    const originals = state.items.slice();
    function decorate(paragraph) {
      const nativeInsert = paragraph.insertParagraph.bind(paragraph);
      const get = paragraph.getRange.bind(paragraph);
      paragraph.insertParagraph = function(value, where) {
        state.paragraphCalls++;
        if (mode === "immediate-throw") throw failure();
        state.pending.push({ method: "paragraph", anchor: paragraph, execute: () => decorate(nativeInsert(value, where)) });
      };
      paragraph.getRange = function(location) {
        const range = get(location);
        range.insertParagraph = function(value, where) {
          state.rangeCalls++;
          state.pending.push({ method: "range", anchor: paragraph, execute: () => decorate(nativeInsert(value, where)) });
        };
        return range;
      };
      const nativeDelete = paragraph.delete.bind(paragraph);
      paragraph.delete = () => { if (originals.includes(paragraph)) state.deletes++; nativeDelete(); };
      return paragraph;
    }
    originals.forEach(decorate);
    if (mode === "sync-range-only") originals.forEach(p => { p.insertParagraph = undefined; });
    const body = {
      get paragraphs() {
        return { get items() { return state.items; }, track() { return this; }, load() { return this; } };
      },
      getRange() {
        return { get text() { return state.items.map(p => p.text).join("\r") + "\r"; }, load() { return this; } };
      }
    };
    const selection = { text: "", paragraphs: collection([]), load() { return this; } };
    global.Office = { context: { requirements: { isSetSupported: () => true } } };
    global.Word = { run: async callback => callback({
      document: { body, getSelection: () => selection },
      async sync() {
        if (state.failRead) { state.failRead = false; throw new Error("Cannot read layout"); }
        const commands = state.pending.splice(0);
        if (!commands.length) return;
        const usesParagraph = commands[0].method === "paragraph";
        const usesRange = commands[0].method === "range";
        if (usesRange && (mode === "sync-range-failure" || mode === "sync-range-partial" || mode === "sync-range-recovery")) {
          if (mode === "sync-range-failure") throw failure();
          if (mode === "sync-range-partial") {
            commands[0].execute();
            throw failure();
          }
          if (!state.rangeFailed) {
            state.rangeFailed = true;
            throw failure();
          }
        }
        if (usesParagraph && (mode === "sync-range-failure" || mode === "sync-range-partial" || mode === "sync-range-recovery")) throw failure();
        if (usesParagraph && !state.failed && mode !== "sync-range-only" &&
            (mode !== "sync-partial-after-gap" || state.paragraphCalls > 2)) {
          state.failed = true;
          if (mode === "sync-after-all") commands.forEach(c => c.execute());
          if (["sync-partial", "sync-partial-after-gap", "sync-partial-corrupt"].includes(mode)) commands[0].execute();
          if (mode === "sync-partial-corrupt") originals[0].currentText = "نص تغير دون قصد";
          if (mode === "sync-read-failure") state.failRead = true;
          throw failure();
        }
        commands.forEach(c => c.execute());
      }
    }) };
    try {
      const captured = await workspace.capture({ scope: "document" });
      const submitted = { status: "ready", paragraphs: [
        { paragraphId: "p00002" },
        { paragraphId: "p00001", text: "المقدمة المحررة" },
        { newParagraphId: "new-1", text: "إضافة 1" },
        { paragraphId: "p00003" },
        { newParagraphId: "new-2", text: "إضافة 2" },
        { newParagraphId: "new-3", text: "إضافة 3" },
        { paragraphId: "p00004" }
      ], deletedParagraphIds: [] };
      global.ChatGPTWordBridge = { preparePrompt: async () => ({ answer: JSON.stringify(submitted) }) };
      const prepared = await workspace.prepareRevision("أعد الترتيب وأضف.", captured, { wordChatId: "exception-" + mode });
      if (["sync-partial-corrupt", "sync-read-failure", "sync-range-failure", "sync-range-recovery"].includes(mode)) {
        await assert.rejects(() => workspace.applyRevision(prepared.documentRevision), error => {
          assert.equal(error.partialApply, true);
          assert.match(error.message, /GeneralException/);
          assert.match(error.message, /لم تُحذف الفقرات الأصلية/);
          return true;
        });
        assert.equal(state.deletes, 0);
        assert.ok(originals.every(p => state.items.includes(p)));
      } else {
        const applied = await workspace.applyRevision(prepared.documentRevision);
        assert.equal(applied.applied, true);
        assert.deepEqual(state.items.map(p => p.text),
          ["فقرة ب", "المقدمة المحررة", "إضافة 1", "فقرة ج", "إضافة 2", "إضافة 3", "الخاتمة"]);
        assert.equal(state.items[1].currentFontColor, "#FF0000");
        assert.equal(state.deletes, 1);
        assert.ok(state.rangeCalls > 0, "A range insertion should be used after the native failure");
      }
    } finally {
      delete global.Word;
      delete global.Office;
      delete global.ChatGPTWordBridge;
    }
  }
}

async function testIsolatedDeleteAndTextExceptions() {
  for (const mode of ["immediate", "sync-before", "sync-after"]) {
    const state = { items: [], pending: [] };
    const originals = ["أصل أول", "حذف ممكن", "حذف متعثر", "نص متعثر", "نص قابل للتحرير", ""]
      .map(value => makeApplyParagraph(value, state));
    state.items = originals.slice();
    const failure = location => Object.assign(new Error("GeneralException"), {
      code: "GeneralException", debugInfo: { errorLocation: location }
    });
    const del = originals[2].delete.bind(originals[2]);
    originals[2].delete = () => {
      if (mode === "immediate") throw failure("Paragraph.delete");
      state.pending.push(() => {
        if (mode === "sync-after") del();
        throw failure("Paragraph.delete");
      });
    };
    const get = originals[3].getRange.bind(originals[3]);
    originals[3].getRange = location => {
      const range = get(location);
      range.insertText = () => {
        if (mode === "immediate") throw failure("Range.insertText");
        state.pending.push(() => { throw failure("Range.insertText"); });
      };
      return range;
    };
    const body = {
      get paragraphs() { return { get items() { return state.items; }, track() { return this; }, load() { return this; } }; },
      getRange() { return { get text() { return state.items.map(p => p.text).join("\r") + "\r"; }, load() { return this; } }; }
    };
    global.Office = { context: { requirements: { isSetSupported: () => true } } };
    global.Word = { run: async callback => callback({
      document: { body, getSelection: () => ({ text: "", paragraphs: collection([]), load() { return this; } }) },
      async sync() { for (const command of state.pending.splice(0)) command(); }
    }) };
    try {
      const captured = await workspace.capture({ scope: "document" });
      global.ChatGPTWordBridge = { preparePrompt: async () => ({ answer: JSON.stringify({
        status: "ready", paragraphs: [
          { paragraphId: "p00001" },
          { paragraphId: "p00004", text: "تعديل متعثر" },
          { paragraphId: "p00005", text: "تعديل ناجح" },
          { paragraphId: "p00006" }
        ], deletedParagraphIds: ["p00002", "p00003"]
      }) }) };
      const prepared = await workspace.prepareRevision("حرر واحذف", captured, { wordChatId: "isolated-" + mode });
      const result = await workspace.applyRevision(prepared.documentRevision);
      assert.equal(result.deletedParagraphs, mode === "sync-after" ? 2 : 1);
      assert.equal(result.rewrittenParagraphs, 1);
      assert.deepEqual(state.items.map(p => p.text), ["أصل أول",
        ...(mode === "sync-after" ? [] : ["حذف متعثر"]), "نص متعثر", "تعديل ناجح", ""]);
      assert.equal(originals[4].currentFontColor, "#FF0000");
      assert.equal(originals[3].currentFontColor, "#202020");
      assert.equal(result.skippedOperations.length, mode === "sync-after" ? 1 : 2);
    } finally { delete global.Word; delete global.Office; delete global.ChatGPTWordBridge; }
  }
}

async function main() {
  await testIsolatedDeleteAndTextExceptions();
  await testNativeTextMessagePartitioning();
  await testOmittedParagraphsAndConflictRecovery();
  await testStructuralApplyVerifiesLayoutBeforeRemoval();
  await testNativeInsertionExceptions();
  await testLargeStructuralPlanWithMergeAndSplit();
  await testRetainedTerminalEmptyParagraph();
  await testEditorialAdvisoriesAllowChanges();
  await testCapture();
  await testLocksUseOnlyMatchedParagraphXml();
  await testRevisionTextIsMarkedRedOnly();
  await testCaptureKeepsTextWhenOoxmlIsAmbiguous();
  await testApplyAroundFixedFootnoteAnchor();
  await testSnapshotComparisonUsesStableWordMarkup();
  await testAmbiguousOoxmlEnvelopeDoesNotBlockApply();
  await testMoveParagraphFromMultiParagraphOoxmlPackage();
  await testParagraphGetOoxmlIsPreferred();
  await testReattachesMissingCachedContextOnce();

  const wrapped = wrappedXml("فقرة مع رسم.", '<w:r><w:drawing><w:inline><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData/></a:graphic></w:inline></w:drawing></w:r>');
  const standalone = workspace.extractParagraphXml(wrapped);
  assert.equal(standalone.length, 1);
  assert.ok(standalone[0].startsWith("<w:p"));
  assert.ok(standalone[0].includes('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'));
  assert.ok(standalone[0].includes('xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'));

  const packageWithSeveralParagraphs =
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
        '<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
          '<w:body><w:p><w:r><w:t>فقرة سابقة</w:t></w:r></w:p>' +
          '<w:p><w:r><w:t>النص المستهدف</w:t></w:r></w:p></w:body></w:document></pkg:xmlData>' +
      '</pkg:part></pkg:package>';
  const selectedFromPackage = workspace.extractParagraphXml(packageWithSeveralParagraphs, "النص المستهدف");
  assert.equal(selectedFromPackage.length, 1);
  assert.ok(selectedFromPackage[0].includes("النص المستهدف"));
  assert.ok(selectedFromPackage[0].includes('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'));

  const prefixedParagraph = '<pkg:package xmlns:pkg="urn:package"><pkg:part>' +
    '<x:document xmlns:x="urn:word"><x:body>' +
    '<x:p><x:r><x:t>نص ببادئة مختلفة</x:t></x:r></x:p>' +
    '</x:body></x:document></pkg:part></pkg:package>';
  const prefixed = workspace.extractParagraphXml(prefixedParagraph, "نص ببادئة مختلفة");
  assert.equal(prefixed.length, 1);
  assert.ok(prefixed[0].startsWith("<x:p"));

  const emptyParagraph = '<pkg:package xmlns:pkg="urn:package">' +
    '<pkg:part><w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/></pkg:part></pkg:package>';
  const emptyExtracted = workspace.extractParagraphXml(emptyParagraph, "");
  assert.equal(emptyExtracted.length, 1);
  assert.match(emptyExtracted[0], /^<w:p[^>]*\/>$/);

  const savedDomParser = global.DOMParser;
  const savedXmlSerializer = global.XMLSerializer;
  global.DOMParser = class {
    parseFromString() {
      return {
        getElementsByTagName() { return []; },
        getElementsByTagNameNS() { return []; }
      };
    }
  };
  global.XMLSerializer = class {
    serializeToString(value) { return String(value); }
  };
  const parserFallback = workspace.extractParagraphXml(
    wrappedXml("مسار احتياطي للمحلل."),
    "مسار احتياطي للمحلل."
  );
  assert.equal(parserFallback.length, 1);
  assert.ok(parserFallback[0].includes("مسار احتياطي للمحلل."));
  if (savedDomParser === undefined) delete global.DOMParser;
  else global.DOMParser = savedDomParser;
  if (savedXmlSerializer === undefined) delete global.XMLSerializer;
  else global.XMLSerializer = savedXmlSerializer;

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

  const fixedAnchorCapture = sampleCapture();
  fixedAnchorCapture.paragraphs[1].locked = true;
  fixedAnchorCapture.paragraphs[1].textLocked = true;
  fixedAnchorCapture.paragraphs[1].deleteLocked = true;
  const insertedAfterFixedAnchor = workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [
      { paragraphId: "p00001" },
      { paragraphId: "p00002" },
      { newParagraphId: "new-after-protected", text: "فقرة مضافة بعد الموضع المحمي." },
      { paragraphId: "p00003" }
    ],
    deletedParagraphIds: []
  }), fixedAnchorCapture);
  assert.equal(insertedAfterFixedAnchor.status, "ready");
  assert.equal(insertedAfterFixedAnchor.structureChanged, true);
  assert.equal(insertedAfterFixedAnchor.movedParagraphCount, 0);
  assert.equal(insertedAfterFixedAnchor.paragraphs[1].paragraphId, "p00002");


  assert.throws(() => workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [{ paragraphId: "p00001" }, { paragraphId: "p00001" }, { paragraphId: "p00003" }],
    deletedParagraphIds: ["p00002"]
  }), capture), /تكرر معرّف الفقرة/);

  const lockedCapture = sampleCapture();
  lockedCapture.paragraphs[1].locked = true;
  lockedCapture.paragraphs[1].textLocked = true;
  lockedCapture.paragraphs[1].deleteLocked = true;
  const movedLockedPlan = workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [{ paragraphId: "p00003" }, { paragraphId: "p00002" }, { paragraphId: "p00001" }],
    deletedParagraphIds: []
  }), lockedCapture);
  assert.equal(movedLockedPlan.status, "ready");
  assert.ok(movedLockedPlan.movedParagraphIds.includes("p00002"));
  assert.equal(movedLockedPlan.paragraphs[1].text, "فقرة أصلية");

  const deleteLockedCapture = sampleCapture();
  deleteLockedCapture.paragraphs[2].deleteLocked = true;
  deleteLockedCapture.paragraphs[2].lockReason = "إحالة حاشية";
  const deleteAdvisoryPlan = workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [{ paragraphId: "p00001" }, { paragraphId: "p00002" }],
    deletedParagraphIds: ["p00003"]
  }), deleteLockedCapture);
  assert.equal(deleteAdvisoryPlan.deletedParagraphCount, 1);
  assert.deepEqual(deleteAdvisoryPlan.editWarnings, [{
    paragraphId: "p00003", operations: ["حذف"], reason: "إحالة حاشية", mayRemoveElements: true
  }]);

  const textLockedCapture = sampleCapture();
  textLockedCapture.paragraphs[1].textLocked = true;
  textLockedCapture.paragraphs[1].lockReason = "رابط تشعبي";
  const rewriteAdvisoryPlan = workspace.validatePlan(JSON.stringify({
    status: "ready",
    paragraphs: [
      { paragraphId: "p00001" },
      { paragraphId: "p00002", text: "صياغة مختلفة" },
      { paragraphId: "p00003" }
    ],
    deletedParagraphIds: []
  }), textLockedCapture);
  assert.equal(rewriteAdvisoryPlan.textChangedParagraphCount, 1);
  assert.deepEqual(rewriteAdvisoryPlan.editWarnings, [{
    paragraphId: "p00002", operations: ["إعادة صياغة"], reason: "رابط تشعبي", mayRemoveElements: true
  }]);

  const xmlSource = xml("نص قديم");
  const rewritten = workspace.rewriteParagraphOoxml(xmlSource, "نص قديم", "نص جديد");
  assert.ok(rewritten.includes("نص جديد"));
  assert.ok(!rewritten.includes("نص قديم"));

  const multiRun = '<w:p><w:r><w:t>abc</w:t></w:r><w:r><w:t>def</w:t></w:r></w:p>';
  const split = workspace.rewriteParagraphOoxml(multiRun, "abcdef", "123456");
  assert.ok(split.includes("123"));
  assert.ok(split.includes("456"));

  // A review can be final prose even after the revision tool was selected.
  const analytical = "المستند يحتاج إلى ضبط الترابط وتوثيق بعض الأفكار.";
  assert.deepEqual(workspace.classifyRevisionReply(analytical), { final: true, answer: analytical });
  assert.deepEqual(workspace.classifyRevisionReply("<FINAL>" + analytical + "</FINAL>"), { final: true, answer: analytical });
  assert.deepEqual(workspace.classifyRevisionReply(JSON.stringify({type:"final",answer:analytical})), { final: true, answer: analytical });
  assert.equal(workspace.classifyRevisionReply('{"status":"ready","paragraphs":[],"deletedParagraphIds":[]}').data.status, "ready");
  assert.throws(() => workspace.classifyRevisionReply('{"status":"ready","paragraphs":'));
  const previousBridge = global.ChatGPTWordBridge;
  global.ChatGPTWordBridge = { preparePrompt: async () => ({answer: analytical}) };
  try {
    const review = await workspace.prepareRevision("راجع المستند مراجعة شاملة", sampleCapture(), {wordChatId:"analytical-review"});
    assert.equal(review.answer, analytical);
    assert.equal(review.documentRevision, null);
  } finally { global.ChatGPTWordBridge = previousBridge; }

  delete global.Word;
  delete global.Office;
  process.stdout.write("Independent ChatGPT Word workspace tests passed.\n");
}

main().catch(error => {
  process.stderr.write(String(error && error.stack || error) + "\n");
  process.exitCode = 1;
});

{
  const selection = { targetType: "selection", paragraphs: [
    { id: "p1", text: "أصل\u0002" }, { id: "p2", text: "ثان" }
  ] };
  const batch = (text, id = "p1", target = selection) => workspace.validatePlan(JSON.stringify({
    status: "ready", paragraphs: [{ paragraphId: id, text }], deletedParagraphIds: []
  }), target);
  const plan = batch("أول\u0002\r\nآخر\r");
  assert.deepEqual(plan.textChangedParagraphIds, ["p1", "p2"]);
  assert.equal(plan.structureChanged, false);
  assert.deepEqual(plan.paragraphs.map(p => p.text), ["أول\u0002", "آخر"]);
  assert.throws(() => batch("أول\nآخر\u0002"), /الحواشي/);
  assert.throws(() => batch("أول\u0002\nآخر\nزائد"), /عدد فقرات/);
  assert.throws(() => batch("أول\u0002\nآخر", "p2"));
  assert.throws(() => batch("أول\u0002\nآخر", "p1", { ...selection, targetType: "document" }));
}
