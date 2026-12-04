/* Independent Word editing engine for the ChatGPT handoff path.
 * It imports no legacy editor module and owns its capture, validation and apply stages.
 */
(function (root) {
  "use strict";
  if (root.ChatGPTWordWorkspace) return;
  const ENGINE = "chatgpt-word-workspace-v1";
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  let sequence = 0;

  function error(message) { throw new Error(message); }
  function text(value) { return String(value == null ? "" : value).replace(/\r\n?/g, "\n").replace(/\n+$/g, ""); }
  function rangeText(value) { return String(value || "").replace(/\r\n?/g, "\n").replace(/\n+$/g, ""); }
  function requireWord() {
    if (typeof Word === "undefined" || !Word.run) error("اتصال Word غير متاح؛ افتح المستند ثم أعد المحاولة.");
    if (typeof Office !== "undefined" && Office.context && Office.context.requirements &&
        typeof Office.context.requirements.isSetSupported === "function" &&
        !Office.context.requirements.isSetSupported("WordApi", "1.3")) {
      error("يتطلب مسار ChatGPT المستقل WordApi 1.3 على الأقل؛ لم يُرسل المستند ولم يُعدّل.");
    }
  }
  function extractParagraphXml(ooxml) {
    const source = String(ooxml || "");
    const pattern = /<((?:[A-Za-z_][\w.-]*:)?p)\b([^>]*)>[\s\S]*?<\/\1\s*>/g;
    const matches = [];
    let match;
    while ((match = pattern.exec(source)) !== null) matches.push(match[0]);
    if (matches.length !== 1) return [];

    const paragraph = matches[0];
    const rootMatch = source.match(/<([A-Za-z_][\w.-]*)(?:\s[^>]*)?>/);
    const rootOpen = rootMatch ? rootMatch[0] : "";
    const paragraphOpenMatch = paragraph.match(/^<[^>]+>/);
    if (!rootOpen || !paragraphOpenMatch) return matches;

    const paragraphOpen = paragraphOpenMatch[0];
    const declared = new Set();
    const ownDeclarations = paragraphOpen.matchAll(/\sxmlns(?::([A-Za-z_][\w.-]*))?=/g);
    for (const item of ownDeclarations) declared.add(item[1] || "");
    const inherited = [];
    const namespacePattern = /\sxmlns(?::([A-Za-z_][\w.-]*))?=(["'])(.*?)\2/g;
    let namespaceMatch;
    while ((namespaceMatch = namespacePattern.exec(rootOpen)) !== null) {
      const prefix = namespaceMatch[1] || "";
      if (declared.has(prefix)) continue;
      declared.add(prefix);
      inherited.push(namespaceMatch[0]);
    }
    if (!inherited.length) return matches;
    const standaloneOpen = paragraphOpen.replace(/>$/, inherited.join("") + ">");
    return [standaloneOpen + paragraph.slice(paragraphOpen.length)];
  }

  function locks(xml, tableLevel) {
    const tracked = /<w:(?:ins|del|moveFrom|moveTo)\b/i.test(xml);
    const table = Number(tableLevel) > 0;
    const bookmark = /<w:bookmark(?:Start|End)\b/i.test(xml);
    const comments = /<w:commentRange(?:Start|End)\b|<w:commentReference\b/i.test(xml);
    const footnote = /<w:footnoteReference\b|<w:endnoteReference\b/i.test(xml);
    const field = /<w:fldChar\b|<w:instrText\b|<w:tab\b|<w:br\b/i.test(xml);
    const embedded = /<w:(?:drawing|pict|object|altChunk|sdt)\b/i.test(xml);
    const hyperlink = /<w:hyperlink\b/i.test(xml);
    const locked = tracked || table || bookmark || comments;
    const reason = [
      tracked ? "تغييرات متعقبة سابقة" : "",
      table ? "فقرة داخل جدول" : "",
      bookmark ? "علامة مرجعية موضعية" : "",
      comments ? "تعليق أو نطاق تعليق" : "",
      footnote ? "إحالة حاشية" : "",
      field ? "حقل Word" : "",
      embedded ? "عنصر مضمّن" : "",
      hyperlink ? "رابط تشعبي" : ""
    ].filter(Boolean).join("؛ ");
    return {
      locked: locked,
      textLocked: locked || footnote || field || embedded || hyperlink,
      deleteLocked: locked || footnote || field || embedded,
      lockReason: reason
    };
  }
  async function readParagraphs(context, collection, label) {
    if (!collection || typeof collection.load !== "function") error("لا يدعم Word قراءة " + label + " على هيئة فقرات.");
    collection.load("items");
    await context.sync();
    const items = Array.from(collection.items || []);
    if (!items.every(p => p && typeof p.load === "function" &&
        typeof p.getRange === "function" && typeof p.getRange().getOoxml === "function")) {
      error("تعذر التقاط OOXML لجميع فقرات " + label + "؛ أوقفنا التحرير حمايةً للتنسيق.");
    }
    const xmlResults = items.map(p => {
      p.load("text,tableNestingLevel");
      return p.getRange().getOoxml();
    });
    await context.sync();
    return items.map((p, i) => {
      const rawXml = String(xmlResults[i] && xmlResults[i].value || "");
      if (!rawXml) error("لم يرجع Word بنية OOXML للفقرة " + (i + 1) + ".");
      const paragraphXml = extractParagraphXml(rawXml);
      if (paragraphXml.length !== 1 || !paragraphXml[0]) {
        error("تعذر استخراج بنية فقرة Word مستقلة للفقرة " + (i + 1) + ".");
      }
      const level = Number(p.tableNestingLevel) || 0;
      return Object.assign({
        id: "p" + String(i + 1).padStart(5, "0"),
        index: i,
        targetIndex: i,
        text: text(p.text),
        ooxml: paragraphXml[0],
        tableNestingLevel: level
      }, locks(rawXml, level));
    });
  }
  function findSelectionStart(all, selected) {
    if (!selected.length) error("لا توجد فقرات كاملة في التحديد.");
    const candidates = [];
    for (let start = 0; start <= all.length - selected.length; start++) {
      let good = true;
      for (let n = 0; n < selected.length; n++) {
        if (all[start + n].text !== selected[n].text || all[start + n].ooxml !== selected[n].ooxml) {
          good = false; break;
        }
      }
      if (good) candidates.push(start);
    }
    if (candidates.length !== 1) error(candidates.length
      ? "يتكرر النص المحدد في المستند ولا يمكن تثبيت موضعه دون لبس."
      : "تعذر مطابقة فقرات التحديد بمواضعها الأصلية في المستند.");
    return candidates[0];
  }
  async function capture(options) {
    requireWord();
    const scope = ["auto", "selection", "document"].includes(String(options && options.scope || "auto"))
      ? String(options && options.scope || "auto") : "auto";
    return Word.run(async context => {
      const body = context.document.body;
      const selection = context.document.getSelection();
      selection.load("text");
      const all = await readParagraphs(context, body.paragraphs, "المستند");
      const selectedText = String(selection.text || "");
      const useSelection = scope === "selection" ||
        (scope === "auto" && rangeText(selectedText).trim().length > 0);
      let target = all;
      let start = 0;
      let targetType = "document";
      if (useSelection) {
        if (!rangeText(selectedText).trim()) error("طلبت معالجة النص المحدد، لكن لا يوجد تحديد نشط في Word.");
        const selected = await readParagraphs(context, selection.paragraphs, "التحديد");
        if (rangeText(selectedText) !== selected.map(p => p.text).join("\n")) {
          error("لضمان دقة التطبيق، حدّد فقرات كاملة لا جزءًا من فقرة.");
        }
        start = findSelectionStart(all, selected);
        target = all.slice(start, start + selected.length);
        targetType = "selection";
      }
      if (!target.length) error("لا يوجد نص قابل للمعالجة في النطاق الحالي.");
      const targetCopies = target.map((p, i) => Object.assign({}, p, { targetIndex: i }));
      return {
        id: ENGINE + "-" + Date.now().toString(36) + "-" + (++sequence),
        engine: ENGINE,
        targetType: targetType,
        targetStartIndex: start,
        targetCount: targetCopies.length,
        originalText: targetCopies.map(p => p.text).join("\r"),
        paragraphs: targetCopies,
        documentParagraphs: all.map(p => Object.assign({}, p))
      };
    });
  }
  function exposedParagraphs(captured) {
    return captured.paragraphs.map(p => ({
      paragraphId: p.id, index: p.targetIndex, text: p.text,
      locked: p.locked, lockReason: p.lockReason,
      textLocked: p.textLocked, deleteLocked: p.deleteLocked,
      tableNestingLevel: p.tableNestingLevel
    }));
  }
  function readResult(captured) {
    return { result: { ok: true, engine: ENGINE, scope: captured.targetType,
      paragraphCount: captured.paragraphs.length, characters: captured.originalText.length,
      documentText: captured.originalText }, attachment: null };
  }
  function structureResult(captured) {
    return { result: { ok: true, engine: ENGINE, scope: captured.targetType,
      paragraphCount: captured.paragraphs.length, paragraphs: exposedParagraphs(captured) }, attachment: null };
  }
  function parseJson(value) {
    let source = String(value || "").trim().replace(/^\uFEFF/, "");
    const fence = String.fromCharCode(96).repeat(3);
    source = source.replace(new RegExp("^" + fence + "(?:json)?\\s*", "i"), "").replace(new RegExp("\\s*" + fence + "\\s*$"), "");
    source = source.replace(/^~~~(?:json)?\s*/i, "").replace(/\s*~~~\s*$/, "");
    try { return JSON.parse(source); }
    catch (_) {
      const a = source.indexOf("{"), b = source.lastIndexOf("}");
      if (a < 0 || b <= a) error("لم يرجع ChatGPT خطة تحرير JSON قابلة للقراءة.");
      try { return JSON.parse(source.slice(a, b + 1)); }
      catch (e) { error("صيغة خطة تحرير Word غير صالحة: " + String(e.message || e)); }
    }
  }
  function validatePlan(value, captured) {
    const data = parseJson(value);
    if (String(data.status || "").toLowerCase() === "clarify" && String(data.question || "").trim()) {
      return { status: "clarify", question: String(data.question).trim() };
    }
    if (String(data.status || "").toLowerCase() !== "ready" ||
        !Array.isArray(data.paragraphs) || !Array.isArray(data.deletedParagraphIds)) {
      error("لم يرجع ChatGPT خطة مكتملة تتضمن paragraphs وdeletedParagraphIds.");
    }
    const source = captured.paragraphs;
    const byId = new Map(source.map(p => [p.id, p]));
    const used = new Set(), deleted = new Set(), newIds = new Set(), final = [];
    data.deletedParagraphIds.forEach(raw => {
      const id = String(raw || "").trim();
      if (!id || deleted.has(id) || !byId.has(id)) error("معرّف حذف مكرر أو غير موجود: " + id);
      deleted.add(id);
    });
    data.paragraphs.forEach((item, index) => {
      if (!item || typeof item !== "object" || Array.isArray(item)) error("عنصر فقرة غير صالح في الموضع " + (index + 1));
      const id = String(item.paragraphId || "").trim();
      const newId = String(item.newParagraphId || "").trim();
      if (id && newId) error("لا يجوز الجمع بين paragraphId وnewParagraphId.");
      if (!id && !newId) error("تفتقد إحدى الفقرات معرّفها.");
      if (Object.prototype.hasOwnProperty.call(item, "text") && typeof item.text !== "string") error("نص الفقرة يجب أن يكون قيمة نصية.");
      if (id) {
        const original = byId.get(id);
        if (!original) error("معرّف فقرة غير موجود: " + id);
        if (used.has(id) || deleted.has(id)) error("تكرر معرّف الفقرة أو ورد في الخطة والحذف معًا: " + id);
        used.add(id);
        const next = Object.prototype.hasOwnProperty.call(item, "text") ? text(item.text) : original.text;
        if (/\n/.test(next)) error("يجب أن يحتوي text على فقرة واحدة؛ أنشئ فقرة مستقلة لكل مقطع.");
        if ((original.locked || original.textLocked) && next !== original.text) error("حاولت الخطة تغيير فقرة محمية " + id + ".");
        final.push({
          paragraphId: id, text: next, isNew: false, sourceIndex: original.targetIndex,
          originalText: original.text, ooxml: original.ooxml, locked: original.locked,
          textLocked: original.textLocked, deleteLocked: original.deleteLocked,
          lockReason: original.lockReason
        });
      } else {
        if (newIds.has(newId) || byId.has(newId)) error("معرّف فقرة جديدة مكرر: " + newId);
        newIds.add(newId);
        const next = text(item.text);
        if (!next.trim() || /\n/.test(next)) error("يجب أن يكون نص الفقرة الجديدة فقرة واحدة غير فارغة.");
        final.push({
          newParagraphId: newId, text: next, isNew: true, sourceIndex: -1,
          originalText: "", ooxml: "", locked: false, textLocked: false,
          deleteLocked: false, lockReason: ""
        });
      }
    });
    source.forEach(p => {
      if (used.has(p.id) === deleted.has(p.id)) error("لم تحدد الخطة مصير الفقرة " + p.id + " مرة واحدة بالضبط.");
      if (deleted.has(p.id) && p.deleteLocked) error("لا يجوز حذف الفقرة المقيدة " + p.id + ".");
    });
    final.forEach((p, index) => {
      if (!p.isNew && p.locked && p.sourceIndex !== index) error("تغيّر موضع فقرة ثابتة الحماية " + p.paragraphId + ".");
    });
    const oldIds = source.map(p => p.id);
    const structureChanged = final.some((p, i) => p.isNew || p.paragraphId !== oldIds[i]) ||
      deleted.size > 0 || final.length !== source.length;
    if (structureChanged && source.some(p => p.locked || p.textLocked || p.deleteLocked || p.tableNestingLevel > 0)) {
      error("يتضمن النطاق فقرات ذات تغييرات متعقبة أو حواشٍ أو حقول أو عناصر داخل جداول؛ أوقفنا النقل والحذف والإضافة حمايةً للمستند.");
    }
    const textChangedParagraphIds = final.filter(p => !p.isNew && p.text !== p.originalText).map(p => p.paragraphId);
    const movedParagraphIds = final.filter((p, i) => !p.isNew && p.sourceIndex !== i).map(p => p.paragraphId);
    const deletedParagraphs = source.filter(p => deleted.has(p.id)).map(p => ({
      paragraphId: p.id, text: p.text, lockReason: p.lockReason || ""
    }));
    return {
      status: "ready", structureChanged: structureChanged,
      insertedParagraphCount: final.filter(p => p.isNew).length,
      deletedParagraphCount: deletedParagraphs.length,
      movedParagraphCount: movedParagraphIds.length,
      textChangedParagraphCount: textChangedParagraphIds.length,
      textChangedParagraphIds: textChangedParagraphIds,
      movedParagraphIds: movedParagraphIds,
      deletedParagraphs: deletedParagraphs,
      deletedParagraphIds: Array.from(deleted),
      paragraphs: final
    };
  }
  function escapeXml(value) {
    return String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }
  function unescapeXml(value) {
    return String(value).replace(/&lt;/g, "<").replace(/&gt;/g, ">")
      .replace(/&quot;/g, "\"").replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  }
  function distribute(oldParts, next) {
    const weights = oldParts.map(p => String(p || "").length);
    const total = weights.reduce((a, b) => a + b, 0);
    if (!weights.length) error("لا توجد عقد نصية قابلة للتحديث في OOXML.");
    if (!total) return weights.map((_, i) => i === 0 ? next : "");
    let count = 0, offset = 0;
    return weights.map((weight, i) => {
      count += weight;
      const end = i === weights.length - 1 ? next.length : Math.round(next.length * count / total);
      const part = next.slice(offset, end); offset = end; return part;
    });
  }
  function rewriteParagraphOoxml(xml, oldText, newText) {
    const source = String(xml || ""), next = String(newText == null ? "" : newText);
    if (typeof DOMParser !== "undefined" && typeof XMLSerializer !== "undefined") {
      const doc = new DOMParser().parseFromString(source, "application/xml");
      if (doc.querySelector && doc.querySelector("parsererror")) error("تعذر تحليل OOXML للفقرة.");
      if (doc.getElementsByTagNameNS(W_NS, "p").length !== 1) error("لم تتضمن حزمة OOXML فقرة واحدة.");
      const nodes = Array.from(doc.getElementsByTagNameNS(W_NS, "t"));
      if (!nodes.length) error("لا يمكن تحديث هذه الفقرة مع ضمان حفظ تنسيقها.");
      const values = distribute(nodes.map(n => String(n.textContent || "")), next);
      nodes.forEach((node, i) => { node.textContent = values[i]; });
      return new XMLSerializer().serializeToString(doc);
    }
    const parts = [], re = /(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g;
    let match;
    while ((match = re.exec(source))) parts.push({ start: match.index, end: re.lastIndex, open: match[1], value: unescapeXml(match[2]), close: match[3] });
    if (!parts.length) error("لا يمكن تحديث هذه الفقرة مع ضمان حفظ تنسيقها.");
    const values = distribute(parts.map(p => p.value), next);
    let out = "", cursor = 0;
    parts.forEach((p, i) => { out += source.slice(cursor, p.start) + p.open + escapeXml(values[i]) + p.close; cursor = p.end; });
    return out + source.slice(cursor);
  }
  function promptFor(instruction, captured) {
    const input = {
      format: ENGINE, scope: captured.targetType, paragraphCount: captured.paragraphs.length,
      paragraphs: exposedParagraphs(captured)
    };
    return [
      "نفّذ طلب الباحث على مستند Word بوصفك محررًا أكاديميًا يفهم المهمة كاملة ويختار ما يلزمها.",
      "هذا مسار مستقل للتحرير: يمكنك تصحيح النص وإعادة صياغته وإضافة الفقرات وحذف المكرر ونقل الفقرات وإعادة ترتيبها في خطة واحدة عندما يتطلب الطلب ذلك.",
      "لا تفترض أن المطلوب إعادة صياغة كل فقرة، ولا تحافظ على ترتيب الفقرات إذا طلب الباحث إعادة التنظيم. ولا تغيّر البنية إذا لم يطلب ذلك.",
      "حافظ على المعنى العلمي والاقتباسات وأسماء الأعلام والأرقام والتوثيقات والإحالات. لا تخترع مصادر أو بيانات ولا تختصر مادة علمية لمجرد تقليل الحجم.",
      "locked=true: لا تعدّل الفقرة ولا تحذفها ولا تنقلها. textLocked=true: لا تغيّر نصها. deleteLocked=true: لا تحذفها.",
      "أخرج الترتيب النهائي في paragraphs. للفقرة الأصلية استخدم paragraphId. أرسل text فقط إذا تغير النص واتركه محذوفًا إن بقي كما هو. للفقرة الجديدة أنشئ newParagraphId فريدًا مع text.",
      "ضع معرّفات الفقرات المحذوفة في deletedParagraphIds. يجب أن يظهر كل معرّف أصلي مرة واحدة فقط في paragraphs أو deletedParagraphIds.",
      "كل text يجب أن يكون فقرة واحدة بلا فواصل أسطر؛ أنشئ عنصرين مستقلين عند الحاجة إلى فقرتين. أخرج JSON صالحًا فقط دون شرح.",
      "الهيئة: {\"status\":\"ready\",\"paragraphs\":[{\"paragraphId\":\"p00001\"},{\"paragraphId\":\"p00002\",\"text\":\"النص بعد التحرير\"},{\"newParagraphId\":\"new-1\",\"text\":\"فقرة جديدة\"}],\"deletedParagraphIds\":[]}.",
      "للاستيضاح فقط: {\"status\":\"clarify\",\"question\":\"سؤال محدد\"}.",
      "",
      "بيانات فقرات Word:",
      "<<<BEGIN_WORD_WORKSPACE>>>",
      JSON.stringify(input),
      "<<<END_WORD_WORKSPACE>>>",
      "",
      "طلب الباحث:",
      String(instruction || "").trim(),
      "",
      "أعد خطة التحرير النهائية وفق الهيئة المحددة."
    ].join("\n");
  }
  function makeRevision(captured, plan, instruction) {
    const workspace = {
      engine: ENGINE,
      targetStartIndex: captured.targetStartIndex,
      targetCount: captured.targetCount,
      documentParagraphs: captured.documentParagraphs.map(p => ({
        id: p.id, text: p.text, ooxml: p.ooxml, tableNestingLevel: p.tableNestingLevel
      })),
      sourceParagraphs: captured.paragraphs.map(p => ({
        id: p.id, text: p.text, ooxml: p.ooxml,
        tableNestingLevel: p.tableNestingLevel,
        locked: p.locked, textLocked: p.textLocked,
        deleteLocked: p.deleteLocked, lockReason: p.lockReason
      })),
      finalParagraphs: plan.paragraphs.map(p => ({
        paragraphId: p.paragraphId || "", newParagraphId: p.newParagraphId || "",
        text: p.text, isNew: p.isNew, sourceIndex: p.sourceIndex
      }))
    };
    const protectedCount = captured.paragraphs.filter(p => p.locked || p.textLocked || p.deleteLocked).length;
    return {
      engine: ENGINE, id: captured.id, targetType: captured.targetType,
      originalText: captured.originalText,
      text: plan.paragraphs.map(p => p.text).join("\r"),
      mode: "structure", planMode: plan.structureChanged ? "structure" : "text",
      status: "ready", applied: false, partialApplied: false,
      protectedParagraphCount: protectedCount,
      structureChanged: plan.structureChanged,
      contentChanged: plan.textChangedParagraphCount > 0,
      insertedParagraphCount: plan.insertedParagraphCount,
      deletedParagraphCount: plan.deletedParagraphCount,
      movedParagraphCount: plan.movedParagraphCount,
      textChangedParagraphCount: plan.textChangedParagraphCount,
      movedParagraphIds: plan.movedParagraphIds,
      textChangedParagraphIds: plan.textChangedParagraphIds,
      paragraphs: plan.paragraphs.map(p => ({
        paragraphId: p.paragraphId || "", newParagraphId: p.newParagraphId || "",
        text: p.text, isNew: p.isNew
      })),
      deletedParagraphIds: plan.deletedParagraphIds,
      deletedParagraphs: plan.deletedParagraphs,
      workspace: workspace,
      instruction: String(instruction || "").trim()
    };
  }
  async function prepareRevision(instruction, captured, options) {
    const settings = options || {}, bridge = root.ChatGPTWordBridge;
    if (!captured || captured.engine !== ENGINE || !captured.paragraphs || !captured.paragraphs.length) {
      error("لم يلتقط محرك Word المستقل فقرات المستند كاملة.");
    }
    if (!bridge || typeof bridge.preparePrompt !== "function") error("موصل ChatGPT غير جاهز.");
    if (!String(settings.wordChatId || "").trim()) error("تعذر تحديد محادثة Word المرتبطة بطلب التحرير.");
    const prompt = promptFor(instruction, captured);
    if (typeof TextEncoder !== "undefined" && new TextEncoder().encode(prompt).byteLength > 1990000) {
      error("تجاوزت بيانات المستند الحد الآمن للوسيط؛ لم يُقتطع النص ولم يُرسل.");
    }
    if (typeof settings.onProgress === "function") settings.onProgress({ progress: "يراجع ChatGPT المستند كاملًا ويعد خطة تحرير موحدة..." });
    const response = await bridge.preparePrompt(prompt, {
      wordChatId: String(settings.wordChatId), onProgress: settings.onProgress
    });
    const answer = String(response && response.answer || "").trim();
    if (!answer) error("لم يرجع ChatGPT خطة تحرير قابلة للتحقق.");
    const plan = validatePlan(answer, captured);
    if (plan.status === "clarify") return { ready: true, answer: plan.question, documentRevision: null, clarified: true };
    const revision = makeRevision(captured, plan, instruction);
    const protectedCount = captured.paragraphs.filter(p => p.locked || p.textLocked || p.deleteLocked).length;
    const summary = [
      "اكتملت معاينة التحرير المستقل للمستند.",
      "الفقرات الجديدة: " + plan.insertedParagraphCount + ".",
      "الفقرات المحذوفة: " + plan.deletedParagraphCount + ".",
      "الفقرات المنقولة: " + plan.movedParagraphCount + ".",
      "الفقرات المعاد صياغتها: " + plan.textChangedParagraphCount + ".",
      captured.targetType === "selection" ? "نطاق المعالجة: الفقرات المحددة كاملة." : "نطاق المعالجة: المستند كاملًا.",
      protectedCount ? "بقيت " + protectedCount + " فقرة أو موضعًا محميًا دون تغيير." : "لم تُرصد مواضع محمية ضمن نطاق التحرير.",
      "لم يتغير مستند Word؛ راجع الخطة ثم اختر تطبيق التعديلات."
    ].join("\n");
    return { ready: true, answer: summary, documentRevision: revision };
  }
  function sameSnapshot(live, saved) {
    return Array.isArray(live) && Array.isArray(saved) && live.length === saved.length &&
      live.every((p, i) => p.text === saved[i].text && p.ooxml === saved[i].ooxml &&
        p.tableNestingLevel === Number(saved[i].tableNestingLevel || 0));
  }
  async function applyRevision(revision) {
    if (!revision || revision.engine !== ENGINE || !revision.workspace ||
        revision.workspace.engine !== ENGINE || revision.status !== "ready") {
      error("المعاينة لا تخص محرك ChatGPT المستقل أو بياناتها غير مكتملة.");
    }
    if (revision.applied) return { applied: true, changedParts: 0 };
    requireWord();
    const saved = revision.workspace;
    const docSnapshot = saved.documentParagraphs || [];
    const source = saved.sourceParagraphs || [];
    const final = saved.finalParagraphs || [];
    const start = Number(saved.targetStartIndex), count = Number(saved.targetCount);
    if (!docSnapshot.length || !source.length || !final.length ||
        !Number.isInteger(start) || start < 0 || !Number.isInteger(count) || count !== source.length) {
      error("بيانات المعاينة غير مكتملة؛ أعد التقاط المستند ومراجعته.");
    }
    const expected = docSnapshot.slice(0, start).map(p => p.text)
      .concat(final.map(p => p.text))
      .concat(docSnapshot.slice(start + count).map(p => p.text));
    let changedParts = 0, mutationStarted = false;
    try {
      await Word.run(async context => {
        const body = context.document.body, collection = body.paragraphs;
        const live = await readParagraphs(context, collection, "المستند قبل التطبيق");
        if (!sameSnapshot(live, docSnapshot)) error("تغير نص المستند أو تنسيقه منذ إعداد المعاينة؛ أُوقف التطبيق. أعد مراجعته.");
        const target = Array.from(collection.items || []).slice(start, start + count);
        if (target.length !== source.length) error("تغير عدد فقرات نطاق التحرير؛ أوقف التطبيق.");
        const byId = new Map(source.map(p => [p.id, p]));
        if (!revision.structureChanged) {
          if (final.length !== target.length) error("لا تتطابق خطة النص مع فقرات Word.");
          final.forEach((item, i) => {
            const original = source[i];
            if (item.paragraphId !== original.id || item.isNew) error("تغير ترتيب الفقرات في خطة نصية؛ أوقف التطبيق.");
            if (item.text !== original.text) {
              if (original.locked || original.textLocked) error("تستهدف الخطة فقرة محمية.");
              target[i].getRange().insertOoxml(rewriteParagraphOoxml(original.ooxml, original.text, item.text), "Replace");
              changedParts++;
            }
          });
        } else {
          if (source.some(p => p.locked || p.textLocked || p.deleteLocked || p.tableNestingLevel > 0)) error("يتضمن النطاق فقرات ثابتة أو حواشي أو حقولًا أو عناصر داخل جدول؛ لا يمكن إعادة ترتيبه بأمان.");
          const anchor = target[0], first = final[0];
          if (!anchor || !anchor.getRange) error("تعذر تثبيت موضع بداية النطاق.");
          if (first.isNew) {
            anchor.getRange().insertText(first.text, "Replace");
          } else {
            const original = byId.get(first.paragraphId);
            if (!original) error("تعذر استعادة الفقرة الأولى في الخطة.");
            const xml = first.text === original.text ? original.ooxml :
              rewriteParagraphOoxml(original.ooxml, original.text, first.text);
            anchor.getRange().insertOoxml(xml, "Replace");
          }
          changedParts++;
          for (let i = final.length - 1; i >= 1; i--) {
            const item = final[i];
            if (item.isNew) anchor.insertParagraph(item.text, "After");
            else {
              const original = byId.get(item.paragraphId);
              if (!original) error("تعذر استعادة OOXML لإحدى الفقرات.");
              const xml = item.text === original.text ? original.ooxml :
                rewriteParagraphOoxml(original.ooxml, original.text, item.text);
              anchor.getRange().insertOoxml(xml, "After");
            }
            changedParts++;
          }
          for (let i = target.length - 1; i >= 1; i--) {
            if (typeof target[i].delete !== "function") error("لا يدعم Word حذف إحدى الفقرات بعد نقلها.");
            target[i].delete(); changedParts++;
          }
        }
        if (changedParts < 1) error("لا توجد تغييرات جديدة لإدراجها.");
        mutationStarted = true;
        await context.sync();
        const verify = body.paragraphs;
        verify.load("items"); await context.sync();
        const items = Array.from(verify.items || []);
        items.forEach(p => p.load("text"));
        await context.sync();
        const actual = items.map(p => text(p.text));
        if (actual.length !== expected.length || actual.some((p, i) => p !== expected[i])) {
          const e = new Error("لم يطابق المستند الناتج خطة المعاينة كاملة؛ تحقق من المستند قبل أي محاولة أخرى.");
          e.partialApply = true; e.changedParts = changedParts; throw e;
        }
      });
    } catch (e) {
      if (mutationStarted && e.partialApply !== true) {
        e.partialApply = true; e.changedParts = changedParts;
      }
      throw e;
    }
    return {
      applied: true, changedParts: changedParts,
      insertedParagraphs: Number(revision.insertedParagraphCount) || 0,
      deletedParagraphs: Number(revision.deletedParagraphCount) || 0,
      movedParagraphs: Number(revision.movedParagraphCount) || 0,
      rewrittenParagraphs: Number(revision.textChangedParagraphCount) || 0
    };
  }
  const api = Object.freeze({
    engine: ENGINE, capture: capture, extractParagraphXml: extractParagraphXml, buildReadResult: readResult,
    buildStructureResult: structureResult, prepareRevision: prepareRevision,
    validatePlan: validatePlan, rewriteParagraphOoxml: rewriteParagraphOoxml,
    applyRevision: applyRevision
  });
  root.ChatGPTWordWorkspace = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
