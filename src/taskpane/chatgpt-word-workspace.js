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

  // A wording change is a text operation, not a paragraph-structure replacement.
  // Replace only the paragraph's content range so its paragraph mark and
  // paragraph-level formatting stay in Word.
  function replaceParagraphText(paragraph, value) {
    if (!paragraph || typeof paragraph.getRange !== "function") {
      error("لا يستطيع Word الوصول إلى محتوى الفقرة المطلوب تحديثها.");
    }
    const contentRange = paragraph.getRange("Content");
    if (!contentRange || typeof contentRange.insertText !== "function") {
      error("لا يدعم Word استبدال نص الفقرة مع إبقاء علامة الفقرة وموضعها.");
    }
    return contentRange.insertText(String(value == null ? "" : value), "Replace");
  }

  // Resolve a Word write discrepancy locally. Retry once from a fresh
  // paragraph content range; if Word still rejects it, report the observed
  // text so the caller can preserve that paragraph and continue other edits.
  async function replaceParagraphTextWithFallback(context, paragraph, originalValue, desiredValue) {
    const original = text(originalValue);
    const desired = text(desiredValue);
    let lastError = null;
    let actual = original;
    for (let attempt = 0; attempt < 2; attempt++) {
      try {
        replaceParagraphText(paragraph, desired);
        paragraph.load("text");
        await context.sync();
        actual = text(paragraph.text);
        if (actual === desired) return { applied: true, actual: actual };
        lastError = new Error("لم يطابق Word النص المطلوب بعد الإدراج.");
      } catch (failure) {
        lastError = failure;
        try {
          paragraph.load("text");
          await context.sync();
          actual = text(paragraph.text);
          if (actual === desired) return { applied: true, actual: actual };
        } catch (_) {
          // Without a confirmed read, retrying could target an invalid range.
          throw new Error("تعذر التحقق من النص بعد محاولة التعديل: " +
            String(lastError.message || lastError));
        }
      }
      if (actual !== original) {
        error("تغير نص الفقرة بصورة غير متوقعة؛ تعذر التحقق من سلامة التطبيق.");
      }
    }
    return { applied: false, actual: actual, error: lastError };
  }

  // Apply revision highlighting only to the text content, never to the
  // paragraph mark or to unchanged paragraphs.
  const REVISION_TEXT_COLOR = "#FF0000";
  function setParagraphContentColor(paragraph, color) {
    if (!paragraph || typeof paragraph.getRange !== "function") {
      error("لا يستطيع Word الوصول إلى النص المعدّل لتنسيقه.");
    }
    const contentRange = paragraph.getRange("Content");
    if (!contentRange || !contentRange.font) {
      error("لا يدعم Word تنسيق النص المعدّل دون تغيير بقية المستند.");
    }
    contentRange.font.color = color;
    return contentRange;
  }

  function text(value) { return String(value == null ? "" : value).replace(/\r\n?/g, "\n").replace(/\n+$/g, ""); }
  function rangeText(value) { return String(value || "").replace(/\r\n?/g, "\n").replace(/\n+$/g, ""); }

  // Map paragraph records against Word's full-range text in document order.
  // Paragraph identity therefore does not depend on OOXML fragment parsing.
  function mapParagraphPositions(fullText, paragraphs) {
    const source = rangeText(fullText);
    let cursor = 0;
    return paragraphs.map(paragraph => {
      const paragraphText = text(paragraph && paragraph.text);
      let start = cursor;
      let end = cursor;
      let positionVerified = true;
      if (paragraphText) {
        start = source.indexOf(paragraphText, cursor);
        if (start < 0) {
          positionVerified = false;
          start = cursor;
        } else {
          end = start + paragraphText.length;
        }
      }
      const separatorMatch = source.slice(end).match(/^\n/);
      const separator = separatorMatch ? separatorMatch[0] : "";
      cursor = end + separator.length;
      return Object.assign({}, paragraph, {
        startOffset: start,
        endOffset: end,
        separator: separator,
        positionVerified: positionVerified
      });
    });
  }
  function requireWord() {
    if (typeof Word === "undefined" || !Word.run) error("اتصال Word غير متاح؛ افتح المستند ثم أعد المحاولة.");
    if (typeof Office !== "undefined" && Office.context && Office.context.requirements &&
        typeof Office.context.requirements.isSetSupported === "function" &&
        !Office.context.requirements.isSetSupported("WordApi", "1.3")) {
      error("يتطلب مسار ChatGPT المستقل WordApi 1.3 على الأقل؛ لم يُرسل المستند ولم يُعدّل.");
    }
  }
  function decodeXmlEntities(value) {
    return String(value || "")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&quot;/g, "\"")
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, "&");
  }

  function normalizeParagraphText(value) {
    return String(value || "")
      .replace(/\u0002/g, "")
      .replace(/\r\n?/g, "\n")
      .replace(/\n+$/g, "");
  }

  function paragraphTextFromXml(markup) {
    // Paragraph-property tab stops are formatting metadata, not text characters.
    const source = String(markup || "").replace(
      /<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr\s*>/gi, ""
    );
    const parts = [];
    const tokenPattern = /<((?:[A-Za-z_][\w.-]*:)?t)\b[^>]*>([\s\S]*?)<\/\1\s*>|<((?:[A-Za-z_][\w.-]*:)?(?:tab|br|cr))\b[^>]*\/?>/g;
    let match;
    while ((match = tokenPattern.exec(source)) !== null) {
      if (match[1]) parts.push(decodeXmlEntities(match[2]));
      else if (match[3]) {
        const name = match[3].slice(match[3].lastIndexOf(":") + 1);
        parts.push(name === "tab" ? "\t" : "\n");
      }
    }
    return normalizeParagraphText(parts.join(""));
  }

  function chooseParagraphCandidate(candidates, expectedText) {
    const list = Array.isArray(candidates) ? candidates : [];
    if (list.length === 1) return list[0];
    if (!list.length) return null;
    const expected = normalizeParagraphText(expectedText);
    if (expectedText !== undefined && expectedText !== null) {
      const matches = list.filter(candidate => paragraphTextFromXml(candidate) === expected);
      if (matches.length === 1) return matches[0];
    }
    return null;
  }

  function addInheritedNamespaces(paragraphMarkup, originalNode) {
    if (typeof XMLSerializer === "undefined" || !originalNode) return paragraphMarkup;
    const paragraph = originalNode.cloneNode(true);
    const xmlNamespace = "http://www.w3.org/2000/xmlns/";
    const declared = new Set();
    Array.from(paragraph.attributes || []).forEach(attribute => {
      if (attribute.namespaceURI === xmlNamespace) {
        declared.add(attribute.localName === "xmlns" ? "" : attribute.localName);
      }
    });
    const inherited = new Map();
    let ancestor = originalNode.parentElement;
    while (ancestor) {
      Array.from(ancestor.attributes || []).forEach(attribute => {
        if (attribute.namespaceURI !== xmlNamespace) return;
        const prefix = attribute.localName === "xmlns" ? "" : attribute.localName;
        if (!declared.has(prefix) && !inherited.has(prefix)) inherited.set(prefix, attribute.value);
      });
      ancestor = ancestor.parentElement;
    }
    inherited.forEach((uri, prefix) => {
      const qualifiedName = prefix ? "xmlns:" + prefix : "xmlns";
      paragraph.setAttributeNS(xmlNamespace, qualifiedName, uri);
    });
    return new XMLSerializer().serializeToString(paragraph);
  }

  function extractParagraphXml(ooxml, expectedText) {
    const source = String(ooxml || "");
    if (!source.trim()) return [];

    // Office normally returns a pkg:package envelope. Do not assume that
    // the WordprocessingML namespace URI or XML parser is identical across
    // Word hosts; if the namespace-aware lookup fails, use the independent
    // lexical extractor below rather than failing the entire capture.
    if (typeof DOMParser !== "undefined" && typeof XMLSerializer !== "undefined") {
      try {
        const documentNode = new DOMParser().parseFromString(source, "application/xml");
        const parseErrors = documentNode.getElementsByTagName &&
          documentNode.getElementsByTagName("parsererror");
        if (!parseErrors || parseErrors.length === 0) {
          let nodes = Array.from(documentNode.getElementsByTagNameNS(W_NS, "p") || []);
          if (!nodes.length && documentNode.getElementsByTagName) {
            nodes = Array.from(documentNode.getElementsByTagName("w:p") || []);
          }
          const markup = nodes.map(node => new XMLSerializer().serializeToString(node));
          const selectedMarkup = chooseParagraphCandidate(markup, expectedText);
          if (selectedMarkup) {
            const index = markup.indexOf(selectedMarkup);
            return [addInheritedNamespaces(selectedMarkup, nodes[index])];
          }
        }
      } catch (_) {
        // The lexical path below handles unsupported parser implementations
        // and XML package envelopes which are not exposed as DOM nodes.
      }
    }

    // The lexical path also handles an empty/self-closing w:p, prefixed tags,
    // a package envelope, and multiple paragraph nodes returned by Office.
    const candidates = [];
    const pattern = /<((?:[A-Za-z_][\w.-]*:)?p)\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1\s*>)/g;
    let match;
    while ((match = pattern.exec(source)) !== null) candidates.push(match[0]);
    const selected = chooseParagraphCandidate(candidates, expectedText);
    if (!selected) return [];

    const paragraphOpenMatch = selected.match(/^<[^>]+>/);
    if (!paragraphOpenMatch) return [];
    const paragraphOpen = paragraphOpenMatch[0];
    const declared = new Set();
    let ownMatch;
    const ownPattern = /\sxmlns(?::([A-Za-z_][\w.-]*))?=/g;
    while ((ownMatch = ownPattern.exec(paragraphOpen)) !== null) declared.add(ownMatch[1] || "");

    const paragraphStart = source.indexOf(selected);
    const beforeParagraph = source.slice(0, paragraphStart);
    const inherited = new Map();
    const namespacePattern = /\sxmlns(?::([A-Za-z_][\w.-]*))?=(["'])(.*?)\2/g;
    let namespaceMatch;
    while ((namespaceMatch = namespacePattern.exec(beforeParagraph)) !== null) {
      const prefix = namespaceMatch[1] || "";
      if (!declared.has(prefix)) inherited.set(prefix, namespaceMatch[3]);
    }
    if (!inherited.size) return [selected];
    const declarations = Array.from(inherited.entries()).map(([prefix, uri]) =>
      " xmlns" + (prefix ? ":" + prefix : "") + "=\"" + uri + "\""
    ).join("");
    if (/\/>$/.test(paragraphOpen)) {
      return [paragraphOpen.replace(/\/>$/, declarations + "/>")];
    }
    return [paragraphOpen.replace(/>$/, declarations + ">") + selected.slice(paragraphOpen.length)];
  }

  function wordDocumentXmlSpan(packageXml) {
    const source = String(packageXml || "");
    const partPattern = /<((?:[A-Za-z_][\w.-]*:)?part)\b([^>]*)>/gi;
    let partMatch;
    while ((partMatch = partPattern.exec(source)) !== null) {
      if (!/(?:[\w.-]+:)?name\s*=\s*["']\/word\/document\.xml["']/i.test(partMatch[2])) continue;
      const closeTag = "</" + partMatch[1] + ">";
      const partEnd = source.indexOf(closeTag, partPattern.lastIndex);
      if (partEnd < 0) continue;
      const partBody = source.slice(partPattern.lastIndex, partEnd);
      const xmlDataOpen = /<((?:[A-Za-z_][\w.-]*:)?xmlData)\b[^>]*>/i.exec(partBody);
      if (!xmlDataOpen) continue;
      const xmlDataClose = "</" + xmlDataOpen[1] + ">";
      const dataStart = partPattern.lastIndex + xmlDataOpen.index + xmlDataOpen[0].length;
      const dataEnd = source.indexOf(xmlDataClose, dataStart);
      if (dataEnd >= 0 && dataEnd <= partEnd) {
        return { start: dataStart, end: dataEnd, text: source.slice(dataStart, dataEnd) };
      }
    }
    return { start: 0, end: source.length, text: source };
  }

  function wordParagraphTag(documentXml) {
    const namespacePattern = /xmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*(["'])http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main\2/i;
    const match = namespacePattern.exec(String(documentXml || ""));
    return match && match[1] ? match[1] + ":p" : "w:p";
  }

  function escapeRegExp(value) {
    return String(value || "").replace(/[.*+?^$()|[\]\\]/g, "\\$&");
  }

  function wordParagraphMatches(documentXml) {
    const source = String(documentXml || "");
    const tag = escapeRegExp(wordParagraphTag(source));
    const pattern = new RegExp("<" + tag + "\\b[^>]*?(?:/>|>[\\s\\S]*?</" + tag + "\\s*>)", "gi");
    const matches = [];
    let match;
    while ((match = pattern.exec(source)) !== null) {
      matches.push({ markup: match[0], index: match.index, end: pattern.lastIndex });
    }
    return matches;
  }

  function xmlTagEnd(source, start) {
    let quote = "";
    for (let index = start; index < source.length; index++) {
      const character = source[index];
      if (quote) {
        if (character === quote) quote = "";
      } else if (character === '"' || character === "'") {
        quote = character;
      } else if (character === ">") {
        return index + 1;
      }
    }
    return -1;
  }

  // Parse element boundaries without depending on browser DOMParser support.
  // The parser is intentionally small: it records names and source offsets,
  // while rejecting malformed nesting instead of trying to repair Word XML.
  function parseXmlElementTree(markup) {
    const source = String(markup || "");
    const roots = [];
    const stack = [];
    let cursor = 0;
    while (cursor < source.length) {
      const start = source.indexOf("<", cursor);
      if (start < 0) break;
      if (source.startsWith("<!--", start)) {
        const end = source.indexOf("-->", start + 4);
        if (end < 0) return null;
        cursor = end + 3;
        continue;
      }
      if (source.startsWith("<![CDATA[", start)) {
        const end = source.indexOf("]]>", start + 9);
        if (end < 0) return null;
        cursor = end + 3;
        continue;
      }
      if (source.startsWith("<?", start)) {
        const end = source.indexOf("?>", start + 2);
        if (end < 0) return null;
        cursor = end + 2;
        continue;
      }
      if (source.startsWith("<!", start)) {
        const end = xmlTagEnd(source, start);
        if (end < 0) return null;
        cursor = end;
        continue;
      }
      const end = xmlTagEnd(source, start);
      if (end < 0) return null;
      const token = source.slice(start, end);
      if (/^<\//.test(token)) {
        const closing = token.match(/^<\/\s*([^\s>]+)\s*>$/);
        if (!closing || !stack.length) return null;
        const node = stack.pop();
        if (node.name !== closing[1]) return null;
        node.closeStart = start;
        node.end = end;
      } else {
        const opening = token.match(/^<\s*([^\s/>]+)/);
        if (!opening) return null;
        const node = {
          name: opening[1],
          start: start,
          openEnd: end,
          closeStart: end,
          end: end,
          children: []
        };
        if (stack.length) stack[stack.length - 1].children.push(node);
        else roots.push(node);
        if (!/\/\s*>$/.test(token)) stack.push(node);
      }
      cursor = end;
    }
    if (stack.length) return null;
    return roots;
  }

  function xmlLocalName(qualifiedName) {
    const parts = String(qualifiedName || "").split(":");
    return parts[parts.length - 1];
  }

  function findXmlDescendant(node, localName) {
    if (!node) return null;
    for (const child of node.children || []) {
      if (xmlLocalName(child.name) === localName) return child;
      const nested = findXmlDescendant(child, localName);
      if (nested) return nested;
    }
    return null;
  }

  // Build a real OOXML package for insertOoxml. Only the selected direct
  // body paragraph is retained in document.xml; every other package part
  // (relationships, styles, numbering, media, notes, themes and content
  // types) is kept byte-for-byte so relationship IDs and dependent parts
  // remain available to Word during import.
  function buildParagraphInsertionPackage(packageXml, paragraphXml, expectedText) {
    const source = String(packageXml || "");
    const expected = normalizeParagraphText(expectedText);
    if (!/<(?:[A-Za-z_][\w.-]*:)?package\b/i.test(source) ||
        !source.includes("http://schemas.microsoft.com/office/2006/xmlPackage") ||
        !/(?:[\w.-]+:)?name\s*=\s*["']\/word\/document\.xml["']/i.test(source)) {
      error("لم يُرجع Word حزمة OOXML تحتوي جزء المستند المطلوب لإدراج الفقرة.");
    }
    if (!paragraphXml || paragraphTextFromXml(paragraphXml) !== expected) {
      error("لا تطابق بنية الفقرة المستخرجة نص الفقرة الأصلية؛ أُوقف النقل حمايةً للمحتوى.");
    }

    const span = wordDocumentXmlSpan(source);
    if (!span || span.start < 0 || span.end <= span.start) {
      error("تعذر تحديد جزء word/document.xml داخل حزمة Word.");
    }
    const roots = parseXmlElementTree(span.text);
    const documentRoot = (roots || []).find(node => xmlLocalName(node.name) === "document");
    const body = documentRoot && findXmlDescendant(documentRoot, "body");
    if (!body || body.end <= body.openEnd || body.closeStart < body.openEnd) {
      error("تعذر تحليل بنية document.xml دون فقد عناصره.");
    }

    const directParagraphs = (body.children || []).filter(node =>
      xmlLocalName(node.name) === "p"
    );
    const matches = directParagraphs.filter(node =>
      paragraphTextFromXml(span.text.slice(node.start, node.end)) === expected
    );
    if (matches.length !== 1) {
      error("لم يمكن تحديد فقرة مباشرة واحدة مطابقة للنص داخل document.xml؛ أُوقف النقل دون تغيير المستند.");
    }

    const selected = matches[0];
    const selectedMarkup = span.text.slice(selected.start, selected.end);

    // Body-level sectPr describes the source document's section, not the
    // paragraph being moved. Keep the document/body envelopes and their
    // namespace declarations, but do not import document-level layout state.
    const isolatedDocumentXml =
      span.text.slice(documentRoot.start, documentRoot.openEnd) +
      span.text.slice(body.start, body.openEnd) +
      selectedMarkup +
      span.text.slice(body.closeStart, body.end) +
      span.text.slice(documentRoot.closeStart, documentRoot.end);
    const isolatedPackage =
      source.slice(0, span.start) +
      isolatedDocumentXml +
      source.slice(span.end);

    // Validate the package we are about to hand to Word, not just the source
    // fragment. This guards against malformed boundaries and accidental
    // retention of adjacent body paragraphs.
    const isolatedSpan = wordDocumentXmlSpan(isolatedPackage);
    const isolatedRoots = parseXmlElementTree(isolatedSpan.text);
    const isolatedDocument = (isolatedRoots || []).find(node =>
      xmlLocalName(node.name) === "document"
    );
    const isolatedBody = isolatedDocument && findXmlDescendant(isolatedDocument, "body");
    const isolatedParagraphs = (isolatedBody && isolatedBody.children || []).filter(node =>
      xmlLocalName(node.name) === "p"
    );
    if (!isolatedBody || (isolatedBody.children || []).length !== 1 ||
        isolatedParagraphs.length !== 1 ||
        paragraphTextFromXml(isolatedSpan.text.slice(
          isolatedParagraphs[0].start, isolatedParagraphs[0].end
        )) !== expected) {
      error("فشل التحقق من حزمة الفقرة المستقلة؛ لم يُجر أي تغيير في المستند.");
    }
    return isolatedPackage;
  }

  function locks(xml, tableLevel, paragraphText, hasStableParagraphXml, positionVerified) {
    const tracked = /<w:(?:ins|del|moveFrom|moveTo)\b/i.test(xml);
    const table = Number(tableLevel) > 0;
    const bookmark = /<w:bookmark(?:Start|End)\b/i.test(xml);
    const comments = /<w:commentRange(?:Start|End)\b|<w:commentReference\b/i.test(xml);
    const footnote = /<w:footnoteReference\b|<w:endnoteReference\b/i.test(xml);
    // Formatting tab stops in pPr are not literal tabs in paragraph text.
    const paragraphContentXml = String(xml || "").replace(
      /<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr\s*>/gi, ""
    );
    const field = /<w:fldChar\b|<w:instrText\b|<w:br\b/i.test(xml) ||
      /<w:tab\b/i.test(paragraphContentXml);
    const fixedBlock = /<w:(?:sdt|altChunk|sectPr|permStart|permEnd|subDoc)\b/i.test(xml);
    const embedded = /<w:(?:drawing|pict|object|customXml|smartTag)\b|\br:(?:id|embed|link)=/i.test(xml);
    const hyperlink = /<w:hyperlink\b/i.test(xml);
    const structureUnavailable = hasStableParagraphXml === false;
    const positionUnavailable = positionVerified === false;
    const reason = [
      tracked ? "تغييرات متعقبة سابقة" : "",
      table ? "فقرة داخل جدول" : "",
      bookmark ? "علامة مرجعية موضعية" : "",
      comments ? "تعليق أو نطاق تعليق" : "",
      footnote ? "إحالة حاشية" : "",
      field ? "حقل أو فاصل Word" : "",
      fixedBlock ? "بنية موضعية خاصة في Word" : "",
      structureUnavailable ? "تعذر تثبيت بنية الفقرة بصيغة Word" : "",
      positionUnavailable ? "تعذر ربط الفقرة بموضعها في نص المستند" : "",
      embedded ? "عنصر مضمّن" : "",
      hyperlink ? "رابط تشعبي" : ""
    ].filter(Boolean).join("؛ ");
    return {
      // These observations describe editing risks, not editorial prohibitions.
      // Keep legacy flags false for older project instructions. Word itself
      // and the operation-specific preflight still enforce real capabilities.
      locked: false,
      textLocked: false,
      deleteLocked: false,
      lockReason: reason,
      editWarning: reason
    };
  }
  async function readParagraphs(context, collection, label, reference) {
    if (!collection || typeof collection.load !== "function") error("لا يدعم Word قراءة " + label + " على هيئة فقرات.");
    collection.load("items");
    await context.sync();
    const items = Array.from(collection.items || []);
    if (!items.every(p => p && typeof p.load === "function")) {
      error("تعذر قراءة نص جميع فقرات " + label + " من Word.");
    }

    // Text and paragraph order are the primary capture. OOXML is supplementary:
    // an ambiguous fragment is reported, without discarding the paragraph text.
    const xmlResults = items.map(() => null);
    items.forEach((p, index) => {
      p.load("text,tableNestingLevel");
      try {
        // Paragraph.getOoxml() returns the OOXML for this paragraph object
        // directly. Prefer it over Range.getOoxml(), whose returned range
        // package can include neighbouring paragraph content on some hosts.
        if (typeof p.getOoxml === "function") {
          xmlResults[index] = p.getOoxml();
        } else {
          const range = typeof p.getRange === "function" ? p.getRange() : null;
          if (range && typeof range.getOoxml === "function") {
            xmlResults[index] = range.getOoxml();
          }
        }
      } catch (_) {
        xmlResults[index] = null;
      }
    });

    try {
      await context.sync();
    } catch (_) {
      // If an OOXML request fails in the batch, retry the text properties alone.
      // This preserves the readable content while treating the missing structure
      // as an advisory during planning; structural moves still need valid OOXML.
      xmlResults.fill(null);
      items.forEach(p => p.load("text,tableNestingLevel"));
      try {
        await context.sync();
      } catch (textError) {
        error("تعذر قراءة نص فقرات " + label + " من Word: " +
          String(textError && textError.message || textError));
      }
    }

    const records = items.map((p, i) => {
      const rawXml = String(xmlResults[i] && xmlResults[i].value || "");
      const paragraphXml = rawXml ? extractParagraphXml(rawXml, p.text) : [];
      // Keep the extracted paragraph separately from the original package.
      // A multi-paragraph source package is acceptable when exactly one
      // direct body paragraph matches this paragraph's text; the apply stage
      // will build and validate an isolated insertion package.
      const hasStableParagraphXml = paragraphXml.length === 1 && Boolean(paragraphXml[0]);
      return {
        id: "p" + String(i + 1).padStart(5, "0"),
        index: i,
        targetIndex: i,
        text: text(p.text),
        ooxml: hasStableParagraphXml ? paragraphXml[0] : "",
        tableNestingLevel: Number(p.tableNestingLevel) || 0,
        hasStableParagraphXml: hasStableParagraphXml,
        rawXml: rawXml
      };
    });

    const referenceText = typeof reference === "string"
      ? rangeText(reference)
      : reference && typeof reference.text === "string"
        ? rangeText(reference.text)
        : null;
    const positioned = referenceText === null
      ? records
      : mapParagraphPositions(referenceText, records);

    return positioned.map(record => {
      const clean = Object.assign({}, record);
      const rawXml = clean.rawXml;
      const hasStableParagraphXml = clean.hasStableParagraphXml;
      delete clean.rawXml;
      delete clean.hasStableParagraphXml;
      clean.rawOoxml = rawXml;
      return Object.assign(clean, locks(
        hasStableParagraphXml ? record.ooxml : "",
        record.tableNestingLevel,
        record.text,
        hasStableParagraphXml,
        record.positionVerified
      ));
    });
  }
  function findSelectionStart(all, selected) {
    if (!selected.length) error("لا توجد فقرات كاملة في التحديد.");
    const candidates = [];
    for (let start = 0; start <= all.length - selected.length; start++) {
      let good = true;
      for (let n = 0; n < selected.length; n++) {
        if (all[start + n].text !== selected[n].text ||
            Number(all[start + n].tableNestingLevel || 0) !== Number(selected[n].tableNestingLevel || 0)) {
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
      const bodyRange = typeof body.getRange === "function" ? body.getRange() : null;
      const selection = context.document.getSelection();
      if (bodyRange && typeof bodyRange.load === "function") bodyRange.load("text");
      selection.load("text");
      const all = await readParagraphs(context, body.paragraphs, "المستند", bodyRange);
      const selectedText = String(selection.text || "");
      const useSelection = scope === "selection" ||
        (scope === "auto" && rangeText(selectedText).trim().length > 0);
      let target = all;
      let start = 0;
      let targetType = "document";
      if (useSelection) {
        if (!rangeText(selectedText).trim()) error("طلبت معالجة النص المحدد، لكن لا يوجد تحديد نشط في Word.");
        const selected = await readParagraphs(context, selection.paragraphs, "التحديد", selectedText);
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
      editWarning: p.editWarning || p.lockReason || "",
      textLocked: p.textLocked, deleteLocked: p.deleteLocked,
      tableNestingLevel: p.tableNestingLevel
    }));
  }
  async function buildDocumentContext(captured) {
    if (!captured || captured.engine !== ENGINE ||
        !Array.isArray(captured.paragraphs) || !captured.paragraphs.length) {
      error("لا يمكن إنشاء ملف سياق من مستند Word غير ملتقط.");
    }
    const payload = {
      format: "researchtools-word-context-v1",
      scope: captured.targetType,
      paragraphCount: captured.paragraphs.length,
      paragraphs: exposedParagraphs(captured).map(p => ({
        paragraphId: p.paragraphId,
        index: p.index,
        text: p.text,
        locked: Boolean(p.locked),
        textLocked: Boolean(p.textLocked),
        deleteLocked: Boolean(p.deleteLocked),
        lockReason: String(p.lockReason || ""),
        editWarning: String(p.editWarning || p.lockReason || ""),
        tableNestingLevel: Number(p.tableNestingLevel) || 0
      }))
    };
    const canonical = JSON.stringify(payload);
    const cryptoApi = root.crypto || (typeof crypto !== "undefined" ? crypto : null);
    const Encoder = root.TextEncoder || (typeof TextEncoder !== "undefined" ? TextEncoder : null);
    if (!cryptoApi || !cryptoApi.subtle || !Encoder) {
      error("لا تتوفر آلية التحقق من بصمة ملف سياق Word؛ أوقف الإرسال لتجنب إعادة استخدام نسخة غير مؤكدة.");
    }
    const digest = await cryptoApi.subtle.digest("SHA-256", new Encoder().encode(canonical));
    const versionId = Array.from(new Uint8Array(digest))
      .map(byte => byte.toString(16).padStart(2, "0")).join("");
    const documentPayload = Object.assign({}, payload, { versionId });
    const fileName = "word-document-context-" + versionId.slice(0, 24) + ".txt";
    const fileContent = "<WORD_DOCUMENT_CONTEXT>\n" +
      JSON.stringify(documentPayload, null, 2) +
      "\n</WORD_DOCUMENT_CONTEXT>";
    // The full snapshot is retained locally. Only individual messages are
    // limited; large snapshots are delivered in successive text parts.
    return {
      format: payload.format,
      versionId,
      fileName,
      mimeType: "text/plain",
      content: fileContent,
      scope: payload.scope,
      paragraphCount: payload.paragraphCount
    };
  }

  function buildDocumentContextReference(context, delivery, replacesVersionId) {
    if (!context || !context.versionId || !context.fileName) {
      error("بيانات مرجع سياق مستند Word غير مكتملة.");
    }
    const reference = {
      format: context.format || "researchtools-word-context-v1",
      versionId: context.versionId,
      fileName: context.fileName,
      scope: context.scope,
      paragraphCount: context.paragraphCount,
      delivery: delivery || "inline",
      transport: "inline"
    };
    if (replacesVersionId) reference.replacesVersionId = String(replacesVersionId);
    return "<WORD_DOCUMENT_CONTEXT_REF>\n" +
      JSON.stringify(reference) +
      "\n</WORD_DOCUMENT_CONTEXT_REF>";
  }

  // Empirical operating limit agreed with the researcher. Count the entire
  // outgoing message, not just the prose of the document. The byte ceiling
  // reflects the existing relay transport, not a ChatGPT context-window limit.
  const MAX_PASTE_WORDS = 22000;
  const MAX_RELAY_PROMPT_BYTES = 1990000;
  function pasteWordCount(value) {
    return (String(value || "").match(/\S+/gu) || []).length;
  }
  function fitsTextMessage(value) {
    const Encoder = root.TextEncoder || (typeof TextEncoder !== "undefined" ? TextEncoder : null);
    return pasteWordCount(value) <= MAX_PASTE_WORDS &&
      (!Encoder || new Encoder().encode(value).byteLength <= MAX_RELAY_PROMPT_BYTES);
  }
  function textContextMessages(prompt, delivery) {
    const base = String(prompt || "").trim();
    if (!fitsTextMessage(base)) error("تجاوز الطلب نفسه حد 22000 كلمة أو سعة رسالة الوسيط.");
    if (!delivery || delivery.delivery === "reused") return [base];
    const context = delivery.context;
    if (!context || !context.content) error("بيانات السياق النصي للمستند غير متاحة.");
    const note = "سياق المستند مضمّن نصيًا في هذه الرسالة، وليس ملفًا مرفقًا يدويًا. اعتمد معرّف النسخة والفقرات الواردة فيه.";
    const single = base + "\n\n" + note + "\n" + context.content;
    if (fitsTextMessage(single)) return [single];

    const envelope = String(context.content).match(/^<WORD_DOCUMENT_CONTEXT>\s*([\s\S]*?)\s*<\/WORD_DOCUMENT_CONTEXT>$/);
    if (!envelope) error("تعذر تقسيم بنية سياق المستند.");
    const data = JSON.parse(envelope[1]);
    if (!Array.isArray(data.paragraphs) || !data.paragraphs.length ||
        data.versionId !== context.versionId) error("تعذر التحقق من نسخة السياق قبل تقسيمها.");
    const { paragraphs, ...meta } = data;
    const groups = [];
    let group = [];
    function render(items, part, total, last) {
      const header = "سياق Word النصي، الجزء " + part + " من " + total + "، للنسخة " + context.versionId + ". " +
        "الأجزاء متتابعة في المحادثة نفسها. اجمع الفقرات بمعرّفاتها الأصلية؛ عند وجود textFragment اجمع text حسب textOffset (وحدات UTF-16)، دون حذف أو إضافة فواصل. " +
        (last ? "هذا آخر جزء؛ نفّذ طلب الباحث بعد جمع الأجزاء كلها." :
          'لا تنفذ المهمة بعد. أكد استلام هذا الجزء فقط بصيغة JSON: ' +
          JSON.stringify({ status: "context_part_received", versionId: context.versionId, part }));
      const body = "<WORD_DOCUMENT_CONTEXT>\n" + JSON.stringify({
        ...meta, partIndex: part, partCount: total, paragraphs: items
      }, null, 2) + "\n</WORD_DOCUMENT_CONTEXT>";
      return (last ? base + "\n\n" : "") + header + "\n" + body;
    }
    // Reserve room for both the final request and an acknowledgement header.
    // The placeholder numbers are longer than any feasible part index.
    const placeholder = 999999999;
    const fits = items => fitsTextMessage(render(items, placeholder, placeholder, true)) &&
      fitsTextMessage(render(items, placeholder, placeholder, false));
    function flush() { if (group.length) groups.push(group); group = []; }
    for (const paragraph of paragraphs) {
      if (fits(group.concat([paragraph]))) {
        group.push(paragraph);
        continue;
      }
      flush();
      if (fits([paragraph])) {
        group.push(paragraph);
        continue;
      }
      // A single exceptionally large paragraph must also be transferable.
      // Split only its text; repeat its identity and exact offsets so the
      // model can reconstruct the original paragraph without changing IDs.
      const original = String(paragraph.text || "");
      let offset = 0;
      while (offset < original.length) {
        const fragment = end => ({
          ...paragraph, text: original.slice(offset, end), textFragment: true,
          textOffset: offset, textLength: original.length
        });
        let low = offset + 1, high = original.length, end = offset;
        while (low <= high) {
          const mid = Math.floor((low + high) / 2);
          if (fits([fragment(mid)])) { end = mid; low = mid + 1; }
          else high = mid - 1;
        }
        // Avoid splitting a Unicode surrogate pair.
        if (end < original.length && /[\uD800-\uDBFF]/.test(original.charAt(end - 1))) end--;
        if (end <= offset) error("تجاوزت بيانات فقرة واحدة سعة رسالة الوسيط.");
        if (end < original.length) {
          const tail = original.slice(offset, end);
          const boundary = tail.search(/\s+\S*$/u);
          if (boundary > tail.length / 2) end = offset + boundary;
        }
        groups.push([fragment(end)]);
        offset = end;
      }
      if (!original.length) error("تجاوزت البيانات المصاحبة لفقرة واحدة سعة الرسالة.");
    }
    flush();
    const messages = groups.map((items, index) => render(items, index + 1, groups.length, index === groups.length - 1));
    if (!messages.length || messages.some(message => !fitsTextMessage(message))) {
      error("تعذر تقسيم سياق المستند ضمن حد الرسائل المعتمد.");
    }
    return messages;
  }

  async function sendContextPrompt(bridge, prompt, delivery, options) {
    const settings = options || {};
    const messages = textContextMessages(prompt, delivery);
    let response, conversationUrl = String(delivery && delivery.conversationUrl || "");
    for (let index = 0; index < messages.length; index++) {
      const last = index === messages.length - 1;
      if (messages.length > 1 && typeof settings.onProgress === "function") {
        settings.onProgress({ progress: "ينقل سياق Word نصيًا: الجزء " + (index + 1) + " من " + messages.length + "..." });
      }
      response = await bridge.preparePrompt(messages[index], {
        wordChatId: settings.wordChatId,
        // Intermediate acknowledgements are not the researcher's answer.
        onProgress: last ? settings.onProgress : undefined,
        attachment: null
      });
      const actual = String(response && response.conversationUrl || "");
      if (conversationUrl && actual && actual !== conversationUrl) {
        error("تغيرت محادثة ChatGPT أثناء نقل سياق المستند؛ لم تُعتمد الإجابة.");
      }
      if (actual) conversationUrl = actual;
      if (!last) {
        if (!actual) error("لم يؤكد الموصل محادثة الجزء " + (index + 1) + " من سياق Word.");
        const ack = parseJson(response && response.answer);
        if (!ack || ack.status !== "context_part_received" ||
            ack.versionId !== delivery.context.versionId || Number(ack.part) !== index + 1) {
          error("لم يؤكد ChatGPT استلام الجزء " + (index + 1) + " من سياق المستند؛ أوقف النقل دون تطبيق تعديل.");
        }
      }
    }
    return response;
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
  function paragraphIdConflict(message) {
    const failure = new Error(message);
    failure.code = "WORD_PLAN_ID_CONFLICT";
    throw failure;
  }

  function retainedParagraph(original, next = original.text) {
    return {
      paragraphId: original.id, text: next, isNew: false, sourceIndex: original.targetIndex,
      originalText: original.text, ooxml: original.ooxml, locked: original.locked,
      textLocked: original.textLocked, deleteLocked: original.deleteLocked,
      lockReason: original.lockReason
    };
  }

  // A missing identifier means KEEP, not DELETE. Anchor omitted paragraphs to
  // the stable subsequence of explicitly retained originals. This preserves
  // their relative source order without undoing any explicit model ordering
  // or relocating omitted paragraphs through OOXML.
  function retainOmittedParagraphs(source, explicit, used, deleted) {
    const omitted = source.filter(p => !used.has(p.id) && !deleted.has(p.id));
    if (!omitted.length) return explicit;
    const stableIds = longestCommonSubsequenceIds(
      source.filter(p => used.has(p.id)).map(p => p.id),
      explicit.filter(p => !p.isNew).map(p => p.paragraphId)
    );
    if (!stableIds.length) return omitted.map(p => retainedParagraph(p)).concat(explicit);
    const stable = new Set(stableIds), before = new Map();
    let pending = [];
    source.forEach(p => {
      if (!used.has(p.id) && !deleted.has(p.id)) pending.push(retainedParagraph(p));
      else if (stable.has(p.id)) {
        if (pending.length) before.set(p.id, pending);
        pending = [];
      }
    });
    const tailAnchor = stableIds[stableIds.length - 1];
    const completed = [];
    explicit.forEach(item => {
      const leading = before.get(item.paragraphId);
      if (leading) leading.forEach(p => completed.push(p));
      completed.push(item);
      if (item.paragraphId === tailAnchor) pending.forEach(p => completed.push(p));
    });
    return completed;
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
    const used = new Set(), deleted = new Set(), newIds = new Set();
    let final = [];
    data.deletedParagraphIds.forEach(raw => {
      const id = String(raw || "").trim();
      if (deleted.has(id)) paragraphIdConflict("معرّف حذف مكرر: " + id);
      if (!id || !byId.has(id)) error("معرّف حذف غير موجود: " + id);
      deleted.add(id);
    });
    // A single replacement may cover the entire selection. Expand only
    // unambiguous, non-structural plans before validating each paragraph.
    let entries = data.paragraphs;
    const first = entries[0];
    if (captured.targetType === "selection" && source.length > 1 &&
        entries.length === 1 && !deleted.size && first && !first.newParagraphId &&
        first.paragraphId === source[0].id && typeof first.text === "string" &&
        /\n/.test(text(first.text))) {
      const parts = first.text.replace(/\r\n?/g, "\n").replace(/\n$/, "").split("\n");
      if (parts.length !== source.length) error("عدد فقرات الصياغة لا يطابق التحديد.");
      entries = source.map((p, i) => {
        const part = parts[i];
        if (!part.trim() && p.text.trim()) error("لا يجوز إفراغ فقرة ضمن الصياغة المجمعة.");
        if (part.split("\u0002").length !== p.text.split("\u0002").length)
          error("تغيّر عدد علامات الحواشي في إحدى الفقرات المحددة.");
        return { paragraphId: p.id, text: part };
      });
    }
    entries.forEach((item, index) => {
      if (!item || typeof item !== "object" || Array.isArray(item)) error("عنصر فقرة غير صالح في الموضع " + (index + 1));
      const id = String(item.paragraphId || "").trim();
      const newId = String(item.newParagraphId || "").trim();
      if (id && newId) paragraphIdConflict("لا يجوز الجمع بين paragraphId وnewParagraphId في العنصر نفسه: " + id + " / " + newId);
      if (!id && !newId) error("تفتقد إحدى الفقرات معرّفها.");
      if (Object.prototype.hasOwnProperty.call(item, "text") && typeof item.text !== "string") error("نص الفقرة يجب أن يكون قيمة نصية.");
      if (id) {
        const original = byId.get(id);
        if (!original) error("معرّف فقرة غير موجود: " + id);
        if (used.has(id) || deleted.has(id)) paragraphIdConflict("تكرر معرّف الفقرة أو ورد في الخطة والحذف معًا: " + id);
        used.add(id);
        const next = Object.prototype.hasOwnProperty.call(item, "text") ? text(item.text) : original.text;
        if (next !== original.text && /\n/.test(next)) error("يجب أن يحتوي text على فقرة واحدة؛ أنشئ فقرة مستقلة لكل مقطع.");
        final.push(retainedParagraph(original, next));
      } else {
        if (newIds.has(newId) || byId.has(newId)) paragraphIdConflict("معرّف فقرة جديدة مكرر: " + newId);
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
    const retainedOmittedParagraphIds = source
      .filter(p => !used.has(p.id) && !deleted.has(p.id)).map(p => p.id);
    final = retainOmittedParagraphs(source, final, used, deleted);
    if (!final.length) error("لا يمكن أن يصبح نطاق التحرير خاليًا من الفقرات.");
    const oldIds = source.map(p => p.id);
    const structureChanged = final.some((p, i) => p.isNew || p.paragraphId !== oldIds[i]) ||
      deleted.size > 0 || final.length !== source.length;
    const textChangedParagraphIds = final.filter(p => !p.isNew && p.text !== p.originalText).map(p => p.paragraphId);
    const retainedSourceIds = source.filter(p => !deleted.has(p.id)).map(p => p.id);
    const finalExistingIds = final.filter(p => !p.isNew).map(p => p.paragraphId);
    const stableIds = longestCommonSubsequenceIds(retainedSourceIds, finalExistingIds);
    const stableSet = new Set(stableIds);
    const movedParagraphIds = finalExistingIds.filter(id => !stableSet.has(id));
    const deletedParagraphs = source.filter(p => deleted.has(p.id)).map(p => ({
      paragraphId: p.id, text: p.text, lockReason: p.lockReason || ""
    }));
    const rewritten = new Set(textChangedParagraphIds);
    const moved = new Set(movedParagraphIds);
    const editWarnings = [];
    source.forEach(p => {
      const reason = String(p.editWarning || p.lockReason ||
        ((p.locked || p.textLocked || p.deleteLocked) ? "عنصر خاص في Word" : ""));
      if (!reason) return;
      const operations = [];
      if (deleted.has(p.id)) operations.push("حذف");
      if (rewritten.has(p.id)) operations.push("إعادة صياغة");
      if (moved.has(p.id)) operations.push("نقل");
      if (operations.length) editWarnings.push({
        paragraphId: p.id, operations, reason,
        mayRemoveElements: deleted.has(p.id) || rewritten.has(p.id)
      });
    });
    return {
      status: "ready", structureChanged: structureChanged,
      editWarnings,
      retainedOmittedParagraphIds,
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
  function makeRevision(captured, plan, instruction) {
    const workspace = {
      engine: ENGINE,
      targetStartIndex: captured.targetStartIndex,
      targetCount: captured.targetCount,
      documentParagraphs: captured.documentParagraphs.map(p => ({
        id: p.id, text: p.text, ooxml: p.ooxml,
        rawOoxml: p.rawOoxml, tableNestingLevel: p.tableNestingLevel
      })),
      sourceParagraphs: captured.paragraphs.map(p => ({
        id: p.id, text: p.text, ooxml: p.ooxml, rawOoxml: p.rawOoxml,
        tableNestingLevel: p.tableNestingLevel,
        locked: p.locked, textLocked: p.textLocked,
        deleteLocked: p.deleteLocked, lockReason: p.lockReason
      })),
      finalParagraphs: plan.paragraphs.map(p => ({
        paragraphId: p.paragraphId || "", newParagraphId: p.newParagraphId || "",
        text: p.text, isNew: p.isNew, sourceIndex: p.sourceIndex
      }))
    };
    return {
      engine: ENGINE, id: captured.id, targetType: captured.targetType,
      originalText: captured.originalText,
      text: plan.paragraphs.map(p => p.text).join("\r"),
      mode: "structure", planMode: plan.structureChanged ? "structure" : "text",
      status: "ready", applied: false, partialApplied: false,
      protectedParagraphCount: 0,
      editWarnings: plan.editWarnings,
      retainedOmittedParagraphIds: plan.retainedOmittedParagraphIds,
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
  async function validatePlanWithConflictRecovery(response, captured, versionId, settings, requireVersion) {
    let answer = String(response && response.answer || "").trim();
    const data = parseJson(answer);
    if ((requireVersion || data.versionId) && String(data.versionId || "") !== versionId) {
      error("خطة التحرير لا تطابق نسخة المستند المرسلة.");
    }
    try {
      return { plan: validatePlan(answer, captured), response };
    } catch (failure) {
      if (failure.code !== "WORD_PLAN_ID_CONFLICT") throw failure;
      const conversationUrl = String(response && response.conversationUrl || "").trim();
      const bridge = root.ChatGPTWordBridge;
      if (!conversationUrl || !bridge || typeof bridge.preparePrompt !== "function" ||
          !String(settings.wordChatId || "").trim()) throw failure;
      // Do not guess which conflicting editorial instruction to execute.
      // Request one correction in the same conversation, using its current
      // context rather than sending the document or previous plan again.
      if (typeof settings.onProgress === "function") settings.onProgress({
        progress: "يصحح ChatGPT تعارضًا في معرّفات خطة التحرير..."
      });
      const prompt = "صحح تعارض معرّفات الفقرات في خطة التحرير الأخيرة: " +
        failure.message + "\nراجع جميع المعرّفات المتعارضة، وحافظ على بقية القرارات التحريرية. " +
        "أعد خطة التحرير المصححة كاملة بصيغة JSON وفق السياق نفسه، بمعرّف النسخة " +
        versionId + ". الفقرات غير المذكورة تبقى كما هي، ولا يُحذف إلا ما يرد صراحةً في deletedParagraphIds.";
      const corrected = await sendContextPrompt(bridge, prompt, null, settings);
      if (String(corrected && corrected.conversationUrl || "").trim() !== conversationUrl) {
        error("تغيرت المحادثة أثناء تصحيح خطة التحرير؛ لم تُعدّ أي معاينة.");
      }
      answer = String(corrected.answer || "").trim();
      const correctedData = parseJson(answer);
      if (correctedData.versionId !== versionId) {
        error("خطة التحرير المصححة لا تطابق نسخة المستند المرسلة.");
      }
      return { plan: validatePlan(answer, captured), response: corrected };
    }
  }

  // Only protocol-shaped responses enter the strict plan validator.
  // Ordinary analysis, including prose containing JSON examples, is a final answer.
  function classifyRevisionReply(answer) {
    const source = String(answer || "").trim();
    const final = source.match(/^<FINAL>([\s\S]*?)<\/FINAL>\s*$/i);
    if (final) return { final: true, answer: final[1].trim() };
    const tick = String.fromCharCode(96).repeat(3);
    const stripped = source.replace(new RegExp("^" + tick + "(?:json)?\\s*", "i"), "")
      .replace(new RegExp("\\s*" + tick + "\\s*$"), "")
      .replace(/^~~~(?:json)?\s*/i, "").replace(/\s*~~~\s*$/, "").trim();
    const protocol = /(?:^|\n)[ \t]*\{\s*"(?:status|versionId|paragraphs|deletedParagraphIds)"\s*:/;
    let data;
    try { data = JSON.parse(stripped); } catch (_) {
      if (protocol.test(stripped)) return { data: parseJson(source) };
      return { final: true, answer: source };
    }
    if (data && data.type === "final" && typeof data.answer === "string") {
      return { final: true, answer: data.answer };
    }
    if (data && (["ready", "clarify", "context_missing"].includes(String(data.status || "").toLowerCase()) ||
        "paragraphs" in Object(data) || "deletedParagraphIds" in Object(data))) return { data };
    return { final: true, answer: source };
  }

  async function prepareRevision(instruction, captured, options) {
    const settings = options || {}, bridge = root.ChatGPTWordBridge;
    if (!captured || captured.engine !== ENGINE || !captured.paragraphs || !captured.paragraphs.length) {
      error("لم يلتقط محرك Word المستقل فقرات المستند كاملة.");
    }
    if (!bridge || typeof bridge.preparePrompt !== "function") error("موصل ChatGPT غير جاهز.");
    if (!String(settings.wordChatId || "").trim()) error("تعذر تحديد محادثة Word المرتبطة بطلب التحرير.");
    let delivery = settings.contextDelivery || null;
    if (!delivery) {
      const context = await buildDocumentContext(captured);
      delivery = {
        context,
        delivery: "inline",
        prompt: buildDocumentContextReference(context, "inline"),
        attachment: null
      };
    }
    const prompt = String(delivery.prompt || "");
    if (!prompt) error("لم تُنشأ رسالة مرجع سياق مستند Word.");
    if (typeof TextEncoder !== "undefined" && new TextEncoder().encode(prompt).byteLength > 1990000) {
      error("تجاوزت رسالة مرجع سياق المستند الحد الآمن للوسيط.");
    }
    if (typeof settings.onProgress === "function") settings.onProgress({ progress: "يراجع ChatGPT سياق المستند ويحدد الاستجابة المناسبة..." });
    let response = await sendContextPrompt(bridge, prompt, delivery, settings);
    let answer = String(response && response.answer || "").trim();
    if (!answer) error("لم يرجع ChatGPT خطة تحرير قابلة للتحقق.");
    let classified = classifyRevisionReply(answer);
    const finalOutcome = async () => {
      if (typeof settings.onContextConfirmed === "function") {
        await settings.onContextConfirmed(delivery, response);
      }
      return { ready: true, answer: classified.answer, rawToolResponse: answer, documentRevision: null };
    };
    if (classified.final) return finalOutcome();
    let responseData = classified.data;
    if (String(responseData.status || "").toLowerCase() === "context_missing") {
      if (delivery.delivery !== "reused" || typeof settings.onContextMissing !== "function") {
        error("لم يتمكن ChatGPT من قراءة سياق Word النصي؛ لم تُعتمد أي خطة.");
      }
      delivery = await settings.onContextMissing(delivery);
      response = await sendContextPrompt(bridge, delivery.prompt, delivery, settings);
      answer = String(response && response.answer || "").trim();
      if (!answer) error("لم يرجع ChatGPT خطة بعد إعادة إرسال سياق Word.");
      classified = classifyRevisionReply(answer);
      if (classified.final) return finalOutcome();
      responseData = classified.data;
      if (String(responseData.status || "").toLowerCase() === "context_missing") {
        error("أُعيد إرسال سياق Word نصيًا، لكن ChatGPT لم يتمكن من قراءته.");
      }
    }
    const validated = await validatePlanWithConflictRecovery(
      response, captured, delivery.context.versionId, settings, false
    );
    if (typeof settings.onContextConfirmed === "function") {
      await settings.onContextConfirmed(delivery, validated.response);
    }
    return preparedOutcome(captured, validated.plan, instruction);
  }
  // Reuse the same plan validator and preview builder for a response that
  // already contains a version-bound editing plan. No Word mutation here.
  async function prepareRevisionFromAnswer(instruction, captured, answer, versionId, options) {
    const settings = options || {};
    const data = parseJson(answer);
    if (!versionId || String(data.versionId || "") !== versionId) {
      error("لا تطابق خطة التحرير نسخة المستند الحالية؛ اطلب بيانات المستند مرة أخرى.");
    }
    const validated = await validatePlanWithConflictRecovery(
      { answer, conversationUrl: settings.conversationUrl }, captured, versionId, settings, true
    );
    return preparedOutcome(captured, validated.plan, instruction);
  }
  function preparedOutcome(captured, plan, instruction) {
    if (plan.status === "clarify") return { ready: true, answer: plan.question, documentRevision: null, clarified: true };
    const revision = makeRevision(captured, plan, instruction);
    const warningLines = plan.editWarnings.map(warning =>
      warning.paragraphId + " — " + warning.operations.join("، ") + ": " + warning.reason +
      (warning.mayRemoveElements ? "؛ قد تتأثر العناصر المرتبطة بالفقرة أو تُحذف." : "؛ راجع سلامة البنية بعد النقل.")
    );
    const summary = [
      "اكتملت معاينة التحرير المستقل للمستند.",
      "الفقرات الجديدة: " + plan.insertedParagraphCount + ".",
      "الفقرات المحذوفة: " + plan.deletedParagraphCount + ".",
      "الفقرات المنقولة: " + plan.movedParagraphCount + ".",
      "الفقرات المعاد صياغتها: " + plan.textChangedParagraphCount + ".",
      ...(plan.retainedOmittedParagraphIds.length ? [
        "فقرات لم يحدد ChatGPT مصيرها فأُبقيت دون تعديل: " +
          plan.retainedOmittedParagraphIds.length + " (" +
          plan.retainedOmittedParagraphIds.slice(0, 10).join("، ") +
          (plan.retainedOmittedParagraphIds.length > 10 ? "، وغيرها" : "") + ")."
      ] : []),
      captured.targetType === "selection" ? "نطاق المعالجة: الفقرات المحددة كاملة." : "نطاق المعالجة: المستند كاملًا.",
      ...(warningLines.length ? ["تنبيهات قبل التطبيق (ليست قيودًا على التحرير):", ...warningLines] : []),
      "لم يتغير مستند Word؛ راجع الخطة ثم اختر تطبيق التعديلات."
    ].join("\n");
    return { ready: true, answer: summary, documentRevision: revision };
  }
  // Word can regenerate revision-session IDs and paragraph identity metadata
  // when serializing the same range. Canonicalize those non-visual details while
  // retaining every content and formatting element that affects the document.
  function normalizeOoxmlSnapshot(value) {
    let source = String(value || "")
      .replace(/^\uFEFF/, "")
      .replace(/<\?xml\b[\s\S]*?\?>/gi, "")
      .replace(/<w:lastRenderedPageBreak\b[^>]*\/?>/gi, "")
      // Spell-check markers are transient editor annotations, not formatting.
      .replace(/<w:proofErr\b[^>]*\/\s*>/gi, "")
      .replace(/<w:proofErr\b[^>]*>\s*<\/w:proofErr\s*>/gi, "");

    source = source.replace(/<([A-Za-z_][\w:.-]*)([^<>]*?)>/g, (tag, name, attributeSource) => {
      const selfClosing = /\/\s*$/.test(attributeSource);
      const rawAttributes = selfClosing
        ? attributeSource.replace(/\/\s*$/, "")
        : attributeSource;
      const attributes = [];
      const pattern = /([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/g;
      let match;
      while ((match = pattern.exec(rawAttributes)) !== null) {
        const attributeName = match[1];
        const volatileWordMetadata =
          /(?:^|:)rsid[A-Za-z0-9]*$/i.test(attributeName) ||
          /^w14:(?:paraId|textId)$/i.test(attributeName);
        if (!volatileWordMetadata) {
          attributes.push({ name: attributeName, value: match[2] });
        }
      }
      const remainder = rawAttributes.replace(
        /([^\s=]+)\s*=\s*("[^"]*"|'[^']*')/g, ""
      ).trim();
      // Leave unusual markup untouched rather than risk weakening validation.
      if (remainder) return tag;
      attributes.sort((left, right) => left.name.localeCompare(right.name));
      return "<" + name +
        attributes.map(item => " " + item.name + "=" + item.value).join("") +
        (selfClosing ? "/>" : ">");
    });

    return source;
  }

  function snapshotDifference(live, saved) {
    if (!Array.isArray(live) || !Array.isArray(saved)) {
      return "تعذر مطابقة قائمة فقرات المستند";
    }
    if (live.length !== saved.length) {
      return "تغير عدد فقرات المستند";
    }
    for (let index = 0; index < live.length; index++) {
      const current = live[index] || {};
      const original = saved[index] || {};
      const id = String(original.id || ("رقم " + (index + 1)));
      if (current.text !== original.text) {
        return "تغير نص الفقرة " + id;
      }
      if (Number(current.tableNestingLevel || 0) !==
          Number(original.tableNestingLevel || 0)) {
        return "تغير موضع الفقرة " + id + " داخل الجدول";
      }
      if (Boolean(current.ooxml) !== Boolean(original.ooxml)) {
        return "تعذر التحقق من بنية الفقرة " + id;
      }
      // rawOoxml is the response envelope returned by Word, not necessarily
      // an isolated paragraph. When extraction is ambiguous, comparing that
      // envelope can report unrelated package-level differences as paragraph
      // formatting changes. A structural move still requires a stable OOXML
      // fragment; direct text operations use the verified Word paragraph.
      if (original.ooxml && normalizeOoxmlSnapshot(current.ooxml) !==
          normalizeOoxmlSnapshot(original.ooxml)) {
        return "تغير تنسيق أو بنية الفقرة " + id;
      }
    }
    return "";
  }

  function longestCommonSubsequenceIds(leftValues, rightValues) {
    const left = Array.isArray(leftValues) ? leftValues : [];
    const right = Array.isArray(rightValues) ? rightValues : [];
    if (!left.length || !right.length) return [];
    const positions = new Map();
    right.forEach((id, index) => positions.set(id, index));
    const candidates = [];
    left.forEach(id => {
      if (positions.has(id)) candidates.push({ id: id, position: positions.get(id) });
    });
    const tails = [], tailIndexes = [], previous = new Array(candidates.length).fill(-1);
    candidates.forEach((candidate, index) => {
      let low = 0, high = tails.length;
      while (low < high) {
        const middle = (low + high) >>> 1;
        if (tails[middle] < candidate.position) low = middle + 1;
        else high = middle;
      }
      if (low > 0) previous[index] = tailIndexes[low - 1];
      tails[low] = candidate.position;
      tailIndexes[low] = index;
    });
    const result = [];
    let cursor = tailIndexes[tails.length - 1];
    while (cursor >= 0) {
      result.push(candidates[cursor].id);
      cursor = previous[cursor];
    }
    return result.reverse();
  }

  function buildInsertionGaps(finalParagraphs, stableIds, fallbackAnchorId) {
    const stable = new Set(stableIds);
    const gaps = [];
    let pending = [];
    finalParagraphs.forEach(item => {
      if (!item.isNew && stable.has(item.paragraphId)) {
        if (pending.length) {
          gaps.push({ items: pending, anchorId: item.paragraphId, location: "Before" });
          pending = [];
        }
      } else {
        pending.push(item);
      }
    });
    if (pending.length) {
      gaps.push({
        items: pending,
        anchorId: stableIds.length ? stableIds[stableIds.length - 1] : fallbackAnchorId,
        location: stableIds.length ? "After" : "Before"
      });
    }
    return gaps;
  }

  // Model the transient layout, including old instances awaiting deletion.
  // This is an ordered list of identities, not a text search: repeated or
  // empty paragraphs are allowed and never used as unique anchors.
  function stagedParagraphs(documentSnapshot, start, count, sourceById, gaps) {
    const staged = documentSnapshot.map((p, index) => ({
      id: p.id, original: true, sourceIndex: index, text: p.text
    }));
    for (const gap of gaps) {
      const anchor = staged.findIndex(item => item.original &&
        item.sourceIndex >= start && item.sourceIndex < start + count &&
        item.id === gap.anchorId);
      if (anchor < 0) error("تعذر تحديد موضع مرساة الفقرات في خطة التطبيق.");
      const copies = gap.items.map(item => ({
        id: item.isNew ? item.newParagraphId : item.paragraphId,
        original: false, item,
        text: item.isNew ? item.text : sourceById.get(item.paragraphId).data.text
      }));
      staged.splice(anchor + (gap.location === "After" ? 1 : 0), 0, ...copies);
    }
    return staged;
  }

  async function readLiveLayout(context, body) {
    // Do not reuse the tracked collection's old items after a structural sync.
    const collection = body.paragraphs;
    collection.load("items");
    await context.sync();
    const items = Array.from(collection.items || []);
    items.forEach(p => p.load("text"));
    await context.sync();
    return { items, texts: items.map(p => text(p.text)) };
  }

  function layoutDifference(actual, expected) {
    const limit = Math.min(actual.length, expected.length);
    let at = 0;
    while (at < limit && actual[at] === expected[at]) at++;
    if (at === limit && actual.length === expected.length) return "";
    const detail = "عدد الفقرات المتوقع: " + expected.length +
      "؛ الفعلي: " + actual.length + ". أول اختلاف عند الفقرة " + (at + 1);
    const wanted = expected[at], found = actual[at];
    let offset = 0;
    if (wanted != null && found != null) {
      while (offset < Math.min(wanted.length, found.length) &&
          wanted[offset] === found[offset]) offset++;
    }
    const excerpt = value => {
      if (value == null) return "—";
      const from = Math.max(0, offset - 30);
      const to = Math.min(value.length, offset + 70);
      return (from ? "…" : "") + value.slice(from, to)
        .replace(/[\r\n]/g, " ↵ ") + (to < value.length ? "…" : "") +
        " (الطول " + value.length + ")";
    };
    return detail + "، الحرف " + (offset + 1) + "؛ المتوقع: «" + excerpt(wanted) +
      "»، الفعلي: «" + excerpt(found) + "».";
  }

  // Native paragraph insertion creates boundaries before OOXML is imported.
  // Import into a dedicated slot, never immediately before/after an original.
  // If Word leaves a plain, empty residual paragraph beside that slot, remove
  // only the uniquely identifiable residual, not an original empty paragraph.
  async function isPlainSlotParagraph(context, paragraph, expectedText) {
    if (!paragraph || typeof paragraph.getOoxml !== "function") return false;
    const result = paragraph.getOoxml();
    await context.sync();
    const matches = extractParagraphXml(String(result.value || ""), expectedText);
    if (matches.length !== 1) return false;
    const markup = matches[0]
      .replace(/<(?:[\w.-]+:)?pPr\b[^>]*>[\s\S]*?<\/(?:[\w.-]+:)?pPr\s*>/gi, match =>
        /<(?:[\w.-]+:)?(?:sectPr|ins|del|moveFrom|moveTo|pPrChange)\b/i.test(match) ? match : "")
      .replace(/<(?:[\w.-]+:)?rPr\b[^>]*>[\s\S]*?<\/(?:[\w.-]+:)?rPr\s*>/gi, match =>
        /<(?:[\w.-]+:)?rPrChange\b/i.test(match) ? match : "");
    // Any actual content, references, fields, comments, drawings, controls,
    // revision markup or section breaks preclude automatic cleanup.
    return markup.replace(/<\/?(?:[\w.-]+:)?(?:p|r|t|pPr|rPr)\b[^>]*>/gi, "").trim() === expectedText;
  }

  async function recoverSlotResidue(context, body, layout, expected, index, marker) {
    if (layout.texts.length !== expected.length + 1) return layout;
    const candidates = [index, index + 1].filter(i =>
      (layout.texts[i] === marker || layout.texts[i] === "") &&
      !layoutDifference(layout.texts.filter((_, n) => n !== i), expected));
    if (candidates.length !== 1) return layout;
    const i = candidates[0];
    const residual = layout.items[i];
    if (!residual || typeof residual.delete !== "function") return layout;
    if (layout.texts[i] === "" &&
        (layout.texts[i - 1] === "" || layout.texts[i + 1] === "")) return layout;
    if (!await isPlainSlotParagraph(context, residual, layout.texts[i])) return layout;
    // The marker was generated solely for this operation. An empty
    // residual must be unique and contain no nontext Word elements.
    residual.delete();
    await context.sync();
    return readLiveLayout(context, body);
  }

  function insertionMethods(paragraph, preferRange) {
    const methods = [];
    if (paragraph && typeof paragraph.insertParagraph === "function") methods.push("paragraph");
    const range = paragraph && paragraph.getRange && paragraph.getRange("Whole");
    if (range && typeof range.insertParagraph === "function") methods.push("range");
    return preferRange ? methods.reverse() : methods;
  }

  function queueNativeInsertion(paragraph, value, location, method) {
    if (method === "range") {
      paragraph.getRange("Whole").insertParagraph(value, location);
    } else {
      paragraph.insertParagraph(value, location);
    }
  }

  function rememberInsertionFailure(state, failure, method) {
    state.lastError = failure;
    if (method === "paragraph") state.preferRange = true;
  }

  function insertionFailureDetail(state) {
    const failure = state.lastError;
    if (!failure) return "";
    const debug = failure.debugInfo || {};
    return "؛ تفاصيل Word: " + String(failure.code || failure.message || failure) +
      (debug.errorLocation ? " (" + debug.errorLocation + ")" : "");
  }

  // An Office.js sync may reject after executing some of its queued calls.
  // Always reacquire the live layout before choosing a fallback. A failed
  // read is not permission to repeat a potentially completed write.
  async function attemptNativeInsertion(context, body, layout, index, values, location, method, state) {
    try {
      values.forEach(value => queueNativeInsertion(layout.items[index], value, location, method));
      await context.sync();
    } catch (failure) {
      rememberInsertionFailure(state, failure, method);
    }
    try {
      return await readLiveLayout(context, body);
    } catch (failure) {
      error("تعذر قراءة المستند بعد محاولة الإدراج؛ لم تُحذف الفقرات الأصلية." +
        insertionFailureDetail(state) + "؛ تفاصيل القراءة: " + String(failure.message || failure));
    }
  }

  async function reconcileNativeGap(context, body, layout, before, position, entries, anchorIndex, location, state) {
    // At this point only the native insertParagraph calls for this gap have
    // run. Repair a partially executed or reordered batch only if all
    // paragraphs outside this gap are still exactly as expected and the
    // inserted entries are a subset of those requested.
    const delta = layout.texts.length - before.length;
    const planned = entries.map(entry => entry.text);
    if (delta < 0 || delta > planned.length ||
        layoutDifference(layout.texts.slice(0, position), before.slice(0, position)) ||
        layoutDifference(layout.texts.slice(position + delta), before.slice(position))) return layout;
    const available = new Map();
    planned.forEach(value => available.set(value, (available.get(value) || 0) + 1));
    for (const value of layout.texts.slice(position, position + delta)) {
      if (!available.get(value)) return layout;
      available.set(value, available.get(value) - 1);
    }
    let rewritten = false;
    for (let i = 0; i < delta; i++) {
      if (layout.texts[position + i] === planned[i]) continue;
      replaceParagraphText(layout.items[position + i], planned[i]);
      rewritten = true;
    }
    let expected = before.slice();
    expected.splice(position, 0, ...planned.slice(0, delta));
    if (rewritten) {
      await context.sync();
      layout = await readLiveLayout(context, body);
      if (layoutDifference(layout.texts, expected)) return layout;
    }
    // Complete missing entries using a fresh anchor after each insertion.
    // Append within the gap, never over the content of an original.
    for (let i = delta; i < planned.length; i++) {
      const index = location === "Before" ? anchorIndex + i :
        i === 0 ? anchorIndex : position + i - 1;
      const next = expected.slice();
      next.splice(position + i, 0, planned[i]);
      const methods = insertionMethods(layout.items[index], state.preferRange);
      let done = false;
      for (const method of methods) {
        layout = await attemptNativeInsertion(context, body, layout, index, [planned[i]],
          location, method, state);
        if (!layoutDifference(layout.texts, next)) {
          expected = next;
          done = true;
          break;
        }
        // Try another API only if the entire previous layout survived.
        if (layoutDifference(layout.texts, expected)) return layout;
      }
      if (!done) return layout;
    }
    return layout;
  }

  async function fillMoveSlot(context, body, layout, stagedTexts, index, marker, item, markup) {
    const expected = stagedTexts.slice();
    expected[index] = item.text;
    let hostError = null;
    const importAt = async location => {
      const slot = layout.items[index];
      const range = slot && slot.getRange && slot.getRange(location);
      if (!range || typeof range.insertOoxml !== "function") {
        error("تعذر الوصول إلى موضع نقل الفقرة " + item.id + ".");
      }
      range.insertOoxml(markup, "Replace");
      await context.sync();
    };
    try { await importAt("Whole"); } catch (failure) { hostError = failure; }
    layout = await readLiveLayout(context, body);
    if (!layoutDifference(layout.texts, stagedTexts)) {
      // Retry only when the first call demonstrably left the complete layout
      // unchanged. Never insert a duplicate copy after a partial mutation.
      try { await importAt("Content"); hostError = null; }
      catch (failure) { hostError = failure; }
      layout = await readLiveLayout(context, body);
    }
    layout = await recoverSlotResidue(context, body, layout, expected, index, marker);
    const difference = layoutDifference(layout.texts, expected);
    if (difference) {
      error("تعذر تثبيت محتوى الفقرة المنقولة " + item.id +
        " في موضعها المستقل؛ لم تُحذف الفقرات الأصلية. " + difference +
        (hostError ? "؛ تفاصيل Word: " + String(hostError.message || hostError) : ""));
    }
    return layout;
  }

  async function cleanupUnfilledMoveSlots(markers) {
    if (!markers.size) return 0;
    return Word.run(async context => {
      const body = context.document.body;
      let layout = await readLiveLayout(context, body);
      // Only remove standalone markers created by this application. If a
      // host imported nontext content into a slot, do not discard it.
      for (let index = layout.texts.length - 1; index >= 0; index--) {
        if (!markers.has(layout.texts[index])) continue;
        const paragraph = layout.items[index];
        if (typeof paragraph.delete !== "function" ||
            !await isPlainSlotParagraph(context, paragraph, layout.texts[index])) continue;
        const expected = layout.texts.filter((_, n) => n !== index);
        paragraph.delete();
        await context.sync();
        layout = await readLiveLayout(context, body);
        if (layoutDifference(layout.texts, expected)) break;
      }
      return layout.texts.filter(value => Array.from(markers).some(marker => value.includes(marker))).length;
    });
  }

  async function applyRevision(revision) {
    if (revision && revision.nativePreview && revision.engine === ENGINE &&
        revision.status === "ready" && !revision.applied) {
      return root.ChatGPTWordTools.applyNative(revision);
    }
    if (!revision || revision.engine !== ENGINE || !revision.workspace ||
        revision.workspace.engine !== ENGINE || revision.status !== "ready") {
      error("المعاينة لا تخص محرك ChatGPT المستقل أو بياناتها غير مكتملة.");
    }
    if (revision.applied) return { applied: true, changedParts: 0 };
    requireWord();

    const saved = revision.workspace;
    const documentSnapshot = Array.isArray(saved.documentParagraphs) ? saved.documentParagraphs : [];
    const source = Array.isArray(saved.sourceParagraphs) ? saved.sourceParagraphs : [];
    const final = Array.isArray(saved.finalParagraphs) ? saved.finalParagraphs : [];
    const start = Number(saved.targetStartIndex);
    const count = Number(saved.targetCount);
    if (!documentSnapshot.length || !source.length || !final.length ||
        !Number.isInteger(start) || start < 0 ||
        !Number.isInteger(count) || count !== source.length) {
      error("بيانات المعاينة غير مكتملة؛ أعد التقاط المستند ومراجعته.");
    }

    let expectedDocumentTexts = documentSnapshot.slice(0, start).map(p => p.text)
      .concat(final.map(p => p.text))
      .concat(documentSnapshot.slice(start + count).map(p => p.text));
    let changedParts = 0;
    let mutationStarted = false;
    let terminalEmptyParagraphRetained = false;
    const skippedOperations = [];
    const appliedTextParagraphIds = new Set();
    const pendingMoveMarkers = new Set();
    let actualInserted = 0, actualDeleted = 0, actualMoved = 0;
    function reportSkip(id, operation, failure, preservedText) {
      const debug = failure && failure.debugInfo || {};
      skippedOperations.push({ paragraphId: id, operation,
        reason: operation + ": " + String(failure && (failure.message || failure.code) || "تعذر التطبيق") +
          (debug.errorLocation ? " (" + debug.errorLocation + ")" : ""),
        preservedText });
    }
    async function colorVerified(paragraph, id, context) {
      try {
        setParagraphContentColor(paragraph, REVISION_TEXT_COLOR);
        await context.sync();
      } catch (failure) {
        reportSkip(id, "تلوين النص المعدل", failure);
      }
    }


    try {
      await Word.run(async context => {
        const body = context.document.body;
        const collection = body.paragraphs;
        const bodyRange = typeof body.getRange === "function" ? body.getRange() : null;
        if (bodyRange && typeof bodyRange.load === "function") bodyRange.load("text");
        const live = await readParagraphs(context, collection, "المستند قبل التطبيق", bodyRange);
        const snapshotIssue = snapshotDifference(live, documentSnapshot);
        if (snapshotIssue) {
          error("لم يعد المستند مطابقًا للنسخة التي أُعدت منها المعاينة: " +
            snapshotIssue + " منذ إعداد المعاينة؛ أُوقف التطبيق حمايةً للمستند. أعد التقاطه ومراجعته.");
        }

        const allParagraphObjects = Array.from(collection.items || []);
        const target = allParagraphObjects.slice(start, start + count);
        if (target.length !== source.length) error("تغير عدد فقرات نطاق التحرير؛ أوقف التطبيق.");
        const sourceById = new Map();
        source.forEach((item, index) => sourceById.set(item.id, {
          data: item,
          paragraph: target[index],
          sourceIndex: index
        }));

        if (!revision.structureChanged) {
          if (final.length !== target.length) error("لا تتطابق خطة النص مع فقرات Word.");
          const updates = [];
          final.forEach((item, index) => {
            const original = source[index];
            if (item.paragraphId !== original.id || item.isNew) {
              error("تغير ترتيب الفقرات في خطة نصية؛ أوقف التطبيق.");
            }
            if (item.text !== original.text) {
              updates.push({ paragraph: target[index], source: original,
                paragraphId: item.paragraphId, expectedText: item.text });
            }
          });
          if (!updates.length) error("لا توجد تغييرات جديدة لإدراجها.");
          const expected = documentSnapshot.map(p => p.text);
          let layout = await readLiveLayout(context, body);
          for (const update of updates) {
            const index = start + source.findIndex(p => p.id === update.paragraphId);
            mutationStarted = true;
            const outcome = await replaceParagraphTextWithFallback(
              context, layout.items[index], update.source.text, update.expectedText
            );
            expected[index] = outcome.actual;
            layout = await readLiveLayout(context, body);
            if (layoutDifference(layout.texts, expected)) error("تعذر التحقق من سلامة الفقرات بعد التعديل.");
            if (outcome.applied) {
              appliedTextParagraphIds.add(update.paragraphId);
              changedParts += 1;
              await colorVerified(layout.items[index], update.paragraphId, context);
              layout = await readLiveLayout(context, body);
              if (layoutDifference(layout.texts, expected)) error("تعذر التحقق من سلامة الفقرات بعد التلوين.");
            } else {
              reportSkip(update.paragraphId, "إعادة صياغة", outcome.error, outcome.actual);
            }
          }
          return;
        }

        // Keep original paragraph objects alive while inserting/moving OOXML
        // fragments around stable anchors. The original objects are deleted
        // only after every inserted paragraph has been verified.
        const canTrack = typeof collection.track === "function" &&
          target.every(p => p && typeof p.track === "function");
        if (!canTrack) error("لا يدعم إصدار Word تثبيت مجموعة الفقرات ومراجعها أثناء إعادة الترتيب؛ لم يُجر أي تغيير.");
        // Paragraph proxies come from a collection. Track both the individual
        // objects and their parent collection before structural sync operations.
        collection.track();
        target.forEach(p => p.track());
        await context.sync();

        const deletedIds = new Set((revision.deletedParagraphIds || []).map(String));
        const originalIds = source.map(p => p.id);
        const finalExistingIds = final.filter(p => !p.isNew).map(p => p.paragraphId);
        const stableIds = longestCommonSubsequenceIds(originalIds.filter(id => !deletedIds.has(id)), finalExistingIds);
        const stableSet = new Set(stableIds);
        const movedIds = new Set(finalExistingIds.filter(id => !stableSet.has(id)));
        const originalIdsToRemove = new Set(Array.from(deletedIds).concat(Array.from(movedIds)));
        const gaps = buildInsertionGaps(final, stableIds, source[0].id);
        const insertionPackages = new Map();

        // Check every operation's capability before queuing the first write.
        gaps.forEach(gap => {
          const anchorRecord = sourceById.get(gap.anchorId);
          if (!anchorRecord || !anchorRecord.paragraph) error("تعذر تثبيت مرساة الفقرات قبل التطبيق.");
          if (!insertionMethods(anchorRecord.paragraph, false).length) {
            error("لا يدعم Word إنشاء مواضع مستقلة للفقرات.");
          }
          gap.items.forEach(item => {
            if (!item.isNew) {
              const original = sourceById.get(item.paragraphId);
              if (!original || !original.data.ooxml || !original.data.rawOoxml) {
                error("تعذر نقل الفقرة " + item.paragraphId +
                  " لأن Word لم يوفر بنية OOXML فريدة يمكن تثبيتها؛ أُبقيت دون نقل حمايةً لتنسيقها ومحتواها.");
              }
              const insertionPackage = buildParagraphInsertionPackage(
                original.data.rawOoxml,
                original.data.ooxml,
                original.data.text
              );
              insertionPackages.set(item.paragraphId, insertionPackage);
              const anchorRange = anchorRecord.paragraph.getRange &&
                anchorRecord.paragraph.getRange();
              if (!anchorRange ||
                  typeof anchorRange.insertOoxml !== "function") {
                error("لا يدعم Word نقل الفقرة ثم تحديث نصها في موضعها الجديد.");
              }
            }
          });
        });
        originalIdsToRemove.forEach(id => {
          const record = sourceById.get(id);
          if (!record || typeof record.paragraph.delete !== "function") {
            error("لا يدعم Word حذف أو نقل إحدى الفقرات الأصلية بأمان.");
          }
        });

        // Stage full paragraph copies before rewriting or deleting anything.
        // Range.insertOoxml can return a range that includes a paragraph mark.
        // Never replace that range: doing so may merge adjacent paragraphs.
        const staged = stagedParagraphs(documentSnapshot, start, count, sourceById, gaps);
        const expectedStaged = staged.map(item => item.text);
        const desiredById = new Map(final.filter(item => !item.isNew)
          .map(item => [item.paragraphId, item.text]));
        const finalStage = staged.filter(item => !(item.original &&
          item.sourceIndex >= start && item.sourceIndex < start + count &&
          originalIdsToRemove.has(item.id)));
        // Confirm that the algorithm itself produces the intended final layout
        // before sending a single mutating command to Word.
        const plannedTexts = finalStage.map(item =>
          !item.original ? item.item.text :
            item.sourceIndex >= start && item.sourceIndex < start + count &&
            desiredById.has(item.id) ? desiredById.get(item.id) : item.text);
        const planDifference = layoutDifference(plannedTexts, expectedDocumentTexts);
        if (planDifference) error("تعذر ترتيب عمليات التحرير قبل التطبيق: " + planDifference);

        // Stage each gap as genuine Word paragraphs. A temporary unique
        // marker identifies a moved paragraph's new slot even when multiple
        // source paragraphs have identical text. New paragraphs use their
        // final text directly, avoiding temporary text in normal additions.
        const existingTexts = new Set(documentSnapshot.map(p => p.text).concat(final.map(p => p.text)));
        const markers = new Map();
        let markerSequence = 0;
        movedIds.forEach(id => {
          let marker;
          do { marker = "RESEARCHTOOLS_WORD_MOVE_" + (++markerSequence) + "_" + id + "_SLOT"; }
          while (existingTexts.has(marker));
          existingTexts.add(marker);
          markers.set(id, marker);
          pendingMoveMarkers.add(marker);
        });
        const slotTexts = staged.map(entry => !entry.original && !entry.item.isNew
          ? markers.get(entry.id) : entry.text);
        const current = documentSnapshot.map(p => ({ id: p.id, original: true, text: p.text }));
        let layout = await readLiveLayout(context, body);
        let issue = "";
        const insertionState = { preferRange: false, lastError: null };
        for (const gap of gaps) {
          // Reacquire the anchor by verified identity position after each
          // structural write, rather than retaining stale range endpoints.
          const anchorIndex = current.findIndex(entry => entry.original && entry.id === gap.anchorId);
          if (anchorIndex < 0) error("تعذر تحديد موضع إدراج الفقرات.");
          const entries = gap.items.map(item => ({
            id: item.isNew ? item.newParagraphId : item.paragraphId, original: false,
            text: item.isNew ? item.text : markers.get(item.paragraphId)
          }));
          const ordered = gap.location === "After" ? entries.slice().reverse() : entries;
          const position = anchorIndex + (gap.location === "After" ? 1 : 0);
          const before = current.map(entry => entry.text);
          const after = before.slice();
          after.splice(position, 0, ...entries.map(entry => entry.text));
          mutationStarted = true;
          insertionState.lastError = null;
          const methods = insertionMethods(layout.items[anchorIndex], insertionState.preferRange);
          if (methods.length) {
            layout = await attemptNativeInsertion(context, body, layout, anchorIndex,
              ordered.map(entry => entry.text), gap.location, methods[0], insertionState);
          }
          if (layoutDifference(layout.texts, after)) {
            layout = await reconcileNativeGap(context, body, layout, before, position,
              entries, anchorIndex, gap.location, insertionState);
          }
          issue = layoutDifference(layout.texts, after);
          if (issue) error("لم يطابق إنشاء مواضع الفقرات المرحلة المتوقعة؛ لم تُحذف الفقرات الأصلية. " +
            issue + insertionFailureDetail(insertionState) +
            "؛ مرساة الإدراج: " + gap.anchorId + ". افحص المستند قبل المتابعة.");
          current.splice(position, 0, ...entries);
          changedParts += entries.length;
        }
        issue = layoutDifference(layout.texts, slotTexts);
        if (issue) error("لم تطابق مواضع الفقرات خطة التحرير؛ لم تُحذف الفقرات الأصلية. " + issue);

        // Import a formatted source paragraph into its own slot. Validate
        // after each moved paragraph so Word's boundary quirks are handled
        // locally and never propagate to unrelated paragraphs.
        for (let index = 0; index < staged.length; index++) {
          const entry = staged[index];
          if (entry.original || entry.item.isNew) continue;
          layout = await fillMoveSlot(context, body, layout, slotTexts, index,
            markers.get(entry.id), entry, insertionPackages.get(entry.id));
          slotTexts[index] = entry.text;
          pendingMoveMarkers.delete(markers.get(entry.id));
        }
        issue = layoutDifference(layout.texts, expectedStaged);
        if (issue) error("لم يطابق ترتيب الفقرات المدرجة المرحلة المتوقعة؛ لم تُحذف الفقرات الأصلية. " +
          issue + " افحص المستند قبل المتابعة.");

        // Rewrite the actual paragraph's Content range, not the range
        // returned by insertOoxml, preserving the paragraph boundary.
        const changes = [];
        staged.forEach((entry, index) => {
          const targetItem = !entry.original ? entry.item :
            entry.sourceIndex >= start && entry.sourceIndex < start + count &&
            !originalIdsToRemove.has(entry.id) && desiredById.has(entry.id)
              ? { text: desiredById.get(entry.id) } : null;
          if (!targetItem || targetItem.text === entry.text) return;
          changes.push({ index, text: targetItem.text });
        });
        const expectedRewritten = expectedStaged.slice();
        for (const change of changes) {
          const entry = staged[change.index];
          mutationStarted = true;
          const outcome = await replaceParagraphTextWithFallback(
            context, layout.items[change.index], entry.text, change.text
          );
          expectedRewritten[change.index] = outcome.actual;
          layout = await readLiveLayout(context, body);
          if (layoutDifference(layout.texts, expectedRewritten)) {
            error("لم يطابق المستند المرحلة التي تسبق حذف الأصول؛ لم تُحذف الفقرات الأصلية.");
          }
          if (outcome.applied) {
            if (entry.original) changedParts += 1;
            const paragraphId = entry.original ? entry.id :
              (entry.item && entry.item.paragraphId);
            if (paragraphId) appliedTextParagraphIds.add(paragraphId);
          } else {
            const paragraphId = entry.original ? entry.id :
              (entry.item && entry.item.paragraphId) || entry.id;
            reportSkip(paragraphId, "إعادة صياغة", outcome.error, outcome.actual);
          }
        }
        layout = await readLiveLayout(context, body);
        issue = layoutDifference(layout.texts, expectedRewritten);
        if (issue) {
          error("لم يطابق المستند المرحلة التي تسبق حذف الأصول؛ لم تُحذف الفقرات الأصلية. " +
            issue + " افحص المستند قبل المتابعة.");
        }

        // Deletions are resolved against the verified staged layout, not
        // stale pre-insertion proxies. Work backwards so earlier positions
        // do not shift when later originals are removed.
        const verified = staged.map((entry, index) => ({ ...entry, text: expectedRewritten[index] }));
        // An individual delete may fail before OR after Word commits it.
        // Re-read the entire layout and only advance the identity ledger
        // when the exact expected change is observed.
        async function removeAt(index) {
          const before = verified.map(entry => entry.text);
          const after = before.filter((_, i) => i !== index);
          let failure;
          try {
            layout.items[index].delete();
            await context.sync();
          } catch (err) { failure = err; }
          layout = await readLiveLayout(context, body);
          if (!layoutDifference(layout.texts, after)) {
            verified.splice(index, 1);
            return { done: true };
          }
          if (!layoutDifference(layout.texts, before)) {
            if (index === before.length - 1 && before[index] === "") {
              terminalEmptyParagraphRetained = true;
            }
            return { done: false, failure: failure || new Error("أبقى Word الفقرة في موضعها") };
          }
          if (index === before.length - 1 && layout.texts.length === after.length + 1 &&
              layout.texts[after.length] === "" &&
              after.every((value, i) => layout.texts[i] === value)) {
            verified.splice(index, 1);
            verified.push({ id: "__terminal__", original: true, text: "" });
            terminalEmptyParagraphRetained = true;
            return { done: true };
          }
          error("لم يطابق المستند الناتج خطة المعاينة كاملة. " +
            layoutDifference(layout.texts, after));
        }

        for (const id of staged.filter(entry => entry.original && entry.sourceIndex >= start &&
          entry.sourceIndex < start + count && originalIdsToRemove.has(entry.id)).map(entry => entry.id).reverse()) {
          const index = verified.findIndex(entry => entry.original && entry.id === id);
          const moving = movedIds.has(id);
          // If a move's rewritten copy failed, do not discard its source.
          const rewriteFailed = moving && skippedOperations.some(item => item.paragraphId === id);
          mutationStarted = true;
          const outcome = rewriteFailed ? { done: false, failure: new Error("تعذر تحرير النسخة المنقولة") } :
            await removeAt(index);
          if (outcome.done) {
            if (moving) actualMoved++;
            else actualDeleted++;
            changedParts++;
          } else {
            reportSkip(id, moving ? "نقل" : "حذف", outcome.failure, verified[index].text);
            if (moving) {
              const copyIndex = verified.findIndex(entry => !entry.original && entry.id === id);
              if (copyIndex >= 0) {
                const cleanup = await removeAt(copyIndex);
                if (cleanup.done) {
                  changedParts--;
                  appliedTextParagraphIds.delete(id);
                } else {
                  reportSkip(id, "إزالة نسخة النقل الزائدة", cleanup.failure);
                }
              }
            }
          }
        }
        actualInserted = verified.filter(entry => !entry.original && entry.item.isNew).length;
        // Derive positions from the observed ledger, never from the ideal
        // plan: a skipped deletion shifts every subsequent paragraph.
        for (let index = 0; index < verified.length; index++) {
          const entry = verified[index];
          const original = sourceById.get(entry.id);
          const changed = !entry.original && entry.item.isNew ||
            original && entry.text !== original.data.text && appliedTextParagraphIds.has(entry.id);
          if (!changed) continue;
          await colorVerified(layout.items[index], entry.id, context);
          layout = await readLiveLayout(context, body);
          if (layoutDifference(layout.texts, verified.map(item => item.text))) {
            error("تعذر التحقق من سلامة المستند بعد تلوين التعديلات.");
          }
        }

      });
    } catch (failure) {
      if (mutationStarted && pendingMoveMarkers.size) {
        try {
          const remaining = await cleanupUnfilledMoveSlots(pendingMoveMarkers);
          if (remaining) failure.message += " بقيت مواضع نقل مؤقتة لم يمكن تنظيفها بأمان: " + remaining + ".";
        } catch (_) {
          failure.message += " تعذر التحقق من إزالة مواضع النقل المؤقتة.";
        }
      }
      if (mutationStarted && failure.partialApply !== true) {
        failure.partialApply = true;
        failure.changedParts = changedParts;
      }
      throw failure;
    }

    if (changedParts && revision.wordChatId && root.ChatGPTWordTools?.remember)
      await root.ChatGPTWordTools.remember(revision).catch(() => {});
    return {
      applied: true,
      changedParts: changedParts,
      skippedOperations: skippedOperations,
      terminalEmptyParagraphRetained,
      insertedParagraphs: actualInserted,
      deletedParagraphs: actualDeleted,
      movedParagraphs: actualMoved,
      rewrittenParagraphs: appliedTextParagraphIds.size
    };
  }
  const api = Object.freeze({
    engine: ENGINE, capture: capture, extractParagraphXml: extractParagraphXml,
    buildDocumentContext: buildDocumentContext,
    buildDocumentContextReference: buildDocumentContextReference,
    textContextMessages: textContextMessages,
    sendContextPrompt: sendContextPrompt,
    buildReadResult: readResult,
    buildStructureResult: structureResult, prepareRevision: prepareRevision,
    prepareRevisionFromAnswer: prepareRevisionFromAnswer,
    classifyRevisionReply: classifyRevisionReply, validatePlan: validatePlan, rewriteParagraphOoxml: rewriteParagraphOoxml,
    buildParagraphInsertionPackage: buildParagraphInsertionPackage,
    applyRevision: applyRevision
  });
  root.ChatGPTWordWorkspace = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
