(function attachChatGPTWordEditor(root) {
  "use strict";
  if (root.ChatGPTWordEditor) return;
  const MAX_TARGET_CHARS_PER_REQUEST = 4500;
  const MAX_WORD_HANDOFF_PROMPT_CHARS = 120000;

  function requireBridges() {
    const revision = root.DocumentRevision;
    const chatgpt = root.ChatGPTWordBridge;
    if (!revision || typeof revision.buildRequest !== "function" ||
        typeof revision.parseResponse !== "function" ||
        typeof revision.applyWorkspace !== "function") {
      throw new Error("محرك مراجعة مستندات Word غير جاهز؛ أعد تحميل أدوات الباحث.");
    }
    if (!chatgpt || typeof chatgpt.preparePrompt !== "function") {
      throw new Error("موصل ChatGPT غير جاهز؛ تحقق من اتصال الإضافة.");
    }
    return { revision, chatgpt };
  }

  function combineMode(current, next) {
    if (!current) return next || "combined";
    if (!next || current === next) return current;
    return "combined";
  }

  function report(options, message) {
    const callback = options && options.onProgress;
    if (typeof callback !== "function") return;
    try { callback({ progress: String(message || "") }); } catch (_) {}
  }

  async function reviewTarget(instruction, capture, targetPartId, targetLabel, options, services) {
    const revision = services.revision;
    const chatgpt = services.chatgpt;
    const originalText = String(capture && capture.originalText || "");
    const chunks = revision.splitText(
      originalText,
      Math.min(
        Number(revision.getRecommendedChunkSize(instruction)) || MAX_TARGET_CHARS_PER_REQUEST,
        MAX_TARGET_CHARS_PER_REQUEST
      )
    );
    const results = [];
    let clarification = "";

    async function processChunk(chunkText, chunkOffset, depth, label) {
      const request = revision.buildRequest(instruction, chunkText, {
        sourceOffset: chunkOffset,
        paragraphBaseIndex: revision.countParagraphsBefore(originalText, chunkOffset),
        targetPartId: targetPartId || ""
      });

      if ((capture.targetType === "document" || targetPartId) &&
          revision.isCorrectionOnlyRequest(instruction) &&
          !request.revision.structuredCorrection) {
        throw new Error("لم يتم ربط التصحيحات بمعرّفات فقرات Word موثوقة؛ أُوقف تجهيز المعاينة حمايةً للمستند.");
      }

      const prompt = [
        request.systemPrompt,
        "",
        request.userPrompt,
        "",
        "أعد الاستجابة بالصيغة المنظمة المطلوبة فقط. لا تضف شرحًا خارج بيانات JSON."
      ].join("\n");

      try {
        const outcome = await chatgpt.preparePrompt(prompt, {
          wordChatId: String(options.wordChatId || ""),
          documentRevision: true
        });
        const answer = String(outcome && outcome.answer || "").trim();
        if (!answer) throw new Error("لم يرجع ChatGPT نتيجة تحرير قابلة للفحص.");
        const parsed = revision.parseResponse(answer, chunkText, request.revision);
        return [{ sourceText: chunkText, sourceOffset: chunkOffset, parsed: parsed, label: label }];
      } catch (error) {
        const canSplit = error && error.shouldSplit === true && depth < 4 && chunkText.length > 1200;
        if (!canSplit) throw error;
        const smallerChunks = revision.splitText(chunkText, Math.max(1000, Math.floor(chunkText.length / 2)));
        if (smallerChunks.length < 2) throw error;
        report(options, "كانت نتيجة " + targetLabel + " غير مكتملة؛ أُعيد تقسيم الجزء " + label + " وفحصه على أجزاء أصغر.");
        const nestedResults = [];
        let nestedOffset = chunkOffset;
        for (let index = 0; index < smallerChunks.length; index++) {
          const nestedChunk = smallerChunks[index];
          const nested = await processChunk(nestedChunk, nestedOffset, depth + 1, label + "." + String(index + 1));
          nestedResults.push.apply(nestedResults, nested);
          nestedOffset += nestedChunk.length;
        }
        return nestedResults;
      }
    }

    let sourceOffset = 0;
    for (let index = 0; index < chunks.length; index++) {
      report(options, "جارٍ تحرير " + targetLabel + " — الجزء " + (index + 1) + " من " + chunks.length + "…");
      const chunkResults = await processChunk(chunks[index], sourceOffset, 0, String(index + 1));
      results.push.apply(results, chunkResults);
      sourceOffset += chunks[index].length;
      for (const item of chunkResults) {
        if (item.parsed.status === "clarify") {
          clarification = String(item.parsed.question || "").trim();
          break;
        }
      }
      if (clarification) break;
    }

    if (clarification) {
      return { status: "clarify", question: clarification, targetPartId: targetPartId || "", label: targetLabel };
    }

    results.sort(function (a, b) { return a.sourceOffset - b.sourceOffset; });
    let expectedOffset = 0;
    let revisedText = "";
    const edits = [];
    const rejectedEdits = [];
    let mode = "";

    results.forEach(function (item) {
      if (item.sourceOffset !== expectedOffset ||
          originalText.slice(item.sourceOffset, item.sourceOffset + item.sourceText.length) !== item.sourceText) {
        throw new Error("اختل ترتيب أجزاء " + targetLabel + " أو لم تطابق النص الأصلي؛ أُلغيت المعاينة.");
      }
      expectedOffset += item.sourceText.length;
      revisedText += revision.normalizeBatchLineBreaks(item.sourceText, item.parsed.text);
      mode = combineMode(mode, item.parsed.mode);
      (Array.isArray(item.parsed.edits) ? item.parsed.edits : []).forEach(function (edit) {
        edits.push(Object.assign({}, edit, { start: item.sourceOffset + Number(edit.start || 0) }));
      });
      (Array.isArray(item.parsed.rejected) ? item.parsed.rejected : []).forEach(function (edit) {
        rejectedEdits.push(Object.assign({ batch: item.label }, edit));
      });
    });

    if (expectedOffset !== originalText.length) {
      throw new Error("لم تكتمل مراجعة جميع أجزاء " + targetLabel + "؛ لم تُجهز معاينة ناقصة.");
    }

    return {
      status: "ready",
      id: capture.id,
      targetType: targetPartId ? "note" : capture.targetType,
      targetPartId: targetPartId || "",
      label: targetLabel,
      kind: capture.kind || "",
      index: Number(capture.index) || 0,
      referenceText: capture.referenceText || "",
      originalText: originalText,
      text: revisedText,
      edits: edits,
      rejectedEdits: rejectedEdits,
      protectedParagraphCount: Number(capture.protectedParagraphCount) || 0,
      protected: Boolean(capture.protected),
      mode: mode || "combined",
      status: "ready",
      applied: false
    };
  }

  function summarize(mainReview, notes, capture) {
    const revision = root.DocumentRevision;
    const bodyChanged = revision.diffText(mainReview.originalText, mainReview.text).length > 0;
    const changedNotes = (Array.isArray(notes) ? notes : []).filter(function (note) {
      return !note.protected && revision.diffText(note.originalText, note.text).length > 0;
    });
    const bodyEditCount = Array.isArray(mainReview.edits) ? mainReview.edits.length : 0;
    const noteEditCount = changedNotes.reduce(function (sum, note) {
      return sum + (Array.isArray(note.edits) ? note.edits.length : 0);
    }, 0);
    const rejectedCount = (Array.isArray(mainReview.rejectedEdits) ? mainReview.rejectedEdits.length : 0) +
      (Array.isArray(notes) ? notes.reduce(function (sum, note) {
        return sum + (Array.isArray(note.rejectedEdits) ? note.rejectedEdits.length : 0);
      }, 0) : 0);
    const scopeLabel = capture.targetType === "document" ? "المستند" : "النص المحدد";
    let answer = "اكتملت مراجعة " + scopeLabel + ". ";
    if (bodyChanged) {
      answer += mainReview.mode === "correction"
        ? "عدد مواضع التصحيح المقترحة في المتن: " + bodyEditCount + "."
        : "أُعدّت صياغة بديلة للمتن.";
    } else {
      answer += "لم تظهر تغييرات في المتن تستلزم التطبيق.";
    }
    if (changedNotes.length) {
      answer += "\n\nالحواشي التي تتضمن تعديلات مقترحة: " + changedNotes.length +
        "، وعدد مواضع التصحيح فيها: " + noteEditCount + ".";
    } else if (Array.isArray(notes) && notes.length) {
      answer += "\n\nفُحصت " + notes.length + " حاشية، ولم يظهر فيها تغيير قابل للتطبيق.";
    }
    if (Number(mainReview.protectedParagraphCount) > 0) {
      answer += "\n\nاستُثنيت " + Number(mainReview.protectedParagraphCount) +
        " فقرة تحتوي على تغييرات متعقبة سابقة حمايةً لها.";
    }
    if (Array.isArray(notes) && notes.some(function (note) { return note.protected; })) {
      answer += "\nاستُثنيت بعض الحواشي التي تحتوي على تغييرات متعقبة سابقة.";
    }
    if (rejectedCount) {
      answer += "\n\nعُزل " + rejectedCount + " موضعًا لم يجتز التحقق الدقيق؛ لن تُطبق هذه المواضع.";
    }
    answer += "\n\nراجع المعاينة، ثم اختر تطبيق التعديلات لإدراجها في Word.";
    return answer;
  }


  async function reviewStructure(instruction, capture, options, services, allowRewrite) {
    const revision = services.revision;
    const chatgpt = services.chatgpt;
    if (!capture || !capture.id || capture.targetType !== "document" ||
        !Array.isArray(capture.paragraphs) || !capture.paragraphs.length) {
      throw new Error("يتطلب تنظيم الفقرات التقاط المستند كاملًا. أزل تحديد النص ثم أعد إرسال التعليمات.");
    }
    if (typeof revision.buildStructureRequest !== "function" ||
        typeof revision.parseStructureResponse !== "function") {
      throw new Error("أدوات التخطيط البنيوي غير مكتملة؛ أعد تحميل أدوات الباحث.");
    }

    report(options, "يراجع ChatGPT بنية المستند ويحدد الفقرات المراد إضافتها أو حذفها أو نقلها…");
    const request = revision.buildStructureRequest(capture, instruction, { allowRewrite: Boolean(allowRewrite) });
    const prompt = [
      request.systemPrompt,
      "",
      request.userPrompt,
      "",
      "أعد الاستجابة بالصيغة المنظمة المحددة فقط، ولا تكتب شرحًا خارج JSON."
    ].join("\n");
    if (prompt.length > MAX_WORD_HANDOFF_PROMPT_CHARS) {
      throw new Error(
        "حجم المستند يتجاوز سعة الإرسال في رسالة واحدة (" +
        MAX_WORD_HANDOFF_PROMPT_CHARS.toLocaleString("en-US") +
        " حرف). لم يُقسَّم المستند ولم تُرسل بيانات ناقصة."
      );
    }
    report(options, "يرسل جميع فقرات المستند دفعة واحدة داخل رسالة ChatGPT لإعداد خطة التحرير الموحدة…");
    const outcome = await chatgpt.preparePrompt(prompt, {
      wordChatId: String(options.wordChatId || ""),
      documentRevision: true
    });
    const answer = String(outcome && outcome.answer || "").trim();
    if (!answer) throw new Error("لم يرجع ChatGPT خطة تنظيم قابلة للتحقق.");
    report(options, "يتحقق من هوية كل فقرة، ومن مواضع الإضافة والحذف وإعادة الترتيب…");
    const parsed = revision.parseStructureResponse(answer, capture, { allowRewrite: Boolean(allowRewrite) });

    if (parsed.status === "clarify") {
      await revision.release();
      return {
        ready: true,
        answer: parsed.question,
        documentRevision: null,
        clarified: true
      };
    }

    const lockedCount = capture.paragraphs.filter(function (item) {
      return item && item.locked;
    }).length;
    const documentRevision = Object.assign({}, parsed, {
      id: capture.id,
      targetType: "document",
      originalText: String(capture.originalText || ""),
      protectedParagraphCount: lockedCount,
      paragraphs: parsed.paragraphs.map(function (item) {
        return Object.assign({}, item);
      }),
      planMode: allowRewrite ? "combined" : "structure",
      deletedParagraphs: capture.paragraphs.filter(function (item) {
        return parsed.deletedParagraphIds.includes(String(item.id || ""));
      }).map(function (item) {
        return {
          paragraphId: String(item.id || ""),
          text: String(item.text || "")
        };
      }),
      notes: [],
      notesSupported: capture.notesSupported !== false,
      status: "ready",
      applied: false
    });
    const answerText = [
      "اكتملت معاينة تنظيم المستند.",
      "الفقرات الجديدة: " + parsed.insertedParagraphCount + ".",
      "الفقرات المحذوفة: " + parsed.deletedParagraphCount + ".",
      "الفقرات المنقولة إلى مواضع أخرى: " + parsed.movedParagraphCount + ".",
      allowRewrite ? "الفقرات التي أُعيدت صياغتها: " + Number(parsed.textChangedParagraphCount || 0) + "." : "",
      lockedCount
        ? "بقيت " + lockedCount + " فقرة محمية في موضعها، ولم تُنقل أو تُحذف."
        : "لم تُرصد فقرات محمية في هذا المستند.",
      allowRewrite
        ? "أُدرجت إعادة صياغة الفقرات المطلوبة مع الإضافات والحذف وإعادة الترتيب في معاينة موحدة؛ راجع جميع التغييرات قبل التطبيق."
        : "لم يُغيّر النظام نص الفقرات الموجودة أو تنسيقها؛ عُدّلت البنية فقط. راجع الترتيب المقترح قبل التطبيق."
    ].join("\n");
    return {
      ready: true,
      answer: answerText,
      documentRevision: documentRevision
    };
  }

  async function review(instruction, capture, options) {
    const settings = options || {};
    const services = requireBridges();
    const revision = services.revision;
    if (settings.operation === "structure" || settings.operation === "combined") {
      if (!String(settings.wordChatId || "").trim()) {
        throw new Error("تعذر تحديد محادثة Word المرتبطة بطلب تنظيم المستند.");
      }
      try {
        return await reviewStructure(
          instruction, capture, settings, services, settings.operation === "combined"
        );
      } catch (error) {
        try { await revision.release(); } catch (_) {}
        if (error && Object.prototype.hasOwnProperty.call(error, "partialAnswer")) error.partialAnswer = "";
        throw error;
      }
    }
    if (!capture || !capture.id || typeof capture.originalText !== "string") {
      throw new Error("بيانات النص الملتقط من Word غير مكتملة؛ لم يُرسل طلب التحرير.");
    }
    if (!String(capture.originalText).trim()) throw new Error("لا يوجد نص في نطاق المراجعة الحالي.");
    if (!String(settings.wordChatId || "").trim()) throw new Error("تعذر تحديد محادثة Word المرتبطة بطلب التحرير.");

    try {
      const mainReview = await reviewTarget(instruction, capture, "", "المتن", settings, services);
      if (mainReview.status === "clarify") {
        await revision.release();
        return { ready: true, answer: mainReview.question, documentRevision: null, clarified: true };
      }

      const noteReviews = [];
      const notes = Array.isArray(capture.notes) ? capture.notes : [];
      for (let index = 0; index < notes.length; index++) {
        const note = notes[index];
        if (!note) continue;
        if (note.protected) {
          noteReviews.push({
            id: capture.id,
            targetPartId: note.id,
            targetType: "note",
            kind: note.kind,
            index: note.index,
            label: note.label,
            referenceText: note.referenceText || "",
            originalText: String(note.originalText || ""),
            text: String(note.originalText || ""),
            edits: [],
            rejectedEdits: [],
            mode: "correction",
            status: "ready",
            protected: true,
            protectionReason: note.protectionReason || "",
            applied: false
          });
          continue;
        }
        const reviewedNote = await reviewTarget(
          instruction,
          Object.assign({}, note, { id: capture.id, targetType: "document" }),
          String(note.id || ""),
          note.label || (note.kind === "endnote" ? "حاشية ختامية" : "حاشية سفلية"),
          settings,
          services
        );
        if (reviewedNote.status === "clarify") {
          await revision.release();
          return { ready: true, answer: reviewedNote.question, documentRevision: null, clarified: true };
        }
        noteReviews.push(Object.assign({}, reviewedNote, {
          id: capture.id,
          targetPartId: String(note.id || ""),
          targetType: "note",
          kind: note.kind,
          index: note.index,
          label: note.label,
          referenceText: note.referenceText || ""
        }));
      }

      const documentRevision = Object.assign({}, mainReview, {
        notes: noteReviews,
        notesSupported: capture.notesSupported !== false,
        noteCount: noteReviews.length,
        notesBatchCount: 0,
        status: "ready",
        applied: false
      });
      return {
        ready: true,
        answer: summarize(mainReview, noteReviews, capture),
        documentRevision: documentRevision
      };
    } catch (error) {
      try { await revision.release(); } catch (_) {}
      if (error && Object.prototype.hasOwnProperty.call(error, "partialAnswer")) error.partialAnswer = "";
      throw error;
    }
  }

  root.ChatGPTWordEditor = Object.freeze({
    isRequest: function (instruction) {
      return Boolean(root.DocumentRevision && root.DocumentRevision.isRequest(instruction));
    },
    review: review,
    reviewText: function (instruction, capture, options) {
      return review(instruction, capture, Object.assign({}, options || {}, { operation: "text" }));
    },
    reviewStructure: function (instruction, capture, options) {
      return review(instruction, capture, Object.assign({}, options || {}, { operation: "structure" }));
    },
    reviewCombined: function (instruction, capture, options) {
      return review(instruction, capture, Object.assign({}, options || {}, { operation: "combined" }));
    }
  });
  if (typeof module !== "undefined" && module.exports) module.exports = root.ChatGPTWordEditor;
})(typeof window !== "undefined" ? window : globalThis);
