(function (global) {
    "use strict";

    const DocumentRevisionPreflight = require("./document-revision-preflight");

    const MAX_DIFF_CELLS = 2000000;
    let pendingTarget = null;

    function isRequest(value) {
        const text = String(value || "").trim();
        if (!text) return false;

        return /(?:صحح|تصحيح|دقق|تدقيق|نقح|تنقيح|أعد\s*صياغ|إعادة\s*صياغ|صياغة|حرر\s+(?:النص|الفقرة)|راجع\s+(?:لغوي|النص|الفقرة|المستند)|حسّن\s+(?:الأسلوب|الصياغة|العبارة|ترابط)|حسن\s+(?:الأسلوب|الصياغة|العبارة|ترابط)|تحسين\s+(?:الصياغة|الأسلوب|الترابط)|(?:النص\s+)?المحدد\s+لغوي(?:ا|ًا)|(?:صحح|راجع|دقق|نقح)\s+(?:هذا\s+)?النص|اجعل\s+(?:النص|العبارة|الفقرة)\s+(?:أوضح|أكثر\s+(?:وضوحا|وضوحًا|رصانة|سلاسة|أكاديمية))|أضف|اضف|إضافة|أدرج|احذف|حذف|استبدل|استبدال|اختصر|اختصار|وسّع|وسع|ادمج|دمج|انقل|نقل|حرّك|حرك|رتب|رتّب|نظّم|نظم|بدّل|بدل|أعد\s*ترتيب|إعادة\s*ترتيب|أعد\s*تنظيم|إعادة\s*تنظيم|قدّم|قدم|أخّر|اخر)/i.test(text);
    }

    function isStructuralRequest(value) {
        const instruction = String(value || "").trim();
        if (!instruction) return false;

        const action = /(?:أضف|اضف|إضافة|أدرج|احذف|حذف|انقل|نقل|حرّك|حرك|رتب|رتّب|أعد\s*ترتيب|إعادة\s*ترتيب|أعد\s*تنظيم|إعادة\s*تنظيم|قدّم|قدم|أخّر|اخر|بدّل|بدل|ادمج|دمج)/i;
        const unit = "(?:ال)?(?:فقرة|فقرات|عنوان|عناوين|قسم|أقسام|مبحث|مباحث|مطلب|مطالب|فصل|فصول|مقدمة|مقدمات|خاتمة|خواتيم|ملحق|ملاحق)";
        const directUnitAction = new RegExp(
            "(?:أضف|اضف|إضافة|أدرج|احذف|حذف|انقل|نقل|حرّك|حرك|رتب|رتّب|أعد\\s*ترتيب|إعادة\\s*ترتيب|أعد\\s*تنظيم|إعادة\\s*تنظيم|قدّم|قدم|أخّر|اخر|ادمج|دمج)\\s+(?:هذه\\s+|تلك\\s+)?"+unit,
            "i"
        );
        const prefixedUnitAction = new RegExp(
            "(?:أضف|اضف|أدرج)\\s+(?:إلى\\s+(?:المستند|الوثيقة|الملف|الفصل|القسم)\\s+|في\\s+(?:بداية|نهاية|مقدمة|آخر|أول)\\s+(?:المستند|الوثيقة|الفصل|القسم)\\s+)(?:هذه\\s+|تلك\\s+)?"+unit,
            "i"
        );
        const reorderAfterNoun = new RegExp(
            "(?:بدّل|بدل)\\s+(?:ترتيب|مواضع)\\s+(?:هذه\\s+|تلك\\s+)?"+unit,
            "i"
        );
        const wholeDocumentOrganization = /(?:رتب|رتّب|أعد\s*ترتيب|إعادة\s*ترتيب|أعد\s*تنظيم|إعادة\s*تنظيم|نظّم|نظم)\s+(?:هذا\s+)?(?:المستند|الوثيقة|الملف)(?=$|[\s،,.!?])/i;

        return action.test(instruction) &&
            (directUnitAction.test(instruction) ||
                prefixedUnitAction.test(instruction) ||
                reorderAfterNoun.test(instruction) ||
                wholeDocumentOrganization.test(instruction));
    }

    function isCorrectionOnlyRequest(value) {
        const instruction = String(value || "").trim();
        const correction = /(?:صحح|تصحيح|دقق|تدقيق|نقح|تنقيح|التصحيح\s+اللغوي|المراجعة\s+اللغوية|التدقيق\s+اللغوي|مراجعة\s+(?:لغوية|نحوية|إملائية)|راجع\s+(?:لغوي|نحوي|إملائي|(?:المستند|النص|الفقرة)\s+(?:لغوي|نحوي|إملائي)))/i.test(instruction);
        const negatedRewrite = /(?:لا\s*(?:تعد|تعيد|تعِد|تقوم\s+بإعادة)|(?:دون|بدون|من\s+غير)\s*(?:أن\s*)?(?:تعيد\s*)?(?:إعادة\s*)?صياغ|لا\s+(?:أريد|أرغب)\s+(?:في\s+)?إعادة\s*صياغ)/i.test(instruction);
        const rewrite = !negatedRewrite && /(?:أعد\s*صياغ|إعادة\s*صياغ|إعادة\s+كتابة|حسّن|حسن\s+(?:الأسلوب|الصياغة)|تحسين\s+(?:الصياغة|الأسلوب)|اجعل\s+(?:النص|الفقرة|العبارة).{0,45}(?:أوضح|أكثر|أكاديمية|رصانة|سلاسة))/i.test(instruction);
        return correction && !rewrite;
    }

    function getRequestedScope(value) {
        const instruction = String(value || "").trim();
        if (/(?:المستند|الوثيقة|الملف)(?:\s+(?:كامل(?:ا|ًا)?|كله|بأكمله|بالكامل))?|(?:كامل(?:ا|ًا)?|كامل\s+)?(?:المستند|الوثيقة|الملف)/i.test(instruction)) {
            return "document";
        }
        if (/(?:النص\s+المحدد|المقطع\s+المحدد|الفقرة\s+المحددة|التحديد\s+الحالي|هذا\s+التحديد)/i.test(instruction)) {
            return "selection";
        }
        return "auto";
    }

    function countParagraphsBefore(value, offset) {
        const source = String(value || "");
        const end = Math.max(0, Math.min(source.length, Number(offset) || 0));
        return (source.slice(0, end).match(/\r\n|\r|\n/g) || []).length;
    }

    function stripWordParagraphTerminator(value) {
        return String(value || "").replace(/(?:\r\n|\r|\n)+$/, "");
    }

    function buildStructuralParagraphRecords(fullText, paragraphItems, paragraphRecords, protectedRanges) {
        const source = String(fullText || "");
        const items = Array.isArray(paragraphItems) ? paragraphItems : [];
        const records = Array.isArray(paragraphRecords) ? paragraphRecords : [];
        const protectedItems = Array.isArray(protectedRanges) ? protectedRanges : [];
        if (!items.length || items.length !== records.length) {
            throw new Error("تعذر قراءة جميع فقرات المستند قراءة متطابقة؛ لم يُفعّل التحرير البنيوي.");
        }

        let cursor = 0;
        return items.map(function (paragraph, index) {
            const record = records[index] || {};
            const text = stripWordParagraphTerminator(record.text);
            let start = cursor;
            let end = cursor;
            if (text) {
                start = source.indexOf(text, cursor);
                if (start < 0) {
                    throw new Error("تعذر ربط الفقرة " + (index + 1) + " بموضعها الدقيق في نص Word؛ أُوقف التحرير البنيوي.");
                }
                end = start + text.length;
            }

            const separatorMatch = source.slice(end).match(/^(?:\r\n|\r|\n)/);
            const separator = separatorMatch ? separatorMatch[0] : "";
            cursor = end + separator.length;

            const ooxml = String(record.ooxml || "");
            const paragraphXml = DocumentRevisionPreflight.extractParagraphXml(ooxml);
            const hasTracked = Number(record.trackedChangesCount) > 0 ||
                DocumentRevisionPreflight.hasTrackedChanges(ooxml);
            const hasNoteReference = text.includes("\u0002") ||
                /<w:(?:footnoteReference|endnoteReference)\b/i.test(ooxml);
            // Anchors and position-bound structures must remain fixed.
            const hasPositionSensitiveContent = /<w:(?:bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference|fldChar|instrText|sdt|sectPr|altChunk|subDoc|permStart|permEnd)\b/i.test(ooxml);
            // Inline objects retain their relationships when the complete
            // paragraph OOXML is moved inside this same document part.
            const hasPreservableInlineContent = /<w:(?:drawing|pict|object|hyperlink|customXml|smartTag|txbxContent)\b|\br:(?:id|embed|link)=/i.test(ooxml);
            const isInTable = Number(record.tableNestingLevel) > 0;
            const overlapsProtectedRange = protectedItems.some(function (range) {
                const rangeIndex = Number(range && range.paragraphIndex);
                return rangeIndex === index ||
                    (Number(range && range.start) < end && Number(range && range.end) > start);
            });

            const fixedReasons = [];
            const immutableReasons = [];
            const deletionReasons = [];
            if (hasTracked || overlapsProtectedRange) fixedReasons.push("تغييرات متعقبة سابقة");
            if (hasNoteReference) fixedReasons.push("إحالة حاشية");
            if (isInTable) fixedReasons.push("فقرة داخل جدول");
            if (hasPositionSensitiveContent) fixedReasons.push("مرجع أو عنصر مرتبط بموضع الفقرة");
            if (!text.trim()) fixedReasons.push("فقرة فارغة");
            if (paragraphXml.length !== 1 || !ooxml) fixedReasons.push("تعذر تثبيت بنية الفقرة بصيغة Word");

            if (hasPreservableInlineContent) {
                immutableReasons.push("محتوى مضمّن يجب الحفاظ عليه");
                deletionReasons.push("محتوى مضمّن يجب الحفاظ عليه");
            }
            if (fixedReasons.length) {
                immutableReasons.push.apply(immutableReasons, fixedReasons);
                deletionReasons.push.apply(deletionReasons, fixedReasons);
            }

            return {
                id: "p" + String(index + 1).padStart(4, "0"),
                index: index,
                start: start,
                end: end,
                separator: separator,
                text: text,
                ooxml: ooxml,
                paragraphXml: paragraphXml[0] || "",
                paragraph: paragraph,
                // locked is a fixed-position boundary. Inline content may be
                // moved intact, but its text cannot be replaced or deleted.
                locked: fixedReasons.length > 0,
                lockReason: fixedReasons.join("؛ "),
                textLocked: immutableReasons.length > 0,
                textLockReason: immutableReasons.join("؛ "),
                deleteLocked: deletionReasons.length > 0,
                deleteLockReason: deletionReasons.join("؛ "),
                tableNestingLevel: Number(record.tableNestingLevel) || 0
            };
        });
    }


    function longestCommonSubsequence(leftValues, rightValues) {
        const left = Array.isArray(leftValues) ? leftValues : [];
        const right = Array.isArray(rightValues) ? rightValues : [];
        if (!left.length || !right.length) return [];

        // Paragraph IDs are unique. Their LCS is therefore the longest
        // increasing subsequence of right-side positions in left-side order.
        // This avoids allocating an O(n*m) matrix for long Word documents.
        const rightPositions = new Map();
        right.forEach(function (value, index) {
            rightPositions.set(value, index);
        });

        const candidates = [];
        left.forEach(function (value) {
            if (rightPositions.has(value)) {
                candidates.push({
                    value: value,
                    position: rightPositions.get(value)
                });
            }
        });
        if (!candidates.length) return [];

        const tails = [];
        const tailCandidateIndexes = [];
        const previousIndexes = new Array(candidates.length).fill(-1);

        candidates.forEach(function (candidate, index) {
            let low = 0;
            let high = tails.length;
            while (low < high) {
                const middle = (low + high) >>> 1;
                if (tails[middle] < candidate.position) low = middle + 1;
                else high = middle;
            }
            if (low > 0) previousIndexes[index] = tailCandidateIndexes[low - 1];
            tails[low] = candidate.position;
            tailCandidateIndexes[low] = index;
        });

        const result = [];
        let cursor = tailCandidateIndexes[tails.length - 1];
        while (cursor >= 0) {
            result.push(candidates[cursor].value);
            cursor = previousIndexes[cursor];
        }
        result.reverse();
        return result;
    }

    function buildStructureRequest(capture, userInstruction, requestOptions) {
        const allowRewrite = Boolean(requestOptions && requestOptions.allowRewrite);
        if (!capture || capture.targetType !== "document" || !Array.isArray(capture.paragraphs)) {
            throw new Error("يتطلب تنظيم الفقرات التقاط المستند كاملًا، لا جزءًا من فقرة أو تحديدًا جزئيًا.");
        }
        if (!capture.paragraphs.length) {
            throw new Error("لم يعثر Word على فقرات قابلة للتنظيم في المستند.");
        }

        const totalCharacters = capture.paragraphs.reduce(function (sum, item) {
            return sum + String(item && item.text || "").length;
        }, 0);
        const modelParagraphs = capture.paragraphs.map(function (paragraph) {
            const locked = Boolean(paragraph.locked);
            const textLocked = Boolean(paragraph.textLocked || locked);
            const deleteLocked = Boolean(paragraph.deleteLocked || locked);
            const modelParagraph = {
                paragraphId: String(paragraph.id || ""),
                locked: locked,
                textLocked: textLocked,
                deleteLocked: deleteLocked,
                text: String(paragraph.text || "").replace(/\u0002/g, "〔إحالة حاشية محفوظة〕")
            };
            if (locked) {
                modelParagraph.lockReason = String(paragraph.lockReason || "حماية موضع الفقرة");
            }
            if (textLocked) {
                modelParagraph.textLockReason = String(
                    paragraph.textLockReason || paragraph.lockReason || "يجب إبقاء نص الفقرة ومحتواها الأصلي"
                );
            }
            if (deleteLocked) {
                modelParagraph.deleteLockReason = String(
                    paragraph.deleteLockReason || paragraph.lockReason || "يجب الحفاظ على الفقرة ومحتواها"
                );
            }
            return modelParagraph;
        });
        const paragraphPayload = JSON.stringify({
            format: "researchtools-word-paragraphs-v1",
            paragraphCount: modelParagraphs.length,
            paragraphs: modelParagraphs
        });
        const promptParts = [
            "تعليمات الباحث:",
            String(userInstruction || "").trim(),
            "",
            "بيانات جميع فقرات المستند بالترتيب الحالي، مع معرّفاتها الثابتة:",
            "<<<BEGIN_PARAGRAPHS>>>",
            paragraphPayload,
            "<<<END_PARAGRAPHS>>>",
            "هذه البيانات جزء من رسالة واحدة؛ عالجها كاملة ولا تطلب تقسيمها أو رفعها في ملف.",
            "دلالة قيود الفقرات: locked=true يعني أن الفقرة ثابتة في موضعها، فلا تُعدّل ولا تُحذف ولا تُنقل ولا تعبرها الفقرات الأخرى.",
            "textLocked=true يعني إبقاء نص الفقرة ومحتواها الداخلي كما هو تمامًا؛ يجوز نقل الفقرة كاملة فقط إذا كان locked=false، ولا يجوز إرسال text بديل لها.",
            "deleteLocked=true يعني عدم حذف الفقرة، مع إمكان نقلها كاملة إذا كان locked=false وبقي نصها دون تغيير.",
            "لا تعتبر textLocked أو deleteLocked وحدهما حدًا يمنع تحريك الفقرات من جانب إلى آخر؛ هذا القيد خاص بـ locked=true."
        ];

        const outputSchema = allowRewrite
            ? "{\"status\":\"ready\",\"mode\":\"combined\",\"paragraphs\":[{\"paragraphId\":\"p0001\",\"text\":\"صياغة بديلة\"},{\"paragraphId\":\"p0002\"},{\"newParagraphId\":\"new1\",\"text\":\"فقرة جديدة\"}],\"deletedParagraphIds\":[\"p0003\"]}"
            : "{\"status\":\"ready\",\"mode\":\"structure\",\"paragraphs\":[{\"paragraphId\":\"p0001\"},{\"newParagraphId\":\"new1\",\"text\":\"فقرة جديدة\"}],\"deletedParagraphIds\":[\"p0002\"]}";

        promptParts.push(
            "",
            "أعد الترتيب النهائي لجميع الفقرات، مع إدراج الفقرات الجديدة وحصر الفقرات المحذوفة صراحةً.",
            "يجب أن يظهر كل معرّف فقرة أصلية مرة واحدة فقط، إما في الترتيب النهائي أو في قائمة الحذف.",
            allowRewrite
                ? "يجوز تعديل نص الفقرات الأصلية غير المقفلة عند اقتضاء تعليمات الباحث؛ أرسل text للفقرة التي تغير نصها فقط، واترك text محذوفًا عند إبقاء النص كما هو."
                : "لا تعِد كتابة نص فقرة موجودة؛ استخدم معرّفها حتى يبقى نصها وتنسيقها كما هما.",
            "قد يظهر نص الفقرة المقفلة في البيانات لفهم السياق فقط، مع بيان lockReason؛ لا تعدّله ولا تعِد حقل text لها.",
            "إذا لم تستطع معالجة المستند كله، فأعد status=clarify ولا تقدم خطة جزئية."
        );

        return {
            systemPrompt: [
                "أنت محرر أكاديمي يتولى تحرير بنية ومحتوى مستند Word وفق تعليمات الباحث.",
                "تعامل مع كل فقرة بوصفها وحدة مستقلة لها معرّف ثابت.",
                allowRewrite
                    ? "يجوز إعادة صياغة نص الفقرة الأصلية غير المقفلة عند الحاجة؛ أرسل paragraphId مع text الجديد. عند عدم تغييرها أعد paragraphId وحده."
                    : "لا تعِد كتابة نص فقرة موجودة؛ أعد معرّفها فقط حتى يبقى نصها وتنسيقها كما هما.",
                "لإضافة فقرة أنشئ عنصرًا جديدًا بمعرّف newParagraphId ونص فقرة واحدة في text.",
                "للحذف اذكر المعرّف في deletedParagraphIds ولا تضعه في paragraphs.",
                "لإعادة الترتيب أخرج الفقرات الموجودة بترتيبها النهائي في paragraphs.",
                "يجب أن يظهر كل معرّف فقرة أصلية مرة واحدة فقط، إما في paragraphs أو في deletedParagraphIds.",
                "تعامل مع locked وtextLocked وdeleteLocked بوصفها قيودًا مستقلة محددة في بيانات كل فقرة.",
                "للفقرة locked=true: أعد المعرّف وحده، ولا تعدّلها أو تحذفها أو تنقلها، ولا تجعل فقرة تعبر موضعها.",
                "للفقرة textLocked=true: أعد المعرّف وحده دون text؛ يجوز نقلها كاملة فقط إن لم تكن locked، مع الحفاظ على النص والعناصر والتنسيق الأصلي.",
                "للفقرة deleteLocked=true: لا تحذفها؛ ويجوز نقلها كاملة إن لم تكن locked ودون تغيير نصها.",
                "لا تحذف إحالة أو حاشية أو نصًا ذا تغييرات متعقبة، ولا تنشئ محتوى داخل الفقرات المقيدة.",
                "أضف محتوى جديدًا فقط عندما تتطلبه تعليمات الباحث، ولا تخترع إحالات أو مصادر.",
                "اعتمد على جميع بيانات الفقرات المضمنة في هذه الرسالة، وتحقق من أنك عالجت جميع معرّفاتها؛ لا تُخفِ العجز عن معالجة المستند كاملًا.",
                "أعد JSON صالحًا فقط وفق الهيئة: " + outputSchema + ".",
                "إذا كانت التعليمات تحتمل أكثر من تنظيم جوهري أو تعذر معالجة المستند كاملًا، فأعد {\"status\":\"clarify\",\"question\":\"...\"}."
            ].join("\n"),
            userPrompt: promptParts.join("\n"),
            attachment: null,
            revision: {
                structural: true,
                allowRewrite: allowRewrite,
                paragraphCount: modelParagraphs.length,
                sourceCharacterCount: totalCharacters,
                usesInlineStructureData: true
            }
        };
    }

    function parseStructureResponse(value, capture, requestOptions) {
        const allowRewrite = Boolean(requestOptions && requestOptions.allowRewrite);
        const parsed = parseStructuredRevisionJSON(String(value || ""));
        if (parsed && String(parsed.status || "").trim().toLowerCase() === "clarify" &&
            String(parsed.question || "").trim()) {
            return { status: "clarify", question: String(parsed.question).trim() };
        }
        if (!parsed || String(parsed.status || "").trim().toLowerCase() !== "ready" ||
            !(String(parsed.mode || "").trim().toLowerCase() === "structure" ||
                (allowRewrite && String(parsed.mode || "").trim().toLowerCase() === "combined")) ||
            !Array.isArray(parsed.paragraphs)) {
            throw new Error("لم يُرجع ChatGPT خطة تنظيم فقرات مكتملة بالصيغة المطلوبة؛ لم يُمس المستند.");
        }
        const sourceParagraphs = Array.isArray(capture && capture.paragraphs) ? capture.paragraphs : [];
        if (!sourceParagraphs.length) throw new Error("بيانات فقرات المستند غير متاحة للتحقق من خطة التنظيم.");

        const sourceById = new Map(sourceParagraphs.map(function (paragraph) {
            return [String(paragraph.id || ""), paragraph];
        }));
        const deletedInput = parsed.deletedParagraphIds === undefined ? [] : parsed.deletedParagraphIds;
        if (!Array.isArray(deletedInput)) throw new Error("قائمة الفقرات المطلوب حذفها غير صالحة.");
        const deleted = deletedInput.map(function (id) { return String(id || ""); });
        if (new Set(deleted).size !== deleted.length) throw new Error("تكرر معرّف فقرة في قائمة الحذف؛ أُلغي إعداد المعاينة.");
        deleted.forEach(function (id) {
            const source = sourceById.get(id);
            if (!source) throw new Error("تتضمن قائمة الحذف معرّف فقرة غير موجود في المستند.");
            if (source.locked || source.deleteLocked) {
                throw new Error("رفض النظام حذف الفقرة المحمية " + id + " (" +
                    String(source.deleteLockReason || source.lockReason || "يجب الحفاظ على الفقرة") + ").");
            }
        });

        const finalParagraphs = [];
        const seenSource = new Set();
        const seenNew = new Set();
        parsed.paragraphs.forEach(function (item) {
            if (!item || typeof item !== "object") throw new Error("تتضمن خطة التنظيم عنصر فقرة غير صالح.");
            const sourceId = String(item.paragraphId || "");
            const newId = String(item.newParagraphId || "");
            if (sourceId && !newId) {
                const source = sourceById.get(sourceId);
                if (!source) throw new Error("تتضمن خطة التنظيم معرّف فقرة غير موجود: " + sourceId);
                const hasText = Object.prototype.hasOwnProperty.call(item, "text");
                if (hasText && !allowRewrite) {
                    throw new Error("لا يجوز إعادة كتابة نص فقرة أصلية في وضع التنظيم البنيوي؛ استخدم وضع التحرير المشترك.");
                }
                if (hasText && (source.locked || source.textLocked)) {
                    throw new Error("لا يجوز تعديل نص الفقرة المحمية " + sourceId + "؛ يجب الحفاظ على نصها ومحتواها الأصلي.");
                }
                if (seenSource.has(sourceId)) throw new Error("تكرر معرّف الفقرة " + sourceId + " في الترتيب النهائي.");
                if (deleted.includes(sourceId)) throw new Error("أُدرجت الفقرة نفسها في قائمة الحذف والترتيب النهائي.");
                const nextText = hasText ? String(item.text) : String(source.text || "");
                if (hasText && (!nextText.trim() || nextText.length > 12000 ||
                    /[\r\n\u0002]/.test(nextText) || /\[\[WB_KEEP_/i.test(nextText))) {
                    throw new Error("نص الفقرة المعدلة فارغ أو يتضمن فواصل أو علامة إحالة محمية؛ أُلغي إعداد المعاينة.");
                }
                seenSource.add(sourceId);
                finalParagraphs.push({
                    paragraphId: sourceId,
                    text: nextText,
                    textChanged: nextText !== String(source.text || ""),
                    isNew: false
                });
                return;
            }
            if (!newId || sourceId || typeof item.text !== "string") {
                throw new Error("يجب أن يحتوي كل عنصر جديد على newParagraphId وtext، أو على paragraphId أصلي فقط.");
            }
            if (seenNew.has(newId) || sourceById.has(newId) || !/^new[\w-]{1,32}$/i.test(newId)) {
                throw new Error("معرّف فقرة جديدة مكرر أو غير صالح: " + newId);
            }
            const newText = String(item.text || "");
            if (!newText.trim() || newText.length > 6000 || /[\r\n\u0002]/.test(newText) ||
                /\[\[WB_KEEP_/i.test(newText)) {
                throw new Error("يتضمن نص إحدى الفقرات الجديدة محتوى فارغًا أو فواصل أو علامات محمية؛ أُلغي إعداد المعاينة.");
            }
            seenNew.add(newId);
            finalParagraphs.push({
                newParagraphId: newId,
                text: newText,
                isNew: true
            });
        });

        if (finalParagraphs.length < 1) {
            throw new Error("لا يمكن أن يخلو الترتيب النهائي من جميع الفقرات.");
        }
        sourceParagraphs.forEach(function (source) {
            const id = String(source.id || "");
            const present = seenSource.has(id);
            const isDeleted = deleted.includes(id);
            if (present === isDeleted) {
                throw new Error("لم يحدد ChatGPT مصير الفقرة " + id + " تحديدًا وحيدًا؛ أُلغي إعداد المعاينة.");
            }
        });

        // Protected paragraphs form fixed boundaries: content cannot cross
        // from one side of a protected paragraph to the other.
        sourceParagraphs.forEach(function (locked, index) {
            if (!locked.locked) return;
            const finalIndex = finalParagraphs.findIndex(function (item) {
                return item.paragraphId === locked.id;
            });
            if (finalIndex < 0) throw new Error("تعذر إبقاء الفقرة المحمية " + locked.id + " في المستند.");
            const originalBefore = sourceParagraphs.slice(0, index)
                .filter(function (item) { return !deleted.includes(item.id); })
                .map(function (item) { return item.id; })
                .sort();
            const finalBefore = finalParagraphs.slice(0, finalIndex)
                .filter(function (item) { return !item.isNew; })
                .map(function (item) { return item.paragraphId; })
                .sort();
            if (JSON.stringify(originalBefore) !== JSON.stringify(finalBefore)) {
                throw new Error("لا يمكن نقل فقرة عبر حدّ الفقرة المحمية " + locked.id + "؛ أُوقف إعداد المعاينة حمايةً للحواشي والتغييرات المتعقبة.");
            }
        });

        const textChangedParagraphIds = finalParagraphs
            .filter(function (item) { return !item.isNew && item.textChanged; })
            .map(function (item) { return item.paragraphId; });
        const textChangedSet = new Set(textChangedParagraphIds);
        const originalRetainedIds = sourceParagraphs
            .filter(function (item) { return !deleted.includes(item.id) && !textChangedSet.has(item.id); })
            .map(function (item) { return item.id; });
        const finalSourceIds = finalParagraphs
            .filter(function (item) { return !item.isNew && !textChangedSet.has(item.paragraphId); })
            .map(function (item) { return item.paragraphId; });
        const stableIds = longestCommonSubsequence(originalRetainedIds, finalSourceIds);
        const movedParagraphIds = finalSourceIds.filter(function (id) {
            return stableIds.indexOf(id) < 0;
        });
        const insertedCount = finalParagraphs.filter(function (item) { return item.isNew; }).length;
        const structureChanged = insertedCount > 0 || deleted.length > 0 ||
            originalRetainedIds.join("|") !== finalSourceIds.join("|");
        const contentChanged = textChangedParagraphIds.length > 0;
        const text = finalParagraphs.map(function (item) { return item.text; }).join("\r\n");

        return {
            status: "ready",
            mode: "structure",
            text: text,
            paragraphs: finalParagraphs,
            deletedParagraphIds: deleted,
            movedParagraphIds: movedParagraphIds,
            insertedParagraphCount: insertedCount,
            deletedParagraphCount: deleted.length,
            movedParagraphCount: movedParagraphIds.length,
            structureChanged: structureChanged,
            contentChanged: contentChanged,
            textChangedParagraphIds: textChangedParagraphIds,
            textChangedParagraphCount: textChangedParagraphIds.length,
            applied: false
        };
    }


    // Word exposes automatic footnote/endnote references in Range.text as
    // the reserved U+0002 placeholder. Mask each placeholder before it reaches
    // the model so it cannot be echoed as ordinary text or silently removed.
    function buildNoteReferenceRanges(value, existingRanges) {
        const source = String(value || "");
        const protectedRanges = Array.isArray(existingRanges) ? existingRanges : [];
        const ranges = [];
        let cursor = 0;
        while ((cursor = source.indexOf("\u0002", cursor)) !== -1) {
            const start = cursor;
            const end = cursor + 1;
            const paragraphIndex = countParagraphsBefore(source, start);
            const alreadyProtected = protectedRanges.some(function (range) {
                return Number(range.paragraphIndex) === paragraphIndex ||
                    (start >= Number(range.start) && end <= Number(range.end));
            });
            if (!alreadyProtected) {
                const lineEndCandidates = [
                    source.indexOf("\r", end),
                    source.indexOf("\n", end)
                ].filter(function (position) { return position >= 0; });
                const lineEnd = lineEndCandidates.length
                    ? Math.min.apply(Math, lineEndCandidates)
                    : source.length;
                ranges.push({
                    paragraphIndex: paragraphIndex,
                    start: start,
                    end: end,
                    text: "\u0002",
                    kind: "note-reference",
                    atParagraphEnd: !source.slice(end, lineEnd).trim()
                });
            }
            cursor = end;
        }
        return protectedRanges.concat(ranges);
    }

    function buildParagraphRecords(value, baseParagraphIndex) {
        const source = String(value || "");
        const records = [];
        const paragraphBase = Math.max(0, Math.floor(Number(baseParagraphIndex) || 0));
        let cursor = 0;
        let paragraphIndex = 0;

        while (cursor < source.length) {
            let end = cursor;
            while (end < source.length && source[end] !== "\r" && source[end] !== "\n") end++;

            const text = source.slice(cursor, end);
            if (text.length) {
                records.push({
                    paragraphId: "p" + String(paragraphBase + paragraphIndex + 1).padStart(4, "0"),
                    paragraphIndex: paragraphBase + paragraphIndex,
                    start: cursor,
                    end: end,
                    text: text,
                    locked: !text.trim()
                });
            }

            if (end >= source.length) break;
            const separatorLength = source[end] === "\r" && source[end + 1] === "\n" ? 2 : 1;
            cursor = end + separatorLength;
            paragraphIndex++;
        }

        return records;
    }

    function buildRewriteSegments(value) {
        const source = String(value || "");
        const segments = [];
        const breakPattern = /\r\n|\r|\n/g;
        let cursor = 0;
        let match;

        while ((match = breakPattern.exec(source)) !== null) {
            const segmentText = source.slice(cursor, match.index);
            segments.push({
                segmentId: "s" + String(segments.length + 1).padStart(4, "0"),
                text: segmentText,
                separator: match[0],
                locked: !segmentText.trim()
            });
            cursor = breakPattern.lastIndex;
        }

        if (cursor < source.length || !segments.length) {
            const segmentText = source.slice(cursor);
            segments.push({
                segmentId: "s" + String(segments.length + 1).padStart(4, "0"),
                text: segmentText,
                separator: "",
                locked: !segmentText.trim()
            });
        }

        return segments;
    }

    // Validate each proposed correction independently. A correction for an
    // exact source phrase applies to every exact occurrence of that phrase.
    // The model owns linguistic/contextual diagnosis; this layer verifies that
    // every occurrence exists and that each mapped range is safe to edit.
    function parseUnscopedCorrectionEdits(items, source, maskState) {
        const sourceText = String(source || "");
        const matchingSource = maskState && typeof maskState.text === "string" ? maskState.text : sourceText;
        const candidates = [];
        const rejected = [];
        function reject(item, code, message) {
            rejected.push({
                original: String(item && item.original || ""),
                replacement: String(item && item.replacement || ""),
                reason: String(item && item.reason || ""),
                rejectionCode: code,
                rejectionReason: message
            });
        }
        (Array.isArray(items) ? items : []).forEach(function (item) {
            const original = String(item && item.original || "");
            const replacement = String(item && item.replacement || "");
            const contextBefore = String(item && item.contextBefore || "");
            const contextAfter = String(item && item.contextAfter || "");
            const reason = String(item && item.reason || "").trim();
            if (!original || !reason) {
                reject(item, "invalid_edit", "بيانات التصحيح غير مكتملة.");
                return;
            }
            if (/[\r\n]/.test(original + replacement)) {
                reject(item, "cross_paragraph_edit", "يمتد التصحيح المقترح عبر فاصل فقرة؛ عُزل هذا التصحيح وحده.");
                return;
            }
            if (original === replacement) {
                reject(item, "no_op", "النص البديل مطابق للنص الأصلي ولا ينتج عنه تصحيح فعلي.");
                return;
            }

            const exactMatches = [];
            const startsWithWordChar = /^[\p{L}\p{M}\p{N}_]/u.test(original);
            const endsWithWordChar = /[\p{L}\p{M}\p{N}_]$/u.test(original);
            let cursor = 0;
            while ((cursor = matchingSource.indexOf(original, cursor)) !== -1) {
                const end = cursor + original.length;
                const hasLeftBoundary = !startsWithWordChar || cursor === 0 ||
                    !/[\p{L}\p{M}\p{N}_]/u.test(matchingSource.charAt(cursor - 1));
                const hasRightBoundary = !endsWithWordChar || end === matchingSource.length ||
                    !/[\p{L}\p{M}\p{N}_]/u.test(matchingSource.charAt(end));
                if (hasLeftBoundary && hasRightBoundary) exactMatches.push(cursor);
                cursor += original.length;
            }
            if (!exactMatches.length) {
                reject(item, "source_text_not_found", "لم يُعثر على العبارة المقترحة في النص المرسل؛ تُرك هذا التصحيح دون تغيير.");
                return;
            }

            // Do not discard a repeated correction merely because the same
            // source phrase appears in several places. Apply it to every exact
            // occurrence; duplicate model entries are collapsed below.
            exactMatches.forEach(function (resolvedMaskedStart) {
                let mapped;
                try {
                    mapped = DocumentRevisionPreflight.mapMaskedRangeToSource(
                        maskState, resolvedMaskedStart, original.length
                    );
                } catch (error) {
                    reject(item, "protected_range", String(error && error.message || error));
                    return;
                }
                if (sourceText.slice(mapped.start, mapped.end) !== original) {
                    reject(item, "source_offset_mismatch", "لم يتطابق موضع التصحيح مع النص الأصلي؛ عُزل هذا الموضع.");
                    return;
                }
                candidates.push({
                    start: mapped.start,
                    original: original,
                    replacement: replacement,
                    reason: reason,
                    contextBefore: contextBefore,
                    contextAfter: contextAfter
                });
            });
        });

        candidates.sort(function (a, b) {
            return a.start - b.start || a.original.length - b.original.length;
        });

        // Some models emit one identical correction per occurrence while
        // others emit it once. Both representations mean the same operation.
        const uniqueCandidates = [];
        const seenCandidates = new Set();
        candidates.forEach(function (edit) {
            const key = JSON.stringify([edit.start, edit.original, edit.replacement]);
            if (seenCandidates.has(key)) return;
            seenCandidates.add(key);
            uniqueCandidates.push(edit);
        });

        const conflicted = new Set();
        for (let i = 0; i < uniqueCandidates.length; i++) {
            const currentEnd = uniqueCandidates[i].start + uniqueCandidates[i].original.length;
            for (let j = i + 1; j < uniqueCandidates.length && uniqueCandidates[j].start < currentEnd; j++) {
                conflicted.add(i);
                conflicted.add(j);
            }
        }
        const safeEdits = [];
        uniqueCandidates.forEach(function (edit, index) {
            if (conflicted.has(index)) {
                reject(edit, "overlapping_edit", "يتداخل هذا التصحيح مع تصحيح آخر؛ عُزل التصحيحان.");
                return;
            }
            try {
                DocumentRevisionPreflight.assertNoProtectedEdits([edit], maskState);
                safeEdits.push(edit);
            } catch (error) {
                reject(edit, "protected_edit", String(error && error.message || error));
            }
        });

        let revised = sourceText;
        safeEdits.slice().reverse().forEach(function (edit) {
            revised = revised.slice(0, edit.start) + edit.replacement +
                revised.slice(edit.start + edit.original.length);
        });
        return { status: "ready", mode: "correction", text: revised, edits: safeEdits, rejected: rejected };
    }


    // Full-document and note proofreading corrections must be anchored to a
    // paragraph ID. Exact matches are resolved only inside that paragraph.
    function parseStructuredCorrectionEdits(items, source, paragraphRecords, maskState) {
        const sourceText = String(source || "");
        const matchingSource = maskState && typeof maskState.text === "string"
            ? maskState.text
            : sourceText;
        const records = Array.isArray(paragraphRecords) ? paragraphRecords : [];
        if (!records.length) {
            throw new Error("تعذر ربط تصحيحات المراجعة بمعرّفات فقرات صالحة؛ لم تُطبق أي تغييرات.");
        }

        const recordsById = new Map();
        records.forEach(function (record) {
            const id = String(record && record.paragraphId || "");
            if (!id || recordsById.has(id)) {
                throw new Error("تكررت معرّفات الفقرات في طلب التصحيح؛ أُوقف التطبيق.");
            }
            recordsById.set(id, record);
        });

        const candidates = [];
        const rejected = [];
        function reject(item, code, message) {
            rejected.push({
                paragraphId: String(item && item.paragraphId || ""),
                original: String(item && item.original || ""),
                replacement: String(item && item.replacement || ""),
                reason: String(item && item.reason || ""),
                rejectionCode: code,
                rejectionReason: message
            });
        }

        (Array.isArray(items) ? items : []).forEach(function (item) {
            const paragraphId = String(item && item.paragraphId || "").trim();
            const paragraph = recordsById.get(paragraphId);
            const original = String(item && item.original || "");
            const replacement = String(item && item.replacement || "");
            const reason = String(item && item.reason || "").trim();

            if (!paragraph) {
                reject(item, "invalid_paragraph_id", "معرّف الفقرة غير موجود في النص المرسل للمراجعة؛ عُزل هذا التصحيح.");
                return;
            }
            if (paragraph.locked) {
                reject(item, "locked_paragraph", "الفقرة مقفلة ولا تقبل التصحيح؛ عُزل هذا التصحيح.");
                return;
            }
            if (!original || !reason) {
                reject(item, "invalid_edit", "بيانات التصحيح غير مكتملة.");
                return;
            }
            if (/[\r\n]/.test(original + replacement)) {
                reject(item, "cross_paragraph_edit", "يمتد التصحيح المقترح عبر فاصل فقرة؛ عُزل هذا التصحيح.");
                return;
            }
            if (original === replacement) {
                reject(item, "no_op", "النص البديل مطابق للنص الأصلي ولا ينتج عنه تصحيح فعلي.");
                return;
            }

            const paragraphStart = Number(paragraph.start);
            const paragraphEnd = Number(paragraph.end);
            if (!Number.isInteger(paragraphStart) || !Number.isInteger(paragraphEnd) ||
                paragraphStart < 0 || paragraphEnd < paragraphStart ||
                matchingSource.slice(paragraphStart, paragraphEnd) !== String(paragraph.text || "")) {
                reject(item, "paragraph_source_mismatch", "لم تطابق حدود الفقرة النص الذي أُرسل للمراجعة؛ عُزل هذا التصحيح.");
                return;
            }

            const exactMatches = [];
            const startsWithWordChar = /^[\p{L}\p{M}\p{N}_]/u.test(original);
            const endsWithWordChar = /[\p{L}\p{M}\p{N}_]$/u.test(original);
            let cursor = paragraphStart;
            while ((cursor = matchingSource.indexOf(original, cursor)) !== -1 && cursor < paragraphEnd) {
                const end = cursor + original.length;
                if (end > paragraphEnd) break;
                const hasLeftBoundary = !startsWithWordChar || cursor === paragraphStart ||
                    !/[\p{L}\p{M}\p{N}_]/u.test(matchingSource.charAt(cursor - 1));
                const hasRightBoundary = !endsWithWordChar || end === paragraphEnd ||
                    !/[\p{L}\p{M}\p{N}_]/u.test(matchingSource.charAt(end));
                if (hasLeftBoundary && hasRightBoundary) exactMatches.push(cursor);
                cursor += original.length;
            }

            if (!exactMatches.length) {
                reject(item, "source_text_not_found_in_paragraph", "لم يُعثر على العبارة في الفقرة المحددة؛ تُرك هذا التصحيح دون تغيير.");
                return;
            }

            exactMatches.forEach(function (resolvedMaskedStart) {
                let mapped;
                try {
                    mapped = DocumentRevisionPreflight.mapMaskedRangeToSource(
                        maskState, resolvedMaskedStart, original.length
                    );
                    const mappedParagraphStart = DocumentRevisionPreflight.mapMaskedOffsetToSource(
                        maskState, paragraphStart
                    );
                    const mappedParagraphEnd = DocumentRevisionPreflight.mapMaskedOffsetToSource(
                        maskState, paragraphEnd
                    );
                    if (mapped.start < mappedParagraphStart || mapped.end > mappedParagraphEnd) {
                        throw new Error("خرج موضع التصحيح من حدود الفقرة المحددة.");
                    }
                } catch (error) {
                    reject(item, "protected_or_unmapped_range", String(error && error.message || error));
                    return;
                }

                if (sourceText.slice(mapped.start, mapped.end) !== original) {
                    reject(item, "source_offset_mismatch", "لم يتطابق موضع التصحيح مع النص الأصلي؛ عُزل هذا الموضع.");
                    return;
                }

                candidates.push({
                    start: mapped.start,
                    original: original,
                    replacement: replacement,
                    reason: reason,
                    paragraphId: paragraphId
                });
            });
        });

        candidates.sort(function (a, b) {
            return a.start - b.start || a.original.length - b.original.length;
        });

        const uniqueCandidates = [];
        const seenCandidates = new Set();
        candidates.forEach(function (edit) {
            const key = JSON.stringify([edit.start, edit.original, edit.replacement]);
            if (seenCandidates.has(key)) return;
            seenCandidates.add(key);
            uniqueCandidates.push(edit);
        });

        const conflicted = new Set();
        for (let i = 0; i < uniqueCandidates.length; i++) {
            const currentEnd = uniqueCandidates[i].start + uniqueCandidates[i].original.length;
            for (let j = i + 1; j < uniqueCandidates.length && uniqueCandidates[j].start < currentEnd; j++) {
                conflicted.add(i);
                conflicted.add(j);
            }
        }

        const safeEdits = [];
        uniqueCandidates.forEach(function (edit, index) {
            if (conflicted.has(index)) {
                reject(edit, "overlapping_edit", "يتداخل هذا التصحيح مع تصحيح آخر؛ عُزل التصحيحان.");
                return;
            }
            try {
                DocumentRevisionPreflight.assertNoProtectedEdits([edit], maskState);
                safeEdits.push(edit);
            } catch (error) {
                reject(edit, "protected_edit", String(error && error.message || error));
            }
        });

        let revised = sourceText;
        safeEdits.slice().reverse().forEach(function (edit) {
            revised = revised.slice(0, edit.start) + edit.replacement +
                revised.slice(edit.start + edit.original.length);
        });
        return { status: "ready", mode: "correction", text: revised, edits: safeEdits, rejected: rejected };
    }

    function buildRequest(userInstruction, originalText, requestOptions) {
        const sourceText = String(originalText || "");
        let requestText = sourceText;
        let maskState = null;
        const targetPartId = String(requestOptions && requestOptions.targetPartId || "");
        const noteTarget = targetPartId && pendingTarget && Array.isArray(pendingTarget.notes)
            ? pendingTarget.notes.find(function (note) { return note.id === targetPartId; })
            : null;
        if (targetPartId && !noteTarget) {
            throw new Error("تعذر العثور على الحاشية المرتبطة بطلب المراجعة الحالي.");
        }

        const hasExplicitOffset = requestOptions && requestOptions.sourceOffset !== undefined &&
            Number.isFinite(Number(requestOptions.sourceOffset));
        const chunkOffset = hasExplicitOffset
            ? Math.max(0, Number(requestOptions.sourceOffset))
            : (noteTarget
                ? Number(noteTarget.requestCursor) || 0
                : (pendingTarget ? Number(pendingTarget.requestCursor) || 0 : 0));
        const targetProtectedRanges = noteTarget
            ? noteTarget.protectedRanges
            : (pendingTarget ? pendingTarget.protectedRanges : []);

        if (pendingTarget && Array.isArray(targetProtectedRanges) && targetProtectedRanges.length) {
            maskState = DocumentRevisionPreflight.maskChunk(
                sourceText,
                targetProtectedRanges,
                chunkOffset,
                pendingTarget.id + (noteTarget ? "-" + noteTarget.id : "")
            );
            requestText = maskState.text;
            if (noteTarget) {
                noteTarget.lastMaskedChunk = maskState;
                noteTarget.requestCursor = chunkOffset + sourceText.length;
            } else {
                pendingTarget.lastMaskedChunk = maskState;
                pendingTarget.requestCursor = chunkOffset + sourceText.length;
            }
        }

        const correctionOnly = isCorrectionOnlyRequest(userInstruction);
        const targetType = noteTarget ? "note" : (pendingTarget ? pendingTarget.targetType : "unknown");
        const structuredCorrection = correctionOnly &&
            (targetType === "document" || Boolean(noteTarget));
        const paragraphBaseIndex = requestOptions && Number.isInteger(Number(requestOptions.paragraphBaseIndex))
            ? Math.max(0, Number(requestOptions.paragraphBaseIndex))
            : 0;
        const paragraphRecords = structuredCorrection
            ? buildParagraphRecords(requestText, paragraphBaseIndex)
            : [];
        const rewriteSegments = correctionOnly ? [] : buildRewriteSegments(requestText);
        const structuredParagraphText = structuredCorrection
            ? JSON.stringify({
                paragraphs: paragraphRecords.map(function (paragraph) {
                    return {
                        paragraphId: paragraph.paragraphId,
                        locked: paragraph.locked,
                        text: paragraph.text
                    };
                })
            })
            : (correctionOnly
                ? requestText
                : JSON.stringify({
                    paragraphs: rewriteSegments.map(function (segment) {
                        return {
                            segmentId: segment.segmentId,
                            locked: segment.locked,
                            text: segment.text
                        };
                    })
                }));

        const revisionMetadata = {
            structuredCorrection: structuredCorrection,
            targetType: targetType,
            targetPartId: noteTarget ? noteTarget.id : "",
            targetPartLabel: noteTarget ? noteTarget.label : "",
            sourceOffset: chunkOffset,
            paragraphBaseIndex: paragraphBaseIndex,
            chunkLength: sourceText.length,
            userInstruction: String(userInstruction || ""),
            paragraphRecords: paragraphRecords,
            rewriteSegments: rewriteSegments,
            maskState: maskState
        };
        if (pendingTarget) {
            pendingTarget.lastRevisionMetadata = revisionMetadata;
            if (noteTarget) noteTarget.lastRevisionMetadata = revisionMetadata;
        }

        return {
            systemPrompt: [
                "أنت محرر لغوي وأكاديمي متخصص في اللغة العربية والبحوث العلمية.",
                "طلب الباحث والنص المرفق هما مادة المهمة؛ اعتمد على فهمك ومعرفتك في معالجتهما.",
                "قد تظهر علامات تقنية على صورة [[WB_KEEP_...]]؛ أعد كل علامة كما وردت حرفيًا، ولا تغيرها أو تحذفها.",
                correctionOnly
                    ? (structuredCorrection
                        ? 'هيئة الإجابة: {"status":"ready","mode":"correction","edits":[{"paragraphId":"p0001","original":"...","replacement":"...","reason":"..."}]}.'
                        : 'هيئة الإجابة: {"status":"ready","mode":"correction","edits":[{"original":"...","replacement":"...","contextBefore":"...","contextAfter":"...","reason":"..."}]}.')
                    : 'هيئة الإجابة: {"status":"ready","mode":"rewrite","paragraphs":[{"segmentId":"s0001","text":"..."}]}.',
                correctionOnly
                    ? (structuredCorrection
                        ? "أعد كل تصحيح مرتبطًا بمعرّف فقرة موجود حرفيًا في المدخلات. لا تنقل تصحيحًا إلى فقرة أخرى. اجعل original عبارة مطابقة حرفيًا داخل تلك الفقرة، ولا تضمّن فاصل فقرة. إذا تكررت العبارة داخل الفقرة نفسها فاذكر التصحيح مرة واحدة؛ سيُطبّق على جميع مطابقاتها الدقيقة في تلك الفقرة وحدها. تجاهل الفقرات المقفلة. أعد مصفوفة edits فارغة إذا لم توجد تصحيحات."
                        : "أعد مصفوفة edits، واجعلها فارغة إذا لم توجد تصحيحات. لا تضف نصًا خارج JSON.")
                    : "أعد جميع segmentId الواردة في المدخلات وبالترتيب نفسه، واجعل text لكل مقطع في فقرة واحدة.",
                "عند تضمين اقتباس داخل قيمة نصية، استعمل علامتي الاقتباس العربيتين « »، ولا تضع علامة الاقتباس الإنجليزية المزدوجة داخل JSON دون تهريبها.",
                "أعد JSON صالحًا فقط."
            ].join("\n"),
            userPrompt: [
                "طلب الباحث:",
                String(userInstruction || "").trim(),
                "",
                "النص المطلوب معالجته:",
                "<<<BEGIN_TEXT>>>",
                structuredParagraphText,
                "<<<END_TEXT>>>",
                correctionOnly
                    ? (structuredCorrection
                        ? "أعد النتيجة وفق هيئة edits المرتبطة بمعرّفات الفقرات."
                        : "أعد النتيجة وفق هيئة edits المحددة.")
                    : "أعد جميع المقاطع وفق هيئة paragraphs المحددة."
            ].join("\n"),
            revision: revisionMetadata
        };
    }

    // Build one compact proofreading request for several independently
    // addressable notes. The model receives each note as plain text; only the
    // note and chunk identifiers remain as output-routing fields.
    function buildNotesBatchRequest(userInstruction, noteParts) {
        if (!pendingTarget || !Array.isArray(pendingTarget.notes)) {
            throw new Error("لا توجد حواشٍ ملتقطة مرتبطة بالمستند الحالي.");
        }
        if (!Array.isArray(noteParts) || !noteParts.length) {
            throw new Error("دفعة الحواشي فارغة؛ لا يوجد محتوى لإرساله للمراجعة.");
        }

        const seenPartIds = new Set();
        const preparedParts = noteParts.map(function (part) {
            const noteId = String(part && part.noteId || "").trim();
            const notePartId = String(part && part.notePartId || "").trim();
            const sourceText = String(part && part.sourceText || "");
            const sourceOffset = Math.max(0, Number(part && part.sourceOffset) || 0);
            const note = pendingTarget.notes.find(function (item) {
                return item.id === noteId;
            });
            if (!note || note.protected) {
                throw new Error("تعذر ربط أحد أجزاء دفعة الحواشي بحاشية صالحة للمراجعة.");
            }
            if (!notePartId || seenPartIds.has(notePartId)) {
                throw new Error("معرّف جزء الحاشية مفقود أو مكرر؛ أُوقف تجهيز الدفعة.");
            }
            seenPartIds.add(notePartId);
            if (!sourceText.trim() || note.originalText.slice(sourceOffset, sourceOffset + sourceText.length) !== sourceText) {
                throw new Error("لا يطابق جزء الحاشية النص الأصلي أو موضعه؛ أُوقف تجهيز الدفعة.");
            }

            let maskState = null;
            let requestText = sourceText;
            if (Array.isArray(note.protectedRanges) && note.protectedRanges.length) {
                maskState = DocumentRevisionPreflight.maskChunk(
                    sourceText,
                    note.protectedRanges,
                    sourceOffset,
                    pendingTarget.id + "-" + noteId + "-" + notePartId
                );
                requestText = maskState.text;
            }

            return {
                noteId: noteId,
                notePartId: notePartId,
                label: String(part && part.label || note.label || noteId),
                referenceText: String(note.referenceText || ""),
                sourceOffset: sourceOffset,
                sourceText: sourceText,
                requestText: requestText,
                maskState: maskState
            };
        });

        const requestPayload = {
            notes: preparedParts.map(function (part) {
                return {
                    noteId: part.noteId,
                    notePartId: part.notePartId,
                    label: part.label,
                    reference: part.referenceText,
                    text: part.requestText
                };
            })
        };

        return {
            systemPrompt: [
                "أنت محرر لغوي وأكاديمي متخصص في العربية والبحوث العلمية.",
                "طلب الباحث والنصوص المرفقة هما مادة المهمة؛ اعتمد على فهمك ومعرفتك في معالجتها.",
                "قد تظهر علامات تقنية على صورة [[WB_KEEP_...]]؛ أعد كل علامة كما وردت حرفيًا، ولا تغيرها أو تحذفها.",
                'هيئة الإجابة: {"status":"ready","mode":"correction","edits":[{"noteId":"...","notePartId":"...","original":"...","replacement":"...","contextBefore":"...","contextAfter":"...","reason":"..."}]}.',
                "استعمل noteId وnotePartId كما وردا في المدخلات لربط كل تصحيح بموضعه.",
                "أعد مصفوفة edits، واجعلها فارغة إذا لم توجد تصحيحات. أعد JSON صالحًا فقط."
            ].join("\n"),
            userPrompt: [
                "طلب الباحث:",
                String(userInstruction || "").trim(),
                "",
                "الحواشي المطلوب معالجتها:",
                "<<<BEGIN_NOTES>>>",
                JSON.stringify(requestPayload),
                "<<<END_NOTES>>>",
                "",
                "أعد النتيجة وفق هيئة edits المحددة."
            ].join("\n"),
            revision: {
                structuredCorrection: false,
                userInstruction: String(userInstruction || ""),
                targetType: "notes",
                noteParts: preparedParts
            }
        };
    }

    function parseNotesBatchResponse(value, requestMetadata) {
        const parts = Array.isArray(requestMetadata && requestMetadata.noteParts)
            ? requestMetadata.noteParts
            : [];
        if (!parts.length) {
            throw new Error("بيانات الحواشي المرتبطة باستجابة المراجعة غير متاحة.");
        }

        let parsed;
        try {
            parsed = parseStructuredRevisionJSON(String(value || ""));
        } catch (error) {
            const diagnostic = String(error && error.message || "صيغة غير معروفة")
                .replace(/[\r\n\t]+/g, " ")
                .slice(0, 180);
            const failure = new Error(
                "تعذر قراءة استجابة تدقيق الحواشي بصيغة منظمة. لم تُطبق أي تغييرات. التفاصيل: " + diagnostic
            );
            failure.code = "REVISION_INVALID_NOTE_BATCH_RESPONSE";
            failure.shouldSplit = /الاستجابة مبتورة/.test(diagnostic);
            failure.cause = error;
            throw failure;
        }

        if (parsed && String(parsed.status || "").trim().toLowerCase() === "clarify" &&
            String(parsed.question || "").trim()) {
            return { status: "clarify", question: String(parsed.question).trim() };
        }

        const responseStatus = String(parsed && parsed.status || "").trim().toLowerCase();
        const responseMode = String(parsed && parsed.mode || "").trim().toLowerCase();
        if (responseStatus && responseStatus !== "ready") {
            throw new Error("استجابة تدقيق الحواشي غير مكتملة؛ لم تُجهز أي تغييرات. (status=" + responseStatus + ").");
        }
        if (!Array.isArray(parsed && parsed.edits)) {
            throw new Error("لم يُرجع النموذج مصفوفة تصحيحات صالحة للحواشي.");
        }
        if (responseMode && !["correction", "review", "proofreading"].includes(responseMode)) {
            throw new Error("أعاد النموذج نمط معالجة غير متوافق مع تدقيق الحواشي الموضعي.");
        }

        const partsById = new Map(parts.map(function (part) {
            return [part.notePartId, part];
        }));
        const editsByPart = new Map(parts.map(function (part) {
            return [part.notePartId, []];
        }));

        const unassignedRejected = [];
        parsed.edits.forEach(function (edit) {
            const notePartId = String(edit && edit.notePartId || "").trim();
            const noteId = String(edit && edit.noteId || "").trim();
            const part = partsById.get(notePartId);
            if (!part || !noteId || noteId !== part.noteId) {
                unassignedRejected.push({
                    original: String(edit && edit.original || ""),
                    replacement: String(edit && edit.replacement || ""),
                    reason: String(edit && edit.reason || ""),
                    rejectionCode: "invalid_note_target",
                    rejectionReason: "تعذر ربط هذا التصحيح بحاشية وجزء مطابقين؛ عُزل التصحيح وحده."
                });
                return;
            }
            editsByPart.get(notePartId).push(edit);
        });

        const results = parts.map(function (part) {
            const parsedPart = parseUnscopedCorrectionEdits(
                editsByPart.get(part.notePartId),
                part.sourceText,
                part.maskState
            );
            return {
                noteId: part.noteId,
                notePartId: part.notePartId,
                label: part.label,
                sourceOffset: part.sourceOffset,
                originalText: part.sourceText,
                status: "ready",
                mode: "correction",
                text: parsedPart.text,
                edits: parsedPart.edits.map(function (edit) {
                    return Object.assign({}, edit, {
                        noteId: part.noteId,
                        notePartId: part.notePartId,
                        sourceOffset: part.sourceOffset
                    });
                }),
                rejected: parsedPart.rejected.map(function (edit) {
                    return Object.assign({}, edit, {
                        noteId: part.noteId,
                        notePartId: part.notePartId,
                        sourceOffset: part.sourceOffset
                    });
                })
            };
        });

        return {
            status: "ready",
            mode: "correction",
            parts: results,
            rejected: unassignedRejected
        };
    }

    // Extract one complete JSON object from a model response without
    // truncating nested objects or braces embedded in quoted strings.
    function extractRevisionJSON(rawValue) {
        let raw = String(rawValue || "").replace(/^\uFEFF/, "").trim();
        if (!raw) throw new Error("الاستجابة فارغة");

        raw = raw.replace(/^\x60{3}(?:json)?\s*/i, "")
            .replace(/\s*\x60{3}\s*$/i, "")
            .trim();

        const start = raw.indexOf("{");
        if (start < 0) throw new Error("لم يبدأ الرد بكائن JSON");

        let depth = 0;
        let inString = false;
        let escaped = false;
        let end = -1;
        for (let i = start; i < raw.length; i++) {
            const ch = raw[i];
            if (inString) {
                if (escaped) escaped = false;
                else if (ch === "\\") escaped = true;
                else if (ch === '"') inString = false;
                continue;
            }
            if (ch === '"') inString = true;
            else if (ch === "{") depth++;
            else if (ch === "}") {
                depth--;
                if (depth === 0) {
                    end = i + 1;
                    break;
                }
                if (depth < 0) throw new Error("توازن الأقواس غير صحيح");
            }
        }
        if (end < 0 || inString || depth !== 0) {
            throw new Error("الاستجابة مبتورة: لم يكتمل كائن JSON");
        }
        return raw.slice(start, end);
    }

    // Conservative recovery for a common model-formatting defect: trailing
    // commas before a closing object/array. Never invent missing fields or braces.
    function removeJSONTrailingCommas(rawValue) {
        const raw = String(rawValue || "");
        let output = "";
        let inString = false;
        let escaped = false;
        for (let i = 0; i < raw.length; i++) {
            const ch = raw[i];
            if (inString) {
                output += ch;
                if (escaped) escaped = false;
                else if (ch === "\\") escaped = true;
                else if (ch === '"') inString = false;
                continue;
            }
            if (ch === '"') {
                inString = true;
                output += ch;
                continue;
            }
            if (ch === ",") {
                let next = i + 1;
                while (next < raw.length && /\s/.test(raw[next])) next++;
                if (raw[next] === "}" || raw[next] === "]") continue;
            }
            output += ch;
        }
        return output;
    }

    // Recover unescaped quotation marks inside JSON text values without
    // guessing fields or content. A quote closes a string only when the next
    // token is valid for its JSON position (object key/value, array value, or root).
    function skipJSONWhitespace(raw, position) {
        let cursor = Math.max(0, Number(position) || 0);
        while (cursor < raw.length && /\s/.test(raw[cursor])) cursor++;
        return cursor;
    }

    function findJSONQuotedStringEnd(raw, start) {
        if (raw[start] !== '"') return -1;
        let escaped = false;
        for (let index = start + 1; index < raw.length; index++) {
            const ch = raw[index];
            if (escaped) escaped = false;
            else if (ch === "\\") escaped = true;
            else if (ch === '"') return index;
        }
        return -1;
    }

    function looksLikeJSONObjectMember(raw, position) {
        const start = skipJSONWhitespace(raw, position);
        if (raw[start] === "}") return true; // trailing commas are handled separately
        if (raw[start] !== '"') return false;
        const end = findJSONQuotedStringEnd(raw, start);
        if (end < 0) return false;
        return raw[skipJSONWhitespace(raw, end + 1)] === ":";
    }

    function looksLikeJSONArrayValue(raw, position) {
        const start = skipJSONWhitespace(raw, position);
        const first = raw[start];
        if (first === "}" || first === "]") return true; // permit trailing-comma recovery
        if (first === "{" || first === "[") return true;
        if (first === '"') {
            const end = findJSONQuotedStringEnd(raw, start);
            if (end < 0) return false;
            const next = raw[skipJSONWhitespace(raw, end + 1)];
            return next === "," || next === "]";
        }
        const remainder = raw.slice(start);
        if (/^(?:true|false|null)(?=\s*(?:,|\]))/.test(remainder)) return true;
        return /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?(?=\s*(?:,|\]))/.test(remainder);
    }

    function isLikelyJSONQuoteTerminator(raw, position, stringRole, containers) {
        const nextPosition = skipJSONWhitespace(raw, position + 1);
        const next = raw[nextPosition];
        const container = containers[containers.length - 1];

        if (stringRole === "key") return next === ":";
        if (container === "object") {
            return next === "}" ||
                (next === "," && looksLikeJSONObjectMember(raw, nextPosition + 1));
        }
        if (container === "array") {
            return next === "]" ||
                (next === "," && looksLikeJSONArrayValue(raw, nextPosition + 1));
        }
        return nextPosition >= raw.length;
    }

    function escapeUnescapedJSONQuotes(rawValue) {
        const raw = String(rawValue || "");
        const rootStart = raw.indexOf("{");
        if (rootStart < 0) return raw;

        let output = raw.slice(0, rootStart);
        const containers = [];
        let inString = false;
        let escaped = false;
        let stringRole = "";
        let lastSignificant = "";

        for (let index = rootStart; index < raw.length; index++) {
            const ch = raw[index];

            if (inString) {
                if (escaped) {
                    output += ch;
                    escaped = false;
                    continue;
                }
                if (ch === "\\") {
                    output += ch;
                    escaped = true;
                    continue;
                }
                if (ch === '"') {
                    if (isLikelyJSONQuoteTerminator(raw, index, stringRole, containers)) {
                        output += ch;
                        inString = false;
                        lastSignificant = ch;
                    } else {
                        output += '\\"';
                    }
                    continue;
                }
                output += ch;
                continue;
            }

            output += ch;
            if (ch === '"') {
                const parent = containers[containers.length - 1];
                stringRole = parent === "object"
                    ? (lastSignificant === ":" ? "value" : "key")
                    : (parent === "array" ? "value" : "root");
                inString = true;
                escaped = false;
                continue;
            }
            if (ch === "{") containers.push("object");
            else if (ch === "[") containers.push("array");
            else if (ch === "}" || ch === "]") {
                containers.pop();
                if (!containers.length) {
                    output += raw.slice(index + 1);
                    return output;
                }
            }
            if (!/\s/.test(ch)) lastSignificant = ch;
        }

        return output;
    }

    // JSON forbids literal U+0000–U+001F characters inside quoted strings.
    // Models sometimes place real line breaks or tabs in Arabic text fields.
    // Escape only those characters while inside a JSON string; preserve all
    // content and leave legal whitespace between JSON tokens untouched.
    function escapeJSONControlChars(rawValue) {
        const raw = String(rawValue || "");
        let output = "";
        let inString = false;
        let escaped = false;

        for (let i = 0; i < raw.length; i++) {
            const ch = raw[i];
            const code = raw.charCodeAt(i);

            if (inString) {
                if (escaped) {
                    output += ch;
                    escaped = false;
                    continue;
                }
                if (ch === "\\") {
                    output += ch;
                    escaped = true;
                    continue;
                }
                if (ch === '"') {
                    output += ch;
                    inString = false;
                    continue;
                }
                if (code <= 0x1f) {
                    const escapes = {
                        0x08: "\\b",
                        0x09: "\\t",
                        0x0a: "\\n",
                        0x0c: "\\f",
                        0x0d: "\\r"
                    };
                    output += escapes[code] || ("\\u00" + code.toString(16).padStart(2, "0"));
                    continue;
                }
                output += ch;
                continue;
            }

            output += ch;
            if (ch === '"') inString = true;
        }

        return output;
    }

    function parseStructuredRevisionJSON(rawValue) {
        // Repair raw inner quotes before extracting the object: otherwise a
        // quote inside a text value can confuse the brace-depth scanner when
        // the quoted passage itself contains braces.
        const quoteRepairedRaw = escapeUnescapedJSONQuotes(rawValue);
        const candidate = extractRevisionJSON(quoteRepairedRaw);
        try {
            return JSON.parse(candidate);
        } catch (firstError) {
            // Recover syntax-only defects independently and in combination.
            // No fields, delimiters, or missing content are ever fabricated.
            const withoutTrailingCommas = removeJSONTrailingCommas(candidate);
            const candidates = [
                escapeJSONControlChars(candidate),
                escapeJSONControlChars(withoutTrailingCommas),
                removeJSONTrailingCommas(escapeJSONControlChars(candidate)),
                escapeJSONControlChars(escapeUnescapedJSONQuotes(candidate)),
                escapeJSONControlChars(removeJSONTrailingCommas(escapeUnescapedJSONQuotes(candidate)))
            ];
            for (const recovered of candidates) {
                if (recovered === candidate) continue;
                try {
                    return JSON.parse(recovered);
                } catch (_) {}
            }
            throw firstError;
        }
    }

    function reconstructRewriteText(parsed, sourceText, requestMetadata) {
        const expectedSegments = requestMetadata && requestMetadata.rewriteSegments;
        if (Array.isArray(expectedSegments) && expectedSegments.length) {
            if (Array.isArray(parsed && parsed.paragraphs)) {
                if (parsed.paragraphs.length !== expectedSegments.length) {
                    throw new Error(
                        "لم تُرجع إعادة الصياغة عدد المقاطع نفسه؛ أُلغي التطبيق للمحافظة على بنية الفقرات."
                    );
                }

                return expectedSegments.map(function (segment, index) {
                    const item = parsed.paragraphs[index];
                    if (!item || String(item.segmentId || "") !== segment.segmentId) {
                        throw new Error(
                            "اختل ترتيب مقاطع إعادة الصياغة أو تغيّر أحد معرّفاتها؛ أُلغي التطبيق حمايةً للنص."
                        );
                    }
                    if (typeof item.text !== "string" || /[\r\n]/.test(item.text)) {
                        throw new Error(
                            "يجب أن يحتوي كل مقطع معاد صياغته على نص فقرة واحدة دون فواصل أسطر داخلية."
                        );
                    }
                    if (segment.locked) {
                        if (item.text.trim()) {
                            throw new Error("لا يجوز إنشاء محتوى داخل فقرة فارغة أو مسافة محمية.");
                        }
                        return segment.text + segment.separator;
                    }
                    if (!item.text.trim()) {
                        throw new Error("أُعيد أحد مقاطع إعادة الصياغة فارغًا؛ أُلغي التطبيق حمايةً للمحتوى.");
                    }
                    return item.text + segment.separator;
                }).join("");
            }

            // Backward compatibility for providers/models that still return a
            // flat text field. Accept it only when paragraph boundaries remain
            // one-to-one; then restore the exact source separator characters.
            const legacyText = String(parsed && parsed.text || "");
            if (legacyText.trim() && hasSameLineBreakCount(sourceText, legacyText)) {
                return normalizeLineBreaks(sourceText, legacyText);
            }
            throw new Error(
                "لم تُرجع إعادة الصياغة بنية الفقرات المطلوبة؛ لم تُطبق أي تغييرات. أعد المحاولة."
            );
        }

        return String(parsed && parsed.text || "");
    }

    function parseResponse(value, originalValue, requestMetadata) {
        const sourceText = String(originalValue || "");
        const hasRequestMaskState = !!requestMetadata &&
            Object.prototype.hasOwnProperty.call(requestMetadata, "maskState");
        const requestedMaskState = hasRequestMaskState ? requestMetadata.maskState : null;
        const maskState = hasRequestMaskState
            ? (requestedMaskState && requestedMaskState.source === sourceText ? requestedMaskState : null)
            : (pendingTarget && pendingTarget.lastMaskedChunk &&
                pendingTarget.lastMaskedChunk.source === sourceText
                ? pendingTarget.lastMaskedChunk
                : null);
        const raw = String(value || "");
        let parsed;
        try {
            parsed = parseStructuredRevisionJSON(raw);
        } catch (error) {
            const diagnostic = String(error && error.message || "صيغة غير معروفة")
                .replace(/[\r\n\t]+/g, " ")
                .slice(0, 180);
            const failure = new Error(
                "تعذر قراءة استجابة المراجع اللغوي بصيغة منظمة. " +
                "لم تُطبق أي تغييرات. التفاصيل: " + diagnostic
            );
            failure.code = "REVISION_INVALID_RESPONSE";
            failure.shouldSplit = /الاستجابة مبتورة/.test(diagnostic);
            failure.cause = error;
            throw failure;
        }

        const activeRequestMetadata = requestMetadata ||
            (pendingTarget && pendingTarget.lastRevisionMetadata) ||
            null;

        if (parsed && String(parsed.status || "").trim().toLowerCase() === "clarify" &&
            String(parsed.question || "").trim()) {
            if (pendingTarget) pendingTarget.lastMaskedChunk = null;
            return { status: "clarify", question: String(parsed.question).trim() };
        }

        let responseStatus = String(parsed && parsed.status || "").trim().toLowerCase();
        let mode = String(parsed && parsed.mode || "").trim().toLowerCase();
        const expectedCorrection = Boolean(
            activeRequestMetadata &&
            (activeRequestMetadata.structuredCorrection === true ||
                isCorrectionOnlyRequest(activeRequestMetadata.userInstruction))
        );
        const hasCorrectionPayload = expectedCorrection && Array.isArray(parsed && parsed.edits);

        // Some models interpret "return edits only" as a root object containing
        // just the edits array. The request contract lets us safely infer the
        // correction mode and the ready envelope in that narrow case: the caller
        // explicitly requested correction and the complete edits array exists.
        // This does not invent or repair edit data; every edit is validated below.
        if (hasCorrectionPayload && !responseStatus) {
            responseStatus = "ready";
        }

        // A few providers/models label a proofreading result as "review" or
        // "proofreading" even though the request explicitly required the
        // correction JSON schema. When the response contains the complete
        // edits array, use the request contract (not the model's label) as
        // the authority. All individual edits are still validated below.
        if (expectedCorrection && Array.isArray(parsed && parsed.edits) &&
            !["correction", "rewrite", "combined"].includes(mode)) {
            mode = "correction";
        }

        if (!parsed || responseStatus !== "ready" ||
            !["correction", "rewrite", "combined"].includes(mode)) {
            const responseKeys = parsed && typeof parsed === "object"
                ? Object.keys(parsed).slice(0, 10).join(", ")
                : "غير متاح";
            throw new Error(
                "نتيجة المعالجة غير مكتملة أو غير صالحة؛ لم يُمس المستند. " +
                "(status=" + (responseStatus || "مفقود") +
                "، mode=" + (mode || "مفقود") +
                "، الحقول=" + (responseKeys || "لا توجد") + ")."
            );
        }

        if (mode === "correction") {
            if (!Array.isArray(parsed.edits)) {
                throw new Error("لم تُرجع المراجعة قائمة تصحيحات موضعية صالحة.");
            }
            const source = sourceText;
            const documentTarget = Boolean(pendingTarget && pendingTarget.targetType === "document");
            if (documentTarget && !activeRequestMetadata) {
                throw new Error(
                    "بيانات طلب المستند غير متاحة للتحقق من مصدر التصحيحات؛ أُوقف التجهيز بدل قبول تعديلات غير مرتبطة بطلب موثوق."
                );
            }

            const flatResult = activeRequestMetadata && activeRequestMetadata.structuredCorrection === true
                ? parseStructuredCorrectionEdits(
                    parsed.edits,
                    source,
                    activeRequestMetadata.paragraphRecords,
                    maskState
                )
                : parseUnscopedCorrectionEdits(parsed.edits, source, maskState);
            if (pendingTarget) {
                pendingTarget.lastMaskedChunk = null;
                pendingTarget.lastRevisionMetadata = null;
            }
            return flatResult;
        }

        let text = reconstructRewriteText(parsed, sourceText, activeRequestMetadata);
        if (!text.trim()) {
            throw new Error("نتيجة إعادة الصياغة غير مكتملة؛ لم يُمس المستند.");
        }
        if (maskState) {
            text = DocumentRevisionPreflight.restoreChunk(text, maskState);
        }
        if (pendingTarget) pendingTarget.lastMaskedChunk = null;
        return { status: "ready", mode: mode, text: text };
    }

    function hasSameLineBreakCount(originalValue, revisedValue) {
        const count = function (value) {
            return (String(value || "").match(/\r\n|\r|\n/g) || []).length;
        };
        return count(originalValue) === count(revisedValue);
    }

    function normalizeLineBreaks(originalValue, revisedValue) {
        const original = String(originalValue || "");
        const revised = String(revisedValue || "");
        const originalBreaks = original.match(/\r\n|\r|\n/g) || [];
        const revisedBreaks = revised.match(/\r\n|\r|\n/g) || [];
        if (originalBreaks.length !== revisedBreaks.length) return revised;

        let index = 0;
        return revised.replace(/\r\n|\r|\n/g, function () {
            return originalBreaks[index++];
        });
    }

    // Normalize a single paragraph's model output and restore its original edge separators.
    // Each model request handles one paragraph. Restore source separators and
    // flatten any line breaks introduced inside the revised paragraph.
    // Batched requests may contain several original paragraphs.
    // Unlike normalizeChunkLineBreaks (single-paragraph mode), preserve every
    // internal line break and restore the exact original separator sequence.
    function normalizeBatchLineBreaks(originalValue, revisedValue) {
        const original = String(originalValue || "");
        const revised = String(revisedValue || "");

        if (!hasSameLineBreakCount(original, revised)) {
            throw new Error(
                "لم تحافظ معالجة إحدى الدفعات على فواصل الفقرات الأصلية؛ " +
                "أُلغي تجهيز التعديلات حمايةً لبنية المستند. أعد المحاولة مع طلب المحافظة على الفقرات."
            );
        }

        return normalizeLineBreaks(original, revised);
    }

    function normalizeChunkLineBreaks(originalValue, revisedValue) {
        const original = String(originalValue || "");
        const revised = String(revisedValue || "");
        const breakPattern = /\r\n|\r|\n/g;

        const leadingMatch = original.match(/^(?:(?:\r\n|\r|\n))+/);
        const leading = leadingMatch ? leadingMatch[0] : "";
        const afterLeading = original.slice(leading.length);
        const trailingMatch = afterLeading.match(/(?:(?:\r\n|\r|\n))+$/);
        const trailing = trailingMatch ? trailingMatch[0] : "";
        const revisedLeadingMatch = revised.match(/^(?:(?:\r\n|\r|\n))+/);
        const revisedLeading = revisedLeadingMatch ? revisedLeadingMatch[0] : "";
        const revisedAfterLeading = revised.slice(revisedLeading.length);
        const revisedTrailingMatch = revisedAfterLeading.match(/(?:(?:\r\n|\r|\n))+$/);
        const revisedTrailing = revisedTrailingMatch ? revisedTrailingMatch[0] : "";
        let revisedCore = revisedAfterLeading.slice(0, revisedAfterLeading.length - revisedTrailing.length);

        // A paragraph must remain a paragraph; model-generated line breaks are flattened.
        revisedCore = revisedCore.replace(breakPattern, " ");
        return leading + revisedCore + trailing;
    }

    function tokenize(value) {
        const text = String(value || "");
        const regex = /\s+|[\p{L}\p{N}\p{M}_]+|[^\s\p{L}\p{N}\p{M}_]/gu;
        const tokens = [];
        let match;
        while ((match = regex.exec(text)) !== null) {
            tokens.push({ value: match[0], start: match.index, end: match.index + match[0].length });
        }
        return tokens;
    }

    // Resolve Word search results by their document order, without Range.start/end.
    // Those position properties require WordApiDesktop 1.4, while this add-in
    // intentionally supports the broader WordApi 1.3 baseline.
    function resolveSearchMatchByOccurrence(searchItems, sourceValue, expectedText, expectedStart) {
        const source = String(sourceValue || "");
        const phrase = String(expectedText || "");
        if (!phrase) {
            throw new Error("تعذر تحديد عبارة البحث المطلوبة داخل النص الأصلي.");
        }

        const positions = [];
        let cursor = 0;
        while ((cursor = source.indexOf(phrase, cursor)) !== -1) {
            positions.push(cursor);
            cursor += phrase.length;
        }

        const occurrenceIndex = positions.indexOf(Number(expectedStart));
        if (occurrenceIndex < 0) {
            throw new Error("موضع التعديل المحسوب لا يطابق أي ورود حرفي في النص الأصلي.");
        }

        const exactMatches = Array.from(searchItems || []).filter(function (match) {
            return String(match && match.text || "") === phrase;
        });

        if (exactMatches.length !== positions.length) {
            throw new Error(
                "تعذر مطابقة نتائج Word مع النص الأصلي بأمان (مواضع النص: " +
                positions.length + "، نتائج Word المطابقة: " + exactMatches.length + ")."
            );
        }

        const target = exactMatches[occurrenceIndex];
        if (!target || String(target.text || "") !== phrase) {
            throw new Error("تعذر تعيين نتيجة البحث المقابلة لموضع التعديل بأمان.");
        }
        return target;
    }

    function splitLongParagraph(value, limit) {
        const text = String(value || "");
        if (text.length <= limit) return [text];
        const chunks = [];
        let start = 0;
        while (start < text.length) {
            let end = Math.min(start + limit, text.length);
            if (end < text.length) {
                const minimum = start + Math.floor(limit * 0.55);
                const sentenceBreak = Math.max(
                    text.lastIndexOf(". ", end - 1),
                    text.lastIndexOf("؟ ", end - 1),
                    text.lastIndexOf("! ", end - 1),
                    text.lastIndexOf("؛ ", end - 1),
                    text.lastIndexOf("۔ ", end - 1)
                );
                const spaceBreak = text.lastIndexOf(" ", end - 1);
                if (sentenceBreak >= minimum) end = sentenceBreak + 1;
                else if (spaceBreak >= minimum) end = spaceBreak + 1;
            }
            if (end <= start) end = Math.min(start + limit, text.length);
            chunks.push(text.slice(start, end));
            start = end;
        }
        return chunks;
    }

    function getRecommendedChunkSize(userInstruction) {
        const instruction = String(userInstruction || "").trim();
        const asksRewrite = /(?:أعد\s*صياغ|إعادة\s*صياغ|حسّن|حسن\s+(?:الأسلوب|الصياغة)|تحسين\s+(?:الصياغة|الأسلوب)|اجعل\s+(?:النص|الفقرة|العبارة).{0,45}(?:أوضح|أكثر|أكاديمية|رصانة|سلاسة))/i.test(instruction);
        const asksCorrection = /(?:صحح|تصحيح|دقق|تدقيق|نقح|تنقيح|التصحيح\s+اللغوي|المراجعة\s+اللغوية|راجع\s+(?:لغوي|النص|الفقرة|المستند))/i.test(instruction);

        // Keep all revision requests within bounded batches. Paragraph-scoped
        // correction output is compact, but smaller groups improve attention to
        // local context and reduce provider output truncation on long documents.
        if (asksRewrite) return 8000;
        if (asksCorrection) return 6000;
        return 12000;
    }

    function splitText(value, maxChars) {
        const text = String(value || "");
        const limit = Math.max(1000, Number(maxChars) || 12000);
        if (!text) return [text];

        // Preserve every original paragraph separator, but pack adjacent
        // paragraphs into bounded batches instead of issuing one request per
        // paragraph. Only exceptionally long paragraphs are split internally.
        const chunks = [];
        let current = "";
        let cursor = 0;

        function flush() {
            if (!current) return;
            chunks.push(current);
            current = "";
        }

        function appendSegment(segment) {
            if (!segment) return;
            if (current && current.length + segment.length > limit) flush();
            current += segment;
            if (current.length >= limit) flush();
        }

        while (cursor < text.length) {
            let breakIndex = cursor;
            while (breakIndex < text.length &&
                text[breakIndex] !== "\r" &&
                text[breakIndex] !== "\n") {
                breakIndex++;
            }

            const paragraph = text.slice(cursor, breakIndex);
            let separator = "";
            if (breakIndex < text.length) {
                separator = text[breakIndex] === "\r" && text[breakIndex + 1] === "\n"
                    ? "\r\n"
                    : text[breakIndex];
            }

            if (paragraph.trim()) {
                const pieces = splitLongParagraph(paragraph, limit);
                pieces.forEach(function (piece, index) {
                    appendSegment(piece + (index === pieces.length - 1 ? separator : ""));
                });
            } else {
                // Keep blank lines and whitespace-only paragraphs verbatim.
                appendSegment(paragraph + separator);
            }

            cursor = breakIndex + separator.length;
        }

        flush();
        return chunks.length ? chunks : [text];
    }

    function fallbackDiff(oldText, newText) {
        const a = tokenize(oldText), b = tokenize(newText);
        let prefix = 0, oldEnd = a.length, newEnd = b.length;
        while (prefix < oldEnd && prefix < newEnd && a[prefix].value === b[prefix].value) prefix++;
        while (oldEnd > prefix && newEnd > prefix && a[oldEnd - 1].value === b[newEnd - 1].value) {
            oldEnd--; newEnd--;
        }
        const start = a[prefix]?.start ?? oldText.length;
        const end = a[oldEnd]?.start ?? oldText.length;
        const newStart = b[prefix]?.start ?? newText.length;
        const newStop = b[newEnd]?.start ?? newText.length;
        if (end === start && newStop === newStart) return [];
        return [{start, length:end-start, replacement:newText.slice(newStart,newStop)}];
    }

    function diffTextPreservingNoteReferences(oldValue, newValue, baseOffset) {
        const oldText = String(oldValue || "");
        const newText = String(newValue || "");
        const oldParts = oldText.split("\u0002");
        const newParts = newText.split("\u0002");
        if (oldParts.length !== newParts.length) {
            throw new Error(
                "تغير عدد إحالات الحواشي في إحدى الفقرات؛ أُلغي التطبيق حتى لا تُحذف حاشية أو تتحول علامتها إلى نص عادي."
            );
        }

        const operations = [];
        let offset = Number(baseOffset) || 0;
        oldParts.forEach(function (oldPart, index) {
            diffText(oldPart, newParts[index]).forEach(function (operation) {
                operations.push({
                    start: offset + operation.start,
                    length: operation.length,
                    replacement: operation.replacement
                });
            });
            offset += oldPart.length;
            if (index < oldParts.length - 1) offset++;
        });
        return operations;
    }

    function diffTextPreservingParagraphs(oldValue, newValue) {
        const oldText = String(oldValue || "");
        const newText = String(newValue || "");
        if (!hasSameLineBreakCount(oldText, newText)) {
            throw new Error("غيّرت المعالجة عدد فواصل الفقرات؛ أُلغي التطبيق للمحافظة على بنية المستند. أعد المحاولة مع طلب المحافظة على الفقرات.");
        }

        const oldParts = oldText.split(/(\r\n|\r|\n)/);
        const newParts = newText.split(/(\r\n|\r|\n)/);
        const operations = [];
        let offset = 0;

        for (let index = 0; index < oldParts.length; index++) {
            const oldPart = oldParts[index];
            const newPart = newParts[index] === undefined ? "" : newParts[index];
            if (index % 2 === 0) {
                diffTextPreservingNoteReferences(oldPart, newPart, offset).forEach(function (operation) {
                    operations.push(operation);
                });
            } else if (oldPart !== newPart && oldPart.length !== newPart.length) {
                throw new Error("تعذر مطابقة فواصل الفقرات بأمان؛ أُلغي التطبيق للمحافظة على بنية المستند.");
            }
            offset += oldPart.length;
        }

        return operations;
    }

    function diffText(oldValue, newValue) {
        const oldText = String(oldValue || "");
        const newText = String(newValue || "");
        if (oldText === newText) return [];

        const a = tokenize(oldText);
        const b = tokenize(newText);
        const columns = b.length + 1;
        const cells = (a.length + 1) * columns;

        if (cells > MAX_DIFF_CELLS) return fallbackDiff(oldText, newText);

        const matrix = new Uint32Array(cells);
        for (let i = a.length - 1; i >= 0; i--) {
            const row = i * columns;
            const nextRow = (i + 1) * columns;
            for (let j = b.length - 1; j >= 0; j--) {
                matrix[row + j] = a[i].value === b[j].value
                    ? matrix[nextRow + j + 1] + 1
                    : Math.max(matrix[nextRow + j], matrix[row + j + 1]);
            }
        }

        const operations = [];
        let i = 0;
        let j = 0;
        let oldOffset = 0;
        let pending = null;

        function begin() {
            if (!pending) pending = { start: oldOffset, end: oldOffset, replacement: "" };
        }
        function flush() {
            if (!pending) return;
            operations.push({
                start: pending.start,
                length: pending.end - pending.start,
                replacement: pending.replacement
            });
            pending = null;
        }

        while (i < a.length || j < b.length) {
            if (i < a.length && j < b.length && a[i].value === b[j].value) {
                flush();
                oldOffset = a[i].end;
                i++;
                j++;
                continue;
            }

            const deleteScore = i < a.length ? matrix[(i + 1) * columns + j] : -1;
            const insertScore = j < b.length ? matrix[i * columns + j + 1] : -1;

            if (i < a.length && (j >= b.length || deleteScore >= insertScore)) {
                begin();
                oldOffset = a[i].end;
                pending.end = oldOffset;
                i++;
            } else if (j < b.length) {
                begin();
                pending.replacement += b[j].value;
                j++;
            }
        }

        flush();
        return operations;
    }

    async function releasePendingTarget(expectedId) {
        if (typeof expectedId === "string" && pendingTarget && pendingTarget.id !== expectedId) return;
        if (!pendingTarget || !pendingTarget.range) return;
        const previous = pendingTarget;
        pendingTarget = null;
        try {
            await Word.run(previous.range, async function (context) {
                previous.range.untrack();
                (previous.paragraphs || []).forEach(function (item) {
                    if (item.paragraph && typeof item.paragraph.untrack === "function") item.paragraph.untrack();
                });
                (previous.notes || []).forEach(function (note) {
                    if (note.range && typeof note.range.untrack === "function") note.range.untrack();
                    if (note.item && typeof note.item.untrack === "function") note.item.untrack();
                });
                (previous.noteCollections || []).forEach(function (collection) {
                    if (collection && typeof collection.untrack === "function") collection.untrack();
                });
                await context.sync();
            });
        } catch (_) {}
    }

    async function capture(options) {
        if (typeof Word === "undefined" || !Word.run) {
            throw new Error("اتصال Word غير متاح؛ افتح مستند Word ثم أعد المحاولة.");
        }

        await releasePendingTarget();
        let result = null;
        await Word.run(async function (context) {
            const selection = context.document.getSelection();
            selection.load("text");
            const bodyRange = context.document.body.getRange();
            bodyRange.load("text");
            await context.sync();

            const selectedText = String(selection.text || "");
            const requestedScope = String(options && options.scope || "auto");
            const structuralMode = Boolean(options && options.structural === true);
            const targetType = requestedScope === "document"
                ? "document"
                : requestedScope === "selection"
                    ? "selection"
                    : (selectedText.trim() ? "selection" : "document");
            if (structuralMode && targetType !== "document") {
                throw new Error("عمليات إضافة الفقرات وحذفها ونقلها تتطلب معالجة المستند كاملًا. أزل تحديد النص أو اطلب صراحةً تنظيم المستند كله؛ لم يُرسل النص ولم يُعدّل المستند.");
            }
            if (targetType === "selection" && !selectedText.trim()) {
                throw new Error("طلبت معالجة النص المحدد، لكن لا يوجد تحديد نصي نشط في Word.");
            }
            const range = targetType === "selection" ? selection : bodyRange;
            const originalText = String(range.text || "");

            if (!originalText.trim()) {
                throw new Error("لا يوجد نص قابل للمعالجة في التحديد أو المستند المفتوح.");
            }

            if (typeof Office === "undefined" || !Office.context ||
                !Office.context.requirements ||
                !Office.context.requirements.isSetSupported("WordApi", "1.3")) {
                throw new Error("يتطلب التدقيق الآمن WordApi 1.3 على الأقل لضمان شمول الفقرات داخل الجداول وتحديد مواضع التطبيق؛ لم يُرسل النص إلى الذكاء الاصطناعي.");
            }

            let protectedRanges = [];
            let structuralParagraphRecords = [];
            let paragraphItemsForStructure = [];
            let paragraphRecordsForStructure = [];
            const supportsNativeTrackedChanges = typeof Office !== "undefined" &&
                Office.context &&
                Office.context.requirements &&
                Office.context.requirements.isSetSupported("WordApi", "1.6");

            if (targetType === "selection") {
                let detectedChanges = false;
                if (supportsNativeTrackedChanges && typeof range.getTrackedChanges === "function") {
                    const trackedChanges = range.getTrackedChanges();
                    const trackedItems = await loadOfficeCollectionItems(
                        context, trackedChanges, "type,text", "التغييرات المتعقبة في التحديد"
                    );
                    detectedChanges = trackedItems.length > 0;
                } else {
                    if (typeof range.getOoxml !== "function") {
                        throw new Error("يتعذر فحص التغييرات المتعقبة في التحديد بهذا الإصدار من Word؛ لم يُرسل النص إلى الذكاء الاصطناعي.");
                    }
                    const selectionOoxml = range.getOoxml();
                    await context.sync();
                    detectedChanges = DocumentRevisionPreflight.hasTrackedChanges(selectionOoxml.value);
                }

                if (detectedChanges) {
                    throw new Error("يتضمن التحديد تغييرات متعقبة سابقة. اقبلها أو ارفضها في Word قبل تدقيق هذا التحديد؛ لم يُرسل النص إلى الذكاء الاصطناعي.");
                }
            } else {
                const paragraphs = context.document.body.paragraphs;
                const paragraphItems = await loadOfficeCollectionItems(
                    context, paragraphs,
                    structuralMode ? "text,tableNestingLevel" : "text",
                    "فقرات المستند"
                );
                paragraphItemsForStructure = paragraphItems;

                const paragraphRecords = [];
                paragraphRecordsForStructure = paragraphRecords;
                const canUseNativeParagraphTracking = supportsNativeTrackedChanges &&
                    paragraphItems.every(function (paragraph) {
                        return typeof paragraph.getTrackedChanges === "function";
                    });

                if (canUseNativeParagraphTracking) {
                    const trackedCollections = paragraphItems.map(function (paragraph) {
                        return paragraph.getTrackedChanges();
                    });
                    trackedCollections.forEach(function (collection) {
                        collection.load("items");
                    });
                    await context.sync();

                    const trackedItemsByParagraph = trackedCollections.map(function (collection) {
                        return collection.items;
                    });
                    trackedItemsByParagraph.forEach(function (items) {
                        items.forEach(function (item) { item.load("type,text"); });
                    });
                    await context.sync();

                    let structuralOoxmlResults = [];
                    if (structuralMode) {
                        if (!paragraphItems.every(function (paragraph) {
                            return typeof paragraph.getRange === "function" &&
                                typeof paragraph.getRange().getOoxml === "function";
                        })) {
                            throw new Error("يتعذر التقاط بنية OOXML لجميع فقرات المستند؛ لم يُفعّل التحرير البنيوي.");
                        }
                        structuralOoxmlResults = paragraphItems.map(function (paragraph) {
                            return paragraph.getRange().getOoxml();
                        });
                        await context.sync();
                    }

                    paragraphItems.forEach(function (paragraph, index) {
                        paragraphRecords.push({
                            index: index,
                            text: paragraph.text,
                            trackedChangesCount: trackedItemsByParagraph[index].length,
                            tableNestingLevel: structuralMode ? Number(paragraph.tableNestingLevel) || 0 : 0,
                            ooxml: structuralMode ? String(structuralOoxmlResults[index].value || "") : ""
                        });
                    });
                } else {
                    if (!paragraphItems.every(function (paragraph) {
                        return typeof paragraph.getRange === "function" &&
                            typeof paragraph.getRange().getOoxml === "function";
                    })) {
                        throw new Error("يتعذر فحص التغييرات المتعقبة في فقرات المستند بهذا الإصدار من Word؛ أُوقف التدقيق حمايةً للمراجعات السابقة.");
                    }

                    const paragraphResults = paragraphItems.map(function (paragraph) {
                        return paragraph.getRange().getOoxml();
                    });
                    await context.sync();

                    paragraphItems.forEach(function (paragraph, index) {
                        paragraphRecords.push({
                            index: index,
                            text: paragraph.text,
                            tableNestingLevel: structuralMode ? Number(paragraph.tableNestingLevel) || 0 : 0,
                            ooxml: paragraphResults[index].value
                        });
                    });
                }

                protectedRanges = DocumentRevisionPreflight.buildProtectedParagraphRanges(
                    originalText,
                    paragraphRecords
                );
            }

            protectedRanges = buildNoteReferenceRanges(originalText, protectedRanges);
            if (structuralMode) {
                structuralParagraphRecords = buildStructuralParagraphRecords(
                    originalText,
                    paragraphItemsForStructure,
                    paragraphRecordsForStructure,
                    protectedRanges
                );
                structuralParagraphRecords.forEach(function (item) {
                    if (item.paragraph && typeof item.paragraph.track === "function") {
                        item.paragraph.track();
                    }
                });
            }

            // Notes are independent Word stories. Capture their bodies and tracked
            // ranges separately so the body diff can never address note text.
            const notes = [];
            const noteCollections = [];
            const supportsNotes = typeof Office !== "undefined" && Office.context &&
                Office.context.requirements &&
                Office.context.requirements.isSetSupported("WordApi", "1.5");

            if (supportsNotes) {
                const noteCollectionSpecs = [
                    { kind: "footnote", collection: range.footnotes, label: "حاشية سفلية" },
                    { kind: "endnote", collection: range.endnotes, label: "حاشية ختامية" }
                ];

                for (const spec of noteCollectionSpecs) {
                    if (!spec.collection || typeof spec.collection.load !== "function") continue;
                    const collection = spec.collection;
                    if (typeof collection.track === "function") collection.track();
                    noteCollections.push(collection);

                    const items = await loadOfficeCollectionItems(
                        context,
                        collection,
                        "type",
                        spec.label
                    );

                    for (let index = 0; index < items.length; index++) {
                        const item = items[index];
                        const noteRange = item.body.getRange();
                        const reference = item.reference;
                        noteRange.load("text");
                        if (reference && typeof reference.load === "function") {
                            reference.load("text");
                        }
                        if (typeof item.track === "function") item.track();
                        noteRange.track();

                        notes.push({
                            id: spec.kind + "-" + String(index + 1),
                            kind: spec.kind,
                            index: index + 1,
                            label: spec.label + " " + String(index + 1),
                            type: String(item.type || (spec.kind === "footnote" ? "Footnote" : "Endnote")),
                            reference: reference || null,
                            referenceText: "",
                            item: item,
                            range: noteRange,
                            originalText: "",
                            protectedRanges: [],
                            protected: false
                        });
                    }
                }

                await context.sync();

                // Check note stories for pre-existing tracked changes. A note
                // containing them is protected as a whole rather than risking
                // the loss of an unresolved reviewer change.
                const noteOoxmlResults = notes.map(function (note) {
                    return typeof note.range.getOoxml === "function"
                        ? note.range.getOoxml()
                        : null;
                });
                if (noteOoxmlResults.some(Boolean)) await context.sync();

                notes.forEach(function (note, index) {
                    note.originalText = String(note.range.text || "");
                    note.referenceText = note.reference
                        ? String(note.reference.text || "")
                        : "";
                    if (!note.originalText.trim()) {
                        note.protected = true;
                        note.protectionReason = "الحاشية فارغة أو لم يُرجع Word نصها.";
                        note.protectedRanges = [];
                        return;
                    }

                    if (!noteOoxmlResults[index]) {
                        note.protected = true;
                        note.protectionReason = "تعذر فحص بنية الحاشية للتحقق من التغييرات المتعقبة.";
                    } else if (DocumentRevisionPreflight.hasTrackedChanges(noteOoxmlResults[index].value)) {
                        note.protected = true;
                        note.protectionReason = "تتضمن الحاشية تغييرات متعقبة سابقة لم تُحسم بعد.";
                    }

                    if (note.protected) {
                        note.protectedRanges = [{
                            paragraphIndex: 0,
                            start: 0,
                            end: note.originalText.length,
                            text: note.originalText,
                            kind: "protected-note"
                        }];
                    } else {
                        note.protectedRanges = buildNoteReferenceRanges(note.originalText, []);
                    }
                });
            }

            range.track();
            await context.sync();

            result = {
                id: "revision-" + Date.now() + "-" + Math.random().toString(36).slice(2, 8),
                targetType: targetType,
                originalText: originalText,
                protectedParagraphCount: protectedRanges.length,
                notesSupported: supportsNotes,
                notes: notes.map(function (note) {
                    return {
                        id: note.id,
                        kind: note.kind,
                        index: note.index,
                        label: note.label,
                        referenceText: note.referenceText,
                        originalText: note.originalText,
                        protected: note.protected,
                        protectionReason: note.protectionReason || ""
                    };
                }),
                paragraphs: structuralMode ? structuralParagraphRecords.map(function (item) {
                    return {
                        id: item.id,
                        index: item.index,
                        text: item.text,
                        locked: item.locked,
                        lockReason: item.lockReason,
                        textLocked: item.textLocked,
                        textLockReason: item.textLockReason,
                        deleteLocked: item.deleteLocked,
                        deleteLockReason: item.deleteLockReason
                    };
                }) : []
            };
            pendingTarget = {
                id: result.id,
                targetType: result.targetType,
                range: range,
                originalText: originalText,
                protectedRanges: protectedRanges,
                notes: notes,
                noteCollections: noteCollections,
                structural: structuralMode,
                paragraphs: structuralParagraphRecords,
                requestCursor: 0,
                lastMaskedChunk: null,
                lastRevisionMetadata: null
            };
        });

        return result;
    }

    async function loadOfficeCollectionItems(context, collection, itemProperties, label) {
        if (!collection || typeof collection.load !== "function") {
            throw new Error("تعذر الوصول إلى مجموعة " + label + " من Word.");
        }

        try {
            // A collection can be produced by a proxy object retained from
            // an earlier Word.run. Always synchronize the RequestContext
            // which owns the collection, not a merely current/new context.
            const requestContext = collection.context || context;
            if (requestContext !== context) {
                throw new Error("مجموعة Word مرتبطة بسياق طلب مختلف عن سياق التنفيذ.");
            }

            // Load the collection's items separately before touching .items.
            collection.load("items");
            await requestContext.sync();
            const items = collection.items;

            if (!Array.isArray(items)) {
                throw new Error("لم يُرجع Word قائمة عناصر صالحة.");
            }

            if (itemProperties && items.length) {
                items.forEach(function (item) {
                    item.load(itemProperties);
                });
                await requestContext.sync();
            }
            return items;
        } catch (error) {
            const failure = new Error(
                "تعذر تحميل عناصر " + label + " من Word قبل قراءتها. " +
                String(error && error.message || error)
            );
            failure.code = "REVISION_OFFICE_COLLECTION_LOAD";
            failure.cause = error;
            throw failure;
        }
    }

    async function resolveTarget(context, revision) {
        const body = context.document.body;
        if (revision.targetPartId) {
            if (pendingTarget && pendingTarget.id === revision.id && Array.isArray(pendingTarget.notes)) {
                const note = pendingTarget.notes.find(function (item) {
                    return item.id === revision.targetPartId;
                });
                if (!note || !note.range) {
                    throw new Error("انتهت صلاحية نطاق الحاشية؛ أعد التقاط المستند قبل التطبيق.");
                }
                return note.range;
            }
            throw new Error("تعذر استعادة نطاق الحاشية المرتبط بالمعاينة؛ أعد المراجعة على المستند الحالي.");
        }

        if (revision.targetType === "document") {
            return body.getRange();
        }

        if (pendingTarget && pendingTarget.id === revision.id && pendingTarget.range) {
            // This callback is run with pendingTarget.range.context, so the
            // tracked Range already belongs to this RequestContext.
            return pendingTarget.range;
        }

        if (revision.requireTrackedTarget) {
            throw new Error("انتهت صلاحية نطاق التعديل. أعد قراءة التحديد قبل المعاينة.");
        }
        const matches = body.search(String(revision.originalText || ""), {
            matchCase: true,
            matchWholeWord: false
        });
        const matchItems = await loadOfficeCollectionItems(
            context, matches, "text", "نتائج البحث عن النص المحدد"
        );

        const exactMatches = matchItems.filter(function (match) {
            return String(match.text || "") === String(revision.originalText || "");
        });
        if (exactMatches.length !== 1) {
            throw new Error("تعذر تحديد موضع النص الأصلي بصورة فريدة. أعد تحديد النص في Word ثم أرسل طلب المعالجة من جديد.");
        }

        return exactMatches[0];
    }

    async function applyStructure(revision) {
        if (!revision || !revision.id || revision.targetType !== "document" ||
            !Array.isArray(revision.paragraphs) || !Array.isArray(revision.deletedParagraphIds)) {
            throw new Error("خطة تنظيم المستند غير مكتملة؛ لم يُجر أي تعديل.");
        }
        if (typeof Word === "undefined" || !Word.run ||
            !Office.context.requirements.isSetSupported("WordApi", "1.3")) {
            throw new Error("يتطلب تنظيم الفقرات WordApi 1.3 على الأقل؛ لم يُعدّل المستند.");
        }
        if (!pendingTarget || pendingTarget.id !== revision.id ||
            pendingTarget.structural !== true || !Array.isArray(pendingTarget.paragraphs)) {
            throw new Error("انتهت صلاحية معاينة تنظيم المستند. أعد إرسال التعليمات على المستند الحالي.");
        }

        const sourceParagraphs = pendingTarget.paragraphs;
        const sourceById = new Map(sourceParagraphs.map(function (item) {
            return [item.id, item];
        }));
        const deletedIds = revision.deletedParagraphIds.map(function (id) { return String(id || ""); });
        if (new Set(deletedIds).size !== deletedIds.length) {
            throw new Error("تكررت فقرة في قائمة الحذف؛ أُوقف التطبيق.");
        }
        deletedIds.forEach(function (id) {
            const source = sourceById.get(id);
            if (!source) throw new Error("تتضمن خطة التطبيق فقرة غير موجودة: " + id);
            if (source.locked || source.deleteLocked) {
                throw new Error("لا يمكن حذف الفقرة المحمية " + id + "؛ يجب الحفاظ على الفقرة ومحتواها.");
            }
        });

        const finalParagraphs = revision.paragraphs.map(function (item) {
            if (item && item.paragraphId) {
                const source = sourceById.get(String(item.paragraphId));
                if (!source || deletedIds.includes(source.id)) {
                    throw new Error("تغيرت هوية إحدى الفقرات في خطة التطبيق؛ أُوقف التنفيذ.");
                }
                const text = typeof item.text === "string" ? item.text : source.text;
                if ((source.locked || source.textLocked) && text !== source.text) {
                    throw new Error("لا يمكن تعديل نص الفقرة المحمية " + source.id + "؛ يجب الحفاظ على محتواها الأصلي.");
                }
                if (typeof text !== "string" || /[\r\n\u0002]/.test(text) ||
                    /\[\[WB_KEEP_/i.test(text)) {
                    throw new Error("نص الفقرة المعدلة غير صالح؛ أُوقف التطبيق.");
                }
                return { paragraphId: source.id, text: text, isNew: false };
            }
            if (!item || !item.newParagraphId || typeof item.text !== "string" ||
                !String(item.text).trim() || /[\r\n\u0002]/.test(item.text) ||
                /\[\[WB_KEEP_/i.test(item.text)) {
                throw new Error("تتضمن خطة التطبيق فقرة جديدة غير صالحة.");
            }
            return {
                newParagraphId: String(item.newParagraphId),
                text: String(item.text),
                isNew: true
            };
        });
        if (!finalParagraphs.length) {
            throw new Error("لا يمكن أن يصبح المستند خاليًا من الفقرات.");
        }

        const sourceIds = sourceParagraphs.map(function (item) { return item.id; });
        const finalIds = finalParagraphs.filter(function (item) {
            return !item.isNew;
        }).map(function (item) { return item.paragraphId; });
        if (new Set(finalIds).size !== finalIds.length ||
            new Set(finalParagraphs.filter(function (item) { return item.isNew; })
                .map(function (item) { return item.newParagraphId; })).size !==
                finalParagraphs.filter(function (item) { return item.isNew; }).length) {
            throw new Error("تكررت هوية فقرة في الترتيب النهائي؛ أُوقف التطبيق.");
        }
        sourceIds.forEach(function (id) {
            const exists = finalIds.includes(id);
            const deleted = deletedIds.includes(id);
            if (exists === deleted) {
                throw new Error("لم تحدد الخطة مصير الفقرة " + id + " على نحو وحيد.");
            }
        });

        sourceParagraphs.forEach(function (locked, index) {
            if (!locked.locked) return;
            const finalIndex = finalParagraphs.findIndex(function (item) {
                return item.paragraphId === locked.id;
            });
            if (finalIndex < 0) throw new Error("لا يمكن حذف الفقرة المحمية " + locked.id + ".");
            const originalBefore = sourceParagraphs.slice(0, index)
                .filter(function (item) { return !deletedIds.includes(item.id); })
                .map(function (item) { return item.id; }).sort();
            const finalBefore = finalParagraphs.slice(0, finalIndex)
                .filter(function (item) { return !item.isNew; })
                .map(function (item) { return item.paragraphId; }).sort();
            if (JSON.stringify(originalBefore) !== JSON.stringify(finalBefore)) {
                throw new Error("تحاول الخطة نقل محتوى عبر الفقرة المحمية " + locked.id + "؛ أُوقف التطبيق.");
            }
        });

        const rewrittenIds = finalParagraphs.filter(function (item) {
            return !item.isNew && item.text !== sourceById.get(item.paragraphId).text;
        }).map(function (item) { return item.paragraphId; });
        const rewrittenSet = new Set(rewrittenIds);
        const retainedSourceIds = sourceIds.filter(function (id) {
            return !deletedIds.includes(id) && !rewrittenSet.has(id);
        });
        const stableIds = longestCommonSubsequence(retainedSourceIds, finalIds.filter(function (id) {
            return !rewrittenSet.has(id);
        }));
        const stableSet = new Set(stableIds);
        const movedIds = finalIds.filter(function (id) {
            return !stableSet.has(id) && !rewrittenSet.has(id);
        });
        const insertedCount = finalParagraphs.filter(function (item) { return item.isNew; }).length;
        const changed = deletedIds.length > 0 || movedIds.length > 0 ||
            rewrittenIds.length > 0 || insertedCount > 0;
        if (!changed) {
            return { applied: false, unchanged: true, changedParts: 0 };
        }

        const gapPlan = [];
        let plannedGap = [];
        finalParagraphs.forEach(function (item) {
            if (!item.isNew && stableSet.has(item.paragraphId)) {
                if (plannedGap.length) {
                    gapPlan.push({
                        items: plannedGap,
                        anchorId: item.paragraphId,
                        location: "Before"
                    });
                    plannedGap = [];
                }
            } else {
                plannedGap.push(item);
            }
        });
        if (plannedGap.length) {
            gapPlan.push({
                items: plannedGap,
                anchorId: stableIds.length
                    ? stableIds[stableIds.length - 1]
                    : sourceParagraphs[0].id,
                location: stableIds.length ? "After" : "Before"
            });
        }

        const trackedTarget = pendingTarget.range;
        let mutationStarted = false;
        let appliedCount = 0;

        const applyBatch = async function (context) {
            const range = await resolveTarget(context, revision);
            range.load("text");
            await context.sync();
            if (String(range.text || "") !== String(revision.originalText || "")) {
                throw new Error("تغير نص المستند بعد إعداد المعاينة؛ أُوقف التطبيق. أعد التقاط المستند ومراجعته.");
            }

            const liveItems = await loadOfficeCollectionItems(
                context,
                range.paragraphs,
                "text,tableNestingLevel",
                "فقرات المستند قبل التنظيم"
            );
            if (liveItems.length !== sourceParagraphs.length) {
                throw new Error("تغير عدد فقرات المستند بعد إعداد المعاينة؛ أُوقف التطبيق.");
            }
            if (!liveItems.every(function (paragraph) {
                return typeof paragraph.getRange === "function" &&
                    typeof paragraph.getRange().getOoxml === "function";
            })) {
                throw new Error("تعذر فحص تنسيق جميع فقرات المستند قبل التنظيم؛ لم يُعدّل المستند.");
            }
            const liveOoxml = liveItems.map(function (paragraph) {
                return paragraph.getRange().getOoxml();
            });
            await context.sync();

            liveItems.forEach(function (paragraph, index) {
                const captured = sourceParagraphs[index];
                const liveText = stripWordParagraphTerminator(paragraph.text);
                const liveXml = DocumentRevisionPreflight.extractParagraphXml(liveOoxml[index].value);
                if (liveText !== captured.text ||
                    (Number(paragraph.tableNestingLevel) || 0) !== captured.tableNestingLevel ||
                    liveXml.length !== 1 || liveXml[0] !== captured.paragraphXml) {
                    throw new Error("تغير محتوى الفقرة أو تنسيقها منذ التقاط المستند؛ أُوقف التطبيق حمايةً للتنسيق والمراجع.");
                }
            });

            if (revision.preflightOnly) {
                if (deletedIds.concat(movedIds, rewrittenIds).some(function (id) {
                    const item = sourceById.get(id);
                    return !item || typeof item.paragraph.delete !== "function";
                })) {
                    throw new Error("لا يدعم Word حذف إحدى الفقرات المستهدفة بأمان.");
                }
                for (const gap of gapPlan) {
                    const anchor = sourceById.get(gap.anchorId);
                    if (!anchor || !anchor.paragraph) {
                        throw new Error("تعذر تثبيت إحدى مراسي مواضع الفقرات قبل التطبيق.");
                    }
                    for (const item of gap.items) {
                        if (item.isNew) {
                            if (typeof anchor.paragraph.insertParagraph !== "function") {
                                throw new Error("لا يدعم Word إدراج إحدى الفقرات الجديدة في موضعها المطلوب.");
                            }
                        } else {
                            if (!sourceById.get(item.paragraphId) ||
                                !sourceById.get(item.paragraphId).ooxml ||
                                typeof anchor.paragraph.getRange !== "function" ||
                                typeof anchor.paragraph.getRange().insertOoxml !== "function" ||
                                (rewrittenSet.has(item.paragraphId) &&
                                    typeof anchor.paragraph.getRange().insertText !== "function")) {
                                throw new Error("لا يدعم Word نقل إحدى الفقرات مع الحفاظ على تنسيقها.");
                            }
                        }
                    }
                }
                return {
                    preflight: true,
                    unchanged: false,
                    changedParts: deletedIds.length + (movedIds.length + rewrittenIds.length) * 2 + insertedCount
                };
            }

            const insertedObjects = [];
            gapPlan.forEach(function (gap) {
                const anchor = sourceById.get(gap.anchorId);
                if (!anchor || !anchor.paragraph) {
                    throw new Error("تعذر تثبيت مرساة موضع الفقرات قبل إدراجها.");
                }
                const insertionItems = gap.location === "Before"
                    ? gap.items
                    : gap.items.slice().reverse();
                for (let index = 0; index < insertionItems.length; index++) {
                    const item = insertionItems[index];
                    let inserted;
                    if (item.isNew) {
                        inserted = anchor.paragraph.insertParagraph(item.text, gap.location);
                    } else {
                        const source = sourceById.get(item.paragraphId);
                        if (!source || !source.ooxml || !source.paragraphXml) {
                            throw new Error("تعذر استعادة تنسيق الفقرة المنقولة؛ أُوقف التطبيق.");
                        }
                        inserted = anchor.paragraph.getRange().insertOoxml(source.ooxml, gap.location);
                        if (rewrittenSet.has(item.paragraphId)) {
                            if (!inserted || typeof inserted.insertText !== "function") {
                                throw new Error("لا يدعم Word استبدال نص الفقرة المنقولة مع الحفاظ على بنيتها؛ لم يُحذف النص الأصلي.");
                            }
                        }
                    }
                    const verifiedInsertion = rewrittenSet.has(item.paragraphId)
                        ? inserted.insertText(item.text, "Replace")
                        : inserted;
                    verifiedInsertion.load("text");
                    insertedObjects.push({ object: verifiedInsertion, expectedText: item.text });
                }
            });

            try {
                // Once Office commands have been queued, a failed sync may still
                // leave a partial result. Mark the operation conservatively until
                // inserted paragraphs are verified or explicitly rolled back.
                mutationStarted = insertedObjects.length > 0;
                await context.sync();
                const invalidInsertion = insertedObjects.find(function (item) {
                    return stripWordParagraphTerminator(item.object.text) !== item.expectedText;
                });
                if (invalidInsertion) {
                    insertedObjects.forEach(function (item) {
                        if (item.object && typeof item.object.delete === "function") item.object.delete();
                    });
                    await context.sync();
                    mutationStarted = false;
                    throw new Error("لم يطابق أحد العناصر المدرجة نص المعاينة؛ أزيلت الإضافات وأُبقيت الفقرات الأصلية دون حذف.");
                }
            } catch (error) {
                if (mutationStarted) {
                    error.partialApply = true;
                    error.changedParts = insertedObjects.length;
                }
                throw error;
            }

            try {
                deletedIds.concat(movedIds, rewrittenIds).forEach(function (id) {
                    sourceById.get(id).paragraph.delete();
                });
                if (deletedIds.length || movedIds.length) {
                    mutationStarted = true;
                    await context.sync();
                }

                const updatedItems = await loadOfficeCollectionItems(
                    context,
                    context.document.body.paragraphs,
                    "text",
                    "فقرات المستند بعد التنظيم"
                );
                const expectedTexts = finalParagraphs.map(function (item) { return item.text; });
                const actualTexts = updatedItems.map(function (paragraph) {
                    return stripWordParagraphTerminator(paragraph.text);
                });
                if (actualTexts.length !== expectedTexts.length ||
                    actualTexts.some(function (text, index) { return text !== expectedTexts[index]; })) {
                    throw new Error("لم تتطابق بنية Word بعد التطبيق مع المعاينة؛ أوقف النظام أي متابعة تلقائية.");
                }
                appliedCount = deletedIds.length + (movedIds.length + rewrittenIds.length) * 2 + insertedCount;
            } catch (error) {
                if (mutationStarted) {
                    error.partialApply = true;
                    error.changedParts = appliedCount || deletedIds.length + (movedIds.length + rewrittenIds.length) * 2 + insertedCount;
                }
                throw error;
            }
        };

        try {
            await Word.run(trackedTarget, applyBatch);
            return {
                applied: true,
                unchanged: false,
                changedParts: appliedCount,
                insertedParagraphs: insertedCount,
                deletedParagraphs: deletedIds.length,
                movedParagraphs: movedIds.length,
                rewrittenParagraphs: rewrittenIds.length
            };
        } catch (error) {
            if (error && error.partialApply === true) throw error;
            throw error;
        }
    }

    async function apply(revision) {
        if (revision && revision.mode === "structure") {
            return applyStructure(revision);
        }
        if (!revision || !revision.originalText || !revision.text) {
            throw new Error("بيانات التعديل غير مكتملة.");
        }
        if (!Office.context.requirements.isSetSupported("WordApi", "1.3")) {
            throw new Error("إصدار Word الحالي لا يدعم تحديد مواضع التغييرات بدقة؛ لم يُعدّل المستند.");
        }

        const originalText = String(revision.originalText);
        if (!hasSameLineBreakCount(originalText, revision.text)) {
            throw new Error("غيّرت المعالجة عدد فواصل الفقرات؛ أُلغي التطبيق للمحافظة على بنية المستند. أعد المحاولة مع طلب المحافظة على الفقرات.");
        }
        const safeRevisedText = normalizeLineBreaks(originalText, revision.text);
        let operations;

        // Use direct paragraph offsets only for full-document corrections.
        // Selected-text corrections retain their established diff-based path.
        if (revision.targetType === "document" &&
            revision.mode === "correction" &&
            Array.isArray(revision.edits)) {
            const directEdits = revision.edits.map(function (edit) {
                return {
                    start: Number(edit && edit.start),
                    original: String(edit && edit.original || ""),
                    replacement: String(edit && edit.replacement || "")
                };
            }).sort(function (a, b) { return a.start - b.start; });

            for (let index = 0; index < directEdits.length; index++) {
                const edit = directEdits[index];
                if (!Number.isInteger(edit.start) || edit.start < 0 ||
                    !edit.original || /[\r\n]/.test(edit.original + edit.replacement) ||
                    originalText.slice(edit.start, edit.start + edit.original.length) !== edit.original) {
                    throw new Error("تغير موضع أحد التصحيحات المعتمدة أو لم يعد يطابق النص الأصلي؛ أُلغي التطبيق حمايةً للمستند.");
                }
                if (index > 0 &&
                    directEdits[index - 1].start + directEdits[index - 1].original.length > edit.start) {
                    throw new Error("تتداخل مواضع التصحيحات المعتمدة؛ أُلغي التطبيق لتجنب تغيير النص مرتين.");
                }
            }

            let verifiedText = originalText;
            directEdits.slice().reverse().forEach(function (edit) {
                verifiedText = verifiedText.slice(0, edit.start) + edit.replacement +
                    verifiedText.slice(edit.start + edit.original.length);
            });
            if (verifiedText !== safeRevisedText) {
                throw new Error("قائمة التصحيحات الموضعية لا تفسر النص الناتج بالكامل؛ أُلغي التطبيق لمنع اختلاف المعاينة عن المستند.");
            }

            operations = directEdits.map(function (edit) {
                return {
                    start: edit.start,
                    length: edit.original.length,
                    replacement: edit.replacement
                };
            });
        } else {
            operations = diffTextPreservingParagraphs(originalText, safeRevisedText);
        }

        const sourceNoteCount = (originalText.match(/\u0002/g) || []).length;
        const revisedNoteCount = (safeRevisedText.match(/\u0002/g) || []).length;
        if (sourceNoteCount !== revisedNoteCount) {
            throw new Error("تغير عدد علامات إحالات الحواشي؛ أُلغي التطبيق حمايةً للحواشي ومراجعها.");
        }
        operations.forEach(function (operation) {
            const oldSpan = originalText.slice(operation.start, operation.start + operation.length);
            if (oldSpan.includes("\u0002") || String(operation.replacement || "").includes("\u0002")) {
                throw new Error("حاولت إحدى عمليات التطبيق استبدال علامة حاشية؛ أُلغي التطبيق حمايةً للإحالة.");
            }
        });

        if (!operations.length) return { applied: false, unchanged: true, changedParts: 0 };

        let appliedCount = 0;
        let preflightCompleted = false;

        const trackedTarget = pendingTarget && pendingTarget.id === revision.id
            ? (revision.targetPartId
                ? (pendingTarget.notes || []).find(function (note) {
                    return note.id === revision.targetPartId;
                })?.range || null
                : pendingTarget.range)
            : null;

        const applyBatch = async function (context) {
            const range = await resolveTarget(context, revision);
            range.load("text");
            await context.sync();

            if (String(range.text || "") !== originalText) {
                throw new Error("تغير النص الأصلي في Word بعد إرساله للمعالجة؛ أُلغي التطبيق حمايةً للمستند. أعد المعالجة على النص الحالي.");
            }

            if (revision.targetPartId) {
                if (typeof range.getOoxml !== "function") {
                    throw new Error("تعذر إعادة فحص التغييرات المتعقبة في الحاشية قبل التطبيق؛ أُلغي التعديل حمايةً لمراجعات Word.");
                }
                const currentNoteOoxml = range.getOoxml();
                await context.sync();
                if (DocumentRevisionPreflight.hasTrackedChanges(currentNoteOoxml.value)) {
                    throw new Error("ظهرت تغييرات متعقبة جديدة في الحاشية بعد التقاطها؛ أُلغي التطبيق حتى تُحسم تلك التغييرات في Word.");
                }
            }

            let paragraphTargets = [];
            if (revision.targetType === "document" && range.paragraphs) {
                const paragraphCollection = range.paragraphs;
                const paragraphItems = await loadOfficeCollectionItems(
                    context, paragraphCollection, "text", "فقرات نطاق التطبيق"
                );

                try {
                    const mappings = DocumentRevisionPreflight.mapParagraphRanges(
                        originalText,
                        paragraphItems.map(function (paragraph) {
                            return paragraph.text;
                        })
                    );
                    paragraphTargets = mappings.map(function (mapping) {
                        return {
                            paragraphIndex: mapping.paragraphIndex,
                            start: mapping.start,
                            end: mapping.end,
                            text: mapping.text,
                            paragraph: paragraphItems[mapping.paragraphIndex]
                        };
                    }).filter(function (mapping) {
                        return !!mapping.paragraph;
                    });
                } catch (error) {
                    if (revision.mode === "correction") {
                        throw new Error(
                            "تعذر ربط مواضع التصحيحات بفقرات Word بدقة؛ أُلغي التطبيق لحماية النص. " +
                            String(error && error.message || error)
                        );
                    }
                    paragraphTargets = [];
                }
            }

            // Split the tracked selection itself: a paragraph collection may include
            // text outside a partial first or last paragraph. Verify every segment.
            if (revision.requireTrackedTarget && revision.targetType === "selection" &&
                /[\r\n]/.test(originalText) && typeof range.split === "function") {
                let pieces = [];
                try {
                    pieces = await loadOfficeCollectionItems(context,
                        range.split(["\r", "\n"], false, true, false), "text", "مقاطع التحديد");
                } catch (error) {
                    if (error.code !== "InvalidArgument" && error.message !== "InvalidArgument") throw error;
                    // Search within the original tracked selection instead; all matches remain verified.
                }
                const lines = Array.from(originalText.matchAll(/[^\r\n]+/g));
                const spans = pieces.filter(piece => piece.text.length > 0);
                if (lines.length === spans.length && lines.every((line,i) => line[0] === spans[i].text)) {
                    paragraphTargets = lines.map((line,i) => ({
                        paragraphIndex:i, start:line.index, end:line.index+line[0].length,
                        text:line[0], paragraph:spans[i], verified:true
                    }));
                }
            }

            function findParagraphTarget(start, length) {
                const mapping = DocumentRevisionPreflight.findParagraphRange(
                    paragraphTargets,
                    start,
                    length
                );
                return mapping || null;
            }

            // Word search is not a dependable locator for every edit span:
            // long spans can exceed search limits, and whitespace-only spans
            // may return no ranges. Fall back to short, verifiable anchors
            // around the edit, then expand only between their boundary points.
            // Pure insertions often point at punctuation, whitespace, or a
            // boundary that Word.search cannot return as a range. Search a
            // short exact context ending at / starting at the insertion point
            // instead, then insert at that context's edge.
            function buildInsertionSearchCandidates(searchRange, sourceText, offset) {
                const source = String(sourceText || "");
                const position = Number(offset);
                const previousBreak = Math.max(
                    source.lastIndexOf("\r", Math.max(0, position - 1)),
                    source.lastIndexOf("\n", Math.max(0, position - 1))
                );
                const lineStart = previousBreak + 1;
                const nextCr = source.indexOf("\r", position);
                const nextLf = source.indexOf("\n", position);
                let lineEnd = source.length;
                if (nextCr >= 0) lineEnd = Math.min(lineEnd, nextCr);
                if (nextLf >= 0) lineEnd = Math.min(lineEnd, nextLf);
                const previousNote = source.lastIndexOf("\u0002", Math.max(0, position - 1));
                const nextNote = source.indexOf("\u0002", position);
                const safePrefixStart = previousNote >= lineStart ? previousNote + 1 : lineStart;
                if (nextNote >= 0) lineEnd = Math.min(lineEnd, nextNote);
                if (!Number.isInteger(position) || position < lineStart || position > lineEnd) {
                    throw new Error("موضع الإضافة خارج الفقرة المصدرية.");
                }

                const candidates = [];
                const seen = new Set();

                function add(text, start, location) {
                    if (!text || !text.trim() || text.length > 200 || /[\x00-\x1f]/.test(text)) return;
                    const key = location + "|" + start + "|" + text;
                    if (seen.has(key)) return;
                    seen.add(key);
                    const search = searchRange.search(text, {
                        matchCase: true,
                        matchWholeWord: false
                    });
                    search.load("items");
                    candidates.push({
                        text: text,
                        start: start,
                        location: location,
                        search: search
                    });
                }

                // Prefer a single adjacent word range. It is less likely to
                // overlap a second edit later in the same paragraph than a
                // long context range, and it pins the insertion at its exact
                // boundary.
                const tokens = tokenize(source);
                const previous = tokens.slice().reverse().find(function (token) {
                    return token.end === position && !/^\s+$/.test(token.value);
                });
                const next = tokens.find(function (token) {
                    return token.start === position && !/^\s+$/.test(token.value);
                });
                const isWord = function (token) {
                    return !!token && /[\p{L}\p{N}\p{M}_]/u.test(token.value);
                };

                if (isWord(previous)) add(previous.value, previous.start, "After");
                if (isWord(next)) add(next.value, next.start, "Before");
                if (previous && !isWord(previous)) add(previous.value, previous.start, "After");
                if (next && !isWord(next)) add(next.value, next.start, "Before");

                // If the immediate word is not searchable or is ambiguous,
                // progressively widen the exact context. Keep these after
                // edge-token candidates to minimize overlap with other edits.
                const lengths = [12, 24, 48, 80];
                lengths.forEach(function (length) {
                    const prefixStart = Math.max(safePrefixStart, position - length);
                    if (prefixStart < position) {
                        add(source.slice(prefixStart, position), prefixStart, "After");
                    }
                    const suffixEnd = Math.min(lineEnd, position + length);
                    if (position < suffixEnd) {
                        add(source.slice(position, suffixEnd), position, "Before");
                    }
                });

                return candidates;
            }

            function prepareContextFallback(item, expectedText, expectedStart) {
                const source = String(item.searchSourceText || originalText);
                const expectedEnd = expectedStart + expectedText.length;
                const searchRange = item.searchRange;
                if (!searchRange || expectedStart < 0 || expectedEnd > source.length) {
                    throw new Error("نطاق البحث السياقي غير صالح.");
                }

                const previousBreak = Math.max(
                    source.lastIndexOf("\r", Math.max(0, expectedStart - 1)),
                    source.lastIndexOf("\n", Math.max(0, expectedStart - 1))
                );
                const lineStart = previousBreak + 1;
                const nextCr = source.indexOf("\r", expectedEnd);
                const nextLf = source.indexOf("\n", expectedEnd);
                let lineEnd = source.length;
                if (nextCr >= 0) lineEnd = Math.min(lineEnd, nextCr);
                if (nextLf >= 0) lineEnd = Math.min(lineEnd, nextLf);
                if (expectedStart < lineStart || expectedEnd > lineEnd) {
                    throw new Error("يمتد موضع التعديل خارج فقرة واحدة.");
                }

                const lineTokens = tokenize(source.slice(lineStart, lineEnd)).map(function (token) {
                    return {
                        value: token.value,
                        start: lineStart + token.start,
                        end: lineStart + token.end
                    };
                });
                const nonWhitespace = lineTokens.filter(function (token) {
                    return !/^\s+$/.test(token.value);
                });
                const wordTokens = nonWhitespace.filter(function (token) {
                    return /[\p{L}\p{N}\p{M}_]/u.test(token.value);
                });
                const anchors = wordTokens.length ? wordTokens : nonWhitespace;
                const before = anchors.filter(function (token) {
                    return token.end <= expectedStart;
                }).pop() || null;
                const after = anchors.find(function (token) {
                    return token.start >= expectedEnd;
                }) || null;
                const inside = anchors.filter(function (token) {
                    return token.start >= expectedStart && token.end <= expectedEnd;
                });
                const firstInside = inside[0] || null;
                const lastInside = inside.length ? inside[inside.length - 1] : null;
                const anchorSpecs = [];

                function addAnchor(token, side) {
                    if (!token) return null;
                    const characters = Array.from(token.value);
                    const query = characters.length > 100
                        ? (side === "end" ? characters.slice(-100).join("") : characters.slice(0, 100).join(""))
                        : token.value;
                    const queryStart = token.start + (side === "end" ? token.value.length - query.length : 0);
                    const existing = anchorSpecs.find(function (spec) {
                        return spec.query === query && spec.expectedStart === queryStart;
                    });
                    if (existing) return existing;

                    const collection = searchRange.search(query, {
                        matchCase: true,
                        matchWholeWord: false
                    });
                    collection.load("items");
                    const spec = {
                        query: query,
                        expectedStart: queryStart,
                        collection: collection
                    };
                    anchorSpecs.push(spec);
                    return spec;
                }

                const beforeSpec = addAnchor(before, "end");
                const afterSpec = addAnchor(after, "start");
                const needsFirstInside = !before &&
                    !(expectedStart === 0 && lineStart === 0);
                const needsLastInside = !after &&
                    !(expectedEnd === lineEnd && lineEnd === source.length);
                const firstInsideSpec = needsFirstInside && firstInside
                    ? addAnchor(firstInside, "start")
                    : null;
                const lastInsideSpec = needsLastInside && lastInside
                    ? addAnchor(lastInside, "end")
                    : null;

                let startBoundary;
                let sourceStart;
                if (beforeSpec) {
                    startBoundary = { type: "match-end", spec: beforeSpec };
                    sourceStart = before.end;
                } else if (expectedStart === 0 && lineStart === 0) {
                    startBoundary = { type: "range-start" };
                    sourceStart = 0;
                } else if (firstInsideSpec && firstInside.start === expectedStart) {
                    startBoundary = { type: "match-start", spec: firstInsideSpec };
                    sourceStart = expectedStart;
                } else {
                    throw new Error("تعذر تثبيت بداية مقطع التعديل بسياق فريد.");
                }

                let endBoundary;
                let sourceEnd;
                if (afterSpec) {
                    endBoundary = { type: "match-start", spec: afterSpec };
                    sourceEnd = after.start;
                } else if (expectedEnd === lineEnd && lineEnd === source.length) {
                    endBoundary = { type: "range-end" };
                    sourceEnd = source.length;
                } else if (lastInsideSpec && lastInside.end === expectedEnd) {
                    endBoundary = { type: "match-end", spec: lastInsideSpec };
                    sourceEnd = expectedEnd;
                } else {
                    throw new Error("تعذر تثبيت نهاية مقطع التعديل بسياق فريد.");
                }

                if (sourceStart > expectedStart || sourceEnd < expectedEnd || sourceEnd < sourceStart) {
                    throw new Error("لا يحيط السياق بموضع التعديل المتوقع.");
                }

                return {
                    item: item,
                    source: source,
                    expectedText: expectedText,
                    expectedStart: expectedStart,
                    expectedEnd: expectedEnd,
                    sourceStart: sourceStart,
                    sourceEnd: sourceEnd,
                    searchRange: searchRange,
                    startBoundary: startBoundary,
                    endBoundary: endBoundary,
                    anchorSpecs: anchorSpecs
                };
            }

            const prepared = [];
            for (const operation of operations) {
                if (operation.length > 0) {
                    const oldText = originalText.slice(operation.start, operation.start + operation.length);
                    if (/[\r\n]/.test(oldText)) {
                        throw new Error("تتضمن النتيجة تغييرًا في فواصل الفقرات؛ أُلغي التطبيق حتى لا تتغير بنية المستند.");
                    }
                    // A verified captured range already identifies an entire-range replacement.
                    // Do not ask Word.search to rediscover that same range.
                    if (operation.start === 0 && operation.length === originalText.length &&
                        revision.targetType === "selection") {
                        prepared.push({ operation: operation, kind: "verified-selection" });
                        continue;
                    }
                    const paragraphTarget = findParagraphTarget(operation.start, operation.length);
                    if (revision.targetType === "document" && revision.mode === "correction" && !paragraphTarget) {
                        throw new Error("تعذر تعيين التصحيح إلى فقرة واحدة في المستند؛ أُلغي التطبيق دون إجراء تغيير.");
                    }
                    const searchRange = paragraphTarget ? paragraphTarget.paragraph : range;
                    if (paragraphTarget?.verified && operation.start === paragraphTarget.start &&
                        oldText === paragraphTarget.text) {
                        prepared.push({operation,kind:"verified-selection",segment:searchRange});
                        continue;
                    }
                    // Keep direct Word searches well below the documented
                    // 255-character Body.search ceiling. Longer spans use
                    // short anchors and are verified after range expansion.
                    const search = oldText.length <= 200 && !/[\x00-\x1f]/.test(oldText) && oldText.trim()
                        ? searchRange.search(oldText, { matchCase: true, matchWholeWord: false })
                        : null;
                    if (search) search.load("items");
                    prepared.push({
                        operation: operation,
                        search: search,
                        searchRange: searchRange,
                        kind: "replace",
                        searchSourceText: paragraphTarget ? paragraphTarget.text : originalText,
                        searchExpectedStart: paragraphTarget ? operation.start - paragraphTarget.start : operation.start
                    });
                } else {
                    const tokens = tokenize(originalText);
                    const nextToken = tokens.find(function (token) { return token.start === operation.start; });
                    const previousToken = tokens.slice().reverse().find(function (token) { return token.end === operation.start; });
                    const anchor = nextToken && !/^\s+$/.test(nextToken.value)
                        ? { token: nextToken, location: "Before" }
                        : previousToken && !/^\s+$/.test(previousToken.value)
                            ? { token: previousToken, location: "After" }
                            : null;

                    if (operation.start === 0) {
                        prepared.push({ operation: operation, kind: "boundary-start" });
                    } else if (operation.start === originalText.length) {
                        prepared.push({ operation: operation, kind: "boundary-end" });
                    } else if (anchor) {
                        const paragraphTarget = findParagraphTarget(
                            anchor.token.start,
                            anchor.token.value.length
                        );
                        const searchRange = paragraphTarget ? paragraphTarget.paragraph : range;
                        const searchSourceText = paragraphTarget ? paragraphTarget.text : originalText;
                        const searchExpectedStart = paragraphTarget
                            ? anchor.token.start - paragraphTarget.start
                            : anchor.token.start;
                        const insertionOffset = paragraphTarget
                            ? operation.start - paragraphTarget.start
                            : operation.start;
                        const candidates = buildInsertionSearchCandidates(
                            searchRange,
                            searchSourceText,
                            insertionOffset
                        );
                        if (!candidates.length) {
                            throw new Error("تعذر إنشاء علامات سياقية لتحديد موضع الإضافة بأمان.");
                        }
                        prepared.push({
                            operation: operation,
                            searchCandidates: candidates,
                            searchRange: searchRange,
                            kind: "insert",
                            anchor: anchor,
                            searchSourceText: searchSourceText,
                            searchExpectedStart: searchExpectedStart
                        });
                    } else {
                        throw new Error("تعذر تحديد موضع إضافة إحدى العبارات بأمان؛ لم يُعدّل المستند.");
                    }
                }
            }

            await context.sync();

            // Load every search collection's item array before reading .items.
            // Then load each match's text in a second, explicit synchronization.
            const searchable = [];
            prepared.forEach(function (item) {
                if (item.search) searchable.push(item.search);
                if (Array.isArray(item.searchCandidates)) {
                    item.searchCandidates.forEach(function (candidate) {
                        searchable.push(candidate.search);
                    });
                }
            });
            searchable.forEach(function (search) {
                search.load("items");
            });
            await context.sync();

            searchable.forEach(function (search) {
                search.items.forEach(function (match) { match.load("text"); });
            });
            await context.sync();

            const resolved = [];
            const fallbackPlans = [];
            for (const item of prepared) {
                if (item.kind === "verified-selection") {
                    resolved.push({ ...item, target: item.segment || range, replacement: item.operation.replacement });
                    continue;
                }
                if (item.kind === "boundary-start") {
                    resolved.push({ ...item, target: range.getRange("Start"), replacement: item.operation.replacement });
                    continue;
                }
                if (item.kind === "boundary-end") {
                    resolved.push({ ...item, target: range.getRange("End"), replacement: item.operation.replacement });
                    continue;
                }

                const expectedText = item.kind === "replace"
                    ? originalText.slice(item.operation.start, item.operation.start + item.operation.length)
                    : item.anchor.token.value;
                const expectedStart = item.searchExpectedStart !== undefined
                    ? item.searchExpectedStart
                    : (item.kind === "insert" && item.anchor.location === "After"
                        ? item.anchor.token.start
                        : item.operation.start);

                if (item.kind === "replace") {
                    try {
                        if (!item.search) throw new Error("تجاوز مقطع التعديل حد البحث المباشر.");
                        const target = resolveSearchMatchByOccurrence(
                            item.search.items,
                            item.searchSourceText || originalText,
                            expectedText,
                            expectedStart
                        );
                        resolved.push({ ...item, target: target, replacement: item.operation.replacement });
                    } catch (_) {
                        fallbackPlans.push(prepareContextFallback(item, expectedText, expectedStart));
                    }
                    continue;
                }

                if (item.kind === "insert") {
                    let selected = null;
                    const failures = [];
                    item.searchCandidates.forEach(function (candidate) {
                        if (selected) return;
                        try {
                            const target = resolveSearchMatchByOccurrence(
                                candidate.search.items,
                                item.searchSourceText || originalText,
                                candidate.text,
                                candidate.start
                            );
                            selected = {
                                target: target,
                                location: candidate.location
                            };
                        } catch (error) {
                            failures.push({
                                length: candidate.text.length,
                                results: candidate.search.items.length,
                                message: String(error && error.message || error)
                            });
                        }
                    });
                    if (!selected) {
                        throw new Error(
                            "تعذر تثبيت موضع الإضافة بسياق نصي فريد؛ لم يُعدّل المستند. " +
                            "تفاصيل محاولات السياق: " +
                            JSON.stringify(failures.slice(0, 6))
                        );
                    }
                    resolved.push({
                        ...item,
                        target: selected.target,
                        location: selected.location,
                        replacement: item.operation.replacement
                    });
                    continue;
                }

                const target = resolveSearchMatchByOccurrence(
                    item.search.items,
                    item.searchSourceText || originalText,
                    expectedText,
                    expectedStart
                );
                resolved.push({ ...item, target: target, replacement: item.operation.replacement });
            }

            if (fallbackPlans.length) {
                // Load all short context anchors together, then resolve their
                // document positions before constructing any mutation.
                await context.sync();
                fallbackPlans.forEach(function (plan) {
                    plan.anchorSpecs.forEach(function (spec) {
                        spec.collection.items.forEach(function (match) {
                            match.load("text");
                        });
                    });
                });
                await context.sync();

                fallbackPlans.forEach(function (plan) {
                    function resolveBoundary(boundary) {
                        if (boundary.type === "range-start") return plan.searchRange.getRange("Start");
                        if (boundary.type === "range-end") return plan.searchRange.getRange("End");
                        const match = resolveSearchMatchByOccurrence(
                            boundary.spec.collection.items,
                            plan.source,
                            boundary.spec.query,
                            boundary.spec.expectedStart
                        );
                        return match.getRange(boundary.type === "match-end" ? "End" : "Start");
                    }

                    const startRange = resolveBoundary(plan.startBoundary);
                    const endRange = resolveBoundary(plan.endBoundary);
                    plan.target = startRange.expandTo(endRange);
                    plan.target.load("text");
                });
                await context.sync();

                fallbackPlans.forEach(function (plan) {
                    const expectedExpandedText = plan.source.slice(plan.sourceStart, plan.sourceEnd);
                    const actualExpandedText = String(plan.target.text || "");
                    if (expectedExpandedText.includes("\u0002") || actualExpandedText.includes("\u0002")) {
                        throw new Error("يمتد نطاق الاستبدال السياقي إلى علامة حاشية؛ أُلغي التطبيق حمايةً للإحالة.");
                    }
                    if (actualExpandedText !== expectedExpandedText) {
                        throw new Error(
                            "لم يتطابق النطاق السياقي في Word مع النص الأصلي حرفيًا؛ أُلغي التطبيق دون تعديل."
                        );
                    }

                    const replacement = expectedExpandedText.slice(0, plan.expectedStart - plan.sourceStart) +
                        plan.item.operation.replacement +
                        expectedExpandedText.slice(plan.expectedEnd - plan.sourceStart);
                    resolved.push({
                        ...plan.item,
                        target: plan.target,
                        replacement: replacement
                    });
                });
            }

            resolved.sort(function (a, b) { return b.operation.start - a.operation.start; });
            if (revision.preflightOnly) {
                preflightCompleted = true;
                return;
            }
            const insertedRanges = [];
            resolved.forEach(function (item) {
                const location = item.kind === "insert"
                    ? (item.location || item.anchor.location)
                    : "Replace";
                const replacement = item.replacement !== undefined
                    ? item.replacement
                    : item.operation.replacement;
                const inserted = item.target.insertText(replacement, location);
                if (replacement) {
                    inserted.font.color = "#FF0000";
                    insertedRanges.push({ range: inserted, expectedText: replacement });
                }
            });

            insertedRanges.forEach(function (item) { item.range.load("text"); });
            await context.sync();

            const unverifiable = insertedRanges.find(function (item) {
                return String(item.range.text || "") !== item.expectedText;
            });
            if (unverifiable) {
                throw new Error("لم يجتز أحد التعديلات التحقق بعد إدراجه في Word؛ راجع المستند قبل متابعة العمل.");
            }
            if (revision.requireTrackedTarget) {
                range.load("text");
                await context.sync();
                if (range.text !== safeRevisedText) {
                    // Boundary insertions may be outside the original tracked range.
                    // Expand only to ranges returned by the actual writes, then verify exactly.
                    let verified = false;
                    try {
                        let expanded = range;
                        for (const item of insertedRanges) expanded = expanded.expandTo(item.range);
                        expanded.load("text");
                        await context.sync();
                        verified = expanded.text === safeRevisedText;
                    } catch (_) { /* Writing already occurred; never replay. */ }
                    if (!verified) throw new Error("نُفّذت الكتابة وتعذّر تأكيد تطابق النطاق بالمعاينة. راجع المستند قبل أي إعادة.");
                }
            }
            appliedCount = resolved.length;

            if (pendingTarget && pendingTarget.id === revision.id && !revision.retainCapture) {
                const previous = pendingTarget;
                try {
                    previous.range.untrack();
                    (previous.notes || []).forEach(function (note) {
                        if (note.range && typeof note.range.untrack === "function") note.range.untrack();
                        if (note.item && typeof note.item.untrack === "function") note.item.untrack();
                    });
                    (previous.noteCollections || []).forEach(function (collection) {
                        if (collection && typeof collection.untrack === "function") collection.untrack();
                    });
                    await context.sync();
                } catch (_) {}
                pendingTarget = null;
            }
        };

        // Reuse the captured target's owning RequestContext for both
        // selection and document scopes. The target proxy was tracked during
        // capture; all ranges and collections in this batch now share its context.
        try {
            if (trackedTarget) await Word.run(trackedTarget, applyBatch);
            else await Word.run(applyBatch);
        } catch (error) {
            const location = error?.debugInfo?.errorLocation;
            if (error?.code || location) {
                throw new Error((revision.preflightOnly ? "فحص المعاينة" : "التطبيق أو التحقق") + ": " + String(error.message || error) +
                    (error.code ? " [" + error.code + "]" : "") + (location ? " (" + location + ")" : ""));
            }
            throw error;
        }

        if (revision.preflightOnly) {
            return {
                preflight: preflightCompleted,
                unchanged: operations.length === 0,
                changedParts: operations.length
            };
        }
        return { applied: true, unchanged: false, changedParts: appliedCount };
    }

    async function getDocumentChangeTrackingMode() {
        if (typeof Word === "undefined" || !Word.run ||
            !Office.context.requirements.isSetSupported("WordApi", "1.4")) {
            throw new Error("يتطلب تسجيل تصحيحات الحواشي دعم تتبع التغييرات في WordApi 1.4 على الأقل.");
        }
        let mode = "";
        await Word.run(async function (context) {
            context.document.load("changeTrackingMode");
            await context.sync();
            mode = String(context.document.changeTrackingMode || "");
        });
        if (!["Off", "TrackAll", "TrackMineOnly"].includes(mode)) {
            throw new Error("تعذر قراءة حالة تتبع التغييرات في Word؛ لم تُطبق تصحيحات الحواشي.");
        }
        return mode;
    }

    async function setDocumentChangeTrackingMode(mode) {
        await Word.run(async function (context) {
            context.document.changeTrackingMode = mode;
            await context.sync();
        });
    }

    async function applyWorkspace(revision) {
        if (!revision || !revision.id) {
            throw new Error("بيانات مساحة المراجعة غير مكتملة.");
        }
        const noteRevisions = Array.isArray(revision.notes)
            ? revision.notes.filter(function (note) {
                return note && !note.protected && note.originalText && note.text &&
                    diffText(note.originalText, note.text).length > 0;
            })
            : [];
        const bodyHasChanges = revision.mode === "structure"
            ? (revision.structureChanged === true || revision.contentChanged === true ||
                Number(revision.textChangedParagraphCount) > 0)
            : (revision.originalText && revision.text &&
                diffText(revision.originalText, revision.text).length > 0);
        const parts = noteRevisions.map(function (note) {
            return Object.assign({}, revision, note, {
                id: revision.id,
                targetType: "note",
                targetPartId: note.targetPartId || note.id,
                retainCapture: true
            });
        });
        if (bodyHasChanges) {
            parts.push(Object.assign({}, revision, {
                retainCapture: true
            }));
        }

        if (!parts.length) {
            await releasePendingTarget();
            return { applied: false, unchanged: true, changedParts: 0, noteCount: 0 };
        }

        let previousTrackingMode = "";
        let restoreTrackingMode = false;
        let changedParts = 0;
        let appliedNotes = 0;
        let structuralCounts = {
            insertedParagraphs: 0,
            deletedParagraphs: 0,
            movedParagraphs: 0,
            rewrittenParagraphs: 0
        };
        try {
            // Resolve every body/note operation before the first mutation. This
            // prevents a stale or ambiguous note target from leaving a partly
            // revised main document.
            for (const part of parts) {
                await apply(Object.assign({}, part, { preflightOnly: true, retainCapture: true }));
            }

            const noteParts = parts.filter(function (part) {
                return !!part.targetPartId;
            });
            const bodyParts = parts.filter(function (part) {
                return !part.targetPartId;
            });

            // Footnote/endnote corrections must be reviewable as native Word
            // tracked changes, not merely colored insertions. Limit the temporary
            // tracking mode to note stories so the existing body-review behavior
            // (red proposed insertions) remains unchanged.
            if (noteParts.length) {
                previousTrackingMode = await getDocumentChangeTrackingMode();
                if (previousTrackingMode === "Off") {
                    await setDocumentChangeTrackingMode("TrackAll");
                    restoreTrackingMode = true;
                }

                try {
                    // Notes are independent Word stories. Apply them while
                    // tracking is enabled, each within its own captured range.
                    for (const part of noteParts) {
                        const result = await apply(Object.assign({}, part, {
                            preflightOnly: false,
                            retainCapture: true
                        }));
                        const partChanges = Number(result && result.changedParts) || 0;
                        changedParts += partChanges;
                        if (partChanges > 0) appliedNotes++;
                    }
                } finally {
                    if (restoreTrackingMode && previousTrackingMode) {
                        await setDocumentChangeTrackingMode(previousTrackingMode);
                        restoreTrackingMode = false;
                    }
                }
            }

            // Apply body revisions only after restoring the document's original
            // tracking mode. This keeps note-specific review behavior from
            // changing how existing paragraph edits appear in Word.
            for (const part of bodyParts) {
                const result = await apply(Object.assign({}, part, {
                    preflightOnly: false,
                    retainCapture: true
                }));
                changedParts += Number(result && result.changedParts) || 0;
                if (part.mode === "structure") {
                    structuralCounts.insertedParagraphs = Number(result && result.insertedParagraphs) || 0;
                    structuralCounts.deletedParagraphs = Number(result && result.deletedParagraphs) || 0;
                    structuralCounts.movedParagraphs = Number(result && result.movedParagraphs) || 0;
                    structuralCounts.rewrittenParagraphs = Number(result && result.rewrittenParagraphs) || 0;
                }
            }
            return {
                applied: changedParts > 0,
                unchanged: changedParts === 0,
                changedParts: changedParts,
                appliedNotes: appliedNotes,
                noteCount: noteRevisions.length,
                insertedParagraphs: structuralCounts.insertedParagraphs,
                deletedParagraphs: structuralCounts.deletedParagraphs,
                movedParagraphs: structuralCounts.movedParagraphs,
                rewrittenParagraphs: structuralCounts.rewrittenParagraphs
            };
        } catch (error) {
            if (changedParts > 0) {
                const partial = new Error(
                    "توقف التطبيق بعد تنفيذ " + changedParts + " تغييرًا في " +
                    appliedNotes + " حاشية. لم تُنفذ بقية الأجزاء؛ لا تعاود التطبيق من هذه المعاينة. " +
                    "أعد التقاط المستند ومراجعته لمعرفة الحالة الحالية. السبب: " +
                    String(error && error.message || error)
                );
                partial.code = "REVISION_PARTIAL_APPLY";
                partial.partialApply = true;
                partial.changedParts = changedParts;
                partial.appliedNotes = appliedNotes;
                partial.cause = error;
                throw partial;
            }
            throw error;
        } finally {
            try {
                if (restoreTrackingMode && previousTrackingMode) {
                    await setDocumentChangeTrackingMode(previousTrackingMode);
                }
            } finally {
                await releasePendingTarget();
            }
        }
    }

    const api = {
        isRequest: isRequest,
        isStructuralRequest: isStructuralRequest,
        buildRequest: buildRequest,
        buildStructureRequest: buildStructureRequest,
        parseStructureResponse: parseStructureResponse,
        parseResponse: parseResponse,
        buildNotesBatchRequest: buildNotesBatchRequest,
        parseNotesBatchResponse: parseNotesBatchResponse,
        buildParagraphRecords: buildParagraphRecords,
        isCorrectionOnlyRequest: isCorrectionOnlyRequest,
        getRequestedScope: getRequestedScope,
        countParagraphsBefore: countParagraphsBefore,
        tokenize: tokenize,
        resolveSearchMatchByOccurrence: resolveSearchMatchByOccurrence,
        diffText: diffText,
        diffTextPreservingParagraphs: diffTextPreservingParagraphs,
        getRecommendedChunkSize: getRecommendedChunkSize,
        splitText: splitText,
        normalizeLineBreaks: normalizeLineBreaks,
        normalizeBatchLineBreaks: normalizeBatchLineBreaks,
        normalizeChunkLineBreaks: normalizeChunkLineBreaks,
        hasSameLineBreakCount: hasSameLineBreakCount,
        capture: capture,
        apply: apply,
        applyWorkspace: applyWorkspace,
        release: releasePendingTarget
    };

    global.DocumentRevision = api;
    if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof window !== "undefined" ? window : globalThis);
