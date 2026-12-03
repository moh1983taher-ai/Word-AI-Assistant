"use strict";

const assert = require("node:assert/strict");

let paragraphData = [];

function escapeXml(value) {
    return String(value || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&apos;");
}

function readXmlText(xml) {
    const match = String(xml || "").match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/);
    return match
        ? match[1].replace(/&lt;/g, "<").replace(/&gt;/g, ">")
            .replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&")
        : "";
}

function makeXml(text, style) {
    const paragraphStyle = style
        ? '<w:pPr><w:pStyle w:val="' + escapeXml(style) + '"/></w:pPr>'
        : "";
    return "<w:p>" + paragraphStyle + "<w:r><w:t>" + escapeXml(text) +
        "</w:t></w:r></w:p>";
}

function currentText() {
    return paragraphData.map(item => item.text).join("\r\n");
}

function insertRelative(anchor, item, location) {
    const at = paragraphData.indexOf(anchor);
    if (at < 0) throw new Error("anchor paragraph no longer exists");
    paragraphData.splice(at + (location === "After" ? 1 : 0), 0, item);
}

function makeParagraph(data, context) {
    return {
        context,
        load() {},
        get text() { return data.text; },
        get tableNestingLevel() { return 0; },
        track() {},
        untrack() {},
        delete() {
            const at = paragraphData.indexOf(data);
            if (at < 0) throw new Error("paragraph already removed");
            paragraphData.splice(at, 1);
        },
        insertParagraph(text, location) {
            const value = String(text || "");
            const inserted = {text:value,xml:makeXml(value,"Normal")};
            insertRelative(data,inserted,location);
            return makeRangeForInserted(inserted,context);
        },
        getRange() {
            return {
                context,
                getOoxml() { return {value:data.xml}; },
                insertOoxml(ooxml, location) {
                    const xml = String(ooxml || "");
                    const value = readXmlText(xml);
                    const inserted = {text:value,xml};
                    insertRelative(data,inserted,location);
                    return makeRangeForInserted(inserted,context);
                },
                insertText(value, mode) {
                    assert.equal(mode, "Replace");
                    const style = (data.xml.match(/<w:pStyle w:val="([^"]+)"/) || [])[1] || "Normal";
                    data.text = String(value || "");
                    data.xml = makeXml(data.text, style);
                    return this;
                }
            };
        }
    };
}

function makeRangeForInserted(data, context) {
    return {
        context,
        load() {},
        get text() { return data.text; },
        insertText(value, mode) {
            assert.equal(mode, "Replace");
            const style = (data.xml.match(/<w:pStyle w:val="([^"]+)"/) || [])[1] || "Normal";
            data.text = String(value || "");
            data.xml = makeXml(data.text, style);
            return this;
        },
        delete() {
            const at=paragraphData.indexOf(data);
            if(at>=0) paragraphData.splice(at,1);
        }
    };
}

function makeCollection(context) {
    let loaded = false;
    return {
        context,
        load(property) {
            assert.equal(property,"items");
            loaded = true;
        },
        get items() {
            assert.equal(loaded,true,"paragraph collection must be loaded before reading items");
            return paragraphData.map(item=>makeParagraph(item,context));
        }
    };
}

function makeBodyRange(context) {
    return {
        context,
        load(property) { assert.equal(property,"text"); },
        get text() { return currentText(); },
        track() {},
        untrack() {},
        get paragraphs() { return makeCollection(context); }
    };
}

global.Office = {
    context: {
        requirements: {
            isSetSupported(name,version) {
                return name === "WordApi" && version === "1.3";
            }
        }
    }
};

let contextCounter=0;
global.Word = {
    run(objectOrCallback, maybeCallback) {
        let context;
        let callback;
        if(typeof objectOrCallback === "function") {
            callback=objectOrCallback;
            context=null;
        } else {
            context=objectOrCallback && objectOrCallback.context;
            callback=maybeCallback;
            assert.ok(context,"tracked Word objects must keep their owning context");
        }
        if(!context) {
            context={
                id:++contextCounter,
                sync:async()=>{},
                document:{
                    getSelection() {
                        const selected=makeBodyRange(context);
                        selected.load = function(property) { assert.equal(property,"text"); };
                        Object.defineProperty(selected,"text",{get:()=>""});
                        return selected;
                    },
                    body:{
                        getRange() { return makeBodyRange(context); },
                        get paragraphs() { return makeCollection(context); }
                    }
                },
                trackedObjects:{add(){}}
            };
        }
        return callback(context);
    }
};

const revision = require("../src/taskpane/document-revision");

async function main() {
    paragraphData = [
        {text:"مقدمة الدراسة.",xml:makeXml("مقدمة الدراسة.","Heading1")},
        {text:"فقرة محذوفة.",xml:makeXml("فقرة محذوفة.","Normal")},
        {text:"مشكلة البحث.",xml:makeXml("مشكلة البحث.","Heading2")}
    ];
    const originalParagraphData = paragraphData.slice();
    const captured = await revision.capture({scope:"document",structural:true});
    assert.equal(captured.targetType,"document");
    assert.equal(captured.paragraphs.length,3);
    assert.ok(captured.paragraphs.every(item=>!item.locked));
    assert.equal(captured.originalText,"مقدمة الدراسة.\r\nفقرة محذوفة.\r\nمشكلة البحث.");

    const plan = revision.parseStructureResponse(JSON.stringify({
        status:"ready",
        mode:"structure",
        paragraphs:[
            {paragraphId:"p0003"},
            {paragraphId:"p0001"},
            {newParagraphId:"new-intro",text:"تتناول هذه الدراسة أبعاد المسألة وأثرها."}
        ],
        deletedParagraphIds:["p0002"]
    }),captured);
    const workspace = Object.assign({},plan,{
        id:captured.id,
        targetType:"document",
        originalText:captured.originalText,
        notes:[]
    });

    assert.equal(currentText(),captured.originalText,"a structural preview must not mutate Word before approval");
    const applied = await revision.applyWorkspace(workspace);
    assert.equal(applied.applied,true);
    assert.equal(applied.insertedParagraphs,1);
    assert.equal(applied.deletedParagraphs,1);
    assert.equal(applied.movedParagraphs,1);
    assert.deepEqual(paragraphData.map(item=>item.text),[
        "مشكلة البحث.",
        "مقدمة الدراسة.",
        "تتناول هذه الدراسة أبعاد المسألة وأثرها."
    ]);
    assert.equal(paragraphData[0].xml,originalParagraphData[2].xml,
        "moved paragraphs must retain their captured Word OOXML formatting");
    assert.equal(paragraphData[1].xml,originalParagraphData[0].xml,
        "the second moved paragraph must retain its captured Word OOXML formatting");

    // Proofing markers are transient Word annotations and must not lock
    // the whole paragraph. Rich inline objects remain protected from text
    // replacement/deletion but can be moved intact; anchored ranges stay fixed.
    const savedParagraphData = paragraphData;
    paragraphData = [
        {
            text:"علامة تدقيق إملائي.",
            xml:"<w:p><w:r><w:proofErr w:type=\"spellStart\"/><w:t>علامة تدقيق إملائي.</w:t><w:proofErr w:type=\"spellEnd\"/></w:r></w:p>"
        },
        {
            text:"نص رابط.",
            xml:"<w:p><w:hyperlink r:id=\"rId7\"><w:r><w:t>نص رابط.</w:t></w:r></w:hyperlink></w:p>"
        },
        {
            text:"نص ذو إشارة مرجعية.",
            xml:"<w:p><w:bookmarkStart w:id=\"4\" w:name=\"target\"/><w:r><w:t>نص ذو إشارة مرجعية.</w:t></w:r><w:bookmarkEnd w:id=\"4\"/></w:p>"
        }
    ];
    const metadataCapture = await revision.capture({scope:"document",structural:true});
    assert.equal(metadataCapture.paragraphs.length,3);
    const proofingParagraph = metadataCapture.paragraphs[0];
    assert.equal(proofingParagraph.locked,false,
        "w:proofErr alone must not make an ordinary text paragraph structurally locked");
    assert.equal(proofingParagraph.textLocked,false);
    assert.equal(proofingParagraph.deleteLocked,false);
    const hyperlinkParagraph = metadataCapture.paragraphs[1];
    assert.equal(hyperlinkParagraph.locked,false,
        "an intact inline hyperlink paragraph may be moved as complete OOXML");
    assert.equal(hyperlinkParagraph.textLocked,true,
        "rewriting a hyperlink paragraph could discard its link");
    assert.equal(hyperlinkParagraph.deleteLocked,true,
        "a paragraph containing a hyperlink must not be deleted automatically");
    const bookmarkParagraph = metadataCapture.paragraphs[2];
    assert.equal(bookmarkParagraph.locked,true,
        "bookmark anchors must remain at their original position");
    assert.equal(bookmarkParagraph.textLocked,true);
    assert.equal(bookmarkParagraph.deleteLocked,true);
    paragraphData = savedParagraphData;

    // A single combined plan may rewrite existing paragraphs while inserting,
    // deleting and moving other paragraphs; rewritten OOXML keeps its style.
    paragraphData = [
        {text:"مقدمة قديمة.",xml:makeXml("مقدمة قديمة.","Heading1")},
        {text:"فقرة غير لازمة.",xml:makeXml("فقرة غير لازمة.","Normal")},
        {text:"تحليل قديم.",xml:makeXml("تحليل قديم.","Heading2")}
    ];
    const combinedCapture = await revision.capture({scope:"document",structural:true});
    const combinedPlan = revision.parseStructureResponse(JSON.stringify({
        status:"ready",
        mode:"combined",
        paragraphs:[
            {paragraphId:"p0001",text:"مقدمة محررة."},
            {paragraphId:"p0003",text:"تحليل محرر."},
            {newParagraphId:"new-purpose",text:"فقرة جديدة عن أهداف البحث."}
        ],
        deletedParagraphIds:["p0002"]
    }),combinedCapture,{allowRewrite:true});
    const combinedWorkspace = Object.assign({},combinedPlan,{
        id:combinedCapture.id,
        targetType:"document",
        originalText:combinedCapture.originalText,
        notes:[]
    });
    assert.equal(currentText(),combinedCapture.originalText,
        "a combined preview must not mutate Word before approval");
    const combinedApplied = await revision.applyWorkspace(combinedWorkspace);
    assert.equal(combinedApplied.applied,true);
    assert.equal(combinedApplied.rewrittenParagraphs,2);
    assert.equal(combinedApplied.insertedParagraphs,1);
    assert.equal(combinedApplied.deletedParagraphs,1);
    assert.deepEqual(paragraphData.map(item=>item.text),[
        "مقدمة محررة.",
        "تحليل محرر.",
        "فقرة جديدة عن أهداف البحث."
    ]);
    assert.equal(paragraphData[0].xml,makeXml("مقدمة محررة.","Heading1"));
    assert.equal(paragraphData[1].xml,makeXml("تحليل محرر.","Heading2"));

    // Text-only combined revisions must pass through applyWorkspace even when
    // the paragraph order, insertion count and deletion count are unchanged.
    paragraphData = [
        {text:"مقدمة ثابتة.",xml:makeXml("مقدمة ثابتة.","Heading1")},
        {text:"صياغة قديمة.",xml:makeXml("صياغة قديمة.","Normal")},
        {text:"خاتمة ثابتة.",xml:makeXml("خاتمة ثابتة.","Heading2")}
    ];
    const textOnlyCapture = await revision.capture({scope:"document",structural:true});
    const textOnlyPlan = revision.parseStructureResponse(JSON.stringify({
        status:"ready",
        mode:"combined",
        paragraphs:[
            {paragraphId:"p0001"},
            {paragraphId:"p0002",text:"صياغة محررة دون تغيير ترتيب المستند."},
            {paragraphId:"p0003"}
        ],
        deletedParagraphIds:[]
    }),textOnlyCapture,{allowRewrite:true});
    assert.equal(textOnlyPlan.structureChanged,false);
    assert.equal(textOnlyPlan.contentChanged,true);
    const textOnlyWorkspace = Object.assign({},textOnlyPlan,{
        id:textOnlyCapture.id,
        targetType:"document",
        originalText:textOnlyCapture.originalText,
        notes:[]
    });
    const textOnlyApplied = await revision.applyWorkspace(textOnlyWorkspace);
    assert.equal(textOnlyApplied.applied,true);
    assert.equal(textOnlyApplied.rewrittenParagraphs,1);
    assert.deepEqual(paragraphData.map(item=>item.text),[
        "مقدمة ثابتة.",
        "صياغة محررة دون تغيير ترتيب المستند.",
        "خاتمة ثابتة."
    ]);

    const staleCapture=await revision.capture({scope:"document",structural:true});
    const stalePlan=revision.parseStructureResponse(JSON.stringify({
        status:"ready",
        mode:"structure",
        paragraphs:[
            {paragraphId:"p0002"},
            {paragraphId:"p0001"},
            {paragraphId:"p0003"}
        ],
        deletedParagraphIds:[]
    }),staleCapture);
    const staleWorkspace=Object.assign({},stalePlan,{
        id:staleCapture.id,
        targetType:"document",
        originalText:staleCapture.originalText,
        notes:[]
    });
    paragraphData[0].xml=makeXml(paragraphData[0].text,"ChangedStyle");
    const beforeStaleApply=currentText();
    await assert.rejects(
        revision.applyWorkspace(staleWorkspace),
        /تغير محتوى الفقرة أو تنسيقها/
    );
    assert.equal(currentText(),beforeStaleApply,
        "a stale structural preview must not change the document");

    process.stdout.write("document-revision-structure-officejs: paragraph capture, OOXML move, insertion, deletion, stale preview protection, and approval-only application tests passed\n");
}

main().catch(error=>{
    process.stderr.write(String(error && error.stack || error)+"\n");
    process.exitCode=1;
});
