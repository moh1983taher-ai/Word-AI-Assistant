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
