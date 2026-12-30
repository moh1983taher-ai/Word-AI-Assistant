"use strict";

function displayNotes(text) {
    let n = 0;
    return text.replace(/\u0002/g, () => "[[NOTE:" + (++n) + "]]");
}

// One pending preview per session, because DocumentRevision owns one tracked target.
// Approval must come from the host UI, never from a model tool argument.
class DocumentExecutionEngine {
    constructor({ revision, approve = async () => false, maxChars = 24000 }) {
        this.revision = revision;
        this.approve = approve;
        this.maxChars = maxChars;
        this.pending = null;
        this.capture = null;
        this.busy = false;
        this.sequence = 0;
    }
    async exclusive(fn) {
        if (this.busy) throw new Error("Document operation already running");
        this.busy = true;
        try { return await fn(); } finally { this.busy = false; }
    }
    async clear() {
        const capture = this.capture;
        this.capture = this.pending = null;
        if (capture) await this.revision.release(capture.id);
    }
    async readSelection(readOnly) {
        return this.exclusive(async () => {
            await this.clear();
            try {
                this.capture = await this.revision.capture({scope:"selection"});
            } catch (error) {
                return {...await readOnly(), editError:error.message};
            }
            const {id,originalText} = this.capture;
            if (displayNotes(originalText).length > this.maxChars || originalText.includes("[[NOTE:")) {
                await this.clear();
                return {text:originalText.slice(0,this.maxChars),truncated:originalText.length>this.maxChars,
                    editError:"Selection too long or contains reserved note placeholders"};
            }
            const text = displayNotes(originalText);
            return {text,selectionId:id,truncated:false};
        });
    }
    async propose({target,selectionId,original,replacement}) {
        return this.exclusive(async () => {
            if (!["selection","document"].includes(target)) throw new Error("Unsupported edit target");
            const snapshot = target === "selection" ? this.capture : null;
            if (selectionId !== undefined) {
                if (!snapshot || snapshot.targetType !== "selection" || selectionId !== snapshot.id || original !== undefined)
                    throw new Error("Expired or invalid selectionId. Call read_selection again.");
                original = snapshot.originalText;
                if (typeof replacement !== "string" || !replacement || replacement.includes("\u0002"))
                    throw new Error("Use the numbered note placeholders from read_selection");
                let n = 0;
                replacement = replacement.replace(/\[\[NOTE:\d+\]\]/g, token => {
                    if (token !== "[[NOTE:" + (++n) + "]]") throw new Error("Preserve note order");
                    return "\u0002";
                });
                if (replacement.includes("[[NOTE:")) throw new Error("Invalid note placeholder");
                const breaks = original.match(/\r\n?|\n/g) || [];
                if(!/[\r\n]$/.test(original) && (replacement.match(/\r\n?|\n/g)||[]).length===breaks.length+1)
                    replacement=replacement.replace(/(?:\r\n?|\n)$/,"");
                let index = 0;
                replacement = replacement.replace(/\r\n?|\n/g, () => breaks[index++] || "\n");
                if (index === breaks.length-1 && /[\r\n]$/.test(original)) replacement += breaks[index];
            }
            if (selectionId === undefined && typeof replacement === "string" && replacement.includes("[[NOTE:"))
                throw new Error("Numbered note placeholders require selectionId");
            if (typeof original !== "string" || typeof replacement !== "string" || !original || !replacement ||
                original.length > this.maxChars || replacement.length > this.maxChars) throw new Error("Invalid edit size");
            if (original === replacement) return {unchanged:true};
            // Preserve paragraph boundaries and native note anchors; the revision engine
            // computes text-only changes between these protected anchors.
            const paragraphs = value => value.split(/\r\n|\r|\n/);
            const before = paragraphs(original), after = paragraphs(replacement);
            if (before.length !== after.length) throw new Error("Preserve the number of paragraphs in this text-edit preview");
            const notes = value => (value.match(/\u0002/g) || []).length;
            if (before.some((part,index) => notes(part) !== notes(after[index])))
                throw new Error("Preserve every original note marker in its paragraph and in citation order");
            this.pending = null;
            try {
                if (!snapshot || snapshot.targetType !== target) {
                    await this.clear();
                    this.capture = await this.revision.capture({scope:target});
                }
                const capture = this.capture;
                const source = capture.originalText;
                if (typeof source !== "string" || source.length > this.maxChars) throw new Error("Target exceeds safe preview size");
                const start = selectionId ? 0 : source.indexOf(original);
                if (start < 0) throw new Error("Original passage not found. For selection, call read_selection and use selectionId.");
                if (!selectionId && source.indexOf(original,start+1) >= 0) throw new Error("Original passage occurs more than once");
                const text = source.slice(0,start)+replacement+source.slice(start+original.length);
                const revision = {id:capture.id,targetType:capture.targetType,originalText:source,text,mode:"rewrite",requireTrackedTarget:true};
                const check=await this.revision.apply({...revision,preflightOnly:true,retainCapture:true});
                if(check?.preflight===false || check?.unchanged) throw new Error("لم يكتمل فحص التعديل");
                const previewId = capture.id + "-preview-" + (++this.sequence);
                if (selectionId) {
                    original = displayNotes(original);
                    replacement = displayNotes(replacement);
                }
                this.pending = {previewId,revision,original,replacement};
                return {previewId,original,replacement,target,applied:false};
            } catch(error) {
                // The tracked range is revalidated by Word on every preflight and write.
                if (!snapshot) await this.clear();
                throw error;
            }
        });
    }
    async apply({previewId}) {
        return this.exclusive(async () => {
            const p = this.pending;
            if (!p || p.previewId !== previewId) throw new Error("Unknown or expired preview");
            if (!(await this.approve({previewId,original:p.original,replacement:p.replacement,target:p.revision.targetType})))
                return {applied:false,error:"Host approval required"};
            this.pending = null;
            try { return await this.revision.apply(p.revision); }
            finally { await this.clear(); }
        });
    }
    async dispose() {
        return this.exclusive(async () => { await this.clear(); });
    }
    handlers() {
        return {propose_edit:args=>this.propose(args),apply_edit:args=>this.apply(args)};
    }
}
module.exports = {DocumentExecutionEngine};
