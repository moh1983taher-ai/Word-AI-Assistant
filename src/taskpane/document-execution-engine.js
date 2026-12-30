"use strict";

// One pending preview per session, because DocumentRevision owns one tracked target.
// Approval must come from the host UI, never from a model tool argument.
class DocumentExecutionEngine {
    constructor({ revision, approve = async () => false, maxChars = 24000 }) {
        this.revision = revision;
        this.approve = approve;
        this.maxChars = maxChars;
        this.pending = null;
        this.busy = false;
        this.sequence = 0;
    }
    async exclusive(fn) {
        if (this.busy) throw new Error("Document operation already running");
        this.busy = true;
        try { return await fn(); } finally { this.busy = false; }
    }
    async propose({target,original,replacement}) {
        return this.exclusive(async () => {
            if (!["selection","document"].includes(target)) throw new Error("Unsupported edit target");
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
                const capture = await this.revision.capture({scope:target});
                const source = capture.originalText;
                if (typeof source !== "string" || source.length > this.maxChars) throw new Error("Target exceeds safe preview size");
                const start = source.indexOf(original);
                if (start < 0 || source.indexOf(original,start+1) >= 0) throw new Error("Original passage must match uniquely");
                const text = source.slice(0,start)+replacement+source.slice(start+original.length);
                const revision = {id:capture.id,targetType:capture.targetType,originalText:source,text,mode:"rewrite"};
                await this.revision.apply({...revision,preflightOnly:true,retainCapture:true});
                const previewId = capture.id + "-preview-" + (++this.sequence);
                this.pending = {previewId,revision,original,replacement};
                return {previewId,original,replacement,target,applied:false};
            } catch(error) {
                await this.revision.release();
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
            finally { await this.revision.release(); }
        });
    }
    async dispose() {
        return this.exclusive(async () => { this.pending=null; await this.revision.release(); });
    }
    handlers() {
        return {propose_edit:args=>this.propose(args),apply_edit:args=>this.apply(args)};
    }
}
module.exports = {DocumentExecutionEngine};
