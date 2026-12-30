"use strict";

function terms(value) {
    return new Set(String(value || "").normalize("NFKC").toLowerCase()
        .replace(/[\u064B-\u065F\u0670]/g, "").replace(/[أإآ]/g, "ا")
        .match(/[\p{L}\p{N}]{3,}/gu) || []);
}

class ContextEngine {
    constructor({ maxChars = 32000, recentFraction = 0.65 } = {}) {
        if (!Number.isInteger(maxChars) || maxChars < 1000) throw new RangeError("Invalid context budget");
        if (!(recentFraction > 0 && recentFraction <= 1)) throw new RangeError("Invalid recent fraction");
        this.maxChars = maxChars;
        this.recentFraction = recentFraction;
    }

    build({ request, messages = [], currentMessageIndex = null, document = null, selection = null, project = null }) {
        const query = terms(request);
        const entries = messages.map((m, index) => ({ m, index }))
            .filter(({ m, index }) => m && index !== currentMessageIndex &&
                m.type !== "library" && typeof m.text === "string" && m.text.trim() &&
                ["ai", "assistant", "user"].includes(m.role));
        const chosen = new Map();
        let used = 0;
        const add = (entry, limit) => {
            if (chosen.has(entry.index)) return;
            const remaining = limit - used - 32;
            if (remaining < 80) return;
            const raw = entry.m.text.trim();
            const content = raw.length > remaining
                ? raw.slice(0, Math.floor((remaining - 32) / 2)) +
                    "\n[... omitted for budget ...]\n" +
                    raw.slice(-Math.floor((remaining - 32) / 2))
                : raw;
            chosen.set(entry.index, { role: entry.m.role === "user" ? "user" : "assistant", content });
            used += content.length + 32;
        };
        const recentLimit = Math.floor(this.maxChars * this.recentFraction);
        for (const entry of entries.slice().reverse()) {
            add(entry, recentLimit);
            if (used >= recentLimit - 112) break;
        }
        const ranked = entries.filter(e => !chosen.has(e.index)).map(e => ({
            ...e, score: [...terms(e.m.text)].filter(t => query.has(t)).length
        })).filter(e => e.score > 0).sort((a,b) => b.score - a.score || b.index - a.index);
        for (const entry of ranked) add(entry, this.maxChars);
        return {
            request: String(request || ""),
            history: [...chosen.entries()].sort((a,b) => a[0]-b[0]).map(e => e[1]),
            context: {
                document: document ? { id: document.id, title: String(document.title || "").slice(0, 500) } : null,
                project: project ? { id: project.id, title: String(project.title || "").slice(0, 500) } : null,
                selection: selection ? { available: true, length: Number(selection.length) || 0 } : { available: false },
                omittedHistoryCount: entries.length - chosen.size,
                historyChars: used
            }
        };
    }
}

module.exports = { ContextEngine };
