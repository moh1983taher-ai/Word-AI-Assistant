"use strict";

const BASE = "أنت تعمل داخل إضافة أدوات الباحث في Word. الأدوات المتاحة موصوفة في قائمة الأدوات. إعداد معاينة التعديل لا يغيّر المستند؛ يتولى المضيف الموافقة والتطبيق.";

const PROFILES = Object.freeze({
    formulation: "تتيح أداة propose_edit إعداد معاينة للصياغة.",
    analysis: "تتيح أدوات القراءة الوصول إلى النص المحدد والمستند.",
    research: "تحدد قائمة الأدوات مصادر البحث المتاحة.",
    citation: "تتيح read_footnotes قراءة الحواشي.",
    review: "تتيح أدوات القراءة فحص النص دون تغييره.",
    execution: "تتطلب معاينة التحديد selectionId من read_selection والنص البديل الكامل مع إبقاء علامات الحواشي والفقرات. يتولى المضيف الموافقة والكتابة والتحقق."
});

class InstructionManager {
    constructor({ preferences = "", overrides = {} } = {}) {
        this.preferences = String(preferences || "");
        this.profiles = Object.freeze(Object.fromEntries(Object.entries(PROFILES).map(([key, value]) => [
            key, typeof overrides[key] === "string" && overrides[key].trim() ? value + "\n" + overrides[key] : value
        ])));
    }

    initial() {
        return BASE + (this.preferences.trim() ?
            "\n\nتفضيلات الباحث العامة (تطبق عند صلتها بالمهمة، ويقدم الطلب الحالي الصريح عند التعارض):\n" + this.preferences : "");
    }

    catalog() {
        return Object.keys(this.profiles);
    }

    getProfile(name) {
        if (!Object.prototype.hasOwnProperty.call(this.profiles, name)) throw new Error("Unknown instruction profile");
        return this.profiles[name];
    }

    asTool() {
        return {
            description: "Retrieve tool-specific guidance. Available profiles: " + this.catalog().join(", "),
            schema: { type: "object", properties: { profile: { type: "string", enum: this.catalog() } }, required: ["profile"], additionalProperties: false },
            writes: false,
            validate: args => !!args && typeof args === "object" && !Array.isArray(args) &&
                Object.keys(args).length === 1 && this.catalog().includes(args.profile),
            execute: async args => ({ profile: args.profile, instructions: this.getProfile(args.profile) })
        };
    }
}

module.exports = { InstructionManager };
