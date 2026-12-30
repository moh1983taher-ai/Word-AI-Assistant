"use strict";

function validateSchema(value, schema) {
    if (!schema || typeof schema !== "object") return false;
    if (schema.enum && !schema.enum.includes(value)) return false;
    switch (schema.type) {
        case "object":
            if (!value || typeof value !== "object" || Array.isArray(value)) return false;
            if ((schema.required || []).some(k => !Object.prototype.hasOwnProperty.call(value,k))) return false;
            return Object.keys(value).every(k => Object.prototype.hasOwnProperty.call(schema.properties || {}, k)
                ? validateSchema(value[k], schema.properties[k]) : schema.additionalProperties === true);
        case "string": return typeof value === "string" && value.length >= (schema.minLength || 0) && value.length <= (schema.maxLength ?? Infinity);
        case "integer": return Number.isInteger(value) && value >= (schema.minimum ?? -Infinity) && value <= (schema.maximum ?? Infinity);
        case "boolean": return typeof value === "boolean";
        case "array": return Array.isArray(value) && value.length <= (schema.maxItems ?? Infinity) && value.every(v => validateSchema(v,schema.items));
        default: return false;
    }
}

class ToolRegistry {
    constructor() { this.tools = new Map(); }
    register(name, definition) {
        if (!/^[a-z][a-z0-9_]{0,63}$/.test(name) || this.tools.has(name)) throw new Error("Invalid or duplicate tool name");
        if (!definition || typeof definition.execute !== "function" || typeof definition.description !== "string" ||
            !definition.schema || definition.schema.type !== "object" || typeof definition.writes !== "boolean")
            throw new Error("Incomplete tool definition");
        const schema = JSON.parse(JSON.stringify(definition.schema));
        const custom = definition.validate;
        this.tools.set(name, {
            description: definition.description, schema, writes: definition.writes,
            validate: args => validateSchema(args, schema) && (!custom || custom(args)),
            execute: definition.execute
        });
        return this;
    }
    toAgentTools() { return Object.fromEntries(this.tools); }
    catalog() { return Array.from(this.tools, ([name,t]) => ({ name, description:t.description, schema:t.schema, writes:t.writes })); }
}

const object = (properties = {}, required = []) => ({ type:"object", properties, required, additionalProperties:false });
const query = { type:"string", minLength:1, maxLength:2000 };
const limit = { type:"integer", minimum:1, maximum:30 };

// Host supplies real handlers. Unavailable capabilities are never advertised.
function registerResearchTools(registry, handlers = {}) {
    const specs = [
        ["read_selection", "Read the selected Word text only when relevant to the request.", object(), false],
        ["read_document", "Read a bounded range of the active document.", object({ offset:{type:"integer",minimum:0}, length:{type:"integer",minimum:1,maximum:24000} },["offset","length"]), false],
        ["document_outline", "Read document headings and structure.", object(), false],
        ["search_document", "Find relevant passages in the active document.", object({query,limit},["query"]), false],
        ["read_footnotes", "Read a bounded range of footnotes.", object({offset:{type:"integer",minimum:0},limit},["offset","limit"]), false],
        ["search_library", "Search an available research library and return source records.", object({query,provider:{type:"string",minLength:1,maxLength:80},limit},["query","provider"]), false],
        ["search_memory", "Retrieve relevant saved conversation or research context.", object({query,limit},["query"]), false],
        ["propose_edit", "Preview only. For selected text send selectionId from read_selection and full replacement, omit original. Preserve paragraphs and every [[NOTE:n]] in order in its paragraph at the citation. Only for explicit document scope or a unique partial passage use exact original instead of selectionId, preserving U+0002 markers.",
            object({target:{type:"string",enum:["selection","document"]},selectionId:{type:"string",minLength:1,maxLength:200},
                original:{type:"string",minLength:1,maxLength:24000},replacement:{type:"string",minLength:1,maxLength:24000}},["target","replacement"]), false],
        ["apply_edit", "Apply an authorized, validated edit preview by its identifier.", object({previewId:{type:"string",minLength:1,maxLength:200}},["previewId"]), true]
    ];
    for (const [name,description,schema,writes] of specs) {
        if (typeof handlers[name] === "function") registry.register(name,{description,schema,writes,execute:handlers[name],
            validate:name==="propose_edit" ? args => args.selectionId
                ? args.target==="selection" && !args.original
                : !!args.original : undefined
        });
    }
    return registry;
}

module.exports = { ToolRegistry, registerResearchTools, validateSchema };
