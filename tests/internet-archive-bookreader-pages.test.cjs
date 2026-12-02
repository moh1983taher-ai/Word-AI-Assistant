"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = fs.readFileSync(
  path.join(__dirname, "..", "src/taskpane/mcp-research-assistant.js"),
  "utf8"
);
const start = source.indexOf("  function decodeArchiveXmlText(value) {");
const end = source.indexOf("  async function resolveArchiveItemPages(", start);
assert.ok(start >= 0 && end > start, "BookReader page helpers must be present");

const context = {};
vm.runInNewContext([
  source.slice(start, end),
  "globalThis.helpers = { parseArchiveScandataPageEntries, buildArchiveBookReaderPageMap, resolveArchiveBookReaderPage, buildArchiveBookReaderPageUrl, mapArchiveInsideMatches, getArchivePageResolutionStatus };"
].join("\n"), context);

const helpers = context.helpers;
const xml = [
  '<?xml version="1.0"?>',
  '<book><pageData>',
  '<page leafNum="0"><pageNumber>Cover</pageNumber><addToAccessFormats>true</addToAccessFormats></page>',
  '<page leafNum="1"><pageNumber>i</pageNumber></page>',
  '<page leafNum="2"><pageNumber>92</pageNumber></page>',
  '<page leafNum="3"><pageNumber>92</pageNumber></page>',
  '<page leafNum="4"><pageNumber>93</pageNumber><addToAccessFormats>false</addToAccessFormats></page>',
  '<page leafNum="5"><pageNumber>93</pageNumber></page>',
  '</pageData></book>'
].join("\n");

const entries = helpers.parseArchiveScandataPageEntries(xml);
assert.equal(entries.length, 6);
assert.equal(entries[0].leafNum, "0");
assert.equal(entries[2].pageNumber, "92");
assert.equal(entries[4].addToAccessFormats, "false");

const pageMap = helpers.buildArchiveBookReaderPageMap(entries);
assert.equal(pageMap.length, 5, "BookReader must omit addToAccessFormats=false pages");
assert.deepEqual(
  JSON.parse(JSON.stringify(pageMap.map(page => [page.leafNum, page.pageIndex, page.pageNumber]))),
  [
    ["0", 0, "Cover"],
    ["1", 1, "i"],
    ["2", 2, ""],
    ["3", 3, "92"],
    ["5", 4, "93"]
  ],
  "When page numbers repeat, BookReader keeps the last asserted occurrence."
);

const resolved = helpers.resolveArchiveBookReaderPage(pageMap, 3);
assert.equal(resolved.pageIndex, 3);
assert.equal(resolved.pageNumber, "92");
assert.equal(resolved.pageNumberType, "asserted");
resolved.pageUrl = helpers.buildArchiveBookReaderPageUrl("example-book", resolved);
assert.equal(
  resolved.pageUrl,
  "https://archive.org/details/example-book/page/92/mode/1up"
);

const unasserted = helpers.resolveArchiveBookReaderPage(pageMap, 2);
assert.equal(unasserted.pageIndex, 2);
assert.equal(unasserted.pageNumber, "n2");
assert.equal(unasserted.pageNumberType, "index");

const missingLeaf = helpers.resolveArchiveBookReaderPage(pageMap, 17);
assert.equal(missingLeaf.pageIndex, 17);
assert.equal(missingLeaf.pageNumber, "n17");

const mappedMatches = helpers.mapArchiveInsideMatches([
  {
    text: "… {{{بناء القوي على الضعيف}}} …",
    par: [{ page: 3, boxes: [] }, { page: 5, boxes: [] }]
  }
], "example-book", pageMap);
assert.equal(mappedMatches.length, 1);
assert.equal(mappedMatches[0].pageNumber, "92");
assert.equal(mappedMatches[0].pages.length, 2);
assert.equal(mappedMatches[0].pages[1].pageNumber, "93");
assert.equal(mappedMatches[0].pageUrl, "https://archive.org/details/example-book/page/92/mode/1up");

assert.equal(helpers.getArchivePageResolutionStatus(mappedMatches, { indexed: true }), "resolved");
assert.equal(helpers.getArchivePageResolutionStatus([{
  pages: [{ pageNumberType: "index" }]
}], { indexed: true }), "index_only");
assert.equal(helpers.getArchivePageResolutionStatus([], { indexed: false }), "unindexed");
assert.equal(helpers.getArchivePageResolutionStatus([], { indexed: true }), "no_matches");
assert.equal(helpers.getArchivePageResolutionStatus([], { error: "Search Inside failed" }), "unavailable");
assert.equal(helpers.getArchivePageResolutionStatus([{ pages: [] }], { indexed: true }), "unmapped");

console.log("Internet Archive BookReader page mapping tests passed.");
