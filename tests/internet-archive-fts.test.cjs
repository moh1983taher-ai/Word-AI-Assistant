"use strict";
const assert=require("node:assert/strict");
const fs=require("node:fs");
const path=require("node:path");
const vm=require("node:vm");
const source=fs.readFileSync(path.join(__dirname,"..","src/taskpane/mcp-research-assistant.js"),"utf8");
const start=source.indexOf("  function getLatestResearchQuestionText(messages) {");
const end=source.indexOf("  function buildResearchInput(",start);
assert.ok(start>=0 && end>start,"Archive FTS helper functions must be present");
const ctx={
  URL:URL
};
vm.runInNewContext([
  'const ARCHIVE_FTS_URL="https://archive.org/services/search/beta/page_production/";',
  "const ARCHIVE_FTS_ROWS=10;",
  "const ARCHIVE_FTS_MAX_RESULTS=8;",
  source.slice(start,end),
  "globalThis.helpers={extractArchiveFtsQuery,buildArchiveFtsUrl,normalizeArchiveFtsResponse,formatArchiveFtsContext};"
].join("\n"),ctx);
const h=ctx.helpers;
assert.equal(h.extractArchiveFtsQuery([{role:"user",text:"ابحث في مكتبة أرشيف الإنترنت في كتاب الأقطع شرح مختصر القدوري، عن قاعدة بناء القوي على الضعيف لا يجوز"}]),"قاعدة بناء القوي على الضعيف لا يجوز");
assert.equal(h.extractArchiveFtsQuery([{role:"user",text:"ابحث في الأرشيف عن «بناء القوي على الضعيف» في كتاب الأقطع"}]),'"بناء القوي على الضعيف"');
assert.equal(h.extractArchiveFtsQuery([{role:"user",text:"السلام عليكم"}]),"");
assert.equal(h.extractArchiveFtsQuery([{role:"user",text:"ابحث عن كتاب شرح مختصر القدوري"}]),"",
  "A catalogue-only book lookup must not trigger the slower full-text scan.");
assert.equal(h.extractArchiveFtsQuery([{role:"user",text:"ابحث في الأرشيف عن البناء على الضعيف"}]),"البناء على الضعيف",
  "A passage-like target after \"عن\" should be searched even without the word text or phrase.");
const parsedUrl=new URL(h.buildArchiveFtsUrl('"بناء القوي على الضعيف"',50,0));
assert.equal(parsedUrl.searchParams.get("user_query"),'"بناء القوي على الضعيف"');
assert.equal(parsedUrl.searchParams.get("service_backend"),"fts");
assert.equal(parsedUrl.searchParams.get("hits_per_page"),"10");
assert.equal(parsedUrl.searchParams.get("page"),"1");
assert.equal(parsedUrl.searchParams.get("aggregations"),"false");
const response=h.normalizeArchiveFtsResponse({response:{header:{succeeded:true},body:{hits:{total:42,hits:[
 {fields:{identifier:"al-aqta-sharh",title:"شرح مختصر القدوري",creator:["أبو نصر الأقطع"],file_basename:"Sharh Mukhtasar al-Quduri Vol 2",__href__:"/details/al-aqta-sharh/page/n123/mode/2up"},highlight:{text:["... قاعدة بناء القوي على الضعيف ..."]}},
 {fields:{identifier:"unsafe-match",title:"كتاب آخر",__href__:"https://example.invalid/outside"},highlight:{text:[]}}
]}}}},"قاعدة بناء القوي على الضعيف");
assert.equal(response.total,42);
assert.equal(response.items[0].candidate_text_file,"Sharh Mukhtasar al-Quduri Vol 2_djvu.txt");
assert.equal(response.items[0].match_url,"https://archive.org/details/al-aqta-sharh/page/n123/mode/2up");
assert.equal(response.items[1].match_url,"");
const prompt=h.formatArchiveFtsContext(response);
assert.match(prompt,/Archive\.org FTS/);
assert.match(prompt,/حُوّل رقم الورقة par\[\]\.page إلى فهرس BookReader/);
console.log("Internet Archive FTS precision tests passed.");
