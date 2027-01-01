const assert = require("node:assert/strict");
const read = file => require("node:fs").readFileSync(require("node:path").resolve(__dirname,"..",file),"utf8");
const mcp = read("src/taskpane/mcp-research-assistant.js");
assert.match(mcp,/https:\/\/mcp\.shamela\.ws/);
assert.match(mcp,/https:\/\/aljam3\.com\/mcp/);
for (const file of ["webpack.config.js","src/taskpane/taskpane.html","src/taskpane/taskpane.js","src/taskpane/agent-chat-runtime.js","src/taskpane/tool-registry.js","src/taskpane/mcp-research-assistant.js"]) {
    assert.doesNotMatch(read(file),/shamela-word-bridge|ShamelaWordBridge|shamela_direct|search_library|research-tools-library|data-scope-type="library"/,file);
}
