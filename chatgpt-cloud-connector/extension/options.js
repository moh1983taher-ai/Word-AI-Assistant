const DEFAULT_RELAY = "http://127.0.0.1:18083";
(async function init() {
  const saved = await chrome.storage.local.get(["relayUrl", "relayToken"]);
  document.getElementById("relayUrl").value = saved.relayUrl || DEFAULT_RELAY;
  document.getElementById("relayToken").value = saved.relayToken || "";
})();
document.getElementById("save").addEventListener("click", async () => {
  const relayUrl = document.getElementById("relayUrl").value.trim().replace(/\/$/, "");
  const relayToken = document.getElementById("relayToken").value.trim();
  const status = document.getElementById("status");
  if ((!/^https:\/\//.test(relayUrl) && relayUrl !== DEFAULT_RELAY) || relayToken.length < 32) {
    status.textContent = "تحقق من عنوان Worker ورمز الربط.";
    return;
  }
  let relayOrigin;
  try { relayOrigin = new URL(relayUrl).origin; }
  catch (_) { status.textContent = "عنوان Worker غير صحيح."; return; }
  const granted = await chrome.permissions.request({ origins: [relayOrigin === DEFAULT_RELAY ? "http://127.0.0.1/*" : relayOrigin + "/*"] });
  if (!granted) { status.textContent = "لم تُمنح الإضافة صلاحية الاتصال بعنوان Worker."; return; }
  await chrome.storage.local.set({ relayUrl, relayToken });
  status.textContent = "حُفظت الإعدادات.";
});