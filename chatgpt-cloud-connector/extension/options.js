const DEFAULT_RELAY = "http://127.0.0.1:18083";
(async function init() {
  const saved = await chrome.storage.local.get(["relayUrl", "relayToken"]);
  document.getElementById("relayUrl").value = DEFAULT_RELAY;
  document.getElementById("relayToken").value = String(saved.relayUrl || "").replace(/\/$/, "") === DEFAULT_RELAY ? saved.relayToken || "" : "";
})();
document.getElementById("save").addEventListener("click", async () => {
  const relayToken = document.getElementById("relayToken").value.trim();
  const status = document.getElementById("status");
  if (relayToken.length < 32) {
    status.textContent = "تحقق من رمز الربط المحلي.";
    return;
  }
  try {
    const response = await fetch(DEFAULT_RELAY + "/v1/status", {
      headers: { Authorization: "Bearer " + relayToken }, redirect: "error"
    });
    if (!response.ok) throw new Error("HTTP " + response.status);
    await chrome.storage.local.set({ relayUrl: DEFAULT_RELAY, relayToken });
    status.textContent = "حُفظت الإعدادات وتم الاتصال بالخادم المحلي.";
  } catch (error) {
    status.textContent = "تعذر الاتصال بالخادم المحلي؛ تحقق من تشغيله وصحة الرمز: " + error.message;
  }
});
