export const appState = {
  capabilities: null,
  actionSchemas: [],
  recipes: [],
  runs: [],
  activeView: "overview",
};

export function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

export function statusLabel(status) {
  const map = {
    queued: "排队中",
    running: "执行中",
    success: "成功",
    partial_success: "部分成功",
    failed: "失败",
    blocked_by_validation: "校验门禁阻断",
    skipped: "已跳过",
  };
  return map[status] || status;
}

export function showToast(msg, isError = false) {
  const root = document.getElementById("toast-root");
  if (!root) return;
  const el = document.createElement("div");
  el.className = isError ? "toast err" : "toast";
  el.textContent = msg;
  root.appendChild(el);
  setTimeout(() => el.remove(), 3500);
}
