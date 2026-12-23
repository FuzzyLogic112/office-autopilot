export async function apiJson(url, options = {}) {
  const resp = await fetch(url, options);
  const text = await resp.text();
  let data = null;
  try {
    data = text ? JSON.parse(text) : {};
  } catch {
    data = { detail: text };
  }
  if (!resp.ok) {
    throw new Error(data.detail || data.error || `请求失败 (${resp.status})`);
  }
  return data;
}

export async function apiPostForm(url, formData) {
  return apiJson(url, { method: "POST", body: formData });
}

export async function pollRun(runId, onUpdate = null, intervalMs = 350, maxWaitMs = 180000) {
  const start = Date.now();
  while (Date.now() - start < maxWaitMs) {
    const rep = await apiJson(`/api/runs/${encodeURIComponent(runId)}`);
    if (onUpdate) onUpdate(rep);
    if (rep.status !== "queued" && rep.status !== "running") {
      return rep;
    }
    await new Promise((r) => setTimeout(r, intervalMs));
  }
  throw new Error("任务轮询超时，请到“运行历史与日志”查看后续状态。");
}

export function downloadUrl(runId, filePath) {
  const name = filePath.split(/[\\/]/).pop();
  return `/api/runs/${encodeURIComponent(runId)}/download/${encodeURIComponent(name)}`;
}

export function bundleUrl(runId) {
  return `/api/runs/${encodeURIComponent(runId)}/bundle.zip`;
}
