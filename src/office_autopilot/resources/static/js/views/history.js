import { apiJson, bundleUrl, downloadUrl } from "../api.js";
import { appState, escapeHtml, showToast, statusLabel } from "../state.js";

export function renderHistoryView(root, ctx) {
  const draw = () => {
    const runs = appState.runs || [];
    root.innerHTML = `
      <div class="page-header">
        <h1>运行历史与审计日志</h1>
        <p>所有历史任务均持久化在本地 <code>runs/</code> 目录（重启软件不丢失），支持追溯警告、重新下载或清理。</p>
      </div>
      <div class="panel">
        <div class="panel-title">
          <span>历史记录（${runs.length} 条）</span>
          <button id="btn-refresh-runs" class="btn btn-sm" type="button">刷新列表</button>
        </div>
        ${
          runs.length === 0
            ? `<div class="field-hint">暂无历史运行记录。</div>`
            : `<div class="table-wrap">
                <table class="data-table">
                  <thead><tr><th>任务 ID</th><th>动作</th><th>状态</th><th>耗时 / 警告</th><th>操作</th></tr></thead>
                  <tbody>
                    ${runs
                      .map((r) => {
                        const shortId = (r.run_id || "").length > 18 ? `${r.run_id.slice(9)}` : r.run_id;
                        const warnCnt = (r.warnings || []).length;
                        return `<tr>
                          <td><code title="${escapeHtml(r.run_id)}">${escapeHtml(shortId)}</code></td>
                          <td><code>${escapeHtml(r.action)}</code></td>
                          <td><span class="badge badge-${escapeHtml(r.status)}">${escapeHtml(statusLabel(r.status))}</span></td>
                          <td>${escapeHtml(r.duration_ms || 0)} ms${warnCnt > 0 ? ` · ${warnCnt} 警告` : ""}</td>
                          <td class="actions-cell">
                            <div class="btn-group">
                              <button class="btn btn-sm btn-inspect-run" data-id="${escapeHtml(r.run_id)}" type="button">详情</button>
                              ${
                                (r.outputs || []).length > 0
                                  ? `<a class="btn btn-sm" href="${bundleUrl(r.run_id)}" download>ZIP</a>`
                                  : ""
                              }
                              <button class="btn btn-sm btn-danger btn-del-run" data-id="${escapeHtml(r.run_id)}" type="button">删除</button>
                            </div>
                          </td>
                        </tr>`;
                      })
                      .join("")}
                  </tbody>
                </table>
              </div>`
        }
      </div>
      <div id="history-detail"></div>
    `;

    root.querySelector("#btn-refresh-runs").addEventListener("click", async () => {
      await ctx.refreshGlobals();
      draw();
      showToast("运行历史已刷新");
    });

    const detailHost = root.querySelector("#history-detail");
    root.querySelectorAll(".btn-inspect-run").forEach((b) => {
      b.addEventListener("click", async () => {
        try {
          const rep = await apiJson(`/api/runs/${encodeURIComponent(b.dataset.id)}`);
          ctx.renderRunResultPanel(detailHost, rep);
        } catch (err) {
          showToast(err.message, true);
        }
      });
    });

    root.querySelectorAll(".btn-del-run").forEach((b) => {
      b.addEventListener("click", async () => {
        try {
          await apiJson(`/api/runs/${encodeURIComponent(b.dataset.id)}`, { method: "DELETE" });
          await ctx.refreshGlobals();
          draw();
          showToast("已删除运行记录与本地输出目录");
        } catch (err) {
          showToast(err.message, true);
        }
      });
    });
  };

  draw();
}
