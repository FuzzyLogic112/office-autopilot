import { apiJson, bundleUrl, downloadUrl } from "./api.js";
import { appState, escapeHtml, showToast, statusLabel } from "./state.js";
import { mountThemeStudio } from "./theme.js";
import { renderDocsView } from "./views/docs.js";
import { renderExcelView } from "./views/excel.js";
import { renderHistoryView } from "./views/history.js";
import { renderOverviewView } from "./views/overview.js";
import { renderPdfView } from "./views/pdf.js";
import { renderPipelineView } from "./views/pipeline.js";
import { renderTemplateView } from "./views/template.js";
import { renderWatchView } from "./views/watch.js";

const VIEWS = {
  overview: { fn: renderOverviewView, title: "工作台概览" },
  excel: { fn: renderExcelView, title: "Excel 批处理中心" },
  template: { fn: renderTemplateView, title: "模板批量生成" },
  docs: { fn: renderDocsView, title: "Word & PPT 批量工具" },
  pdf: { fn: renderPdfView, title: "PDF 工具箱" },
  pipeline: { fn: renderPipelineView, title: "工作流配方" },
  watch: { fn: renderWatchView, title: "文件夹监控自动跑" },
  history: { fn: renderHistoryView, title: "运行历史与日志" },
};

function setupPreviewModal() {
  const backdrop = document.getElementById("preview-modal-backdrop");
  const closeBtn = document.getElementById("btn-close-preview");
  const close = () => backdrop?.classList.remove("open");
  closeBtn?.addEventListener("click", close);
  backdrop?.addEventListener("click", (e) => {
    if (e.target === backdrop) close();
  });
  window.addEventListener("keydown", (e) => {
    if (e.key === "Escape") close();
  });
}

export async function openTablePreviewModal(runId, filename, sheetName = null) {
  const backdrop = document.getElementById("preview-modal-backdrop");
  const titleEl = document.getElementById("preview-modal-title");
  const bodyEl = document.getElementById("preview-modal-body");
  if (!backdrop || !bodyEl) return;

  titleEl.textContent = `表格在线预览 · ${filename}`;
  bodyEl.innerHTML = `<div class="field-hint">正在读取前 25 行数据...</div>`;
  backdrop.classList.add("open");

  try {
    const qs = sheetName ? `?sheet_name=${encodeURIComponent(sheetName)}` : "";
    const data = await apiJson(`/api/runs/${encodeURIComponent(runId)}/preview/${encodeURIComponent(filename)}${qs}`);
    const cols = data.columns || [];
    const rows = data.sample_rows || [];
    const sheets = data.sheet_names || [];

    bodyEl.innerHTML = `
      <div class="sub-row" style="justify-content:space-between;margin-bottom:10px;">
        <div class="field-hint">共 <strong>${escapeHtml(data.total_rows)}</strong> 行 · 当前预览前 ${rows.length} 行</div>
        ${
          sheets.length > 1
            ? `<select id="prev-sheet-sel" style="max-width:220px;">
                ${sheets
                  .map(
                    (s) =>
                      `<option value="${escapeHtml(s)}" ${s === data.selected_sheet ? "selected" : ""}>工作表：${escapeHtml(s)}</option>`
                  )
                  .join("")}
              </select>`
            : ""
        }
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr>${cols.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead>
          <tbody>
            ${
              rows.length === 0
                ? `<tr><td colspan="${Math.max(1, cols.length)}" class="field-hint">当前工作表暂无数据行</td></tr>`
                : rows
                    .map((r) => `<tr>${cols.map((c) => `<td>${escapeHtml(r[c] ?? "")}</td>`).join("")}</tr>`)
                    .join("")
            }
          </tbody>
        </table>
      </div>
    `;

    bodyEl.querySelector("#prev-sheet-sel")?.addEventListener("change", (e) => {
      openTablePreviewModal(runId, filename, e.target.value);
    });
  } catch (err) {
    bodyEl.innerHTML = `<div class="alert alert-danger">${escapeHtml(err.message)}</div>`;
  }
}

export function openImageLightbox(url, caption) {
  const backdrop = document.getElementById("preview-modal-backdrop");
  const titleEl = document.getElementById("preview-modal-title");
  const bodyEl = document.getElementById("preview-modal-body");
  if (!backdrop || !bodyEl) return;
  titleEl.textContent = `图片预览 · ${caption}`;
  bodyEl.innerHTML = `<img src="${escapeHtml(url)}" alt="${escapeHtml(caption)}" />`;
  backdrop.classList.add("open");
}

export function renderRunResultPanel(container, report) {
  if (!report) {
    container.innerHTML = "";
    return;
  }
  const outputs = (report.outputs || []).filter((p) => !p.endsWith(".zip"));
  const pngOutputs = outputs.filter((p) => p.toLowerCase().endsWith(".png"));
  const hasZip = (report.outputs || []).length > 0;
  const warnings = report.warnings || [];
  const steps = report.step_reports || [];
  const files = report.files || [];
  const metricEntries = Object.entries(report.metrics || {});

  container.innerHTML = `
    <div class="panel">
      <div class="panel-title">
        <span>任务结果 · <code>${escapeHtml(report.action)}</code></span>
        <span class="badge badge-${escapeHtml(report.status)}">${escapeHtml(statusLabel(report.status))}</span>
      </div>
      <div class="field-hint">
        任务编号：<code>${escapeHtml(report.run_id)}</code> · 耗时：${escapeHtml(report.duration_ms || 0)} ms
      </div>
      ${
        metricEntries.length > 0
          ? `<div class="file-chips" style="margin-top:10px;">
              ${metricEntries
                .map(([k, v]) => `<span class="chip">${escapeHtml(k)}: ${escapeHtml(String(v))}</span>`)
                .join("")}
            </div>`
          : ""
      }
      ${report.error ? `<div class="alert alert-danger">${escapeHtml(report.error)}</div>` : ""}
      ${
        steps.length > 0
          ? `<div style="margin-top:14px;">
              <strong>步骤执行明细</strong>
              <div class="table-wrap" style="margin-top:6px;">
                <table class="data-table">
                  <thead><tr><th>步骤</th><th>动作</th><th>状态</th><th>产物数</th></tr></thead>
                  <tbody>
                    ${steps
                      .map(
                        (s) => `<tr>
                          <td>${escapeHtml(s.label || s.step_id)}</td>
                          <td><code>${escapeHtml(s.action)}</code></td>
                          <td><span class="badge badge-${escapeHtml(s.status)}">${escapeHtml(statusLabel(s.status))}</span></td>
                          <td>${(s.outputs || []).length}</td>
                        </tr>`
                      )
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>`
          : ""
      }
      ${
        files.length > 0
          ? `<div style="margin-top:14px;">
              <strong>逐文件处理状态与预检明细（${files.length} 项）</strong>
              <div class="table-wrap" style="margin-top:6px;">
                <table class="data-table">
                  <thead><tr><th>输入文件 / 对象</th><th>状态</th><th>详情 / 命中片段</th></tr></thead>
                  <tbody>
                    ${files
                      .slice(0, 50)
                      .map((f) => {
                        const meta = f.meta || {};
                        const parts = [];
                        if (meta.hits !== undefined) parts.push(`命中 ${meta.hits} 处`);
                        if (meta.rows !== undefined) parts.push(`${meta.rows} 行`);
                        if (meta.slides !== undefined) parts.push(`${meta.slides} 页`);
                        if (meta.pages !== undefined) parts.push(`${meta.pages} 页`);
                        if (Array.isArray(meta.snippets) && meta.snippets.length > 0) {
                          parts.push("片段：" + meta.snippets.slice(0, 3).join(" | "));
                        }
                        if (f.error) parts.push(f.error);
                        return `<tr>
                          <td><code>${escapeHtml(f.input_name)}</code></td>
                          <td><span class="badge badge-${escapeHtml(f.status)}">${escapeHtml(statusLabel(f.status))}</span></td>
                          <td style="white-space:normal;max-width:460px;">${escapeHtml(parts.join(" · ") || "-")}</td>
                        </tr>`;
                      })
                      .join("")}
                  </tbody>
                </table>
              </div>
            </div>`
          : ""
      }
      ${
        outputs.length > 0
          ? `<div style="margin-top:14px;">
              <strong>生成文件下载与在线预览（原文件只读保护）</strong>
              <div class="btn-row">
                ${
                  hasZip
                    ? `<a class="btn btn-primary btn-sm" href="${bundleUrl(report.run_id)}" download>打包下载全部 (ZIP)</a>`
                    : ""
                }
                ${outputs
                  .slice(0, 12)
                  .map((p) => {
                    const name = p.split(/[\\/]/).pop();
                    const isTable = /\.(xlsx|xlsm|csv)$/i.test(name);
                    return `
                      <a class="btn btn-sm" href="${downloadUrl(report.run_id, p)}" download>${escapeHtml(name)}</a>
                      ${
                        isTable
                          ? `<button type="button" class="btn btn-sm btn-preview-table" data-run="${escapeHtml(report.run_id)}" data-file="${escapeHtml(name)}">预览表格</button>`
                          : ""
                      }
                    `;
                  })
                  .join("")}
              </div>
              ${
                pngOutputs.length > 0
                  ? `<div class="thumb-grid">
                      ${pngOutputs
                        .slice(0, 8)
                        .map((p) => {
                          const name = p.split(/[\\/]/).pop();
                          const u = downloadUrl(report.run_id, p);
                          return `<div class="thumb-card" data-img="${escapeHtml(u)}" data-cap="${escapeHtml(name)}">
                            <img src="${escapeHtml(u)}" alt="${escapeHtml(name)}" loading="lazy" />
                            <div class="thumb-caption">${escapeHtml(name)}</div>
                          </div>`;
                        })
                        .join("")}
                    </div>`
                  : ""
              }
            </div>`
          : ""
      }
      ${
        warnings.length > 0
          ? `<div class="alert alert-warn" style="margin-top:12px;">
              <strong>提醒与警告（${warnings.length} 条）</strong>
              <ul style="margin:6px 0 0;padding-left:18px;">
                ${warnings
                  .slice(0, 10)
                  .map((w) => `<li><code>[${escapeHtml(w.code)}]</code> ${escapeHtml(w.message)}</li>`)
                  .join("")}
              </ul>
            </div>`
          : ""
      }
    </div>
  `;

  container.querySelectorAll(".btn-preview-table").forEach((btn) => {
    btn.addEventListener("click", () => openTablePreviewModal(btn.dataset.run, btn.dataset.file));
  });
  container.querySelectorAll(".thumb-card").forEach((card) => {
    card.addEventListener("click", () => openImageLightbox(card.dataset.img, card.dataset.cap));
  });
}

export async function refreshGlobals() {
  const [caps, schemaData, recData, runData] = await Promise.all([
    apiJson("/api/system/capabilities"),
    apiJson("/api/actions/schema"),
    apiJson("/api/pipelines"),
    apiJson("/api/runs?limit=50"),
  ]);
  appState.capabilities = caps;
  appState.actionSchemas = schemaData.actions || [];
  appState.recipes = recData.recipes || [];
  appState.runs = runData.runs || [];

  const envEl = document.getElementById("env-mini");
  if (envEl) {
    const loText = caps.libreoffice_bundled
      ? "内置便携版已就绪"
      : caps.libreoffice_available
        ? "已就绪"
        : "未检测到（仅禁用 Office→PDF）";
    envEl.innerHTML = `v${escapeHtml(caps.version || "2.0.0")} · Python ${escapeHtml(caps.python_version)}<br/>LibreOffice：${loText}<br/>字体：${escapeHtml(caps.cjk_font || "默认回退")}${caps.cjk_font_bundled ? "（内置）" : ""}`;
  }
}

export function navigateTo(viewName) {
  const entry = VIEWS[viewName] || VIEWS.overview;
  appState.activeView = VIEWS[viewName] ? viewName : "overview";
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === appState.activeView);
  });
  const crumb = document.getElementById("topbar-crumb");
  if (crumb) crumb.textContent = entry.title;

  const root = document.getElementById("view-root");
  root.classList.remove("view-container");
  void root.offsetWidth;
  root.classList.add("view-container");
  root.innerHTML = "";
  entry.fn(root, { renderRunResultPanel, navigateTo, refreshGlobals, openTablePreviewModal });
}

async function boot() {
  mountThemeStudio();
  setupPreviewModal();
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => navigateTo(btn.dataset.view));
  });
  try {
    await refreshGlobals();
    navigateTo("overview");
  } catch (err) {
    showToast(`初始化失败：${err.message}`, true);
  }
}

boot();
