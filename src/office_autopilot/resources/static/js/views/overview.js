import { apiJson, bundleUrl, pollRun } from "../api.js";
import { appState, escapeHtml, showToast, statusLabel } from "../state.js";

const DEMO_CARDS = [
  {
    id: "monthly_report_flow",
    title: "月度经营汇报一键流水线",
    desc: "合并 3 份部门 Excel → 分组汇总 → 生成 Word 月报与 PPT 数据看板（含表格和柱状图）→ 联动导出 PDF。",
  },
  {
    id: "hr_batch_docs_flow",
    title: "人事/行政批量发函制证流",
    desc: "清洗员工名单并自动隔离异常行 → 批量套打 Word 表彰通知书 + 多页 PPT 荣誉证书合集（含徽章插图）。",
  },
  {
    id: "form_collect_flow",
    title: "Word 登记表反向汇总台账",
    desc: "批量扫描多份 Word 登记表 → 抽取字段汇总为 Excel 台账，并自动生成「缺漏汇总」质检页。",
  },
];

export function renderOverviewView(root, ctx) {
  const caps = appState.capabilities || {};
  const recent = (appState.runs || []).slice(0, 8);

  root.innerHTML = `
    <div class="page-header">
      <h1>工作台概览</h1>
      <p>OfficeAutoPilot v2.0.0 · 纯本地离线、零 AI 依赖的 Word / PPT / Excel / PDF 规则自动化工作台。所有任务写入独立运行目录，绝不修改原始文件。</p>
    </div>

    <div class="grid-4" style="margin-bottom:18px;">
      <div class="stat-card">
        <div class="stat-label">核心文档引擎</div>
        <div class="stat-value">${caps.standalone_bundle ? "全内置引擎" : `Python ${escapeHtml(caps.python_version || "-")}`}</div>
        <div class="stat-sub">${caps.standalone_bundle ? `免安装便携版 (Python ${escapeHtml(caps.python_version || "-")}) · 离线解析` : "Excel · Word · PPT 纯离线解析"}</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">LibreOffice 无头转换</div>
        <div class="stat-value">${caps.libreoffice_bundled ? "内置已就绪" : caps.libreoffice_available ? "已就绪" : "未安装"}</div>
        <div class="stat-sub">${caps.libreoffice_bundled ? "已集成便携转换引擎 · 支持 PDF / 旧格式" : caps.libreoffice_available ? "支持 PDF / 旧格式转换" : "仅禁用转 PDF，其余功能正常"}</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">中文字体探测</div>
        <div class="stat-value">${escapeHtml(caps.cjk_font || "默认回退")}</div>
        <div class="stat-sub">${caps.cjk_font_bundled ? "随包内置文泉驿正黑" : "图表与长图中文渲染无乱码"}</div>
      </div>
      <div class="stat-card">
        <div class="stat-label">已存工作流配方</div>
        <div class="stat-value">${(appState.recipes || []).length} 套</div>
        <div class="stat-sub" id="overview-run-count">历史运行记录：${(appState.runs || []).length} 条</div>
      </div>
    </div>

    <div class="panel">
      <div class="panel-title">
        <span>一键试跑内置办公场景（自动生成中文样例文件）</span>
        <button class="btn btn-sm" id="btn-go-pipeline" type="button">前往配方编排</button>
      </div>
      <div class="grid-3">
        ${DEMO_CARDS.map(
          (c) => `
          <div class="stat-card" style="display:flex;flex-direction:column;justify-content:space-between;gap:10px;">
            <div>
              <div style="font-weight:700;margin-bottom:4px;">${escapeHtml(c.title)}</div>
              <div class="field-hint">${escapeHtml(c.desc)}</div>
            </div>
            <div>
              <button class="btn btn-primary btn-sm btn-run-demo" data-id="${escapeHtml(c.id)}" type="button">一键试跑样例</button>
            </div>
          </div>`
        ).join("")}
      </div>
      <div id="demo-result" style="margin-top:14px;"></div>
    </div>

    <div class="panel">
      <div class="panel-title">
        <span>最近运行记录</span>
        <button class="btn btn-sm" id="btn-go-history" type="button">查看全部历史</button>
      </div>
      <div id="overview-recent-host"></div>
    </div>
  `;

  const recentHost = root.querySelector("#overview-recent-host");
  const drawRecent = () => {
    const items = (appState.runs || []).slice(0, 8);
    const cntEl = root.querySelector("#overview-run-count");
    if (cntEl) cntEl.textContent = `历史运行记录：${(appState.runs || []).length} 条`;
    recentHost.innerHTML =
      items.length === 0
        ? `<div class="field-hint">暂无运行记录。你可以点击上方任意“一键试跑样例”立刻体验完整流程。</div>`
        : `<div class="table-wrap">
            <table class="data-table">
              <thead><tr><th>任务 ID</th><th>动作</th><th>状态</th><th>耗时</th><th>操作</th></tr></thead>
              <tbody>
                ${items
                  .map(
                    (r) => `<tr>
                      <td><code>${escapeHtml(r.run_id)}</code></td>
                      <td><code>${escapeHtml(r.action)}</code></td>
                      <td><span class="badge badge-${escapeHtml(r.status)}">${escapeHtml(statusLabel(r.status))}</span></td>
                      <td>${escapeHtml(r.duration_ms || 0)} ms</td>
                      <td>${
                        (r.outputs || []).length > 0
                          ? `<a class="btn btn-sm" href="${bundleUrl(r.run_id)}" download>下载 ZIP</a>`
                          : "-"
                      }</td>
                    </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>`;
  };
  drawRecent();

  root.querySelector("#btn-go-pipeline")?.addEventListener("click", () => ctx.navigateTo("pipeline"));
  root.querySelector("#btn-go-history")?.addEventListener("click", () => ctx.navigateTo("history"));

  const resultHost = root.querySelector("#demo-result");
  root.querySelectorAll(".btn-run-demo").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const id = btn.dataset.id;
      btn.disabled = true;
      btn.textContent = "运行中...";
      try {
        const queued = await apiJson(`/api/samples/run/${encodeURIComponent(id)}`, { method: "POST" });
        const finalRep = await pollRun(queued.run_id, (tick) => ctx.renderRunResultPanel(resultHost, tick));
        ctx.renderRunResultPanel(resultHost, finalRep);
        await ctx.refreshGlobals();
        drawRecent();
        showToast("示例流水线运行完成");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = "一键试跑样例";
      }
    });
  });
}
