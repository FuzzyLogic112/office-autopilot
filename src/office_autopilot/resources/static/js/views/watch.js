import { apiJson } from "../api.js";
import { escapeHtml, showToast } from "../state.js";

const PARAM_HINTS = {
  "excel.clean": '{"normalize_dates": true, "normalize_numbers": true}',
  "excel.aggregate": '{"group_by": ["部门"], "aggregations": [{"column": "销售额", "func": "sum"}], "include_total_row": true}',
  "docs.batch_replace": '{"rules": [{"find": "2025", "replace": "2026"}]}',
  "pdf.watermark": '{"text": "内部资料 · 仅供内部使用", "opacity": 0.15, "font_size": 48, "angle": 45}',
  "ppt.chart_from_excel": '{"chart_type": "column", "aggregate": "sum", "theme": "slate"}',
  "docs.inspect": "{}",
  pipeline: '{"recipe_id": "hr_batch_docs_flow", "input_key": "roster_excel"}',
};

export function renderWatchView(root, ctx) {
  let data = { rules: [], status: {}, history: [], actions: [], demo_dir: "" };
  let editingId = null;
  let busy = false;

  const load = async () => {
    data = await apiJson("/api/watch");
  };

  const draw = () => {
    const st = data.status || {};
    const actions = data.actions || [];
    root.innerHTML = `
      <div class="page-header">
        <h1>文件夹监控自动跑</h1>
        <p>把文件丢进监控文件夹，后台按 SHA-256 指纹自动去重处理并归档/隔离：支持 Excel 清洗与汇总、Word/PPT 替换、PDF 水印、Excel→图表 PPT、文档检查与 YAML 工作流配方。</p>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>监控服务状态</span>
          <span class="chip ${st.running ? "ok" : ""}">${st.running ? "后台轮询运行中" : "后台轮询未启动"}</span>
        </div>
        <div class="file-chips" style="margin-bottom:12px;">
          <span class="chip">规则 ${st.rules_total ?? 0} 条（启用 ${st.rules_enabled ?? 0}）</span>
          <span class="chip">上次扫描 ${escapeHtml(st.last_scan || "尚未扫描")}</span>
          <span class="chip">数据目录 ${escapeHtml(st.data_dir || "")}</span>
        </div>
        <div class="btn-row">
          <button id="w-start" class="btn btn-primary" type="button">启动后台轮询</button>
          <button id="w-stop" class="btn" type="button">停止轮询</button>
          <button id="w-scan" class="btn" type="button">立即扫描全部启用规则</button>
          <button id="w-preset" class="btn" type="button">一键创建示例规则</button>
          <button id="w-refresh" class="btn" type="button">刷新</button>
        </div>
      </div>

      <div class="panel">
        <div class="panel-title"><span>规则列表（${data.rules.length} 条）</span></div>
        ${
          data.rules.length === 0
            ? `<div class="field-hint">暂无监控规则。可以点击「一键创建示例规则」快速体验，或在下方添加规则。</div>`
            : `<div class="table-wrap"><table class="data-table">
                <thead><tr><th>名称</th><th>动作</th><th>监控目录 → 输出目录</th><th>通配 / 间隔</th><th>启用</th><th>操作</th></tr></thead>
                <tbody>
                  ${data.rules
                    .map((r) => {
                      const act = actions.find((a) => a.value === r.action);
                      return `<tr>
                        <td><strong>${escapeHtml(r.name)}</strong><div class="field-hint"><code>${escapeHtml(r.id)}</code></div></td>
                        <td><code>${escapeHtml(r.action)}</code><div class="field-hint">${escapeHtml(act?.label || "")}</div></td>
                        <td style="white-space:normal;max-width:340px;"><code>${escapeHtml(r.watch_dir)}</code><br/>→ <code>${escapeHtml(r.output_dir)}</code></td>
                        <td>${escapeHtml(r.file_glob)}<div class="field-hint">每 ${escapeHtml(r.interval_sec)} 秒</div></td>
                        <td>${r.enabled ? `<span class="chip ok">启用</span>` : `<span class="chip">停用</span>`}</td>
                        <td>
                          <div class="btn-row" style="margin:0;">
                            <button class="btn btn-sm w-rule-scan" data-id="${escapeHtml(r.id)}" type="button">立即扫描</button>
                            <button class="btn btn-sm w-rule-edit" data-id="${escapeHtml(r.id)}" type="button">编辑</button>
                            <button class="btn btn-sm btn-danger w-rule-del" data-id="${escapeHtml(r.id)}" type="button">删除</button>
                          </div>
                        </td>
                      </tr>`;
                    })
                    .join("")}
                </tbody>
              </table></div>`
        }
      </div>

      <div class="panel">
        <div class="panel-title"><span>${editingId ? `编辑规则 · ${escapeHtml(editingId)}` : "添加监控规则"}</span></div>
        <div class="form-grid">
          <div class="field"><label>规则名称</label><input id="wr-name" type="text" placeholder="例如：合同 PDF 加水印" /></div>
          <div class="field"><label>监控动作</label>
            <select id="wr-action">
              ${actions.map((a) => `<option value="${escapeHtml(a.value)}">${escapeHtml(a.label)}（${escapeHtml(a.value)}）</option>`).join("")}
            </select>
          </div>
          <div class="field full"><label>监控目录 watch_dir *（本机绝对路径）</label><input id="wr-watch" type="text" placeholder="/path/to/inbox" /></div>
          <div class="field full"><label>输出目录 output_dir *（本机绝对路径）</label><input id="wr-out" type="text" placeholder="/path/to/outputs" /></div>
          <div class="field"><label>归档目录 archive_dir（可选，成功后移走源文件）</label><input id="wr-archive" type="text" /></div>
          <div class="field"><label>错误隔离目录 error_dir（可选）</label><input id="wr-error" type="text" /></div>
          <div class="field"><label>文件通配（如 *.pdf 或 *.xlsx;*.csv）</label><input id="wr-glob" type="text" value="*.*" /></div>
          <div class="field"><label>轮询间隔（秒，≥2）</label><input id="wr-interval" type="number" min="2" value="5" /></div>
          <div class="field full"><label>动作参数（JSON，按动作类型填写）</label>
            <textarea id="wr-params" class="mono" rows="4">{}</textarea>
            <div class="field-hint" id="wr-hint"></div>
          </div>
          <div class="field full">
            <label class="checkbox-row"><input id="wr-enabled" type="checkbox" checked /><span>启用该规则</span></label>
          </div>
        </div>
        <div class="btn-row">
          <button id="wr-save" class="btn btn-primary" type="button">${editingId ? "保存修改" : "添加规则"}</button>
          ${editingId ? `<button id="wr-cancel" class="btn" type="button">取消编辑</button>` : ""}
        </div>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>最近事件历史（${data.history.length} 条）</span>
          <button id="w-clear-hist" class="btn btn-sm" type="button">清空历史</button>
        </div>
        ${
          data.history.length === 0
            ? `<div class="field-hint">暂无处理记录。</div>`
            : `<div class="table-wrap"><table class="data-table">
                <thead><tr><th>时间</th><th>规则</th><th>文件</th><th>状态</th><th>详情 / 输出</th></tr></thead>
                <tbody>
                  ${data.history
                    .slice(0, 30)
                    .map(
                      (e) => `<tr>
                        <td>${escapeHtml(e.time)}</td>
                        <td>${escapeHtml(e.rule_name || e.rule_id)}</td>
                        <td><code>${escapeHtml(e.filename)}</code></td>
                        <td><span class="badge badge-${escapeHtml(e.status === "ok" ? "success" : e.status === "error" ? "failed" : "skipped")}">${escapeHtml(e.status)}</span></td>
                        <td style="white-space:normal;max-width:420px;">${escapeHtml(e.detail || "")}${
                          e.output ? `<div class="field-hint">输出：${escapeHtml(e.output)}</div>` : ""
                        }${e.archived ? `<div class="field-hint">已归档：${escapeHtml(e.archived)}</div>` : ""}${
                          e.quarantined ? `<div class="field-hint">已隔离：${escapeHtml(e.quarantined)}</div>` : ""
                        }</td>
                      </tr>`
                    )
                    .join("")}
                </tbody>
              </table></div>`
        }
      </div>
    `;

    const actionSel = root.querySelector("#wr-action");
    const hintEl = root.querySelector("#wr-hint");
    const paramsEl = root.querySelector("#wr-params");
    const updateHint = () => {
      const a = actionSel.value;
      hintEl.innerHTML = `示例参数：<code>${escapeHtml(PARAM_HINTS[a] || "{}")}</code>`;
    };
    actionSel?.addEventListener("change", updateHint);
    updateHint();

    if (editingId) {
      const r = data.rules.find((x) => x.id === editingId);
      if (r) {
        root.querySelector("#wr-name").value = r.name || "";
        actionSel.value = r.action || actions[0]?.value || "";
        root.querySelector("#wr-watch").value = r.watch_dir || "";
        root.querySelector("#wr-out").value = r.output_dir || "";
        root.querySelector("#wr-archive").value = r.archive_dir || "";
        root.querySelector("#wr-error").value = r.error_dir || "";
        root.querySelector("#wr-glob").value = r.file_glob || "*.*";
        root.querySelector("#wr-interval").value = r.interval_sec || 5;
        root.querySelector("#wr-enabled").checked = r.enabled !== false;
        paramsEl.value = JSON.stringify(r.action_params || {}, null, 2);
        updateHint();
      }
    }

    const act = async (fn, okMsg) => {
      if (busy) return;
      busy = true;
      try {
        await fn();
        await load();
        draw();
        if (okMsg) showToast(okMsg);
      } catch (err) {
        showToast(err.message, true);
      } finally {
        busy = false;
      }
    };

    root.querySelector("#w-start")?.addEventListener("click", () =>
      act(async () => {
        await apiJson("/api/watch/start", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" });
      }, "后台轮询已启动")
    );
    root.querySelector("#w-stop")?.addEventListener("click", () =>
      act(async () => {
        await apiJson("/api/watch/stop", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" });
      }, "后台轮询已停止")
    );
    root.querySelector("#w-scan")?.addEventListener("click", () =>
      act(async () => {
        const res = await apiJson("/api/watch/scan", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" });
        showToast(`扫描完成：处理 ${res.processed}，失败 ${res.errors}，跳过 ${res.skipped}，未变化 ${res.unchanged}`);
      })
    );
    root.querySelector("#w-preset")?.addEventListener("click", () =>
      act(async () => {
        await apiJson("/api/watch/preset", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" });
      }, "已创建示例监控规则")
    );
    root.querySelector("#w-refresh")?.addEventListener("click", () => act(async () => {}, "已刷新"));
    root.querySelector("#w-clear-hist")?.addEventListener("click", () =>
      act(async () => {
        await apiJson("/api/watch/history", { method: "DELETE" });
      }, "历史已清空")
    );

    root.querySelectorAll(".w-rule-scan").forEach((b) =>
      b.addEventListener("click", () =>
        act(async () => {
          const res = await apiJson("/api/watch/scan", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ id: b.dataset.id }),
          });
          showToast(`扫描完成：处理 ${res.processed}，失败 ${res.errors}`);
        })
      )
    );
    root.querySelectorAll(".w-rule-edit").forEach((b) =>
      b.addEventListener("click", () => {
        editingId = b.dataset.id;
        draw();
      })
    );
    root.querySelectorAll(".w-rule-del").forEach((b) =>
      b.addEventListener("click", () =>
        act(async () => {
          await apiJson(`/api/watch/rules/${encodeURIComponent(b.dataset.id)}`, { method: "DELETE" });
          if (editingId === b.dataset.id) editingId = null;
        }, "规则已删除")
      )
    );
    root.querySelector("#wr-cancel")?.addEventListener("click", () => {
      editingId = null;
      draw();
    });
    root.querySelector("#wr-save")?.addEventListener("click", () => {
      let action_params;
      try {
        action_params = JSON.parse(paramsEl.value || "{}");
      } catch (err) {
        return showToast(`动作参数不是合法 JSON：${err.message}`, true);
      }
      const payload = {
        name: root.querySelector("#wr-name").value.trim(),
        action: actionSel.value,
        watch_dir: root.querySelector("#wr-watch").value.trim(),
        output_dir: root.querySelector("#wr-out").value.trim(),
        archive_dir: root.querySelector("#wr-archive").value.trim(),
        error_dir: root.querySelector("#wr-error").value.trim(),
        file_glob: root.querySelector("#wr-glob").value.trim() || "*.*",
        interval_sec: Number(root.querySelector("#wr-interval").value || 5),
        action_params,
        enabled: root.querySelector("#wr-enabled").checked,
      };
      if (!payload.watch_dir || !payload.output_dir) return showToast("请填写监控目录与输出目录", true);
      act(async () => {
        if (editingId) {
          await apiJson(`/api/watch/rules/${encodeURIComponent(editingId)}`, {
            method: "PUT",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(payload),
          });
          editingId = null;
        } else {
          await apiJson("/api/watch/rules", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(payload),
          });
        }
      }, editingId ? "规则已更新" : "规则已添加");
    });
  };

  load()
    .then(draw)
    .catch((err) => {
      root.innerHTML = `<div class="alert alert-danger">加载文件夹监控失败：${escapeHtml(err.message)}</div>`;
    });
}
