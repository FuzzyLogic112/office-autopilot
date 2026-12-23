import { apiJson, apiPostForm, pollRun } from "../api.js";
import { renderSchemaForm } from "../schema_form.js";
import { appState, escapeHtml, showToast } from "../state.js";

export function renderPipelineView(root, ctx) {
  let selectedId = appState.recipes[0]?.id || null;
  let subMode = "run"; // run | edit | yaml
  let draftSpec = null;

  const getSelectedRecipe = () => appState.recipes.find((r) => r.id === selectedId) || appState.recipes[0] || null;

  const buildRefOptions = (spec, beforeStepIndex) => {
    const refs = [];
    Object.keys(spec.inputs || {}).forEach((k) => refs.push(`\${inputs.${k}}`));
    (spec.steps || []).slice(0, beforeStepIndex).forEach((s) => {
      if (s.id) {
        refs.push(`\${steps.${s.id}.primary_output}`);
        refs.push(`\${steps.${s.id}.outputs}`);
      }
    });
    return refs;
  };

  const draw = () => {
    const rec = getSelectedRecipe();
    if (rec && !draftSpec) {
      draftSpec = structuredClone(rec.spec);
    }

    root.innerHTML = `
      <div class="page-header">
        <h1>工作流配方（跨三件套一键复跑）</h1>
        <p>把固定重复的多步操作保存为声明式配方。支持可视化增删步骤，也支持随时切换 YAML 源码导入导出。</p>
      </div>

      <div class="panel">
        <div class="panel-title">
          <span>选择或新建配方</span>
          <button id="btn-new-recipe" class="btn btn-sm" type="button">+ 新建自定义配方</button>
        </div>
        <div class="file-chips" id="recipe-list">
          ${(appState.recipes || [])
            .map(
              (r) => `
              <button class="btn btn-sm ${r.id === selectedId ? "btn-primary" : ""}" data-id="${escapeHtml(r.id)}" type="button">
                ${r.builtin ? "[内置] " : "[自定义] "}${escapeHtml(r.name)} (${r.step_count}步)
              </button>`
            )
            .join("")}
        </div>
      </div>

      <div class="tab-bar">
        <button class="tab-btn ${subMode === "run" ? "active" : ""}" data-m="run" type="button">运行当前配方</button>
        <button class="tab-btn ${subMode === "edit" ? "active" : ""}" data-m="edit" type="button">可视化步骤编排</button>
        <button class="tab-btn ${subMode === "yaml" ? "active" : ""}" data-m="yaml" type="button">YAML 源码 / 导入导出</button>
      </div>

      <div id="pipe-body"></div>
      <div id="pipe-result"></div>
    `;

    root.querySelectorAll("#recipe-list button").forEach((b) => {
      b.addEventListener("click", () => {
        selectedId = b.dataset.id;
        draftSpec = structuredClone(getSelectedRecipe().spec);
        draw();
      });
    });

    root.querySelector("#btn-new-recipe").addEventListener("click", () => {
      selectedId = null;
      subMode = "edit";
      draftSpec = {
        version: "1.0",
        id: `custom_flow_${Date.now().toString().slice(-4)}`,
        name: "我的自动化流程",
        description: "自定义跨文档处理流水线",
        inputs: {
          source_files: { type: "file_list", accept: [".xlsx"], label: "输入 Excel 文件", required: true },
        },
        steps: [
          {
            id: "step_1",
            label: "合并表格",
            action: "excel.merge",
            on_partial_success: "stop",
            fail_on_anomalies: false,
            optional_if_no_libreoffice: false,
            params: { files: "${inputs.source_files}", align: "union", add_source_cols: true },
          },
        ],
      };
      draw();
    });

    root.querySelectorAll(".tab-btn").forEach((b) => {
      b.addEventListener("click", () => {
        subMode = b.dataset.m;
        draw();
      });
    });

    const body = root.querySelector("#pipe-body");
    const resHost = root.querySelector("#pipe-result");

    if (!draftSpec) {
      body.innerHTML = `<div class="panel">请先选择一个配方或点击“新建自定义配方”。</div>`;
      return;
    }

    if (subMode === "run") {
      if (!rec) {
        body.innerHTML = `<div class="panel">请先在“可视化步骤编排”或“YAML 源码”中保存该新建配方后再运行。</div>`;
        return;
      }
      const inputsEntries = Object.entries(rec.spec.inputs || {});
      body.innerHTML = `
        <div class="panel">
          <div class="panel-title">
            <span>${escapeHtml(rec.name)}</span>
            <span class="chip">${(rec.spec.steps || []).length} 个顺序步骤</span>
          </div>
          <p class="field-hint" style="margin-top:0;">${escapeHtml(rec.description || "")}</p>
          <div class="form-grid" style="margin-top:12px;">
            ${inputsEntries
              .map(([k, spec]) => {
                if (spec.type === "string") {
                  return `<div class="field">
                    <label>${escapeHtml(spec.label || k)}${spec.required ? " *" : ""}</label>
                    <input class="p-str-in" data-key="${escapeHtml(k)}" type="text" value="${escapeHtml(spec.default || "")}" />
                  </div>`;
                }
                const mult = spec.type === "file_list" ? "multiple" : "";
                const acc = (spec.accept || []).join(",");
                return `<div class="field">
                  <label>${escapeHtml(spec.label || k)}${spec.required ? " *" : ""}</label>
                  <input class="p-file-in" data-key="${escapeHtml(k)}" type="file" accept="${escapeHtml(acc)}" ${mult} />
                </div>`;
              })
              .join("")}
            <div class="field">
              <label>附带图片素材 / 图片 ZIP 包（可选）</label>
              <input id="p-assets" type="file" accept=".png,.jpg,.jpeg,.zip" multiple />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run-pipe" class="btn btn-primary" type="button">执行完整流水线</button>
            ${
              rec.builtin
                ? `<button id="btn-run-sample" class="btn" type="button">用内置样例一键试跑</button>`
                : `<button id="btn-del-pipe" class="btn btn-danger" type="button">删除该自定义配方</button>`
            }
          </div>
        </div>
      `;

      body.querySelector("#btn-run-pipe").addEventListener("click", async (e) => {
        const fd = new FormData();
        const strMap = {};
        body.querySelectorAll(".p-str-in").forEach((inp) => {
          strMap[inp.dataset.key] = inp.value;
        });
        fd.append("string_inputs_json", JSON.stringify(strMap));
        body.querySelectorAll(".p-file-in").forEach((inp) => {
          Array.from(inp.files || []).forEach((f) => fd.append(inp.dataset.key, f));
        });
        Array.from(body.querySelector("#p-assets").files || []).forEach((f) => fd.append("assets", f));

        const btn = e.currentTarget;
        btn.disabled = true;
        btn.textContent = "流水线执行中...";
        try {
          const queued = await apiPostForm(`/api/pipelines/${encodeURIComponent(rec.id)}/run`, fd);
          const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
          ctx.renderRunResultPanel(resHost, rep);
          await ctx.refreshGlobals();
          showToast(rep.status === "success" ? "流水线全部步骤完成" : `流水线结束：${rep.status}`, rep.status === "failed");
        } catch (err) {
          showToast(err.message, true);
        } finally {
          btn.disabled = false;
          btn.textContent = "执行完整流水线";
        }
      });

      body.querySelector("#btn-run-sample")?.addEventListener("click", async (e) => {
        const btn = e.currentTarget;
        btn.disabled = true;
        btn.textContent = "试跑中...";
        try {
          const queued = await apiJson(`/api/samples/run/${encodeURIComponent(rec.id)}`, { method: "POST" });
          const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
          ctx.renderRunResultPanel(resHost, rep);
          await ctx.refreshGlobals();
          showToast("样例流水线运行完成");
        } catch (err) {
          showToast(err.message, true);
        } finally {
          btn.disabled = false;
          btn.textContent = "用内置样例一键试跑";
        }
      });

      body.querySelector("#btn-del-pipe")?.addEventListener("click", async () => {
        try {
          await apiJson(`/api/pipelines/${encodeURIComponent(rec.id)}`, { method: "DELETE" });
          await ctx.refreshGlobals();
          selectedId = appState.recipes[0]?.id || null;
          draftSpec = null;
          draw();
          showToast("已删除自定义配方");
        } catch (err) {
          showToast(err.message, true);
        }
      });
    } else if (subMode === "edit") {
      body.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>基础信息与输入槽位</span></div>
          <div class="form-grid">
            <div class="field">
              <label>配方 ID（英文字母/数字/下划线）*</label>
              <input id="e-id" class="mono" type="text" value="${escapeHtml(draftSpec.id)}" />
            </div>
            <div class="field">
              <label>配方名称 *</label>
              <input id="e-name" type="text" value="${escapeHtml(draftSpec.name)}" />
            </div>
            <div class="field full">
              <label>用途说明</label>
              <input id="e-desc" type="text" value="${escapeHtml(draftSpec.description || "")}" />
            </div>
          </div>
          <div style="margin-top:14px;">
            <div class="panel-title" style="margin-bottom:8px;">
              <span>输入槽位定义</span>
              <button id="btn-add-in" class="btn btn-sm" type="button">+ 添加输入项</button>
            </div>
            <div id="inputs-editor"></div>
          </div>
        </div>

        <div class="panel">
          <div class="panel-title">
            <span>顺序步骤编排（共 ${(draftSpec.steps || []).length} 步）</span>
            <button id="btn-add-step" class="btn btn-sm" type="button">+ 添加步骤</button>
          </div>
          <div id="steps-editor"></div>
          <div class="btn-row">
            <button id="btn-save-recipe" class="btn btn-primary" type="button">校验并保存为自定义配方</button>
          </div>
        </div>
      `;

      body.querySelector("#e-id").addEventListener("input", (e) => { draftSpec.id = e.target.value.trim(); });
      body.querySelector("#e-name").addEventListener("input", (e) => { draftSpec.name = e.target.value; });
      body.querySelector("#e-desc").addEventListener("input", (e) => { draftSpec.description = e.target.value; });

      // Inputs editor
      const inHost = body.querySelector("#inputs-editor");
      const inList = Object.entries(draftSpec.inputs || {});
      const syncInputs = () => {
        const obj = {};
        inList.forEach(([k, v]) => {
          if (k.trim()) obj[k.trim()] = v;
        });
        draftSpec.inputs = obj;
      };
      inList.forEach((pair, idx) => {
        const row = document.createElement("div");
        row.className = "sub-row";
        row.innerHTML = `
          <input class="mono in-k" type="text" value="${escapeHtml(pair[0])}" placeholder="输入键名" style="max-width:160px;" />
          <select class="in-t" style="max-width:130px;">
            <option value="file" ${pair[1].type === "file" ? "selected" : ""}>单文件 (file)</option>
            <option value="file_list" ${pair[1].type === "file_list" ? "selected" : ""}>多文件 (file_list)</option>
            <option value="string" ${pair[1].type === "string" ? "selected" : ""}>文本 (string)</option>
          </select>
          <input class="in-l" type="text" value="${escapeHtml(pair[1].label || "")}" placeholder="中文显示名称" />
          <button class="btn btn-sm btn-danger in-del" type="button">删</button>
        `;
        row.querySelector(".in-k").addEventListener("input", (e) => { pair[0] = e.target.value; syncInputs(); });
        row.querySelector(".in-t").addEventListener("change", (e) => { pair[1].type = e.target.value; syncInputs(); });
        row.querySelector(".in-l").addEventListener("input", (e) => { pair[1].label = e.target.value; syncInputs(); });
        row.querySelector(".in-del").addEventListener("click", () => { inList.splice(idx, 1); syncInputs(); draw(); });
        inHost.appendChild(row);
      });
      body.querySelector("#btn-add-in").addEventListener("click", () => {
        const key = `input_${Object.keys(draftSpec.inputs || {}).length + 1}`;
        draftSpec.inputs[key] = { type: "file", label: "新输入文件", required: true };
        draw();
      });

      // Steps editor powered by shared schema_form.js
      const stepsHost = body.querySelector("#steps-editor");
      (draftSpec.steps || []).forEach((step, idx) => {
        const card = document.createElement("div");
        card.className = "step-card";
        const schema = appState.actionSchemas.find((a) => a.action === step.action) || appState.actionSchemas[0];
        card.innerHTML = `
          <div class="step-card-head">
            <div class="sub-row" style="margin:0;flex:1;">
              <span class="step-label-tag">第 ${idx + 1} 步</span>
              <input class="mono st-id" type="text" value="${escapeHtml(step.id)}" style="max-width:150px;" placeholder="步骤 ID" />
              <select class="st-act" style="max-width:260px;">
                ${appState.actionSchemas
                  .map(
                    (a) =>
                      `<option value="${escapeHtml(a.action)}" ${a.action === step.action ? "selected" : ""}>${escapeHtml(a.label)} (${escapeHtml(a.action)})</option>`
                  )
                  .join("")}
              </select>
            </div>
            <div class="sub-row" style="margin:0;">
              <button class="btn btn-sm st-up" type="button" ${idx === 0 ? "disabled" : ""}>上移</button>
              <button class="btn btn-sm st-dn" type="button" ${idx === draftSpec.steps.length - 1 ? "disabled" : ""}>下移</button>
              <button class="btn btn-sm btn-danger st-rm" type="button">删除</button>
            </div>
          </div>
          <div class="st-form"></div>
          <div class="btn-row" style="margin-top:8px;">
            <label class="checkbox-row"><input class="st-gate" type="checkbox" ${step.fail_on_anomalies ? "checked" : ""} /><span>遇校验异常阻断下游</span></label>
            <label class="checkbox-row"><input class="st-opt" type="checkbox" ${step.optional_if_no_libreoffice ? "checked" : ""} /><span>无 LibreOffice 时自动跳过</span></label>
          </div>
        `;
        card.querySelector(".st-id").addEventListener("input", (e) => { step.id = e.target.value.trim(); });
        card.querySelector(".st-act").addEventListener("change", (e) => {
          step.action = e.target.value;
          step.params = {};
          draw();
        });
        card.querySelector(".st-gate").addEventListener("change", (e) => { step.fail_on_anomalies = e.target.checked; });
        card.querySelector(".st-opt").addEventListener("change", (e) => { step.optional_if_no_libreoffice = e.target.checked; });
        card.querySelector(".st-up").addEventListener("click", () => {
          [draftSpec.steps[idx - 1], draftSpec.steps[idx]] = [draftSpec.steps[idx], draftSpec.steps[idx - 1]];
          draw();
        });
        card.querySelector(".st-dn").addEventListener("click", () => {
          [draftSpec.steps[idx + 1], draftSpec.steps[idx]] = [draftSpec.steps[idx], draftSpec.steps[idx + 1]];
          draw();
        });
        card.querySelector(".st-rm").addEventListener("click", () => {
          draftSpec.steps.splice(idx, 1);
          draw();
        });

        const refs = buildRefOptions(draftSpec, idx);
        renderSchemaForm(card.querySelector(".st-form"), schema.fields, step.params || {}, refs, (nextParams) => {
          step.params = nextParams;
        });
        stepsHost.appendChild(card);
      });

      body.querySelector("#btn-add-step").addEventListener("click", () => {
        draftSpec.steps.push({
          id: `step_${draftSpec.steps.length + 1}`,
          action: "excel.clean",
          on_partial_success: "stop",
          fail_on_anomalies: false,
          optional_if_no_libreoffice: false,
          params: {},
        });
        draw();
      });

      body.querySelector("#btn-save-recipe").addEventListener("click", async () => {
        try {
          const saved = await apiJson("/api/pipelines", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(draftSpec),
          });
          await ctx.refreshGlobals();
          selectedId = saved.id;
          draftSpec = structuredClone(saved.spec);
          subMode = "run";
          draw();
          showToast(`配方「${saved.spec.name}」已保存`);
        } catch (err) {
          showToast(err.message, true);
        }
      });
    } else if (subMode === "yaml") {
      body.innerHTML = `
        <div class="panel">
          <div class="panel-title">
            <span>YAML 配方源码编辑器</span>
            <button id="btn-export-yaml" class="btn btn-sm" type="button">导出 YAML 文件</button>
          </div>
          <textarea id="yaml-editor" class="mono" rows="20">正在同步最新配方源码...</textarea>
          <div id="yaml-err"></div>
          <div class="btn-row">
            <button id="btn-validate-yaml" class="btn" type="button">静态校验配方</button>
            <button id="btn-save-yaml" class="btn btn-primary" type="button">校验并保存为自定义配方</button>
          </div>
        </div>
      `;
      const ta = body.querySelector("#yaml-editor");
      const errBox = body.querySelector("#yaml-err");
      // Always serialize live draftSpec (preserving visual edits!) instead of stale rec.yaml
      apiJson("/api/pipelines/validate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(draftSpec),
      })
        .then((res) => {
          ta.value = res.yaml || JSON.stringify(draftSpec, null, 2);
        })
        .catch(() => {
          ta.value = JSON.stringify(draftSpec, null, 2);
        });

      body.querySelector("#btn-export-yaml").addEventListener("click", () => {
        const blob = new Blob([ta.value], { type: "text/yaml;charset=utf-8" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${draftSpec.id || "recipe"}.yaml`;
        a.click();
        URL.revokeObjectURL(url);
      });

      body.querySelector("#btn-validate-yaml").addEventListener("click", async () => {
        try {
          const res = await apiJson("/api/pipelines/validate", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ yaml: ta.value }),
          });
          if (res.valid) {
            errBox.innerHTML = `<div class="alert alert-ok">配方语法与步骤依赖校验通过。</div>`;
            draftSpec = structuredClone(res.spec);
          } else {
            errBox.innerHTML = `<div class="alert alert-danger">${res.errors.map(escapeHtml).join("<br/>")}</div>`;
          }
        } catch (err) {
          showToast(err.message, true);
        }
      });

      body.querySelector("#btn-save-yaml").addEventListener("click", async () => {
        try {
          const saved = await apiJson("/api/pipelines", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ yaml: ta.value }),
          });
          await ctx.refreshGlobals();
          selectedId = saved.id;
          draftSpec = structuredClone(saved.spec);
          subMode = "run";
          draw();
          showToast("YAML 配方已保存");
        } catch (err) {
          errBox.innerHTML = `<div class="alert alert-danger">${escapeHtml(err.message)}</div>`;
        }
      });
    }
  };

  draw();
}
