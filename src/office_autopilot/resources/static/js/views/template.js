import { apiPostForm, pollRun } from "../api.js";
import { createDropZone } from "../dropzone.js";
import { appState, escapeHtml, showToast } from "../state.js";

export function renderTemplateView(root, ctx) {
  let preflight = null;
  let tplType = null;
  let tableBindings = [];
  let chartBindings = [];
  const loAvail = Boolean(appState.capabilities?.libreoffice_available);

  root.innerHTML = `
    <div class="page-header">
      <h1>模板批量生成（Excel / CSV → Word / PPT）</h1>
      <p>上传模板与数据表完成占位符与目标元素扫描，核对映射与可视化看板绑定后一键套打，不破坏公司母版排版。</p>
    </div>

    <div class="panel">
      <div class="panel-title"><span>① 拖拽或上传模板与数据源</span></div>
      <div class="grid-3">
        <div id="dz-tpl"></div>
        <div id="dz-xls"></div>
        <div id="dz-assets"></div>
      </div>
      <div class="form-grid" style="margin-top:14px;">
        <div class="field">
          <label>指定工作表名（多 Sheet 表格可选）</label>
          <input id="t-sheet" type="text" placeholder="留空默认首个工作表" />
        </div>
        <div class="field">
          <label>表头行号</label>
          <input id="t-hr" type="number" min="1" value="1" />
        </div>
      </div>
      <div class="btn-row">
        <button id="btn-inspect" class="btn btn-primary" type="button">② 扫描模板与字段预检</button>
      </div>
    </div>

    <div id="preflight-host"></div>
    <div id="options-host"></div>
    <div id="tpl-result-host"></div>
  `;

  const dzTpl = createDropZone(root.querySelector("#dz-tpl"), {
    accept: ".docx,.pptx",
    title: "Word / PPT 模板 *",
    hint: "支持 {{变量}}、{{img:列}}、{{chart:名}}",
  });
  const dzXls = createDropZone(root.querySelector("#dz-xls"), {
    accept: ".xlsx,.xlsm,.csv",
    title: "数据源 Excel / CSV *",
    hint: "支持多 Sheet 与 UTF-8/GBK CSV",
  });
  const dzAssets = createDropZone(root.querySelector("#dz-assets"), {
    accept: ".png,.jpg,.jpeg,.zip",
    multiple: true,
    title: "图片素材（可选）",
    hint: "多张图片或图片 .zip 包（沙箱按文件名匹配）",
  });

  const preHost = root.querySelector("#preflight-host");
  const optHost = root.querySelector("#options-host");
  const resHost = root.querySelector("#tpl-result-host");

  const renderPreflightAndOptions = () => {
    if (!preflight) return;
    tplType = preflight.template_type;
    const cols = preflight.excel_columns || [];
    const sheets = preflight.sheet_names || [];
    const vars = preflight.template_vars || [];
    const missingSet = new Set(preflight.missing_vars || []);
    const emptyEntries = Object.entries(preflight.empty_cell_warnings || {});
    const pptTargets = preflight.ppt_targets;

    // Seed smart defaults for visual PPT bindings when switching templates
    tableBindings = [];
    chartBindings = [];
    if (pptTargets?.native_tables?.length > 0) {
      const t0 = pptTargets.native_tables[0];
      tableBindings.push({
        slide_index: t0.slide_index,
        shape_name_or_index: t0.shape_index,
        sheet_name: preflight.selected_sheet === "CSV" ? "" : preflight.selected_sheet || "",
        include_header: false,
      });
    }
    if (pptTargets?.chart_placeholders?.length > 0 && cols.length >= 2) {
      chartBindings.push({
        target_type: "placeholder_chart",
        placeholder_name: pptTargets.chart_placeholders[0],
        sheet_name: preflight.selected_sheet === "CSV" ? "" : preflight.selected_sheet || "",
        category_column: cols[0],
        series_columns: [cols[1]],
        chart_type: "bar",
        title: `${cols[0]}统计`,
      });
    } else if (pptTargets?.native_charts?.length > 0 && cols.length >= 2) {
      const c0 = pptTargets.native_charts[0];
      chartBindings.push({
        target_type: "native_chart",
        slide_index: c0.slide_index,
        shape_name_or_index: c0.shape_index,
        sheet_name: preflight.selected_sheet === "CSV" ? "" : preflight.selected_sheet || "",
        category_column: cols[0],
        series_columns: [cols[1]],
        chart_type: "bar",
        title: "",
      });
    }

    preHost.innerHTML = `
      <div class="panel">
        <div class="panel-title">
          <span>② 预检报告（${tplType === "docx" ? "Word 模板" : "PPT 模板"} · ${escapeHtml(preflight.selected_sheet || "")} · 共 ${preflight.total_rows} 行）</span>
          <span class="chip ${missingSet.size === 0 ? "ok" : "warn"}">
            ${missingSet.size === 0 ? "全部模板变量已匹配" : `${missingSet.size} 个变量待映射或通过附加字段提供`}
          </span>
        </div>

        ${
          vars.length > 0
            ? `<div class="table-wrap" style="margin-bottom:12px;">
                <table class="data-table">
                  <thead><tr><th>模板变量</th><th>匹配状态</th><th>映射到数据列</th></tr></thead>
                  <tbody>
                    ${vars
                      .map((v) => {
                        const suggested = preflight.suggested_mapping?.[v] || "";
                        const isMissing = missingSet.has(v);
                        return `<tr>
                          <td><code>{{${escapeHtml(v)}}}</code></td>
                          <td><span class="chip ${isMissing ? "warn" : "ok"}">${isMissing ? "未直接匹配" : "已自动匹配"}</span></td>
                          <td>
                            <select class="map-select" data-var="${escapeHtml(v)}">
                              <option value="">（不映射 / 使用附加字段）</option>
                              ${cols
                                .map(
                                  (c) =>
                                    `<option value="${escapeHtml(c)}" ${c === suggested ? "selected" : ""}>${escapeHtml(c)}</option>`
                                )
                                .join("")}
                            </select>
                          </td>
                        </tr>`;
                      })
                      .join("")}
                  </tbody>
                </table>
              </div>`
            : `<div class="field-hint">未检测到文本占位符（如果是纯表格/图表看板刷新请在下方配置可视化绑定）。</div>`
        }

        ${
          pptTargets
            ? `<div class="file-chips" style="margin-bottom:10px;">
                ${(pptTargets.img_placeholders || []).map((x) => `<span class="chip">图片占位：{{img:${escapeHtml(x)}}}</span>`).join("")}
                ${(pptTargets.chart_placeholders || []).map((x) => `<span class="chip">图表占位：{{chart:${escapeHtml(x)}}}</span>`).join("")}
                ${(pptTargets.native_tables || []).map((t) => `<span class="chip">原生表：第${t.slide_index}页#${t.shape_index} (${t.rows}×${t.cols})</span>`).join("")}
                ${(pptTargets.native_charts || []).map((c) => `<span class="chip">原生图：第${c.slide_index}页#${c.shape_index}</span>`).join("")}
              </div>`
            : ""
        }

        ${
          emptyEntries.length > 0
            ? `<div class="alert alert-warn">
                空值提醒：${emptyEntries.map(([c, rs]) => `列「${escapeHtml(c)}」在第 ${rs.slice(0, 5).join(",")} 等 ${rs.length} 行存在空值`).join("；")}
              </div>`
            : ""
        }
      </div>
    `;

    if (tplType === "docx") {
      optHost.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>③ Word 批量生成配置</span></div>
          <div class="form-grid">
            <div class="field">
              <label>生成模式</label>
              <select id="w-mode">
                <option value="per_row">逐行套打（每行生成 1 份 Word）</option>
                <option value="grouped">分组/主从表汇总（支持 {%tr for r in rows %}）</option>
              </select>
            </div>
            <div class="field">
              <label>分组列（grouped 模式可用 _all_ 汇总为 1 份）</label>
              <input id="w-group" type="text" placeholder="例如：部门 或 _all_" />
            </div>
            <div class="field">
              <label>文件命名模板</label>
              <input id="w-pattern" type="text" value="{_row_index}" placeholder="例如：{部门}_{姓名}_通知书" />
            </div>
            <div class="field">
              <label>空值默认填充字符</label>
              <input id="w-empty" type="text" value="" placeholder="例如：无 或 /" />
            </div>
            <div class="field">
              <label>图片列配置（可选，格式 列名:宽度mm，逗号分隔）</label>
              <input id="w-imgcols" type="text" placeholder="例如：徽章:25, 签名:30" />
            </div>
            <div class="field">
              <label>全局附加字段（可选，每行 键=值）</label>
              <textarea id="w-extra" class="mono" rows="2" placeholder="汇报月份=2026年12月"></textarea>
            </div>
            <div class="field full">
              <label class="checkbox-row">
                <input id="w-pdf" type="checkbox" ${loAvail ? "" : "disabled"} />
                <span>同步导出 PDF${loAvail ? "" : "（需安装本机 LibreOffice）"}</span>
              </label>
              <label class="checkbox-row"><input id="w-zip" type="checkbox" checked /><span>多文件自动打包 ZIP</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-generate" class="btn btn-primary" type="button">④ 执行 Word 批量生成</button>
          </div>
        </div>
      `;
    } else {
      optHost.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>③ PPT 生成与可视化看板绑定配置</span></div>
          <div class="form-grid">
            <div class="field">
              <label>生成模式</label>
              <select id="p-mode">
                <option value="per_row_files">逐行生成多份独立 PPT</option>
                <option value="per_row_slides">单份多页合集 PPT（如荣誉证书/战报）</option>
                <option value="dashboard_refresh" ${(pptTargets?.native_tables?.length || pptTargets?.chart_placeholders?.length || pptTargets?.native_charts?.length) ? "selected" : ""}>数据看板/周期汇报刷新（标量+表格+图表）</option>
              </select>
            </div>
            <div class="field">
              <label>合并/看板输出文件名</label>
              <input id="p-outname" type="text" value="generated_deck.pptx" />
            </div>
            <div class="field">
              <label>逐行独立文件命名模板</label>
              <input id="p-pattern" type="text" value="{_row_index}" placeholder="例如：{部门}_{姓名}" />
            </div>
            <div class="field">
              <label>全局附加字段（每行 键=值）</label>
              <textarea id="p-extra" class="mono" rows="2" placeholder="汇报月份=2026年12月"></textarea>
            </div>
          </div>

          <div id="ppt-bindings-wrap" style="margin-top:16px;">
            <div class="step-card">
              <div class="step-card-head">
                <span class="step-label-tag">看板表格绑定（免写 JSON）</span>
                <button id="btn-add-tbind" class="btn btn-sm" type="button">+ 添加表格绑定</button>
              </div>
              <div id="tbind-list"></div>
            </div>

            <div class="step-card">
              <div class="step-card-head">
                <span class="step-label-tag">看板图表绑定（免写 JSON）</span>
                <button id="btn-add-cbind" class="btn btn-sm" type="button">+ 添加图表绑定</button>
              </div>
              <div id="cbind-list"></div>
            </div>
          </div>

          <div class="form-grid" style="margin-top:8px;">
            <div class="field full">
              <label class="checkbox-row">
                <input id="p-pdf" type="checkbox" ${loAvail ? "" : "disabled"} />
                <span>联动导出 PDF${loAvail ? "" : "（需安装本机 LibreOffice）"}</span>
              </label>
              <label class="checkbox-row">
                <input id="p-img" type="checkbox" ${loAvail ? "" : "disabled"} />
                <span>联动导出逐页 PNG（可在结果区缩略图放大预览）${loAvail ? "" : "（需安装本机 LibreOffice）"}</span>
              </label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-generate" class="btn btn-primary" type="button">④ 执行 PPT 批量生成</button>
          </div>
        </div>
      `;

      const modeSel = optHost.querySelector("#p-mode");
      const bindWrap = optHost.querySelector("#ppt-bindings-wrap");
      const toggleBindWrap = () => {
        bindWrap.style.display = modeSel.value === "dashboard_refresh" ? "block" : "none";
      };
      modeSel.addEventListener("change", toggleBindWrap);
      toggleBindWrap();

      const drawBindings = () => {
        const tHost = optHost.querySelector("#tbind-list");
        const cHost = optHost.querySelector("#cbind-list");
        const nativeTables = pptTargets?.native_tables || [];
        const nativeCharts = pptTargets?.native_charts || [];
        const chartPhs = pptTargets?.chart_placeholders || [];

        tHost.innerHTML = tableBindings.length === 0 ? `<div class="field-hint">暂无表格绑定，点击右上角添加。</div>` : "";
        tableBindings.forEach((tb, idx) => {
          const row = document.createElement("div");
          row.className = "sub-row";
          row.innerHTML = `
            <select class="tb-target">
              ${
                nativeTables.length > 0
                  ? nativeTables
                      .map(
                        (nt) =>
                          `<option value="${nt.slide_index}:${nt.shape_index}" ${
                            tb.slide_index === nt.slide_index && tb.shape_name_or_index === nt.shape_index ? "selected" : ""
                          }>第${nt.slide_index}页 表#${nt.shape_index} (${escapeHtml(nt.shape_name)})</option>`
                      )
                      .join("")
                  : `<option value="1:0">第1页 表#0</option>`
              }
            </select>
            <select class="tb-sheet">
              <option value="">默认工作表</option>
              ${sheets
                .filter((s) => s !== "CSV")
                .map((s) => `<option value="${escapeHtml(s)}" ${tb.sheet_name === s ? "selected" : ""}>${escapeHtml(s)}</option>`)
                .join("")}
            </select>
            <label class="checkbox-row" style="white-space:nowrap;">
              <input class="tb-hdr" type="checkbox" ${tb.include_header ? "checked" : ""} /><span>覆盖第0行表头</span>
            </label>
            <button type="button" class="btn btn-sm btn-danger tb-del">删</button>
          `;
          row.querySelector(".tb-target").addEventListener("change", (e) => {
            const [s, sh] = e.target.value.split(":").map(Number);
            tb.slide_index = s;
            tb.shape_name_or_index = sh;
          });
          row.querySelector(".tb-sheet").addEventListener("change", (e) => {
            tb.sheet_name = e.target.value;
          });
          row.querySelector(".tb-hdr").addEventListener("change", (e) => {
            tb.include_header = e.target.checked;
          });
          row.querySelector(".tb-del").addEventListener("click", () => {
            tableBindings.splice(idx, 1);
            drawBindings();
          });
          tHost.appendChild(row);
        });

        cHost.innerHTML = chartBindings.length === 0 ? `<div class="field-hint">暂无图表绑定，点击右上角添加。</div>` : "";
        chartBindings.forEach((cb, idx) => {
          const row = document.createElement("div");
          row.className = "sub-row";
          row.innerHTML = `
            <select class="cb-type" style="max-width:165px;">
              <option value="placeholder_chart" ${cb.target_type === "placeholder_chart" ? "selected" : ""}>占位框渲染图</option>
              <option value="native_chart" ${cb.target_type === "native_chart" ? "selected" : ""}>原生 PPT 图表换数</option>
            </select>
            ${
              cb.target_type === "placeholder_chart"
                ? `<input class="cb-ph mono" type="text" value="${escapeHtml(cb.placeholder_name || chartPhs[0] || "")}" placeholder="占位名如 dept_sales" />`
                : `<select class="cb-nt">
                    ${
                      nativeCharts.length > 0
                        ? nativeCharts
                            .map(
                              (nc) =>
                                `<option value="${nc.slide_index}:${nc.shape_index}" ${
                                  cb.slide_index === nc.slide_index && cb.shape_name_or_index === nc.shape_index ? "selected" : ""
                                }>第${nc.slide_index}页 图#${nc.shape_index}</option>`
                            )
                            .join("")
                        : `<option value="1:0">第1页 图#0</option>`
                    }
                  </select>`
            }
            <select class="cb-cat" title="分类列">
              ${cols.map((c) => `<option value="${escapeHtml(c)}" ${cb.category_column === c ? "selected" : ""}>分类:${escapeHtml(c)}</option>`).join("")}
            </select>
            <select class="cb-ser" title="数值列">
              ${cols.map((c) => `<option value="${escapeHtml(c)}" ${(cb.series_columns || [])[0] === c ? "selected" : ""}>数值:${escapeHtml(c)}</option>`).join("")}
            </select>
            <select class="cb-kind" style="max-width:96px;">
              <option value="bar" ${cb.chart_type === "bar" ? "selected" : ""}>柱状图</option>
              <option value="line" ${cb.chart_type === "line" ? "selected" : ""}>折线图</option>
              <option value="pie" ${cb.chart_type === "pie" ? "selected" : ""}>饼图</option>
            </select>
            <input class="cb-title" type="text" value="${escapeHtml(cb.title || "")}" placeholder="图表标题" />
            <button type="button" class="btn btn-sm btn-danger cb-del">删</button>
          `;
          row.querySelector(".cb-type").addEventListener("change", (e) => {
            cb.target_type = e.target.value;
            if (cb.target_type === "native_chart" && !cb.slide_index) {
              cb.slide_index = nativeCharts[0]?.slide_index || 1;
              cb.shape_name_or_index = nativeCharts[0]?.shape_index || 0;
            }
            drawBindings();
          });
          row.querySelector(".cb-ph")?.addEventListener("input", (e) => { cb.placeholder_name = e.target.value.trim(); });
          row.querySelector(".cb-nt")?.addEventListener("change", (e) => {
            const [s, sh] = e.target.value.split(":").map(Number);
            cb.slide_index = s;
            cb.shape_name_or_index = sh;
          });
          row.querySelector(".cb-cat").addEventListener("change", (e) => { cb.category_column = e.target.value; });
          row.querySelector(".cb-ser").addEventListener("change", (e) => { cb.series_columns = [e.target.value]; });
          row.querySelector(".cb-kind").addEventListener("change", (e) => { cb.chart_type = e.target.value; });
          row.querySelector(".cb-title").addEventListener("input", (e) => { cb.title = e.target.value; });
          row.querySelector(".cb-del").addEventListener("click", () => {
            chartBindings.splice(idx, 1);
            drawBindings();
          });
          cHost.appendChild(row);
        });
      };

      optHost.querySelector("#btn-add-tbind").addEventListener("click", () => {
        const nt = pptTargets?.native_tables?.[0];
        tableBindings.push({
          slide_index: nt?.slide_index || 1,
          shape_name_or_index: nt?.shape_index || 0,
          sheet_name: "",
          include_header: false,
        });
        drawBindings();
      });
      optHost.querySelector("#btn-add-cbind").addEventListener("click", () => {
        chartBindings.push({
          target_type: pptTargets?.chart_placeholders?.length ? "placeholder_chart" : "native_chart",
          placeholder_name: pptTargets?.chart_placeholders?.[0] || "chart_1",
          slide_index: pptTargets?.native_charts?.[0]?.slide_index || 1,
          shape_name_or_index: pptTargets?.native_charts?.[0]?.shape_index || 0,
          sheet_name: "",
          category_column: cols[0] || "",
          series_columns: [cols[1] || cols[0] || ""],
          chart_type: "bar",
          title: "",
        });
        drawBindings();
      });
      drawBindings();
    }

    optHost.querySelector("#btn-generate").addEventListener("click", async (e) => {
      const tplF = dzTpl.getFile();
      const xlsF = dzXls.getFile();
      const assetFiles = dzAssets.getFiles();
      if (!tplF || !xlsF) return showToast("请保留已选中的模板与数据文件", true);

      const column_mapping = {};
      preHost.querySelectorAll(".map-select").forEach((sel) => {
        if (sel.value) column_mapping[sel.dataset.var] = sel.value;
      });

      const parseExtra = (text) => {
        const obj = {};
        (text || "")
          .split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean)
          .forEach((l) => {
            const idx = l.indexOf("=");
            if (idx > 0) obj[l.slice(0, idx).trim()] = l.slice(idx + 1).trim();
          });
        return obj;
      };

      const sheetVal = root.querySelector("#t-sheet").value.trim() || null;
      const hrVal = Number(root.querySelector("#t-hr").value || 1);

      const fd = new FormData();
      fd.append("template", tplF);
      fd.append("excel", xlsF);
      assetFiles.forEach((af) => fd.append("assets", af));

      let endpoint = "/api/template/render-word";
      if (tplType === "docx") {
        const imgCols = (optHost.querySelector("#w-imgcols").value || "")
          .split(/[,，]/)
          .map((s) => s.trim())
          .filter(Boolean)
          .map((item) => {
            const [col, w] = item.split(/[:：]/).map((x) => x.trim());
            return { column: col, width_mm: w ? Number(w) : 40 };
          });
        fd.append(
          "params_json",
          JSON.stringify({
            sheet_name: sheetVal,
            header_row: hrVal,
            mode: optHost.querySelector("#w-mode").value,
            group_column: optHost.querySelector("#w-group").value.trim() || null,
            filename_pattern: optHost.querySelector("#w-pattern").value.trim() || "{_row_index}",
            empty_value_fallback: optHost.querySelector("#w-empty").value,
            column_mapping,
            extra_context: parseExtra(optHost.querySelector("#w-extra").value),
            image_columns: imgCols,
            export_pdf: optHost.querySelector("#w-pdf").checked,
            bundle_zip: optHost.querySelector("#w-zip").checked,
          })
        );
      } else {
        endpoint = "/api/template/render-ppt";
        const modeVal = optHost.querySelector("#p-mode").value;
        const cleanTB = tableBindings.map((tb) => ({ ...tb, sheet_name: tb.sheet_name || null }));
        const cleanCB = chartBindings.map((cb) => ({ ...cb, sheet_name: cb.sheet_name || null }));
        fd.append(
          "params_json",
          JSON.stringify({
            sheet_name: sheetVal,
            header_row: hrVal,
            mode: modeVal,
            output_name: optHost.querySelector("#p-outname").value.trim() || "generated_deck.pptx",
            filename_pattern: optHost.querySelector("#p-pattern").value.trim() || "{_row_index}",
            column_mapping,
            extra_context: parseExtra(optHost.querySelector("#p-extra").value),
            table_bindings: modeVal === "dashboard_refresh" ? cleanTB : [],
            chart_bindings: modeVal === "dashboard_refresh" ? cleanCB : [],
            export_pdf: optHost.querySelector("#p-pdf").checked,
            export_images: optHost.querySelector("#p-img").checked,
          })
        );
      }

      const btn = e.currentTarget;
      btn.disabled = true;
      btn.textContent = "批量生成中...";
      try {
        const queued = await apiPostForm(endpoint, fd);
        const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
        ctx.renderRunResultPanel(resHost, rep);
        await ctx.refreshGlobals();
        showToast("模板批量生成完成");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = tplType === "docx" ? "④ 执行 Word 批量生成" : "④ 执行 PPT 批量生成";
      }
    });
  };

  root.querySelector("#btn-inspect").addEventListener("click", async (e) => {
    const tplF = dzTpl.getFile();
    const xlsF = dzXls.getFile();
    if (!tplF || !xlsF) return showToast("请同时添加 Word/PPT 模板和 Excel/CSV 数据表", true);
    const btn = e.currentTarget;
    btn.disabled = true;
    btn.textContent = "扫描中...";
    try {
      const fd = new FormData();
      fd.append("template", tplF);
      fd.append("excel", xlsF);
      const sVal = root.querySelector("#t-sheet").value.trim();
      if (sVal) fd.append("sheet_name", sVal);
      fd.append("header_row", root.querySelector("#t-hr").value || "1");
      preflight = await apiPostForm("/api/template/inspect", fd);
      renderPreflightAndOptions();
      showToast("模板预检完成，请核对下方字段映射");
    } catch (err) {
      showToast(err.message, true);
    } finally {
      btn.disabled = false;
      btn.textContent = "② 扫描模板与字段预检";
    }
  });
}
