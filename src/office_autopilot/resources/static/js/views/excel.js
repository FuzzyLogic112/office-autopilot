import { apiPostForm, pollRun } from "../api.js";
import { createDropZone } from "../dropzone.js";
import { escapeHtml, showToast } from "../state.js";

const TABS = [
  { id: "merge", label: "多表合并" },
  { id: "split", label: "按列拆表" },
  { id: "clean", label: "规则清洗与校验" },
  { id: "diff", label: "双表差异对比" },
  { id: "aggregate", label: "分组汇总统计" },
];

function splitCsv(text) {
  return (text || "")
    .split(/[,，]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

function appendChipToInput(inputEl, col, multi = true) {
  if (!inputEl) return;
  if (!multi) {
    inputEl.value = col;
    return;
  }
  const existing = splitCsv(inputEl.value);
  if (!existing.includes(col)) existing.push(col);
  inputEl.value = existing.join(", ");
}

function renderPreviewTable(host, prev, onColClick = null, onSheetChange = null) {
  if (!prev) {
    host.innerHTML = "";
    return;
  }
  const cols = prev.columns || [];
  const rows = prev.sample_rows || [];
  const sheets = prev.sheet_names || [];
  host.innerHTML = `
    <div style="margin-top:12px;">
      <div class="sub-row" style="justify-content:space-between;margin-bottom:8px;">
        <div class="field-hint">
          当前表：<strong>${escapeHtml(prev.selected_sheet)}</strong>（共 ${escapeHtml(prev.total_rows)} 行，${cols.length} 列）${
            onColClick ? " · 点击列名标签可快速填入下方输入框" : ""
          }
        </div>
        ${
          sheets.length > 1 && onSheetChange
            ? `<select class="prev-sheet-picker" style="max-width:200px;">
                ${sheets
                  .map(
                    (s) =>
                      `<option value="${escapeHtml(s)}" ${s === prev.selected_sheet ? "selected" : ""}>工作表：${escapeHtml(s)}</option>`
                  )
                  .join("")}
              </select>`
            : ""
        }
      </div>
      <div class="file-chips" style="margin-bottom:10px;">
        ${cols
          .map(
            (c) =>
              `<button type="button" class="chip ${onColClick ? "clickable" : ""}" data-col="${escapeHtml(c)}">${escapeHtml(c)}</button>`
          )
          .join("")}
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr>${cols.map((c) => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead>
          <tbody>
            ${rows
              .map((r) => `<tr>${cols.map((c) => `<td>${escapeHtml(r[c] ?? "")}</td>`).join("")}</tr>`)
              .join("")}
          </tbody>
        </table>
      </div>
    </div>
  `;

  if (onColClick) {
    host.querySelectorAll(".chip.clickable").forEach((chip) => {
      chip.addEventListener("click", () => onColClick(chip.dataset.col));
    });
  }
  if (onSheetChange) {
    host.querySelector(".prev-sheet-picker")?.addEventListener("change", (e) => onSheetChange(e.target.value));
  }
}

export function renderExcelView(root, ctx) {
  let activeTab = "merge";

  const draw = () => {
    root.innerHTML = `
      <div class="page-header">
        <h1>Excel &amp; CSV 批处理中心</h1>
        <p>原生支持 .xlsx 与 .csv（自动识别 UTF-8 / GBK 中文编码），覆盖多表合并、拆表、清洗校验、账表 Diff 与汇总统计。</p>
      </div>
      <div class="tab-bar">
        ${TABS.map(
          (t) =>
            `<button class="tab-btn ${t.id === activeTab ? "active" : ""}" data-tab="${t.id}" type="button">${t.label}</button>`
        ).join("")}
      </div>
      <div id="excel-form-host"></div>
      <div id="excel-result-host"></div>
    `;

    root.querySelectorAll(".tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        activeTab = btn.dataset.tab;
        draw();
      });
    });

    const host = root.querySelector("#excel-form-host");
    const resultHost = root.querySelector("#excel-result-host");

    const runJob = async (endpoint, fd, btn) => {
      btn.disabled = true;
      const orig = btn.textContent;
      btn.textContent = "处理中...";
      try {
        const queued = await apiPostForm(endpoint, fd);
        const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resultHost, t));
        ctx.renderRunResultPanel(resultHost, rep);
        await ctx.refreshGlobals();
        showToast(rep.status === "failed" ? "任务执行失败，请查看详情" : "表格任务已完成", rep.status === "failed");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = orig;
      }
    };

    const mountPreviewLoader = (dz, previewHost, headerInput, onColClick, sheetHolder) => {
      const fetchPreview = async (sheetOverride = null) => {
        const f = dz.getFile();
        if (!f) {
          previewHost.innerHTML = "";
          return;
        }
        const fd = new FormData();
        fd.append("file", f);
        fd.append("header_row", headerInput?.value || "1");
        if (sheetOverride) fd.append("sheet_name", sheetOverride);
        try {
          const prev = await apiPostForm("/api/excel/preview", fd);
          if (sheetHolder) sheetHolder.sheet = prev.selected_sheet;
          renderPreviewTable(previewHost, prev, onColClick, (nextSheet) => fetchPreview(nextSheet));
        } catch (err) {
          showToast(err.message, true);
        }
      };
      headerInput?.addEventListener("change", () => fetchPreview(sheetHolder?.sheet || null));
      return fetchPreview;
    };

    if (activeTab === "merge") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>拖拽或选择多张 .xlsx / .csv 表格进行合并</span></div>
          <div id="dz-merge"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field">
              <label>工作表读取模式</label>
              <select id="p-sheet-mode">
                <option value="first">仅首个工作表 (first)</option>
                <option value="all">全部工作表 (all)</option>
                <option value="named">指定工作表名 (named)</option>
              </select>
            </div>
            <div class="field">
              <label>指定工作表名（仅 named 模式）</label>
              <input id="p-sheet-name" type="text" placeholder="留空表示默认" />
            </div>
            <div class="field">
              <label>表头所在行号（从 1 开始）</label>
              <input id="p-header-row" type="number" min="1" value="1" />
            </div>
            <div class="field">
              <label>列对齐策略</label>
              <select id="p-align">
                <option value="union">并集保留全部列 (union)</option>
                <option value="intersection">交集仅保留公共列 (intersection)</option>
              </select>
            </div>
            <div class="field">
              <label>输出文件名</label>
              <input id="p-out" type="text" value="merged.xlsx" />
            </div>
            <div class="field">
              <label>来源追溯</label>
              <label class="checkbox-row"><input id="p-src" type="checkbox" checked /><span>追加「_来源文件」与「_来源工作表」列</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">开始合并表格</button>
          </div>
        </div>
      `;
      const dz = createDropZone(host.querySelector("#dz-merge"), {
        accept: ".xlsx,.xlsm,.csv",
        multiple: true,
        reorderable: true,
        title: "拖拽多份 Excel 或 CSV 到这里（支持 ↑↓ 调整合并顺序）",
        hint: "单文件损坏自动跳过并提示部分成功；重复列名自动消歧。",
      });
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = dz.getFiles();
        if (files.length === 0) return showToast("请先添加至少 1 个 Excel/CSV 文件", true);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append(
          "params_json",
          JSON.stringify({
            sheet_mode: host.querySelector("#p-sheet-mode").value,
            sheet_name: host.querySelector("#p-sheet-name").value.trim() || null,
            header_row: Number(host.querySelector("#p-header-row").value || 1),
            align: host.querySelector("#p-align").value,
            add_source_cols: host.querySelector("#p-src").checked,
            output_name: host.querySelector("#p-out").value.trim() || "merged.xlsx",
          })
        );
        runJob("/api/excel/merge", fd, e.currentTarget);
      });
    } else if (activeTab === "split") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>按指定列将总表拆分为多个独立表格</span></div>
          <div id="dz-split"></div>
          <div id="split-preview"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field">
              <label>拆分依据列名 *（可直接点击上方列名标签）</label>
              <input id="p-col" type="text" placeholder="例如：部门" />
            </div>
            <div class="field">
              <label>表头行号（修改后自动刷新预览）</label>
              <input id="p-hr" type="number" min="1" value="1" />
            </div>
            <div class="field">
              <label>空值分组名称</label>
              <input id="p-empty" type="text" value="未分类" />
            </div>
            <div class="field">
              <label>文件命名模板</label>
              <input id="p-pat" type="text" value="{group}.xlsx" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">执行按列拆表</button>
          </div>
        </div>
      `;
      const sheetState = { sheet: null };
      let loadPrev = null;
      const dz = createDropZone(host.querySelector("#dz-split"), {
        accept: ".xlsx,.xlsm,.csv",
        title: "拖拽或选择待拆分的 Excel / CSV 文件",
        hint: "自动保留原表首行表头样式与列宽，非法文件名字符自动清洗。",
        onChange: () => loadPrev && loadPrev(null),
      });
      loadPrev = mountPreviewLoader(
        dz,
        host.querySelector("#split-preview"),
        host.querySelector("#p-hr"),
        (col) => appendChipToInput(host.querySelector("#p-col"), col, false),
        sheetState
      );
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        const col = host.querySelector("#p-col").value.trim();
        if (!f) return showToast("请先上传表格文件", true);
        if (!col) return showToast("请填写或点击选择拆分依据列", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append(
          "params_json",
          JSON.stringify({
            sheet_name: sheetState.sheet === "CSV" ? null : sheetState.sheet,
            split_column: col,
            header_row: Number(host.querySelector("#p-hr").value || 1),
            empty_group_name: host.querySelector("#p-empty").value.trim() || "未分类",
            filename_pattern: host.querySelector("#p-pat").value.trim() || "{group}.xlsx",
            bundle_zip: true,
          })
        );
        runJob("/api/excel/split", fd, e.currentTarget);
      });
    } else if (activeTab === "clean") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>规则清洗与必填校验</span></div>
          <div id="dz-clean"></div>
          <div id="clean-preview"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field">
              <label>表头行号</label>
              <input id="p-hr" type="number" min="1" value="1" />
            </div>
            <div class="field">
              <label>点击列名标签快速追加到：</label>
              <select id="p-chip-target">
                <option value="p-req">必填非空列</option>
                <option value="p-dedup">去重依据列</option>
                <option value="p-date">日期规范列</option>
                <option value="p-num">数值清洗列</option>
              </select>
            </div>
            <div class="field">
              <label>去重依据列（逗号分隔）</label>
              <input id="p-dedup" type="text" placeholder="例如：工号" />
            </div>
            <div class="field">
              <label>必填非空列（逗号分隔）</label>
              <input id="p-req" type="text" placeholder="例如：姓名, 部门" />
            </div>
            <div class="field">
              <label>日期规范列（逗号分隔）</label>
              <input id="p-date" type="text" placeholder="例如：入职日期" />
            </div>
            <div class="field">
              <label>数值清洗列（逗号分隔）</label>
              <input id="p-num" type="text" placeholder="例如：薪资, 销售额" />
            </div>
            <div class="field">
              <label>目标日期格式</label>
              <input id="p-dfmt" type="text" value="%Y-%m-%d" />
            </div>
            <div class="field">
              <label>清洗选项</label>
              <label class="checkbox-row"><input id="p-trim" type="checkbox" checked /><span>去除首尾及不可见空格</span></label>
              <label class="checkbox-row"><input id="p-drop" type="checkbox" /><span>将异常行隔离移出「清洗后数据」</span></label>
              <label class="checkbox-row"><input id="p-normdates" type="checkbox" /><span>自动规范所有日期文本</span></label>
              <label class="checkbox-row"><input id="p-normnums" type="checkbox" /><span>自动规范所有数字文本（保留 00123 前导零）</span></label>
            </div>
            <div class="field">
              <label>仅保留指定列（逗号分隔，留空保留全部）</label>
              <input id="p-keep" type="text" placeholder="例如：工号, 姓名, 部门" />
            </div>
            <div class="field">
              <label>列改名（每行 原列名=新列名）</label>
              <textarea id="p-rename" class="mono" rows="2" placeholder="入职日期=加入日期"></textarea>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">执行规则清洗</button>
          </div>
        </div>
      `;
      const sheetState = { sheet: null };
      let loadPrev = null;
      const dz = createDropZone(host.querySelector("#dz-clean"), {
        accept: ".xlsx,.xlsm,.csv",
        title: "拖拽或选择待清洗的 Excel / CSV 文件",
        hint: "输出双 Sheet（清洗后数据 + 校验异常行），不静默清空非法日期或数值。",
        onChange: () => loadPrev && loadPrev(null),
      });
      loadPrev = mountPreviewLoader(
        dz,
        host.querySelector("#clean-preview"),
        host.querySelector("#p-hr"),
        (col) => {
          const targetId = host.querySelector("#p-chip-target").value;
          appendChipToInput(host.querySelector(`#${targetId}`), col, true);
        },
        sheetState
      );
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先上传待清洗表格", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append(
          "params_json",
          JSON.stringify({
            sheet_name: sheetState.sheet === "CSV" ? null : sheetState.sheet,
            header_row: Number(host.querySelector("#p-hr").value || 1),
            trim_whitespace: host.querySelector("#p-trim").checked,
            dedup_columns: splitCsv(host.querySelector("#p-dedup").value),
            required_columns: splitCsv(host.querySelector("#p-req").value),
            date_columns: splitCsv(host.querySelector("#p-date").value),
            numeric_columns: splitCsv(host.querySelector("#p-num").value),
            date_format: host.querySelector("#p-dfmt").value.trim() || "%Y-%m-%d",
            drop_invalid_rows: host.querySelector("#p-drop").checked,
            normalize_dates: host.querySelector("#p-normdates").checked,
            normalize_numbers: host.querySelector("#p-normnums").checked,
            keep_columns: splitCsv(host.querySelector("#p-keep").value),
            rename_columns: Object.fromEntries(
              host.querySelector("#p-rename").value
                .split(/\r?\n/)
                .map((l) => l.trim())
                .filter((l) => l.includes("="))
                .map((l) => [l.slice(0, l.indexOf("=")).trim(), l.slice(l.indexOf("=") + 1).trim()])
            ),
          })
        );
        runJob("/api/excel/clean", fd, e.currentTarget);
      });
    } else if (activeTab === "diff") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>双表差异对比（财务对账 / 版本核对）</span></div>
          <div class="grid-2">
            <div id="dz-old"></div>
            <div id="dz-new"></div>
          </div>
          <div id="diff-preview"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field">
              <label>主键列名 *（逗号分隔，可点击上方列名填入）</label>
              <input id="p-keys" type="text" placeholder="例如：订单编号 或 部门, 工号" />
            </div>
            <div class="field">
              <label>限定对比列（留空默认对比全部公共列）</label>
              <input id="p-cmp" type="text" placeholder="留空表示全列对比" />
            </div>
            <div class="field">
              <label>表头行号</label>
              <input id="p-hr" type="number" min="1" value="1" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">生成四页差异报告</button>
          </div>
        </div>
      `;
      const oldSheetState = { sheet: null };
      let loadPrev = null;
      const dzOld = createDropZone(host.querySelector("#dz-old"), {
        accept: ".xlsx,.xlsm,.csv",
        title: "旧版表格（基准表）*",
        onChange: () => loadPrev && loadPrev(null),
      });
      const dzNew = createDropZone(host.querySelector("#dz-new"), {
        accept: ".xlsx,.xlsm,.csv",
        title: "新版表格（对比表）*",
      });
      loadPrev = mountPreviewLoader(
        dzOld,
        host.querySelector("#diff-preview"),
        host.querySelector("#p-hr"),
        (col) => appendChipToInput(host.querySelector("#p-keys"), col, true),
        oldSheetState
      );
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const oldF = dzOld.getFile();
        const newF = dzNew.getFile();
        const keys = splitCsv(host.querySelector("#p-keys").value);
        if (!oldF || !newF) return showToast("请同时上传旧版和新版表格文件", true);
        if (keys.length === 0) return showToast("请至少填写一个主键列名", true);
        const fd = new FormData();
        fd.append("old_file", oldF);
        fd.append("new_file", newF);
        fd.append(
          "params_json",
          JSON.stringify({
            old_sheet: oldSheetState.sheet === "CSV" ? null : oldSheetState.sheet,
            header_row: Number(host.querySelector("#p-hr").value || 1),
            key_columns: keys,
            compare_columns: splitCsv(host.querySelector("#p-cmp").value),
          })
        );
        runJob("/api/excel/diff", fd, e.currentTarget);
      });
    } else if (activeTab === "aggregate") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>分组汇总统计</span></div>
          <div id="dz-agg"></div>
          <div id="agg-preview"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field">
              <label>表头行号</label>
              <input id="p-hr" type="number" min="1" value="1" />
            </div>
            <div class="field">
              <label>分组维度列 *（点击上方列名可快速填入）</label>
              <input id="p-grp" type="text" placeholder="例如：部门" />
            </div>
            <div class="field full">
              <label>聚合规则（每行一条：列名:sum|mean|count|min|max）*</label>
              <textarea id="p-aggs" class="mono" rows="3" placeholder="销售额:sum&#10;完成率:mean"></textarea>
            </div>
            <div class="field full">
              <label class="checkbox-row"><input id="p-tot" type="checkbox" checked /><span>底部追加加粗总计行</span></label>
              <label class="checkbox-row"><input id="p-chart" type="checkbox" checked /><span>在表格右侧插入原生柱状图</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">生成分组汇总表</button>
          </div>
        </div>
      `;
      const sheetState = { sheet: null };
      let loadPrev = null;
      const dz = createDropZone(host.querySelector("#dz-agg"), {
        accept: ".xlsx,.xlsm,.csv",
        title: "拖拽或选择待汇总的 Excel / CSV 文件",
        hint: "自动输出千分位两位小数格式、总计行与柱状图。",
        onChange: () => loadPrev && loadPrev(null),
      });
      loadPrev = mountPreviewLoader(
        dz,
        host.querySelector("#agg-preview"),
        host.querySelector("#p-hr"),
        (col) => appendChipToInput(host.querySelector("#p-grp"), col, true),
        sheetState
      );
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        const groups = splitCsv(host.querySelector("#p-grp").value);
        const aggs = host
          .querySelector("#p-aggs")
          .value.split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean)
          .map((l) => {
            const [column, func = "sum"] = l.split(/[:：]/).map((x) => x.trim());
            return { column, func };
          })
          .filter((x) => x.column);
        if (!f) return showToast("请先上传表格文件", true);
        if (groups.length === 0 || aggs.length === 0) return showToast("请填写分组列和至少一条聚合规则", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append(
          "params_json",
          JSON.stringify({
            sheet_name: sheetState.sheet === "CSV" ? null : sheetState.sheet,
            header_row: Number(host.querySelector("#p-hr").value || 1),
            group_by: groups,
            aggregations: aggs,
            include_total_row: host.querySelector("#p-tot").checked,
            add_bar_chart: host.querySelector("#p-chart").checked,
          })
        );
        runJob("/api/excel/aggregate", fd, e.currentTarget);
      });
    }
  };

  draw();
}
