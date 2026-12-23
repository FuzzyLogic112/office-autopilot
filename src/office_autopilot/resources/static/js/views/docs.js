import { apiJson, apiPostForm, pollRun } from "../api.js";
import { createDropZone } from "../dropzone.js";
import { appState, escapeHtml, showToast } from "../state.js";

const TABS = [
  { id: "extract", label: "Word 表格反向汇总" },
  { id: "replace", label: "跨文档批量替换" },
  { id: "merge", label: "Word / PPT 合并" },
  { id: "convert", label: "离线格式转换与长图" },
  { id: "blueprint", label: "PPT 蓝图生成" },
  { id: "chart", label: "Excel → 图表 PPT" },
  { id: "images", label: "Word 提取图片" },
  { id: "outline", label: "PPT 提取大纲" },
  { id: "inspect", label: "文档统一检查" },
];

export function renderDocsView(root, ctx) {
  let activeTab = "extract";
  const loAvail = Boolean(appState.capabilities?.libreoffice_available);

  const draw = () => {
    root.innerHTML = `
      <div class="page-header">
        <h1>Word &amp; PPT 批量工具箱</h1>
        <p>反向采集几十份 Word 登记表成 Excel、跨文档保留样式查找替换（含超链接与干跑预检）、拖拽排序合并与离线交付。</p>
      </div>
      <div class="tab-bar">
        ${TABS.map(
          (t) =>
            `<button class="tab-btn ${t.id === activeTab ? "active" : ""}" data-tab="${t.id}" type="button">${t.label}</button>`
        ).join("")}
      </div>
      <div id="docs-host"></div>
      <div id="docs-result"></div>
    `;

    root.querySelectorAll(".tab-btn").forEach((b) =>
      b.addEventListener("click", () => {
        activeTab = b.dataset.tab;
        draw();
      })
    );

    const host = root.querySelector("#docs-host");
    const resHost = root.querySelector("#docs-result");

    const runJob = async (endpoint, fd, btn) => {
      btn.disabled = true;
      const oldText = btn.textContent;
      btn.textContent = "处理中...";
      try {
        const queued = await apiPostForm(endpoint, fd);
        const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
        ctx.renderRunResultPanel(resHost, rep);
        await ctx.refreshGlobals();
        showToast(rep.status === "failed" ? "处理失败，请查看详情" : "处理完成", rep.status === "failed");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = oldText;
      }
    };

    if (activeTab === "extract") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>批量提取 Word 登记表汇总到 Excel</span></div>
          <div id="dz-ext"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field">
              <label>提取模式</label>
              <select id="d-mode">
                <option value="kv_form">键值登记表（如 姓名 | 张三）</option>
                <option value="row_table">明细清单表（按首行表头汇总全部行）</option>
              </select>
            </div>
            <div class="field">
              <label>取值方向（kv_form 模式）</label>
              <select id="d-dir">
                <option value="right">标签右侧单元格</option>
                <option value="below">标签下方单元格</option>
              </select>
            </div>
            <div class="field">
              <label>指定抽取字段标签（逗号分隔，留空自动识别）</label>
              <input id="d-fields" type="text" placeholder="例如：姓名, 部门, 岗位, 联系电话" />
            </div>
            <div class="field">
              <label>必填漏填校验字段（逗号分隔）</label>
              <input id="d-req" type="text" placeholder="例如：姓名, 联系电话" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">提取并汇总为 Excel</button>
          </div>
        </div>
      `;
      const dz = createDropZone(host.querySelector("#dz-ext"), {
        accept: ".docx",
        multiple: true,
        title: "拖拽多份 .docx 登记表到这里",
        hint: "自动输出「汇总数据」与「缺漏汇总」两个工作表，支持在线预览结果。",
      });
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = dz.getFiles();
        if (files.length === 0) return showToast("请选择至少 1 份 .docx 文档", true);
        const splitCsv = (s) => s.split(/[,，]/).map((x) => x.trim()).filter(Boolean);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append(
          "params_json",
          JSON.stringify({
            mode: host.querySelector("#d-mode").value,
            label_direction: host.querySelector("#d-dir").value,
            field_labels: splitCsv(host.querySelector("#d-fields").value),
            required_fields: splitCsv(host.querySelector("#d-req").value),
          })
        );
        runJob("/api/docs/extract-tables", fd, e.currentTarget);
      });
    } else if (activeTab === "replace") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>Word / PPT 跨文档批量查找替换</span></div>
          <div id="dz-rep"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field full">
              <label>替换规则（每行一条，格式：查找词=>替换词）*</label>
              <textarea id="r-rules" class="mono" rows="4" placeholder="旧公司名称=>新科技有限公司&#10;2025年=>2026年"></textarea>
            </div>
            <div class="field full">
              <label class="checkbox-row"><input id="r-regex" type="checkbox" /><span>按正则表达式匹配</span></label>
              <label class="checkbox-row"><input id="r-icase" type="checkbox" /><span>忽略英文大小写</span></label>
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-dry" class="btn" type="button">干跑预检命中次数</button>
            <button id="btn-apply" class="btn btn-primary" type="button">执行批量替换</button>
          </div>
        </div>
      `;
      const dz = createDropZone(host.querySelector("#dz-rep"), {
        accept: ".docx,.pptx",
        multiple: true,
        title: "拖拽多份 Word 或 PPT 到这里",
        hint: "覆盖正文、超链接、表格、页眉页脚与 PPT 组合形状/备注，跨 Run 保留原样式。",
      });
      const submitReplace = (dryRun, btn) => {
        const files = dz.getFiles();
        if (files.length === 0) return showToast("请选择 .docx 或 .pptx 文件", true);
        const useRegex = host.querySelector("#r-regex").checked;
        const caseSensitive = !host.querySelector("#r-icase").checked;
        const rules = host
          .querySelector("#r-rules")
          .value.split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean)
          .map((l) => {
            const idx = l.indexOf("=>");
            if (idx < 0) return null;
            return { find: l.slice(0, idx), replace: l.slice(idx + 2), use_regex: useRegex, case_sensitive: caseSensitive };
          })
          .filter(Boolean);
        if (rules.length === 0) return showToast("请按「查找词=>替换词」填写至少一条规则", true);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append("params_json", JSON.stringify({ rules, dry_run: dryRun }));
        runJob("/api/docs/replace", fd, btn);
      };
      host.querySelector("#btn-dry").addEventListener("click", (e) => submitReplace(true, e.currentTarget));
      host.querySelector("#btn-apply").addEventListener("click", (e) => submitReplace(false, e.currentTarget));
    } else if (activeTab === "merge") {
      host.innerHTML = `
        <div class="grid-2">
          <div class="panel">
            <div class="panel-title"><span>合并多份 Word (.docx)</span></div>
            <div id="dz-mw"></div>
            <div style="margin-top:12px;">
              <label class="checkbox-row"><input id="mw-brk" type="checkbox" checked /><span>文档之间自动插入分页符</span></label>
            </div>
            <div class="btn-row">
              <button id="btn-mw" class="btn btn-primary" type="button">按顺序合并 Word</button>
            </div>
          </div>
          <div class="panel">
            <div class="panel-title"><span>合并多份 PPT (.pptx)</span></div>
            <div id="dz-mp"></div>
            <div class="field-hint" style="margin-top:12px;">支持 ↑↓ 调整顺序；多份含图 PPT 自动独立隔离媒体资源避免损坏。</div>
            <div class="btn-row">
              <button id="btn-mp" class="btn btn-primary" type="button">按顺序合并 PPT</button>
            </div>
          </div>
        </div>
      `;
      const dzW = createDropZone(host.querySelector("#dz-mw"), {
        accept: ".docx",
        multiple: true,
        reorderable: true,
        title: "拖拽多份 Word 文档（支持 ↑↓ 排序）",
      });
      const dzP = createDropZone(host.querySelector("#dz-mp"), {
        accept: ".pptx",
        multiple: true,
        reorderable: true,
        title: "拖拽多份 PPT 演示稿（支持 ↑↓ 排序）",
      });
      host.querySelector("#btn-mw").addEventListener("click", (e) => {
        const files = dzW.getFiles();
        if (files.length < 2) return showToast("请添加至少 2 份 .docx 文件", true);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append("params_json", JSON.stringify({ page_break_between: host.querySelector("#mw-brk").checked }));
        runJob("/api/docs/merge-word", fd, e.currentTarget);
      });
      host.querySelector("#btn-mp").addEventListener("click", (e) => {
        const files = dzP.getFiles();
        if (files.length < 2) return showToast("请添加至少 2 份 .pptx 文件", true);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append("params_json", "{}");
        runJob("/api/docs/merge-ppt", fd, e.currentTarget);
      });
    } else if (activeTab === "convert") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>离线格式转换与逐页/长图导出</span></div>
          ${
            !loAvail
              ? `<div class="alert alert-warn">未检测到本机 LibreOffice：仅支持将 PDF 转为 PNG / 纵向长图。安装 LibreOffice 后即可解锁 Office 文档转 PDF 与旧格式升级。</div>`
              : `<div class="alert alert-ok">本机 LibreOffice 已就绪（隔离用户配置运行，不与已打开文档冲突）。</div>`
          }
          <div id="dz-conv"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field">
              <label>目标输出格式</label>
              <select id="c-fmt">
                <option value="pdf" ${loAvail ? "" : "disabled"}>PDF 文档 (.pdf)</option>
                <option value="png">逐页高清图片 (.png，支持在线缩略图预览)</option>
                <option value="long_png">纵向拼接长图 (_long_image.png，适合手机查阅)</option>
                <option value="docx" ${loAvail ? "" : "disabled"}>升级为现代 Word (.docx)</option>
                <option value="xlsx" ${loAvail ? "" : "disabled"}>升级为现代 Excel (.xlsx)</option>
                <option value="pptx" ${loAvail ? "" : "disabled"}>升级为现代 PPT (.pptx)</option>
              </select>
            </div>
            <div class="field">
              <label>图片导出分辨率 (DPI)</label>
              <input id="c-dpi" type="number" min="72" max="400" value="200" />
            </div>
          </div>
          <div class="btn-row">
            <button id="btn-run" class="btn btn-primary" type="button">开始离线转换</button>
          </div>
        </div>
      `;
      if (!loAvail) host.querySelector("#c-fmt").value = "png";
      const dz = createDropZone(host.querySelector("#dz-conv"), {
        accept: ".docx,.xlsx,.pptx,.doc,.xls,.ppt,.pdf",
        multiple: true,
        title: "拖拽待转换的 Office 文档或 PDF 到这里",
      });
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = dz.getFiles();
        if (files.length === 0) return showToast("请选择待转换文件", true);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append(
          "params_json",
          JSON.stringify({
            target_format: host.querySelector("#c-fmt").value,
            dpi: Number(host.querySelector("#c-dpi").value || 200),
            bundle_zip: true,
          })
        );
        runJob("/api/docs/convert", fd, e.currentTarget);
      });

    } else if (activeTab === "blueprint") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title">
            <span>PPT JSON 蓝图生成（6 种版式 × 3 套主题，零 AI 确定性排版）</span>
            <button id="bp-sample" class="btn btn-sm" type="button">填入示例蓝图</button>
          </div>
          <div class="field full">
            <label>蓝图 JSON *</label>
            <textarea id="bp-text" class="mono" rows="14" placeholder='{"title": "...", "theme": "slate", "slides": [{"type": "cover", ...}]}'></textarea>
            <div class="field-hint">支持版式：cover / section / kpi / bullets / table / closing；主题：slate（石板绿）/ warm（暖陶色）/ mono（黑白灰）。</div>
          </div>
          <div class="form-grid" style="margin-top:12px;">
            <div class="field"><label>主题覆盖（留空使用蓝图内 theme）</label>
              <select id="bp-theme">
                <option value="">跟随蓝图</option>
                <option value="slate">slate · 石板绿</option>
                <option value="warm">warm · 暖陶色</option>
                <option value="mono">mono · 黑白灰</option>
              </select>
            </div>
            <div class="field"><label>输出文件名</label><input id="bp-out" type="text" value="presentation.pptx" /></div>
          </div>
          <div class="btn-row"><button id="btn-bp-run" class="btn btn-primary" type="button">生成 PPT 演示文稿</button></div>
        </div>`;
      host.querySelector("#bp-sample").addEventListener("click", async () => {
        try {
          const sample = await apiJson("/api/ppt/blueprint/sample");
          host.querySelector("#bp-text").value = sample.text;
          showToast("已填入示例蓝图，可直接生成");
        } catch (err) {
          showToast(err.message, true);
        }
      });
      host.querySelector("#btn-bp-run").addEventListener("click", async (e) => {
        const text = host.querySelector("#bp-text").value.trim();
        if (!text) return showToast("请填写蓝图 JSON（可点击「填入示例蓝图」）", true);
        let blueprint;
        try {
          blueprint = JSON.parse(text);
        } catch (err) {
          return showToast(`蓝图 JSON 解析失败：${err.message}`, true);
        }
        const btn = e.currentTarget;
        btn.disabled = true;
        btn.textContent = "生成中...";
        try {
          const queued = await apiJson("/api/ppt/blueprint", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              blueprint,
              theme: host.querySelector("#bp-theme").value,
              output_name: host.querySelector("#bp-out").value.trim() || "presentation.pptx",
            }),
          });
          const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
          ctx.renderRunResultPanel(resHost, rep);
          await ctx.refreshGlobals();
          showToast(rep.status === "failed" ? "生成失败，请查看详情" : "PPT 蓝图已生成", rep.status === "failed");
        } catch (err) {
          showToast(err.message, true);
        } finally {
          btn.disabled = false;
          btn.textContent = "生成 PPT 演示文稿";
        }
      });
    } else if (activeTab === "chart") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>Excel / CSV → 5 页原生可编辑图表 PPT（自动列推断 + 双轴组合图）</span></div>
          <div id="dz-chart"></div>
          <div class="btn-row">
            <button id="chart-preview" class="btn" type="button">读取数据源预览与智能建议</button>
          </div>
          <div id="chart-info"></div>
          <div class="form-grid" style="margin-top:12px;">
            <div class="field"><label>类别列（留空使用智能建议）</label><input id="ch-cat" type="text" /></div>
            <div class="field"><label>数值列（逗号分隔，留空使用智能建议）</label><input id="ch-vals" type="text" /></div>
            <div class="field"><label>图表类型</label>
              <select id="ch-type">
                <option value="column">簇状柱状图</option>
                <option value="bar">条形图</option>
                <option value="line">折线图</option>
                <option value="pie">饼图</option>
              </select>
            </div>
            <div class="field"><label>聚合方式（长表建议求和）</label>
              <select id="ch-agg">
                <option value="">不聚合（逐行展示）</option>
                <option value="sum">求和</option>
                <option value="avg">平均</option>
                <option value="count">计数</option>
              </select>
            </div>
            <div class="field"><label>主题</label>
              <select id="ch-theme">
                <option value="slate">slate · 石板绿</option>
                <option value="warm">warm · 暖陶色</option>
                <option value="mono">mono · 黑白灰</option>
              </select>
            </div>
            <div class="field"><label>标题（可选）</label><input id="ch-title" type="text" /></div>
            <div class="field"><label>输出文件名</label><input id="ch-out" type="text" value="chart_deck.pptx" /></div>
          </div>
          <div class="btn-row"><button id="btn-ch-run" class="btn btn-primary" type="button">生成图表 PPT</button></div>
        </div>`;
      const dz = createDropZone(host.querySelector("#dz-chart"), {
        accept: ".xlsx,.xlsm,.csv",
        title: "拖拽数据源 Excel / CSV 到这里",
        hint: "自动识别类别列与数值列；量级差超过 10 倍的系列自动使用右侧次坐标轴。",
      });
      host.querySelector("#chart-preview").addEventListener("click", async (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择数据源文件", true);
        const btn = e.currentTarget;
        btn.disabled = true;
        try {
          const fd = new FormData();
          fd.append("file", f);
          const prof = await apiPostForm("/api/ppt/chart/preview", fd);
          host.querySelector("#chart-info").innerHTML = `
            <div class="alert alert-ok" style="margin-top:12px;">
              工作表「${escapeHtml(prof.sheet || "")}」共 ${escapeHtml(prof.total_rows)} 行 · 列：${(prof.columns || []).map((c) => `<code>${escapeHtml(c)}</code>`).join(" ")}
              <div class="field-hint" style="margin-top:6px;">智能建议：类别列「${escapeHtml(prof.suggested?.category_column || "")}」 · 数值列「${(prof.suggested?.value_columns || []).join("、")}」 · 聚合：${escapeHtml(prof.suggested?.aggregate || "不聚合")}</div>
            </div>`;
          host.querySelector("#ch-cat").value = prof.suggested?.category_column || "";
          host.querySelector("#ch-vals").value = (prof.suggested?.value_columns || []).join(", ");
          host.querySelector("#ch-agg").value = prof.suggested?.aggregate || "";
          host.querySelector("#ch-type").value = prof.suggested?.chart_type || "column";
          host.querySelector("#ch-theme").value = prof.suggested?.theme || "slate";
          host.querySelector("#ch-title").value = prof.suggested?.title || "";
          showToast("已读取数据源并填入智能建议");
        } catch (err) {
          showToast(err.message, true);
        } finally {
          btn.disabled = false;
        }
      });
      host.querySelector("#btn-ch-run").addEventListener("click", async (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择数据源文件", true);
        const vals = host.querySelector("#ch-vals").value.split(/[,，]/).map((x) => x.trim()).filter(Boolean);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", JSON.stringify({
          category_column: host.querySelector("#ch-cat").value.trim(),
          value_columns: vals,
          chart_type: host.querySelector("#ch-type").value,
          aggregate: host.querySelector("#ch-agg").value,
          theme: host.querySelector("#ch-theme").value,
          title: host.querySelector("#ch-title").value.trim(),
          output_name: host.querySelector("#ch-out").value.trim() || "chart_deck.pptx",
        }));
        runJob("/api/ppt/chart", fd, e.currentTarget);
      });
    } else if (activeTab === "images") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>提取 Word 文档中的内嵌图片（含页眉页脚媒体，附 manifest.json）</span></div>
          <div id="dz-img"></div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">提取图片并打包 ZIP</button></div>
        </div>`;
      const dz = createDropZone(host.querySelector("#dz-img"), {
        accept: ".docx",
        title: "拖拽一个 .docx 文件到这里",
        hint: "输出 ZIP：图片按「文档名_图01_原文件名」命名，并附 manifest.json 清单。",
      });
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择 .docx 文件", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", "{}");
        runJob("/api/docs/extract-images", fd, e.currentTarget);
      });
    } else if (activeTab === "outline") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>提取 PPT 大纲（标题、正文、表格、备注）</span></div>
          <div id="dz-outline"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>输出格式</label>
              <select id="o-fmt">
                <option value="xlsx">Excel 大纲 (.xlsx：幻灯片清单 + 表格明细)</option>
                <option value="md">Markdown 大纲 (.md)</option>
                <option value="both">同时导出 Excel + Markdown（ZIP）</option>
              </select>
            </div>
            <div class="field"><label>输出文件名（不含扩展名）</label><input id="o-name" type="text" value="ppt_outline" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">提取 PPT 大纲</button></div>
        </div>`;
      const dz = createDropZone(host.querySelector("#dz-outline"), {
        accept: ".pptx",
        multiple: true,
        reorderable: true,
        title: "拖拽一份或多份 .pptx 到这里",
        hint: "无标题占位符的页面会按「字号大且靠上」自动推断主标题。",
      });
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = dz.getFiles();
        if (files.length === 0) return showToast("请至少选择 1 份 .pptx 文件", true);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append("params_json", JSON.stringify({
          format: host.querySelector("#o-fmt").value,
          output_name: host.querySelector("#o-name").value.trim() || "ppt_outline",
        }));
        runJob("/api/ppt/extract-outline", fd, e.currentTarget);
      });
    } else if (activeTab === "inspect") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>统一文档检查：大纲、统计、占位符与问题列表</span></div>
          <div id="dz-insp"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field full">
              <label class="checkbox-row"><input id="i-strict" type="checkbox" /><span>严格模式（存在警告时标记不通过）</span></label>
            </div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">开始检查</button></div>
        </div>
        <div id="inspect-result"></div>`;
      const inspHost = host.querySelector("#inspect-result");
      const dz = createDropZone(host.querySelector("#dz-insp"), {
        accept: ".docx,.xlsx,.xlsm,.pptx,.csv,.pdf,.json",
        title: "拖拽待检查文档（docx / xlsx / pptx / csv / pdf）到这里",
      });
      host.querySelector("#btn-run").addEventListener("click", async (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择待检查文件", true);
        const btn = e.currentTarget;
        btn.disabled = true;
        btn.textContent = "检查中...";
        inspHost.innerHTML = `<div class="field-hint">正在分析文档...</div>`;
        try {
          const fd = new FormData();
          fd.append("file", f);
          fd.append("strict", host.querySelector("#i-strict").checked ? "true" : "false");
          const info = await apiPostForm("/api/docs/inspect", fd);
          const issues = info.issues || [];
          const stats = info.stats || {};
          const ph = info.placeholders || {};
          inspHost.innerHTML = `
            <div class="panel">
              <div class="panel-title">
                <span>检查结果 · ${escapeHtml(info.name || f.name)}（${escapeHtml(info.kind || "")}）</span>
                <span class="badge badge-${info.valid ? "success" : "failed"}">${info.valid ? "有效" : "无效"}</span>
              </div>
              <div class="file-chips" style="margin:10px 0;">
                <span class="chip">大小: ${escapeHtml(info.size_human || "-")}</span>
                <span class="chip">占位符: ${escapeHtml(ph.total ?? 0)} 处 ${ph.names?.length ? `（${escapeHtml(ph.names.join(", "))}）` : ""}</span>
                <span class="chip">警告: ${escapeHtml(info.warnings ?? 0)}</span>
                <span class="chip">错误: ${escapeHtml(info.errors ?? 0)}</span>
              </div>
              ${
                Object.keys(stats).length
                  ? `<div class="table-wrap"><table class="data-table"><thead><tr><th>统计项</th><th>值</th></tr></thead><tbody>
                      ${Object.entries(stats).map(([k, v]) => `<tr><td>${escapeHtml(k)}</td><td>${escapeHtml(typeof v === "object" ? JSON.stringify(v) : v)}</td></tr>`).join("")}
                    </tbody></table></div>`
                  : ""
              }
              ${
                issues.length
                  ? `<div class="alert alert-warn" style="margin-top:12px;"><strong>问题列表（${issues.length}）</strong><ul style="margin:6px 0 0;padding-left:18px;">
                      ${issues.map((it) => `<li><code>[${escapeHtml(it.severity)}] ${escapeHtml(it.code)}</code> ${escapeHtml(it.message)}</li>`).join("")}
                    </ul></div>`
                  : `<div class="alert alert-ok" style="margin-top:12px;">未发现结构性问题。</div>`
              }
            </div>`;
        } catch (err) {
          inspHost.innerHTML = `<div class="alert alert-danger">${escapeHtml(err.message)}</div>`;
          showToast(err.message, true);
        } finally {
          btn.disabled = false;
          btn.textContent = "开始检查";
        }
      });
    }
  };

  draw();
}