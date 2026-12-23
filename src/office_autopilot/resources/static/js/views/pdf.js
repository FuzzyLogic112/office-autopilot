import { apiPostForm, pollRun } from "../api.js";
import { createDropZone } from "../dropzone.js";
import { escapeHtml, showToast } from "../state.js";

const TABS = [
  { id: "merge", label: "PDF 合并" },
  { id: "split", label: "拆分 / 抽页" },
  { id: "watermark", label: "中文水印" },
  { id: "encrypt", label: "AES 加密" },
  { id: "decrypt", label: "解密" },
  { id: "text", label: "提取文字" },
  { id: "tables", label: "提取表格" },
  { id: "inspect", label: "PDF 检查" },
];

export function renderPdfView(root, ctx) {
  let activeTab = "merge";

  const draw = () => {
    root.innerHTML = `
      <div class="page-header">
        <h1>PDF 工具箱</h1>
        <p>纯 Python 本地 PDF 处理，无需 LibreOffice：合并、按页码/每 N 页拆分、中文半透明水印（内置文泉驿字体嵌入）、AES-256 加解密、逐页文字与表格识别、PDF 体检。</p>
      </div>
      <div class="tab-bar">
        ${TABS.map((t) => `<button class="tab-btn ${t.id === activeTab ? "active" : ""}" data-tab="${t.id}" type="button">${t.label}</button>`).join("")}
      </div>
      <div id="pdf-host"></div>
      <div id="pdf-result"></div>
    `;
    root.querySelectorAll(".tab-btn").forEach((b) =>
      b.addEventListener("click", () => {
        activeTab = b.dataset.tab;
        draw();
      })
    );

    const host = root.querySelector("#pdf-host");
    const resHost = root.querySelector("#pdf-result");

    const runJob = async (endpoint, fd, btn) => {
      btn.disabled = true;
      const old = btn.textContent;
      btn.textContent = "处理中...";
      try {
        const queued = await apiPostForm(endpoint, fd);
        const rep = await pollRun(queued.run_id, (t) => ctx.renderRunResultPanel(resHost, t));
        ctx.renderRunResultPanel(resHost, rep);
        await ctx.refreshGlobals();
        showToast(rep.status === "failed" ? "处理失败，请查看详情" : "PDF 处理完成", rep.status === "failed");
      } catch (err) {
        showToast(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = old;
      }
    };

    const makeDz = (sel, multiple, title) =>
      createDropZone(host.querySelector(sel), {
        accept: ".pdf",
        multiple,
        reorderable: multiple,
        title,
        hint: multiple ? "支持 ↑↓ 调整合并顺序；加密 PDF 可在右侧填写打开密码。" : "拖拽或点击选择一个 .pdf 文件",
      });

    if (activeTab === "merge") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>合并多个 PDF</span></div>
          <div id="dz-pdf-merge"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>输出文件名</label><input id="f-out" type="text" value="merged.pdf" /></div>
            <div class="field"><label>加密 PDF 密码（可选）</label><input id="f-pwd" type="password" placeholder="输入源 PDF 的打开密码" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">开始合并 PDF</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-merge", true, "拖拽多个 .pdf 到这里（支持 ↑↓ 排序）");
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const files = dz.getFiles();
        if (files.length < 1) return showToast("请至少选择 1 个 PDF 文件", true);
        const fd = new FormData();
        files.forEach((f) => fd.append("files", f));
        fd.append("params_json", JSON.stringify({
          output_name: host.querySelector("#f-out").value.trim() || "merged.pdf",
          password: host.querySelector("#f-pwd").value,
        }));
        runJob("/api/pdf/merge", fd, e.currentTarget);
      });
    } else if (activeTab === "split") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>拆分 PDF / 抽取指定页码范围</span></div>
          <div id="dz-pdf-split"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>拆分模式</label>
              <select id="s-mode">
                <option value="single">每页拆成一个 PDF</option>
                <option value="ranges">按页码范围抽取（1-3,5,8-10）</option>
                <option value="chunks">每 N 页一组</option>
              </select>
            </div>
            <div class="field"><label>页码范围（ranges 模式）</label><input id="s-ranges" type="text" placeholder="1-3,5,8-10" /></div>
            <div class="field"><label>每组页数（chunks 模式）</label><input id="s-chunk" type="number" min="1" value="2" /></div>
            <div class="field"><label>加密 PDF 密码（可选）</label><input id="s-pwd" type="password" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">开始拆分 PDF</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-split", false, "拖拽一个 .pdf 到这里");
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择待拆分的 PDF", true);
        const mode = host.querySelector("#s-mode").value;
        const params = { mode, password: host.querySelector("#s-pwd").value };
        if (mode === "ranges") params.ranges = host.querySelector("#s-ranges").value.trim();
        if (mode === "chunks") params.chunk_size = Number(host.querySelector("#s-chunk").value || 1);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", JSON.stringify(params));
        runJob("/api/pdf/split", fd, e.currentTarget);
      });
    } else if (activeTab === "watermark") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>中文半透明文字水印（内置文泉驿正黑字体，自动嵌入字形）</span></div>
          <div id="dz-pdf-wm"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field full"><label>水印文字 *</label><input id="w-text" type="text" value="内部资料 · 仅供内部使用" /></div>
            <div class="field"><label>字号</label><input id="w-size" type="number" min="8" max="300" value="48" /></div>
            <div class="field"><label>透明度（0–1）</label><input id="w-opacity" type="number" step="0.05" min="0.01" max="1" value="0.15" /></div>
            <div class="field"><label>旋转角度（-90–90）</label><input id="w-angle" type="number" value="45" /></div>
            <div class="field"><label>颜色</label><input id="w-color" type="text" value="#6B6A63" /></div>
            <div class="field"><label>加密 PDF 密码（可选）</label><input id="w-pwd" type="password" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">添加水印</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-wm", false, "拖拽一个 .pdf 到这里");
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择 PDF 文件", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", JSON.stringify({
          text: host.querySelector("#w-text").value.trim(),
          font_size: Number(host.querySelector("#w-size").value || 48),
          opacity: Number(host.querySelector("#w-opacity").value || 0.15),
          angle: Number(host.querySelector("#w-angle").value || 45),
          color: host.querySelector("#w-color").value.trim() || "#6B6A63",
          password: host.querySelector("#w-pwd").value,
        }));
        runJob("/api/pdf/watermark", fd, e.currentTarget);
      });
    } else if (activeTab === "encrypt") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>为 PDF 设置打开密码（AES-256，缺少 cryptography 时回退 AES-128）</span></div>
          <div id="dz-pdf-enc"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>打开密码 *（至少 4 位）</label><input id="e-pwd" type="password" /></div>
            <div class="field"><label>所有者密码（可选）</label><input id="e-owner" type="password" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">加密 PDF</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-enc", false, "拖拽一个 .pdf 到这里");
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择 PDF 文件", true);
        const pwd = host.querySelector("#e-pwd").value;
        if (pwd.length < 4) return showToast("密码至少 4 位", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", JSON.stringify({ password: pwd, owner_password: host.querySelector("#e-owner").value }));
        runJob("/api/pdf/encrypt", fd, e.currentTarget);
      });
    } else if (activeTab === "decrypt") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>用正确密码解除 PDF 密码保护</span></div>
          <div id="dz-pdf-dec"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>打开密码</label><input id="d-pwd" type="password" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">解密 PDF</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-dec", false, "拖拽一个加密 .pdf 到这里");
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择 PDF 文件", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", JSON.stringify({ password: host.querySelector("#d-pwd").value }));
        runJob("/api/pdf/decrypt", fd, e.currentTarget);
      });
    } else if (activeTab === "text") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>逐页提取 PDF 文字</span></div>
          <div id="dz-pdf-text"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>导出格式</label>
              <select id="t-fmt">
                <option value="txt">纯文本 (.txt)</option>
                <option value="md">Markdown (.md，按页分节)</option>
                <option value="both">同时导出 TXT + Markdown（ZIP）</option>
              </select>
            </div>
            <div class="field"><label>加密 PDF 密码（可选）</label><input id="t-pwd" type="password" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">提取文字</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-text", false, "拖拽一个 .pdf 到这里");
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择 PDF 文件", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", JSON.stringify({ format: host.querySelector("#t-fmt").value, password: host.querySelector("#t-pwd").value }));
        runJob("/api/pdf/extract-text", fd, e.currentTarget);
      });
    } else if (activeTab === "tables") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>识别 PDF 表格并导出带样式的 Excel</span></div>
          <div id="dz-pdf-tbl"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>导出模式</label>
              <select id="b-mode">
                <option value="per_table">每张表一个工作表（附目录页）</option>
                <option value="merged">全部表格写入同一工作表</option>
              </select>
            </div>
            <div class="field"><label>加密 PDF 密码（可选）</label><input id="b-pwd" type="password" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">提取表格</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-tbl", false, "拖拽一个 .pdf 到这里");
      host.querySelector("#btn-run").addEventListener("click", (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择 PDF 文件", true);
        const fd = new FormData();
        fd.append("file", f);
        fd.append("params_json", JSON.stringify({ mode: host.querySelector("#b-mode").value, password: host.querySelector("#b-pwd").value }));
        runJob("/api/pdf/extract-tables", fd, e.currentTarget);
      });
    } else if (activeTab === "inspect") {
      host.innerHTML = `
        <div class="panel">
          <div class="panel-title"><span>PDF 体检：页数、元数据、加密状态、逐页文字量与问题列表</span></div>
          <div id="dz-pdf-insp"></div>
          <div class="form-grid" style="margin-top:16px;">
            <div class="field"><label>加密 PDF 密码（可选）</label><input id="i-pwd" type="password" /></div>
          </div>
          <div class="btn-row"><button id="btn-run" class="btn btn-primary" type="button">开始检查</button></div>
        </div>`;
      const dz = makeDz("#dz-pdf-insp", false, "拖拽一个 .pdf 到这里");
      host.querySelector("#btn-run").addEventListener("click", async (e) => {
        const f = dz.getFile();
        if (!f) return showToast("请先选择 PDF 文件", true);
        const btn = e.currentTarget;
        btn.disabled = true;
        btn.textContent = "检查中...";
        resHost.innerHTML = `<div class="field-hint">正在分析 PDF...</div>`;
        try {
          const fd = new FormData();
          fd.append("file", f);
          fd.append("password", host.querySelector("#i-pwd").value);
          const info = await apiPostForm("/api/pdf/inspect", fd);
          const issues = info.issues || [];
          const meta = info.metadata || {};
          resHost.innerHTML = `
            <div class="panel">
              <div class="panel-title">
                <span>检查结果 · ${escapeHtml(info.name || f.name)}</span>
                <span class="badge badge-${info.valid ? "success" : "failed"}">${info.valid ? "有效 PDF" : "无效 PDF"}</span>
              </div>
              <div class="file-chips" style="margin:10px 0;">
                <span class="chip">页数: ${escapeHtml(info.pages ?? "-")}</span>
                <span class="chip">加密: ${info.encrypted ? "是" : "否"}</span>
                <span class="chip">可提取文字: ${escapeHtml(info.total_text_chars ?? 0)} 字符</span>
                <span class="chip">警告: ${escapeHtml(info.warnings ?? 0)}</span>
                <span class="chip">错误: ${escapeHtml(info.errors ?? 0)}</span>
              </div>
              ${
                Object.keys(meta).length
                  ? `<div class="table-wrap"><table class="data-table"><thead><tr><th>元数据</th><th>值</th></tr></thead><tbody>
                      ${Object.entries(meta).map(([k, v]) => `<tr><td>${escapeHtml(k)}</td><td>${escapeHtml(v)}</td></tr>`).join("")}
                    </tbody></table></div>`
                  : ""
              }
              ${
                issues.length
                  ? `<div class="alert alert-warn" style="margin-top:12px;"><strong>问题列表（${issues.length}）</strong><ul style="margin:6px 0 0;padding-left:18px;">
                      ${issues.map((it) => `<li><code>[${escapeHtml(it.severity)}] ${escapeHtml(it.code)}</code> ${escapeHtml(it.message)}</li>`).join("")}
                    </ul></div>`
                  : `<div class="alert alert-ok" style="margin-top:12px;">未发现问题，PDF 结构正常。</div>`
              }
            </div>`;
        } catch (err) {
          resHost.innerHTML = `<div class="alert alert-danger">${escapeHtml(err.message)}</div>`;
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
