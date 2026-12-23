/* OfficeAutoPilot 前端逻辑 —— 原生 JavaScript，零框架、零外部依赖 */
(() => {
  'use strict';

  const $ = (sel, root = document) => root.querySelector(sel);
  const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  // ------------------------------------------------------------------
  // 三合一实时换肤（3 风格 × 浅 / 深）
  // ------------------------------------------------------------------
  const STYLE_KEY = 'oap_style';
  const THEME_KEY = 'oap_theme';
  const STYLE_LABELS = { editorial: '社论编辑风', hardware: '工程手册风', aurora: '极光暗黑风' };
  const THEME_COLORS = {
    editorial: ['#FAF6EE', '#12100E'],
    hardware: ['#F5F5F7', '#000000'],
    aurora: ['#F6F7FE', '#07070D'],
  };
  const TAB_LABELS = {
    overview: '01 · 总览 / 快速上手',
    'batch-fill': '02 · 模板批量生成',
    excel: '03 · Excel 工具',
    word: '04 · Word 工具',
    ppt: '05 · PPT 工具',
    workflow: '06 · 批处理工作流',
  };

  const state = {
    doctor: null,
    samples: null,
    jobId: null,
    dz: {},            // id -> {cfg, jobId, files:[{name,size,size_human}]}
    tablePreviews: {}, // dzId -> profile
    bfPreview: null,
    workflows: null,
    activeWfId: null,
    bpLoaded: false,
    metricRows: 0,
  };

  // ------------------------------------------------------------------
  // 小工具
  // ------------------------------------------------------------------
  const DL_ICON = '<svg viewBox="0 0 20 20" width="15" height="15" aria-hidden="true"><path d="M10 2v11m0 0l-4-4m4 4l4-4M3 16h14" stroke="currentColor" stroke-width="1.8" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>';

  async function api(path, opts = {}) {
    const { method = 'GET', json, form } = opts;
    const init = { method, headers: {} };
    if (json !== undefined) {
      init.headers['Content-Type'] = 'application/json';
      init.body = JSON.stringify(json);
    }
    if (form) init.body = form;
    let res;
    try {
      res = await fetch(path, init);
    } catch (e) {
      throw { code: 'network_error', message: '无法连接本地服务：' + e.message };
    }
    let payload = null;
    try { payload = await res.json(); } catch (e) { payload = null; }
    if (!payload) throw { code: 'bad_response', message: `服务器返回异常（HTTP ${res.status}）` };
    if (!res.ok || payload.ok === false) {
      const err = payload.error || { code: 'http_' + res.status, message: '请求失败' };
      throw err;
    }
    return payload.data;
  }

  function toast(message, type = 'info') {
    const wrap = $('#toast-wrap');
    while (wrap.children.length >= 3) wrap.removeChild(wrap.firstElementChild);
    const el = document.createElement('div');
    el.className = 'toast' + (type === 'error' ? ' error' : '');
    el.textContent = message;
    wrap.appendChild(el);
    setTimeout(() => { el.style.opacity = '0'; el.style.transition = 'opacity .25s'; }, 2600);
    setTimeout(() => el.remove(), 3000);
  }

  function fmtTime(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    if (isNaN(d)) return String(iso).slice(0, 19);
    const p = (n) => String(n).padStart(2, '0');
    return `${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
  }

  async function withBusy(btn, fn) {
    if (btn) { btn.classList.add('loading'); btn.disabled = true; }
    try {
      return await fn();
    } catch (err) {
      toast('✗ ' + (err.message || err), 'error');
      throw err;
    } finally {
      if (btn) { btn.classList.remove('loading'); btn.disabled = false; }
    }
  }

  function downloadsHtml(dls) {
    if (!dls || !dls.length) return '';
    const sorted = [...dls].sort((a, b) => (b.primary ? 1 : 0) - (a.primary ? 1 : 0));
    return '<div class="downloads">' + sorted.map((d) =>
      `<a class="dl-btn ${d.primary ? '' : 'secondary'}" href="${esc(d.url)}" download>${DL_ICON}<span>${esc(d.label || d.name)}</span>${d.size_human ? `<span class="dl-size">${esc(d.size_human)}</span>` : ''}</a>`
    ).join('') + '</div>';
  }

  function renderResult(el, opts) {
    const { title = '完成', stats = [], blocks = [], warnings = [], downloads = [], ok = true, extraHtml = '' } = opts;
    el.hidden = false;
    el.className = 'result ' + (ok ? 'ok' : 'err');
    let h = `<div class="result-head">${ok ? '✓' : '✗'} ${esc(title)}</div>`;
    if (stats.length) {
      h += '<div class="result-stats">' + stats.map((s) =>
        `<div class="stat"><div class="sk mono">${esc(s.label)}</div><div class="sv ${s.small ? 'small' : ''}">${esc(s.value)}</div></div>`
      ).join('') + '</div>';
    }
    if (warnings && warnings.length) {
      h += '<ul class="warn-list">' + warnings.map((w) => `<li>! ${esc(w)}</li>`).join('') + '</ul>';
    }
    if (extraHtml) h += extraHtml;
    for (const b of blocks) {
      h += `<div class="result-block"><div class="rb-title">${esc(b.title)}</div>${b.html}</div>`;
    }
    if (downloads && downloads.length) h += downloadsHtml(downloads);
    el.innerHTML = h;
    el.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  function renderError(el, err) {
    el.hidden = false;
    el.className = 'result err';
    el.innerHTML = `<div class="result-head">✗ 操作失败</div><div class="err-text">${esc(err.message || String(err))}</div>` +
      (err.code ? `<div class="hint mono" style="margin-top:4px">错误码：${esc(err.code)}</div>` : '');
    el.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  function miniList(items) {
    if (!items.length) return '<div class="empty">（无）</div>';
    return '<div class="mini-list">' + items.map((it) => {
      if (it.url) return `<a href="${esc(it.url)}" download><span>${esc(it.left)}</span><span class="mono">${esc(it.right || '')}</span></a>`;
      return `<span class="item"><span>${esc(it.left)}</span><span class="mono">${esc(it.right || '')}</span></span>`;
    }).join('') + '</div>';
  }

  function stepsHtml(steps) {
    return '<div class="step-list">' + steps.map((s) =>
      `<div class="step-row"><span class="op">${String(s.index).padStart(2, '0')} · ${esc(s.op)}</span><span class="sum">${esc(s.summary)}</span><span class="ms">${s.elapsed_ms} ms</span></div>`
    ).join('') + '</div>';
  }

  function diffHtml(files) {
    return files.map((f) => {
      let h = `<div class="result-block"><div class="rb-title">${esc(f.file)} · <span class="status-ok">${f.replacements} 处</span></div>`;
      if (f.samples && f.samples.length) {
        h += '<div class="diff-list">' + f.samples.map((s) =>
          `<div class="diff-line"><span class="before">…${esc(s.before)}…</span><br>→ <span class="after">…${esc(s.after)}…</span></div>`
        ).join('') + '</div>';
      }
      return h + '</div>';
    }).join('');
  }

  // ------------------------------------------------------------------
  // 三合一实时换肤 + 滑动分段指示器 + 滚动进度线
  // ------------------------------------------------------------------
  function getActiveStyle() {
    const s = document.documentElement.getAttribute('data-style');
    return STYLE_LABELS[s] ? s : 'editorial';
  }
  function getActiveTheme() {
    return document.documentElement.classList.contains('dark') ? 'dark' : 'light';
  }
  function updateMetaThemeColor() {
    const meta = document.getElementById('meta-theme-color');
    if (!meta) return;
    const pair = THEME_COLORS[getActiveStyle()] || THEME_COLORS.editorial;
    meta.setAttribute('content', getActiveTheme() === 'dark' ? pair[1] : pair[0]);
  }

  // 根据当前激活按钮的实测位置 / 宽度，驱动滑动指示块（Apple 式分段控件）
  function positionThumb(control) {
    if (!control) return;
    const thumb = control.querySelector('.seg-thumb, .subtab-thumb');
    const active = control.querySelector('.seg-btn.active, .subtab.active');
    if (!thumb || !active) return;
    const cr = control.getBoundingClientRect();
    const br = active.getBoundingClientRect();
    if (!br.width || !cr.width) return;
    const x = br.left - cr.left - control.clientLeft + control.scrollLeft;
    thumb.style.width = br.width + 'px';
    thumb.style.transform = 'translateX(' + x + 'px)';
  }

  function refreshThumbs(root = document) {
    $$('.seg-control', root).forEach(positionThumb);
    $$('.subtabs', root).forEach(positionThumb);
  }

  function applyStyle(style, persist = true) {
    if (!STYLE_LABELS[style]) style = 'editorial';
    document.documentElement.setAttribute('data-style', style);
    $$('[data-style-option]').forEach((b) => {
      const on = b.dataset.styleOption === style;
      b.classList.toggle('active', on);
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
    if (persist) { try { localStorage.setItem(STYLE_KEY, style); } catch (e) { /* ignore */ } }
    updateMetaThemeColor();
    requestAnimationFrame(() => refreshThumbs());
    setTimeout(() => refreshThumbs(), 140);
  }

  function applyTheme(theme, persist = true) {
    const dark = theme === 'dark';
    document.documentElement.classList.toggle('dark', dark);
    $$('[data-theme-option]').forEach((b) => {
      const on = b.dataset.themeOption === theme;
      b.classList.toggle('active', on);
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
    if (persist) { try { localStorage.setItem(THEME_KEY, theme); } catch (e) { /* ignore */ } }
    updateMetaThemeColor();
    requestAnimationFrame(() => refreshThumbs());
    setTimeout(() => refreshThumbs(), 140);
  }

  function setupStyleControls() {
    $$('[data-style-option]').forEach((b) => b.addEventListener('click', () => applyStyle(b.dataset.styleOption)));
    $$('[data-theme-option]').forEach((b) => b.addEventListener('click', () => applyTheme(b.dataset.themeOption)));
    // 与首帧恢复脚本对齐
    applyStyle(getActiveStyle(), false);
    applyTheme(getActiveTheme(), false);
  }

  function setupScrollProgress() {
    const bar = $('#scroll-progress');
    const topbar = $('#topbar');
    let ticking = false;
    const update = () => {
      ticking = false;
      const doc = document.documentElement;
      const y = window.scrollY || doc.scrollTop || 0;
      const max = Math.max(0, doc.scrollHeight - doc.clientHeight);
      const p = max > 0 ? Math.min(1, Math.max(0, y / max)) : 0;
      if (bar) bar.style.transform = 'scaleX(' + p + ')';
      if (topbar) topbar.classList.toggle('is-scrolled', y > 6);
    };
    const onScroll = () => {
      if (!ticking) { ticking = true; requestAnimationFrame(update); }
    };
    window.addEventListener('scroll', onScroll, { passive: true });
    window.addEventListener('resize', () => { refreshThumbs(); onScroll(); });
    update();
  }

  // ------------------------------------------------------------------
  // 标签页切换
  // ------------------------------------------------------------------
  function activateTab(name) {
    const nav = $(`.nav-item[data-tab="${name}"]`);
    if (!nav) return;
    $$('.nav-item').forEach((b) => {
      const on = b.dataset.tab === name;
      b.classList.toggle('active', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    $$('.panel').forEach((p) => p.classList.toggle('active', p.id === 'panel-' + name));
    const crumb = $('#topbar-crumb');
    if (crumb) crumb.textContent = TAB_LABELS[name] || name;
    window.scrollTo({ top: 0, behavior: 'instant' in window ? 'instant' : 'auto' });
    if (name === 'overview') refreshJobs();
    if (name === 'ppt' && !state.bpLoaded) loadBlueprintSample(false);
    if (name === 'workflow') { loadWorkflows(); refreshJobs(); }
    const panel = document.getElementById('panel-' + name);
    requestAnimationFrame(() => refreshThumbs(panel || document));
    try { history.replaceState(null, '', '#' + name); } catch (e) { /* ignore */ }
  }

  function setupTabs() {
    $$('.nav-item').forEach((b) => b.addEventListener('click', () => activateTab(b.dataset.tab)));
    $$('[data-goto]').forEach((b) => b.addEventListener('click', () => activateTab(b.dataset.goto)));
    $$('.subtabs').forEach((group) => {
      const ids = $$('.subtab', group).map((b) => b.dataset.sub);
      $$('.subtab', group).forEach((btn) => {
        btn.addEventListener('click', () => {
          $$('.subtab', group).forEach((b) => b.classList.toggle('active', b === btn));
          ids.forEach((id) => {
            const sp = document.getElementById('sub-' + id);
            if (sp) sp.classList.toggle('active', id === btn.dataset.sub);
          });
          positionThumb(group);
          requestAnimationFrame(() => positionThumb(group));
        });
      });
    });
  }

  // ------------------------------------------------------------------
  // 拖拽上传区
  // ------------------------------------------------------------------
  function renderDzFiles(id) {
    const dz = state.dz[id];
    const box = document.getElementById(id + '-files');
    if (!box || !dz) return;
    if (!dz.files.length) { box.innerHTML = ''; return; }
    box.innerHTML = dz.files.map((f, i) =>
      `<span class="file-chip"><span class="fn" title="${esc(f.name)}">${esc(f.name)}</span><span class="fs">${esc(f.size_human || '')}</span><button type="button" data-dz-remove="${esc(id)}" data-idx="${i}" aria-label="移除文件">×</button></span>`
    ).join('');
  }

  async function uploadToDz(id, fileList) {
    const dz = state.dz[id];
    if (!dz) return;
    if (!dz.cfg.multiple && fileList.length > 1) fileList = [fileList[0]];
    const fd = new FormData();
    if (state.jobId) fd.append('job_id', state.jobId);
    fileList.forEach((f) => fd.append('files', f));
    const data = await api('/api/upload', { method: 'POST', form: fd });
    state.jobId = data.job_id;
    dz.jobId = data.job_id;
    dz.files = dz.cfg.multiple ? data.files : data.files.slice(0, 1);
    renderDzFiles(id);
    await onDzChanged(id);
  }

  async function handleDzFiles(id, files) {
    try {
      await withBusy(null, async () => { await uploadToDz(id, files); });
      toast(`已上传 ${files.length} 个文件`);
    } catch (err) {
      toast('✗ 上传失败：' + (err.message || err), 'error');
    }
  }

  function setupDropzones() {
    $$('.dropzone').forEach((dz) => {
      const id = dz.id;
      const cfg = {
        accept: dz.dataset.accept || '',
        multiple: dz.dataset.multiple === 'true',
        preview: dz.dataset.preview || null,
      };
      state.dz[id] = { cfg, jobId: null, files: [] };
      const input = document.createElement('input');
      input.type = 'file';
      input.hidden = true;
      input.multiple = cfg.multiple;
      if (cfg.accept) input.accept = cfg.accept;
      dz.appendChild(input);
      dz.addEventListener('click', (e) => { if (e.target.closest('input')) return; input.click(); });
      input.addEventListener('change', async () => {
        const files = Array.from(input.files || []);
        input.value = '';
        if (files.length) await handleDzFiles(id, files);
      });
      ['dragenter', 'dragover'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); e.stopPropagation(); dz.classList.add('dragover'); }));
      ['dragleave', 'drop'].forEach((ev) => dz.addEventListener(ev, (e) => { e.preventDefault(); e.stopPropagation(); dz.classList.remove('dragover'); }));
      dz.addEventListener('drop', async (e) => {
        const files = Array.from((e.dataTransfer && e.dataTransfer.files) || []);
        if (files.length) await handleDzFiles(id, files);
      });
    });
    document.addEventListener('click', async (e) => {
      const btn = e.target.closest('[data-dz-remove]');
      if (!btn) return;
      const id = btn.dataset.dzRemove;
      const idx = Number(btn.dataset.idx);
      const dz = state.dz[id];
      if (!dz) return;
      dz.files.splice(idx, 1);
      if (!dz.files.length) dz.jobId = null;
      renderDzFiles(id);
      await onDzChanged(id);
    });
  }

  async function onDzChanged(id) {
    if (id === 'dz-bf-template' || id === 'dz-bf-data') updateBfHint();
    const dz = state.dz[id];
    if (dz && dz.cfg.preview) await loadTablePreview(id);
  }

  function getRefs(id) {
    const dz = state.dz[id];
    if (!dz) return [];
    return dz.files.map((f) => ({ job_id: dz.jobId, file: f.name }));
  }
  function getNames(id) { return (state.dz[id]?.files || []).map((f) => f.name); }

  // ------------------------------------------------------------------
  // 示例文件
  // ------------------------------------------------------------------
  function renderSampleResult(data) {
    const box = $('#sample-result');
    box.hidden = false;
    const items = (data.files || []).map((f) => `
      <div class="sample-item">
        <div class="sample-item-top">
          <a href="${esc(f.url)}" download>${esc(f.name)}</a>
          <span class="badge ${f.kind === 'json' ? 'badge-amber' : 'badge-green'}">${esc(String(f.kind).toUpperCase())}</span>
        </div>
        <div class="desc">${esc(f.description || '')}</div>
        <div class="desc mono">${esc(f.size_human || '')}${f.use_for ? ' · ' + esc(f.use_for) : ''}</div>
      </div>`).join('');
    const dirLine = data.downloads_dir
      ? `同时已复制到本机下载目录：<code>${esc(data.downloads_dir)}</code>`
      : `示例文件保存在：<code>${esc(data.samples_dir || '')}</code>`;
    box.innerHTML = `
      <h3>✓ 示例文件已就绪 <span class="badge badge-green">${data.count} 个文件</span></h3>
      <div class="hint">${dirLine}</div>
      <div class="sample-grid">${items}</div>
      <div class="action-row">
        <button class="btn btn-primary btn-sm" id="btn-sample-to-bf">用示例体验「模板批量生成」→</button>
        <button class="btn btn-ghost btn-sm" data-goto="workflow">用示例运行「批处理工作流」→</button>
        <button class="btn btn-ghost btn-sm" data-goto="excel">去 Excel 工具 →</button>
        <button class="btn btn-ghost btn-sm" data-goto="ppt">去 PPT 蓝图 →</button>
      </div>`;
    const toBf = $('#btn-sample-to-bf');
    if (toBf) toBf.addEventListener('click', async () => {
      activateTab('batch-fill');
      await withBusy(toBf, async () => { await loadWordPreset(); });
    });
  }

  async function refreshSamplesState() {
    try {
      const data = await api('/api/samples');
      state.samples = (data && data.files && data.files.length) ? data : null;
    } catch (e) { /* ignore */ }
  }

  async function generateSamples(btn) {
    return withBusy(btn, async () => {
      const data = await api('/api/samples/generate', { method: 'POST', json: {} });
      state.samples = data;
      renderSampleResult(data);
      toast(`✓ 已生成 ${data.count} 个示例文件`);
      refreshJobs();
      return data;
    });
  }

  async function useSampleFiles(dzId, names) {
    let s = state.samples;
    if (!s || !s.files || !s.files.length) {
      s = await api('/api/samples/generate', { method: 'POST', json: {} });
      state.samples = s;
      renderSampleResult(s);
    }
    const wanted = names.filter(Boolean);
    const files = wanted.map((n) => (s.files || []).find((f) => f.name === n)).filter(Boolean);
    if (!files.length) throw { message: '示例文件不存在：' + names.join('、') };
    const dz = state.dz[dzId];
    dz.jobId = s.job_id;
    dz.files = files.map((f) => ({ name: f.name, size: f.size, size_human: f.size_human }));
    renderDzFiles(dzId);
    await onDzChanged(dzId);
  }

  function setupSampleFillButtons() {
    $$('[data-sample-fill]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const rawId = btn.dataset.sampleFill;
        const dzId = rawId.startsWith('dz-') ? rawId : 'dz-' + rawId;
        const names = (btn.dataset.sampleFiles || '').split('|').filter(Boolean);
        try {
          await withBusy(btn, async () => { await useSampleFiles(dzId, names); });
          toast('已载入示例文件');
        } catch (err) { toast('✗ ' + (err.message || err), 'error'); }
      });
    });
  }

  // ------------------------------------------------------------------
  // 环境自检 / 任务日志
  // ------------------------------------------------------------------
  async function loadDoctor() {
    try {
      const rep = await api('/api/doctor');
      state.doctor = rep;
      const verdict = $('#doctor-verdict');
      verdict.textContent = rep.all_required_ok ? '✓ 必需依赖就绪' : '✗ 缺少必需依赖';
      verdict.className = 'badge ' + (rep.all_required_ok ? 'badge-green' : 'badge-red');
      $('#doctor-packages').innerHTML = rep.packages.map((p) => {
        const st = p.installed ? '<span class="pkg-state ok">✓ 已安装</span>`' : (p.required ? '<span class="pkg-state miss">✗ 缺失</span>' : '<span class="pkg-state opt">○ 未安装（可选）</span>');
        return `<div class="pkg-row"><span class="pkg-name">${esc(p.name)}</span><span class="pkg-ver">${esc(p.version || '—')}</span><span class="pkg-purpose">${esc(p.purpose)}${p.required ? '' : ' · 可选'}</span>${p.installed ? '<span class="pkg-state ok">✓</span>' : (p.required ? '<span class="pkg-state miss">✗ 必需</span>' : '<span class="pkg-state opt">○ 可选</span>')}</div>`;
      }).join('');
      const lo = rep.libreoffice;
      const loBox = $('#doctor-libreoffice');
      if (lo.available) {
        loBox.className = 'lo-box ok';
        loBox.innerHTML = `<strong>LibreOffice ✓ 已安装</strong> · 可批量转换 PDF<div class="lo-path">${esc(lo.path)} ${esc(lo.version || '')}</div>`;
      } else {
        loBox.className = 'lo-box warn';
        loBox.innerHTML = `<strong>LibreOffice ✗ 未检测到</strong> —— PDF 转换不可用，其余功能全部正常。<div class="lo-path">${esc(lo.note)}</div>`;
      }
      $('#doctor-meta').textContent = `Python ${rep.python.version} · ${rep.platform.system} ${rep.platform.machine} · ${rep.app} v${rep.version}`;
      $('#zero-ai-text').textContent = rep.zero_ai_statement;
      // 侧边栏
      const dotCore = $('#dot-core');
      dotCore.className = 'dot ' + (rep.all_required_ok ? 'ok' : 'err');
      dotCore.nextElementSibling.textContent = rep.all_required_ok ? '核心依赖已就绪' : '核心依赖缺失';
      const dotLo = $('#dot-lo');
      dotLo.className = 'dot ' + (lo.available ? 'ok' : 'warn');
      dotLo.nextElementSibling.textContent = lo.available ? 'LibreOffice 可用（PDF 转换）' : 'LibreOffice 未安装（PDF 转换不可用）';
      // 工作流 PDF 区域
      const badge = $('#lo-badge');
      badge.textContent = lo.available ? '✓ 已检测到 LibreOffice' : '○ 未安装（不影响其它功能）';
      badge.className = 'badge ' + (lo.available ? 'badge-green' : 'badge-amber');
      $('#lo-note').textContent = lo.note;
    } catch (err) {
      $('#doctor-verdict').textContent = '自检失败';
      $('#doctor-packages').innerHTML = `<div class="empty">环境自检失败：${esc(err.message || err)}</div>`;
    }
  }

  function jobsHtml(jobs) {
    if (!jobs || !jobs.length) return '<div class="empty">还没有任务记录。先生成示例文件，再试试任一工具吧。</div>';
    const kindLabel = {
      samples: '示例', batch_fill: '模板', excel_merge: '合并', excel_split: '拆分', excel_clean: '清洗',
      excel_summary: '汇总', word_merge: 'Word', word_replace: '替换', word_extract_tables: '表格',
      word_extract_images: '图片', ppt_merge: 'PPT', ppt_replace: '替换', ppt_extract: '大纲',
      ppt_blueprint: '蓝图', workflow_run: '流程', convert_pdf: 'PDF',
    };
    return jobs.map((j) => {
      const links = (j.downloads || []).slice(0, 3).map((d) => `<a href="${esc(d.url)}" download>${esc(d.name)}</a>`).join('');
      const more = (j.downloads || []).length > 3 ? `<span class="hint">+${j.downloads.length - 3} 个文件</span>` : '';
      return `<div class="job-row">
        <div class="job-icon">${esc(kindLabel[j.kind] || String(j.kind || '任务').slice(0, 2))}</div>
        <div class="job-main">
          <div class="job-title">${esc(j.title || '')}</div>
          <div class="job-summary">${esc(j.summary || '')}</div>
          ${links ? `<div class="job-links">${links}${more}</div>` : ''}
        </div>
        <div class="job-time">${esc(fmtTime(j.time))}</div>
      </div>`;
    }).join('');
  }

  async function refreshJobs() {
    try {
      const data = await api('/api/jobs');
      const html = jobsHtml(data.jobs || []);
      const r1 = $('#recent-jobs');
      const r2 = $('#job-log');
      if (r1) r1.innerHTML = html;
      if (r2) r2.innerHTML = html;
    } catch (e) { /* ignore */ }
  }

  // ------------------------------------------------------------------
  // 表格预览（拆分 / 清洗 / 汇总的列选择）
  // ------------------------------------------------------------------
  async function previewRef(ref) {
    return api('/api/table/preview', { method: 'POST', json: ref });
  }

  async function loadTablePreview(dzId) {
    const dz = state.dz[dzId];
    const refs = getRefs(dzId);
    if (!dz || !refs.length) {
      if (dzId === 'excel-split') { $('#excel-split-options').hidden = true; $('#btn-excel-split').disabled = true; }
      if (dzId === 'excel-clean') { $('#excel-clean-options').hidden = true; $('#btn-excel-clean').disabled = true; }
      if (dzId === 'excel-summary') { $('#excel-summary-options').hidden = true; $('#btn-excel-summary').disabled = true; }
      state.tablePreviews[dzId] = null;
      return;
    }
    try {
      const profiles = [];
      for (const ref of refs.slice(0, 6)) profiles.push(await previewRef(ref));
      const columns = [];
      let totalRows = 0;
      for (const p of profiles) {
        totalRows += p.total_rows || 0;
        for (const c of p.columns || []) if (!columns.includes(c)) columns.push(c);
      }
      const prof = { columns, totalRows, profiles, file: profiles[0].file };
      state.tablePreviews[dzId] = prof;
      const target = dz.cfg.preview;
      if (target === 'excel-split') {
        const sel = $('#excel-split-column');
        sel.innerHTML = columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join('');
        $('#excel-split-options').hidden = false;
        $('#excel-split-info').textContent = `${profiles[0].file} · ${profiles[0].total_rows} 行 · ${columns.length} 列`;
        $('#btn-excel-split').disabled = false;
      } else if (target === 'excel-clean') {
        $('#clean-dedupe-cols').innerHTML = columns.map((c) =>
          `<label class="chip-check"><input type="checkbox" value="${esc(c)}"> ${esc(c)}</label>`).join('') || '<span class="hint">无列</span>';
        $('#excel-clean-options').hidden = false;
        $('#btn-excel-clean').disabled = false;
      } else if (target === 'excel-summary') {
        const gsel = $('#excel-summary-group');
        const prev = gsel.value;
        gsel.innerHTML = columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join('');
        if (columns.includes(prev)) gsel.value = prev;
        else {
          const groupPref = ['部门', '分类', '类型', '地区', '区域', '组别', '项目', '类别', '状态', '负责人', '客户'];
          gsel.value = groupPref.find((g) => columns.includes(g)) || columns[0];
        }
        $('#excel-summary-options').hidden = false;
        $('#excel-summary-info').textContent = `${refs.length} 个文件 · ${totalRows} 行 · ${columns.length} 列`;
        // 初始化两条默认指标（优先选择常见的数值列）
        const box = $('#excel-summary-metrics');
        if (!box.children.length) {
          const groupVal = gsel.value;
          const candidates = columns.filter((c) => c !== groupVal && !/(编号|ＩＤ|ID|id|日期|时间|备注|说明|名称|姓名)/.test(c));
          const numPref = /(收入|金额|支出|费用|成本|数量|工时|月薪|工资|销售额|预算|单价|人数|客户数|完成|目标|得分|分数|总计|合计)/;
          const first = candidates.find((c) => numPref.test(c)) || candidates[0] || columns[0];
          const rest = candidates.filter((c) => c !== first);
          const second = rest.find((c) => numPref.test(c)) || rest[0];
          addMetricRow(first, 'sum');
          if (second) addMetricRow(second, 'avg');
        } else {
          refreshMetricOptions(columns);
        }
        $('#btn-excel-summary').disabled = false;
      }
    } catch (err) {
      toast('✗ 读取表格列失败：' + (err.message || err), 'error');
    }
  }

  const AGG_CN = { sum: '求和 (sum)', avg: '平均 (avg)', count: '计数 (count)', min: '最小 (min)', max: '最大 (max)' };

  function addMetricRow(column, agg = 'sum') {
    const prof = state.tablePreviews['dz-excel-summary'];
    const columns = prof ? prof.columns : [];
    const box = $('#excel-summary-metrics');
    const row = document.createElement('div');
    row.className = 'metric-row';
    const id = 'm' + (++state.metricRows);
    row.innerHTML = `
      <select class="input select metric-col" id="${id}-col">${columns.map((c) => `<option value="${esc(c)}" ${c === column ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>
      <select class="input select metric-agg" id="${id}-agg">${Object.keys(AGG_CN).map((k) => `<option value="${k}" ${k === agg ? 'selected' : ''}>${AGG_CN[k]}</option>`).join('')}</select>
      <button class="btn btn-ghost btn-sm metric-del" type="button" aria-label="删除指标">移除</button>`;
    row.querySelector('.metric-del').addEventListener('click', () => row.remove());
    box.appendChild(row);
  }

  function refreshMetricOptions(columns) {
    $$('#excel-summary-metrics .metric-col').forEach((sel) => {
      const cur = sel.value;
      sel.innerHTML = columns.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join('');
      if (columns.includes(cur)) sel.value = cur;
    });
  }

  // ------------------------------------------------------------------
  // 模板批量生成
  // ------------------------------------------------------------------
  function updateBfHint() {
    const t = getNames('dz-bf-template');
    const d = getNames('dz-bf-data');
    const btn = $('#btn-bf-preview');
    const hint = $('#bf-hint');
    btn.disabled = !(t.length && d.length);
    if (t.length && d.length) hint.textContent = `已选择模板「${t[0]}」与数据源「${d[0]}」，点击右侧按钮解析`;
    else if (t.length) hint.textContent = '还需要选择数据源（.xlsx / .csv）';
    else if (d.length) hint.textContent = '还需要选择模板文件（.docx / .pptx / .xlsx）';
    else hint.textContent = '先选择模板与数据源（也可以点右上角「载入示例」）';
  }

  async function previewBatchFill() {
    const btn = $('#btn-bf-preview');
    const tRef = getRefs('dz-bf-template')[0];
    const dRef = getRefs('dz-bf-data')[0];
    if (!tRef || !dRef) { toast('请先选择模板和数据源', 'error'); return; null; }
    return withBusy(btn, async () => {
      try {
        const data = await api('/api/batch-fill/preview', {
          method: 'POST',
          json: { template_job_id: tRef.job_id, data_job_id: dRef.job_id, template: tRef.file, data: dRef.file },
        });
        state.bfPreview = data;
        renderBfPreview(data);
        return data;
      } catch (err) {
        $('#bf-preview-card').hidden = true;
        toast('✗ ' + (err.message || err), 'error');
        throw err;
      }
    });
  }

  function renderBfPreview(data) {
    const card = $('#bf-preview-card');
    card.hidden = false;
    $('#bf-preview-kind').textContent = `${data.template.label} · ${data.template.count} 个占位符`;
    $('#bf-pv-template').textContent = data.template.name;
    $('#bf-pv-data').textContent = `${data.data.name}（${data.data.total_rows} 行${data.data.sheet ? ' · 工作表 ' + data.data.sheet : ''}）`;
    $('#bf-pv-ph').innerHTML = data.template.placeholders.map((p) => `<code>{{${esc(p)}}}</code>`).join(' ');
    $('#bf-pv-rows').textContent = `${data.data.total_rows} 行 × ${data.data.columns.length} 列`;
    const mappedCount = Object.keys(data.suggested_mapping || {}).length;
    $('#bf-pv-auto').textContent = `${mappedCount} / ${data.template.placeholders.length}`;
    $('#bf-pv-unmapped').innerHTML = data.unmapped.length
      ? data.unmapped.map((p) => `<span class="badge badge-amber">{{${esc(p)}}}</span>`).join(' ')
      : '<span class="status-ok">全部匹配 ✓</span>';

    const tbody = $('#bf-mapping-table tbody');
    tbody.innerHTML = '';
    const cols = data.data.columns;
    data.template.placeholders.forEach((ph) => {
      const suggested = data.suggested_mapping[ph] || '';
      const tr = document.createElement('tr');
      const opts = ['<option value="">（不填充，保留占位符）</option>'].concat(
        cols.map((c) => `<option value="${esc(c)}" ${c === suggested ? 'selected' : ''}>${esc(c)}</option>`)
      ).join('');
      tr.innerHTML = `<td><code>{{${esc(ph)}}}</code></td><td><select class="input">${opts}</select></td>
        <td class="map-status ${suggested ? 'status-ok' : 'status-warn'}">${suggested ? '✓ 自动匹配 ' + esc(suggested) : '! 未匹配，请手动选择'}</td>`;
      const sel = tr.querySelector('select');
      sel.addEventListener('change', () => {
        const td = tr.querySelector('.map-status');
        if (sel.value) { td.className = 'map-status status-ok'; td.textContent = '✓ 已选择 ' + sel.value; }
        else { td.className = 'map-status status-off'; td.textContent = '将保留 {{' + ph + '}} 占位符'; }
      });
      tbody.appendChild(tr);
    });

    const preview = data.data.preview || [];
    let thead = '<thead><tr><th>#</th>' + cols.map((c) => `<th>${esc(c)}</th>`).join('') + '</tr></thead>';
    let tbody2 = '<tbody>' + preview.map((row, i) =>
      `<tr><td class="mono">${i + 1}</td>` + cols.map((c) => `<td title="${esc(row[c])}">${esc(row[c] === '' ? '—' : row[c])}</td>`).join('') + '</tr>'
    ).join('') + '</tbody>';
    $('#bf-preview-table').innerHTML = thead + tbody2;
    $('#bf-filename').value = data.filename_pattern || '';
    $('#bf-result').hidden = true;
    $('#bf-run-hint').textContent = `将按 ${data.data.total_rows} 行数据生成 ${data.data.total_rows} 份文件`;
    card.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  async function runBatchFill() {
    const tRef = getRefs('dz-bf-template')[0];
    const dRef = getRefs('dz-bf-data')[0];
    if (!tRef || !dRef) { toast('请先选择模板和数据源', 'error'); return; }
    if (!state.bfPreview) { toast('请先点击「解析模板与数据」', 'error'); return; }
    const mapping = {};
    $$('#bf-mapping-table tbody tr').forEach((tr) => {
      const ph = tr.querySelector('code').textContent.replace(/^\{\{\s*|\s*\}\}$/g, '').trim();
      const sel = tr.querySelector('select');
      mapping[ph] = sel ? sel.value : '';
    });
    const limitVal = $('#bf-limit').value.trim();
    const body = {
      template_job_id: tRef.job_id, data_job_id: dRef.job_id,
      template: tRef.file, data: dRef.file,
      mapping,
      filename_pattern: $('#bf-filename').value.trim() || undefined,
      limit: limitVal ? Number(limitVal) : undefined,
    };
    const btn = $('#btn-bf-run');
    const resEl = $('#bf-result');
    try {
      await withBusy(btn, async () => {
        const data = await api('/api/batch-fill/run', { method: 'POST', json: body });
        const filesList = data.files.map((f) => ({ left: f.name, right: f.size_human, url: f.url }));
        renderResult(resEl, {
          title: `批量生成完成：${data.generated} 份 ${String(data.template_kind).toUpperCase()} 文档`,
          stats: [
            { label: '生成份数', value: String(data.generated) },
            { label: '模板类型', value: String(data.template_kind).toUpperCase() },
            { label: '填充方式', value: data.filler === 'docxtpl' ? 'docxtpl (Jinja2)' : data.filler },
            { label: '数据源', value: data.data_source, small: true },
          ],
          warnings: data.warnings || [],
          extraHtml: `<div class="result-block"><div class="rb-title">生成的文件（${data.files.length} 个）</div><div class="scroll-list">${miniList(filesList)}</div></div>`,
          downloads: data.downloads || [],
        });
        toast(`✓ 已生成 ${data.generated} 份文档`);
        refreshJobs();
      });
    } catch (err) {
      renderError(resEl, err);
    }
  }

  async function loadWordPreset() {
    await useSampleFiles('dz-bf-template', ['录用通知书模板.docx']);
    await useSampleFiles('dz-bf-data', ['员工名单.xlsx']);
    await previewBatchFill();
  }
  async function loadPptPreset() {
    await useSampleFiles('dz-bf-template', ['季度汇报模板.pptx']);
    await useSampleFiles('dz-bf-data', ['季度数据.xlsx']);
    await previewBatchFill();
  }

  function setupBatchFill() {
    $('#btn-bf-preview').addEventListener('click', () => previewBatchFill().catch(() => {}));
    $('#btn-bf-run').addEventListener('click', runBatchFill);
    $('#bf-preset-word').addEventListener('click', async (e) => {
      try { await withBusy(e.currentTarget, loadWordPreset); toast('已载入 Word 示例，解析完成'); }
      catch (err) { toast('✗ ' + (err.message || err), 'error'); }
    });
    $('#bf-preset-ppt').addEventListener('click', async (e) => {
      try { await withBusy(e.currentTarget, loadPptPreset); toast('已载入 PPT 示例，解析完成'); }
      catch (err) { toast('✗ ' + (err.message || err), 'error'); }
    });
    updateBfHint();
  }

  // ------------------------------------------------------------------
  // 通用动作分发
  // ------------------------------------------------------------------
  function requireFiles(dzId) {
    const refs = getRefs(dzId);
    if (!refs.length) throw { message: '请先上传或选择文件', code: 'no_inputs' };
    return refs;
  }

  async function runAction(btn, elId, fn) {
    const el = document.getElementById(elId);
    try {
      await withBusy(btn, async () => {
        try {
          const opts = await fn();
          renderResult(el, opts);
          refreshJobs();
        } catch (err) {
          renderError(el, err);
          throw err;
        }
      });
    } catch (e) { /* toast 已显示 */ }
  }

  function setupActions() {
    // 统一绑定 data-action
    document.addEventListener('click', async (e) => {
      const btn = e.target.closest('[data-action]');
      if (!btn) return;
      const action = btn.dataset.action;
      try {
        switch (action) {
          case 'excel-merge': {
            const refs = requireFiles('dz-excel-merge');
            const mode = $('input[name="excel-merge-mode"]:checked').value;
            await runAction(btn, 'res-excel-merge', async () => {
              const d = await api('/api/excel/merge', { method: 'POST', json: { inputs: refs, mode } });
              return {
                title: `合并完成：${d.files.length} 个文件 → ${d.rows} 行数据`,
                stats: [{ label: '文件数', value: String(d.files.length) }, { label: '数据行', value: String(d.rows) },
                  { label: '模式', value: d.mode === 'vertical' ? '纵向追加' : '一文件一表' },
                  { label: '工作表', value: (d.sheets || []).join('、'), small: true }],
                warnings: d.warnings || [], downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'excel-split': {
            const ref = requireFiles('dz-excel-split')[0];
            const column = $('#excel-split-column').value;
            if (!column) throw { message: '请选择拆分列' };
            await runAction(btn, 'res-excel-split', async () => {
              const d = await api('/api/excel/split', { method: 'POST', json: { job_id: ref.job_id, file: ref.file, column } });
              return {
                title: `拆分完成：按「${d.column}」得到 ${d.groups.length} 个文件`,
                stats: [{ label: '分组数', value: String(d.groups.length) }, { label: '总行数', value: String(d.total_rows) }, { label: '拆分列', value: d.column }],
                blocks: [{ title: '分组文件', html: `<div class="scroll-list">${miniList(d.groups.map((g) => ({ left: g.file, right: `${g.rows} 行`, url: g.url })))}</div>` }],
                downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'excel-clean': {
            const ref = requireFiles('dz-excel-clean')[0];
            const dedupe = $$('#clean-dedupe-cols input:checked').map((i) => i.value);
            const body = {
              job_id: ref.job_id, file: ref.file,
              trim: $('#clean-trim').checked, remove_empty: $('#clean-remove-empty').checked,
              normalize_dates: $('#clean-dates').checked, normalize_numbers: $('#clean-numbers').checked,
              dedupe_keys: dedupe,
            };
            await runAction(btn, 'res-excel-clean', async () => {
              const d = await api('/api/excel/clean', { method: 'POST', json: body });
              return {
                title: `清洗完成：${d.rows_before} → ${d.rows_after} 行`,
                stats: [
                  { label: '清洗前行数', value: String(d.rows_before) }, { label: '清洗后行数', value: String(d.rows_after) },
                  { label: '删除空行', value: String(d.removed_empty_rows) }, { label: '去重删除', value: String(d.removed_duplicates) },
                  { label: '去除空格', value: String(d.trimmed_cells) + ' 处' }, { label: '日期规范化', value: String(d.dates_normalized) },
                  { label: '数字规范化', value: String(d.numbers_normalized) }, { label: '列数', value: String((d.columns || []).length) },
                ],
                downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'excel-summary': {
            const refs = requireFiles('dz-excel-summary');
            const groupBy = $('#excel-summary-group').value;
            const metrics = $$('#excel-summary-metrics .metric-row').map((r) => ({
              column: r.querySelector('.metric-col').value, agg: r.querySelector('.metric-agg').value,
            })).filter((m) => m.column);
            if (!metrics.length) throw { message: '请至少添加一个汇总指标' };
            await runAction(btn, 'res-excel-summary', async () => {
              const d = await api('/api/excel/summary', { method: 'POST', json: { inputs: refs, group_by: groupBy, metrics } });
              return {
                title: `汇总完成：${d.source_rows} 条记录 → ${d.groups} 组`,
                stats: [{ label: '分组数', value: String(d.groups) }, { label: '源记录数', value: String(d.source_rows) },
                  { label: '分组列', value: (d.group_by || []).join('、') }, { label: '指标数', value: String((d.metrics || []).length) }],
                blocks: [{ title: '报表列', html: `<div class="hint">${(d.columns || []).map((c) => esc(c)).join(' · ')}</div>` }],
                downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'word-merge': {
            const refs = requireFiles('dz-word-merge');
            const page_break = $('#word-merge-pagebreak').checked;
            await runAction(btn, 'res-word-merge', async () => {
              const d = await api('/api/word/merge', { method: 'POST', json: { inputs: refs, page_break } });
              return {
                title: `合并完成：${d.merged} 个文档 → 1 个 Word 文档`,
                stats: [{ label: '合并文档数', value: String(d.merged) }, { label: '分页符', value: d.page_break ? '已插入' : '未插入' },
                  { label: '合并方式', value: d.method === 'docxcompose' ? 'docxcompose（保样式）' : '基础合并', small: true }],
                warnings: d.warnings || [], downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'word-replace':
          case 'word-replace-preview':
          case 'ppt-replace':
          case 'ppt-replace-preview': {
            const isPpt = action.startsWith('ppt');
            const dry = action.endsWith('preview');
            const dzId = isPpt ? 'dz-ppt-replace' : 'dz-word-replace';
            const resId = isPpt ? 'res-ppt-replace' : 'res-word-replace';
            const refs = requireFiles(dzId);
            const find = $(isPpt ? '#ppt-replace-find' : '#word-replace-find').value;
            const replace = $(isPpt ? '#ppt-replace-replace' : '#word-replace-replace').value;
            if (!find) throw { message: '请输入要查找的内容', code: 'empty_find' };
            const body = {
              inputs: refs, find, replace,
              regex: $(isPpt ? '#ppt-replace-regex' : '#word-replace-regex').checked,
              ignore_case: $(isPpt ? '#ppt-replace-ignorecase' : '#word-replace-ignorecase').checked,
              dry_run: dry,
            };
            await runAction(btn, resId, async () => {
              const d = await api(isPpt ? '/api/ppt/replace' : '/api/word/replace', { method: 'POST', json: body });
              const hitFiles = (d.files || []).filter((f) => f.replacements > 0).length;
              return {
                title: dry ? `预览完成：共找到 ${d.total_replacements} 处（未写入文件）` : `替换完成：共替换 ${d.total_replacements} 处`,
                stats: [{ label: '替换处数', value: String(d.total_replacements) }, { label: '处理文件', value: String((d.files || []).length) },
                  { label: '命中文件', value: String(hitFiles) }, { label: '模式', value: dry ? '预览' : '已写出' }],
                extraHtml: diffHtml(d.files || []),
                downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'word-tables': {
            const refs = requireFiles('dz-word-tables');
            await runAction(btn, 'res-word-tables', async () => {
              const d = await api('/api/word/extract-tables', { method: 'POST', json: { inputs: refs } });
              return {
                title: d.count ? `提取完成：共 ${d.count} 张表格` : '未发现表格',
                stats: [{ label: '表格数', value: String(d.count) }, { label: '文件数', value: String((d.files || []).length) }],
                blocks: [{ title: '工作表清单', html: miniList((d.tables || []).map((t) => ({ left: `${t.sheet}（${t.file} 表${t.table}）`, right: `${t.rows} × ${t.cols}` }))) }],
                downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'word-images': {
            const ref = requireFiles('dz-word-images')[0];
            await runAction(btn, 'res-word-images', async () => {
              const d = await api('/api/word/extract-images', { method: 'POST', json: { job_id: ref.job_id, file: ref.file } });
              return {
                title: d.count ? `提取完成：共 ${d.count} 张图片` : '该文档中没有发现内嵌图片',
                stats: [{ label: '图片数', value: String(d.count) }, { label: '源文件', value: d.file, small: true }],
                blocks: [{ title: '图片清单', html: miniList((d.images || []).map((im) => ({ left: im.name, right: `${(im.bytes / 1024).toFixed(1)} KB` }))) }],
                downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'inspect': {
            const ref = requireFiles('dz-word-inspect')[0];
            await runAction(btn, 'res-word-inspect', async () => {
              const d = await api('/api/inspect', { method: 'POST', json: { job_id: ref.job_id, file: ref.file } });
              const issuesHtml = (d.issues || []).length
                ? '<ul class="warn-list">' + d.issues.map((i) => `<li>${i.severity === 'error' ? '✗' : '!'} ${esc(i.message)}</li>`).join('') + '</ul>'
                : '<div class="status-ok">✓ 没有发现问题</div>';
              const ph = d.placeholders || { names: [], counts: {} };
              const phHtml = ph.names.length
                ? ph.names.map((n) => `<span class="badge badge-amber mono">{{${esc(n)}}} ×${ph.counts[n]}</span>`).join(' ')
                : '<span class="hint">无</span>';
              let outlineHtml = '<span class="hint">无大纲信息</span>';
              const o = d.outline || {};
              if (d.kind === 'docx') outlineHtml = (o.headings && o.headings.length) ? o.headings.map((h) => `<div style="padding-left:${(h.level - 1) * 14}px">${'#'.repeat(h.level)} ${esc(h.text)}</div>`).join('') : '<span class="hint">没有标题样式的大纲</span>';
              else if (d.kind === 'pptx') outlineHtml = (o.slides || []).map((s) => `<div>第 ${s.index} 页 · ${esc(s.title || '（无标题）')}</div>`).join('') || '<span class="hint">无幻灯片</span>';
              else if (d.kind === 'xlsx') outlineHtml = (o.sheets || []).map((s) => `<div>工作表「${esc(s.name)}」 ${esc(s.dimension || '')} </div>`).join('') || '<span class="hint">无工作表</span>';
              const statsText = JSON.stringify(d.stats || {}, null, 1);
              return {
                title: `${d.name} · ${d.valid ? '可以正常打开' : '无法正常打开'}`,
                ok: d.valid,
                stats: [{ label: '类型', value: String(d.kind).toUpperCase() }, { label: '大小', value: d.size_human },
                  { label: '占位符', value: String(ph.total || 0) + ' 处' }, { label: '警告', value: String(d.warnings || 0) },
                  { label: '错误', value: String(d.errors || 0) }],
                blocks: [
                  { title: '占位符', html: phHtml },
                  { title: '大纲', html: `<div class="mini-list">${outlineHtml}</div>` },
                  { title: '问题列表', html: issuesHtml },
                  { title: '统计', html: `<pre class="code-editor" style="margin:0;max-height:200px;overflow:auto">${esc(statsText)}</pre>` },
                ],
              };
            });
            break;
          }
          case 'ppt-merge': {
            const refs = requireFiles('dz-ppt-merge');
            await runAction(btn, 'res-ppt-merge', async () => {
              const d = await api('/api/ppt/merge', { method: 'POST', json: { inputs: refs } });
              return {
                title: `合并完成：${d.merged} 个演示文稿 → 共 ${d.slides} 页`,
                stats: [{ label: '合并文件数', value: String(d.merged) }, { label: '总页数', value: String(d.slides) }],
                warnings: d.warnings || [], downloads: d.downloads || [],
              };
            });
            break;
          }
          case 'ppt-extract': {
            const refs = requireFiles('dz-ppt-extract');
            const format = $('#ppt-extract-format').value;
            await runAction(btn, 'res-ppt-extract', async () => {
              const d = await api('/api/ppt/extract', { method: 'POST', json: { inputs: refs, format } });
              return {
                title: `提取完成：${d.files.length} 个演示文稿，共 ${d.slides_count} 页`,
                stats: [{ label: '文件数', value: String(d.files.length) }, { label: '总页数', value: String(d.slides_count) },
                  { label: '输出格式', value: format.toUpperCase() }],
                blocks: [{ title: '文件页数', html: miniList((d.decks || []).map((x) => ({ left: x.file, right: x.slides + ' 页' }))) }],
                downloads: d.downloads || [],
              };
            });
            break;
          }
          default:
            break;
        }
      } catch (err) {
        toast('✗ ' + (err.message || err), 'error');
      }
    });

    // 拆分/清洗/汇总的静态按钮
    $('#btn-add-metric').addEventListener('click', () => addMetricRow('', 'sum'));
    $('#wp-clean-trim');
  }

  // ------------------------------------------------------------------
  // PPT 蓝图
  // ------------------------------------------------------------------
  async function loadBlueprintSample(forceToast = true) {
    try {
      const d = await api('/api/ppt/blueprint/sample');
      state.bpLoaded = true;
      const ta = $('#bp-text');
      if (!ta.value.trim() || forceToast) ta.value = d.text;
      $('#bp-hint').textContent = `示例蓝图：${d.blueprint.title}（${d.blueprint.slides.length} 页）`;
      if (forceToast) toast('已载入示例蓝图');
    } catch (err) {
      if (forceToast) toast('✗ ' + (err.message || err), 'error');
    }
  }

  function setupBlueprint() {
    $('#btn-bp-sample').addEventListener('click', () => loadBlueprintSample(true));
    $('#btn-bp-file').addEventListener('click', () => $('#bp-file-input').click());
    $('#bp-file-input').addEventListener('change', async () => {
      const f = $('#bp-file-input').files[0];
      if (!f) return;
      const text = await f.text();
      $('#bp-text').value = text;
      $('#bp-hint').textContent = `已导入 ${f.name}`;
      $('#bp-file-input').value = '';
    });
    $('#btn-bp-run').addEventListener('click', async (e) => {
      const btn = e.currentTarget;
      const resEl = $('#res-ppt-blueprint');
      let bp;
      try {
        bp = JSON.parse($('#bp-text').value);
      } catch (err) {
        renderError(resEl, { code: 'invalid_json', message: '蓝图不是合法的 JSON：' + err.message });
        return;
      }
      const theme = $('#bp-theme').value;
      try {
        await withBusy(btn, async () => {
          try {
            const body = { blueprint: bp, theme };
            if (state.jobId) body.job_id = state.jobId;
            const d = await api('/api/ppt/blueprint', { method: 'POST', json: body });
            if (d.job_id) state.jobId = d.job_id;
            renderResult(resEl, {
              title: `PPT 生成完成：${d.slides} 页 · ${d.title}`,
              stats: [{ label: '页数', value: String(d.slides) }, { label: '主题', value: `${d.theme}（${d.theme_label}）` },
                { label: '版式', value: (d.types || []).join(' → '), small: true }],
              warnings: d.warnings || [], downloads: d.downloads || [],
            });
            toast(`✓ 已生成 ${d.slides} 页演示文稿`);
            refreshJobs();
          } catch (err) {
            renderError(resEl, err);
            throw err;
          }
        });
      } catch (err) { /* toast 已显示 */ }
    });
  }

  // ------------------------------------------------------------------
  // 工作流
  // ------------------------------------------------------------------
  function setupWorkflow() {
    $('#btn-wf-builtin').addEventListener('click', () => loadWorkflows(true));
    $('#btn-wf-dry').addEventListener('click', () => runWorkflowFromEditor(true));
    $('#btn-wf-run').addEventListener('click', () => runWorkflowFromEditor(false));
    $('#btn-wf-save').addEventListener('click', saveWorkflowRecipe);
  }

  async function loadWorkflows(loadBuiltin = false) {
    try {
      const data = await api('/api/workflows');
      state.workflows = data;
      renderWorkflowList();
      if (loadBuiltin || !$('#wf-text').value.trim()) {
        const builtin = (data.builtin || [])[0];
        if (builtin) loadRecipeEditor(builtin, true);
      }
    } catch (err) {
      $('#wf-list').innerHTML = `<div class="empty">加载配方失败：${esc(err.message || err)}</div>`;
    }
  }

  function renderWorkflowList() {
    const box = $('#wf-list');
    if (!state.workflows) return;
    const items = [];
    for (const b of state.workflows.builtin || []) items.push({ ...b, source: 'builtin' });
    for (const u of state.workflows.user || []) items.push({ ...u, source: 'user' });
    box.innerHTML = items.map((it) => {
      const active = state.activeWfId === it.id ? ' active' : '';
      const del = it.source === 'user' ? `<button class="wf-del" type="button" data-wf-del="${esc(it.id)}" title="删除配方">删除</button>` : '<span class="badge">内置</span>';
      return `<div class="wf-item${active}" data-wf-id="${esc(it.id)}">
        <div class="wf-title"><span>${esc(it.name)}</span>${del}</div>
        <div class="wf-desc">${esc(it.description || '')}</div>
      </div>`;
    }).join('') || '<div class="empty">暂无配方</div>';

    $$('#wf-list .wf-item').forEach((el) => {
      el.addEventListener('click', (e) => {
        if (e.target.closest('[data-wf-del]')) return;
        const id = el.dataset.wfId;
        const all = [...(state.workflows.builtin || []), ...(state.workflows.user || [])];
        const item = all.find((x) => x.id === id);
        if (item) loadRecipeEditor(item, item.source === 'builtin');
      });
    });
    $$('#wf-list [data-wf-del]').forEach((btn) => {
      btn.addEventListener('click', async (e) => {
        e.stopPropagation();
        const id = btn.dataset.wfDel;
        if (!confirm('确定删除这个配方吗？')) return;
        try {
          await api('/api/workflows/' + encodeURIComponent(id), { method: 'DELETE' });
          toast('已删除配方');
          await loadWorkflows();
        } catch (err) { toast('✗ ' + (err.message || err), 'error'); }
      });
    });
  }

  function loadRecipeEditor(item, useSamples) {
    state.activeWfId = item.id;
    $('#wf-editor-title').textContent = item.name;
    $('#wf-text').value = JSON.stringify(item.recipe, null, 2);
    $('#wf-name').value = item.name;
    $('#wf-use-samples').checked = !!useSamples;
    $('#res-workflow').hidden = true;
    renderWorkflowList();
  }

  function parseEditorRecipe() {
    try {
      const rec = JSON.parse($('#wf-text').value);
      return rec;
    } catch (err) {
      throw { code: 'invalid_recipe', message: '配方不是合法的 JSON：' + err.message };
    }
  }

  async function runWorkflowFromEditor(dryRun) {
    const btn = dryRun ? $('#btn-wf-dry') : $('#btn-wf-run');
    const resEl = $('#res-workflow');
    const useSamples = $('#wf-use-samples').checked;
    let recipe;
    try { recipe = parseEditorRecipe(); } catch (err) { renderError(resEl, err); return; }
    const body = { recipe, dry_run: dryRun, use_samples: useSamples };
    if (!useSamples) {
      if (!state.jobId && !getRefs('dz-wf-files').length) {
        renderError(resEl, { code: 'no_inputs', message: '自定义工作流请先上传输入文件（左侧「工作流输入文件」），或勾选「使用示例文件作为输入」。' });
        return;
      }
      const frefs = getRefs('dz-wf-files');
      if (frefs.length) body.job_id = frefs[0].job_id;
    }
    try {
      await withBusy(btn, async () => {
        try {
          const d = await api('/api/workflow/run', { method: 'POST', json: body });
          if (dryRun) {
            renderResult(resEl, {
              title: `校验通过（演示运行成功，未写入任何文件）· 用时 ${d.elapsed_ms} ms`,
              stats: [{ label: '步骤数', value: String(d.steps.length) }, { label: '模式', value: '仅校验演练' }],
              extraHtml: `<div class="result-block"><div class="rb-title">步骤执行</div>${stepsHtml(d.steps)}</div>` +
                `<div class="result-block"><div class="rb-title">将生成的文件（${d.would_outputs.length} 个）</div>${miniList(d.would_outputs.map((n) => ({ left: n })))}</div>`,
            });
            toast('✓ 配方校验通过');
          } else {
            if (d.job_id) { /* 保持现有上传任务不变 */ }
            renderResult(resEl, {
              title: `工作流「${d.name}」执行完成 · 用时 ${d.elapsed_ms} ms`,
              stats: [{ label: '步骤数', value: String(d.steps.length) }, { label: '产出文件', value: String((d.downloads || []).length) }],
              extraHtml: `<div class="result-block"><div class="rb-title">步骤执行</div>${stepsHtml(d.steps)}</div>` +
                ((d.downloads || []).length ? `<div class="result-block"><div class="rb-title">全部产出文件（${d.downloads.length} 个）</div><div class="scroll-list">${miniList(d.downloads.map((x) => ({ left: x.name, right: x.size_human, url: x.url })))}</div></div>` : ''),
              downloads: d.downloads || [],
            });
            toast('✓ 工作流执行完成');
            refreshJobs();
          }
        } catch (err) {
          renderError(resEl, err);
          throw err;
        }
      });
    } catch (e) { /* toast 已显示 */ }
  }

  async function saveWorkflowRecipe() {
    const btn = $('#btn-wf-save');
    const name = $('#wf-name').value.trim();
    if (!name) { toast('请先填写配方名称', 'error'); $('#wf-name').focus(); return; }
    let recipe;
    try { recipe = parseEditorRecipe(); } catch (err) { renderError($('#res-workflow'), err); return; }
    try {
      await withBusy(btn, async () => {
        await api('/api/workflows', { method: 'POST', json: { name, recipe } });
        toast('✓ 已保存到「我的配方」');
        await loadWorkflows();
      });
    } catch (err) { toast('✗ ' + (err.message || err), 'error'); }
  }

  function setupConvert() {
    $('#btn-convert-run').addEventListener('click', async (e) => {
      const btn = e.currentTarget;
      const resEl = $('#res-convert');
      let refs;
      try { refs = requireFiles('dz-convert'); } catch (err) { renderError(resEl, err); return; }
      try {
        await withBusy(btn, async () => {
          try {
            const d = await api('/api/convert/pdf', { method: 'POST', json: { inputs: refs } });
            renderResult(resEl, {
              title: `PDF 转换完成：成功 ${d.converted} 个，失败 ${d.failed} 个`,
              stats: [{ label: '成功', value: String(d.converted) }, { label: '失败', value: String(d.failed) }],
              blocks: [{ title: '转换明细', html: miniList(d.files.map((f) => ({ left: f.file, right: f.ok ? '✓ 已转换' : '✗ ' + (f.error || '失败') }))) }],
              downloads: d.downloads || [],
            });
            toast('✓ PDF 转换完成');
            refreshJobs();
          } catch (err) {
            renderError(resEl, err);
            throw err;
          }
        });
      } catch (err) { /* toast 已显示 */ }
    });
  }

  // ------------------------------------------------------------------
  // 启动
  // ------------------------------------------------------------------
  async function init() {
    setupStyleControls();
    setupScrollProgress();
    setupTabs();
    setupDropzones();
    setupSampleFillButtons();
    setupActions();
    setupBatchFill();
    setupBlueprint();
    setupWorkflow();
    setupConvert();

    $('#btn-generate-samples').addEventListener('click', async (e) => {
      try { await generateSamples(e.currentTarget); } catch (err) { toast('✗ ' + (err.message || err), 'error'); }
    });
    $('#btn-refresh-jobs').addEventListener('click', refreshJobs);
    $('#btn-refresh-jobs-2').addEventListener('click', refreshJobs);

    loadDoctor();
    refreshJobs();
    refreshSamplesState();
    loadBlueprintSample(false).catch(() => {});

    const hash = (location.hash || '').replace('#', '');
    if (hash && document.getElementById('panel-' + hash)) activateTab(hash);
    requestAnimationFrame(() => refreshThumbs());
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => refreshThumbs());
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
