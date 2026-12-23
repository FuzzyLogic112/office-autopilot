import { escapeHtml } from "./state.js";

function formatSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

/**
 * Reusable frosted Apple-style Drag-and-Drop file picker with file chips,
 * individual remove, and optional up/down reordering for merge tasks.
 */
export function createDropZone(container, options = {}) {
  const {
    accept = "",
    multiple = false,
    reorderable = false,
    title = "拖拽文件到这里，或点击选择",
    hint = "",
    onChange = null,
  } = options;

  let files = [];

  container.innerHTML = `
    <div class="dz-box" tabindex="0" role="button" aria-label="${escapeHtml(title)}">
      <input class="dz-input" type="file" ${accept ? `accept="${escapeHtml(accept)}"` : ""} ${multiple ? "multiple" : ""} style="display:none;" />
      <div class="dz-prompt">
        <div class="dz-icon" aria-hidden="true">
          <svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.6"><path d="M12 16V4m0 0-4 4m4-4 4 4"/><path d="M4 17v1a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-1"/></svg>
        </div>
        <div>
          <div class="dz-title">${escapeHtml(title)}</div>
          ${hint ? `<div class="field-hint">${escapeHtml(hint)}</div>` : ""}
        </div>
      </div>
      <div class="dz-list"></div>
    </div>
  `;

  const box = container.querySelector(".dz-box");
  const input = container.querySelector(".dz-input");
  const listEl = container.querySelector(".dz-list");

  const acceptExts = accept
    ? accept
        .split(",")
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean)
    : [];

  const matchesAccept = (file) => {
    if (acceptExts.length === 0) return true;
    const lower = file.name.toLowerCase();
    return acceptExts.some((ext) => lower.endsWith(ext));
  };

  const renderList = () => {
    if (files.length === 0) {
      listEl.innerHTML = "";
      box.classList.remove("has-files");
      return;
    }
    box.classList.add("has-files");
    listEl.innerHTML = files
      .map(
        (f, i) => `
      <div class="dz-file-row">
        <span class="dz-file-name">${escapeHtml(f.name)}</span>
        <span class="dz-file-size">${formatSize(f.size)}</span>
        <span class="dz-file-actions">
          ${
            reorderable && files.length > 1
              ? `<button type="button" class="dz-act" data-act="up" data-idx="${i}" ${i === 0 ? "disabled" : ""} title="上移">↑</button>
                 <button type="button" class="dz-act" data-act="down" data-idx="${i}" ${i === files.length - 1 ? "disabled" : ""} title="下移">↓</button>`
              : ""
          }
          <button type="button" class="dz-act dz-act-del" data-act="del" data-idx="${i}" title="移除">×</button>
        </span>
      </div>`
      )
      .join("");

    listEl.querySelectorAll(".dz-act").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        const idx = Number(btn.dataset.idx);
        const act = btn.dataset.act;
        if (act === "del") {
          files.splice(idx, 1);
        } else if (act === "up" && idx > 0) {
          [files[idx - 1], files[idx]] = [files[idx], files[idx - 1]];
        } else if (act === "down" && idx < files.length - 1) {
          [files[idx + 1], files[idx]] = [files[idx], files[idx + 1]];
        }
        renderList();
        if (onChange) onChange([...files]);
      });
    });
  };

  const addIncoming = (fileList) => {
    const incoming = Array.from(fileList || []).filter(matchesAccept);
    if (incoming.length === 0) return;
    if (multiple) {
      files = [...files, ...incoming];
    } else {
      files = [incoming[0]];
    }
    renderList();
    if (onChange) onChange([...files]);
  };

  box.addEventListener("click", (e) => {
    if (e.target.closest(".dz-act")) return;
    input.value = "";
    input.click();
  });
  box.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      input.value = "";
      input.click();
    }
  });
  input.addEventListener("change", () => addIncoming(input.files));

  box.addEventListener("dragover", (e) => {
    e.preventDefault();
    box.classList.add("drag-over");
  });
  box.addEventListener("dragleave", () => box.classList.remove("drag-over"));
  box.addEventListener("drop", (e) => {
    e.preventDefault();
    box.classList.remove("drag-over");
    addIncoming(e.dataTransfer?.files);
  });

  return {
    getFiles: () => [...files],
    getFile: () => files[0] || null,
    clear: () => {
      files = [];
      renderList();
      if (onChange) onChange([]);
    },
  };
}
