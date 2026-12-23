import { escapeHtml, showToast } from "./state.js";

const STORAGE_ACTIVE_KEY = "officeautopilot_theme_active_v1";
const STORAGE_CUSTOM_KEY = "officeautopilot_theme_customs_v1";

export const BUILTIN_THEMES = [
  {
    id: "ice-mist",
    name: "丝滑冰雾 · 冰川蓝",
    desc: "苹果旗舰浅色磨砂冰雾，澄澈通透",
    mode: "light",
    accent: "#0071E3",
    canvas: "#EBF1F8",
    mist: "#D2E3F8",
    surface: "#FFFFFF",
    glassOpacity: 0.72,
    blur: 24,
    radius: 16,
    motion: "silky",
  },
  {
    id: "titanium-silver",
    name: "原色钛金属 · 极简银",
    desc: "冷冽矿物银灰，低饱和精密工业感",
    mode: "light",
    accent: "#3A424D",
    canvas: "#EFEFED",
    mist: "#DFE2E6",
    surface: "#FFFFFF",
    glassOpacity: 0.78,
    blur: 20,
    radius: 14,
    motion: "silky",
  },
  {
    id: "alpine-mist",
    name: "松针青雾 · 雅致绿",
    desc: "清透冰青雾气配深松绿，久看不累",
    mode: "light",
    accent: "#166A52",
    canvas: "#ECF3F0",
    mist: "#D3EAE1",
    surface: "#FFFFFF",
    glassOpacity: 0.74,
    blur: 22,
    radius: 16,
    motion: "silky",
  },
  {
    id: "porcelain-amber",
    name: "暖瓷薄雾 · 琥珀棕",
    desc: "柔润瓷白纸面配暖琥珀强调色",
    mode: "light",
    accent: "#A85513",
    canvas: "#F4F0EA",
    mist: "#EBDCC9",
    surface: "#FFFFFF",
    glassOpacity: 0.78,
    blur: 20,
    radius: 16,
    motion: "silky",
  },
  {
    id: "midnight-frost",
    name: "星夜深空 · 暗色冰雾",
    desc: "旗舰暗色磨砂玻璃配冰川澄蓝",
    mode: "dark",
    accent: "#5AC8FA",
    canvas: "#0B111A",
    mist: "#162A42",
    surface: "#151F2E",
    glassOpacity: 0.72,
    blur: 24,
    radius: 16,
    motion: "silky",
  },
  {
    id: "obsidian-indigo",
    name: "深空钛黑 · 极光蓝",
    desc: "深邃石墨钛黑配澄澈极光靛蓝",
    mode: "dark",
    accent: "#7AA2FF",
    canvas: "#101218",
    mist: "#1F263B",
    surface: "#181C26",
    glassOpacity: 0.78,
    blur: 22,
    radius: 14,
    motion: "silky",
  },
];

export function hexToRgb(hex) {
  const clean = String(hex || "#0071E3").replace("#", "").trim();
  const full = clean.length === 3 ? clean.split("").map((c) => c + c).join("") : clean.padEnd(6, "0").slice(0, 6);
  const num = parseInt(full, 16);
  if (Number.isNaN(num)) return { r: 0, g: 113, b: 227 };
  return { r: (num >> 16) & 255, g: (num >> 8) & 255, b: num & 255 };
}

function rgba(hex, alpha) {
  const { r, g, b } = hexToRgb(hex);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

function shiftHex(hex, amount) {
  const { r, g, b } = hexToRgb(hex);
  const clamp = (v) => Math.max(0, Math.min(255, Math.round(v)));
  const toHex = (v) => clamp(v).toString(16).padStart(2, "0");
  return `#${toHex(r + amount)}${toHex(g + amount)}${toHex(b + amount)}`;
}

function relativeLuminance(hex) {
  const { r, g, b } = hexToRgb(hex);
  const srgb = [r, g, b].map((v) => {
    const c = v / 255;
    return c <= 0.03928 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4);
  });
  return 0.2126 * srgb[0] + 0.7152 * srgb[1] + 0.0722 * srgb[2];
}

export function contrastRatio(hex1, hex2) {
  const l1 = relativeLuminance(hex1);
  const l2 = relativeLuminance(hex2);
  const [bright, dark] = l1 >= l2 ? [l1, l2] : [l2, l1];
  return (bright + 0.05) / (dark + 0.05);
}

export function pickReadableInk(bgHex) {
  const cWhite = contrastRatio(bgHex, "#FFFFFF");
  const cDark = contrastRatio(bgHex, "#0B121B");
  return cWhite >= cDark ? "#FFFFFF" : "#0B121B";
}

export function loadActiveTheme() {
  try {
    const raw = localStorage.getItem(STORAGE_ACTIVE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      return { ...BUILTIN_THEMES[0], ...parsed };
    }
  } catch {
    // ignore corrupted localStorage
  }
  return { ...BUILTIN_THEMES[0] };
}

export function loadCustomThemes() {
  try {
    const raw = localStorage.getItem(STORAGE_CUSTOM_KEY);
    const list = raw ? JSON.parse(raw) : [];
    return Array.isArray(list) ? list : [];
  } catch {
    return [];
  }
}

export function saveCustomThemes(list) {
  try {
    localStorage.setItem(STORAGE_CUSTOM_KEY, JSON.stringify(list));
  } catch {
    // ignore quota errors
  }
}

export function applyTheme(theme, persist = true) {
  const t = { ...BUILTIN_THEMES[0], ...theme };
  const isDark = t.mode === "dark";
  const root = document.documentElement;
  const opacity = Math.max(0.5, Math.min(0.98, Number(t.glassOpacity ?? 0.72)));
  const blur = Math.max(0, Math.min(36, Number(t.blur ?? 24)));
  const radius = Math.max(6, Math.min(22, Number(t.radius ?? 16)));
  const accentInk = pickReadableInk(t.accent);
  const accentHover = isDark ? shiftHex(t.accent, 18) : shiftHex(t.accent, -18);

  root.dataset.themeMode = t.mode;
  root.dataset.motion = t.motion || "silky";

  const vars = {
    "--bg-canvas": t.canvas,
    "--bg-mist-1": rgba(t.mist, isDark ? 0.68 : 0.85),
    "--bg-mist-2": rgba(t.accent, isDark ? 0.14 : 0.09),
    "--glass-surface": rgba(t.surface, opacity),
    "--glass-surface-strong": rgba(t.surface, Math.min(0.98, opacity + 0.16)),
    "--glass-sidebar": rgba(t.surface, Math.min(0.92, opacity + 0.06)),
    "--glass-subtle": isDark ? "rgba(255, 255, 255, 0.045)" : "rgba(255, 255, 255, 0.48)",
    "--glass-input": isDark ? "rgba(10, 16, 26, 0.62)" : "rgba(255, 255, 255, 0.78)",
    "--glass-border": isDark ? "rgba(255, 255, 255, 0.11)" : "rgba(255, 255, 255, 0.76)",
    "--glass-border-outer": isDark ? "rgba(255, 255, 255, 0.08)" : "rgba(15, 32, 56, 0.08)",
    "--glass-specular": isDark ? "rgba(255, 255, 255, 0.14)" : "rgba(255, 255, 255, 0.92)",
    "--glass-shadow": isDark
      ? "0 12px 32px rgba(0, 0, 0, 0.42), 0 1px 2px rgba(0, 0, 0, 0.3)"
      : "0 10px 30px rgba(15, 32, 56, 0.06), 0 1px 2px rgba(15, 32, 56, 0.04)",
    "--glass-blur": `${blur}px`,
    "--ink-primary": isDark ? "#EDF2F8" : "#111C2A",
    "--ink-secondary": isDark ? "#A9B8CC" : "#44546A",
    "--ink-muted": isDark ? "#7F91A8" : "#6B7C93",
    "--accent": t.accent,
    "--accent-hover": accentHover,
    "--accent-ink": accentInk,
    "--accent-soft": rgba(t.accent, isDark ? 0.18 : 0.11),
    "--accent-ring": rgba(t.accent, 0.32),
    "--ok": isDark ? "#34D399" : "#157347",
    "--ok-soft": isDark ? "rgba(52, 211, 153, 0.14)" : "rgba(21, 115, 71, 0.10)",
    "--warn": isDark ? "#FBBF24" : "#A16207",
    "--warn-soft": isDark ? "rgba(251, 191, 36, 0.15)" : "rgba(217, 119, 6, 0.11)",
    "--danger": isDark ? "#F87171" : "#B42318",
    "--danger-soft": isDark ? "rgba(248, 113, 113, 0.16)" : "rgba(180, 35, 24, 0.10)",
    "--radius-panel": `${radius}px`,
    "--radius-card": `${Math.max(8, radius - 4)}px`,
    "--radius-ctrl": `${Math.max(6, radius - 7)}px`,
  };

  for (const [k, v] of Object.entries(vars)) {
    root.style.setProperty(k, v);
  }

  if (persist) {
    try {
      localStorage.setItem(STORAGE_ACTIVE_KEY, JSON.stringify(t));
    } catch {
      // ignore storage errors
    }
  }

  // Sync top-bar pill swatch if mounted
  const pillName = document.getElementById("theme-pill-name");
  const pillDot = document.getElementById("theme-pill-dot");
  if (pillName) pillName.textContent = t.name || "自定义配色";
  if (pillDot) pillDot.style.background = t.accent;
  return t;
}

export function mountThemeStudio() {
  let active = applyTheme(loadActiveTheme(), false);
  const backdrop = document.getElementById("theme-drawer-backdrop");
  const drawer = document.getElementById("theme-drawer");
  const body = document.getElementById("theme-drawer-body");
  if (!backdrop || !drawer || !body) return;

  const openDrawer = () => {
    renderDrawer();
    backdrop.classList.add("open");
    drawer.classList.add("open");
    drawer.setAttribute("aria-hidden", "false");
  };

  const closeDrawer = () => {
    backdrop.classList.remove("open");
    drawer.classList.remove("open");
    drawer.setAttribute("aria-hidden", "true");
  };

  document.getElementById("btn-open-theme")?.addEventListener("click", openDrawer);
  document.getElementById("btn-open-theme-side")?.addEventListener("click", openDrawer);
  document.getElementById("btn-close-theme")?.addEventListener("click", closeDrawer);
  backdrop.addEventListener("click", closeDrawer);
  window.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && drawer.classList.contains("open")) closeDrawer();
  });

  const renderDrawer = () => {
    const customs = loadCustomThemes();
    const btnContrast = contrastRatio(active.accent, pickReadableInk(active.accent)).toFixed(2);
    const surfaceContrast = contrastRatio(active.accent, active.surface).toFixed(2);
    const contrastWarn = Number(surfaceContrast) < 3.0;

    body.innerHTML = `
      <div class="ts-section">
        <div class="ts-label">苹果旗舰预设风格</div>
        <div class="ts-preset-grid">
          ${BUILTIN_THEMES.map(
            (p) => `
            <button type="button" class="ts-preset-card ${active.id === p.id ? "active" : ""}" data-preset="${escapeHtml(p.id)}">
              <div class="ts-swatches">
                <span style="background:${p.canvas};border:1px solid rgba(128,128,128,.25)"></span>
                <span style="background:${p.mist}"></span>
                <span style="background:${p.accent}"></span>
              </div>
              <div class="ts-preset-name">${escapeHtml(p.name)}</div>
              <div class="ts-preset-desc">${escapeHtml(p.desc)}</div>
            </button>`
          ).join("")}
        </div>
      </div>

      ${
        customs.length > 0
          ? `<div class="ts-section">
              <div class="ts-label">已保存的自定义配色（${customs.length}）</div>
              <div class="ts-custom-list">
                ${customs
                  .map(
                    (c, idx) => `
                  <div class="ts-custom-row ${active.id === c.id ? "active" : ""}">
                    <button type="button" class="ts-custom-pick" data-cidx="${idx}">
                      <span class="ts-dot" style="background:${escapeHtml(c.accent)}"></span>
                      <span class="ts-dot" style="background:${escapeHtml(c.canvas)}"></span>
                      <span>${escapeHtml(c.name)}</span>
                    </button>
                    <button type="button" class="btn btn-sm btn-danger ts-custom-del" data-cidx="${idx}">删</button>
                  </div>`
                  )
                  .join("")}
              </div>
            </div>`
          : ""
      }

      <div class="ts-section">
        <div class="ts-label">自由调色与冰雾材质</div>
        <div class="ts-seg-row" style="margin-bottom:12px;">
          <button type="button" class="tab-btn ${active.mode === "light" ? "active" : ""}" data-mode="light">浅色冰雾</button>
          <button type="button" class="tab-btn ${active.mode === "dark" ? "active" : ""}" data-mode="dark">暗色深空</button>
        </div>

        <div class="ts-color-grid">
          <label class="ts-color-item">
            <span>主强调色</span>
            <div class="ts-color-input">
              <input type="color" id="tc-accent" value="${escapeHtml(active.accent)}" />
              <code id="tc-accent-hex">${escapeHtml(active.accent)}</code>
            </div>
          </label>
          <label class="ts-color-item">
            <span>画布底色</span>
            <div class="ts-color-input">
              <input type="color" id="tc-canvas" value="${escapeHtml(active.canvas)}" />
              <code id="tc-canvas-hex">${escapeHtml(active.canvas)}</code>
            </div>
          </label>
          <label class="ts-color-item">
            <span>冰雾氛围色</span>
            <div class="ts-color-input">
              <input type="color" id="tc-mist" value="${escapeHtml(active.mist)}" />
              <code id="tc-mist-hex">${escapeHtml(active.mist)}</code>
            </div>
          </label>
          <label class="ts-color-item">
            <span>玻璃卡片色</span>
            <div class="ts-color-input">
              <input type="color" id="tc-surface" value="${escapeHtml(active.surface)}" />
              <code id="tc-surface-hex">${escapeHtml(active.surface)}</code>
            </div>
          </label>
        </div>

        <div class="ts-slider-group">
          <label class="ts-slider">
            <div class="ts-slider-head"><span>玻璃通透度</span><code id="tv-opacity">${Math.round(active.glassOpacity * 100)}%</code></div>
            <input type="range" id="tr-opacity" min="52" max="96" value="${Math.round(active.glassOpacity * 100)}" />
          </label>
          <label class="ts-slider">
            <div class="ts-slider-head"><span>冰雾磨砂模糊</span><code id="tv-blur">${active.blur}px</code></div>
            <input type="range" id="tr-blur" min="0" max="36" value="${active.blur}" />
          </label>
          <label class="ts-slider">
            <div class="ts-slider-head"><span>圆角气质</span><code id="tv-radius">${active.radius}px</code></div>
            <input type="range" id="tr-radius" min="6" max="22" value="${active.radius}" />
          </label>
        </div>

        <div class="ts-contrast ${contrastWarn ? "warn" : "ok"}">
          按钮文字对比度 <strong>${btnContrast}:1</strong> · 强调色/卡片对比度 <strong>${surfaceContrast}:1</strong>
          ${contrastWarn ? "（建议微调强调色与卡片色差以获得更佳可读性）" : "（清晰可读）"}
        </div>

        <label class="checkbox-row" style="margin-top:8px;">
          <input type="checkbox" id="tc-motion" ${active.motion !== "reduced" ? "checked" : ""} />
          <span>启用苹果丝滑过渡动效</span>
        </label>
      </div>

      <div class="ts-section">
        <div class="ts-label">保存与团队共享配色</div>
        <div class="sub-row">
          <input type="text" id="tc-save-name" placeholder="为当前配色起名，如：公司蓝冰雾" />
          <button type="button" id="btn-save-custom" class="btn btn-primary btn-sm">保存方案</button>
        </div>
        <div class="btn-row" style="margin-top:10px;">
          <button type="button" id="btn-export-theme" class="btn btn-sm">导出 JSON</button>
          <label class="btn btn-sm" style="cursor:pointer;">
            导入 JSON
            <input type="file" id="inp-import-theme" accept=".json" style="display:none;" />
          </label>
          <button type="button" id="btn-reset-theme" class="btn btn-sm">恢复默认冰雾</button>
        </div>
      </div>
    `;

    // Built-in presets
    body.querySelectorAll(".ts-preset-card").forEach((btn) => {
      btn.addEventListener("click", () => {
        const found = BUILTIN_THEMES.find((p) => p.id === btn.dataset.preset);
        if (!found) return;
        active = applyTheme({ ...found }, true);
        renderDrawer();
      });
    });

    // Saved custom presets
    body.querySelectorAll(".ts-custom-pick").forEach((btn) => {
      btn.addEventListener("click", () => {
        const list = loadCustomThemes();
        const item = list[Number(btn.dataset.cidx)];
        if (!item) return;
        active = applyTheme({ ...item }, true);
        renderDrawer();
      });
    });
    body.querySelectorAll(".ts-custom-del").forEach((btn) => {
      btn.addEventListener("click", () => {
        const list = loadCustomThemes();
        list.splice(Number(btn.dataset.cidx), 1);
        saveCustomThemes(list);
        renderDrawer();
        showToast("已删除自定义配色方案");
      });
    });

    // Mode switch (switches base surfaces cleanly when flipping light/dark)
    body.querySelectorAll("[data-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const nextMode = btn.dataset.mode;
        if (nextMode === active.mode) return;
        const base = nextMode === "dark" ? BUILTIN_THEMES[4] : BUILTIN_THEMES[0];
        active = applyTheme(
          {
            ...active,
            id: "custom",
            name: "自定义配色",
            mode: nextMode,
            canvas: base.canvas,
            mist: base.mist,
            surface: base.surface,
          },
          true
        );
        renderDrawer();
      });
    });

    const liveUpdate = (patch) => {
      active = applyTheme({ ...active, id: "custom", name: "自定义配色", ...patch }, true);
    };

    const bindColor = (id, key) => {
      const el = body.querySelector(`#${id}`);
      const hexEl = body.querySelector(`#${id}-hex`);
      el?.addEventListener("input", () => {
        if (hexEl) hexEl.textContent = el.value.toUpperCase();
        liveUpdate({ [key]: el.value.toUpperCase() });
      });
    };
    bindColor("tc-accent", "accent");
    bindColor("tc-canvas", "canvas");
    bindColor("tc-mist", "mist");
    bindColor("tc-surface", "surface");

    body.querySelector("#tr-opacity")?.addEventListener("input", (e) => {
      const v = Number(e.target.value);
      body.querySelector("#tv-opacity").textContent = `${v}%`;
      liveUpdate({ glassOpacity: v / 100 });
    });
    body.querySelector("#tr-blur")?.addEventListener("input", (e) => {
      const v = Number(e.target.value);
      body.querySelector("#tv-blur").textContent = `${v}px`;
      liveUpdate({ blur: v });
    });
    body.querySelector("#tr-radius")?.addEventListener("input", (e) => {
      const v = Number(e.target.value);
      body.querySelector("#tv-radius").textContent = `${v}px`;
      liveUpdate({ radius: v });
    });
    body.querySelector("#tc-motion")?.addEventListener("change", (e) => {
      liveUpdate({ motion: e.target.checked ? "silky" : "reduced" });
    });

    body.querySelector("#btn-save-custom")?.addEventListener("click", () => {
      const name = body.querySelector("#tc-save-name").value.trim() || `自定义冰雾 ${customs.length + 1}`;
      const list = loadCustomThemes();
      const entry = { ...active, id: `custom_${Date.now()}`, name };
      list.push(entry);
      saveCustomThemes(list);
      active = applyTheme(entry, true);
      renderDrawer();
      showToast(`配色方案「${name}」已保存`);
    });

    body.querySelector("#btn-export-theme")?.addEventListener("click", () => {
      const blob = new Blob([JSON.stringify(active, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `officeautopilot-theme-${active.id || "custom"}.json`;
      a.click();
      URL.revokeObjectURL(url);
    });

    body.querySelector("#inp-import-theme")?.addEventListener("change", async (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      try {
        const parsed = JSON.parse(await f.text());
        if (!parsed.accent || !parsed.canvas) throw new Error("缺少 accent/canvas 字段");
        const entry = { ...BUILTIN_THEMES[0], ...parsed, id: `import_${Date.now()}` };
        const list = loadCustomThemes();
        list.push(entry);
        saveCustomThemes(list);
        active = applyTheme(entry, true);
        renderDrawer();
        showToast(`已导入主题「${entry.name || "外部主题"}」`);
      } catch (err) {
        showToast(`导入主题失败：${err.message}`, true);
      }
    });

    body.querySelector("#btn-reset-theme")?.addEventListener("click", () => {
      active = applyTheme({ ...BUILTIN_THEMES[0] }, true);
      renderDrawer();
      showToast("已恢复默认「丝滑冰雾 · 冰川蓝」");
    });
  };
}
