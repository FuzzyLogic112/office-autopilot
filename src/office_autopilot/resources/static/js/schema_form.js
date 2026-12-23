import { escapeHtml } from "./state.js";

/**
 * Shared schema-driven parameter form renderer (supports all 10 field types from /api/actions/schema).
 * Used by the visual Pipeline Step Editor and reusable across module panels.
 */
export function renderSchemaForm(container, fields, values = {}, refOptions = [], onChange = null) {
  const state = structuredClone(values || {});
  container.innerHTML = "";
  const grid = document.createElement("div");
  grid.className = "form-grid";

  const notify = () => {
    if (onChange) onChange(structuredClone(state));
  };

  for (const field of fields) {
    const val = state[field.name] !== undefined ? state[field.name] : field.default;
    state[field.name] = val;

    const wrap = document.createElement("div");
    wrap.className = "field";
    if (["kv_pairs", "agg_list", "replace_rules", "bindings", "file_list_or_ref"].includes(field.type)) {
      wrap.classList.add("full");
    }

    const label = document.createElement("label");
    label.textContent = field.label + (field.required ? " *" : "");
    wrap.appendChild(label);

    if (field.type === "boolean") {
      const row = document.createElement("label");
      row.className = "checkbox-row";
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = Boolean(val);
      cb.addEventListener("change", () => {
        state[field.name] = cb.checked;
        notify();
      });
      const span = document.createElement("span");
      span.textContent = "启用";
      row.append(cb, span);
      wrap.appendChild(row);
    } else if (field.type === "select") {
      const sel = document.createElement("select");
      for (const opt of field.options || []) {
        const o = document.createElement("option");
        o.value = opt;
        o.textContent = opt;
        if (String(val) === String(opt)) o.selected = true;
        sel.appendChild(o);
      }
      sel.addEventListener("change", () => {
        state[field.name] = sel.value;
        notify();
      });
      wrap.appendChild(sel);
    } else if (field.type === "file_or_ref") {
      const box = document.createElement("div");
      box.className = "sub-row";
      const inp = document.createElement("input");
      inp.type = "text";
      inp.className = "mono";
      inp.value = typeof val === "string" ? val : "";
      inp.placeholder = "${inputs.xxx} 或 ${steps.id.primary_output}";
      inp.addEventListener("input", () => {
        state[field.name] = inp.value.trim();
        notify();
      });
      box.appendChild(inp);
      if (refOptions.length > 0) {
        const sel = document.createElement("select");
        sel.style.maxWidth = "210px";
        sel.innerHTML = `<option value="">选择上游引用</option>` +
          refOptions.map((r) => `<option value="${escapeHtml(r)}">${escapeHtml(r)}</option>`).join("");
        sel.addEventListener("change", () => {
          if (sel.value) {
            inp.value = sel.value;
            state[field.name] = sel.value;
            notify();
          }
        });
        box.appendChild(sel);
      }
      wrap.appendChild(box);
    } else if (field.type === "file_list_or_ref") {
      const listHost = document.createElement("div");
      const currentArr = Array.isArray(val) ? [...val] : (val ? [val] : []);
      const rerenderList = () => {
        listHost.innerHTML = "";
        currentArr.forEach((item, idx) => {
          const row = document.createElement("div");
          row.className = "sub-row";
          const inp = document.createElement("input");
          inp.type = "text";
          inp.className = "mono";
          inp.value = String(item || "");
          inp.addEventListener("input", () => {
            currentArr[idx] = inp.value.trim();
            state[field.name] = currentArr.length === 1 && currentArr[0].startsWith("${inputs.") ? currentArr[0] : [...currentArr];
            notify();
          });
          const rm = document.createElement("button");
          rm.type = "button";
          rm.className = "btn btn-sm btn-danger";
          rm.textContent = "删";
          rm.addEventListener("click", () => {
            currentArr.splice(idx, 1);
            state[field.name] = [...currentArr];
            notify();
            rerenderList();
          });
          row.append(inp, rm);
          listHost.appendChild(row);
        });
        const addRow = document.createElement("div");
        addRow.className = "sub-row";
        if (refOptions.length > 0) {
          const sel = document.createElement("select");
          sel.innerHTML = `<option value="">+ 从输入/上游输出添加引用</option>` +
            refOptions.map((r) => `<option value="${escapeHtml(r)}">${escapeHtml(r)}</option>`).join("");
          sel.addEventListener("change", () => {
            if (sel.value) {
              currentArr.push(sel.value);
              state[field.name] = currentArr.length === 1 && sel.value.startsWith("${inputs.") ? sel.value : [...currentArr];
              notify();
              rerenderList();
            }
          });
          addRow.appendChild(sel);
        }
        const addBtn = document.createElement("button");
        addBtn.type = "button";
        addBtn.className = "btn btn-sm";
        addBtn.textContent = "+ 手动添加项";
        addBtn.addEventListener("click", () => {
          currentArr.push("");
          state[field.name] = [...currentArr];
          notify();
          rerenderList();
        });
        addRow.appendChild(addBtn);
        listHost.appendChild(addRow);
      };
      rerenderList();
      wrap.appendChild(listHost);
    } else if (field.type === "string_list") {
      const inp = document.createElement("input");
      inp.type = "text";
      inp.value = Array.isArray(val) ? val.join(", ") : "";
      inp.placeholder = "多个列名用英文或中文逗号分隔";
      inp.addEventListener("input", () => {
        state[field.name] = inp.value
          .split(/[,，]/)
          .map((s) => s.trim())
          .filter(Boolean);
        notify();
      });
      wrap.appendChild(inp);
    } else if (field.type === "kv_pairs") {
      const entries = Object.entries(val && typeof val === "object" ? val : {});
      const box = document.createElement("div");
      const syncObj = () => {
        const obj = {};
        entries.forEach(([k, v]) => {
          if (k.trim()) obj[k.trim()] = v;
        });
        state[field.name] = obj;
        notify();
      };
      const draw = () => {
        box.innerHTML = "";
        entries.forEach((pair, idx) => {
          const row = document.createElement("div");
          row.className = "sub-row";
          const kInp = document.createElement("input");
          kInp.type = "text";
          kInp.placeholder = "键名";
          kInp.value = pair[0];
          kInp.addEventListener("input", () => { pair[0] = kInp.value; syncObj(); });
          const vInp = document.createElement("input");
          vInp.type = "text";
          vInp.placeholder = "值或 ${inputs.xxx}";
          vInp.value = String(pair[1] ?? "");
          vInp.addEventListener("input", () => { pair[1] = vInp.value; syncObj(); });
          const del = document.createElement("button");
          del.type = "button";
          del.className = "btn btn-sm btn-danger";
          del.textContent = "删";
          del.addEventListener("click", () => { entries.splice(idx, 1); syncObj(); draw(); });
          row.append(kInp, vInp, del);
          box.appendChild(row);
        });
        const add = document.createElement("button");
        add.type = "button";
        add.className = "btn btn-sm";
        add.textContent = "+ 添加键值";
        add.addEventListener("click", () => { entries.push(["", ""]); draw(); });
        box.appendChild(add);
      };
      draw();
      wrap.appendChild(box);
    } else if (field.type === "agg_list") {
      const arr = Array.isArray(val) ? val.map((x) => ({ ...x })) : [];
      const box = document.createElement("div");
      const sync = () => {
        state[field.name] = arr.filter((x) => x.column && x.column.trim());
        notify();
      };
      const draw = () => {
        box.innerHTML = "";
        arr.forEach((item, idx) => {
          const row = document.createElement("div");
          row.className = "sub-row";
          const col = document.createElement("input");
          col.type = "text";
          col.placeholder = "统计列名";
          col.value = item.column || "";
          col.addEventListener("input", () => { item.column = col.value; sync(); });
          const fn = document.createElement("select");
          fn.style.maxWidth = "130px";
          ["sum", "mean", "count", "min", "max"].forEach((f) => {
            const o = document.createElement("option");
            o.value = f;
            o.textContent = f;
            if ((item.func || "sum") === f) o.selected = true;
            fn.appendChild(o);
          });
          fn.addEventListener("change", () => { item.func = fn.value; sync(); });
          const del = document.createElement("button");
          del.type = "button";
          del.className = "btn btn-sm btn-danger";
          del.textContent = "删";
          del.addEventListener("click", () => { arr.splice(idx, 1); sync(); draw(); });
          row.append(col, fn, del);
          box.appendChild(row);
        });
        const add = document.createElement("button");
        add.type = "button";
        add.className = "btn btn-sm";
        add.textContent = "+ 添加统计项";
        add.addEventListener("click", () => { arr.push({ column: "", func: "sum" }); draw(); });
        box.appendChild(add);
      };
      draw();
      wrap.appendChild(box);
    } else if (field.type === "replace_rules") {
      const arr = Array.isArray(val) ? val.map((x) => ({ ...x })) : [];
      const box = document.createElement("div");
      const sync = () => {
        state[field.name] = arr.filter((x) => x.find);
        notify();
      };
      const draw = () => {
        box.innerHTML = "";
        arr.forEach((item, idx) => {
          const row = document.createElement("div");
          row.className = "sub-row";
          const fInp = document.createElement("input");
          fInp.type = "text";
          fInp.placeholder = "查找内容";
          fInp.value = item.find || "";
          fInp.addEventListener("input", () => { item.find = fInp.value; sync(); });
          const rInp = document.createElement("input");
          rInp.type = "text";
          rInp.placeholder = "替换为";
          rInp.value = item.replace || "";
          rInp.addEventListener("input", () => { item.replace = rInp.value; sync(); });
          const rxLabel = document.createElement("label");
          rxLabel.className = "checkbox-row";
          rxLabel.style.whiteSpace = "nowrap";
          const rx = document.createElement("input");
          rx.type = "checkbox";
          rx.checked = Boolean(item.use_regex);
          rx.addEventListener("change", () => { item.use_regex = rx.checked; sync(); });
          rxLabel.append(rx, document.createTextNode("正则"));
          const del = document.createElement("button");
          del.type = "button";
          del.className = "btn btn-sm btn-danger";
          del.textContent = "删";
          del.addEventListener("click", () => { arr.splice(idx, 1); sync(); draw(); });
          row.append(fInp, rInp, rxLabel, del);
          box.appendChild(row);
        });
        const add = document.createElement("button");
        add.type = "button";
        add.className = "btn btn-sm";
        add.textContent = "+ 添加替换规则";
        add.addEventListener("click", () => { arr.push({ find: "", replace: "", use_regex: false }); draw(); });
        box.appendChild(add);
      };
      draw();
      wrap.appendChild(box);
    } else if (field.type === "bindings") {
      const ta = document.createElement("textarea");
      ta.className = "mono";
      ta.rows = 3;
      ta.value = JSON.stringify(Array.isArray(val) ? val : [], null, 2);
      ta.addEventListener("input", () => {
        try {
          state[field.name] = JSON.parse(ta.value || "[]");
          notify();
        } catch {
          // Wait until valid JSON
        }
      });
      wrap.appendChild(ta);
    } else if (field.type === "textarea") {
      const ta = document.createElement("textarea");
      ta.className = "mono";
      ta.rows = 5;
      ta.value = val !== undefined && val !== null ? String(val) : "";
      ta.addEventListener("input", () => {
        state[field.name] = ta.value;
        notify();
      });
      wrap.appendChild(ta);
    } else {
      const inp = document.createElement("input");
      inp.type = "text";
      inp.value = val !== undefined && val !== null ? String(val) : "";
      inp.addEventListener("input", () => {
        state[field.name] = inp.value;
        notify();
      });
      wrap.appendChild(inp);
    }

    grid.appendChild(wrap);
  }

  container.appendChild(grid);
  return () => structuredClone(state);
}
