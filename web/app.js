"use strict";
const $ = (id) => document.getElementById(id),
  main = document.querySelector("main"),
  grid = $("grid"),
  edit = $("edit"),
  formula = $("formula");
const wasm = new WebAssembly.Instance(
  new WebAssembly.Module(
    Uint8Array.from(atob("WASM_DATA"), (c) => c.charCodeAt(0)),
  ),
).exports;
wasm.__wasm_call_ctors?.();
function engine(mode, data) {
  const bytes = new TextEncoder().encode(
    typeof data === "string" ? data : JSON.stringify(data),
  );
  const p = wasm.blood_alloc(bytes.length || 1, 16);
  if (!p) throw Error("Input too large");
  try {
    new Uint8Array(wasm.memory.buffer, p, bytes.length).set(bytes);
    let cap = bytes.length * 2 + 1024;
    for (;;) {
      const out = wasm.blood_alloc(cap, 16);
      if (!out) throw Error("Output too large");
      let n;
      try {
        n = wasm.compute(mode, p, bytes.length, out, cap);
        if (n <= cap) {
          const result = new TextDecoder().decode(
            new Uint8Array(wasm.memory.buffer, out, n),
          );
          if (mode === 3) return result;
          const parsed = JSON.parse(result);
          if (!parsed) throw Error("Invalid spreadsheet data");
          return parsed;
        }
      } finally {
        wasm.blood_free(out, cap);
      }
      cap = n;
    }
  } finally {
    wasm.blood_free(p, bytes.length || 1);
  }
}
const blank = (name) => ({ name, cells: {}, widths: {} });
const fresh = () => ({
  name: "Untitled workbook",
  tabs: [blank("Sheet 1")],
  index: 0,
});
let book = fresh(),
  timer,
  historyBack = [],
  forward = [],
  scale = 1,
  x = 0,
  y = 0,
  u = 0,
  v = 0,
  values = {},
  drag = false,
  resize = null;
const sheet = () => book.tabs[book.index],
  cell = (k) => sheet().cells[k] || {},
  raw = (k) => cell(k).raw || "",
  value = (k) => values[k] ?? raw(k);
const col = (n) =>
  n >= 26
    ? col(Math.floor(n / 26) - 1) + String.fromCharCode(65 + (n % 26))
    : String.fromCharCode(65 + n);
const key = (a, b) => col(a) + (b + 1);
function point(k) {
  const [, letters, num] = /^([A-Z]+)(\d+)$/.exec(k);
  return [
    [...letters].reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1,
    +num - 1,
  ];
}
const range = () => [
  Math.min(x, u),
  Math.min(y, v),
  Math.max(x, u),
  Math.max(y, v),
];
const numeric = (s) => s.trim() !== "" && Number.isFinite(Number(s));
function notice(msg) {
  $("notice").textContent = msg;
  $("notice").hidden = false;
  clearTimeout(timer);
  timer = setTimeout(() => ($("notice").hidden = true), 4000);
}
function recalc() {
  const entries = Object.entries(sheet().cells)
    .filter(([, c]) => c.raw)
    .map(([k, c]) => [k, c.raw]);
  const formulas = entries.filter(([, s]) => s.startsWith("="));
  values = {};
  if (!formulas.length) return;
  const results = engine(0, entries);
  formulas.forEach(([k], i) => (values[k] = results[i]));
}
function persist() {
  try {
    localStorage.setItem("bloody.sheets.1", JSON.stringify(book));
    $("status").textContent = "Saved in this browser";
  } catch {
    $("status").textContent = "Unsaved · Download XLSX";
  }
}
function change(fn) {
  const before = JSON.stringify(book);
  try {
    fn();
    recalc();
  } catch (e) {
    book = JSON.parse(before);
    recalc();
    notice(e.message);
    return;
  }
  historyBack.push(before);
  if (historyBack.length > 40) historyBack.shift();
  forward = [];
  persist();
  render();
}
function restore(from, to) {
  if (!from.length) return;
  to.push(JSON.stringify(book));
  book = JSON.parse(from.pop());
  reset();
  persist();
}
function reset() {
  main.scrollTo(0, 0);
  x = y = u = v = 0;
  recalc();
  render();
  main.focus();
}
function rectangle(a, b, c, d, fn) {
  if ((c - a + 1) * (d - b + 1) > 200000)
    throw Error("Select up to 200,000 cells");
  for (let j = b; j <= d; j++) for (let i = a; i <= c; i++) fn(key(i, j), i, j);
}
function set(k, obj) {
  if (!obj.raw) delete obj.raw;
  if (Object.keys(obj).length) sheet().cells[k] = obj;
  else delete sheet().cells[k];
}
function apply(props) {
  change(() => rectangle(...range(), (k) => set(k, { ...cell(k), ...props })));
  main.focus();
}
function display(k) {
  const s = value(k),
    fmt = cell(k).format;
  if (!numeric(s)) return s;
  if (fmt === "Currency")
    return (+s).toLocaleString("en-US", { style: "currency", currency: "USD" });
  if (fmt === "Percent") return (+s * 100).toFixed(2) + "%";
  if (fmt === "Number")
    return (+s).toLocaleString("en-US", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    });
  return values[k] != null ? String(+Number(s).toPrecision(13)) : s;
}
function style(el, k) {
  const c = cell(k);
  Object.assign(el.style, {
    background: c.fill,
    color: c.color || (values[k]?.startsWith("#") ? "#bb2140" : ""),
    fontWeight: c.bold ? "bold" : "",
    fontStyle: c.italic ? "italic" : "",
    textDecoration: c.underline ? "underline" : "",
    textAlign: c.align || (numeric(value(k)) ? "right" : "left"),
  });
  el.textContent = display(k);
}
const width = (i) => Math.round((sheet().widths[i] || 112) * scale),
  H = () => Math.round(27 * scale),
  L = 48,
  T = 27;
function left(i) {
  let n = L;
  for (let j = 0; j < i; j++) n += width(j);
  return n;
}
function bounds() {
  let cols = 1,
    rows = 1;
  for (const k in sheet().cells) {
    const [i, j] = point(k);
    cols = Math.max(cols, i + 1);
    rows = Math.max(rows, j + 1);
  }
  return [cols, rows];
}
function draw() {
  const sx = main.scrollLeft,
    sy = main.scrollTop,
    h = H(),
    [a, b, c, d] = range();
  const frag = document.createDocumentFragment();
  function box(i, j, l, t, w, height, cls) {
    const el = document.createElement("div");
    el.dataset.x = i;
    el.dataset.y = j;
    el.className = cls;
    el.style.cssText =
      "left:" +
      l +
      "px;top:" +
      t +
      "px;width:" +
      w +
      "px;height:" +
      height +
      "px;line-height:" +
      height +
      "px";
    frag.append(el);
    return el;
  }
  const first = Math.floor(sy / h),
    end = Math.min(1048576, first + Math.ceil(main.clientHeight / h) + 1);
  for (let j = first; j < end; j++)
    box(
      -1,
      j,
      sx,
      T + j * h,
      L,
      h,
      "head" + (j >= b && j <= d ? " marked" : ""),
    ).textContent = j + 1;
  for (
    let i = 0, l = L;
    i < 16384 && l < sx + main.clientWidth;
    l += width(i++)
  ) {
    const w = width(i);
    if (l + w <= sx + L) continue;
    box(
      i,
      -1,
      l,
      sy,
      w,
      T,
      "head" + (i >= a && i <= c ? " marked" : ""),
    ).textContent = col(i);
    for (let j = first; j < end; j++) {
      const cls =
        i === x && j === y
          ? "focus"
          : i >= a && i <= c && j >= b && j <= d
            ? "selected"
            : "";
      style(box(i, j, l, T + j * h, w, h, cls), key(i, j));
    }
  }
  box(-1, -1, sx, sy, L, T, "head").style.zIndex = 4;
  grid.style.fontSize = 13 * scale + "px";
  grid.replaceChildren(frag);
}
function render() {
  $("title").value = book.name;
  $("undo").disabled = !historyBack.length;
  $("redo").disabled = !forward.length;
  $("remove").disabled = book.tabs.length === 1;
  document.querySelectorAll(".tab").forEach((el) => el.remove());
  book.tabs.forEach((s, i) => {
    const el = document.createElement("button");
    el.className = "tab" + (i === book.index ? " on" : "");
    el.textContent = s.name;
    el.onclick = () => {
      book.index = i;
      reset();
      persist();
    };
    el.ondblclick = rename;
    document.querySelector(".bar").append(el);
  });
  const [cols, rows] = bounds();
  grid.style.width =
    left(Math.min(16384, Math.max(52, cols + 10, x + 10, u + 10))) + "px";
  grid.style.height =
    T +
    Math.min(1048576, Math.max(1000, rows + 100, y + 100, v + 100)) * H() +
    "px";
  update();
}
function update() {
  const k = key(x, y),
    c = cell(k);
  $("address").value = k;
  formula.value = raw(k);
  $("format").value = c.format || "General";
  document
    .querySelectorAll("[data-style],[data-align]")
    .forEach((el) =>
      el.classList.toggle(
        "on",
        !!c[el.dataset.style] ||
          (!!el.dataset.align && el.dataset.align === c.align),
      ),
    );
  const [a, b, r, d] = range();
  let n = 0,
    sum = 0;
  if (a !== r || b !== d)
    for (const id in sheet().cells) {
      const [i, j] = point(id);
      if (i >= a && i <= r && j >= b && j <= d && numeric(value(id))) {
        sum += +value(id);
        n++;
      }
    }
  $("stats").textContent =
    a === r && b === d
      ? "Ready"
      : key(a, b) +
        ":" +
        key(r, d) +
        "     Count " +
        n +
        (n
          ? "     Sum " +
            +sum.toPrecision(12) +
            "     Average " +
            +(sum / n).toPrecision(12)
          : "");
  draw();
}
function select(i, j, extend = false) {
  u = Math.max(0, Math.min(16383, i));
  v = Math.max(0, Math.min(1048575, j));
  if (!extend) {
    x = u;
    y = v;
  }
  if (
    left(u) + width(u) > grid.offsetWidth ||
    T + (v + 1) * H() > grid.offsetHeight
  )
    render();
  const l = left(u),
    t = T + v * H();
  main.scrollLeft = Math.max(
    l + width(u) - main.clientWidth,
    Math.min(main.scrollLeft, l - L),
  );
  main.scrollTop = Math.max(
    t + H() - main.clientHeight,
    Math.min(main.scrollTop, t - T),
  );
  update();
}
main.onscroll = draw;
window.onresize = draw;
let lastClick;
grid.onmousedown = (e) => {
  if (!e.target.dataset.x || e.button) return;
  const i = +e.target.dataset.x,
    j = +e.target.dataset.y;
  e.preventDefault();
  main.focus();
  if (j < 0 && i >= 0 && e.offsetX > width(i) - 7) {
    resize = { i, start: e.clientX, w: width(i) };
    return;
  }
  if (i < 0 || j < 0) {
    const [cols, rows] = bounds();
    select(Math.max(0, i), Math.max(0, j));
    select(i < 0 ? cols - 1 : i, j < 0 ? rows - 1 : j, true);
    return;
  }
  if (
    !e.shiftKey &&
    lastClick?.id === key(i, j) &&
    e.timeStamp - lastClick.time < 450 &&
    x === i &&
    y === j
  ) {
    lastClick = null;
    begin(raw(key(i, j)));
    return;
  }
  lastClick = { id: key(i, j), time: e.timeStamp };
  select(i, j, e.shiftKey);
  drag = true;
};
document.onmousemove = (e) => {
  const t = e.target;
  if (resize) {
    sheet().widths[resize.i] = Math.max(
      45,
      Math.min(600, (resize.w + e.clientX - resize.start) / scale),
    );
    draw();
    return;
  }
  if (t.parentNode !== grid) return;
  const i = +t.dataset.x,
    j = +t.dataset.y;
  if (j < 0 && i >= 0)
    t.style.cursor = e.offsetX > width(i) - 7 ? "col-resize" : "pointer";
  if (drag && i >= 0 && j >= 0 && (i !== u || j !== v)) select(i, j, true);
};
document.onmouseup = () => {
  drag = false;
  if (resize) {
    resize = null;
    render();
    persist();
  }
};
function begin(text) {
  select(x, y);
  Object.assign(edit.style, {
    left: left(x) + "px",
    top: T + y * H() + "px",
    height: H() + "px",
    width: Math.max(width(x), 180) + "px",
    fontSize: 13 * scale + "px",
  });
  edit.hidden = false;
  edit.value = formula.value = text;
  edit.focus();
  edit.setSelectionRange(text.length, text.length);
}
edit.oninput = () => (formula.value = edit.value);
for (const el of [edit, formula]) {
  el.onblur = () => {
    edit.hidden = true;
    const k = key(x, y),
      s = el.value;
    if (raw(k) !== s) change(() => set(k, { ...cell(k), raw: s }));
  };
  el.onkeydown = (e) => {
    if (!["Escape", "Enter", "Tab"].includes(e.key)) return;
    e.preventDefault();
    if (e.key === "Escape") el.value = formula.value = raw(key(x, y));
    main.focus();
    if (e.key !== "Escape") move(e);
  };
}
function move(e) {
  const step = e.shiftKey ? -1 : 1;
  const [dx, dy] = {
    ArrowLeft: [-1, 0],
    ArrowRight: [1, 0],
    ArrowUp: [0, -1],
    ArrowDown: [0, 1],
    Tab: [step, 0],
    Enter: [0, step],
  }[e.key];
  const extend = e.shiftKey && e.key.startsWith("Arrow");
  select((extend ? u : x) + dx, (extend ? v : y) + dy, extend);
}
document.onkeydown = (e) => {
  const cmd = e.metaKey || e.ctrlKey,
    k = e.key.toLowerCase();
  if (cmd && k === "s") {
    e.preventDefault();
    main.focus();
    save();
    return;
  }
  if (e.target !== main) return;
  if (cmd) {
    const action = {
      z: e.shiftKey ? "redo" : "undo",
      y: "redo",
      b: "bold",
      i: "italic",
      u: "underline",
      a: "all",
    }[k];
    if (action) {
      e.preventDefault();
      if (action === "all") {
        const [w, h] = bounds();
        select(0, 0);
        select(w - 1, h - 1, true);
      } else
        (
          $(action) || document.querySelector("[data-style=" + action + "]")
        ).click();
    }
    return;
  }
  if (e.altKey || e.isComposing) return;
  if (e.key.startsWith("Arrow") || ["Enter", "Tab"].includes(e.key)) move(e);
  else if (e.key === "Delete" || e.key === "Backspace") apply({ raw: "" });
  else if (e.key === "F2") begin(raw(key(x, y)));
  else if (e.key.length === 1) begin(e.key);
  else return;
  e.preventDefault();
};
function matrix([a, b, c, d], get) {
  const rows = [];
  rectangle(a, b, c, d, (k, i, j) => {
    (rows[j - b] ??= []).push(get(k));
  });
  return rows;
}
function used() {
  const [w, h] = bounds();
  return [0, 0, w - 1, h - 1];
}
function put(rows, i, j) {
  rows.forEach((row, r) =>
    row.forEach((s, c) => {
      if (i + c >= 16384 || j + r >= 1048576)
        throw Error("Sheet limit exceeded");
      const k = key(i + c, j + r);
      set(k, { ...cell(k), raw: s });
    }),
  );
}
main.oncopy = main.oncut = (e) => {
  e.preventDefault();
  try {
    const rows = matrix(range(), raw);
    e.clipboardData.setData(
      "text/plain",
      rows.map((row) => row.join("\t")).join("\n"),
    );
    e.clipboardData.setData(
      "application/x-bloody-sheets",
      JSON.stringify({ rows, origin: range(), cut: e.type === "cut" }),
    );
    if (e.type === "cut") apply({ raw: "" });
  } catch (err) {
    notice(err.message);
  }
};
function shiftFormula(s, dx, dy) {
  if (!s.startsWith("=")) return s;
  return s.replace(
    /(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)\b/gi,
    (_, fixedX, letters, fixedY, num) => {
      const [i, j] = point(letters.toUpperCase() + num);
      const a = i + (fixedX ? 0 : dx),
        b = j + (fixedY ? 0 : dy);
      if (a < 0 || a >= 16384 || b < 0 || b >= 1048576) return "#REF!";
      return fixedX + col(a) + fixedY + (b + 1);
    },
  );
}
main.onpaste = (e) => {
  e.preventDefault();
  const local = e.clipboardData.getData("application/x-bloody-sheets");
  change(() => {
    if (!local)
      return put(engine(2, e.clipboardData.getData("text/plain")), x, y);
    const {
      rows,
      origin: [a, b],
      cut,
    } = JSON.parse(local);
    put(
      cut
        ? rows
        : rows.map((row) => row.map((s) => shiftFormula(s, x - a, y - b))),
      x,
      y,
    );
  });
};
$("title").onchange = (e) =>
  change(() => (book.name = e.target.value.trim() || "Untitled workbook"));
$("address").onkeydown = (e) => {
  if (e.key === "Enter") {
    try {
      select(...point(e.target.value.trim().toUpperCase()));
    } catch {
      update();
    }
    main.focus();
  }
};
function bind(id, fn) {
  $(id).onclick = () => {
    main.focus();
    fn();
  };
}
bind("undo", () => restore(historyBack, forward));
bind("redo", () => restore(forward, historyBack));
document
  .querySelectorAll("[data-style]")
  .forEach(
    (el) =>
      (el.onclick = () =>
        apply({ [el.dataset.style]: !cell(key(x, y))[el.dataset.style] })),
  );
document
  .querySelectorAll("[data-align]")
  .forEach((el) => (el.onclick = () => apply({ align: el.dataset.align })));
for (const id of ["format", "color", "fill"])
  $(id).onchange = (e) => {
    if (id !== "format")
      e.target.parentNode.style.setProperty("--color", e.target.value);
    apply({ [id]: e.target.value });
  };
bind("clear", () =>
  change(() => rectangle(...range(), (k) => set(k, { raw: raw(k) }))),
);
bind("sum", () => {
  let [a, b, c, d] = range();
  if (a === c && b === d) {
    if (!y) return notice("Select a range or a cell below numbers");
    d = y - 1;
    b = d;
    while (b > 0 && raw(key(x, b - 1))) b--;
  } else {
    if (d >= 1048575 || raw(key(a, d + 1)))
      return notice("Leave a blank cell below the range");
    select(a, d + 1);
  }
  apply({ raw: "=SUM(" + key(a, b) + ":" + key(c, d) + ")" });
});
for (const id of ["asc", "desc"])
  bind(id, () =>
    change(() => {
      const [a, b, c, d] = range();
      const rows = matrix(range(), (k) => ({
        data: cell(k),
        v: value(k),
        row: point(k)[1],
      }));
      rows.sort(
        ([p], [q]) =>
          (id === "asc" ? 1 : -1) *
          (numeric(p.v) && numeric(q.v) ? p.v - q.v : p.v.localeCompare(q.v)),
      );
      rectangle(a, b, c, d, (k, i, j) => {
        const { data, row } = rows[j - b][i - a];
        set(k, { ...data, raw: shiftFormula(data.raw || "", 0, j - row) });
      });
    }),
  );
for (const id of ["more", "less"])
  bind(id, () => {
    scale = Math.min(
      2,
      Math.max(
        0.6,
        Math.round((scale + (id === "more" ? 0.1 : -0.1)) * 10) / 10,
      ),
    );
    $("zoom").textContent = Math.round(scale * 100) + "%";
    render();
    select(x, y);
  });
bind("help", () => document.querySelector("dialog").showModal());
bind("add", () => {
  let n = 1;
  while (book.tabs.some((t) => t.name.toLowerCase() === "sheet " + n)) n++;
  change(() => (book.index = book.tabs.push(blank("Sheet " + n)) - 1));
  reset();
});
function rename() {
  const name = prompt("Sheet name", sheet().name)?.trim();
  if (!name) return;
  if (
    name.length > 31 ||
    /[\\/?*:\[\]]/.test(name) ||
    book.tabs.some(
      (s) => s !== sheet() && s.name.toLowerCase() === name.toLowerCase(),
    )
  )
    return notice("Choose a valid, unique sheet name");
  change(() => (sheet().name = name));
}
bind("rename", rename);
bind("remove", () => {
  if (book.tabs.length > 1 && confirm("Delete " + sheet().name + "?")) {
    change(() => {
      book.tabs.splice(book.index, 1);
      book.index = 0;
    });
    reset();
  }
});
function replaceBook(next) {
  if (
    (book.tabs.length > 1 || Object.keys(sheet().cells).length) &&
    !confirm("Replace the current workbook? Download a copy first to keep it.")
  )
    return;
  change(() => (book = next));
  reset();
}
bind("newBook", () => replaceBook(fresh()));
bind("example", () => {
  const s = blank("Budget");
  const rows = [
    ["Studio budget", "Planned", "Actual", "Remaining"],
    ["Equipment", "2400", "2080", "=B2-C2"],
    ["Travel", "1200", "975", "=B3-C3"],
    ["Materials", "850", "910", "=B4-C4"],
    ["Software", "360", "280", "=B5-C5"],
    ["Total", "=SUM(B2:B5)", "=SUM(C2:C5)", "=B6-C6"],
  ];
  rows.forEach((row, j) =>
    row.forEach(
      (raw, i) =>
        (s.cells[key(i, j)] = {
          raw,
          bold: j === 0 || j === 5,
          fill: j === 0 ? "#a21c42" : j === 5 ? "#fcebf0" : "#ffffff",
          color: j === 0 ? "#ffffff" : "#25252b",
          format: i && j ? "Currency" : "General",
        }),
    ),
  );
  s.widths[0] = 190;
  replaceBook({ tabs: [s], index: 0, name: "Studio budget" });
});
const formats = {
  Number: "#,##0.00",
  Currency: '"$"#,##0.00',
  Percent: "0.00%",
};
function download(data, ext) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([data]));
  a.download = book.name + "." + ext;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}
async function save() {
  try {
    const wb = new ExcelJS.Workbook();
    for (const s of book.tabs) {
      const ws = wb.addWorksheet(s.name);
      for (const [i, w] of Object.entries(s.widths))
        ws.getColumn(+i + 1).width = w / 7;
      for (const [k, c] of Object.entries(s.cells)) {
        const t = ws.getCell(k),
          r = c.raw || "";
        t.value = r.startsWith("=")
          ? { formula: r.slice(1) }
          : numeric(r) && !/^0\d/.test(r) && r.length < 16
            ? Number(r)
            : r || null;
        t.font = {
          bold: c.bold,
          italic: c.italic,
          underline: c.underline,
          ...(c.color ? { color: { argb: "FF" + c.color.slice(1) } } : {}),
        };
        if (c.fill)
          t.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FF" + c.fill.slice(1) },
          };
        if (c.align) t.alignment = { horizontal: c.align };
        if (formats[c.format]) t.numFmt = formats[c.format];
      }
    }
    wb.calcProperties.fullCalcOnLoad = true;
    download(await wb.xlsx.writeBuffer(), "xlsx");
  } catch (e) {
    notice(e.message);
  }
}
bind("save", save);
bind("csv", () => {
  try {
    download(engine(3, matrix(used(), value)), "csv");
  } catch (e) {
    notice(e.message);
  }
});
bind("open", () => $("file").click());
$("file").onchange = async (e) => {
  const f = e.target.files[0];
  if (!f) return;
  e.target.value = "";
  try {
    const tabs = [];
    if (/\.xlsx$/i.test(f.name)) {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(await f.arrayBuffer());
      wb.eachSheet((ws) => {
        const s = blank(ws.name);
        ws.columns?.forEach((c, i) => {
          if (c.width) s.widths[i] = Math.max(45, Math.min(600, c.width * 7));
        });
        ws.eachRow((row) =>
          row.eachCell((t) => {
            const c = {
              raw: t.formula
                ? "=" + t.formula
                : t.value instanceof Date
                  ? t.value.toISOString().slice(0, 10)
                  : t.text,
            };
            for (const p of ["bold", "italic", "underline"])
              if (t.font?.[p]) c[p] = true;
            if (t.font?.color?.argb)
              c.color = "#" + t.font.color.argb.slice(-6);
            if (t.fill?.fgColor?.argb)
              c.fill = "#" + t.fill.fgColor.argb.slice(-6);
            if (t.alignment?.horizontal) c.align = t.alignment.horizontal;
            if (t.numFmt)
              c.format = t.numFmt.includes("%")
                ? "Percent"
                : t.numFmt.includes("$")
                  ? "Currency"
                  : t.numFmt.includes("0.00")
                    ? "Number"
                    : "General";
            s.cells[t.address] = c;
          }),
        );
        tabs.push(s);
      });
      notice(
        "Opened XLSX. Advanced formatting and unsupported features may be lost.",
      );
    } else {
      const rows = engine(/\.tsv$/i.test(f.name) ? 2 : 1, await f.text()),
        s = blank("Sheet 1");
      rows.forEach((row, j) =>
        row.forEach((raw, i) => {
          if (i >= 16384 || j >= 1048576) throw Error("Sheet limit exceeded");
          if (raw) s.cells[key(i, j)] = { raw };
        }),
      );
      tabs.push(s);
    }
    if (!tabs.length) throw Error("No sheets found");
    replaceBook({ name: f.name.replace(/\.[^.]+$/, ""), tabs, index: 0 });
  } catch (err) {
    notice("Open failed. " + err.message);
  }
};
bind("print", () => {
  try {
    const table = document.createElement("table");
    for (const row of matrix(used(), (k) => k)) {
      const tr = table.insertRow();
      row.forEach((k) => style(tr.insertCell(), k));
    }
    $("printout").replaceChildren(table);
    window.print();
  } catch (e) {
    notice(e.message);
  }
});
try {
  book = JSON.parse(localStorage.getItem("bloody.sheets.1")) || fresh();
} catch {}
reset();
