/* ============================================================
   AutoScatter v1.3.2
   Features (cumulative):
   v1.1: sheet-aware output, no forced date format, no connector lines.
   v1.2: smart Y padding, darker borders, gridlines, no chart frame.
   v1.3: marker size override, zero filter, statistics summary,
         reference lines, per-series trendlines, copy chart as image.
   v1.3.1: nice round Y-axis, post-trendline line re-suppression,
           defensive stats block.
   v1.3.2: per-series "Connect points with line" toggle (off by default).
   ============================================================ */

const PALETTE = [
  "#2563EB", "#DC2626", "#059669", "#D97706",
  "#7C3AED", "#DB2777", "#0891B2", "#65A30D",
  "#EA580C", "#4F46E5", "#0D9488", "#BE185D"
];

const REF_LINE_PALETTE = [
  "#374151", "#DC2626", "#059669", "#D97706",
  "#7C3AED", "#2563EB", "#DB2777", "#0891B2",
  "#65A30D", "#EA580C", "#4F46E5", "#0D9488"
];

const HELPER_SHEET = "_AS_data";

const labelBindings = {};
let lastChartName = null;
let lastChartSheetName = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    initUI();
  }
});

function initUI() {
  addSeriesRow();
  document.getElementById("btnAddSeries").addEventListener("click", addSeriesRow);
  document.getElementById("btnAddRefLine").addEventListener("click", addRefLineRow);
  document.getElementById("btnCreate").addEventListener("click", createChart);
  document.getElementById("btnCopyImage").addEventListener("click", copyChartAsImage);
  document.getElementById("btnPickOutput").addEventListener("click", () => pickCellInto("txtOutput"));
  document.querySelectorAll(".qs-bind-btn[data-target]").forEach(btn => {
    btn.addEventListener("click", () => toggleLabelBinding(btn));
  });

  document.addEventListener("click", (e) => {
    document.querySelectorAll(".qs-refline-color-popup").forEach(p => {
      if (p.style.display !== "none" && !p.parentElement.contains(e.target)) {
        p.style.display = "none";
      }
    });
  });
}

/* ============================================================
   Series rows
   ============================================================ */
function addSeriesRow() {
  const list = document.getElementById("seriesList");
  const tmpl = document.getElementById("seriesTemplate");
  const node = tmpl.content.firstElementChild.cloneNode(true);

  const idx = list.children.length;
  const defaultColor = PALETTE[idx % PALETTE.length];

  const picker = node.querySelector(".qs-color-picker");
  PALETTE.forEach(hex => {
    const sw = document.createElement("div");
    sw.className = "qs-color-swatch";
    sw.style.background = hex;
    sw.dataset.color = hex;
    if (hex === defaultColor) sw.classList.add("selected");
    sw.addEventListener("click", () => {
      picker.querySelectorAll(".qs-color-swatch").forEach(s => s.classList.remove("selected"));
      sw.classList.add("selected");
      node.querySelector(".qs-color-dot").style.background = hex;
    });
    picker.appendChild(sw);
  });

  node.querySelector(".qs-color-dot").style.background = defaultColor;

  node.querySelector(".qs-pick-x").addEventListener("click", () =>
    pickAndExtendColumn(node.querySelector(".qs-x-range"))
  );
  node.querySelector(".qs-pick-y").addEventListener("click", () =>
    pickAndExtendColumn(node.querySelector(".qs-y-range"))
  );

  node.querySelector(".qs-bind-name").addEventListener("click", (e) => {
    toggleLabelBindingNode(e.currentTarget, node.querySelector(".qs-series-name"));
  });

  node.querySelector(".qs-trash").addEventListener("click", () => {
    if (list.children.length === 1) {
      showStatus("You need at least one series.", "error");
      return;
    }
    node.remove();
  });

  list.appendChild(node);
}

/* ============================================================
   Reference line rows
   ============================================================ */
function addRefLineRow() {
  const list = document.getElementById("refLinesList");
  const tmpl = document.getElementById("refLineTemplate");
  const node = tmpl.content.firstElementChild.cloneNode(true);

  const idx = list.children.length;
  const defaultColor = REF_LINE_PALETTE[idx % REF_LINE_PALETTE.length];

  const colorBtn = node.querySelector(".qs-refline-color-btn");
  const popup    = node.querySelector(".qs-refline-color-popup");

  colorBtn.style.background = defaultColor;
  colorBtn.dataset.color = defaultColor;

  REF_LINE_PALETTE.forEach(hex => {
    const sw = document.createElement("div");
    sw.className = "qs-color-swatch";
    sw.style.background = hex;
    sw.dataset.color = hex;
    sw.addEventListener("click", (e) => {
      e.stopPropagation();
      colorBtn.style.background = hex;
      colorBtn.dataset.color = hex;
      popup.style.display = "none";
    });
    popup.appendChild(sw);
  });

  colorBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    document.querySelectorAll(".qs-refline-color-popup").forEach(p => {
      if (p !== popup) p.style.display = "none";
    });
    popup.style.display = (popup.style.display === "none" ? "grid" : "none");
  });

  node.querySelector(".qs-refline-trash").addEventListener("click", () => node.remove());

  list.appendChild(node);
}

/* ============================================================
   Cell picking
   ============================================================ */
async function pickCellInto(inputId) {
  try {
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load("address");
      await context.sync();
      document.getElementById(inputId).value = range.address;
    });
  } catch (err) {
    showStatus("Couldn't read selection: " + err.message, "error");
  }
}

async function pickAndExtendColumn(inputEl) {
  try {
    await Excel.run(async (context) => {
      const sel = context.workbook.getSelectedRange();
      sel.load(["address", "rowIndex", "columnIndex", "worksheet"]);
      await context.sync();

      const sheet = sel.worksheet;
      sheet.load("name");
      const usedRange = sheet.getUsedRange(true);
      usedRange.load(["rowIndex", "rowCount"]);
      await context.sync();

      const startRow = sel.rowIndex;
      const lastUsedRow = usedRange.rowIndex + usedRange.rowCount - 1;
      const col = sel.columnIndex;

      if (lastUsedRow < startRow) {
        inputEl.value = sel.address;
        inputEl.dataset.address = sel.address;
        return;
      }

      const rowCount = lastUsedRow - startRow + 1;
      const extended = sheet.getRangeByIndexes(startRow, col, rowCount, 1);
      extended.load("address");
      await context.sync();

      inputEl.value = extended.address;
      inputEl.dataset.address = extended.address;
    });
  } catch (err) {
    showStatus("Couldn't extend column: " + err.message, "error");
  }
}

/* ============================================================
   Label binding
   ============================================================ */
async function toggleLabelBinding(btn) {
  const targetId = btn.dataset.target;
  const input = document.getElementById(targetId);

  if (btn.classList.contains("active")) {
    btn.classList.remove("active");
    delete labelBindings[targetId];
    input.readOnly = false;
    input.value = "";
    return;
  }

  try {
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["address", "values"]);
      await context.sync();
      labelBindings[targetId] = range.address;
      input.value = "\uD83D\uDCCD " + range.address;
      input.readOnly = true;
      btn.classList.add("active");
    });
  } catch (err) {
    showStatus("Couldn't bind: " + err.message, "error");
  }
}

async function toggleLabelBindingNode(btn, input) {
  if (btn.classList.contains("active")) {
    btn.classList.remove("active");
    delete input.dataset.bindAddress;
    input.readOnly = false;
    input.value = "";
    return;
  }
  try {
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load("address");
      await context.sync();
      input.dataset.bindAddress = range.address;
      input.value = "\uD83D\uDCCD " + range.address;
      input.readOnly = true;
      btn.classList.add("active");
    });
  } catch (err) {
    showStatus("Couldn't bind: " + err.message, "error");
  }
}

/* ============================================================
   Helpers
   ============================================================ */
function parseSheetName(address) {
  if (!address) return null;
  const i = address.indexOf("!");
  if (i < 0) return null;
  let s = address.substring(0, i);
  if (s.startsWith("'") && s.endsWith("'")) {
    s = s.substring(1, s.length - 1).replace(/''/g, "'");
  }
  return s;
}

function stripSheet(address) {
  const i = address.indexOf("!");
  return i >= 0 ? address.substring(i + 1) : address;
}

function getSheetFromAddress(context, address) {
  const name = parseSheetName(address);
  if (name) return context.workbook.worksheets.getItem(name);
  return context.workbook.worksheets.getActiveWorksheet();
}

function darkenHex(hex, amount) {
  amount = amount === undefined ? 0.2 : amount;
  const h = hex.replace("#", "");
  const r = parseInt(h.substring(0, 2), 16);
  const g = parseInt(h.substring(2, 4), 16);
  const b = parseInt(h.substring(4, 6), 16);
  const f = 1 - amount;
  const toHex = (n) => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, "0").toUpperCase();
  return "#" + toHex(r * f) + toHex(g * f) + toHex(b * f);
}

function getAutoMarkerSize(pointCount) {
  if (pointCount <= 500)  return 5;
  if (pointCount <= 2000) return 4;
  return 3;
}

function niceAxisBounds(dataMin, dataMax) {
  if (!isFinite(dataMin) || !isFinite(dataMax) || dataMax <= dataMin) {
    return { min: dataMin, max: dataMax, majorUnit: 1 };
  }
  const range = dataMax - dataMin;
  const roughStep = range / 6;
  const pow10 = Math.pow(10, Math.floor(Math.log10(roughStep)));
  const norm = roughStep / pow10;
  let niceMult;
  if (norm < 1.5)      niceMult = 1;
  else if (norm < 3.5) niceMult = 2;
  else if (norm < 7.5) niceMult = 5;
  else                 niceMult = 10;
  const step = niceMult * pow10;
  const niceMin = Math.floor(dataMin / step) * step;
  const niceMax = Math.ceil(dataMax / step) * step;
  return { min: niceMin, max: niceMax, majorUnit: step };
}

async function resolveLabel(context, fieldId) {
  const input = document.getElementById(fieldId);
  if (labelBindings[fieldId]) {
    const addr = labelBindings[fieldId];
    const sheet = getSheetFromAddress(context, addr);
    const r = sheet.getRange(stripSheet(addr));
    r.load("values");
    await context.sync();
    return String(r.values[0][0] !== undefined && r.values[0][0] !== null ? r.values[0][0] : "");
  }
  return input.value.trim();
}

async function ensureHelperSheet(context) {
  const sheets = context.workbook.worksheets;
  sheets.load("items/name");
  await context.sync();

  let helper = sheets.items.find(s => s.name === HELPER_SHEET);
  if (!helper) {
    helper = sheets.add(HELPER_SHEET);
  } else {
    const used = helper.getUsedRangeOrNullObject();
    used.load("isNullObject");
    await context.sync();
    if (!used.isNullObject) used.clear();
  }
  try { helper.visibility = Excel.SheetVisibility.hidden; } catch (e) {}
  await context.sync();
  return helper;
}

function colLetter(n) {
  let s = "";
  n = n + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function colIndex(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n - 1;
}

/* ============================================================
   Statistics helpers
   ============================================================ */
function statsFor(arr) {
  const nums = arr.filter(v => typeof v === "number" && !isNaN(v));
  const n = nums.length;
  if (n === 0) return { n: 0, min: NaN, max: NaN, mean: NaN, median: NaN, stdev: NaN };
  const sorted = nums.slice().sort((a, b) => a - b);
  const min = sorted[0];
  const max = sorted[n - 1];
  const mean = nums.reduce((s, v) => s + v, 0) / n;
  const median = n % 2 ? sorted[(n - 1) / 2] : 0.5 * (sorted[n / 2 - 1] + sorted[n / 2]);
  const variance = n > 1
    ? nums.reduce((s, v) => s + (v - mean) * (v - mean), 0) / (n - 1)
    : 0;
  const stdev = Math.sqrt(variance);
  return { n, min, max, mean, median, stdev };
}

function fmtNum(v) {
  if (typeof v !== "number" || isNaN(v)) return "";
  if (Math.abs(v) >= 1000) return v.toFixed(1);
  return v.toFixed(2);
}

function mapTrendlineType(t) {
  switch (t) {
    case "linear":      return Excel.ChartTrendlineType.linear;
    case "poly2":       return Excel.ChartTrendlineType.polynomial;
    case "log":         return Excel.ChartTrendlineType.logarithmic;
    case "exp":         return Excel.ChartTrendlineType.exponential;
    case "power":       return Excel.ChartTrendlineType.power;
    default:            return null;
  }
}

function mapMarkerStyle(name) {
  switch (name) {
    case "square":   return Excel.ChartMarkerStyle.square;
    case "diamond":  return Excel.ChartMarkerStyle.diamond;
    case "triangle": return Excel.ChartMarkerStyle.triangle;
    case "circle":
    default:         return Excel.ChartMarkerStyle.circle;
  }
}

/* Helper: apply the desired connector-line state to a series */
function applySeriesLineState(series, wantsLine, color) {
  if (!wantsLine) {
    try { series.format.line.lineStyle = Excel.ChartLineStyle.none; } catch (e) {}
    try { series.format.line.visible = false; } catch (e) {}
    try { series.format.line.weight = 0; } catch (e) {}
  } else {
    try { series.format.line.visible = true; } catch (e) {}
    try { series.format.line.color = color; } catch (e) {}
    try { series.format.line.weight = 1; } catch (e) {}
    try { series.format.line.lineStyle = Excel.ChartLineStyle.continuous; } catch (e) {}
  }
}

/* ============================================================
   Create the chart
   ============================================================ */
async function createChart() {
  const status = document.getElementById("status");
  status.classList.remove("show");

  const outputAddr = document.getElementById("txtOutput").value.trim();
  if (!outputAddr) { showStatus("Please pick an output cell.", "error"); return; }

  const seriesNodes = [...document.querySelectorAll("#seriesList .qs-series")];
  if (seriesNodes.length === 0) { showStatus("Add at least one series.", "error"); return; }

  const specs = seriesNodes.map((node, i) => ({
    name: node.querySelector(".qs-series-name").value.trim() || ("Series " + (i + 1)),
    nameBindAddr: node.querySelector(".qs-series-name").dataset.bindAddress || null,
    xAddr: node.querySelector(".qs-x-range").dataset.address || node.querySelector(".qs-x-range").value,
    yAddr: node.querySelector(".qs-y-range").dataset.address || node.querySelector(".qs-y-range").value,
    color: (node.querySelector(".qs-color-swatch.selected") || {}).dataset
            ? node.querySelector(".qs-color-swatch.selected").dataset.color
            : PALETTE[i % PALETTE.length],
    marker: node.querySelector(".qs-marker").value,
    trendline: node.querySelector(".qs-trendline").value,
    connectLines: node.querySelector(".qs-connect-points").checked
  }));

  for (const s of specs) {
    if (!s.xAddr || !s.yAddr) {
      showStatus('Series "' + s.name + '" is missing X or Y range.', "error");
      return;
    }
  }

  const refSpecs = [...document.querySelectorAll("#refLinesList .qs-refline")]
    .map(n => ({
      label: n.querySelector(".qs-refline-label").value.trim(),
      value: parseFloat(n.querySelector(".qs-refline-value").value),
      color: n.querySelector(".qs-refline-color-btn").dataset.color
    }))
    .filter(r => r.label && !isNaN(r.value));

  const markerSizeOverride = document.getElementById("selMarkerSize").value;
  const filterZeros = document.getElementById("chkFilterZeros").checked;
  const filterThreshold = parseFloat(document.getElementById("txtFilterThreshold").value);
  const showStats = document.getElementById("chkShowStats").checked;

  let statsRow = null;

  try {
    await Excel.run(async (context) => {
      const outputSheet = getSheetFromAddress(context, outputAddr);
      outputSheet.load("name");

      for (const s of specs) {
        if (s.nameBindAddr) {
          const nameSheet = getSheetFromAddress(context, s.nameBindAddr);
          const r = nameSheet.getRange(stripSheet(s.nameBindAddr));
          r.load("values");
          await context.sync();
          s.name = String(r.values[0][0] !== undefined && r.values[0][0] !== null ? r.values[0][0] : s.name);
        }
      }

      const title  = await resolveLabel(context, "txtTitle");
      const xLabel = await resolveLabel(context, "txtXLabel");
      const yLabel = await resolveLabel(context, "txtYLabel");

      /* -------- PRE-PASS -------- */
      const seriesData = [];
      for (const s of specs) {
        const xSheet = getSheetFromAddress(context, s.xAddr);
        const ySheet = getSheetFromAddress(context, s.yAddr);
        const xR = xSheet.getRange(stripSheet(s.xAddr));
        const yR = ySheet.getRange(stripSheet(s.yAddr));
        xR.load(["values", "rowCount"]);
        yR.load(["values", "rowCount"]);
        seriesData.push({ spec: s, xR, yR });
      }
      await context.sync();

      let totalPoints = 0;
      let xMin = Infinity, xMax = -Infinity;
      let yMin = Infinity, yMax = -Infinity;

      seriesData.forEach(sd => {
        const xs = sd.xR.values.map(r => r[0]);
        const ys = sd.yR.values.map(r => r[0]);
        sd.xs = xs;
        sd.ys = ys;

        let fx = xs, fy = ys;
        if (filterZeros) {
          fx = []; fy = [];
          for (let i = 0; i < xs.length; i++) {
            const yv = ys[i];
            if (typeof yv === "number" && !isNaN(yv) && yv > filterThreshold) {
              fx.push(xs[i]);
              fy.push(yv);
            }
          }
        }
        sd.fx = fx;
        sd.fy = fy;
        totalPoints += fy.length;

        for (let i = 0; i < fx.length; i++) {
          const xv = fx[i], yv = fy[i];
          if (typeof xv === "number" && !isNaN(xv)) {
            if (xv < xMin) xMin = xv;
            if (xv > xMax) xMax = xv;
          }
          if (typeof yv === "number" && !isNaN(yv)) {
            if (yv < yMin) yMin = yv;
            if (yv > yMax) yMax = yv;
          }
        }
      });

      refSpecs.forEach(r => {
        if (r.value < yMin) yMin = r.value;
        if (r.value > yMax) yMax = r.value;
      });

      const markerSize = (markerSizeOverride === "auto")
        ? getAutoMarkerSize(totalPoints)
        : parseInt(markerSizeOverride, 10);

      const needsHelper = filterZeros || refSpecs.length > 0;
      let helper = null;
      let helperCol = 0;

      if (needsHelper) helper = await ensureHelperSheet(context);

      if (filterZeros && helper) {
        for (const sd of seriesData) {
          const n = sd.fx.length;
          if (n === 0) continue;
          const xCol = colLetter(helperCol);
          const yCol = colLetter(helperCol + 1);
          const xAddr = HELPER_SHEET + "!" + xCol + "1:" + xCol + n;
          const yAddr = HELPER_SHEET + "!" + yCol + "1:" + yCol + n;
          helper.getRange(xCol + "1:" + xCol + n).values = sd.fx.map(v => [v]);
          helper.getRange(yCol + "1:" + yCol + n).values = sd.fy.map(v => [v]);
          sd.effXAddr = xAddr;
          sd.effYAddr = yAddr;
          helperCol += 2;
        }
        await context.sync();
      } else {
        seriesData.forEach(sd => {
          sd.effXAddr = sd.spec.xAddr;
          sd.effYAddr = sd.spec.yAddr;
        });
      }

      if (refSpecs.length > 0 && helper) {
        const xL = isFinite(xMin) ? xMin : 0;
        const xR = isFinite(xMax) ? xMax : 1;
        refSpecs.forEach(r => {
          const cX = colLetter(helperCol);
          const cY = colLetter(helperCol + 1);
          helper.getRange(cX + "1:" + cX + "2").values = [[xL], [xR]];
          helper.getRange(cY + "1:" + cY + "2").values = [[r.value], [r.value]];
          r.xAddr = HELPER_SHEET + "!" + cX + "1:" + cX + "2";
          r.yAddr = HELPER_SHEET + "!" + cY + "1:" + cY + "2";
          helperCol += 2;
        });
        await context.sync();
      }

      /* -------- Create the chart -------- */
      const firstYSheet = getSheetFromAddress(context, seriesData[0].effYAddr);
      const firstY = firstYSheet.getRange(stripSheet(seriesData[0].effYAddr));

      const chart = outputSheet.charts.add(
        Excel.ChartType.xyscatter,
        firstY,
        Excel.ChartSeriesBy.columns
      );
      chart.name = "AS_" + Date.now();
      lastChartName = chart.name;

      const outCell = outputSheet.getRange(stripSheet(outputAddr));
      chart.setPosition(outCell, outCell);
      chart.width  = 520;
      chart.height = 340;

      const hasTitle = !!(title && title.length);
      chart.title.text = title || "";
      chart.title.visible = hasTitle;
      if (hasTitle) {
        chart.title.format.font.name = "Segoe UI";
        chart.title.format.font.size = 16;
        chart.title.format.font.bold = true;
        chart.title.format.font.color = "#111827";
      }

      const seriesColl = chart.series;
      seriesColl.load("count");
      await context.sync();
      for (let i = seriesColl.count - 1; i >= 0; i--) {
        seriesColl.getItemAt(i).delete();
      }
      await context.sync();

      /* -------- Data series -------- */
      for (const sd of seriesData) {
        const xSheetEff = getSheetFromAddress(context, sd.effXAddr);
        const ySheetEff = getSheetFromAddress(context, sd.effYAddr);
        const xRange = xSheetEff.getRange(stripSheet(sd.effXAddr));
        const yRange = ySheetEff.getRange(stripSheet(sd.effYAddr));

        const series = seriesColl.add(sd.spec.name);
        series.setValues(yRange);
        series.setXAxisValues(xRange);
        series.markerStyle = mapMarkerStyle(sd.spec.marker);
        series.markerSize = markerSize;
        series.markerBackgroundColor = sd.spec.color;
        series.markerForegroundColor = darkenHex(sd.spec.color, 0.25);

        // v1.3.2: apply user's connector preference (initial)
        applySeriesLineState(series, sd.spec.connectLines, sd.spec.color);

        // Trendline
        const tlType = mapTrendlineType(sd.spec.trendline);
        if (tlType !== null) {
          try {
            const tl = series.trendlines.add(tlType);
            if (sd.spec.trendline === "poly2") {
              try { tl.polynomialOrder = 2; } catch (e) {}
            }
            try { tl.displayEquation  = true; } catch (e) {}
            try { tl.displayRSquared = true; } catch (e) {}
            try { tl.format.line.color  = darkenHex(sd.spec.color, 0.4); } catch (e) {}
            try { tl.format.line.weight = 1.5; } catch (e) {}
          } catch (e) {
            console.warn("Trendline failed for " + sd.spec.name + ":", e);
          }
        }

        // v1.3.2: re-apply line preference AFTER trendline (Excel can flip it)
        applySeriesLineState(series, sd.spec.connectLines, sd.spec.color);
      }
      await context.sync();

      /* -------- Reference lines -------- */
      for (const r of refSpecs) {
        const xRange = helper.getRange(stripSheet(r.xAddr));
        const yRange = helper.getRange(stripSheet(r.yAddr));
        const refS = seriesColl.add(r.label);
        refS.setValues(yRange);
        refS.setXAxisValues(xRange);
        try { refS.markerStyle = Excel.ChartMarkerStyle.none; } catch (e) {}
        try { refS.format.line.visible = true; } catch (e) {}
        try { refS.format.line.color   = r.color; } catch (e) {}
        try { refS.format.line.weight  = 1.5; } catch (e) {}
        try { refS.format.line.lineStyle = Excel.ChartLineStyle.dashDot; } catch (e) {}
      }
      await context.sync();

      /* -------- Axes -------- */
      const xAxis = chart.axes.categoryAxis;
      const yAxis = chart.axes.valueAxis;

      xAxis.title.text = xLabel;
      xAxis.title.visible = !!(xLabel && xLabel.length);
      if (xAxis.title.visible) {
        xAxis.title.format.font.name = "Segoe UI";
        xAxis.title.format.font.size = 11;
        xAxis.title.format.font.bold = true;
        xAxis.title.format.font.color = "#374151";
      }
      xAxis.format.font.size = 10;
      xAxis.format.font.color = "#6B7280";

      yAxis.title.text = yLabel;
      yAxis.title.visible = !!(yLabel && yLabel.length);
      if (yAxis.title.visible) {
        yAxis.title.format.font.name = "Segoe UI";
        yAxis.title.format.font.size = 11;
        yAxis.title.format.font.bold = true;
        yAxis.title.format.font.color = "#374151";
      }
      yAxis.format.font.size = 10;
      yAxis.format.font.color = "#6B7280";

      if (isFinite(yMin) && isFinite(yMax) && yMax > yMin) {
        const pad = (yMax - yMin) * 0.05;
        const nb = niceAxisBounds(yMin - pad, yMax + pad);
        try { yAxis.minimum = nb.min; } catch (e) {}
        try { yAxis.maximum = nb.max; } catch (e) {}
        try { yAxis.majorUnit = nb.majorUnit; } catch (e) {}
        console.log("AutoScatter: Y axis ", nb.min, "to", nb.max, "step", nb.majorUnit);
      }

      try {
        yAxis.majorGridlines.visible = true;
        yAxis.majorGridlines.format.line.color = "#E5E7EB";
        yAxis.majorGridlines.format.line.weight = 0.75;
      } catch (e) {}
      try {
        yAxis.minorGridlines.visible = true;
        yAxis.minorGridlines.format.line.color = "#F3F4F6";
        yAxis.minorGridlines.format.line.weight = 0.5;
      } catch (e) {}

      try { chart.chartArea.format.border.lineStyle = Excel.ChartLineStyle.none; } catch (e) {
        try { chart.chartArea.format.border.weight = 0; } catch (e2) {}
      }
      try { chart.plotArea.format.fill.setSolidColor("#FAFBFC"); } catch (e) {}

      const totalLegendItems = specs.length + refSpecs.length;
      if (totalLegendItems > 1) {
        chart.legend.visible = true;
        chart.legend.position = Excel.ChartLegendPosition.bottom;
        chart.legend.format.font.size = 10;
        chart.legend.format.font.color = "#374151";
      } else {
        chart.legend.visible = false;
      }

      await context.sync();
      lastChartSheetName = outputSheet.name;

      if (showStats) {
        statsRow = await writeStatsBlock(context, outputSheet, outputAddr, seriesData);
      }
    });

    let msg = "\u2713 Chart created on " + (lastChartSheetName || "sheet") + ".";
    if (document.getElementById("chkShowStats").checked) {
      msg += statsRow ? (" Stats at row " + statsRow + ".") : " (Stats failed \u2014 see console.)";
    }
    showStatus(msg, "success");
    document.getElementById("btnCopyImage").disabled = false;
  } catch (err) {
    console.error(err);
    showStatus("Failed to create chart: " + err.message, "error");
  }
}

/* ============================================================
   Statistics block
   ============================================================ */
async function writeStatsBlock(context, outputSheet, outputAddr, seriesData) {
  try {
    const localAddr = stripSheet(outputAddr);
    const m = localAddr.match(/^([A-Z]+)(\d+)/);
    if (!m) {
      console.warn("AutoScatter: couldn't parse output address for stats:", outputAddr);
      return false;
    }
    const startColLetter = m[1];
    const startColIdx = colIndex(startColLetter);
    const row = parseInt(m[2], 10);
    const startRow = row + 19;
    const headerCols = 7;
    const endColIdx = startColIdx + headerCols - 1;
    const endColLetter = colLetter(endColIdx);

    const headerAddr = startColLetter + startRow + ":" + endColLetter + startRow;
    console.log("AutoScatter: writing stats header to", headerAddr);
    const headerRange = outputSheet.getRange(headerAddr);
    headerRange.values = [["Series", "N", "Min", "Max", "Mean", "Median", "Std Dev"]];
    try { headerRange.format.font.bold = true; } catch (e) {}
    try { headerRange.format.fill.color = "#F3F4F6"; } catch (e) {}

    const rows = seriesData.map(sd => {
      const ys = (sd.fy && sd.fy.length) ? sd.fy : sd.ys;
      const st = statsFor(ys);
      return [
        sd.spec.name,
        st.n,
        isFinite(st.min)    ? +fmtNum(st.min)    : "",
        isFinite(st.max)    ? +fmtNum(st.max)    : "",
        isFinite(st.mean)   ? +fmtNum(st.mean)   : "",
        isFinite(st.median) ? +fmtNum(st.median) : "",
        isFinite(st.stdev)  ? +fmtNum(st.stdev)  : ""
      ];
    });

    if (rows.length) {
      const dataAddr = startColLetter + (startRow + 1) + ":" + endColLetter + (startRow + rows.length);
      outputSheet.getRange(dataAddr).values = rows;
    }

    await context.sync();
    console.log("AutoScatter: stats written at row", startRow);
    return startRow;
  } catch (err) {
    console.error("AutoScatter stats error:", err);
    return false;
  }
}

/* ============================================================
   Copy chart as image
   ============================================================ */
async function copyChartAsImage() {
  if (!lastChartName || !lastChartSheetName) {
    showToast("Create a chart first.", "error");
    return;
  }

  try {
    let base64 = null;
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(lastChartSheetName);
      const chart = sheet.charts.getItem(lastChartName);
      const img = chart.getImage(1040, 680, Excel.ImageFittingMode.fit);
      await context.sync();
      base64 = img.value;
    });

    if (!base64) {
      showToast("Couldn't get chart image.", "error");
      return;
    }

    const bin = atob(base64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const blob = new Blob([bytes], { type: "image/png" });

    if (navigator.clipboard && window.ClipboardItem) {
      try {
        await navigator.clipboard.write([ new ClipboardItem({ "image/png": blob }) ]);
        showToast("\u2713 Copied to clipboard");
        return;
      } catch (clipErr) {
        console.warn("Clipboard failed, falling back to download:", clipErr);
      }
    }

    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    const ts = new Date().toISOString().replace(/[:.]/g, "-").slice(0, 16);
    a.download = "AutoScatter_" + ts + ".png";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast("\u2713 Downloaded PNG");

  } catch (err) {
    console.error(err);
    showToast("Copy failed: " + err.message, "error");
  }
}

/* ============================================================
   Status + toast
   ============================================================ */
function showStatus(msg, kind) {
  kind = kind || "info";
  const el = document.getElementById("status");
  el.className = "qs-status show " + kind;
  el.textContent = msg;
  if (kind === "success") {
    setTimeout(() => el.classList.remove("show"), 6000);
  }
}

function showToast(msg, kind) {
  const t = document.createElement("div");
  t.className = "qs-toast" + (kind === "error" ? " error" : "");
  t.textContent = msg;
  document.body.appendChild(t);
  setTimeout(() => t.classList.add("hide"), 2000);
  setTimeout(() => { if (t.parentNode) t.parentNode.removeChild(t); }, 2400);
}
