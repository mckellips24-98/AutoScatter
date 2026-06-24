/* ============================================================
   AutoScatter — taskpane logic
   ============================================================ */

const PALETTE = [
  "#2563EB", "#DC2626", "#059669", "#D97706",
  "#7C3AED", "#DB2777", "#0891B2", "#65A30D",
  "#EA580C", "#4F46E5", "#0D9488", "#BE185D"
];

const labelBindings = {};
let lastChartName = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    initUI();
  }
});

function initUI() {
  addSeriesRow();
  document.getElementById("btnAddSeries").addEventListener("click", addSeriesRow);
  document.getElementById("btnCreate").addEventListener("click", createChart);
  document.getElementById("btnPickOutput").addEventListener("click", () => pickCellInto("txtOutput"));
  document.querySelectorAll(".qs-bind-btn[data-target]").forEach(btn => {
    btn.addEventListener("click", () => toggleLabelBinding(btn));
  });
}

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

async function resolveLabel(context, fieldId) {
  const input = document.getElementById(fieldId);
  if (labelBindings[fieldId]) {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const r = sheet.getRange(stripSheet(labelBindings[fieldId]));
    r.load("values");
    await context.sync();
    return String(r.values[0][0] !== undefined && r.values[0][0] !== null ? r.values[0][0] : "");
  }
  return input.value.trim();
}

function stripSheet(address) {
  const i = address.indexOf("!");
  return i >= 0 ? address.substring(i + 1) : address;
}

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
    marker: node.querySelector(".qs-marker").value
  }));

  for (const s of specs) {
    if (!s.xAddr || !s.yAddr) {
      showStatus('Series "' + s.name + '" is missing X or Y range.', "error");
      return;
    }
  }

  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();

      for (const s of specs) {
        if (s.nameBindAddr) {
          const r = sheet.getRange(stripSheet(s.nameBindAddr));
          r.load("values");
          await context.sync();
          s.name = String(r.values[0][0] !== undefined && r.values[0][0] !== null ? r.values[0][0] : s.name);
        }
      }

      const title  = await resolveLabel(context, "txtTitle");
      const xLabel = await resolveLabel(context, "txtXLabel");
      const yLabel = await resolveLabel(context, "txtYLabel");

      const firstY = sheet.getRange(stripSheet(specs[0].yAddr));
      const chart = sheet.charts.add(
        Excel.ChartType.xyscatter,
        firstY,
        Excel.ChartSeriesBy.columns
      );
      chart.name = "AS_" + Date.now();
      lastChartName = chart.name;

      const outCell = sheet.getRange(stripSheet(outputAddr));
      chart.setPosition(outCell, outCell);
      chart.width  = 520;
      chart.height = 340;

      chart.title.text = title || "";
      chart.title.format.font.name = "Segoe UI";
      chart.title.format.font.size = 16;
      chart.title.format.font.bold = true;
      chart.title.format.font.color = "#111827";

      const seriesColl = chart.series;
      seriesColl.load("count");
      await context.sync();
      for (let i = seriesColl.count - 1; i >= 0; i--) {
        seriesColl.getItemAt(i).delete();
      }
      await context.sync();

      for (const s of specs) {
        const xRange = sheet.getRange(stripSheet(s.xAddr));
        const yRange = sheet.getRange(stripSheet(s.yAddr));
        const series = seriesColl.add(s.name);
        series.setValues(yRange);
        series.setXAxisValues(xRange);
        series.markerStyle = mapMarkerStyle(s.marker);
        series.markerSize = 5;
        series.markerForegroundColor = s.color;
        series.markerBackgroundColor = s.color;
        try { series.format.line.weight = 0; } catch (e) {}
      }
      await context.sync();

      const xAxis = chart.axes.categoryAxis;
      const yAxis = chart.axes.valueAxis;

      xAxis.title.text = xLabel;
      xAxis.title.format.font.name = "Segoe UI";
      xAxis.title.format.font.size = 11;
      xAxis.title.format.font.bold = true;
      xAxis.title.format.font.color = "#374151";
      xAxis.format.font.size = 10;
      xAxis.format.font.color = "#6B7280";

      yAxis.title.text = yLabel;
      yAxis.title.format.font.name = "Segoe UI";
      yAxis.title.format.font.size = 11;
      yAxis.title.format.font.bold = true;
      yAxis.title.format.font.color = "#374151";
      yAxis.format.font.size = 10;
      yAxis.format.font.color = "#6B7280";

      try { xAxis.numberFormat = "mmm d"; } catch (e) {}

      try {
        chart.chartArea.format.border.color = "#E5E7EB";
        chart.chartArea.format.border.weight = 1;
        chart.plotArea.format.fill.setSolidColor("#FAFBFC");
      } catch (e) {}

      if (specs.length > 1) {
        chart.legend.visible = true;
        chart.legend.position = Excel.ChartLegendPosition.bottom;
        chart.legend.format.font.size = 10;
        chart.legend.format.font.color = "#374151";
      } else {
        chart.legend.visible = false;
      }

      await context.sync();
    });

    showStatus("\u2713 Chart created.", "success");
    document.getElementById("btnCopyImage").disabled = false;
  } catch (err) {
    console.error(err);
    showStatus("Failed to create chart: " + err.message, "error");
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

function showStatus(msg, kind) {
  kind = kind || "info";
  const el = document.getElementById("status");
  el.className = "qs-status show " + kind;
  el.textContent = msg;
  if (kind === "success") {
    setTimeout(() => el.classList.remove("show"), 4000);
  }
}
