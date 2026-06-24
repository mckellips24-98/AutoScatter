# AutoScatter — Excel Add-In

Build clean, multi-series scatter plots in seconds. Click one cell per column
and AutoScatter auto-extends down to your last row of data.

**Live site:** https://mckellips24-98.github.io/AutoScatter/

---

## Install (Personal Sideload)

1. Download `manifest.xml` from this repo (or use the raw URL).
2. In Excel: **Insert → Get Add-ins → My Add-ins → Upload My Add-in**.
3. Select the `manifest.xml` file.
4. An **AutoScatter** button now lives on the Home tab.

---

## How to Use

1. Click **AutoScatter** on the Home ribbon — task pane opens on the right.
2. Type a chart title, or click the 📍 pin to bind it to a cell.
3. Same for X-axis and Y-axis labels.
4. Click **Pick cell** to choose where the chart should land.
5. For each series:
   - Type a series name (or 📍 bind to a cell).
   - Click **Pick** on the X column — select one cell, we extend to the last used row.
   - Click **Pick** on the Y column — same auto-extend.
   - Choose a color swatch and marker shape.
6. Click **+ Add Series** to plot more datasets on the same chart.
7. Click **Create Chart**. Done.

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| Chart didn't appear | Make sure the output cell is set and at least one series has X + Y picked. |
| X axis looks like numbers, not dates | Your time column needs to be formatted as Date in Excel. Select the column → Home → Number format → Short Date. |
| Ranges of unequal length error | Each series X and Y must have the same number of rows. |
| Task pane is blank after sideload | The hosted files at https://mckellips24-98.github.io/AutoScatter/ may still be deploying — wait 2-3 minutes after enabling GitHub Pages. |

---

## Repo

https://github.com/mckellips24-98/AutoScatter
