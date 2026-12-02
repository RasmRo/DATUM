# DATUM user guide

DATUM adds data-driven charts to PowerPoint: columns, bars, waterfalls, lines, areas, pies, Mekko and Gantt charts. You type or paste the numbers, DATUM draws the chart in your company's colours, and the chart stays linked to Excel if you want it to.

No programming is needed for anything in this guide.

- [Install](#install)
- [Your first chart](#your-first-chart)
- [Entering data](#entering-data)
- [Formatting](#formatting)
- [Working with Excel](#working-with-excel)
- [Changing a chart later](#changing-a-chart-later)
- [Company colours and fonts](#company-colours-and-fonts)
- [Questions and answers](#questions-and-answers)

## Install

Ask your IT team to add DATUM for you. They upload one file in the Microsoft 365 admin center, and DATUM then appears in PowerPoint and Excel on Windows, Mac and the web.

To install it yourself, open the DATUM install page ([rasmro.github.io/DATUM](https://rasmro.github.io/DATUM/) for the public build, or your company's own link), download the add-in file and follow the steps for your computer.

Once installed, DATUM is under **Home › DATUM › Charts** in PowerPoint (and in Excel).

## Your first chart

<img src="images/guide-home.png" alt="The DATUM pane: chart gallery and paste box" width="300" align="right">

1. Open the DATUM pane: **Home › DATUM › Charts**.
2. Pick a chart type. DATUM shows a sample chart with sample numbers.
3. Replace the sample numbers with yours: type them into the datasheet, or paste them from Excel.
4. Click **Insert chart** (or press <kbd>Ctrl</kbd>+<kbd>Enter</kbd>).

The chart appears on the current slide. Move and resize it like any other picture or shape.

**Quickest way:** copy a block of cells in Excel, click **Paste from Excel** in the DATUM pane and press <kbd>Ctrl</kbd>+<kbd>V</kbd>. DATUM builds a column chart from it, and you can switch the chart type in **Format**.

<br clear="right">

## Entering data

<img src="images/guide-data.png" alt="The Data tab with an Excel link and the datasheet" width="300" align="right">

The **Data** tab works like a small spreadsheet:

- **Layout:** categories (e.g. years) across the top row, one row per series (e.g. regions or products).
- **Type** in any cell. <kbd>Enter</kbd> moves down, <kbd>Tab</kbd> moves right.
- **Paste** a block of cells copied from Excel into the grid to replace all the data at once.
- **Add** rows and columns with **+ Series** and **+ Category**.
- **Delete** a row or column: point at its name and click the small **×**.
- **Leave a cell empty** to leave a gap.

**Waterfalls:** the first number is the starting bar and the following numbers are the ups and downs. Type `e` (or `=`) for a total bar, which adds up everything before it.

**Gantt charts:** one row per task with a start and an end date. Leave the end empty for a milestone (a diamond).

<br clear="right">

## Formatting

Everything about the look of a chart is in the **Format** tab. The preview updates instantly.

<img src="images/guide-format.png" alt="Labels and number format settings" width="300" align="right">

| Section | What you can change |
| --- | --- |
| **Chart** | Chart type (column, horizontal bar, line, area, waterfall, Mekko, pie, Gantt); stacked, clustered or 100%; bar width; text size; dots on lines |
| **Title and notes** | Title, subtitle (usually the unit, e.g. "EUR m") and a footnote (e.g. "Source: Annual report") |
| **Labels and numbers** | Show values, totals and percentages; prefix (`$`) and suffix (`m`); decimal places; divide by thousands, millions or billions; negative numbers as −5 or (5) |
| **Axes and legend** | Value axis, gridlines, category labels and the baseline, each on or off; a fixed minimum and maximum; legend at the top, bottom, right or off |
| **Colours** | A colour per series (or per slice, for pies), from your company palette or any custom colour. On column charts, **Line** shows a series as a line over the columns (e.g. margin over revenue) |
| **Annotations** | CAGR arrows, difference arrows and dashed target lines |

**Example:** your data is in euros, e.g. 1,480,000. Set **Divide by** to *Millions*, decimals to *0.0* and suffix to *m*: labels show *1.5m*.

<br clear="right">

<img src="images/guide-axes.png" alt="Axis and legend settings" width="300" align="right">

**Switching the chart type** keeps your numbers, titles and number format. Pies and waterfalls show only the first series. Switch back, and the other series return.

<br clear="right">

### Colouring a single bar

<img src="images/guide-colour.png" alt="Clicking a bar opens a colour picker" width="300" align="right">

Click any bar, segment, point or pie slice in the preview to give it its own colour, e.g. to highlight the current year. **Reset** returns it to the series colour.

Clicking a line or an area changes the colour of the whole series.

<br clear="right">

## Working with Excel

DATUM keeps charts and Excel in sync in both directions. Pick whichever way fits how you work.

### A. Start in Excel

<img src="images/guide-excel.png" alt="DATUM in Excel" width="300" align="right">

1. Save your workbook (DATUM needs its file name).
2. In Excel, open **Home › DATUM › Charts** and select your data: categories in the first row, one series per row.
3. Pick a chart type and click **Copy chart for PowerPoint**.
4. In PowerPoint, open DATUM, click **Paste from Excel** and press <kbd>Ctrl</kbd>+<kbd>V</kbd>. Then click **Insert chart**.

The chart is now linked to those cells. DATUM gives them a name in Excel (e.g. `DATUM_c_75b71f`), so the link still works when you insert rows or columns. The Excel pane lists all linked cell blocks; **Select** jumps to one.

<br clear="right">

### B. Start in PowerPoint

1. Select the chart and open the **Data** tab.
2. Click **Export to Excel…** and save the workbook. The chart is now linked to it.
3. Open that workbook in Excel and change the numbers.

### C. Link a workbook you already have

In the **Data** tab, click **Link Excel file…**, choose the workbook, then choose a named range or a sheet and cell range.

### Updating after a change in Excel

1. In Excel, change the numbers and **save** the workbook (<kbd>Ctrl</kbd>+<kbd>S</kbd>).
2. In PowerPoint, select the chart, click **Update from Excel**, then **Update chart**.

To update every linked chart in the presentation at once, deselect all charts. The DATUM start page lists them; click **Update all**.

Depending on your Office version, DATUM may ask you to pick the workbook again the first time you update. It remembers the choice where Office allows it.

### Copying numbers into Excel

**Copy data** in the **Data** tab copies the datasheet. Paste it into any Excel sheet with <kbd>Ctrl</kbd>+<kbd>V</kbd>.

## Changing a chart later

- **Select the chart** on the slide. DATUM opens it, ready to edit.
- Make your changes, then click **Update chart**. The chart keeps its position and size.
- **Revert** (top of the pane) discards changes you have not applied yet.
- The **Advanced** tab shows the chart as text (JSON). You won't need it; it is there for power users and AI assistants.

## Company colours and fonts

DATUM uses your company theme: fonts, colours and number format (e.g. `1.234,5` or `1,234.5`). Your IT team sets it up once, and every new chart uses it.

To use a different theme in one presentation, click the palette icon at the top of the DATUM pane and load a theme file. All DATUM charts in the presentation change at once.

## Questions and answers

**Can colleagues without DATUM see my charts?**
Yes. Charts are normal PowerPoint shapes, so they look the same everywhere, including on phones and in PDFs. Colleagues need DATUM only to edit the data.

**Can I change a chart by hand, like recolouring a shape?**
You can, but DATUM redraws the chart from its data the next time you click **Update chart**, and hand edits are lost. Use the **Format** tab instead. Don't ungroup a chart: an ungrouped chart is no longer editable in DATUM.

**Why does the slide flicker when I update a chart?**
PowerPoint only lets add-ins draw this kind of chart by replacing the slide with an identical copy. Your slide content and notes are kept. Undo (<kbd>Ctrl</kbd>+<kbd>Z</kbd>) works, but it treats the update as a slide change.

**Is my data sent anywhere?**
No. DATUM runs entirely inside PowerPoint and Excel on your computer. It has no server, no account and no tracking.

**The workbook is on OneDrive or SharePoint. Can I link it?**
Yes, if the file is synced to your computer (the OneDrive app does this). Choose the synced copy when DATUM asks for the file.

**Which chart for what?**

| You want to show | Use |
| --- | --- |
| Values over time, several parts adding up to a total | Stacked column |
| Comparing a few series side by side | Clustered column |
| Shares that add up to 100% | 100% column, or a pie for a single split |
| A ranking or long category names | Bar (horizontal) |
| How you got from one number to another (e.g. last year's profit to this year's) | Waterfall |
| Trends over many periods | Line |
| Market size and share at the same time | Mekko |
| A project plan | Gantt |
