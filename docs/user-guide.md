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

DATUM has two parts: the **DATUM add-in** inside PowerPoint and Excel, and **DATUM Desktop**, a small helper on your computer that connects the two, so charts follow Excel as you type. The installer sets up both for your user account. You don't need admin rights, and nothing is installed outside your user folder.

### Windows

1. Open **PowerShell** (Start menu, type *PowerShell*), paste this line and press <kbd>Enter</kbd>:

   ```powershell
   irm https://rasmro.github.io/DATUM/install.ps1 | iex
   ```

   Or download [datum-desktop.zip](https://rasmro.github.io/DATUM/datum-desktop.zip), unzip it and double-click **install.cmd**. If Windows warns about an unknown publisher, click **More info › Run anyway**.
2. Windows asks whether to install a certificate for *DATUM Desktop localhost*. Click **Yes**: Office uses it to open DATUM from your own computer.
3. The installer ends with a checklist. Every line should start with **OK**; a line marked **FIX** says what to do.
4. Restart PowerPoint and Excel. **DATUM** is on the **Home** tab. If it isn't, choose **Home › Add-ins** and pick **DATUM** under *Developer Add-ins* (once per app).

### Mac

1. Open PowerPoint and Excel once, then quit them. macOS creates their add-in folders the first time they run.
2. Open **Terminal** (<kbd>Cmd</kbd>+<kbd>Space</kbd>, type *Terminal*), paste this line and press <kbd>Enter</kbd>:

   ```bash
   curl -fsSL https://rasmro.github.io/DATUM/install.sh | bash
   ```

3. Enter your Mac password when asked; this trusts the DATUM certificate. If macOS asks whether Terminal may access data from other apps, click **Allow**; this is how DATUM adds itself to PowerPoint and Excel.
4. The installer ends with a checklist. Every line should start with **OK**; a line marked **FIX** says what to do.
5. Open PowerPoint. The first time, choose **Home › Add-ins** and pick **DATUM** under *Developer Add-ins*. After that, **DATUM** is on the **Home** tab. Do the same once in Excel.

Use your company's install link instead of `rasmro.github.io/DATUM` if it has its own build (for example with the company theme).

### Without installing anything

In **PowerPoint on the web**, or if your IT team adds DATUM for everyone (they upload one file in the Microsoft 365 admin center), DATUM works without DATUM Desktop. Download the add-in file from the [install page](https://rasmro.github.io/DATUM/) and, in PowerPoint on the web, choose **Home › Add-ins › More add-ins › My add-ins › Upload my add-in**. Charts can still be linked to Excel, but they update when you click **Update** rather than as you type (see [Without DATUM Desktop](#without-datum-desktop)).

### Checking and removing

- To check that DATUM Desktop is running, open [https://localhost:32886](https://localhost:32886) in your browser. The page says *DATUM Desktop is running*. It starts by itself when you sign in.
- To check the whole setup, run the installer again: it is safe to repeat and ends with the same checklist.
- To remove DATUM: on Windows, run **uninstall.cmd** in `%LOCALAPPDATA%\DATUM`. On a Mac, run `bash ~/Library/Application\ Support/DATUM/uninstall.sh` in Terminal. Both remove the add-in, the certificate and the startup entry. Your presentations and charts are not affected.

## Your first chart

<img src="images/guide-home.png" alt="The DATUM pane: chart gallery, paste box and the data links of this presentation" width="300" align="right">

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

With DATUM Desktop, a linked chart follows its Excel cells: type a number in Excel and the chart in PowerPoint changes. When the workbook isn't open, DATUM reads the saved file, so saving the workbook is enough. Pick whichever way of starting fits how you work.

### A. Start in Excel: Send to PowerPoint

<img src="images/guide-excel.png" alt="DATUM in Excel" width="300" align="right">

1. Save your workbook (DATUM needs its file name).
2. In Excel, open **Home › DATUM** and select your data: categories in the first row, one series per row.
3. Pick a chart type and click **Send to PowerPoint**.

The chart appears on the slide you are working on (DATUM must be open in PowerPoint). It stays linked to those cells. DATUM gives them a name in Excel (e.g. `DATUM_c_75b71f`), so the link still works when you insert rows or columns. The Excel pane lists all linked cell blocks; **Select** jumps to one.

<br clear="right">

### B. Start in PowerPoint: Edit in Excel

1. Select the chart and open the **Data** tab.
2. Click **Edit in Excel**. DATUM saves the numbers as a workbook next to your presentation, links the chart to it and opens it in Excel.
3. Change the numbers in Excel. The chart follows.

### C. Link a workbook you already have

In the **Data** tab, click **Link Excel file…**, choose the workbook, then choose a named range or a sheet and cell range.

### Live or on request

Every linked chart shows a coloured dot:

| Dot | Meaning |
| --- | --- |
| Green | Live: the workbook is open in Excel and the chart follows it as you type. |
| Blue | From the saved workbook: the chart updates whenever the workbook is saved. |
| Orange | New numbers are waiting, because automatic updates are off for this chart. Click **Update**. |
| Red | The workbook wasn't found (moved or renamed). Click **Link Excel file…** to choose it again. |

Automatic updates are on by default. To check new numbers before they reach the slide, turn off **Update automatically** in the chart's **Data** tab (or **Auto** in the list below). New numbers then wait until you click **Update**.

With no chart selected, the DATUM start page lists every linked chart in the presentation, with buttons to update it, open its workbook (**Open**) or jump to it (**Show**).

Links keep working while the DATUM pane is closed: once a presentation or workbook has linked charts, PowerPoint and Excel load DATUM in the background whenever you open it.

### Without DATUM Desktop

In PowerPoint on the web, or with the add-in file alone, Excel and PowerPoint can't talk to each other directly:

- In Excel, **Copy chart for PowerPoint** takes the place of Send to PowerPoint. In PowerPoint, click **Paste from Excel** in DATUM and press <kbd>Ctrl</kbd>+<kbd>V</kbd>.
- To update, save the workbook in Excel, then select the chart in PowerPoint and click **Update from Excel**. DATUM may ask you to pick the workbook. With no chart selected, **Update all** updates every linked chart.
- **Export to Excel…** takes the place of Edit in Excel.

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

**Does updating a chart change the rest of my slide?**
No. DATUM redraws only the chart, in the same place and stacking order, and keeps any size or position you gave it. Pie and area charts are the exception: PowerPoint's add-in interface can't draw their curved shapes directly, so DATUM updates them by replacing the slide with an identical copy (content and notes are kept).

**Is my data sent anywhere?**
No. DATUM runs inside PowerPoint and Excel on your computer. DATUM Desktop accepts connections only from your own computer, and only from DATUM's own pages. The installer downloads DATUM and Node.js (which runs DATUM Desktop) once. There is no account and no tracking.

**The workbook is on OneDrive or SharePoint. Can I link it?**
Yes. DATUM Desktop finds the copy that the OneDrive app syncs to your computer, so the link also works for colleagues who sync the same library.

**Does DATUM Desktop need to run all the time?**
It starts by itself when you sign in and uses almost no memory or processor time. If it isn't running, DATUM still works, but linked charts update only when you click **Update from Excel**.

**What does the installer change on my computer?**
It adds a folder (`%LOCALAPPDATA%\DATUM` on Windows, `~/Library/Application Support/DATUM` on a Mac), a certificate for `localhost` that only your user account trusts, the DATUM add-in in PowerPoint and Excel, and a startup entry. The uninstaller removes all of it.

**DATUM doesn't appear in PowerPoint, or its pane shows an error.**
1. Run the installer again. It is safe to run it more than once, and it ends with a checklist: fix every line marked **FIX**.
2. Quit PowerPoint and Excel completely and start them again.
3. Choose **Home › Add-ins** and look for DATUM under *Developer Add-ins*. Pick it once; after that it is on the **Home** tab.
4. On Windows, if DATUM still doesn't show, quit Office, delete the contents of `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef`, then start PowerPoint again. This clears Office's add-in cache.
5. On a work or school account, your organisation may block add-ins that aren't deployed by IT. The checklist mentions it when it finds such a policy. Ask IT to deploy DATUM (see [Without installing anything](#without-installing-anything)) or to allow it.

**macOS asks whether "node" may access a folder.**
DATUM Desktop runs on Node.js. It reads the workbooks your charts are linked to, so macOS asks once per protected folder (Documents, Desktop, OneDrive). Click **Allow**.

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
