# DATUM user guide

DATUM adds data-driven charts to PowerPoint: columns, bars, waterfalls, lines, areas, pies, Mekko and Gantt charts. You type or paste the numbers, DATUM draws the chart in your company's colours, and the chart stays linked to Excel if you want it to.

No programming is needed for anything in this guide.

<p align="center"><img src="marketing/chart-types.png" alt="Chart types DATUM draws: stacked columns, waterfall, Mekko, bars, lines, doughnut, columns with a line, Gantt" width="820"></p>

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
   irm https://datum.aqentra.ai/install.ps1 | iex
   ```

   Or download [datum-desktop.zip](https://github.com/aqentra-ai/DATUM/releases/latest/download/datum-desktop.zip), unzip it and double-click **install.cmd**. If Windows warns about an unknown publisher, click **More info › Run anyway**.
2. Windows asks whether to install a certificate for *DATUM Desktop localhost*. Click **Yes**: Office uses it to open DATUM from your own computer.
3. The installer ends with a checklist. Every line should start with **OK**; a line marked **FIX** says what to do.
4. Restart PowerPoint and Excel. DATUM has its own **DATUM** tab: next to **Home** in PowerPoint, at the end of the ribbon in Excel. If it isn't there, choose **Home › Add-ins** and pick **DATUM** under *Developer Add-ins* (once per app).

### Mac

1. Open PowerPoint and Excel once, then quit them. macOS creates their add-in folders the first time they run.
2. Open **Terminal** (<kbd>Cmd</kbd>+<kbd>Space</kbd>, type *Terminal*), paste this line and press <kbd>Enter</kbd>:

   ```bash
   curl -fsSL https://datum.aqentra.ai/install.sh | bash
   ```

3. Enter your Mac password when asked; this trusts the DATUM certificate. If macOS asks whether Terminal may access data from other apps, click **Allow**; this is how DATUM adds itself to PowerPoint and Excel.
4. The installer ends with a checklist. Every line should start with **OK**; a line marked **FIX** says what to do.
5. Open PowerPoint. The first time, choose **Home › Add-ins** and pick **DATUM** under *Developer Add-ins*. After that, DATUM has its own **DATUM** tab. Do the same once in Excel.

Use your company's install link instead of `datum.aqentra.ai` if it has its own build (for example with the company theme).

### Without installing anything

In **PowerPoint on the web**, or if your IT team adds DATUM for everyone (they upload one file in the Microsoft 365 admin center), DATUM works without DATUM Desktop. Download the add-in file from the [install page](https://datum.aqentra.ai/) and, in PowerPoint on the web, choose **Home › Add-ins › More add-ins › My add-ins › Upload my add-in**. Charts can still be linked to Excel, but they update when you click **Update** rather than as you type (see [Without DATUM Desktop](#without-datum-desktop)).

### Checking and removing

- To check that DATUM Desktop is running, open [https://localhost:32886](https://localhost:32886) in your browser. The page says *DATUM Desktop is running*. It starts by itself when you sign in.
- To check the whole setup, run the installer again: it is safe to repeat and ends with the same checklist.
- To remove DATUM: on Windows, run **uninstall.cmd** in `%LOCALAPPDATA%\DATUM`. On a Mac, run `bash ~/Library/Application\ Support/DATUM/uninstall.sh` in Terminal. Both remove the add-in, the certificate and the startup entry. Your presentations and charts are not affected.

## Your first chart

<img src="images/guide-home.png" alt="The DATUM pane: chart gallery, paste box and the data links of this presentation" width="300" align="right">

1. On the **DATUM** tab, click **New chart** and pick a type. The chart appears on the current slide with sample numbers, and the DATUM pane opens next to it.
2. Replace the sample numbers with yours in the pane's **Data** tab: type them, or paste a block of cells from Excel.

The chart on the slide follows every change as you make it: there is no button to apply them. Move and resize the chart like any other shape.

**Quickest way:** in Excel, select the cells and click **Copy chart** in DATUM, then press <kbd>Ctrl</kbd>+<kbd>V</kbd> in PowerPoint. The chart is pasted like any shape, in your presentation's colours, and follows the cells from then on (see [Working with Excel](#working-with-excel)).

<br clear="right">

### The DATUM tab

| Button | What it does |
| --- | --- |
| **New chart** | Inserts a chart of the type you pick |
| **Elements** | Turns the legend, value axis, gridlines, value labels, totals, CAGR, difference arrow or value line on or off for the selected chart |
| **Update** | Takes new numbers from Excel into all linked charts |
| **Data links** | Lists the charts in this presentation that are linked to Excel |
| **Theme** | Company colours and fonts |
| **Save as default** | New charts of the selected chart's kind start with its look (see [Your own default design](#your-own-default-design)) |

To edit a chart, click it on the slide: the DATUM pane opens with it.

**Light or dark pane.** The DATUM pane is dark when Office is (File › Account › Office Theme). The moon and sun button at the top of the pane switches it to dark or light for good.

## Entering data

<img src="images/guide-data.png" alt="The Data tab with an Excel link and the datasheet" width="300" align="right">

The **Data** tab works like a small spreadsheet:

- **Layout:** categories (e.g. years) across the top row, one row per series (e.g. regions or products).
- **Type** in any cell. <kbd>Enter</kbd> moves down, <kbd>Tab</kbd> moves right.
- **Paste** a block of cells copied from Excel into the grid to replace all the data at once.
- **Add** rows and columns with **+ Series** and **+ Category**.
- **Delete** a row or column: point at its name and click the small **×**.
- **Leave a cell empty** to leave a gap.
- **Numbers and dates** are typed the way your computer writes them (Windows region settings), e.g. `1.234,5` on a German computer. **Theme › Number format** changes it for the presentation.

**Waterfalls:** the first number is the starting bar and the following numbers are the ups and downs. Type `e` (or `=`) for a total bar, which adds up everything before it.

**Gantt charts:** one row per task with a start and an end date. Leave the end empty for a milestone (a diamond).

<br clear="right">

## Formatting

<img src="images/guide-colour.png" alt="Clicking a bar in the preview opens a small menu" width="300" align="right">

**Click what you want to change.** In the chart preview at the top of the DATUM pane, click (or right-click) any part of the chart: a bar, a label, an axis, the legend, the title. A small menu opens with what you can change there, and the slide follows at once. Press <kbd>Esc</kbd> or click elsewhere to close it.

| Click on | What you can change |
| --- | --- |
| A bar, segment, point or slice | Its own colour (e.g. to highlight the current year) or the series colour; its value; labels on or off; for a line, its width and pattern (e.g. dashed for a forecast); on column charts, **As line** draws the series as a line over the columns, and a line can go on the **Right axis**; **+ CAGR**, **+ Difference**, **+ Step** or **+ Line here** starting at this column; **Cut this bar** for one bar much taller than the rest |
| A value label or total | **Show**: the **Value**, its share in **%** or **Both** (`12 (40%)`); number format: prefix (`$`), decimals, suffix (`m`), divide by thousands, millions or billions, negative numbers as −5 or (5); hide all labels or totals, or **Hide this one** (**Show hidden** brings them back) |
| The value axis or a gridline | Axis and gridlines on or off; axis title; a fixed minimum and maximum; **Scale** linear or logarithmic (clustered columns and lines); an **axis break**: **Auto** cuts the tallest column short (or, with columns of similar height, starts the axis just below the shortest), or type where it starts and ends |
| The right (secondary) axis | Its title; back to the left axis |
| A category label or the baseline | Rename the category; labels and baseline on or off; axis title |
| The legend | **Off** (no names at all), top, bottom, right, **Beside** (each series named next to it instead: lines and areas at their ends, stacked columns at the last column, slices of a pie next to the slice, Mekko segments beside the last column) or **Free** (wherever you drag it); **Per row**: how many entries side by side (1 lists them one below the other) |
| The middle of a doughnut or pie | A text of your own (e.g. *Revenue 2025*) and **Total**, the sum of all slices, shown as the value, as 100% or both; with a text too, the total is on top and the text under it. A pie gets a disc in its middle to make room |
| The title, subtitle, footnote or an axis title | Change or remove the text |
| A CAGR arrow, difference arrow or value line | Where it starts and ends, or its value and label; remove it |
| An empty part of the chart | Title and unit; legend, labels, totals, value axis and gridlines on or off; add a CAGR, a difference, a value line, axis titles or a footnote |
| A step arrow | Where it starts and ends; **Auto** puts it back beside its target after you dragged it; remove it |

The menus only offer what the chart can show: totals for stacked charts, value lines where there is a value axis in your units, a fixed minimum and maximum except on 100% charts, and so on. Numbers for the axis (minimum, maximum, break) are typed as the labels show them: in millions when the labels are in millions.

**Value, % or both.** Labels and totals can show the value, its share in % or both, e.g. `30 (75%)`. A segment's share is of its column; with one series, a bar's share is of the series' total; a total's share is of all columns together; a slice's share is of the whole pie. Set it under **Format › Labels and numbers** (**Labels show**, **Totals show**) or in the menu of a label or total.

**The look of one element.** Menus for lines (baseline, gridlines, connectors, arrows) and text (axis labels, legend, titles, labels) end with a **Line** or **Text** row. For lines, make them thicker or thinner (**−** / **+**), solid, dashed (**- -**) or dotted (**···**), and pick a colour. For text, change the size and colour, or make it bold. **All** changes every element of the kind (all category labels), **This one** only the one you clicked (e.g. bold *2025*). **Reset** goes back to the theme's look.

**Use as default** makes the look the standard: every chart in the presentation changes, and new presentations on this computer start with it.

**Lines in the Format tab.** Under **Format › Colours**, a line series has its width, pattern and markers under its colour (**Chart markers** uses the chart's). **Format › Chart › Markers** sets the markers of all lines: none, circle, square, diamond or triangle, and their size. **Format › Lines** has width, pattern and colour for each kind of line the chart draws: baseline, gridlines, connectors between stacked columns, annotation arrows.

**Delete a single element:** select it and click **Hide this one** (or **Hide** for all of its kind), e.g. one total of a stacked chart.

### Your own default design

Made a chart look just right? Click **Save as default design** (at the top of the **Format** tab, under **⋯**, or **DATUM › Save as default**). New charts of the same kind (e.g. stacked columns, or horizontal bars) then start with its labels, number format, legend, axes, colours and element styles, also charts made by AI assistants. The data, titles and annotations stay with each chart. DATUM then offers to **Apply to the other charts** of that kind in the presentation. The design is kept in the presentation and on this computer, for new presentations.

The menus are in the pane's preview because PowerPoint doesn't let add-ins add to the right-click menu of shapes on a slide. For the most common switches you don't need the pane at all: select the chart and use **DATUM › Elements**.

**Drag in the preview.** Drag the end of a CAGR, difference or step arrow to another column; drag its label to move the whole arrow. Drag a step arrow sideways to show it elsewhere along the chart. Drag a value line up or down (on bar charts, left or right). They snap to the columns and to round values. Drag the legend anywhere. A click without moving still opens the menu. The legend and step arrows can also be dragged on the slide (see [Changing a chart later](#changing-a-chart-later)).

**Step arrows** show the change from one level to another: from a whole column, or one segment of it, to any other, e.g. from *Core* in 2021 to the top of 2023. In the pane's preview, right-click the bar it starts at, click **+ Step**, then click the bar or segment it goes to (<kbd>Esc</kbd> cancels). Or add it under **Format › Annotations › + Step** and pick both ends there. In 100% charts the change is in percentage points. (The right-click menu is the preview's: PowerPoint's own right-click menu on the slide has no DATUM entries.)

**Very different sizes.** When one bar dwarfs the rest, **Cut this bar** breaks the value axis so the others get room; the bar is drawn with a gap. For values across several powers of ten, a **logarithmic** scale. For a second unit (a margin in % over revenue in EUR), draw the series as a line and put it on the **Right axis**.

**Example:** your data is in euros, e.g. 1,480,000. Click a label, set **Divide by** to *Millions*, decimals to *1* and suffix to *m*: labels show *1.5m*.

<br clear="right">

**The chart type** is at the top of the pane: column and bar (each stacked, clustered or 100%), line, area, waterfall, Mekko, pie, doughnut and Gantt. Switching keeps your numbers, titles and number format. Pies and waterfalls show only the first series. Switch back, and the other series return.

<img src="images/guide-format.png" alt="Labels and number format settings" width="300" align="right">

**The Format tab** has every setting in one place, including the few the menus don't: bar width, text size and dots on lines.

| Section | What you can change |
| --- | --- |
| **Chart** | Gap between columns (and, for clustered columns, between the columns of one group); text size; dots on lines |
| **Title and notes** | Title, subtitle (usually the unit, e.g. "EUR m") and a footnote (e.g. "Source: Annual report") |
| **Labels and numbers** | Show values, totals and percentages; prefix and suffix; decimal places; divide by thousands, millions or billions; negative numbers |
| **Axes and legend** | Value axis, gridlines, category labels and the baseline, each on or off; axis titles (also of the right axis); a fixed minimum and maximum; linear or logarithmic scale; an axis break; legend position and entries per row |
| **Colours** | A colour per series (or per slice, for pies), from your company palette or any custom colour |
| **Annotations** | Totals (on a pie or doughnut: the total in the middle); CAGR arrows, difference arrows, step arrows (from, to, and **Auto** to put a dragged one back) and dashed value lines |

<br clear="right">

## Working with Excel

With DATUM Desktop, a linked chart follows its Excel cells: type a number in Excel and the chart in PowerPoint changes. When the workbook isn't open, DATUM reads the saved file, so saving the workbook is enough.

<p align="center"><img src="marketing/excel-live.gif" alt="Typing in Excel: the waterfall chart in PowerPoint changes as each value is entered" width="760"></p>

A chart is linked to one block of cells, not to a whole sheet or workbook, so one sheet can hold the data of many charts. The pane shows the link as the workbook and its cells, e.g. *Sales.xlsx · Data!B2:F6*. Pick whichever way of starting fits how you work.

### A. Start in Excel: Copy chart, then Ctrl+V

<img src="images/guide-excel.png" alt="DATUM in Excel" width="300" align="right">

1. Save your workbook (DATUM needs its file name).
2. Select your data: categories in the first row, one series per row. A title in the row above (text in its first cell only) becomes the chart title.
3. On the **DATUM** tab, click **Copy chart** and pick a chart type. Or right-click the cells and choose **DATUM chart** › a chart type, or click **Copy chart** in the DATUM pane. Selecting any cell of a linked block shows its chart in the pane.
4. In PowerPoint, go to the slide and press <kbd>Ctrl</kbd>+<kbd>V</kbd>. The chart is pasted like any shape and takes your presentation's colours, fonts and your default design.

**Send to PowerPoint** in the pane is the other way: the chart then waits in PowerPoint for you to **click an empty placeholder**, or draw a box with **Insert › Shapes**, and takes its place and size. If PowerPoint isn't open yet, it waits there for 15 minutes. Sending cells that are already linked updates their chart.

**The frame around linked cells.** The chart stays linked to exactly those cells. DATUM gives them a name in Excel, so the link still works when you insert rows or columns, and draws a blue frame around them. Inside it, the cells are tinted by what they are to the chart:

| Tint | Cells |
| --- | --- |
| Yellow | The chart title |
| Blue | The categories (column names) |
| Green | The series names |
| Light blue | The values |

The tints are conditional formats: your own formatting stays underneath, and **Show what the cells are** in the DATUM pane turns them off.

- **Change the cells:** select the frame and drag its corners or edges, like a window. It snaps to the cells, and the chart follows the new cells. Empty rows and columns you take in become empty series and categories, ready to fill in. <kbd>Ctrl</kbd>+<kbd>Z</kbd> right after takes the frame back.
- **Unlink:** select the frame and press <kbd>Delete</kbd>. The chart in PowerPoint keeps its last numbers and no longer follows the cells. <kbd>Ctrl</kbd>+<kbd>Z</kbd> or **Undo** in the DATUM pane links them again. After 20 seconds DATUM removes the cells' name and tints.

**DATUM › Data links** in Excel lists every linked block in the workbook, and for each the presentations, slides and charts it feeds (● marks a presentation that is open). Click a block to select its cells.

**The same chart in several presentations.** Copy the cells' chart again and paste it into the other presentation (or copy the chart from one presentation to the other). All copies follow the cells.

<br clear="right">

### B. Start in PowerPoint: Edit in Excel

1. Select the chart and open the **Data** tab.
2. Click **Edit in Excel**. DATUM puts the numbers into the presentation's data workbook (*&lt;presentation name&gt; data.xlsx*, next to the presentation), links the chart to them and opens the workbook in Excel. Each chart gets its own block of cells with its title above it, below the blocks already there, so one workbook holds the data of the whole presentation.
3. Change the numbers in Excel. The chart follows.

### C. Link a workbook you already have

In the **Data** tab, click **Link file…** and choose the workbook. Then pick the sheet and type the cells, e.g. *B2:F6*, or pick a block that is already linked.

### Live or on request

Every linked chart shows a coloured dot:

| Dot | Meaning |
| --- | --- |
| Green | Live: the workbook is open in Excel and the chart follows it as you type. |
| Blue | From the saved workbook: the chart updates whenever the workbook is saved. |
| Orange | New numbers are waiting, because automatic updates are off for this chart. Click **Update**. |
| Red | The workbook wasn't found (moved or renamed). Click **Link file…** to choose it again. |

Automatic updates are on by default. To check new numbers before they reach the slide, turn off **Auto-update** in the chart's **Data** tab. New numbers then wait until you click **Update**. Area charts always wait for **Update**: PowerPoint redraws them by replacing their slide, which DATUM doesn't do while you type in Excel.

**DATUM › Data links** (and the DATUM pane when no chart is selected) lists every linked chart in the presentation with its slide, workbook and folder. Click one to go to it. **Update** appears next to charts with new numbers waiting.

**DATUM › Update** brings every linked chart up to date with its workbook. It asks first: **Update all**, **Choose…** or **Cancel**. **Choose…** opens the Data links list with a box next to each chart: tick the ones you want and click **Update selected**.

Links keep working while the DATUM pane is closed: once a presentation or workbook has linked charts, PowerPoint and Excel load DATUM in the background whenever you open it.

### Without DATUM Desktop

In PowerPoint on the web, or with the add-in file alone, Excel and PowerPoint can't talk to each other directly:

- In Excel, **Copy chart for PowerPoint** copies the chart as data. In PowerPoint, click **Paste from Excel** in DATUM and press <kbd>Ctrl</kbd>+<kbd>V</kbd>.
- To update, save the workbook in Excel, then select the chart in PowerPoint and click **Update from Excel**. DATUM may ask you to pick the workbook. With no chart selected, **Update all** updates every linked chart.
- **Export…** in the **Data** tab takes the place of Edit in Excel.

### Copying numbers into Excel

**Copy** in the **Data** tab copies the datasheet. Paste it into any Excel sheet with <kbd>Ctrl</kbd>+<kbd>V</kbd>.

## Changing a chart later

- **Click the chart** on the slide. The DATUM pane opens with it, ready to edit. Click elsewhere on the slide and the pane goes back to the overview.
- Every change goes to the slide as you make it. The chart keeps its position and size, stays selected, and stays open in the pane while you work on its slide.
- **Undo:** the arrows **↶** and **↷** at the top of the pane, or <kbd>Ctrl</kbd>+<kbd>Z</kbd> and <kbd>Ctrl</kbd>+<kbd>Y</kbd> while the pane has the focus, undo and redo changes to the open chart. PowerPoint's own Undo works on the slide too; a change that redraws the whole chart (e.g. another chart type, a series more, or an older chart getting its groups) takes three presses.
- **PowerPoint's own formatting is kept.** Recolour a bar, make an axis line thicker or dotted, or make a label bold with PowerPoint's tools: the preview shows it, and it stays when DATUM redraws the chart. DATUM keeps colours of bars, segments and slices, the colour, width and pattern of lines, and the colour, size and boldness of text.
- **Related parts are selected together**, as in PowerPoint's own charts. Click the chart once to select it; click a bar and all bars of its series are selected, click a label and all labels of its series, click the legend and the whole legend (with DATUM Desktop on Windows). Format them with PowerPoint's tools to change all at once (e.g. make all labels of one series white), or in the menu the DATUM pane opens for them. For a single part, click **Only this one** in that menu, or <kbd>Shift</kbd>+click parts to leave them out; clicks within the same series then stay with single parts. A single part keeps its own look; a colour given to all bars of a series becomes the series colour. On the slide, the chart is a group of groups: *Series: EU*, *Labels: EU*, *Legend*, *Category labels*, *Totals*, *Step 1* and so on, also listed in PowerPoint's Selection Pane.
- **Delete parts on the slide:** select the legend, the totals or the value axis and press <kbd>Delete</kbd>, and DATUM turns them off; delete one label and just that one is hidden; delete an arrow and it is removed. The preview follows. Turn them back on in the pane.
- **Drag the legend or a step arrow on the slide:** select the legend and drag it: it becomes **Free** and stays where you put it. For a step, drag its arrow, its label or the whole step sideways: the level lines and the label are drawn to the arrow a moment after you let go (**Auto** in its menu puts it back beside its target). Other parts you move or resize by hand go back to their place on the next change; move or resize the whole chart instead.
- Charts made with an earlier version of DATUM get their groups the first time you click them: DATUM draws them once more, keeping what you formatted by hand.
- **Copies** of a chart (<kbd>Ctrl</kbd>+<kbd>D</kbd>, or copy and paste) become charts of their own: editing one leaves the other alone.
- **⋯ › Edit as JSON** shows the chart as text. You won't need it; it is there for power users and AI assistants.

## Company colours and fonts

<p align="center"><img src="marketing/styles-in-powerpoint.png" alt="One chart in four themes: Boardroom, Neon, Editorial and Playful" width="760"></p>

DATUM uses your company theme: fonts, colours and number format (e.g. `1.234,5` or `1,234.5`). Your IT team sets it up once, and every new chart uses it. Without one, DATUM writes numbers and dates the way your computer does (Windows region settings, or PowerPoint's language); change it under **Theme › Number format**.

**Change the theme of a presentation.** Click **DATUM › Theme** (or the palette icon at the top of the DATUM pane):

- **Colours:** click a colour to pick another. The series colours are used in order (accent 1, accent 2, ...); **+** and **−** add and remove one. The named colours are the waterfall's increases, decreases and totals, the axis, gridlines, muted text (subtitle, note, axis numbers) and the background behind the chart.
- **Text:** the font, its size and colour. The font list starts like PowerPoint's: the heading and body fonts of the presentation's design, then Office's fonts on this computer (Aptos and the others Office downloads) and, with DATUM Desktop, every font installed in Windows. You can also type a font's name.
- **Numbers:** the format (`1,234.5`, `1.234,5`, ...) and the number of decimals.
- **Shapes:** the gap between bars, the width of lines and axes, and the markers on lines (none, circle, square, diamond or triangle) and their size.

The preview shows each change. **Apply to presentation** stores the theme in the presentation and redraws all its DATUM charts at once; **Discard** goes back to the theme it has.

**Share a theme.** **Save theme file** saves the theme as a file (with DATUM Desktop next to the presentation, else as a download). **Load theme file…** loads one into the Theme page, to apply to another presentation. **Use for new presentations** makes the theme the one new presentations start with on this computer, instead of the company theme; **Company default** brings back your company's theme.

**The presentation's own design.** DATUM doesn't take the colours of the PowerPoint template by itself, so charts look the same in every presentation. To use them, click **Theme › Use presentation colours**: DATUM takes accents 1 to 6 of the template (Design › Variants › Colors) as its colours and the template's body font. **Apply to presentation** redraws the charts with them; number format and everything else stay.

## AI assistants

<p align="center"><img src="marketing/agent-edit.gif" alt="An AI agent asked to highlight 2025 greys out the other years and adds the growth rate" width="760"></p>

AI assistants can read, change and show your charts: GitHub Copilot in VS Code, Claude and others that use MCP. The DATUM installer sets up VS Code (GitHub Copilot) and Claude Desktop where they are installed; restart them once afterwards (VS Code may ask you to trust the DATUM server).

Then just ask, for example:

- *"Make the title of the selected chart 'Revenue by region' and colour 2025 in accent 3."*
- *"Add a CAGR from 2021 to 2025 to the chart on slide 2."*
- *"Which charts in my presentation are linked to Excel? Show me the first one."*

The assistant works on the presentation open in PowerPoint: changes appear on the slide at once, just as if you had made them in the pane, and **this chart** means the one you have selected. Presentations that are not open are changed as files.

Assistants can change everything you can: data, titles, labels and number format, legend, axes, colours, annotations, the look of single elements, the presentation's theme and the default designs. New charts they make start with your default design and get finishing touches (units for large numbers, series named beside lines). When they change the numbers of a chart linked to Excel, the new numbers also go into the workbook if it is open in Excel, so the next update doesn't undo them. They can look at a chart as a picture to check their work.

### Microsoft 365 Copilot in PowerPoint (preview)

Microsoft 365 Copilot uses DATUM through a Copilot agent: ask it in PowerPoint's Copilot pane to make or change a chart. It needs a Microsoft 365 work or school account with a Copilot licence, and permission to upload custom apps (ask your IT team; with a Microsoft 365 Family or Personal account it isn't available).

1. With DATUM Desktop running, download **https://localhost:32886/copilot.zip**.
2. Upload it: in Microsoft Teams, **Apps › Manage your apps › Upload an app › Upload a custom app** (or your IT team adds it for everyone in the Microsoft 365 admin center, **Integrated apps**).
3. Restart PowerPoint. In Copilot, pick the **DATUM** agent, then ask, e.g. *"Make a stacked column chart of revenue by region for 2023 to 2025."*

Copilot works on the open presentation, like the other assistants. This is built on Microsoft's preview of Copilot agents in Office add-ins, so it may change as Microsoft finishes it.

## Questions and answers

**Can colleagues without DATUM see my charts?**
Yes. Charts are normal PowerPoint shapes, so they look the same everywhere, including on phones and in PDFs. Colleagues need DATUM only to edit the data.

**Can I change a chart by hand, like recolouring a shape?**
You can, but DATUM redraws the chart from its data the next time you change it in DATUM, and hand edits are lost. Click the shape in the DATUM preview instead. Don't ungroup a chart: an ungrouped chart is no longer editable in DATUM.

**Does updating a chart change the rest of my slide?**
No. DATUM changes only the shapes of the chart that need to change, in the same place and stacking order, and keeps any size or position you gave it. Area charts are the exception (and pie charts in older Office versions): PowerPoint's add-in interface can't draw their curved shapes directly, so DATUM updates them by replacing the slide with an identical copy (content and notes are kept). That's why an **Update chart** button appears for them.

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
3. Choose **Home › Add-ins** and look for DATUM under *Developer Add-ins*. Pick it once; after that it has its own **DATUM** tab.
4. On Windows, if DATUM still doesn't show, quit Office, delete the contents of `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef` (Office from the Microsoft Store keeps it in `%LOCALAPPDATA%\Packages\Microsoft.Office.Desktop_8wekyb3d8bbwe\LocalCache\Local\Microsoft\Office\16.0\Wef`), then start PowerPoint again. This clears Office's add-in cache.
5. On a work or school account, your organisation may block add-ins that aren't deployed by IT. The checklist mentions it when it finds such a policy. Ask IT to deploy DATUM (see [Without installing anything](#without-installing-anything)) or to allow it.

**A message in the DATUM pane doesn't go away.**
Error messages stay until what they are about is fixed (e.g. you select a chart, a linked chart updates, the save succeeds) or you close them with **×**. Many come with a button that fixes them, such as **Update**.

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
