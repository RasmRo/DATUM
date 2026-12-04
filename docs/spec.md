# Chart spec reference

A chart spec is a JSON object. Only `type` and the data fields are required; everything else has defaults. The JSON Schema is available from `datum schema`.

## Common fields

| Field         | Type                     | Default            | Description |
| ------------- | ------------------------ | ------------------ | ----------- |
| `id`          | string                   | generated          | Stable id. Reuse it to update a chart. |
| `type`        | string                   | required           | `bar`, `waterfall`, `line`, `area`, `mekko`, `pie`, `gantt` |
| `variant`     | string                   | first listed below | Stacking mode (or `pie` / `doughnut`) |
| `title`       | string                   | none               | Title above the chart |
| `subtitle`    | string                   | none               | Line under the title, usually the unit (`EUR m`) |
| `note`        | string                   | none               | Small text under the chart (`Source: ...`) |
| `categories`  | string[]                 | required\*         | X-axis labels; long labels wrap onto two lines |
| `series`      | `{name, values, color?, pointColors?, type?, axis?, lineStyle?}[]` | required\* | One entry per row of the datasheet; `type: "line"` for combination charts; `axis: "secondary"` measures the series on a second axis at the right; `lineStyle: {width, dash, marker, markerSize}` for line series (`dash`: `solid`, `dash`, `dot`; `marker`: `circle`, `square`, `diamond`, `triangle`, `none`), e.g. a dashed forecast without markers |
| `labels`      | object                   | see below          | Value labels and number format |
| `legend`      | `top` \| `bottom` \| `right` \| `none` \| `series` \| `free` | `bottom` for 2+ series, `right` for pies, `series` for Mekkos | `series` names each series beside it instead of a legend (lines and areas at their ends, stacked columns and Mekkos at the last column, pie slices next to each slice). `none` shows no legend and no names. `free` puts the legend at `legendAt` |
| `legendAt`    | `{x, y}`, 0..1           | `{x: 0.7, y: 0.05}` | With `legend: "free"`: the legend's top-left corner as a fraction of the chart. Dragging the legend in the add-in's preview or on the slide sets it |
| `center`      | string                   | none               | Pies and doughnuts: text in the middle (a pie gets a disc for it). With `labels.totals` the total stands above it |
| `legendColumns` | integer ≥ 1            | one row            | Legend entries per row: `1` lists them one below the other, `2` makes two columns |
| `axis`        | boolean or object        | `false`            | Axis parts on/off and fixed min/max, see below |
| `orientation` | `vertical` \| `horizontal` | `vertical`      | Bar charts: columns or horizontal bars |
| `markers`     | boolean or shape         | `true`             | Line charts: markers on the data points. `true` uses the theme's shape (`chart.markerShape`), `false` hides them, `circle`, `square`, `diamond` or `triangle` sets the shape of every line (a series' `lineStyle.marker` wins) |
| `decorations` | array                    | `[]`               | CAGR, difference arrows, step changes, value lines |
| `data`        | `{source, sheet?, range?, name?, transpose?, auto?, updated?}` | none | Link to an Excel/CSV file. `source` is relative to the deck, an absolute path, or a OneDrive/SharePoint URL (DATUM Desktop maps it to the synced copy). `name` is a named range (preferred: it grows with inserted rows). `auto: false` makes new data wait for Update instead of redrawing at once (default `true`). `updated` is set on each refresh |
| `frame`       | `{x, y, w, h}` in points | below the title    | Position on the slide (16:9 slide = 960 × 540 pt) |
| `style`       | partial theme            | none               | Per-chart theme overrides, e.g. `{"font": {"size": 12}}` for larger text |

\* Not used by `gantt`, which uses `tasks`.

### `labels`

| Field      | Default                    | Description |
| ---------- | -------------------------- | ----------- |
| `values`   | `true`                     | Labels on segments/points |
| `totals`   | `true` for stacked columns | Total above each stack |
| `decimals` | theme (`0`)                | Decimal places |
| `prefix`   |                            | e.g. `"$"` |
| `suffix`   |                            | e.g. `"m"`, `"%"` |
| `scale`    | `none`                     | `thousands`, `millions` or `billions`: divides values for display (pair with a suffix) |
| `negative` | `minus`                    | `parentheses` shows −5 as `(5)` |
| `percent`  | `true`                     | 100% charts and pies: label shares in %; `false` shows the values. `show` takes precedence |
| `show`     | `percent` in 100% charts and pies, else `value` | What value labels show: `value`, `percent` (the share of its column; of the series' total when the chart has one series; of the whole pie) or `both`, e.g. `12 (40%)` |
| `totalsShow` | `value`                  | What totals show: `value`, `percent` (the share of all totals together) or `both`. A pie's centre total in % is always 100% |

Example: `{"scale": "millions", "decimals": 1, "prefix": "$", "suffix": "m"}` shows 1,500,000 as `$1.5m`. `{"show": "both", "totals": true, "totalsShow": "percent"}` labels a stacked segment `30 (75%)` and its column total `50%` (half of all columns together).

### `axis`

`true` is short for `{"value": true}`. Every part can be switched on or off:

| Field        | Default   | Description |
| ------------ | --------- | ----------- |
| `value`      | `false`   | Value axis tick labels |
| `gridlines`  | = `value` | Gridlines at the ticks |
| `categories` | `true`    | Category labels |
| `line`       | `true`    | Baseline at zero |
| `min`, `max` | automatic | Fixed axis range |
| `title`      | none      | Value axis title, e.g. `EUR m`: above the plot, or below horizontal bars |
| `categoryTitle` | none   | Category axis title, e.g. `Fiscal year`: below the plot, or above horizontal bars |
| `secondaryTitle` | none  | Title of the secondary value axis (right), when a series has `axis: "secondary"` |
| `scale`      | `linear`  | `log` for a logarithmic axis (powers of ten), for values spanning several orders of magnitude. Clustered columns and lines with positive values |
| `break`      | none      | `{from, to}`: the value range is cut out of the axis and bars crossing it are drawn with a gap, so one outlier doesn't flatten the rest. Columns, bars, waterfalls and lines; not 100% charts |

**Secondary axis:** give a line series `"axis": "secondary"` (a line in a combination chart, or a series of a line chart) to measure it on a second value axis at the right, e.g. a margin in % over revenue in EUR m:

```json
{ "type": "bar", "categories": ["2023", "2024", "2025"],
  "series": [{ "name": "Revenue", "values": [120, 140, 175] },
             { "name": "Margin %", "values": [8.5, 9.1, 11.2], "type": "line", "axis": "secondary" }],
  "axis": { "value": true, "secondaryTitle": "%" } }
```

### Per-value colours

`pointColors` on a series overrides single bars, segments, markers or pie slices: `"pointColors": [null, null, "negative"]` colours the third value red and keeps the others. In the add-in, right-click a bar in the preview to set it.

### Colours

`color` accepts a hex value (`#0067B1`) or a theme key: `accent1`…`accentN` (palette order), `positive`, `negative`, `total`, `axis`, `grid`, `muted`. Theme keys follow theme changes; hex values don't.

### Element styles

`style.elements` changes the look of single parts of a chart. A theme's `elements` does the same for every chart (the chart's own entries win).

```json
"style": { "elements": {
  "baseline": { "width": 2, "dash": "dot" },
  "category-axis": { "color": "muted" },
  "category-axis:4": { "bold": true },
  "label:1:2": { "color": "negative" }
} }
```

| Key | Styles |
| --- | ------ |
| A role: `baseline`, `gridline`, `connector` (waterfall), `decoration` (arrows, value lines), `value-axis`, `category-axis`, `legend`, `title`, `subtitle`, `note`, `axis-title`, `label`, `total` | Every element of that kind |
| `role:index`, e.g. `category-axis:4`, `total:0`, `decoration:1` | One element: a category label, a total, an annotation (0-based) |
| `role:series:point`, e.g. `label:1:2` | One value label (series and value, 0-based) |

`"hidden": true` deletes the element, e.g. `"total:2": {"hidden": true}` removes the third total and `"label:0:3": {"hidden": true}` one value label. Deleting a single total or label in the add-in (Delete key or "Hide this one") sets it.

| Field | For | Values |
| ----- | --- | ------ |
| `color` | lines and text | hex or theme key |
| `width` | lines | points |
| `dash` | lines | `solid`, `dash`, `dot` |
| `size` | text | points |
| `bold` | text | `true` / `false` |
| `hidden` | any element | `true` deletes it |

Formatting changed by hand on the slide with PowerPoint's own tools (colours, line width and pattern, text size and boldness) is read back into `pointColors`, `series[].color`, `series[].lineStyle` and `style.elements` the next time DATUM touches the chart.

## Chart types

### `bar`: columns and bars
Variants: `clustered`, `stacked` (default totals on), `percent` (100%, labels in %). Negative values are supported in clustered and stacked. Set `"orientation": "horizontal"` for horizontal bars (rankings, long category names).

**Combination charts:** give a series `"type": "line"` to draw it as a line over the columns, e.g. a margin over revenue (vertical clustered and stacked charts). Stack totals count the columns only.

### `waterfall`: bridges
One series. The first value is an absolute start bar. Later numbers are deltas (green up, red down), and `"="` draws a total of everything so far. In a datasheet or CSV, `=`, `e` or `total` all mean a total.

```json
{ "type": "waterfall", "categories": ["Start", "Price", "Cost", "Sub", "FX", "End"],
  "series": [{ "name": "EBIT", "values": [100, 12, -7, "=", -2, "="] }] }
```

### `line` and `area`
`line` draws one line per series; `null` leaves a gap. `area` stacks series (`stacked`) or normalises them to 100% (`percent`).

### `mekko`: Marimekko
- `percent` (default): every column is 100% high and its width is the column total.
- `stacked`: heights are absolute values and widths come from `widths` (required).

Series names are labelled to the right of the last column (`legend: "series"`, the default); any other `legend` draws a legend instead, `none` neither.

### `pie`: pie and doughnut
One series; each category is a slice, clockwise from 12 o'clock. Labels show shares in % (`labels.show`: `value` for values, `both` for `55 (50%)`). Slices too thin for a label get it outside with a leader line. With `legend: "series"` (Beside) each slice is named next to it, with its value; `none` names nothing.

The middle holds the total (`labels.totals`; `labels.totalsShow` shows it as the value, `100%` or both) and a text of your own (`center`), the total above the text; a pie makes room for them with a disc in the middle.

```json
{ "type": "pie", "variant": "doughnut", "categories": ["A", "B", "Other"],
  "series": [{ "name": "Share", "values": [55, 30, 15] }],
  "labels": { "totals": true }, "center": "Revenue 2025" }
```

### `gantt`: timelines
```json
{ "type": "gantt", "tasks": [
  { "name": "Design", "start": "2026-02-02", "end": "2026-03-27", "color": "accent2" },
  { "name": "Go-live", "start": "2026-08-03", "note": "Board approval" } ] }
```
A task without `end` is a milestone (diamond). The scale uses months, or quarters for spans over 18 months.

## Decorations

| Decoration | Fields | Shows |
| ---------- | ------ | ----- |
| `cagr`       | `from`, `to` (category indices) | Compound annual growth rate between two columns |
| `difference` | `from`, `to`                    | Absolute and relative difference, e.g. `+21 (+21%)` |
| `step`       | `from`, `to`, `fromSeries?`, `toSeries?`, `at?` | Step change (level difference): an arrow from the level of one column, or one segment of it, to another's, labelled `+40 (+95%)`. `at` is where the arrow stands, in category steps (`0` = middle of the first column, `1.5` = between the second and third); default just beside the target |
| `valueLine`  | `value`, `label?`               | Dashed reference line (vertical on horizontal bars); not on 100% charts |

For stacked charts, CAGR and difference use the stack totals. A `step` without a series measures the whole column; with `fromSeries`/`toSeries` it starts and ends at the top of that segment, e.g. from segment 0 of the first column to segment 1 of the third:

```json
"decorations": [{ "type": "step", "from": 0, "fromSeries": 0, "to": 2, "toSeries": 1 }]
```

In 100% charts the step is in percentage points. In the add-in: Format › Annotations › "+ Step" (then pick the columns and segments), or click a bar in the preview, "+ Step", then the bar it goes to. Drag the arrow (in the preview or on the slide) to move it along the chart.

## Data tables

Excel ranges, CSV and pasted data use the think-cell datasheet layout:

```
          2023   2024   2025      <- categories
Hardware    42     48     51      <- one row per series
Software    18     24     31
```

Use `transpose` when series are in columns. Gantt tables use the columns `Task, Start, End, Note`.

Rows above the data with text in their first cell only are title rows: the last one becomes the chart title (`Revenue by region`, then the table).

## Default designs

A theme's `defaults` keeps a design per kind of chart: "Save as default design" in the add-in stores the selected chart's look there, and new charts of that kind (and charts made by AI agents) start with it. Keys are the type, variant and orientation: `bar:clustered`, `bar:stacked`, `bar:clustered:h`, `line`, `area:stacked`, `pie:doughnut`, …

```json
"defaults": { "bar:stacked": {
  "labels": { "totals": true, "decimals": 1 },
  "legend": "series",
  "axis": { "value": false, "line": true },
  "colors": ["accent1", "accent3"],
  "style": { "elements": { "total": { "bold": true } } } } }
```

A design holds `labels` (`values`, `totals`, `decimals`, `negative`, `percent`, `show`, `totalsShow`), `legend`, `legendAt`, `legendColumns`, `axis` (`value`, `gridlines`, `categories`, `line`), `markers`, `colors` (one per series, `null` keeps the palette) and `style`. A chart's own choices win over its default design.
