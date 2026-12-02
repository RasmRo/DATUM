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
| `series`      | `{name, values, color?, pointColors?, type?}[]` | required\* | One entry per row of the datasheet; `type: "line"` for combination charts |
| `labels`      | object                   | see below          | Value labels and number format |
| `legend`      | `top` \| `bottom` \| `right` \| `none` | `bottom` for 2+ series, `right` for pies | |
| `axis`        | boolean or object        | `false`            | Axis parts on/off and fixed min/max, see below |
| `orientation` | `vertical` \| `horizontal` | `vertical`      | Bar charts: columns or horizontal bars |
| `markers`     | boolean                  | `true`             | Line charts: dots on the data points |
| `decorations` | array                    | `[]`               | CAGR, difference arrows, value lines |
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
| `percent`  | `true`                     | 100% charts and pies: label shares in %; `false` shows the values |

Example: `{"scale": "millions", "decimals": 1, "prefix": "$", "suffix": "m"}` shows 1,500,000 as `$1.5m`.

### `axis`

`true` is short for `{"value": true}`. Every part can be switched on or off:

| Field        | Default   | Description |
| ------------ | --------- | ----------- |
| `value`      | `false`   | Value axis tick labels |
| `gridlines`  | = `value` | Gridlines at the ticks |
| `categories` | `true`    | Category labels |
| `line`       | `true`    | Baseline at zero |
| `min`, `max` | automatic | Fixed axis range |

### Per-value colours

`pointColors` on a series overrides single bars, segments, markers or pie slices: `"pointColors": [null, null, "negative"]` colours the third value red and keeps the others. In the add-in, click a bar in the preview to set it.

### Colours

`color` accepts a hex value (`#0067B1`) or a theme key: `accent1`…`accentN` (palette order), `positive`, `negative`, `total`, `axis`, `grid`, `muted`. Theme keys follow theme changes; hex values don't.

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

Series names are labelled to the right of the last column.

### `pie`: pie and doughnut
One series; each category is a slice, clockwise from 12 o'clock. Labels show shares in % (set `labels.percent` to `false` for values). Slices too thin for a label get it outside with a leader line. With `legend: "none"` the labels include the category names. A `doughnut` with `labels.totals` shows the total in the centre.

```json
{ "type": "pie", "variant": "doughnut", "categories": ["A", "B", "Other"],
  "series": [{ "name": "Share", "values": [55, 30, 15] }] }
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
| `valueLine`  | `value`, `label?`               | Dashed horizontal reference line |

For stacked charts, CAGR and difference use the stack totals.

## Data tables

Excel ranges, CSV and pasted data use the think-cell datasheet layout:

```
          2023   2024   2025      <- categories
Hardware    42     48     51      <- one row per series
Software    18     24     31
```

Use `transpose` when series are in columns. Gantt tables use the columns `Task, Start, End, Note`.
