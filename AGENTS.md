# Working with DATUM as an agent

DATUM charts live inside `.pptx` files. Each chart is described by a JSON spec. You never edit slide XML: read the spec, change it, write it back.

## Tools

Use the MCP tools if they're available (server: `datum mcp`). Otherwise run the equivalent CLI command (`npx @aqentra/datum …`, or `npm run datum -- …` inside this repo).

With DATUM Desktop running, the MCP tools work on the presentation **open in PowerPoint** when you leave out `deck`: changes appear on the slide at once, `datum_get_chart` without `id` returns the chart the user selected ("this chart"), and `datum_show_chart` takes the user to a chart. Pass `deck` (a .pptx path) to change a file instead; a file open in PowerPoint without DATUM is refused, as PowerPoint would overwrite the change.

| Task                         | MCP tool            | CLI                                            |
| ---------------------------- | ------------------- | ---------------------------------------------- |
| See what is in a deck        | `datum_list_charts` | `datum list deck.pptx`                         |
| Read one chart (or the selected one) | `datum_get_chart` | `datum get deck.pptx <id>`             |
| Show a chart to the user     | `datum_show_chart`  | (open presentations only)                      |
| Create or update a chart     | `datum_set_chart`   | `datum set deck.pptx spec.json [--slide N]`    |
| Delete a chart               | `datum_remove_chart`| `datum remove deck.pptx <id>`                  |
| Build a spec from Excel/CSV  | `datum_import_data` | `datum import data.xlsx --type bar --range A1:E5` |
| Refresh linked data          | `datum_refresh`     | `datum refresh deck.pptx`                      |
| Hand data to Excel (linked)  | `datum_export_data` | `datum export-data deck.pptx <id> -o data.xlsx` |
| Read / change branding       | `datum_get_theme`, `datum_set_theme` | `datum theme deck.pptx [theme.json]` |
| Check the result visually    | `datum_preview` (PNG + SVG for open decks) | `datum preview deck.pptx <id> -o chart.svg` |
| Spec format                  | (in `datum_set_chart` schema) | `datum schema`                       |
| Edit everything at once      |                     | `datum export deck.pptx -o deck.json`, edit, `datum apply deck.pptx deck.json` |
| Live Excel links (per user)  |                     | `datum install` / `datum status` / `datum uninstall` (DATUM Desktop) |

## Rules

1. **Update, don't recreate.** To change a chart, get its spec, modify it, and set it back *with the same `id`*. Omitting the `id` creates a second chart.
2. **Keep the frame.** Leave `frame` as you received it unless asked to move or resize; the user may have positioned the chart by hand.
3. **Use theme colours.** Prefer `accent1…accentN`, `positive`, `negative`, `total` over hex codes so corporate themes keep working.
4. **Data shape:** `values` has exactly one entry per category. Use `null` for gaps. Waterfall: first value is the start, the rest are deltas, `"="` is a total.
5. **Decorations** reference 0-based category indices: `{"type": "cagr", "from": 0, "to": 4}`.
6. **Linked data:** if a chart has `data.source`, change the Excel/CSV file and run refresh instead of editing values by hand. `data.name` is a named range in the workbook (DATUM uses `DATUM_<id>`). With DATUM Desktop running, open decks pick up a saved workbook by themselves; `data.auto: false` makes a chart wait for the user's Update instead. In an open deck, new values set on a linked chart are also written to its cells when the workbook is open in Excel; the result's `note` says when they were not.
7. **Formatting is data too:** titles (`title`, `subtitle`, `note`), number format (`labels.scale: "millions"`, `labels.suffix: "m"`, `labels.negative: "parentheses"`), what labels and totals show (`labels.show` / `labels.totalsShow`: `value`, `percent` or `both`), line series' width, pattern and markers (`series[i].lineStyle: {width, dash, marker, markerSize}`; `markers: "square"` or `false` for all lines; the theme's `chart.markerShape`), axes (`axis: {value, gridlines, categories, line, min, max, title, categoryTitle, scale: "log", break: {from, to}, secondaryTitle}`), a second axis (`series[i].axis: "secondary"`), `legend` (`top|bottom|right|none|series|free`, `legendAt`, `legendColumns`) and single-bar colours (`series[i].pointColors`) are all spec fields.
8. **Designs:** a new chart starts with the deck's default design for its kind (`theme.defaults["bar:stacked"]`, ...); set one with `datum_set_theme` `{"defaults": {...}}`. Good looks: the takeaway as title, the unit as subtitle, `legend: "series"` for lines, one highlighted bar, a `cagr` or `step` for the story.
9. **Errors list every problem with its path** (e.g. `series[1].values has 4 values, expected 5`). Fix them all and retry.
10. **Open or closed:** an open deck is changed live through DATUM (leave out `deck`). The CLI and `deck` paths need the deck **closed in PowerPoint**.
11. **Styling single elements:** `style.elements` (e.g. `{"baseline": {"width": 2, "dash": "dot"}, "category-axis:4": {"bold": true}, "total:2": {"hidden": true}}`); see `docs/spec.md`.
12. **Step arrows** go from one column (or segment: `fromSeries`) to another: `{"type": "step", "from": 0, "fromSeries": 0, "to": 2, "toSeries": 1}`. `at` (a category position, e.g. `2.5`) moves the arrow along the chart.
13. **Pies and doughnuts:** `center` is the text in the middle (a pie gets a disc for it); `labels.totals: true` adds the sum of all slices above it (`labels.totalsShow: "both"` adds `(100%)`). `legend: "series"` names the slices beside them, `"none"` shows no names at all.

## Minimal examples

```json
{ "type": "bar", "variant": "stacked",
  "categories": ["2023", "2024", "2025"],
  "series": [{ "name": "EU", "values": [12, 14, 17] }, { "name": "US", "values": [9, 11, 15] }],
  "decorations": [{ "type": "cagr", "from": 0, "to": 2 }] }
```

```json
{ "type": "bar", "orientation": "horizontal", "title": "Revenue by region", "subtitle": "EUR m",
  "categories": ["DE", "FR", "UK"], "series": [{ "name": "2025", "values": [1480000, 1120000, 960000], "pointColors": ["accent3", null, null] }],
  "labels": { "scale": "millions", "decimals": 1 }, "axis": { "value": false, "line": true } }
```

```json
{ "type": "gantt",
  "tasks": [{ "name": "Build", "start": "2026-03-02", "end": "2026-05-29" },
            { "name": "Launch", "start": "2026-06-01", "note": "Milestone" }] }
```

More in `examples/` and `docs/spec.md`.

## Contributing to this repository

See `CONTRIBUTING.md`. In short: TypeScript with type stripping (no enums, no parameter properties), Google-style doc comments, `npm run check` before committing, commit subjects start with a `[Tag]`.
