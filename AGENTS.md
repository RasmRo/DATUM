# Working with DATUM as an agent

DATUM charts live inside `.pptx` files. Each chart is described by a JSON spec. You never edit slide XML: read the spec, change it, write it back.

## Tools

Use the MCP tools if they're available (server: `datum mcp`). Otherwise run the equivalent CLI command (`npx datum-charts …`, or `npm run datum -- …` inside this repo).

| Task                         | MCP tool            | CLI                                            |
| ---------------------------- | ------------------- | ---------------------------------------------- |
| See what is in a deck        | `datum_list_charts` | `datum list deck.pptx`                         |
| Read one chart               | `datum_get_chart`   | `datum get deck.pptx <id>`                     |
| Create or update a chart     | `datum_set_chart`   | `datum set deck.pptx spec.json [--slide N]`    |
| Delete a chart               | `datum_remove_chart`| `datum remove deck.pptx <id>`                  |
| Build a spec from Excel/CSV  | `datum_import_data` | `datum import data.xlsx --type bar --range A1:E5` |
| Refresh linked data          | `datum_refresh`     | `datum refresh deck.pptx`                      |
| Hand data to Excel (linked)  | `datum_export_data` | `datum export-data deck.pptx <id> -o data.xlsx` |
| Read / change branding       | `datum_get_theme`, `datum_set_theme` | `datum theme deck.pptx [theme.json]` |
| Check the result visually    | `datum_preview`     | `datum preview deck.pptx <id> -o chart.svg`    |
| Spec format                  | (in `datum_set_chart` schema) | `datum schema`                       |
| Edit everything at once      |                     | `datum export deck.pptx -o deck.json`, edit, `datum apply deck.pptx deck.json` |
| Live Excel links (per user)  |                     | `datum install` / `datum status` / `datum uninstall` (DATUM Desktop) |

## Rules

1. **Update, don't recreate.** To change a chart, get its spec, modify it, and set it back *with the same `id`*. Omitting the `id` creates a second chart.
2. **Keep the frame.** Leave `frame` as you received it unless asked to move or resize; the user may have positioned the chart by hand.
3. **Use theme colours.** Prefer `accent1…accentN`, `positive`, `negative`, `total` over hex codes so corporate themes keep working.
4. **Data shape:** `values` has exactly one entry per category. Use `null` for gaps. Waterfall: first value is the start, the rest are deltas, `"="` is a total.
5. **Decorations** reference 0-based category indices: `{"type": "cagr", "from": 0, "to": 4}`.
6. **Linked data:** if a chart has `data.source`, change the Excel/CSV file and run refresh instead of editing values by hand. `data.name` is a named range in the workbook (DATUM uses `DATUM_<id>`). With DATUM Desktop running, open decks pick up a saved workbook by themselves; `data.auto: false` makes a chart wait for the user's Update instead.
7. **Formatting is data too:** titles (`title`, `subtitle`, `note`), number format (`labels.scale: "millions"`, `labels.suffix: "m"`, `labels.negative: "parentheses"`), axes (`axis: {value, gridlines, categories, line, min, max}`), `legend` and single-bar colours (`series[i].pointColors`) are all spec fields.
8. **Errors list every problem with its path** (e.g. `series[1].values has 4 values, expected 5`). Fix them all and retry.
9. The deck must be **closed in PowerPoint** while you write to it.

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
