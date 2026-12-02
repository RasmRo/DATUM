# DATUM

**Open-source, data-driven charts for PowerPoint.** Stacked and clustered columns, horizontal bars, waterfalls, line and area charts, pies, Mekko and Gantt, drawn as native, editable PowerPoint shapes. Data stays linked to Excel. Branding comes from one theme file. AI agents can edit every chart as plain JSON.

<p align="center"><img src="docs/images/examples.svg" alt="DATUM chart examples" width="820"></p>

- **No code needed:** pick a chart, paste numbers from Excel, style it with buttons. See the [user guide](docs/user-guide.md).
- **Excel ↔ PowerPoint:** link a chart to a workbook (named ranges survive inserted rows), edit in Excel, click Update. Or export a chart's data to Excel and keep it linked. DATUM also runs in Excel to hand a selection over to PowerPoint.
- **Everything you format daily:** titles, subtitles and source notes; number formats (k/m/bn, decimals, prefix/suffix, negatives in parentheses); each axis part on or off with fixed min/max; legend position; per-bar colours; CAGR, difference arrows and target lines.
- **Native output:** charts are grouped PowerPoint shapes, so they look right everywhere, even without DATUM installed.
- **Corporate themes:** fonts, palette and number format live in one JSON file. Change it and every chart follows.
- **Agent-native:** the chart spec is plain JSON stored inside the deck. Agents edit it with the `datum` CLI or the built-in MCP server, locally.
- **Simple:** one small add-in, one CLI and two runtime dependencies. No server, account or telemetry.

## How it works

```
        ┌──────────── PowerPoint add-in (task pane) ────────────┐   ┌── Excel add-in ──┐
        │  gallery · preview · datasheet · format · theme       │◄──│ selection → chart │
        └───────────────────────────┬───────────────────────────┘   └──────────────────┘
 Excel / CSV ──► chart spec (JSON) ─┼─► layout engine ─► native shapes in the .pptx
 theme.json  ──► theme      (JSON) ─┘          ▲
                                               │
        datum CLI  ·  MCP server (Copilot, Claude, …) — same engine, local files
```

Each chart is a group of shapes on the slide. Its spec is stored in a PowerPoint tag on that group, so it survives copy, move and resize. The same TypeScript engine renders charts in the add-in, the CLI and the MCP server.

## Quick start

### In PowerPoint and Excel (Microsoft 365 on Windows, Mac or web)

The install page ([rasmro.github.io/DATUM](https://rasmro.github.io/DATUM/), published by this repo's Pages workflow) has a one-click download of the add-in file and step-by-step instructions for each platform:

- **Company-wide (recommended):** an admin uploads `manifest.xml` once under **Microsoft 365 admin center › Settings › Integrated apps**.
- **Office on the web:** **Home › Add-ins › More add-ins › My add-ins › Upload my add-in**.
- **Mac:** copy `manifest.xml` to `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/` and restart PowerPoint.
- **Windows:** add a shared folder containing `manifest.xml` as a trusted add-in catalog (**File › Options › Trust Center**).

Then click **Home › DATUM › Charts**, pick a chart type (or paste cells from Excel), and press **Insert chart**. Select a DATUM chart at any time to edit it. The [user guide](docs/user-guide.md) walks through everything, including the Excel link.

You can also try the pane without installing anything: open `taskpane.html` from the install page in any browser (it downloads a `.pptx`).

> Requires PowerPointApi 1.8 (Microsoft 365 version 2504+ on Windows, 16.96+ on Mac, or Office for the web); the Excel side needs ExcelApi 1.4.

### From the command line (Node.js 20+)

```bash
npx datum-charts new deck.pptx --theme themes/default.json
npx datum-charts import sales.xlsx --type bar --variant stacked --range A1:F4 --link deck.pptx > chart.json
npx datum-charts set deck.pptx chart.json --title "Revenue by segment"
# later, after the Excel file changed:
npx datum-charts refresh deck.pptx

# the other way round: hand a chart's data to Excel (linked through a named range)
npx datum-charts export-data deck.pptx <chart-id> -o data/revenue.xlsx
```

Run `npx datum-charts --help` for all commands. Close the deck in PowerPoint before the CLI writes to it.

### With AI agents

DATUM runs as a local MCP server: the agent starts it on your machine, and nothing is hosted.

```jsonc
// VS Code / GitHub Copilot: .vscode/mcp.json
{ "servers": { "datum": { "type": "stdio", "command": "npx", "args": ["-y", "datum-charts", "mcp"] } } }

// Claude Code / Claude Desktop: .mcp.json
{ "mcpServers": { "datum": { "command": "npx", "args": ["-y", "datum-charts", "mcp"] } } }
```

You can also skip MCP: agents can call the CLI, or edit one JSON file (`datum export deck.pptx -o deck.json`, edit, then `datum apply deck.pptx deck.json`). See [AGENTS.md](AGENTS.md).

## Chart spec

```json
{
  "type": "waterfall",
  "categories": ["EBIT 2024", "Price", "Volume", "Costs", "EBIT 2025"],
  "series": [{ "name": "EBIT", "values": [120, 18, 9, -15, "="] }],
  "labels": { "suffix": "m" }
}
```

| Type        | Variants                          | Notes                                               |
| ----------- | --------------------------------- | --------------------------------------------------- |
| `bar`       | `clustered`, `stacked`, `percent` | `"orientation": "horizontal"` for bars; a series with `"type": "line"` makes a combination chart; totals, CAGR and difference arrows, value lines |
| `waterfall` |                                   | First value is the start, `"="` draws a (sub)total  |
| `line`      |                                   | Gaps for `null`, optional markers                   |
| `area`      | `stacked`, `percent`              |                                                     |
| `pie`       | `pie`, `doughnut`                 | One series; shares in %, total in the doughnut centre |
| `mekko`     | `percent`, `stacked`              | Widths from column totals, or `widths` for unit Mekko |
| `gantt`     |                                   | `tasks` with ISO dates; no `end` means milestone    |

Every type takes `title`, `subtitle`, `note`, `labels` (number format), `axis` (each part on/off, min/max), `legend` and per-value `pointColors`.

The full reference is in [docs/spec.md](docs/spec.md). The machine-readable JSON Schema comes from `datum schema`, and there are more samples in [`examples/`](examples).

## Themes and corporate branding

A theme is a partial JSON file merged over [`themes/default.json`](themes/default.json):

```json
{
  "name": "Acme",
  "font": { "family": "Arial", "size": 10 },
  "palette": ["#002B5C", "#0067B1", "#7DB4E6", "#C3D9F0"],
  "colors": { "positive": "#2E7D32", "negative": "#C62828" },
  "number": { "thousands": ".", "decimal": "," }
}
```

- **Per deck:** use the add-in's theme panel, `datum theme deck.pptx acme.json`, or the `datum_set_theme` MCP tool.
- **Company-wide default:** build the add-in with `npm run build -- --theme acme.json`. Every new deck picks it up.

See [docs/themes.md](docs/themes.md).

## Hosting the add-in

Office add-ins are web pages, so PowerPoint loads the task pane from an HTTPS URL. DATUM's pane is static files with no backend, and all data stays on the user's machine. Options:

- **GitHub Pages (default):** the included workflow publishes `dist/addin` (pane, manifest and install page) on every push to `main`.
- **Intranet or SharePoint:** `npm run build -- --base-url https://intranet.example.com/datum/` and copy `dist/addin`.
- **Local only:** `npm run dev` serves on `https://localhost:3000`. Run `npx office-addin-dev-certs install` once first.

To deploy to a whole organisation, upload the manifest in the Microsoft 365 admin center under **Integrated apps**.

## Development

```bash
npm install
npm run check      # typecheck + tests
npm run dev        # add-in on https://localhost:3000 (also opens as a playground in any browser)
npm run datum -- --help
```

See [CONTRIBUTING.md](CONTRIBUTING.md) for structure, style and commit conventions.

## Status and limitations

Early (0.x) release. Known limitations:

- Updating a chart from the add-in replaces the slide with an identical copy (that's how the PowerPoint API allows custom shapes). Slide content, notes and layout are kept, but PowerPoint's undo history treats it as a slide change.
- Excel and PowerPoint add-ins cannot talk to each other directly. Links therefore go through the saved workbook (save in Excel, then Update) and the clipboard (Excel pane → PowerPoint pane). Where Office's webview doesn't allow remembering files, DATUM asks you to pick the workbook again on update.
- The CLI cannot write to a deck that is open in PowerPoint.
- Text widths are estimated, so very long labels may need a larger chart.

## License

[Apache 2.0](LICENSE). DATUM is an independent project, not affiliated with think-cell or Microsoft.
