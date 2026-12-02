# DATUM

**Open-source, data-driven charts for PowerPoint.** Stacked and clustered columns, waterfalls, line and area charts, Mekko and Gantt, drawn as native, editable PowerPoint shapes. Data can come from Excel. Branding comes from one theme file. AI agents can edit every chart as plain JSON.

<p align="center"><img src="docs/images/examples.svg" alt="DATUM chart examples" width="820"></p>

- **Simple:** one small add-in, one CLI and two runtime dependencies. No server, account or telemetry.
- **Native output:** charts are grouped PowerPoint shapes, so they look right everywhere, even without DATUM installed.
- **Excel in, chart out:** paste a range, import an `.xlsx`/`.csv` file, or link a file and refresh it with one command.
- **Corporate themes:** fonts, palette and number format live in one JSON file. Change it and every chart follows.
- **Agent-native:** the chart spec is plain JSON stored inside the deck. Agents edit it with the `datum` CLI or the built-in MCP server, locally.

## How it works

```
        ┌──────────── PowerPoint add-in (task pane) ────────────┐
        │  gallery · live preview · datasheet · style · theme   │
        └───────────────────────────┬───────────────────────────┘
 Excel / CSV ──► chart spec (JSON) ─┼─► layout engine ─► native shapes in the .pptx
 theme.json  ──► theme      (JSON) ─┘          ▲
                                               │
        datum CLI  ·  MCP server (Copilot, Claude, …) — same engine, local files
```

Each chart is a group of shapes on the slide. Its spec is stored in a PowerPoint tag on that group, so it survives copy, move and resize. The same TypeScript engine renders charts in the add-in, the CLI and the MCP server.

## Quick start

### In PowerPoint (Microsoft 365 on Windows, Mac or web)

1. Get the manifest: `https://<your-github-user>.github.io/DATUM/manifest.xml` (published by this repo's Pages workflow) or build your own (see [Hosting](#hosting-the-add-in)).
2. In PowerPoint, go to **Home › Add-ins › More add-ins › My add-ins › Upload my add-in** and choose `manifest.xml`.
3. Click **Home › DATUM › Charts**, pick a chart type, edit the data and press **Insert chart**.

Select a DATUM chart at any time to edit it. Paste ranges straight from Excel into the datasheet, and press <kbd>Ctrl/⌘</kbd>+<kbd>Enter</kbd> to update the chart.

> Requires PowerPoint with PowerPointApi 1.8: Microsoft 365 version 2504+ on Windows, 16.96+ on Mac, or PowerPoint for the web.

### From the command line (Node.js 20+)

```bash
npx datum-charts new deck.pptx --theme themes/default.json
npx datum-charts import sales.xlsx --type bar --variant stacked --range A1:F4 --link deck.pptx > chart.json
npx datum-charts set deck.pptx chart.json --title "Revenue by segment"
# later, after the Excel file changed:
npx datum-charts refresh deck.pptx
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
| `bar`       | `clustered`, `stacked`, `percent` | Totals, CAGR and difference arrows, value lines     |
| `waterfall` |                                   | First value is the start, `"="` draws a (sub)total  |
| `line`      |                                   | Gaps for `null`, optional value axis                |
| `area`      | `stacked`, `percent`              |                                                     |
| `mekko`     | `percent`, `stacked`              | Widths from column totals, or `widths` for unit Mekko |
| `gantt`     |                                   | `tasks` with ISO dates; no `end` means milestone    |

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

- **GitHub Pages (default):** the included workflow publishes `dist/addin` on every push to `main`.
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
- The CLI cannot write to a deck that is open in PowerPoint.
- Text widths are estimated, so very long labels may need a larger chart.

## License

[Apache 2.0](LICENSE). DATUM is an independent project, not affiliated with think-cell or Microsoft.
