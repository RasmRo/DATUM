# Themes and corporate branding

A DATUM theme is a JSON file that only needs the keys you want to change. Everything else falls back to [`themes/default.json`](../themes/default.json).

```json
{
  "name": "Acme",
  "font": { "family": "Arial", "size": 10, "color": "#1A1A1A" },
  "palette": ["#002B5C", "#0067B1", "#7DB4E6", "#C3D9F0", "#6E7781"],
  "colors": {
    "positive": "#2E7D32",
    "negative": "#C62828",
    "total": "#002B5C",
    "axis": "#8C959D",
    "grid": "#E3E7EB",
    "muted": "#6B7680",
    "background": "#FFFFFF"
  },
  "chart": { "gap": 0.4, "seriesGap": 0.04, "mekkoGap": 2, "lineWidth": 2, "marker": 5, "markerShape": "circle", "axisWidth": 0.75, "barRadius": 2 },
  "number": { "decimals": 0, "thousands": ",", "decimal": "." },
  "locale": "en-US"
}
```

| Key            | Meaning |
| -------------- | ------- |
| `font`         | Font family, base size (pt) and text colour for all labels |
| `palette`      | Series colours in order; referenced as `accent1`, `accent2`, … |
| `colors`       | Semantic colours: waterfall `positive`/`negative`/`total`, axis, gridlines, muted text, background |
| `chart.gap`    | Gap between columns as a share of the category width |
| `chart.seriesGap` | Clustered columns: gap between the columns of one category, as a share of a column's width (default 0.04) |
| `chart.markerShape` | Markers on lines: `circle` (default), `square`, `diamond`, `triangle` or `none` |
| `chart.*`      | Line width, marker size, Mekko gap, axis width, Gantt bar corner radius (pt) |
| `number`       | Default decimals and separators (e.g. `"."` and `","` for German style) |
| `locale`       | Language and region for month names and dates in Gantt charts, e.g. `de-DE` |

A presentation without a theme of its own uses the computer's number format: with DATUM Desktop the Windows region settings (Settings › Time & language › Region), otherwise PowerPoint's language. Change it in the add-in under **Theme › Number format**, or set `number` and `locale` here.

## Where themes apply

The effective theme is computed in this order; later wins:

1. Built-in default (`themes/default.json`)
2. **Deck theme**, stored inside the `.pptx`: change it on the add-in's Theme page (colours, font, number format, shapes; **Save theme file** writes it as a theme file), `datum theme deck.pptx acme.json`, or the `datum_set_theme` MCP tool. Setting it redraws every chart in the deck.
3. **Per-chart `style`** in a chart spec, for exceptions only.

New decks created with `datum new deck.pptx --theme acme.json` also use the theme's font and palette for PowerPoint's own Office theme.

The other way round, DATUM doesn't take a template's Office theme by itself (charts would change colour from one presentation to the next). **Theme › Use presentation colours** in the add-in takes accents 1 to 6 of the presentation's Office theme as `palette`, its body font as `font.family` and Dark 1 as `font.color`, and, once applied, stores them as the deck theme.

## Company-wide default

Build the add-in with your theme baked in:

```bash
npm run build -- --theme themes/acme.json --base-url https://intranet.example.com/datum/
```

The add-in pins this theme into each deck when the first chart is inserted. Colleagues, the CLI and agents then see the same branding, even without the add-in. A user can start their own new presentations with a different theme (**Theme › Use for new presentations**, kept on their computer); **Company default** brings this one back.

## Tips

- Order the palette from strongest to lightest. Stacked charts read best that way.
- Keep at least 3:1 contrast between neighbouring colours. Labels pick black or white text automatically.
- Use theme keys (`accent2`) in specs instead of hex, so a rebrand is a single file change.
