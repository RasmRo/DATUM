/**
 * JSON Schema for chart specs, used by `datum schema` and the MCP server so
 * agents know the exact format without reading the source.
 */
import { CHART_TYPES } from './spec.ts';

const color = { type: 'string', description: 'Hex (#1E3A8A) or theme key: accent1..accentN, positive, negative, total, muted' };
const index = { type: 'integer', minimum: 0, description: '0-based category index' };

/** JSON Schema (draft 2020-12) of `ChartSpec`. */
export const CHART_SCHEMA = {
  $schema: 'https://json-schema.org/draft/2020-12/schema',
  title: 'DATUM chart spec',
  type: 'object',
  required: ['type'],
  additionalProperties: false,
  properties: {
    id: { type: 'string', description: 'Stable chart id. Reuse it to update a chart; omit to create a new one.' },
    type: { enum: CHART_TYPES },
    variant: {
      enum: ['clustered', 'stacked', 'percent', 'pie', 'doughnut'],
      description: 'bar: clustered|stacked|percent. area: stacked|percent. mekko: percent (100%) | stacked (needs widths). pie: pie|doughnut.',
    },
    orientation: { enum: ['vertical', 'horizontal'], description: 'Bar charts: vertical columns (default) or horizontal bars.' },
    title: { type: 'string', description: 'Chart title above the chart.' },
    subtitle: { type: 'string', description: 'Line under the title, usually the unit, e.g. "EUR m".' },
    note: { type: 'string', description: 'Small text below the chart, e.g. "Source: Annual report".' },
    categories: { type: 'array', items: { type: 'string' }, description: 'X-axis labels. Not used by gantt.' },
    series: {
      type: 'array',
      items: {
        type: 'object',
        required: ['name', 'values'],
        properties: {
          name: { type: 'string' },
          values: {
            type: 'array',
            items: { anyOf: [{ type: 'number' }, { type: 'null' }, { const: '=' }] },
            description: 'One per category. Waterfall: first value is the start, later values are deltas, "=" draws a total.',
          },
          color,
          pointColors: { type: 'array', items: { anyOf: [color, { type: 'null' }] }, description: 'Per-value colour overrides; null keeps the series colour. Pie: slice colours.' },
          type: { enum: ['bar', 'line'], description: 'Column charts (clustered or stacked): "line" draws this series as a line over the columns.' },
          axis: {
            enum: ['primary', 'secondary'],
            description: 'Lines (and line series over clustered columns): "secondary" measures this series on a second value axis at the right, for a different unit or size.',
          },
          lineStyle: {
            type: 'object',
            description: 'Line series: {width in points, dash: solid | dash | dot, marker: circle | square | diamond | triangle | none, markerSize in points}, e.g. a dashed line without markers for a forecast.',
            properties: {
              width: { type: 'number', minimum: 0.25, maximum: 12 },
              dash: { enum: ['solid', 'dash', 'dot'] },
              marker: { enum: ['circle', 'square', 'diamond', 'triangle', 'none'] },
              markerSize: { type: 'number', minimum: 1, maximum: 20 },
            },
          },
        },
      },
    },
    widths: { type: 'array', items: { type: 'number' }, description: 'Mekko column widths (optional for percent Mekko).' },
    tasks: {
      type: 'array',
      description: 'Gantt rows. Omit end for a milestone.',
      items: {
        type: 'object',
        required: ['name', 'start'],
        properties: {
          name: { type: 'string' },
          start: { type: 'string', format: 'date' },
          end: { type: 'string', format: 'date' },
          color,
          note: { type: 'string' },
        },
      },
    },
    labels: {
      type: 'object',
      properties: {
        values: { type: 'boolean' },
        totals: { type: 'boolean', description: 'Totals above stacked columns, Mekko columns; for pies and doughnuts the sum in the middle (above `center`).' },
        decimals: { type: 'integer', minimum: 0, maximum: 6 },
        prefix: { type: 'string', description: 'e.g. "$"' },
        suffix: { type: 'string', description: 'e.g. "m" or "%"' },
        scale: { enum: ['none', 'thousands', 'millions', 'billions'], description: 'Divide values for display; pair with a suffix like "k" or "m".' },
        negative: { enum: ['minus', 'parentheses'], description: 'Show -5 or (5).' },
        percent: { type: 'boolean', description: '100% charts and pies: label shares in % (default true) or raw values. Prefer `show`.' },
        show: {
          enum: ['value', 'percent', 'both'],
          description:
            'What value labels show: the value, its share in % (of its column; of the series total when there is one series; of the whole pie) or both, e.g. "12 (40%)". Default: % in 100% charts and pies, else the value.',
        },
        totalsShow: { enum: ['value', 'percent', 'both'], description: 'What totals show: the value (default), the share of all totals in %, or both. The centre total of a pie in % is 100%.' },
      },
    },
    legend: {
      enum: ['top', 'bottom', 'right', 'none', 'series', 'free'],
      description:
        '"series" names each series right beside it instead of a legend (lines and areas at their ends, stacked columns and Mekkos at the last column, pie slices next to each slice): the cleanest look. ' +
        '"none" shows no legend and no names. "free" places the legend at legendAt.',
    },
    center: {
      type: 'string',
      description: 'Pies and doughnuts: text in the middle (a pie gets a disc for it), e.g. "Revenue 2025"; with labels.totals the total stands above it.',
    },
    legendAt: {
      type: 'object',
      required: ['x', 'y'],
      description: 'With legend "free": top-left corner of the legend as fractions of the chart (0..1).',
      properties: { x: { type: 'number', minimum: 0, maximum: 1 }, y: { type: 'number', minimum: 0, maximum: 1 } },
    },
    legendColumns: { type: 'integer', minimum: 1, description: 'Legend entries per row: 1 = one below the other; leave out to flow in one row.' },
    axis: {
      description: 'true = value axis with gridlines. Or an object to switch each part on/off and fix the range.',
      anyOf: [
        { type: 'boolean' },
        {
          type: 'object',
          additionalProperties: false,
          properties: {
            value: { type: 'boolean', description: 'Value axis tick labels (default false).' },
            gridlines: { type: 'boolean', description: 'Gridlines (default = value).' },
            categories: { type: 'boolean', description: 'Category labels (default true).' },
            line: { type: 'boolean', description: 'Baseline at zero (default true).' },
            min: { type: 'number' },
            max: { type: 'number' },
            title: { type: 'string', description: 'Value axis title, e.g. "EUR m".' },
            categoryTitle: { type: 'string', description: 'Category axis title, e.g. "Fiscal year".' },
            secondaryTitle: { type: 'string', description: 'Title of the secondary (right) value axis.' },
            scale: { enum: ['linear', 'log'], description: '"log": logarithmic value axis, for values spanning several powers of ten (clustered columns and lines, positive values).' },
            break: {
              type: 'object',
              required: ['from', 'to'],
              description: 'Axis break: the value range from..to is cut out, so one very tall bar does not squash the others. Bars crossing it are drawn cut.',
              properties: { from: { type: 'number' }, to: { type: 'number' } },
            },
          },
        },
      ],
    },
    markers: {
      anyOf: [{ type: 'boolean' }, { enum: ['circle', 'square', 'diamond', 'triangle', 'none'] }],
      description: "Line charts: markers on the data points. true (default): the theme's shape; false: none; a shape for every line (a series' lineStyle.marker wins).",
    },
    decorations: {
      type: 'array',
      items: {
        oneOf: [
          { type: 'object', required: ['type', 'from', 'to'], properties: { type: { const: 'cagr' }, from: index, to: index } },
          { type: 'object', required: ['type', 'from', 'to'], properties: { type: { const: 'difference' }, from: index, to: index } },
          { type: 'object', required: ['type', 'value'], properties: { type: { const: 'valueLine' }, value: { type: 'number' }, label: { type: 'string' } } },
          {
            type: 'object',
            required: ['type', 'from', 'to'],
            description: 'Step change: an arrow from the level of one column (or one segment of it: fromSeries) to another, labelled with the change.',
            properties: {
              type: { const: 'step' },
              from: index,
              to: index,
              fromSeries: { type: 'integer', minimum: 0, description: 'Segment (series index) at "from"; leave out for the whole column (its total).' },
              toSeries: { type: 'integer', minimum: 0, description: 'Segment (series index) at "to"; leave out for the whole column.' },
              at: {
                type: 'number',
                description: 'Where the arrow stands along the categories, in category steps (0 = middle of the first column, 1.5 = between the second and third); leave out for just beside the target.',
              },
            },
          },
        ],
      },
    },
    data: {
      type: 'object',
      required: ['source'],
      description: 'Link to an Excel/CSV file; refreshed by `datum refresh`, or live by DATUM Desktop.',
      properties: {
        source: { type: 'string', description: 'Path relative to the deck, absolute path, or the OneDrive/SharePoint URL of the workbook.' },
        sheet: { type: 'string' },
        range: { type: 'string' },
        name: { type: 'string', description: 'Named range in the workbook; preferred over sheet/range.' },
        transpose: { type: 'boolean' },
        updated: { type: 'string', description: 'Set automatically after each refresh.' },
        auto: { type: 'boolean', description: 'DATUM Desktop redraws the chart when the data changes (default true).' },
      },
    },
    frame: {
      type: 'object',
      description: 'Position on the slide in points (16:9 slide = 960 x 540). Omit to keep or use the default.',
      properties: { x: { type: 'number' }, y: { type: 'number' }, w: { type: 'number' }, h: { type: 'number' } },
    },
    style: {
      type: 'object',
      description:
        'Per-chart theme overrides, same shape as a theme file. style.elements styles single elements, e.g. {"baseline": {"width": 2}, "total:2": {"hidden": true}, ' +
        '"label:0:3": {"bold": true, "color": "accent2"}, "category-axis:4": {"bold": true}}; hidden: true deletes that element.',
    },
  },
} as const;
