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
        totals: { type: 'boolean' },
        decimals: { type: 'integer', minimum: 0, maximum: 6 },
        prefix: { type: 'string', description: 'e.g. "$"' },
        suffix: { type: 'string', description: 'e.g. "m" or "%"' },
        scale: { enum: ['none', 'thousands', 'millions', 'billions'], description: 'Divide values for display; pair with a suffix like "k" or "m".' },
        negative: { enum: ['minus', 'parentheses'], description: 'Show -5 or (5).' },
        percent: { type: 'boolean', description: '100% charts and pies: label shares in % (default true) or raw values.' },
      },
    },
    legend: { enum: ['top', 'bottom', 'right', 'none'] },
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
          },
        },
      ],
    },
    markers: { type: 'boolean', description: 'Line charts: dots on data points (default true).' },
    decorations: {
      type: 'array',
      items: {
        oneOf: [
          { type: 'object', required: ['type', 'from', 'to'], properties: { type: { const: 'cagr' }, from: index, to: index } },
          { type: 'object', required: ['type', 'from', 'to'], properties: { type: { const: 'difference' }, from: index, to: index } },
          { type: 'object', required: ['type', 'value'], properties: { type: { const: 'valueLine' }, value: { type: 'number' }, label: { type: 'string' } } },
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
    style: { type: 'object', description: 'Per-chart theme overrides, same shape as a theme file.' },
  },
} as const;
