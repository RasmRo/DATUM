/**
 * JSON Schema for chart specs, used by `datum schema` and the MCP server so
 * agents know the exact format without reading the source.
 */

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
    type: { enum: ['bar', 'waterfall', 'line', 'area', 'mekko', 'gantt'] },
    variant: {
      enum: ['clustered', 'stacked', 'percent'],
      description: 'bar: clustered|stacked|percent. area: stacked|percent. mekko: percent (100%) | stacked (needs widths).',
    },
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
        prefix: { type: 'string' },
        suffix: { type: 'string' },
      },
    },
    legend: { enum: ['bottom', 'right', 'none'] },
    axis: { type: 'boolean', description: 'Show a value axis with gridlines.' },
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
      description: 'Link to a file relative to the deck; refreshed by `datum refresh`.',
      properties: { source: { type: 'string' }, sheet: { type: 'string' }, range: { type: 'string' }, transpose: { type: 'boolean' } },
    },
    frame: {
      type: 'object',
      description: 'Position on the slide in points (16:9 slide = 960 x 540). Omit to keep or use the default.',
      properties: { x: { type: 'number' }, y: { type: 'number' }, w: { type: 'number' }, h: { type: 'number' } },
    },
    style: { type: 'object', description: 'Per-chart theme overrides, same shape as a theme file.' },
  },
} as const;
