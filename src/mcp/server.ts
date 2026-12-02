/**
 * Minimal Model Context Protocol server over stdio (newline-delimited
 * JSON-RPC 2.0). Agents such as GitHub Copilot or Claude start it locally
 * with `datum mcp`; nothing is hosted and nothing leaves the machine.
 */
import { createInterface } from 'node:readline';
import { CHART_SCHEMA } from '../core/schema.ts';
import { CHART_TYPES } from '../core/spec.ts';
import type { ChartSpec, ChartType } from '../core/types.ts';
import * as ops from '../node/ops.ts';

const deck = { type: 'string', description: 'Path to the .pptx file (relative to the workspace)' };
const id = { type: 'string', description: 'Chart id (see datum_list_charts)' };

interface Tool {
  name: string;
  description: string;
  inputSchema: Record<string, unknown>;
  run: (args: Record<string, unknown>) => unknown;
}

const TOOLS: Tool[] = [
  {
    name: 'datum_list_charts',
    description: 'List all DATUM charts in a PowerPoint deck with id, slide number and a summary.',
    inputSchema: { type: 'object', required: ['deck'], properties: { deck } },
    run: (a) => ops.listCharts(a.deck as string),
  },
  {
    name: 'datum_get_chart',
    description: 'Get the full JSON spec of one chart (data, type, labels, decorations, style).',
    inputSchema: { type: 'object', required: ['deck', 'id'], properties: { deck, id } },
    run: (a) => ops.getChart(a.deck as string, a.id as string).spec,
  },
  {
    name: 'datum_set_chart',
    description:
      'Create a chart, or update an existing one by passing its id. To edit, get the spec, change it and pass it back whole. ' +
      'New charts go on a new slide unless `slide` is given. The deck is created if missing.',
    inputSchema: {
      type: 'object',
      required: ['deck', 'spec'],
      properties: {
        deck,
        spec: CHART_SCHEMA,
        slide: { type: 'integer', minimum: 1, description: 'Target slide for a new chart' },
        title: { type: 'string', description: 'Title for a newly created slide' },
      },
    },
    run: (a) => ops.setChart(a.deck as string, a.spec as ChartSpec, { slide: a.slide as number, title: a.title as string }),
  },
  {
    name: 'datum_remove_chart',
    description: 'Delete a chart from the deck.',
    inputSchema: { type: 'object', required: ['deck', 'id'], properties: { deck, id } },
    run: (a) => {
      ops.removeChart(a.deck as string, a.id as string);
      return { removed: a.id };
    },
  },
  {
    name: 'datum_refresh',
    description: 'Re-read linked Excel/CSV files for all charts with a data link and redraw them.',
    inputSchema: { type: 'object', required: ['deck'], properties: { deck } },
    run: (a) => ops.refresh(a.deck as string),
  },
  {
    name: 'datum_get_theme',
    description: 'Get the effective deck theme (fonts, palette, semantic colours, number format).',
    inputSchema: { type: 'object', required: ['deck'], properties: { deck } },
    run: (a) => ops.openDeck(a.deck as string).theme,
  },
  {
    name: 'datum_set_theme',
    description: 'Store a (partial) theme in the deck and redraw all charts. Only include keys to change, e.g. {"palette": ["#003366", "#6699CC"]}.',
    inputSchema: { type: 'object', required: ['deck', 'theme'], properties: { deck, theme: { type: 'object' } } },
    run: (a) => ({ rerendered: ops.setTheme(a.deck as string, a.theme as object) }),
  },
  {
    name: 'datum_import_data',
    description: 'Build a chart spec from an .xlsx/.csv/.tsv file (categories in the header row, one series per row). Returns the spec without writing it.',
    inputSchema: {
      type: 'object',
      required: ['file', 'type'],
      properties: {
        file: { type: 'string' },
        type: { enum: CHART_TYPES },
        variant: { enum: ['clustered', 'stacked', 'percent', 'pie', 'doughnut'] },
        sheet: { type: 'string' },
        range: { type: 'string', description: 'A1 range, e.g. B2:F6' },
        name: { type: 'string', description: 'Named range (preferred over sheet/range)' },
        transpose: { type: 'boolean' },
        link: { type: 'boolean', description: 'Keep a link so datum_refresh can update it later' },
      },
    },
    run: (a) => ops.importData(a.file as string, a.type as ChartType, a as Parameters<typeof ops.importData>[2]),
  },
  {
    name: 'datum_export_data',
    description:
      "Write a chart's data to an .xlsx (named range DATUM_<id>) or .csv file and link the chart to it. People can then edit the numbers in Excel; datum_refresh brings them back.",
    inputSchema: {
      type: 'object',
      required: ['deck', 'id', 'file'],
      properties: { deck, id, file: { type: 'string', description: 'Target .xlsx or .csv path' }, link: { type: 'boolean', description: 'Link the chart to the file (default true)' } },
    },
    run: (a) => ops.exportData(a.deck as string, a.id as string, a.file as string, a.link !== false),
  },
  {
    name: 'datum_preview',
    description: 'Render a chart to SVG markup to check the result visually.',
    inputSchema: { type: 'object', required: ['deck'], properties: { deck, id } },
    run: (a) => ops.preview(a.deck as string, a.id as string | undefined),
  },
];

interface Request {
  jsonrpc: '2.0';
  id?: number | string;
  method: string;
  params?: Record<string, unknown>;
}

/**
 * Handles one JSON-RPC message.
 *
 * Args:
 *   msg: The parsed request or notification.
 *   version: Server version reported to clients.
 *
 * Returns:
 *   The response object, or undefined for notifications.
 */
export function handle(msg: Request, version: string): object | undefined {
  if (msg.id === undefined) return undefined;
  const reply = (result: unknown) => ({ jsonrpc: '2.0', id: msg.id, result });
  switch (msg.method) {
    case 'initialize':
      return reply({
        protocolVersion: (msg.params?.protocolVersion as string) ?? '2025-06-18',
        capabilities: { tools: {} },
        serverInfo: { name: 'datum', version },
        instructions:
          'DATUM edits data-driven charts in .pptx files. Typical flow: datum_list_charts -> datum_get_chart -> modify the spec -> datum_set_chart. ' +
          'Close the deck in PowerPoint before writing.',
      });
    case 'ping':
      return reply({});
    case 'tools/list':
      return reply({ tools: TOOLS.map(({ run: _run, ...t }) => t) });
    case 'tools/call': {
      const tool = TOOLS.find((t) => t.name === msg.params?.name);
      if (!tool) return { jsonrpc: '2.0', id: msg.id, error: { code: -32602, message: `Unknown tool: ${msg.params?.name}` } };
      try {
        const result = tool.run((msg.params?.arguments as Record<string, unknown>) ?? {});
        return reply({ content: [{ type: 'text', text: typeof result === 'string' ? result : JSON.stringify(result, null, 2) }] });
      } catch (e) {
        return reply({ content: [{ type: 'text', text: (e as Error).message }], isError: true });
      }
    }
    default:
      return { jsonrpc: '2.0', id: msg.id, error: { code: -32601, message: `Method not found: ${msg.method}` } };
  }
}

/**
 * Serves MCP on stdin/stdout until stdin closes.
 *
 * Args:
 *   version: Server version reported to clients.
 */
export function serve(version: string): void {
  const rl = createInterface({ input: process.stdin });
  rl.on('line', (line) => {
    if (!line.trim()) return;
    let response: object | undefined;
    try {
      response = handle(JSON.parse(line) as Request, version);
    } catch {
      response = { jsonrpc: '2.0', id: null, error: { code: -32700, message: 'Parse error' } };
    }
    if (response) process.stdout.write(`${JSON.stringify(response)}\n`);
  });
}
