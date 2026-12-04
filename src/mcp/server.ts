/**
 * Minimal Model Context Protocol server over stdio (newline-delimited
 * JSON-RPC 2.0). Agents such as GitHub Copilot or Claude start it locally
 * with `datum mcp`; nothing is hosted and nothing leaves the machine.
 *
 * Two ways to reach a deck:
 *   - Live: the presentation open in PowerPoint, through DATUM Desktop and
 *     the DATUM pane (desktop/agent.ts). Changes appear on the slide at once,
 *     and the agent can see and use what the user selected. Used when `deck`
 *     is left out, or names a presentation that is open.
 *   - File: a .pptx on disk (node/ops.ts), for decks that are not open.
 */
import { existsSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { DESIGN_GUIDE } from '../core/guide.ts';
import { CHART_SCHEMA } from '../core/schema.ts';
import { CHART_TYPES } from '../core/spec.ts';
import type { ChartSpec, ChartType } from '../core/types.ts';
import { askDesktop, NoDesktop } from '../desktop/agent.ts';
import type { AgentOp, OpenDeck } from '../desktop/protocol.ts';
import * as ops from '../node/ops.ts';

/** How the server reaches DATUM Desktop; replaceable for tests. */
export type Ask = (op: AgentOp | 'decks', args?: Record<string, unknown>, deck?: string) => Promise<unknown>;

const realAsk: Ask = (op, args, deck) => (op === 'decks' ? askDesktop('decks') : askDesktop(op, args ?? {}, deck));

const deck = {
  type: 'string',
  description: 'A .pptx path. Leave out to work on the presentation open in PowerPoint, where the user sees changes at once.',
};
const id = { type: 'string', description: 'Chart id (from datum_list_charts)' };

/** Where a request goes. */
type Target = { live: true; deck?: string; doc: string } | { live: false; path: string };

interface Tool {
  name: string;
  description: string;
  inputSchema: Record<string, unknown>;
  run: (args: Record<string, unknown>, ask: Ask) => unknown;
}

const TOOLS: Tool[] = [
  {
    name: 'datum_list_charts',
    description:
      'List the DATUM charts in a presentation: id, slide, type, title, a summary of the data, and which chart the user has selected. ' +
      'Start here to find a chart the user talks about ("the revenue chart", "the chart on slide 3").',
    inputSchema: { type: 'object', properties: { deck } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, false);
      if (!t.live) return ops.listCharts(t.path);
      const open = (await ask('decks')) as OpenDeck[];
      const charts = await ask('list', {}, t.deck);
      return { presentation: t.doc || '(new, unsaved presentation)', charts, ...(open.length > 1 && { otherOpen: open.filter((d) => d.doc !== t.doc).map((d) => d.doc || '(unsaved)') }) };
    },
  },
  {
    name: 'datum_get_chart',
    description:
      'Get the full JSON spec of a chart (data, type, labels, axes, colours, annotations, style). ' +
      'Leave out id for the chart the user has selected in PowerPoint ("this chart").',
    inputSchema: { type: 'object', properties: { deck, id } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, false);
      if (t.live) return ask('get', { id: a.id }, t.deck);
      if (!a.id) throw new Error('id is required for a .pptx file (see datum_list_charts).');
      return ops.getChart(t.path, a.id as string).spec;
    },
  },
  {
    name: 'datum_set_chart',
    description:
      'Create a chart, or update one: get its spec, change what is asked, and pass the whole spec back with the same id ' +
      '(without an id, a second chart is created). Keep `frame` unless asked to move or resize. ' +
      'Prefer theme colours (accent1…accent6, positive, negative, total) over hex codes. ' +
      "A new chart starts with the deck's saved default design for its kind; what the spec sets wins. " +
      'Changing the data of a chart linked to Excel (data.source) also writes the new values to the workbook when it is open in Excel with DATUM; ' +
      'the result carries a note otherwise. ' +
      'In an open presentation a new chart goes on `slide` (default: the slide shown; past the last slide: a new slide). ' +
      'In a file it goes on a new slide unless `slide` is given; the file is created if missing.',
    inputSchema: {
      type: 'object',
      required: ['spec'],
      properties: {
        deck,
        spec: CHART_SCHEMA,
        slide: { type: 'integer', minimum: 1, description: 'Slide for a new chart' },
        title: { type: 'string', description: 'Title for a newly created slide (files only)' },
      },
    },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, true);
      if (t.live) return ask('set', { spec: a.spec, slide: a.slide }, t.deck);
      return ops.setChart(t.path, a.spec as ChartSpec, { slide: a.slide as number, title: a.title as string, polish: true });
    },
  },
  {
    name: 'datum_show_chart',
    description: 'Show a chart to the user: PowerPoint goes to its slide and selects it (open presentations only).',
    inputSchema: { type: 'object', required: ['id'], properties: { deck, id } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, false);
      if (!t.live) throw new Error(`${t.path} is not open in PowerPoint with DATUM; open it to show a chart.`);
      return ask('show', { id: a.id }, t.deck);
    },
  },
  {
    name: 'datum_remove_chart',
    description: 'Delete a chart.',
    inputSchema: { type: 'object', required: ['id'], properties: { deck, id } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, true);
      if (t.live) return ask('remove', { id: a.id }, t.deck);
      ops.removeChart(t.path, a.id as string);
      return { removed: a.id };
    },
  },
  {
    name: 'datum_refresh',
    description: 'Update charts linked to Excel/CSV files from those files. (Open presentations follow open workbooks by themselves.)',
    inputSchema: { type: 'object', properties: { deck } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, true);
      return t.live ? ask('refresh', {}, t.deck) : ops.refresh(t.path);
    },
  },
  {
    name: 'datum_get_theme',
    description:
      "Get the presentation's chart theme: fonts, palette, semantic colours, number format, element styles and `defaults`, " +
      'the saved default design per kind of chart (bar:stacked, line, ...).',
    inputSchema: { type: 'object', properties: { deck } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, false);
      return t.live ? ask('theme', {}, t.deck) : ops.openDeck(t.path).theme;
    },
  },
  {
    name: 'datum_set_theme',
    description:
      'Change the chart theme of the presentation and redraw every chart. Pass only the keys to change, e.g. {"palette": ["#003366", "#6699CC"]}, ' +
      '{"elements": {"baseline": {"width": 2, "dash": "dot"}}} for every chart, or {"defaults": {"bar:stacked": {"legend": "series", "labels": {"decimals": 1}}}} ' +
      'for the default design of new charts of a kind (labels, legend, legendAt, legendColumns, axis, markers, colors, style).',
    inputSchema: { type: 'object', required: ['theme'], properties: { deck, theme: { type: 'object' } } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, true);
      return t.live ? ask('setTheme', { theme: a.theme }, t.deck) : { rerendered: ops.setTheme(t.path, a.theme as object) };
    },
  },
  {
    name: 'datum_import_data',
    description:
      'Build a chart spec from an .xlsx/.csv/.tsv file (categories in the header row, one series per row). Returns the spec without writing it; ' +
      'pass it to datum_set_chart.',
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
        link: { type: 'boolean', description: 'Keep a link so the chart follows the file' },
      },
    },
    run: (a) => ops.importData(a.file as string, a.type as ChartType, a as Parameters<typeof ops.importData>[2]),
  },
  {
    name: 'datum_export_data',
    description:
      "Write a chart's data to an .xlsx (named range DATUM_<id>) or .csv file and link the chart to it, so people can edit the numbers in Excel.",
    inputSchema: {
      type: 'object',
      required: ['id', 'file'],
      properties: { deck, id, file: { type: 'string', description: 'Target .xlsx or .csv path' }, link: { type: 'boolean', description: 'Link the chart to the file (default true)' } },
    },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, true);
      const file = resolve(a.file as string);
      if (!t.live) return ops.exportData(t.path, a.id as string, file, a.link !== false);
      const spec = (await ask('get', { id: a.id }, t.deck)) as ChartSpec;
      const { name } = ops.writeData(spec, file);
      if (a.link !== false) {
        const open = ((await ask('decks')) as OpenDeck[]).find((d) => d.doc === t.doc);
        await ask('set', { spec: { ...spec, data: ops.linkTo(file, name, open?.path) } }, t.deck);
      }
      return { file, name };
    },
  },
  {
    name: 'datum_preview',
    description:
      'Look at a chart: a picture (PNG, open presentations) and its SVG. Check after every new chart or bigger change that labels are readable, ' +
      'nothing overlaps and the message is clear. Leave out id for the selected chart (open presentations) or the first chart (files).',
    inputSchema: { type: 'object', properties: { deck, id } },
    run: async (a, ask) => {
      const t = await target(a.deck, ask, false);
      return t.live ? ask('preview', { id: a.id }, t.deck) : ops.preview(t.path, a.id as string | undefined);
    },
  },
];

/**
 * Decides where a request goes: the presentation open in PowerPoint when
 * `deck` is left out or names an open one, else the file.
 *
 * Args:
 *   given: The `deck` argument.
 *   ask: Reaches DATUM Desktop.
 *   writes: The request changes the deck: a file open in PowerPoint without
 *     DATUM is refused, as PowerPoint would overwrite the change.
 */
async function target(given: unknown, ask: Ask, writes: boolean): Promise<Target> {
  const name = typeof given === 'string' && given.trim() ? given.trim() : undefined;
  let open: OpenDeck[] = [];
  try {
    open = (await ask('decks')) as OpenDeck[];
  } catch (e) {
    if (!(e instanceof NoDesktop)) throw e;
  }
  if (!name) {
    const current = open.find((d) => d.current) ?? open[0];
    if (current) return { live: true, doc: current.doc };
    throw new Error(
      'No presentation is open in PowerPoint with DATUM. Pass deck (a .pptx path), or ask the user to open the presentation and click DATUM once.',
    );
  }
  const path = resolve(name);
  const same = (a: string, b: string) => (process.platform === 'linux' ? a === b : a.toLowerCase() === b.toLowerCase());
  const hit =
    open.find((d) => d.path && same(resolve(d.path), path)) ??
    // A bare file name ("Q3.pptx") may also name an open presentation.
    (basename(name) === name && !existsSync(path) ? open.find((d) => d.doc && same(fileName(d.doc), name)) : undefined);
  if (hit) return { live: true, deck: hit.path ?? hit.doc, doc: hit.doc };
  if (writes && existsSync(join(dirname(path), `~$${basename(path)}`))) {
    throw new Error(`${path} is open in PowerPoint. Click DATUM there once so changes go live, or close the file.`);
  }
  return { live: false, path };
}

const fileName = (doc: string) => {
  const last = doc.split(/[\\/]/).pop() ?? '';
  try {
    return decodeURIComponent(last);
  } catch {
    return last;
  }
};

interface Request {
  jsonrpc: '2.0';
  id?: number | string;
  method: string;
  params?: Record<string, unknown>;
}

const INSTRUCTIONS =
  'DATUM makes consulting-style business charts (column, bar, line, area, waterfall, Mekko, pie, Gantt) in PowerPoint; each chart is a JSON spec. ' +
  'Leave out `deck` to work on the presentation open in PowerPoint: changes appear on the slide at once. Pass a .pptx path for a file. ' +
  'To change a chart: datum_list_charts (or datum_get_chart without id for the chart the user selected, "this chart"), change the spec, ' +
  'then datum_set_chart with the same id. datum_show_chart takes the user to a chart. ' +
  'Everything is in the spec: data, labels and number format, legend, axes, colours, annotations and single-element styles (style.elements); ' +
  "the deck's look is the theme (datum_set_theme), and theme.defaults holds the default design for new charts of each kind. " +
  'Keep `frame` unless asked to move the chart, and prefer theme colours (accent1…, positive, negative, total) over hex codes. ' +
  'Errors list every problem with its path; fix them all and retry.\n\n' +
  DESIGN_GUIDE +
  '\n- Check the result with datum_preview and fix what looks wrong (overlaps, crowded labels).';

/**
 * A tool result as MCP content: a chart picture becomes an image (with its
 * SVG as text), everything else JSON text.
 */
function contentOf(result: unknown): object[] {
  const pic = result as { svg?: unknown; png?: unknown } | null;
  if (pic && typeof pic === 'object' && typeof pic.svg === 'string' && typeof pic.png === 'string') {
    const data = pic.png.replace(/^data:image\/png;base64,/, '');
    return [
      { type: 'image', data, mimeType: 'image/png' },
      { type: 'text', text: pic.svg },
    ];
  }
  return [{ type: 'text', text: typeof result === 'string' ? result : JSON.stringify(result, null, 2) }];
}

/**
 * Handles one JSON-RPC message.
 *
 * Args:
 *   msg: The parsed request or notification.
 *   version: Server version reported to clients.
 *   ask: Reaches DATUM Desktop (tests pass their own).
 *
 * Returns:
 *   The response object, or undefined for notifications.
 */
export async function handle(msg: Request, version: string, ask: Ask = realAsk): Promise<object | undefined> {
  if (msg.id === undefined) return undefined;
  const reply = (result: unknown) => ({ jsonrpc: '2.0', id: msg.id, result });
  switch (msg.method) {
    case 'initialize':
      return reply({
        protocolVersion: (msg.params?.protocolVersion as string) ?? '2025-06-18',
        capabilities: { tools: {} },
        serverInfo: { name: 'datum', version },
        instructions: INSTRUCTIONS,
      });
    case 'ping':
      return reply({});
    case 'tools/list':
      return reply({ tools: TOOLS.map(({ run: _run, ...t }) => t) });
    case 'tools/call': {
      const tool = TOOLS.find((t) => t.name === msg.params?.name);
      if (!tool) return { jsonrpc: '2.0', id: msg.id, error: { code: -32602, message: `Unknown tool: ${msg.params?.name}` } };
      try {
        const result = await tool.run((msg.params?.arguments as Record<string, unknown>) ?? {}, ask);
        return reply({ content: contentOf(result) });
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
  const write = (response: object | undefined) => {
    if (response) process.stdout.write(`${JSON.stringify(response)}\n`);
  };
  rl.on('line', (line) => {
    if (!line.trim()) return;
    let msg: Request;
    try {
      msg = JSON.parse(line) as Request;
    } catch {
      return write({ jsonrpc: '2.0', id: null, error: { code: -32700, message: 'Parse error' } });
    }
    handle(msg, version).then(write, (e: Error) => write({ jsonrpc: '2.0', id: msg.id ?? null, error: { code: -32603, message: e.message } }));
  });
}
