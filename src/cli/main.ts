#!/usr/bin/env node
/**
 * `datum` command-line interface. Output is JSON wherever it is data, so
 * scripts and agents can parse it; errors go to stderr with exit code 1.
 * install, uninstall and status print a readable checklist instead when run
 * in a terminal.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { parseArgs } from 'node:util';
import { CHART_SCHEMA } from '../core/schema.ts';
import { CHART_TYPES } from '../core/spec.ts';
import type { ChartSpec, ChartType } from '../core/types.ts';
import * as ops from '../node/ops.ts';

const HELP = `DATUM - data-driven PowerPoint charts

Usage: datum <command> [options]

Decks
  new <deck.pptx> [--theme t.json]          Create an empty deck
  list <deck.pptx>                          List charts (JSON)
  get <deck.pptx> <id>                      Print a chart spec (JSON)
  set <deck.pptx> <spec.json|-> [--slide N] [--title T]
                                            Add a chart, or update the one with the same id
  remove <deck.pptx> <id>                   Delete a chart
  refresh <deck.pptx>                       Re-read linked Excel/CSV data and redraw
  export-data <deck.pptx> <id> -o data.xlsx [--no-link]
                                            Write a chart's data to Excel/CSV and link it,
                                            so edits in Excel come back with refresh

Whole-deck editing (ideal for agents)
  export <deck.pptx> [-o deck.json]         Theme + all chart specs as one JSON file
  apply <deck.pptx> <deck.json>             Write that JSON back into the deck

Themes and data
  theme <deck.pptx> [theme.json]            Show the deck theme, or set it and redraw
  import <data.xlsx|csv> --type T [--variant V] [--sheet S] [--range A1:D5]
         [--name RANGE] [--transpose] [--link <deck.pptx>]
                                            Turn a data file into a spec (JSON)
  preview <deck.pptx|spec.json> [id] [-o out.svg]   Render a chart to SVG

Agents
  schema                                    JSON Schema of the chart spec
  mcp                                       Run as an MCP server on stdio

DATUM Desktop (live Excel links, in-place updates; Windows and macOS)
  install [--port N] [--theme t.json]       Set up for this user: certificate, PowerPoint
                                            and Excel add-in, start at sign-in
  uninstall                                 Remove all of that again
  status                                    Check the setup: what works, what to fix
  serve [--port N]                          Run the local server in the foreground

Options: -h, --help   -v, --version`;

/**
 * Runs the CLI.
 *
 * Args:
 *   argv: Arguments after the executable and script name.
 */
async function main(argv: string[]): Promise<void> {
  const { values: o, positionals } = parseArgs({
    args: argv,
    allowPositionals: true,
    options: {
      theme: { type: 'string' },
      slide: { type: 'string' },
      title: { type: 'string' },
      type: { type: 'string' },
      variant: { type: 'string' },
      sheet: { type: 'string' },
      range: { type: 'string' },
      name: { type: 'string' },
      'no-link': { type: 'boolean' },
      transpose: { type: 'boolean' },
      link: { type: 'string' },
      port: { type: 'string' },
      output: { type: 'string', short: 'o' },
      help: { type: 'boolean', short: 'h' },
      version: { type: 'boolean', short: 'v' },
    },
  });
  const [cmd, a, b] = positionals;
  const need = (v: string | undefined, what: string) => {
    if (!v) throw new Error(`Missing ${what}. Run: datum --help`);
    return v;
  };
  const out = (data: unknown) => {
    const text = typeof data === 'string' ? data : JSON.stringify(data, null, 2);
    if (o.output) writeFileSync(o.output, text);
    else process.stdout.write(`${text}\n`);
  };

  if (o.version) return out(VERSION);
  if (o.help || !cmd) return out(HELP);

  switch (cmd) {
    case 'new':
      ops.newDeck(need(a, 'deck path'), o.theme);
      return out({ created: a });
    case 'list':
      return out(ops.listCharts(need(a, 'deck path')));
    case 'get':
      return out(ops.getChart(need(a, 'deck path'), need(b, 'chart id')).spec);
    case 'set': {
      const src = need(b, 'spec file (or - for stdin)');
      const spec = (src === '-' ? JSON.parse(readFileSync(0, 'utf8')) : ops.readJson(src)) as ChartSpec;
      const ref = ops.setChart(need(a, 'deck path'), spec, { slide: o.slide ? Number(o.slide) : undefined, title: o.title });
      return out({ id: ref.id, slide: ref.slide });
    }
    case 'remove':
      ops.removeChart(need(a, 'deck path'), need(b, 'chart id'));
      return out({ removed: b });
    case 'refresh':
      return out(ops.refresh(need(a, 'deck path')));
    case 'export-data': {
      // -o is the data file here, so the result goes to stdout.
      const result = ops.exportData(need(a, 'deck path'), need(b, 'chart id'), need(o.output, '-o data.xlsx'), !o['no-link']);
      process.stdout.write(`${JSON.stringify(result, null, 2)}\n`);
      return;
    }
    case 'export':
      return out(ops.exportDeck(need(a, 'deck path')));
    case 'apply':
      return out({ charts: ops.applyDoc(need(a, 'deck path'), ops.readJson(need(b, 'JSON document'))) });
    case 'theme':
      if (b) return out({ rerendered: ops.setTheme(need(a, 'deck path'), ops.readJson(b)) });
      return out(ops.openDeck(need(a, 'deck path')).theme);
    case 'import': {
      const type = need(o.type, '--type') as ChartType;
      if (!CHART_TYPES.includes(type)) throw new Error(`--type must be one of ${CHART_TYPES.join(', ')}`);
      return out(
        ops.importData(need(a, 'data file'), type, {
          sheet: o.sheet,
          range: o.range,
          name: o.name,
          transpose: o.transpose,
          variant: o.variant as ChartSpec['variant'],
          link: Boolean(o.link),
          deckDir: o.link ? dirname(o.link) : undefined,
        }),
      );
    }
    case 'preview':
      return out(ops.preview(need(a, 'deck or spec path'), b));
    case 'schema':
      return out(CHART_SCHEMA);
    case 'mcp': {
      const { serve } = await import('../mcp/server.ts');
      return serve(VERSION);
    }
    case 'install':
    case 'uninstall':
    case 'status':
    case 'serve': {
      const desktop = await import('../desktop/install.ts');
      const port = o.port ? Number(o.port) : undefined;
      if (port !== undefined && !(port > 0 && port < 65536)) throw new Error('--port must be a number between 1 and 65535');
      if (cmd === 'serve') return desktop.serve(port ?? desktop.DEFAULT_PORT, VERSION);
      // A person at a terminal gets a checklist; scripts and agents get JSON.
      const human = process.stdout.isTTY && !o.output;
      if (cmd === 'uninstall') {
        const r = await desktop.uninstall(port);
        return out(human ? r.note : r);
      }
      const r = cmd === 'status' ? await desktop.status(port, VERSION) : await desktop.install({ port, theme: o.theme, version: VERSION, log: (l) => process.stderr.write(`${l}\n`) });
      return out(human ? desktop.checklist(r) : r);
    }
    default:
      throw new Error(`Unknown command "${cmd}". Run: datum --help`);
  }
}

declare const __VERSION__: string | undefined;
const VERSION = typeof __VERSION__ === 'string' ? __VERSION__ : 'dev';

main(process.argv.slice(2)).catch((e: Error) => {
  process.stderr.write(`datum: ${e.message}\n`);
  process.exit(1);
});
