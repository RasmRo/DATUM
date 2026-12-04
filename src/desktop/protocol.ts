/**
 * Messages between DATUM Desktop and the task panes (types only, shared by
 * the Node server and the browser code).
 *
 * The panes are served by DATUM Desktop, so all requests are same-origin:
 *   GET  /api/status              Is DATUM Desktop running? (version)
 *   GET  /api/events?role&client&doc   Server-sent events (see DesktopEvent)
 *   POST /api/interest            PowerPoint: the links in this deck
 *   POST /api/data                Excel: current values of requested cells
 *   POST /api/active              PowerPoint: this window was used last
 *   POST /api/send                Excel: this chart to PowerPoint, to be placed (or queued)
 *   POST /api/copy                Excel: put this chart on the clipboard, for Ctrl+V in PowerPoint
 *   POST /api/write               PowerPoint: new values for linked cells (an agent changed the data)
 *   POST /api/unlink              Excel: the user deleted the frame around linked cells (or undid that)
 *   POST /api/open                Open a linked workbook in Excel
 *   POST /api/export              Save a new workbook next to the deck and open it
 *   POST /api/place               PowerPoint: put a chart's data into the deck's workbook
 *   POST /api/agent-reply         PowerPoint: the answer to an agent request
 *
 * And for AI agents on this computer (the MCP server, `datum mcp`), with the
 * key from agent.json in DATUM Desktop's folder (see agent.ts):
 *   POST /api/agent               Run an AgentOp in an open presentation
 */
import type { ChartSpec, DeepPartial, Theme } from '../core/types.ts';
import type { LinkRef } from '../data/links.ts';
import type { Table } from '../data/table.ts';

/** Cells a PowerPoint deck needs from one workbook, keyed by `linkKey`. */
export interface CellRequest {
  key: string;
  name?: string;
  sheet?: string;
  range?: string;
}

/** Where a link's data currently comes from. */
export interface LinkStatus {
  source: string;
  key: string;
  /** Local file, when found. */
  path: string | null;
  /** The workbook is open in Excel with DATUM, so changes arrive as you type. */
  live: boolean;
  error?: string;
}

/** Events pushed to the task panes. */
export type DesktopEvent =
  /** To Excel: the cells PowerPoint wants from this workbook. */
  | { type: 'interest'; cells: CellRequest[] }
  /** To PowerPoint: new values for a link (from Excel as you type, or from the saved file). */
  | { type: 'data'; source: string; key: string; table: Table; live: boolean; address?: string }
  /** To PowerPoint: status of every link it registered. */
  | { type: 'links'; links: LinkStatus[] }
  /** To PowerPoint: a chart sent from Excel; the user clicks where it goes. */
  | { type: 'insert'; spec: ChartSpec }
  /** To Excel: write a chart's data below the cells in use and name it `name`. */
  | { type: 'place'; name: string; table: Table; title?: string }
  /** To Excel: put new values into the linked cells named `name` (resized to fit). */
  | { type: 'write'; name: string; table: Table }
  /** To PowerPoint: this chart was copied in Excel; when it is pasted, it gets the deck's look. */
  | { type: 'copied'; id: string }
  /**
   * To PowerPoint: the cells named `name` in workbook `source` no longer feed
   * a chart (its frame was deleted): charts keep their data and drop the
   * link. `relink`: the frame is back (undo), so the link is too.
   */
  | { type: 'unlink'; source: string; name: string; relink?: boolean }
  /** To PowerPoint: an AI agent's request; answer with POST /api/agent-reply. */
  | { type: 'agent'; id: string; op: AgentOp; args: Record<string, unknown> };

/**
 * What agents can do in an open presentation (run by the PowerPoint pane):
 *   list      Charts in the deck: id, slide, type, title, which is selected.
 *   get       One chart's spec (`id`), or the selected chart's.
 *   set       Update a chart (`spec` with its id) or insert one (`spec`, `slide`).
 *   remove    Delete a chart (`id`).
 *   show      Go to a chart's slide and select it (`id`).
 *   theme     The deck's theme in full.
 *   setTheme  Change the deck's theme (`theme`, partial) and redraw all charts.
 *   preview   A chart as SVG (`id`, or the selected chart).
 *   refresh   Update linked charts from their workbooks.
 */
export type AgentOp = 'list' | 'get' | 'set' | 'remove' | 'show' | 'theme' | 'setTheme' | 'preview' | 'refresh';

/** The agent operations, for validation. */
export const AGENT_OPS: AgentOp[] = ['list', 'get', 'set', 'remove', 'show', 'theme', 'setTheme', 'preview', 'refresh'];

/** A chart to put on the clipboard (`POST /api/copy`), with the theme to draw it in. */
export interface CopyRequest {
  spec: ChartSpec;
  theme?: DeepPartial<Theme>;
}

/** A presentation open in PowerPoint with DATUM, as agents see it. */
export interface OpenDeck {
  /** Path or URL as Office reports it; empty for a new, unsaved presentation. */
  doc: string;
  /** The file on this computer, when known (also for synced OneDrive files). */
  path: string | null;
  /** The window used last (where requests without a deck go). */
  current: boolean;
}

export type { LinkRef };
