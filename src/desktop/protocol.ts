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
 *   POST /api/send                Excel: insert this chart in PowerPoint
 *   POST /api/open                Open a linked workbook in Excel
 *   POST /api/export              Save a new workbook next to the deck and open it
 */
import type { ChartSpec } from '../core/types.ts';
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
  | { type: 'data'; source: string; key: string; table: Table; live: boolean }
  /** To PowerPoint: status of every link it registered. */
  | { type: 'links'; links: LinkStatus[] }
  /** To PowerPoint: a chart sent from Excel. */
  | { type: 'insert'; spec: ChartSpec };

export type { LinkRef };
