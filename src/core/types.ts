/**
 * Shared type definitions for DATUM.
 *
 * Three layers, each plain JSON so humans and agents can read and write them:
 *   - `ChartSpec`: what to show (data, chart type, options).
 *   - `Theme`: how it looks (fonts, palette, spacing); the corporate branding.
 *   - `Scene`: the computed drawing (rects, lines, text) that renderers turn
 *     into SVG or PowerPoint shapes.
 *
 * All geometry is in points (1/72 inch), PowerPoint's native unit.
 */

/** Supported chart types. */
export type ChartType = 'bar' | 'waterfall' | 'line' | 'area' | 'mekko' | 'gantt';

/** Stacking mode for bar, area and mekko charts. */
export type Variant = 'clustered' | 'stacked' | 'percent';

/** Position and size of a chart on the slide, in points. */
export interface Frame {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** One data series (a row in the datasheet). */
export interface Series {
  name: string;
  /** One value per category; `null` leaves a gap. Waterfall uses `"="` for totals. */
  values: Array<number | null | '='>;
  /** Hex colour (`#1E3A8A`) or theme colour key (`accent2`, `positive`, ...). */
  color?: string;
}

/** A Gantt task or milestone. */
export interface Task {
  name: string;
  /** ISO date `YYYY-MM-DD`. */
  start: string;
  /** ISO date; omit for a milestone. */
  end?: string;
  color?: string;
  /** Optional free text shown right of the bar. */
  note?: string;
}

/** Annotation drawn on top of a chart. */
export type Decoration =
  | { type: 'cagr'; from: number; to: number }
  | { type: 'difference'; from: number; to: number }
  | { type: 'valueLine'; value: number; label?: string };

/** Link to an external data source, refreshed by `datum refresh`. */
export interface DataLink {
  /** Path relative to the deck, e.g. `data/sales.xlsx` or `sales.csv`. */
  source: string;
  /** Worksheet name (xlsx only); defaults to the first sheet. */
  sheet?: string;
  /** A1 range, e.g. `A1:E6`; defaults to the used range. */
  range?: string;
  /** When true, series are in columns instead of rows. */
  transpose?: boolean;
}

/** Label options. */
export interface Labels {
  /** Show value labels on segments/points. Default true. */
  values?: boolean;
  /** Show totals above stacks. Default true for stacked bars. */
  totals?: boolean;
  /** Decimal places; defaults to the theme. */
  decimals?: number;
  /** Text appended to values, e.g. `%` or `m`. */
  suffix?: string;
  /** Text prepended to values, e.g. `$`. */
  prefix?: string;
}

/** The complete, user-editable description of one chart. */
export interface ChartSpec {
  /** Stable identifier used by the CLI and agents. Generated when omitted. */
  id?: string;
  type: ChartType;
  variant?: Variant;
  /** Category labels (x axis). Not used by Gantt. */
  categories?: string[];
  series?: Series[];
  /** Mekko only: column widths in units. Omit for a 100% Mekko. */
  widths?: number[];
  /** Gantt only. */
  tasks?: Task[];
  labels?: Labels;
  /** `bottom` (default), `right` or `none`. */
  legend?: 'bottom' | 'right' | 'none';
  /** Show a value axis with gridlines. Default false (think-cell style). */
  axis?: boolean;
  decorations?: Decoration[];
  data?: DataLink;
  frame?: Frame;
  /** Per-chart theme overrides, merged over the deck theme. */
  style?: DeepPartial<Theme>;
}

/** Corporate branding and chart defaults. */
export interface Theme {
  name: string;
  font: { family: string; size: number; color: string };
  /** Series colours in order; referenced as `accent1`, `accent2`, ... */
  palette: string[];
  /** Semantic colours, referenced by key. */
  colors: {
    positive: string;
    negative: string;
    total: string;
    axis: string;
    grid: string;
    muted: string;
    background: string;
  };
  chart: {
    /** Gap between categories as a fraction of the category width. */
    gap: number;
    /** Gap between Mekko columns in points. */
    mekkoGap: number;
    /** Line width for line charts in points. */
    lineWidth: number;
    /** Marker diameter for line charts in points; 0 hides markers. */
    marker: number;
    /** Axis and connector line width in points. */
    axisWidth: number;
    /** Corner radius of Gantt bars in points. */
    barRadius: number;
  };
  number: { decimals: number; thousands: string; decimal: string };
}

/** Recursively optional version of `T`, used for overrides. */
export type DeepPartial<T> = { [K in keyof T]?: T[K] extends object ? DeepPartial<T[K]> : T[K] };

/** Text alignment. */
export type Align = 'l' | 'c' | 'r';
export type VAlign = 't' | 'm' | 'b';

/** Line end decoration. */
export type LineEnd = 'none' | 'arrow';

/** Primitive drawing instructions produced by chart layouts. */
export type Node =
  | { kind: 'rect'; x: number; y: number; w: number; h: number; fill: string; stroke?: string; radius?: number; name?: string }
  | { kind: 'ellipse'; x: number; y: number; w: number; h: number; fill: string; stroke?: string }
  | {
      kind: 'line';
      x1: number;
      y1: number;
      x2: number;
      y2: number;
      stroke: string;
      width: number;
      dash?: boolean;
      start?: LineEnd;
      end?: LineEnd;
    }
  | { kind: 'path'; points: Array<[number, number]>; closed: boolean; fill?: string; stroke?: string; width?: number }
  | {
      kind: 'text';
      x: number;
      y: number;
      w: number;
      h: number;
      text: string;
      size: number;
      color: string;
      bold?: boolean;
      align: Align;
      valign: VAlign;
      /** Optional background bubble, e.g. for CAGR labels. */
      fill?: string;
      stroke?: string;
    };

/** A computed chart drawing, relative to the chart frame's top-left corner. */
export interface Scene {
  w: number;
  h: number;
  font: string;
  nodes: Node[];
}
