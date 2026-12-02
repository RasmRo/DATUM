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
export type ChartType = 'bar' | 'waterfall' | 'line' | 'area' | 'mekko' | 'pie' | 'gantt';

/** Stacking mode for bar, area and mekko charts; ring style for pie charts. */
export type Variant = 'clustered' | 'stacked' | 'percent' | 'pie' | 'doughnut';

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
  /** Per-value colour overrides (same length as `values`); `null` keeps the series colour. */
  pointColors?: Array<string | null>;
  /** Column charts: `line` draws this series as a line over the columns (combination chart). */
  type?: 'bar' | 'line';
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

/** Link to an external data source, refreshed by `datum refresh` or DATUM Desktop. */
export interface DataLink {
  /**
   * The workbook: a path relative to the deck (`data/sales.xlsx`), an
   * absolute path, or the OneDrive/SharePoint URL Excel reports.
   */
  source: string;
  /** Worksheet name (xlsx only); defaults to the first sheet. */
  sheet?: string;
  /** A1 range, e.g. `A1:E6`; defaults to the used range. */
  range?: string;
  /** Named range (preferred over `sheet`/`range`; survives inserted rows). */
  name?: string;
  /** When true, series are in columns instead of rows. */
  transpose?: boolean;
  /** ISO timestamp of the last successful update. */
  updated?: string;
  /**
   * With DATUM Desktop: redraw the chart as soon as the data changes in
   * Excel (or the file is saved). Default true; false waits for "Update".
   */
  auto?: boolean;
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
  /** Divide values before display, e.g. `millions` shows 1,500,000 as 1.5. */
  scale?: 'none' | 'thousands' | 'millions' | 'billions';
  /** How negative numbers look: `-5` (default) or `(5)`. */
  negative?: 'minus' | 'parentheses';
  /** 100% charts and pies: show shares in % (default) instead of values. */
  percent?: boolean;
}

/** Axis options. Everything can be switched on or off independently. */
export interface Axes {
  /** Value axis with tick labels. Default false (think-cell style). */
  value?: boolean;
  /** Horizontal gridlines at the ticks. Defaults to `value`. */
  gridlines?: boolean;
  /** Category labels. Default true. */
  categories?: boolean;
  /** Baseline (the zero line). Default true. */
  line?: boolean;
  /** Fixed axis minimum; automatic when omitted. */
  min?: number;
  /** Fixed axis maximum; automatic when omitted. */
  max?: number;
}

/** The complete, user-editable description of one chart. */
export interface ChartSpec {
  /** Stable identifier used by the CLI and agents. Generated when omitted. */
  id?: string;
  type: ChartType;
  variant?: Variant;
  /** Bar charts only: `vertical` columns (default) or `horizontal` bars. */
  orientation?: 'vertical' | 'horizontal';
  /** Chart title shown above the chart. */
  title?: string;
  /** Second line under the title, typically the unit, e.g. `EUR m`. */
  subtitle?: string;
  /** Small text under the chart, e.g. `Source: Annual report 2025`. */
  note?: string;
  /** Category labels (x axis). Not used by Gantt. */
  categories?: string[];
  series?: Series[];
  /** Mekko only: column widths in units. Omit for a 100% Mekko. */
  widths?: number[];
  /** Gantt only. */
  tasks?: Task[];
  labels?: Labels;
  /** `bottom` (default), `top`, `right` or `none`. */
  legend?: 'top' | 'bottom' | 'right' | 'none';
  /** Axis options; `true` is short for `{ value: true }`. */
  axis?: boolean | Axes;
  /** Line charts: dots on data points. Default true. */
  markers?: boolean;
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

/** Identifies the data point a shape belongs to. */
export interface PointRef {
  /** Series index. */
  s: number;
  /** Value index, or -1 for a shape standing for the whole series (line, area). */
  p: number;
}

/** Primitive drawing instructions produced by chart layouts. */
export type Node =
  | { kind: 'rect'; x: number; y: number; w: number; h: number; fill: string; stroke?: string; radius?: number; name?: string; ref?: PointRef }
  | { kind: 'ellipse'; x: number; y: number; w: number; h: number; fill: string; stroke?: string; ref?: PointRef }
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
  | {
      kind: 'path';
      points: Array<[number, number]>;
      closed: boolean;
      fill?: string;
      stroke?: string;
      width?: number;
      ref?: PointRef;
      /** The same shape as a PowerPoint preset, for renderers that can't draw free-form paths. */
      preset?: 'diamond';
    }
  | {
      kind: 'text';
      x: number;
      y: number;
      w: number;
      h: number;
      /** May contain `\n` for multi-line labels. */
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
