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
  /**
   * Line series (line charts, lines over columns): `secondary` measures this
   * series on its own axis at the right, e.g. a margin in % over revenue.
   */
  axis?: 'primary' | 'secondary';
  /**
   * Line series (line charts, lines over columns): width in points, pattern,
   * marker shape and marker size in points. Default: the theme's line width,
   * solid, the chart's (or theme's) markers.
   */
  lineStyle?: { width?: number; dash?: 'solid' | 'dash' | 'dot'; marker?: MarkerShape; markerSize?: number };
}

/** The shape of the markers on a line's data points; `none` draws none. */
export type MarkerShape = 'circle' | 'square' | 'diamond' | 'triangle' | 'none';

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
  | { type: 'valueLine'; value: number; label?: string }
  /**
   * Step change (think-cell's level difference): an arrow from the level of
   * one bar or segment to another's, e.g. from segment 0 of the first column
   * to segment 1 of the third. A series left out means the whole column.
   */
  | {
      type: 'step';
      from: number;
      to: number;
      fromSeries?: number;
      toSeries?: number;
      /**
       * Where the arrow stands across the categories, in category steps: 0 is
       * the middle of the first category, 1.5 halfway between the second and
       * the third. Default: just beside the target.
       */
      at?: number;
    };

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
  /** 100% charts and pies: show shares in % (default) instead of values. `show` takes precedence. */
  percent?: boolean;
  /**
   * What value labels show: the `value`, its share in `percent` (of its
   * column; of its series' total in a chart of one series; of the whole pie)
   * or `both`, e.g. `12 (40%)`. Default: shares in 100% charts and pies,
   * values elsewhere.
   */
  show?: LabelContent;
  /** What totals show: the `value` (default), their share of all totals in `percent`, or `both`. */
  totalsShow?: LabelContent;
}

/** What a label shows: the value, its share in %, or both. */
export type LabelContent = 'value' | 'percent' | 'both';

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
  /** Value axis title, e.g. `EUR m` (shown above a vertical axis, below a horizontal one). */
  title?: string;
  /** Category axis title, e.g. `Fiscal year`. */
  categoryTitle?: string;
  /** `log` for a logarithmic value axis (clustered columns and bars, lines). Default `linear`. */
  scale?: 'linear' | 'log';
  /**
   * Axis break: the values between `from` and `to` are left out of the axis,
   * so one very tall bar doesn't squash the others (bars crossing it are cut).
   */
  break?: { from: number; to: number };
  /** Title of the secondary axis (series with `axis: "secondary"`), e.g. `Margin %`. */
  secondaryTitle?: string;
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
  /**
   * `bottom` (default), `top`, `right`, `none`; `series` names each series
   * right beside it instead (stacked columns, lines, areas); `free` puts the
   * legend at `legendAt`.
   */
  legend?: LegendPosition;
  /** Free legend (`legend: "free"`): its top-left corner as fractions (0..1) of the chart's width and height. */
  legendAt?: { x: number; y: number };
  /** Legend entries per row: 1 lists them one under another, more makes a grid. Default: one row (top/bottom), one column (right). */
  legendColumns?: number;
  /** Axis options; `true` is short for `{ value: true }`. */
  axis?: boolean | Axes;
  /**
   * Line charts: markers on the data points. `true` (default) uses the
   * theme's marker shape, `false` hides them, a shape uses it for every line
   * (a series' `lineStyle.marker` still wins).
   */
  markers?: boolean | MarkerShape;
  /**
   * Pies and doughnuts: text in the middle, e.g. `Revenue 2025`. With
   * `labels.totals` the total stands above it.
   */
  center?: string;
  decorations?: Decoration[];
  data?: DataLink;
  frame?: Frame;
  /** Per-chart theme overrides, merged over the deck theme. */
  style?: DeepPartial<Theme>;
}

/** Where the legend goes. */
export type LegendPosition = 'top' | 'bottom' | 'right' | 'none' | 'series' | 'free';

/**
 * A chart's design without its data, saved as the default for new charts of
 * its kind ("Save as default design").
 */
export interface ChartDesign {
  labels?: Pick<Labels, 'values' | 'totals' | 'decimals' | 'negative' | 'percent' | 'show' | 'totalsShow'>;
  legend?: LegendPosition;
  legendAt?: { x: number; y: number };
  legendColumns?: number;
  axis?: Pick<Axes, 'value' | 'gridlines' | 'categories' | 'line'>;
  markers?: boolean | MarkerShape;
  /** Series colours in order (`null` keeps the palette colour). */
  colors?: Array<string | null>;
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
    /** Clustered bars: gap between the bars of one category, as a fraction of a bar's width. Default 0.04. */
    seriesGap?: number;
    /** Gap between Mekko columns in points. */
    mekkoGap: number;
    /** Line width for line charts in points. */
    lineWidth: number;
    /** Marker size for line charts in points; 0 hides markers. */
    marker: number;
    /** Marker shape for line charts (default `circle`); `none` hides markers. */
    markerShape?: MarkerShape;
    /** Axis and connector line width in points. */
    axisWidth: number;
    /** Corner radius of Gantt bars in points. */
    barRadius: number;
  };
  number: { decimals: number; thousands: string; decimal: string };
  /**
   * Language and region for month names and dates (Gantt charts), e.g.
   * `de-DE`. DATUM starts new presentations with the computer's.
   */
  locale?: string;
  /**
   * The look of chart elements, by role: `{"baseline": {"width": 1.5, "dash":
   * "dot"}}`. In a theme it is the default for every chart; a chart changes
   * it for itself in `spec.style.elements`, where a key can also name one
   * element: `category-axis:2` (third category label), `label:0:3` (label of
   * series 1, point 4), `decoration:0` (first annotation). See `elementKeys`.
   */
  elements?: Record<string, ElementStyle>;
  /** Saved designs for new charts, by kind (`designKey`: `bar:stacked`, `bar:clustered:h`, `line`, ...). */
  defaults?: Record<string, ChartDesign>;
}

/** How one kind of chart element looks (lines and text; fills are series colours). */
export interface ElementStyle {
  /** Line or text colour: a theme colour key, `accentN` or `#RRGGBB`. */
  color?: string;
  /** Line width in points. */
  width?: number;
  /** Line pattern. */
  dash?: 'solid' | 'dash' | 'dot';
  /** Text size in points. */
  size?: number;
  bold?: boolean;
  /** Leave the element out (e.g. one total, one label, the baseline). */
  hidden?: boolean;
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

/**
 * What a drawn element is, so editors can offer the right options when it is
 * clicked (title, a value label, the legend, ...).
 */
export type ElementRole =
  | 'title'
  | 'subtitle'
  | 'note'
  | 'legend'
  | 'value-axis'
  | 'category-axis'
  | 'axis-title'
  | 'gridline'
  | 'baseline'
  | 'label'
  | 'total'
  | 'connector'
  | 'decoration'
  /** The middle of a pie or doughnut: its text (and the disc behind it in a pie). */
  | 'center';

/** Editor hints shared by all nodes; renderers that don't need them ignore them. */
export interface NodeMeta {
  role?: ElementRole;
  /** The data point the element shows. */
  ref?: PointRef;
  /** Decoration index (`decoration`), category index (`category-axis`), or 0 = value / 1 = category (`axis-title`). */
  index?: number;
}

/** A pie slice or doughnut segment; angles in radians clockwise from 12 o'clock. */
export interface Wedge {
  cx: number;
  cy: number;
  r: number;
  /** Hole radius; 0 for a pie slice. */
  inner: number;
  a0: number;
  a1: number;
}

/** Primitive drawing instructions produced by chart layouts. */
export type Node = NodeMeta &
  (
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
      /** Dashed (`true`) or dotted. */
      dash?: boolean | 'dot';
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
      /** Dashed (`true`) or dotted outline. */
      dash?: boolean | 'dot';
      /** The same shape as a PowerPoint preset, for renderers that can't draw free-form paths. */
      preset?: 'diamond' | 'triangle';
      /** The same shape as a pie slice or doughnut segment (PowerPoint's adjustable presets). */
      wedge?: Wedge;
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
    }
  );

/**
 * Where categories and values sit in a scene, so the editor can turn a
 * pointer position into a category or a value (dragging annotations).
 */
export interface Guides {
  /** Category centres along the category axis, in points. */
  centers?: number[];
  /** The value axis: the position `at[0]` shows the value `is[0]`, `at[1]` shows `is[1]` (linear axes only). */
  value?: { axis: 'x' | 'y'; at: [number, number]; is: [number, number] };
  /** The legend's box, for dragging it. */
  legend?: { x: number; y: number; w: number; h: number };
}

/** A computed chart drawing, relative to the chart frame's top-left corner. */
export interface Scene {
  w: number;
  h: number;
  font: string;
  nodes: Node[];
  /** Set by charts that have annotations. */
  guides?: Guides;
}
