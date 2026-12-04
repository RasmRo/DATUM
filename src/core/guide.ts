/**
 * What AI agents are told about DATUM charts: how to make them look
 * finished, and the spec format in brief. Shared by the MCP server (Claude,
 * GitHub Copilot, ...) and the Microsoft 365 Copilot agent.
 */

/** How to choose and style a chart so it looks finished. */
export const DESIGN_GUIDE =
  'Making charts that look finished:\n' +
  '- Pick the chart for the message: columns for a few periods, horizontal bars for rankings or long names, stacked columns for parts of a total, ' +
  'percent (100%) for shares, a waterfall for a bridge from one value to another, lines for many periods or trends, Mekko for size and share at once. ' +
  'Pies only for 2-5 parts of one whole.\n' +
  '- Title states the takeaway ("EU revenue doubled since 2021"), subtitle the unit ("EUR m"), note the source.\n' +
  '- Labels on the data instead of a value axis (the default). Large numbers: labels.scale with a matching suffix and the unit in the subtitle; ' +
  '0 decimals unless values are small. labels.negative "parentheses" for finance.\n' +
  '- Few series: legend "series" names them beside the data (lines, areas, stacked columns) instead of a legend box; one series needs no legend.\n' +
  '- Point the eye: pointColors to highlight the one bar that matters (accent colour) with the rest muted; decorations for the story: ' +
  'cagr for growth over periods, difference or step (between any two columns or segments) for a change, valueLine for a target or average.\n' +
  '- Very different sizes: axis.break cuts an outlier bar; axis.scale "log" for values across powers of ten; ' +
  'series axis "secondary" for a second unit (e.g. margin % over revenue).\n' +
  '- Sort horizontal bars by size unless the order means something. Keep categories short (wrap long ones).';

/** The chart spec in brief, for agents that don't get the JSON Schema. */
export const SPEC_SUMMARY =
  'A chart spec is JSON. type: bar | waterfall | line | area | mekko | pie | gantt. variant: clustered | stacked | percent (bar, area), pie | doughnut. ' +
  'orientation: vertical | horizontal (bars). title, subtitle (the unit), note (the source). ' +
  'categories: ["2023", "2024"]. series: [{name, values: one number per category (null for a gap), color, pointColors, type: "line" (a line over columns), ' +
  'axis: "secondary", lineStyle: {width, dash: solid | dash | dot, marker: circle | square | diamond | triangle | none, markerSize}}]. ' +
  'markers: false | circle | square | diamond | triangle (line charts, every line). Waterfall: one series, the first value is the start, later values are changes, "=" draws a total. ' +
  'gantt: tasks: [{name, start: "2026-03-02", end, note}] (no end: a milestone). ' +
  'labels: {values, totals, decimals, prefix, suffix, scale: thousands | millions | billions, negative: parentheses, ' +
  'show: value | percent | both (what value labels show; % is the share of the column, or of the series total with one series), totalsShow: value | percent | both}. ' +
  'legend: top | bottom | right | none (no legend, no names) | series (names beside the data; pie slices named next to them) | free (at legendAt {x, y}, 0..1); legendColumns: entries per row. ' +
  'center: text in the middle of a pie or doughnut (the total above it with labels.totals). ' +
  'axis: {value (tick labels), gridlines, categories, line, min, max, title, scale: log, break: {from, to}, secondaryTitle}. ' +
  'decorations: [{type: cagr | difference, from, to} (0-based category indexes), {type: step, from, to, fromSeries, toSeries, at (where the arrow stands, in category steps)}, {type: valueLine, value, label}]. ' +
  'style.elements styles single elements, e.g. {"total:2": {"hidden": true}, "category-axis:1": {"bold": true}}. ' +
  'Colours: theme keys accent1..accent6, positive, negative, total, muted (or hex). ' +
  'To change a chart, get it, change the spec and set it back with the same id; keep frame as it is.';
