/**
 * Gantt / timeline charts with month or quarter scales and milestones.
 */
import { resolveColor } from '../core/theme.ts';
import { type Box, type Ctx, label, textWidth } from './common.ts';

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const DAY = 86_400_000;

/**
 * Short month names in a language (`theme.locale`), English without one.
 *
 * Args:
 *   locale: E.g. `de-DE`.
 *
 * Returns:
 *   Twelve names, January first.
 */
export function monthNames(locale?: string): string[] {
  if (!locale) return MONTHS;
  try {
    const f = new Intl.DateTimeFormat(locale, { month: 'short', timeZone: 'UTC' });
    return MONTHS.map((_, m) => f.format(Date.UTC(2024, m, 15)).replace(/\.$/, ''));
  } catch {
    return MONTHS;
  }
}

/**
 * Lays out a Gantt chart.
 *
 * Args:
 *   ctx: Layout context; nodes are appended to `ctx.nodes`.
 *   area: Chart area in points.
 */
export function layoutGantt(ctx: Ctx, area: Box): void {
  const { spec, theme, fs } = ctx;
  const tasks = spec.tasks ?? [];
  const t = (s: string) => Date.parse(`${s}T00:00:00Z`);

  // Time range snapped to whole months.
  const starts = tasks.map((k) => t(k.start));
  const ends = tasks.map((k) => t(k.end ?? k.start) + DAY);
  const first = new Date(Math.min(...starts));
  const last = new Date(Math.max(...ends) - 1);
  const t0 = Date.UTC(first.getUTCFullYear(), first.getUTCMonth(), 1);
  const t1 = Date.UTC(last.getUTCFullYear(), last.getUTCMonth() + 1, 1);
  const months: number[] = [];
  for (let d = new Date(t0); d.getTime() < t1; d.setUTCMonth(d.getUTCMonth() + 1)) months.push(d.getTime());
  const quarterly = months.length > 18;
  const names = monthNames(theme.locale);

  const nameW = Math.min(area.w * 0.35, Math.max(...tasks.map((k) => textWidth(k.name, fs))) + fs);
  const header = fs * 3.2;
  const noteW = Math.max(0, ...tasks.map((k) => (k.note ? textWidth(k.note, fs * 0.9) + fs : 0)));
  const plot = { x: area.x + nameW, y: area.y + header, w: area.w - nameW - noteW, h: area.h - header };
  const x = (ms: number) => plot.x + ((ms - t0) / (t1 - t0)) * plot.w;
  const rowH = plot.h / tasks.length;

  // Header: years on top, months or quarters below, light vertical gridlines.
  let yearStart = t0;
  months.forEach((m, i) => {
    const d = new Date(m);
    const next = months[i + 1] ?? t1;
    const isQuarterStart = d.getUTCMonth() % 3 === 0;
    if (!quarterly || isQuarterStart || i === 0) {
      ctx.nodes.push({ kind: 'line', x1: x(m), y1: area.y + fs * 1.6, x2: x(m), y2: plot.y + plot.h, stroke: theme.colors.grid, width: 0.5, role: 'gridline' });
      const span = quarterly ? Math.min(t1, Date.UTC(d.getUTCFullYear(), d.getUTCMonth() - (d.getUTCMonth() % 3) + 3, 1)) : next;
      const text = quarterly ? `Q${Math.floor(d.getUTCMonth() / 3) + 1}` : names[d.getUTCMonth()];
      if (x(span) - x(m) > textWidth(text, fs * 0.9)) {
        label(ctx, text, (x(m) + x(span)) / 2, area.y + fs * 1.7, { valign: 't', size: fs * 0.9, color: theme.colors.muted });
      }
    }
    if (next === t1 || new Date(next).getUTCMonth() === 0) {
      label(ctx, String(d.getUTCFullYear()), (x(yearStart) + x(next)) / 2, area.y, { valign: 't', bold: true });
      yearStart = next;
    }
  });
  ctx.nodes.push({ kind: 'line', x1: area.x, y1: plot.y, x2: area.x + area.w, y2: plot.y, stroke: theme.colors.axis, width: theme.chart.axisWidth, role: 'baseline' });

  tasks.forEach((k, i) => {
    const cy = plot.y + rowH * (i + 0.5);
    const color = resolveColor(theme, k.color, 0);
    label(ctx, k.name, area.x, cy, { align: 'l' });
    let right: number;
    if (k.end) {
      const bh = Math.min(rowH * 0.6, fs * 1.6);
      const x1 = x(t(k.start));
      right = x(t(k.end) + DAY);
      ctx.nodes.push({ kind: 'rect', x: x1, y: cy - bh / 2, w: Math.max(1, right - x1), h: bh, fill: color, radius: theme.chart.barRadius });
    } else {
      const s = Math.min(rowH * 0.6, fs * 1.4) / 2;
      const cx = x(t(k.start) + DAY / 2);
      ctx.nodes.push({ kind: 'path', points: [[cx, cy - s], [cx + s, cy], [cx, cy + s], [cx - s, cy]], closed: true, fill: color, preset: 'diamond' });
      right = cx + s;
    }
    if (k.note) label(ctx, k.note, right + fs * 0.4, cy, { align: 'l', size: fs * 0.9, color: theme.colors.muted });
  });
}
