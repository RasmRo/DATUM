/**
 * The chart editor: type picker, live preview, datasheet and Format tab.
 *
 * Click or right-click any part of the preview for a menu of what can be
 * changed there (menu.ts); drag annotations to move them (drag.ts). Edits go to the slide by themselves; only charts
 * that need their slide rewritten (area charts) and the browser playground
 * have a button for that.
 */
import { layout } from '../charts/index.ts';
import { SpecError } from '../core/spec.ts';
import type { ChartSpec, ElementRole, ElementStyle, PointRef, Scene } from '../core/types.ts';
import { toSvg } from '../render/svg.ts';
import { DRAG_START, type Dragger, dragDecoration, dragLegend } from './drag.ts';
import { addStep, dataWarnings } from './edits.ts';
import { CHOICES, choiceOf, choose, formatControls } from './format.ts';
import { renderGrid } from './grid.ts';
import { linkBar } from './link.ts';
import { elementMenu, setScope, type Target, targetOf } from './menu.ts';
import { button, h } from './ui.ts';
import { chartLabel, HELP, type Pane } from './views.ts';

/** The open element menu (one at a time, across redraws of the editor); `slide` when it shows what is selected on the slide. */
let menu: { el: HTMLElement; close: () => void; slide?: boolean } | null = null;

/** What is selected inside the chart on the slide, to show as its menu. */
export interface PartView {
  /** The same key as last time: those shapes are shown already. */
  key: string;
  target: Target;
  /** What the menu's looks change: every element of the kind, the series' or this one. */
  scope: 'all' | 'series' | 'one';
  /** Buttons that change the selection on the slide: label, action, tooltip. */
  actions: Array<[string, () => void, string]>;
}

/** The key of the part on show, and the editor's way to show one. */
let partShown = '';
let openPart: ((part: PartView) => void) | null = null;

/**
 * Shows the menu of what is selected inside the chart on the slide (a
 * series, its labels, the legend, one bar), as if it was clicked in the
 * preview.
 *
 * Args:
 *   part: What to show; null closes a menu opened for the slide.
 */
export function showPart(part: PartView | null): void {
  if (!part) {
    if (menu?.slide) menu.close();
    partShown = '';
    return;
  }
  if (part.key === partShown && menu?.slide) return;
  partShown = part.key;
  openPart?.(part);
}
/** Stops picking the end of a step arrow (Escape). */
let cancelPick: (() => void) | null = null;

if (typeof document !== 'undefined') {
  document.addEventListener(
    'pointerdown',
    (e) => {
      const t = e.target as Element;
      if (menu && !menu.el.contains(t) && !t.closest?.('.preview, .more')) menu.close();
    },
    true,
  );
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      menu?.close();
      cancelPick?.();
    }
  });
}

/**
 * Builds the editor for the pane's current chart.
 *
 * Args:
 *   p: The pane.
 *   linkEnv: What the data link controls need.
 *
 * Returns:
 *   The editor.
 */
export function editView(p: Pane, linkEnv: Parameters<typeof linkBar>[3]): HTMLElement {
  menu?.close();
  const preview = h('div', { class: 'preview', 'aria-label': 'Chart preview. Click any part to change it.' });
  const body = h('div', { class: 'tab-body' });
  const footer = h('div', { class: 'footer' });
  const action = button('', () => void p.commit(), 'primary dirty');
  footer.append(action);

  const types = typePicker(p.spec(), (key) => update(choose(p.spec(), key), true));
  const undo = button('↶', () => p.undo(), 'ghost icon', 'Undo (Ctrl+Z)');
  const redo = button('↷', () => p.redo(), 'ghost icon', 'Redo (Ctrl+Y)');
  const hint = h('p', { class: 'hint center' });
  const warning = h('p', { class: 'hint warn center', role: 'status' });

  let scene: Scene | null = null;
  const draw = (s: ChartSpec) => {
    scene = layout(s, p.theme());
    preview.innerHTML = toSvg(scene, undefined, true);
  };
  // A step arrow waiting for the user to click where it goes.
  let stepFrom: PointRef | null = null;
  const refresh = () => {
    try {
      draw(p.spec());
      action.disabled = false;
      const drags = scene?.guides && p.spec().decorations?.length;
      const legend = scene?.guides?.legend ? ' Drag the legend to place it.' : '';
      hint.textContent = stepFrom
        ? 'Now click the bar or segment the step goes to (Esc cancels).'
        : `Click any part of the chart to change it.${drags ? ' Drag arrows and lines to move them.' : ''}${legend}`;
      hint.classList.toggle('active', Boolean(stepFrom));
      preview.classList.toggle('picking', Boolean(stepFrom));
      warning.textContent = dataWarnings(p.spec()).join(' ');
      warning.hidden = !warning.textContent;
    } catch (e) {
      const issues = e instanceof SpecError ? e.issues : [(e as Error).message];
      preview.replaceChildren(h('ul', { class: 'issues' }, ...issues.map((i) => h('li', {}, i))));
      action.disabled = true;
    }
    const label = p.needsButton();
    footer.hidden = !label;
    action.textContent = label ?? '';
    types.value = choiceOf(p.spec()).key;
    undo.disabled = !p.canUndo();
    redo.disabled = !p.canRedo();
  };
  const update = (next: ChartSpec, rerenderTab = false) => {
    p.change(next);
    refresh();
    if (rerenderTab) renderTab();
  };
  const renderTab = () => {
    const s = p.spec();
    p.setLinkView(null);
    tabs.forEach((t) => t.classList.toggle('active', t.dataset.tab === p.tab));
    if (p.tab === 'data') {
      const grid = h('div', {});
      // Numbers are typed and shown with the presentation's decimal separator.
      renderGrid(grid, s, (x) => update(x), p.theme().number.decimal);
      let bar = linkBar(() => p.spec(), (x) => update(x, true), p.status, linkEnv);
      // Link status changes (Excel opened or closed, new data) redraw only the bar.
      p.setLinkView(() => {
        const next = linkBar(() => p.spec(), (x) => update(x, true), p.status, linkEnv);
        bar.replaceWith(next);
        bar = next;
      });
      body.replaceChildren(bar, grid);
    } else if (p.tab === 'format') body.replaceChildren(formatControls(s, p.theme(), (x) => update(x, true), () => void p.saveDesign()));
    else body.replaceChildren(jsonEditor(s, (x) => update(x)));
  };

  const tabs = (['data', 'format'] as const).map((t) => {
    const b = h('button', { class: 'tab', type: 'button', role: 'tab', 'data-tab': t }, t === 'data' ? 'Data' : 'Format');
    b.addEventListener('click', () => {
      p.tab = t;
      renderTab();
    });
    return b;
  });

  // Click or right-click a part of the chart for its menu.
  const pick = (e: MouseEvent) => {
    e.preventDefault();
    if (dragged) {
      dragged = false;
      return;
    }
    if (stepFrom) {
      const to = targetOf(e.target as Element).ref;
      const s = structuredClone(p.spec());
      const from = stepFrom;
      stopPicking();
      if (to && to.p >= 0 && addStep(s, from, to)) update(s, true);
      else p.status('No step added: click a bar, segment or point to go to.');
      return;
    }
    const hit = (e.target as Element).closest('[data-role],[data-s]');
    openMenu(targetOf(e.target as Element), e.clientX, e.clientY, hit);
  };
  preview.addEventListener('click', pick);
  preview.addEventListener('contextmenu', pick);

  // Press on an annotation and move: it follows the pointer, snapped to
  // categories or round values; the slide is updated on release.
  let drag: { x: number; y: number; move: Dragger; moved: boolean; last?: ChartSpec } | null = null;
  let dragged = false;
  const chartPoint = (e: PointerEvent) => {
    const m = preview.querySelector('svg')?.getScreenCTM()?.inverse();
    return m ? new DOMPoint(e.clientX, e.clientY).matrixTransform(m) : null;
  };
  preview.addEventListener('pointerdown', (e) => {
    dragged = false;
    if (stepFrom || e.button !== 0) return;
    const el = (e.target as Element).closest('[data-role="decoration"], [data-role="legend"]');
    const at = el ? chartPoint(e) : null;
    const legend = el?.getAttribute('data-role') === 'legend';
    const move =
      at && scene && (legend ? dragLegend(p.spec(), scene.guides, scene, at.x, at.y) : dragDecoration(p.spec(), scene.guides, Number(el!.getAttribute('data-i')), at.x));
    if (!move) return;
    drag = { x: e.clientX, y: e.clientY, move, moved: false };
    preview.setPointerCapture(e.pointerId);
  });
  preview.addEventListener('pointermove', (e) => {
    if (!drag || (!drag.moved && Math.hypot(e.clientX - drag.x, e.clientY - drag.y) < DRAG_START)) return;
    if (!drag.moved) {
      drag.moved = true;
      menu?.close();
      preview.classList.add('dragging');
    }
    const at = chartPoint(e);
    const next = at && drag.move(at.x, at.y);
    const same = (a: ChartSpec, b: ChartSpec) => JSON.stringify([a.decorations, a.legendAt]) === JSON.stringify([b.decorations, b.legendAt]);
    if (!next || same(next, drag.last ?? p.spec())) return;
    drag.last = next;
    draw(next);
  });
  const drop = (keep: boolean) => {
    const d = drag;
    drag = null;
    preview.classList.remove('dragging');
    if (!d?.moved) return;
    dragged = keep;
    if (keep && d.last) update(d.last, true);
    else refresh();
  };
  preview.addEventListener('pointerup', () => drop(true));
  preview.addEventListener('pointercancel', () => drop(false));

  const openMenu = (target: Target, x: number, y: number, hit: Element | null, slide?: PartView['actions']) => {
    menu?.close();
    const el = h('div', { class: 'menu', role: 'dialog' });
    hit?.classList.add('picked');
    // Opened for a selection on the slide: say so, with ways to change it.
    const onSlide = slide
      ? h(
          'div',
          { class: 'row wrap menu-slide' },
          h('span', { class: 'muted' }, 'Selected on the slide'),
          ...slide.map(([label, run, tip]) => button(label, run, 'ghost', tip)),
        )
      : null;
    const render = () => {
      const actions = {
        makeDefault: (role: ElementRole, style: ElementStyle) => {
          const s = structuredClone(p.spec());
          if (s.style?.elements) delete s.style.elements[role];
          update(s, true);
          void p.makeDefault(role, style).then(() => setTimeout(render));
        },
        startStep: (from: PointRef) => {
          close();
          stepFrom = from;
          cancelPick = stopPicking;
          refresh();
        },
      };
      const m = elementMenu(
        p.spec(),
        target,
        p.theme(),
        (next, done) => {
          update(next, true);
          if (done) close();
          // After the browser moved the focus, so the field the user went to keeps it.
          else setTimeout(render);
        },
        actions,
      );
      el.setAttribute('aria-label', m.title);
      const focusable = () => [...el.querySelectorAll<HTMLElement>('input, select, button')];
      const at = focusable().indexOf(document.activeElement as HTMLElement);
      el.replaceChildren(h('div', { class: 'row between menu-head' }, h('strong', {}, m.title), button('×', close, 'ghost icon', 'Close')), ...(onSlide ? [onSlide] : []), ...m.body);
      if (at >= 0) focusable()[at]?.focus();
    };
    const close = () => {
      el.remove();
      preview.querySelector('.picked')?.classList.remove('picked');
      if (menu?.el === el) menu = null;
      if (slide) partShown = '';
    };
    menu = { el, close, slide: Boolean(slide) };
    render();
    document.body.append(el);
    place(el, x, y);
    el.querySelector<HTMLInputElement>('input.wide')?.focus();
  };

  openPart = (part) => {
    setScope(part.target.role, part.scope);
    const hit = findHit(preview, part.target);
    const r = (hit ?? preview).getBoundingClientRect();
    openMenu(part.target, r.left + r.width / 2, r.bottom, hit, part.actions);
  };

  const stopPicking = () => {
    stepFrom = null;
    cancelPick = null;
    refresh();
  };

  const back = button('←', () => p.open(null), 'ghost icon', 'New chart');
  const more = overflow([
    ['Save as default design', () => void p.saveDesign()],
    ['Edit as JSON', () => ((p.tab = 'json'), renderTab())],
    ['User guide', () => window.open(HELP, '_blank', 'noopener')],
  ]);
  refresh();
  renderTab();
  return h(
    'section',
    { class: 'editor' },
    h('div', { class: 'row between' }, h('div', { class: 'row' }, back, types), h('div', { class: 'row tight' }, undo, redo, more)),
    preview,
    warning,
    hint,
    h('div', { class: 'tabs', role: 'tablist' }, ...tabs),
    body,
    footer,
  );
}

/** The preview's drawing of a menu target (the first one, for a series or a kind of element). */
function findHit(root: Element, t: Target): Element | null {
  if (t.role === 'chart') return null;
  const ref = t.ref ? (t.ref.p >= 0 ? `[data-s="${t.ref.s}"][data-p="${t.ref.p}"]` : `[data-s="${t.ref.s}"]`) : '';
  const own = t.role === 'point' ? ':not([data-role])' : `[data-role="${t.role}"]`;
  return root.querySelector(`${own}${ref}${t.index !== undefined ? `[data-i="${t.index}"]` : ''}`);
}

/** Chart type and layout in one list, grouped like PowerPoint's chart gallery. */
function typePicker(spec: ChartSpec, onPick: (key: string) => void): HTMLSelectElement {
  const groups = new Map<string, HTMLElement>();
  for (const c of CHOICES) {
    if (!groups.has(c.group)) groups.set(c.group, h('optgroup', { label: c.group }));
    groups.get(c.group)!.append(h('option', { value: c.key }, c.group === 'Column' || c.group === 'Bar' ? `${c.group} · ${c.label}` : c.label));
  }
  const el = h('select', { class: 'type', 'aria-label': 'Chart type', title: chartLabel(spec) }, ...groups.values()) as HTMLSelectElement;
  el.value = choiceOf(spec).key;
  el.addEventListener('change', () => onPick(el.value));
  return el;
}

/** A "⋯" button with a short list of rarely used commands. */
function overflow(items: Array<[string, () => void]>): HTMLElement {
  const b = button('⋯', () => {
    menu?.close();
    const el = h('div', { class: 'menu narrow', role: 'menu' });
    const close = () => {
      el.remove();
      if (menu?.el === el) menu = null;
    };
    el.append(
      ...items.map(([label, run]) =>
        button(label, () => {
          close();
          run();
        }, 'menu-item'),
      ),
    );
    menu = { el, close };
    document.body.append(el);
    const r = b.getBoundingClientRect();
    place(el, r.right, r.bottom);
  }, 'ghost icon more', 'More');
  return b;
}

/** Positions a floating menu at a point, kept inside the pane. */
function place(el: HTMLElement, x: number, y: number): void {
  const { width, height } = el.getBoundingClientRect();
  const left = Math.max(8, Math.min(x, innerWidth - width - 8));
  const below = y + 8 + height <= innerHeight - 8;
  el.style.left = `${left}px`;
  el.style.top = `${Math.max(8, below ? y + 8 : y - height - 8)}px`;
}

function jsonEditor(spec: ChartSpec, change: (s: ChartSpec) => void): HTMLElement {
  const area = h('textarea', { class: 'json', spellcheck: 'false', 'aria-label': 'Chart as JSON' }) as HTMLTextAreaElement;
  area.value = JSON.stringify(spec, null, 2);
  const msg = h('p', { class: 'hint' }, 'The format the command line and AI agents use.');
  area.addEventListener('input', () => {
    try {
      change(JSON.parse(area.value));
      msg.textContent = 'Valid.';
      msg.className = 'hint';
    } catch (e) {
      msg.textContent = (e as Error).message;
      msg.className = 'hint error';
    }
  });
  return h('div', {}, area, msg);
}
