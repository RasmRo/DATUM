/**
 * Chart presets for the Insert gallery: label, icon and sample data.
 * Sample data comes from `examples/`, the same files used in docs and tests.
 */
import area from '../../examples/area.json' with { type: 'json' };
import clustered from '../../examples/clustered.json' with { type: 'json' };
import gantt from '../../examples/gantt.json' with { type: 'json' };
import horizontal from '../../examples/horizontal.json' with { type: 'json' };
import line from '../../examples/line.json' with { type: 'json' };
import mekko from '../../examples/mekko.json' with { type: 'json' };
import percent from '../../examples/percent.json' with { type: 'json' };
import pie from '../../examples/pie.json' with { type: 'json' };
import stacked from '../../examples/stacked.json' with { type: 'json' };
import waterfall from '../../examples/waterfall.json' with { type: 'json' };
import type { ChartSpec } from '../core/types.ts';

/** An entry in the Insert gallery. */
export interface Preset {
  /** Stable name, used by ribbon commands (`insertStacked`, `sendStacked`, ...). */
  key: string;
  label: string;
  icon: string;
  spec: ChartSpec;
}

const svg = (body: string) =>
  `<svg viewBox="0 0 32 24" width="32" height="24" fill="currentColor" stroke="currentColor" stroke-width="0">${body}</svg>`;

/** Insert gallery entries, in display order. */
export const PRESETS: Preset[] = [
  {
    key: 'Stacked',
    label: 'Stacked',
    spec: stacked as ChartSpec,
    icon: svg('<rect x="3" y="12" width="6" height="10" opacity=".9"/><rect x="3" y="7" width="6" height="5" opacity=".45"/><rect x="13" y="9" width="6" height="13" opacity=".9"/><rect x="13" y="4" width="6" height="5" opacity=".45"/><rect x="23" y="6" width="6" height="16" opacity=".9"/><rect x="23" y="2" width="6" height="4" opacity=".45"/>'),
  },
  {
    key: 'Clustered',
    label: 'Clustered',
    spec: clustered as ChartSpec,
    icon: svg('<rect x="3" y="10" width="4" height="12"/><rect x="7.5" y="6" width="4" height="16" opacity=".45"/><rect x="17" y="12" width="4" height="10"/><rect x="21.5" y="4" width="4" height="18" opacity=".45"/>'),
  },
  {
    key: 'Percent',
    label: '100%',
    spec: percent as ChartSpec,
    icon: svg('<rect x="3" y="2" width="7" height="20" opacity=".45"/><rect x="3" y="10" width="7" height="12"/><rect x="13" y="2" width="7" height="20" opacity=".45"/><rect x="13" y="7" width="7" height="15"/><rect x="23" y="2" width="7" height="20" opacity=".45"/><rect x="23" y="13" width="7" height="9"/>'),
  },
  {
    key: 'Bar',
    label: 'Bar',
    spec: horizontal as ChartSpec,
    icon: svg('<rect x="2" y="2" width="26" height="5"/><rect x="2" y="9.5" width="19" height="5" opacity=".7"/><rect x="2" y="17" width="11" height="5" opacity=".45"/>'),
  },
  {
    key: 'Waterfall',
    label: 'Waterfall',
    spec: waterfall as ChartSpec,
    icon: svg('<rect x="2" y="8" width="5" height="14"/><rect x="9" y="4" width="5" height="4" opacity=".55"/><rect x="16" y="4" width="5" height="7" opacity=".3"/><rect x="23" y="11" width="5" height="11"/>'),
  },
  {
    key: 'Line',
    label: 'Line',
    spec: line as ChartSpec,
    icon: svg('<polyline points="3,18 10,13 17,15 24,7 29,4" fill="none" stroke-width="2" stroke-linejoin="round"/><polyline points="3,21 10,19 17,18 24,15 29,14" fill="none" stroke-width="2" opacity=".45"/>'),
  },
  {
    key: 'Area',
    label: 'Area',
    spec: area as ChartSpec,
    icon: svg('<polygon points="3,22 3,14 12,11 21,8 29,5 29,22"/><polygon points="3,14 12,11 21,8 29,5 29,2 3,2" opacity=".35"/>'),
  },
  {
    key: 'Pie',
    label: 'Pie',
    spec: pie as ChartSpec,
    icon: svg('<path d="M16 2a10 10 0 1 1-9.5 6.9L16 12z" opacity=".9"/><path d="M16 2v10L6.5 8.9A10 10 0 0 1 16 2z" opacity=".45"/>'),
  },
  {
    key: 'Mekko',
    label: 'Mekko',
    spec: mekko as ChartSpec,
    icon: svg('<rect x="2" y="2" width="11" height="20" opacity=".4"/><rect x="2" y="11" width="11" height="11"/><rect x="14" y="2" width="9" height="20" opacity=".4"/><rect x="14" y="8" width="9" height="14"/><rect x="24" y="2" width="6" height="20" opacity=".4"/><rect x="24" y="14" width="6" height="8"/>'),
  },
  {
    key: 'Gantt',
    label: 'Gantt',
    spec: gantt as ChartSpec,
    icon: svg('<rect x="3" y="3" width="11" height="4" rx="1"/><rect x="9" y="10" width="14" height="4" rx="1" opacity=".6"/><rect x="18" y="17" width="10" height="4" rx="1" opacity=".4"/>'),
  },
];
