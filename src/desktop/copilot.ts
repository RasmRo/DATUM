/**
 * DATUM for Microsoft 365 Copilot (preview): a declarative agent whose
 * actions are carried out by the DATUM pane in PowerPoint, with the same
 * operations as `datum mcp` (see `AgentOp`). Copilot calls an action, Office
 * runs it in the pane (`Office.actions.associate`, src/addin/copilot.ts) and
 * hands the JSON answer back to Copilot.
 *
 * The app package (unified manifest, agent, actions and icons) is served by
 * DATUM Desktop as /copilot.zip. It needs a Microsoft 365 work or school
 * account with a Copilot licence and permission to upload custom apps.
 */
import { strToU8, zipSync } from 'fflate';
import { DESIGN_GUIDE, SPEC_SUMMARY } from '../core/guide.ts';
import type { AgentOp } from './protocol.ts';

/** App id of the Copilot package; differs from the add-in's so both can be installed. */
export const COPILOT_ID = 'a4c3e2b1-7f60-4d2a-8e95-1b6c0d3f7a24';

/** A parameter of an action, as Copilot fills it in. */
interface Param {
  type: 'string' | 'integer';
  description: string;
}

/** One thing Copilot can do with DATUM. */
export interface CopilotAction {
  /** Function name Copilot calls, and the action id the pane answers to. */
  name: string;
  /** The agent operation that carries it out. */
  op: AgentOp;
  description: string;
  parameters?: Record<string, Param>;
  required?: string[];
  /** Parameters Copilot passes as JSON text, parsed before the call. */
  json?: string[];
  /** Asks the user before it runs. */
  confirm?: string;
}

/** The actions, in the order Copilot sees them. */
export const COPILOT_ACTIONS: CopilotAction[] = [
  {
    name: 'ListCharts',
    op: 'list',
    description: 'List the DATUM charts in the open presentation: id, slide, type, title, a summary of the data, whether it is linked to Excel and which one is selected.',
  },
  {
    name: 'GetChart',
    op: 'get',
    description: 'Get the full JSON spec of a chart. Leave out id for the chart the user selected ("this chart").',
    parameters: { id: { type: 'string', description: 'Chart id from ListCharts; empty for the selected chart.' } },
  },
  {
    name: 'SetChart',
    op: 'set',
    description:
      'Create a chart, or change one: pass the whole spec with the same id to change it (without an id a new chart is made). ' +
      'Data, titles, labels, legend, axes, colours, annotations and single-element styles are all in the spec.',
    parameters: {
      spec: { type: 'string', description: `The chart spec as JSON text. ${SPEC_SUMMARY}` },
      slide: { type: 'integer', description: 'Slide number for a new chart; empty for the slide shown.' },
    },
    required: ['spec'],
    json: ['spec'],
  },
  {
    name: 'ShowChart',
    op: 'show',
    description: 'Go to a chart in PowerPoint and select it.',
    parameters: { id: { type: 'string', description: 'Chart id from ListCharts.' } },
    required: ['id'],
  },
  {
    name: 'RemoveChart',
    op: 'remove',
    description: 'Delete a chart from the presentation.',
    parameters: { id: { type: 'string', description: 'Chart id from ListCharts.' } },
    required: ['id'],
    confirm: 'Delete this chart from the presentation?',
  },
  {
    name: 'GetTheme',
    op: 'theme',
    description: "Get the presentation's chart theme: fonts, colours, number format, element styles and the default design for each kind of chart (defaults).",
  },
  {
    name: 'SetTheme',
    op: 'setTheme',
    description:
      'Change the chart theme of the presentation and redraw every chart. Pass only what changes, e.g. {"palette": ["#003366", "#6699CC"]}, ' +
      '{"elements": {"baseline": {"width": 2}}} or {"defaults": {"bar:stacked": {"legend": "series"}}} for the default design of new stacked columns.',
    parameters: { theme: { type: 'string', description: 'The theme changes as JSON text.' } },
    required: ['theme'],
    json: ['theme'],
  },
  {
    name: 'RefreshLinks',
    op: 'refresh',
    description: 'Update the charts linked to Excel from their workbooks.',
  },
];

/** What the agent is told. */
const INSTRUCTIONS =
  'You make and change consulting-style business charts (columns, bars, lines, areas, waterfalls, Mekkos, pies, Gantt charts) in the open PowerPoint ' +
  'presentation with DATUM. Each chart is a JSON spec: ListCharts and GetChart read them, SetChart writes them (keep the id to change a chart). ' +
  'When the user says "this chart", call GetChart without an id. After a change, tell the user in one sentence what changed. ' +
  'Charts linked to Excel take new values in their workbook too, when it is open.\n\n' +
  `${SPEC_SUMMARY}\n\n${DESIGN_GUIDE}`;

/**
 * Builds the Copilot app package.
 *
 * Args:
 *   base: Where DATUM Desktop serves the pane, e.g. `https://localhost:32886/`.
 *   version: DATUM's version (x.y.z).
 *   icons: `color` (192 px) and `outline` (32 px, white on transparent) PNGs.
 *
 * Returns:
 *   The .zip to upload in Microsoft 365 (Teams: Apps › Manage your apps ›
 *   Upload an app, or the Agents Toolkit).
 */
export function copilotPackage(base: string, version: string, icons: { color: Uint8Array; outline: Uint8Array }): Uint8Array {
  const json = (o: object) => strToU8(JSON.stringify(o, null, 2));
  return zipSync({
    'manifest.json': json(manifest(base, version)),
    'declarativeAgent.json': json(agent()),
    'datum-actions.json': json(plugin()),
    'color.png': icons.color,
    'outline.png': icons.outline,
  });
}

function manifest(base: string, version: string): object {
  const icon = (size: number) => ({ size, url: `${base}assets/icon-${size}.png` });
  const icons = [icon(16), icon(32), icon(80)];
  return {
    $schema: 'https://developer.microsoft.com/json-schemas/teams/vDevPreview/MicrosoftTeams.schema.json',
    manifestVersion: 'devPreview',
    id: COPILOT_ID,
    version: /^\d+\.\d+\.\d+$/.test(version) ? version : '0.0.0',
    name: { short: 'DATUM', full: 'DATUM charts for PowerPoint' },
    description: {
      short: 'Business charts in PowerPoint, made and changed by Copilot.',
      full:
        'DATUM draws consulting-style charts in PowerPoint (columns, waterfalls, Mekkos, Gantt charts and more), linked to Excel. ' +
        'Ask Copilot to make a chart, change its data, labels, legend, axes or colours, or restyle every chart in the presentation.',
    },
    developer: {
      name: 'DATUM',
      websiteUrl: 'https://datum.aqentra.ai/',
      privacyUrl: 'https://datum.aqentra.ai/#privacy',
      // Open source: the licence is the terms of use.
      termsOfUseUrl: 'https://github.com/aqentra-ai/DATUM/blob/main/LICENSE',
    },
    icons: { color: 'color.png', outline: 'outline.png' },
    accentColor: '#0F2B46',
    localizationInfo: { defaultLanguageTag: 'en-us' },
    validDomains: [new URL(base).host],
    authorization: { permissions: { resourceSpecific: [{ name: 'Document.ReadWrite.User', type: 'Delegated' }] } },
    copilotAgents: { declarativeAgents: [{ id: 'datumAgent', file: 'declarativeAgent.json' }] },
    extensions: [
      {
        requirements: { scopes: ['presentation'], capabilities: [{ name: 'SharedRuntime', minVersion: '1.1' }] },
        runtimes: [
          {
            id: 'DatumRuntime',
            type: 'general',
            code: { page: `${base}taskpane.html` },
            lifetime: 'long',
            actions: [
              { id: 'ShowDatum', type: 'openPage', pinnable: false },
              ...COPILOT_ACTIONS.map((a) => ({ id: a.name, type: 'executeDataFunction' })),
            ],
          },
        ],
        ribbons: [
          {
            contexts: ['default'],
            tabs: [
              {
                builtInTabId: 'TabHome',
                groups: [
                  {
                    id: 'DatumGroup',
                    label: 'DATUM',
                    icons,
                    controls: [
                      {
                        id: 'DatumOpen',
                        type: 'button',
                        label: 'DATUM',
                        icons,
                        supertip: { title: 'DATUM', description: 'Make and edit DATUM charts.' },
                        actionId: 'ShowDatum',
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    ],
  };
}

function agent(): object {
  return {
    $schema: 'https://developer.microsoft.com/json-schemas/copilot/declarative-agent/v1.5/schema.json',
    version: 'v1.5',
    name: 'DATUM',
    description: 'Makes and changes DATUM charts in the open PowerPoint presentation.',
    instructions: INSTRUCTIONS.slice(0, 8000),
    conversation_starters: [
      { title: 'Chart from numbers', text: 'Make a stacked column chart of revenue by region for 2023 to 2025: EU 12, 14, 17; US 9, 11, 15.' },
      { title: 'Tidy this chart', text: 'Make the selected chart look finished: a takeaway title, the unit, names beside the series.' },
      { title: 'Highlight', text: 'Highlight the last column of this chart and add the CAGR.' },
      { title: 'One look', text: 'Give every chart in this presentation the same legend and label style as this one.' },
    ],
    actions: [{ id: 'datumActions', file: 'datum-actions.json' }],
  };
}

function plugin(): object {
  return {
    $schema: 'https://developer.microsoft.com/json-schemas/copilot/plugin/v2.3/schema.json',
    schema_version: 'v2.3',
    name_for_human: 'DATUM',
    description_for_human: 'Make and change DATUM charts in PowerPoint.',
    namespace: 'datum',
    functions: COPILOT_ACTIONS.map((a) => ({
      name: a.name,
      description: a.description,
      parameters: { type: 'object', properties: a.parameters ?? {}, required: a.required ?? [] },
      returns: { type: 'string', description: 'The result as JSON; {"error": ...} when it failed.' },
      states: {
        responding: { description: 'Tell the user in one sentence what was done. On an error, fix what it names and try again.' },
      },
      ...(a.confirm && { capabilities: { confirmation: { type: 'AdaptiveCard', title: a.name.replace(/([a-z])([A-Z])/g, '$1 $2'), body: a.confirm } } }),
    })),
    runtimes: [{ type: 'LocalPlugin', auth: { type: 'None' }, spec: { local_endpoint: 'Microsoft.Office.Addin', allowed_host: ['presentation'] }, run_for_functions: COPILOT_ACTIONS.map((a) => a.name) }],
  };
}
