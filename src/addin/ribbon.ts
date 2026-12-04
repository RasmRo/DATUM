/**
 * Ribbon commands: the DATUM tab in PowerPoint and Excel, and DATUM in
 * Excel's cell menu (right-click).
 *
 * The manifest names a function for each button; this module tells Office
 * which code runs for each name. Office calls a function as soon as the
 * page has loaded, possibly before the pane is set up, so every command
 * waits until `commandsReady` is called.
 */

/** Function names of the manifest's buttons, per Office app (tests compare them with the manifest). */
export const COMMANDS = {
  powerpoint: [
    'insertStacked',
    'insertClustered',
    'insertPercent',
    'insertBar',
    'insertWaterfall',
    'insertLine',
    'insertArea',
    'insertPie',
    'insertMekko',
    'insertGantt',
    'toggleLegend',
    'toggleValueAxis',
    'toggleGridlines',
    'toggleLabels',
    'toggleTotals',
    'toggleCagr',
    'toggleDifference',
    'toggleValueLine',
    'updateLinks',
    'showLinks',
    'showTheme',
    'saveDesign',
  ],
  excel: ['sendStacked', 'sendClustered', 'sendPercent', 'sendBar', 'sendWaterfall', 'sendLine', 'sendArea', 'sendPie', 'sendMekko', 'showConnections'],
} as const;

type Handler = () => Promise<void>;

const handlers = new Map<string, Handler>();
let started: () => void = () => {};
const ready = new Promise<void>((resolve) => (started = resolve));
let failed: (message: string) => void = () => {};

/**
 * Sets the code for a ribbon command.
 *
 * Args:
 *   name: Function name from `COMMANDS`.
 *   fn: The command.
 */
export function onCommand(name: string, fn: Handler): void {
  handlers.set(name, fn);
}

/**
 * Lets commands run (call once the pane is set up).
 *
 * Args:
 *   onError: Shows a command's error to the user.
 */
export function commandsReady(onError: (message: string) => void): void {
  failed = onError;
  started();
}

/**
 * Whether the task pane is on screen, as far as known. A pane that Office
 * loaded in the background when the document opened reports itself
 * "visible" (`document.visibilityState`) without ever having been shown, so
 * that can't be trusted; Office tells when the pane is shown or closed.
 */
let pane: 'shown' | 'hidden' | 'unknown' = 'unknown';

if (typeof Office !== 'undefined') {
  void Office.onReady(() => {
    Office.addin
      ?.onVisibilityModeChanged((m) => {
        pane = m.visibilityMode === Office.VisibilityMode.taskpane ? 'shown' : 'hidden';
      })
      .catch(() => undefined);
  });
}

/** Whether the task pane is known to be on screen (unknown counts as not: showing it twice does no harm). */
export function paneShown(): boolean {
  return pane === 'shown';
}

/** Shows the task pane (it keeps running while hidden). */
export async function showPane(): Promise<void> {
  try {
    await Office.addin.showAsTaskpane();
    pane = 'shown';
  } catch {
    // Not supported here (Office on the web without a shared runtime): nothing to show.
  }
}

if (typeof Office !== 'undefined' && Office.actions) {
  for (const name of [...COMMANDS.powerpoint, ...COMMANDS.excel]) {
    Office.actions.associate(name, (event: Office.AddinCommands.Event) => {
      ready
        .then(() => handlers.get(name)?.())
        .catch((e: Error) => {
          failed(e.message);
          return showPane();
        })
        .finally(() => event.completed());
    });
  }
}
