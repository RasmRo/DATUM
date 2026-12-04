/**
 * Microsoft 365 Copilot's DATUM actions (preview), answered by this pane:
 * Office calls the function registered for an action with Copilot's
 * arguments as JSON text, and passes the returned text back to Copilot.
 */
import { COPILOT_ACTIONS } from '../desktop/copilot.ts';
import { type AgentEnv, runAgent } from './agent.ts';

/** `Office.actions`, where this Office has it. */
type Actions = { associate(id: string, fn: (message: unknown) => Promise<string>): void };

/**
 * Answers Copilot's actions in this presentation (no-op where Office has no
 * agent actions: older builds, consumer accounts).
 *
 * Args:
 *   env: The pane, as agent requests need it.
 */
export function answerCopilot(env: AgentEnv): void {
  const actions = (globalThis as { Office?: { actions?: Partial<Actions> } }).Office?.actions;
  if (typeof actions?.associate !== 'function') return;
  for (const a of COPILOT_ACTIONS) {
    actions.associate(a.name, async (message) => {
      try {
        const args = (typeof message === 'string' ? (message.trim() ? JSON.parse(message) : {}) : (message ?? {})) as Record<string, unknown>;
        for (const k of a.json ?? []) if (typeof args[k] === 'string') args[k] = JSON.parse(args[k] as string);
        // Copilot sends empty strings for left-out parameters.
        for (const [k, v] of Object.entries(args)) if (v === '' || v === null) delete args[k];
        return JSON.stringify((await runAgent(a.op, args, env)) ?? { ok: true });
      } catch (e) {
        return JSON.stringify({ error: (e as Error).message });
      }
    });
  }
}
