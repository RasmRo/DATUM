/**
 * Tells the AI agents on this computer about DATUM: the installer adds the
 * DATUM MCP server (`datum mcp`) to the user settings of VS Code (GitHub
 * Copilot) and Claude Desktop where they are installed, so agents can list,
 * change and show charts without any setup. Settings files that are not
 * plain JSON (VS Code allows comments) are left alone and reported instead.
 */
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

/** Name of DATUM's entry in the agents' settings. */
const NAME = 'datum';

/** An agent app whose settings can list MCP servers. */
interface AgentApp {
  name: string;
  /** Its settings folder; the app counts as installed when it exists. */
  dir: string;
  file: string;
  /** The settings key that holds MCP servers. */
  key: 'servers' | 'mcpServers';
  /** VS Code wants a `type`. */
  typed: boolean;
}

/** What happened for one agent app. */
export interface AgentSetup {
  app: string;
  file: string;
  done: boolean;
  /** Why not, and what to do instead. */
  note?: string;
}

/** The agent apps DATUM knows, on this platform. */
function apps(): AgentApp[] {
  const home = homedir();
  const config =
    process.platform === 'win32'
      ? (process.env.APPDATA ?? join(home, 'AppData', 'Roaming'))
      : process.platform === 'darwin'
        ? join(home, 'Library', 'Application Support')
        : (process.env.XDG_CONFIG_HOME ?? join(home, '.config'));
  return [
    { name: 'VS Code (GitHub Copilot)', dir: join(config, 'Code', 'User'), file: 'mcp.json', key: 'servers', typed: true },
    { name: 'VS Code Insiders', dir: join(config, 'Code - Insiders', 'User'), file: 'mcp.json', key: 'servers', typed: true },
    { name: 'Claude Desktop', dir: join(config, 'Claude'), file: 'claude_desktop_config.json', key: 'mcpServers', typed: false },
  ];
}

/**
 * Adds DATUM's MCP server to every installed agent app (or updates it).
 *
 * Args:
 *   command: Program to run, e.g. the path of node.
 *   args: Its arguments, e.g. the DATUM script and `mcp`.
 *
 * Returns:
 *   One entry per installed agent app.
 */
export function registerAgents(command: string, args: string[]): AgentSetup[] {
  return apps()
    .filter((a) => existsSync(a.dir))
    .map((a) => {
      const file = join(a.dir, a.file);
      const settings = read(file);
      if (!settings) return { app: a.name, file, done: false, note: `${file} is not plain JSON; add DATUM there by hand: "${NAME}": ${JSON.stringify(entry(a, command, args))}` };
      const servers = (settings[a.key] ?? {}) as Record<string, unknown>;
      settings[a.key] = { ...servers, [NAME]: entry(a, command, args) };
      write(file, settings);
      return { app: a.name, file, done: true };
    });
}

/**
 * Removes DATUM's MCP server from the agent apps' settings.
 *
 * Returns:
 *   The apps it was removed from.
 */
export function unregisterAgents(): string[] {
  return apps().flatMap((a) => {
    const file = join(a.dir, a.file);
    const settings = existsSync(file) ? read(file) : null;
    const servers = settings?.[a.key] as Record<string, unknown> | undefined;
    if (!settings || !servers?.[NAME]) return [];
    delete servers[NAME];
    write(file, settings);
    return [a.name];
  });
}

/** Whether an installed agent app lists DATUM. */
export function agentsWithDatum(): string[] {
  return apps()
    .filter((a) => {
      const file = join(a.dir, a.file);
      return existsSync(file) && Boolean((read(file)?.[a.key] as Record<string, unknown> | undefined)?.[NAME]);
    })
    .map((a) => a.name);
}

function entry(a: AgentApp, command: string, args: string[]): object {
  return a.typed ? { type: 'stdio', command, args } : { command, args };
}

/** The settings as an object: `{}` for a missing or empty file, null when it is not plain JSON. */
function read(file: string): Record<string, unknown> | null {
  if (!existsSync(file)) return {};
  try {
    const text = readFileSync(file, 'utf8').replace(/^﻿/, '');
    if (!text.trim()) return {};
    const v = JSON.parse(text);
    return v && typeof v === 'object' && !Array.isArray(v) ? v : null;
  } catch {
    return null;
  }
}

function write(file: string, settings: Record<string, unknown>): void {
  writeFileSync(file, `${JSON.stringify(settings, null, '\t')}\n`);
}
