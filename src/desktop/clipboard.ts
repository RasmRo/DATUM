/**
 * Puts a chart on the Windows clipboard as PowerPoint shapes, so that Ctrl+V
 * in PowerPoint pastes it ("Copy chart" in Excel). The chart is drawn into a
 * one-slide deck, which PowerPoint opens without a window to copy the chart
 * from: the clipboard then holds what PowerPoint itself puts there, tags
 * included, so the pasted chart is a DATUM chart.
 */
import { spawn } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { normalizeSpec } from '../core/spec.ts';
import type { ChartSpec, DeepPartial, Theme } from '../core/types.ts';
import { CHART_TAG, Deck } from '../pptx/deck.ts';

/** Where a copied chart lands on the slide when it is pasted (points). */
const FRAME = { x: 60, y: 100, w: 600, h: 340 };

/** Copies the chart shape out of the deck at $env:DATUM_CLIP, PowerPoint opening it without a window. */
const SCRIPT = `
$ErrorActionPreference = 'Stop'
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
catch { $app = New-Object -ComObject PowerPoint.Application }
$deck = $app.Presentations.Open($env:DATUM_CLIP, -1, 0, 0)
try {
  $chart = $null
  foreach ($shape in $deck.Slides.Item(1).Shapes) { if ($shape.Tags.Item('${CHART_TAG}')) { $chart = $shape; break } }
  if (-not $chart) { throw 'The chart was not drawn.' }
  $chart.Copy()
} finally { $deck.Close() }
`;

/**
 * Puts a chart on the clipboard, for Ctrl+V in PowerPoint.
 *
 * Args:
 *   spec: The chart (its frame is replaced; the pasted chart is placed where PowerPoint pastes).
 *   theme: The theme to draw it in; the deck it is pasted into redraws it in its own.
 *
 * Throws:
 *   Off Windows, without PowerPoint, or when PowerPoint couldn't copy it.
 */
export async function copyChart(spec: ChartSpec, theme: DeepPartial<Theme> = {}): Promise<void> {
  if (process.platform !== 'win32') throw new Error('Copying charts needs PowerPoint on Windows.');
  const deck = Deck.create(theme);
  deck.upsertChart(normalizeSpec({ ...spec, frame: FRAME }), deck.addSlide());
  const file = join(tmpdir(), `datum-copy-${randomUUID()}.pptx`);
  writeFileSync(file, deck.save());
  try {
    await powershell(SCRIPT, { DATUM_CLIP: file });
  } finally {
    rmSync(file, { force: true });
  }
}

/** Runs a PowerShell script (Windows PowerShell, STA so the clipboard works); rejects with its error. */
function powershell(script: string, env: Record<string, string>): Promise<void> {
  return new Promise((resolve, reject) => {
    const encoded = Buffer.from(script, 'utf16le').toString('base64');
    const ps = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-Sta', '-EncodedCommand', encoded], {
      env: { ...process.env, ...env },
      windowsHide: true,
    });
    let err = '';
    ps.stderr.on('data', (d: Buffer) => (err += d.toString()));
    ps.on('error', reject);
    ps.on('close', (code) => (code === 0 ? resolve() : reject(new Error(cleanError(err) || `PowerShell exited with ${code}`))));
  });
}

/** The first line of a PowerShell error, without the position details that follow it. */
function cleanError(text: string): string {
  const line = text.split(/\r?\n/).find((l) => l.trim()) ?? '';
  return /Server execution failed|80080005|Invalid class string|REGDB_E_CLASSNOTREG/i.test(text)
    ? 'PowerPoint could not be started to copy the chart.'
    : line.replace(/^.*?:\s*/, '').trim();
}
