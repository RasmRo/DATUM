/**
 * Selects shapes inside a chart's group in PowerPoint on Windows, through
 * PowerPoint's own object model (COM). Office.js can't select shapes inside
 * a group, and a click in PowerPoint goes from the chart straight to one of
 * its shapes, past the groups inside it (a series, its labels, the legend).
 * The task pane asks DATUM Desktop to select the whole group instead, as a
 * second click into a native chart selects its series.
 *
 * One PowerShell process stays open while selections are asked for, so a
 * selection takes milliseconds instead of the second PowerShell needs to start.
 */
import { type ChildProcessWithoutNullStreams, spawn } from 'node:child_process';
import { CHART_TAG } from '../pptx/deck.ts';

/** Which shapes to select. */
export interface SelectRequest {
  /** The presentation's path or URL (`Office.context.document.url`); empty for the active one. */
  doc: string;
  /** The slide's id from Office.js (`256#3114596425`): its number is PowerPoint's slide id. */
  slide?: string;
  /** The chart's id (in its DATUM tag). */
  chart: string;
  /** Names of shapes inside the chart's group (unique within a chart). */
  names: string[];
}

/** Answers one request per line of input (JSON), with `{"ok":true}` or `{"error":"..."}`. */
const SCRIPT = `
$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::InputEncoding = $utf8
[Console]::OutputEncoding = $utf8
function Answer($o) { [Console]::Out.WriteLine(($o | ConvertTo-Json -Compress)); [Console]::Out.Flush() }
while ($true) {
  $line = [Console]::In.ReadLine()
  if ($null -eq $line) { break }
  try {
    $q = ConvertFrom-Json $line
    if (-not $q.names) { Answer @{ ok = $true }; continue }
    $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
    $deck = $null
    foreach ($p in $app.Presentations) { if ($q.doc -and $p.FullName -eq $q.doc) { $deck = $p } }
    if (-not $deck) { $deck = $app.ActivePresentation }
    $slide = $null
    if ("$($q.slide)" -match '^(\\d+)') { try { $slide = $deck.Slides.FindBySlideID([int]$Matches[1]) } catch {} }
    if (-not $slide) { $slide = $deck.Windows.Item(1).View.Slide }
    $needle = '"id":' + (ConvertTo-Json ([string]$q.chart) -Compress)
    $chart = $null
    foreach ($s in $slide.Shapes) { if ($s.Type -eq 6 -and $s.Tags.Item('${CHART_TAG}').Contains($needle)) { $chart = $s; break } }
    if (-not $chart) { throw 'The chart is not on this slide.' }
    $first = $true
    foreach ($n in @($q.names)) {
      $chart.GroupItems.Item([string]$n).Select($(if ($first) { -1 } else { 0 }))
      $first = $false
    }
    Answer @{ ok = $true }
  } catch { Answer @{ error = $_.Exception.Message } }
}
`;

/** How long the PowerShell process stays open without requests. */
const IDLE_MS = 10 * 60_000;

/** Selects shapes in PowerPoint through one long-lived PowerShell process. */
export class ShapeSelector {
  private ps: ChildProcessWithoutNullStreams | null = null;
  private waiting: Array<{ resolve: () => void; reject: (e: Error) => void; timer: NodeJS.Timeout }> = [];
  private buffer = '';
  private idle: NodeJS.Timeout | null = null;

  /**
   * Selects shapes inside a chart (an empty `names` just starts PowerShell,
   * so the first real selection is quick).
   *
   * Throws:
   *   Off Windows, without PowerPoint, or when PowerPoint refused (the chart
   *   isn't on the slide shown, or PowerPoint's window isn't active).
   */
  select(req: SelectRequest): Promise<void> {
    if (process.platform !== 'win32') return Promise.reject(new Error('Selecting shapes needs PowerPoint on Windows.'));
    const ps = this.process();
    this.keepAlive();
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        // A request that hangs (PowerPoint busy with a dialog) takes the process with it.
        this.stop(new Error('PowerPoint did not answer.'));
      }, 8000);
      this.waiting.push({ resolve, reject, timer });
      ps.stdin.write(`${JSON.stringify({ doc: req.doc, slide: req.slide ?? '', chart: req.chart, names: req.names })}\n`);
    });
  }

  /** Ends the PowerShell process. */
  close(): void {
    this.stop(new Error('Closed.'));
  }

  private process(): ChildProcessWithoutNullStreams {
    if (this.ps) return this.ps;
    const encoded = Buffer.from(SCRIPT, 'utf16le').toString('base64');
    const ps = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-Sta', '-EncodedCommand', encoded], { windowsHide: true });
    ps.stdout.setEncoding('utf8');
    ps.stdout.on('data', (chunk: string) => {
      this.buffer += chunk;
      let nl: number;
      while ((nl = this.buffer.indexOf('\n')) >= 0) {
        const line = this.buffer.slice(0, nl).trim();
        this.buffer = this.buffer.slice(nl + 1);
        if (line) this.answer(line);
      }
    });
    // Only this process: a new one may have started since.
    ps.on('error', (e) => this.ps === ps && this.stop(e));
    ps.on('close', () => this.ps === ps && this.stop(new Error('PowerShell ended.')));
    this.ps = ps;
    return ps;
  }

  private answer(line: string): void {
    const next = this.waiting.shift();
    if (!next) return;
    clearTimeout(next.timer);
    let msg: { ok?: boolean; error?: string } = {};
    try {
      msg = JSON.parse(line);
    } catch {
      msg = { error: line };
    }
    if (msg.error) next.reject(new Error(msg.error));
    else next.resolve();
  }

  private keepAlive(): void {
    if (this.idle) clearTimeout(this.idle);
    this.idle = setTimeout(() => this.close(), IDLE_MS);
    this.idle.unref();
  }

  private stop(e: Error): void {
    const ps = this.ps;
    this.ps = null;
    this.buffer = '';
    if (this.idle) clearTimeout(this.idle);
    this.idle = null;
    for (const w of this.waiting.splice(0)) {
      clearTimeout(w.timer);
      w.reject(e);
    }
    if (ps && ps.exitCode === null) ps.kill();
  }
}
