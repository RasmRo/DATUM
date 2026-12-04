# Contributing

Thanks for helping. DATUM's credo is **simple is best**: few dependencies, small files, obvious code.

## Setup

```bash
npm install
npm run check   # typecheck + tests (node:test, no extra framework)
npm run dev     # add-in at https://localhost:3000, also a browser playground
npm run validate:manifest   # Microsoft's add-in manifest check (sends the manifest to Microsoft)
```

Office silently ignores an add-in whose manifest breaks the XML schema: DATUM then just doesn't appear. `tests/manifest.test.ts` catches the usual mistakes offline; after changing `src/addin/manifest.xml`, also run `npm run validate:manifest`.

Node 22.18+ runs the TypeScript sources directly (type stripping), so `node src/cli/main.ts` works without a build step.

## Testing in Office on Windows

`npm run build`, then run `dist\desktop\install.cmd`: it installs this build to `%LOCALAPPDATA%\DATUM` exactly as users get it and ends with the status checklist (`npm run datum -- status` shows it again).

DATUM registers the add-in the way Microsoft's `office-addin-dev-settings register` does: a value under `HKCU\Software\Microsoft\Office\16.0\WEF\Developer` whose name is the add-in id (`6f1e2c3a-5d47-4b8e-9a31-0c2d7e9b4f58`) and whose data is the path of `%LOCALAPPDATA%\DATUM\manifest.xml`.

The **Microsoft Store version of Office** (app package `Microsoft.Office.Desktop`) doesn't see that value. It keeps a private copy of `HKCU\Software\Microsoft\Office` in `%LOCALAPPDATA%\Packages\Microsoft.Office.Desktop_8wekyb3d8bbwe\SystemAppData\Helium\User.dat`, and its own `WEF` key there hides the real one. So DATUM also writes the value from a script it runs inside Office's package with `Invoke-CommandInDesktopPackage` (`src/desktop/office-store.ts`), and `datum status` asks that script what Office sees. Anything else you put under `WEF` for Office, such as the logging key below, has to go in the same way.

When DATUM doesn't show up (not on the Home tab, not under **Home › Add-ins › Developer Add-ins**):

1. **Which Office runs.** Start PowerPoint, then in PowerShell: `Get-Process POWERPNT | Select-Object Path, ProductVersion`. The usual Microsoft 365 install lives in `C:\Program Files\Microsoft Office\root\Office16`, the Microsoft Store version in `C:\Program Files\WindowsApps\…`. The checklist reports it too.
2. **Office's own log** ([runtime logging](https://learn.microsoft.com/office/dev/add-ins/testing/runtime-logging)): `reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer\RuntimeLogging" /ve /d "$env:TEMP\office-addins.log" /f`, quit Office completely (no `POWERPNT.EXE` left in Task Manager), start PowerPoint, and search the log for the add-in id (`SolutionId`). Remove the key afterwards: logging slows Office down. For the Microsoft Store version, run `reg` inside Office's package instead (`delete …\RuntimeLogging /f` removes it again):

   ```powershell
   $p = Get-AppxPackage Microsoft.Office.Desktop
   $app = @((Get-AppxPackageManifest $p).Package.Applications.Application)[0].Id
   $log = "add HKCU\Software\Microsoft\Office\16.0\WEF\Developer\RuntimeLogging /ve /d `"$env:USERPROFILE\office-addins.log`" /f"
   Invoke-CommandInDesktopPackage -PackageFamilyName $p.PackageFamilyName -AppId $app -PreventBreakaway -Command "$env:SystemRoot\System32\reg.exe" -Args $log
   ```

3. **Office's add-in cache.** Quit Office and empty `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef` (Microsoft Store version: `%LOCALAPPDATA%\Packages\Microsoft.Office.Desktop_8wekyb3d8bbwe\LocalCache\Local\Microsoft\Office\16.0\Wef`).

## Layout

```
src/core     spec types, validation, themes, number formatting, JSON schema
src/charts   one layout per chart type: spec + theme -> Scene (rects, lines, text)
src/render   Scene -> SVG (previews)
src/pptx     Scene -> DrawingML; Deck API (charts in tags, slides, themes)
src/ooxml    zip/XML/relationship helpers shared by .pptx and .xlsx
src/data     CSV/TSV/clipboard parsing, .xlsx reader and writer, data links
src/node     file-based operations shared by CLI and MCP
src/cli      `datum` command
src/mcp      MCP server (stdio): open presentations through DATUM Desktop, else files
src/addin    task pane (PowerPoint and Excel), native drawing, live links, install page, manifest
src/desktop  DATUM Desktop: localhost HTTPS server, link hub, certificate, per-user install
scripts      build (incl. the desktop package) and the Windows/macOS installers in scripts/desktop
examples     sample specs (used by docs, tests and the add-in gallery)
themes       theme files
```

To add a chart type: write `src/charts/<type>.ts`, register it in `src/charts/index.ts`, `src/core/spec.ts` and `src/core/schema.ts`, then add an example and a test.

In `src/addin`, `app.ts` wires the pane together. `views.ts` and `editor.ts` are its pages, and `menu.ts` holds the menus that open when you click part of the chart preview. They pick a menu by the `data-role` that `src/render/svg.ts` writes on every element, so give new chart elements a `role` in their layout. `edits.ts` has the edits that the ribbon and the menus share, and decides which settings each chart type offers (`canTotal`, `canValueLine`, `legendKind`, ...): use those rather than checking types in the UI. `drag.ts` moves annotations in the preview, using the `guides` a layout leaves in its scene. `draw.ts` draws charts as native shapes and changes only the shapes that differ. Every `PowerPoint.run` goes through `queue.ts`: overlapping batches have crashed PowerPoint.

`src/pptx/handedits.ts` reads formatting the user changed with PowerPoint's own tools back into the spec. It only trusts a chart whose shapes still match the signatures DATUM stored (`DATUM_SHAPES`). Bump `DRAWING` in `src/pptx/native.ts` whenever shapes come out differently for the same plan: charts drawn before then are redrawn in full once, and their old shapes are not mistaken for hand edits.

Agents reach open presentations through DATUM Desktop: `src/mcp/server.ts` → `src/desktop/agent.ts` (key in `agent.json`, pinned certificate) → `/api/agent` → `Hub.agent` → the PowerPoint pane (`src/addin/agent.ts`), which answers on `/api/agent-reply`. `src/desktop/agent-apps.ts` registers the MCP server with VS Code and Claude Desktop at install.

The ribbon (a DATUM tab in each app, plus Excel's cell menu) is declared in `src/addin/manifest.xml`. Every `FunctionName` there must be in `COMMANDS` in `src/addin/ribbon.ts`, and every icon must be drawn by `scripts/icons.mjs`, which the build turns into PNGs in `dist/addin/assets/ribbon`. `tests/manifest.test.ts` checks both.

## Code style

- TypeScript, strict. Erasable syntax only: no `enum`, `namespace` or parameter properties.
- Google-style doc comments on every exported function, with `Args:`, `Returns:` and `Raises:` sections.
- Prefer plain functions and data over classes. Keep modules under ~300 lines.
- No new runtime dependency without discussion.
- Never commit secrets, real customer data or decks. Check `.gitignore` before adding new file types.

## Commits

Subject line: `[Tag] Imperative summary`, at most 72 characters. Tags:

`[Core]` `[Charts]` `[PPTX]` `[Data]` `[CLI]` `[MCP]` `[Add-in]` `[Desktop]` `[Install]` `[Docs]` `[CI]` `[Fix]` `[Test]` `[Refactor]` `[Security]` `[Setup]` `[Release]`

Add a body for anything non-trivial: what changed and why.

## Releases

1. Bump `version` in `package.json` and commit with `[Release] vX.Y.Z`.
2. Tag it: `git tag vX.Y.Z && git push --tags`.
3. Publish: `npm run build && npm publish`.
