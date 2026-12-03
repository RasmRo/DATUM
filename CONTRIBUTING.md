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
src/mcp      MCP server (stdio)
src/addin    task pane (PowerPoint and Excel), native drawing, live links, install page, manifest
src/desktop  DATUM Desktop: localhost HTTPS server, link hub, certificate, per-user install
scripts      build (incl. the desktop package) and the Windows/macOS installers in scripts/desktop
examples     sample specs (used by docs, tests and the add-in gallery)
themes       theme files
```

To add a chart type: write `src/charts/<type>.ts`, register it in `src/charts/index.ts`, `src/core/spec.ts` and `src/core/schema.ts`, then add an example and a test.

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
