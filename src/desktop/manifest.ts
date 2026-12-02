/**
 * The add-in manifest DATUM Desktop registers with Office.
 */

/** Add-in id of DATUM Desktop; differs from the hosted add-in so both can be installed. */
export const DESKTOP_ID = '6f1e2c3a-5d47-4b8e-9a31-0c2d7e9b4f58';

/**
 * Fills in the manifest template.
 *
 * Args:
 *   template: Contents of `src/addin/manifest.xml`.
 *   base: URL the task pane is served from, ending in `/`.
 *   version: Package version, e.g. `0.2.0`.
 *   id: Add-in id to use instead of the template's.
 *
 * Returns:
 *   The manifest XML.
 */
export function renderManifest(template: string, base: string, version: string, id?: string): string {
  const xml = template.replaceAll('{BASE}', base).replaceAll('{VERSION}', /^\d+\.\d+\.\d+$/.test(version) ? version : '0.0.0');
  return id ? xml.replace(/<Id>[^<]*<\/Id>/, `<Id>${id}</Id>`) : xml;
}
