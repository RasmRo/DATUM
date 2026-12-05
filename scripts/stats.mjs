/**
 * Records DATUM's download numbers for one day as a row of a CSV file, so they
 * can be followed over time (GitHub and npm only show totals or recent days).
 * Run daily by .github/workflows/stats.yml, which keeps the file on the
 * `stats` branch.
 *
 * Usage:
 *   node scripts/stats.mjs <file.csv>
 *
 * Columns: date, installer downloads (all releases, total so far), installer
 * downloads of the latest release, npm downloads that day, GitHub stars, and
 * the repository's views and clones that day (empty when GitHub doesn't give
 * the token access to traffic).
 */
import { existsSync, readFileSync, writeFileSync } from 'node:fs';

const REPO = process.env.GITHUB_REPOSITORY ?? 'aqentra-ai/DATUM';
const PACKAGE = '@aqentra/datum';
const HEADER = 'date,installer_downloads_total,installer_downloads_latest,npm_downloads_day,stars,views_day,clones_day';

const file = process.argv[2] ?? 'downloads.csv';
const headers = { Accept: 'application/vnd.github+json', ...(process.env.GITHUB_TOKEN ? { Authorization: `Bearer ${process.env.GITHUB_TOKEN}` } : {}) };

/** GET JSON, or null when the request fails. */
async function get(url, h = {}) {
  const res = await fetch(url, { headers: h });
  return res.ok ? res.json() : null;
}

const releases = [];
for (let page = 1; ; page++) {
  const batch = await get(`https://api.github.com/repos/${REPO}/releases?per_page=100&page=${page}`, headers);
  if (!batch?.length) break;
  releases.push(...batch);
}
const zipCount = (r) => (r.assets ?? []).filter((a) => a.name === 'datum-desktop.zip').reduce((n, a) => n + a.download_count, 0);
const total = releases.reduce((n, r) => n + zipCount(r), 0);
const latest = releases.find((r) => !r.draft && !r.prerelease);
const repo = await get(`https://api.github.com/repos/${REPO}`, headers);
// npm's numbers for yesterday (today's aren't complete).
const npm = await get(`https://api.npmjs.org/downloads/point/last-day/${PACKAGE}`);
const day = (npm?.end ?? new Date(Date.now() - 864e5).toISOString()).slice(0, 10);
const traffic = async (kind) => {
  const t = await get(`https://api.github.com/repos/${REPO}/traffic/${kind}?per=day`, headers);
  return t?.[kind]?.find((d) => d.timestamp.startsWith(day))?.count ?? (t ? 0 : '');
};
const row = [day, total, latest ? zipCount(latest) : 0, npm?.downloads ?? '', repo?.stargazers_count ?? '', await traffic('views'), await traffic('clones')].join(',');

// One row per day: a second run on the same day replaces it.
const lines = existsSync(file) ? readFileSync(file, 'utf8').trim().split('\n').slice(1).filter((l) => !l.startsWith(`${day},`)) : [];
lines.push(row);
lines.sort();
writeFileSync(file, `${HEADER}\n${lines.join('\n')}\n`);
console.log(row);
