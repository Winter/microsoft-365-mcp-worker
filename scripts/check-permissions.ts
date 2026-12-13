/**
 * Validates permissions.json and shows what it allows.
 *
 *   npm run check          # summary; exits 1 if the manifest is invalid
 *   npm run permissions    # every tool, on or off, and why
 *   npm run entra          # the Microsoft Graph permissions each Entra app registration needs
 *
 * Runs before every deploy (see "build" in wrangler.jsonc), so a manifest
 * with a typo never reaches production.
 */
import { readFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { CATEGORIES, TOOLS } from '../src/catalog/index.ts';
import { graphScopesFor, ManifestError, resolvePermissions, sharePointScopesFor, type Permissions } from '../src/permissions.ts';
import { ACCESS_CLASSES, atLeast, PROFILE_INFO, PROFILES, RISK_LEVELS } from '../src/types.ts';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');

async function readJson(path: string): Promise<unknown> {
  const text = await readFile(resolve(ROOT, path), 'utf8');
  try {
    return JSON.parse(text);
  } catch (error) {
    console.error(`${path} is not valid JSON: ${(error as Error).message}`);
    process.exit(1);
  }
}

// The catalogue's own rules, checked here so a broken tool definition also stops a deploy.
const catalogProblems: string[] = [];
const seen = new Set<string>();
const categoryProfile = new Map(CATEGORIES.map((category) => [category.name, category.profile]));
if (categoryProfile.size !== CATEGORIES.length) catalogProblems.push('a category is defined twice');
for (const tool of TOOLS) {
  if (seen.has(tool.name)) catalogProblems.push(`tool name "${tool.name}" is used twice`);
  seen.add(tool.name);
  if (!/^[a-z][a-z0-9_]{2,62}$/.test(tool.name)) catalogProblems.push(`tool name "${tool.name}" is not a valid MCP tool name`);
  if (categoryProfile.get(tool.category) !== tool.profile) catalogProblems.push(`"${tool.name}" is in category "${tool.category}", which is not a ${tool.profile} category`);
  for (const name of tool.required ?? []) if (!(name in tool.input)) catalogProblems.push(`"${tool.name}" requires "${name}", which it does not declare`);
  if (!RISK_LEVELS.includes(tool.risk)) catalogProblems.push(`"${tool.name}" has no valid risk rating`);
  if (atLeast(tool.risk, 'high') && !tool.riskNote) catalogProblems.push(`"${tool.name}" is rated ${tool.risk} risk without saying why`);
}
if (catalogProblems.length) {
  console.error(`The tool catalogue is invalid:\n${catalogProblems.map((problem) => `  - ${problem}`).join('\n')}`);
  process.exit(1);
}

const manifest = await readJson('permissions.json');

let permissions: Permissions;
try {
  permissions = resolvePermissions(manifest, TOOLS);
} catch (error) {
  if (!(error instanceof ManifestError)) throw error;
  console.error(error.message);
  process.exit(1);
  throw error;
}

const resolved = [...permissions.tools.values()];

if (process.argv.includes('--list')) {
  for (const profile of PROFILES) {
    console.log(`\n=== ${PROFILE_INFO[profile].title} (${PROFILE_INFO[profile].path}) ===`);
    let category = '';
    for (const entry of resolved.filter((candidate) => candidate.tool.profile === profile)) {
      if (entry.tool.category !== category) {
        category = entry.tool.category;
        console.log(`\n${category}`);
      }
      console.log(`  ${entry.enabled ? 'ON ' : 'off'}  ${entry.tool.access.padEnd(7)} ${entry.tool.risk.padEnd(8)} ${entry.tool.name.padEnd(38)} ${entry.reason}`);
    }
  }
  console.log('');
}

if (process.argv.includes('--entra')) {
  const everything = resolvePermissions(
    { version: 1, user: { categories: { '*': 'all' } }, admin: { categories: { '*': 'all' } } },
    TOOLS,
  );
  for (const profile of PROFILES) {
    const now = graphScopesFor(permissions, profile);
    const later = graphScopesFor(everything, profile).filter((scope) => !now.includes(scope));
    console.log(`\n=== ${PROFILE_INFO[profile].title} app registration (${profile === 'admin' ? 'MS365_ADMIN_CLIENT_ID' : 'MS365_CLIENT_ID'}) ===`);
    console.log('Microsoft Graph delegated permissions for what permissions.json enables today:');
    for (const scope of now) console.log(`  ${scope}`);
    console.log('  offline_access, openid, profile   (sign-in itself)');
    if (later.length) {
      console.log('Only needed if you enable more in permissions.json:');
      for (const scope of later) console.log(`  ${scope}`);
    }
    const sharePoint = sharePointScopesFor(permissions, profile);
    if (sharePoint.length) {
      console.log('SharePoint delegated permissions (API permissions > SharePoint, not Microsoft Graph), for the site menu tools:');
      for (const scope of sharePoint) console.log(`  ${scope}`);
      console.log('  Each includes the narrower ones: AllSites.Read < AllSites.Write < AllSites.Manage < AllSites.FullControl, so grant only the widest listed.');
    }
  }
  console.log('\nAdd them under API permissions > Microsoft Graph (or SharePoint) > Delegated permissions, then "Grant admin consent".');
  console.log('A tool whose permission is missing is refused by Microsoft Graph with a clear message; nothing else breaks.\n');
}

for (const profile of PROFILES) {
  const mine = resolved.filter((entry) => entry.tool.profile === profile);
  const enabled = mine.filter((entry) => entry.enabled);
  console.log(`${PROFILE_INFO[profile].title} (${PROFILE_INFO[profile].path}): ${enabled.length} of ${mine.length} tools enabled.`);
  for (const access of ACCESS_CLASSES) {
    const total = enabled.filter((entry) => entry.tool.access === access).length;
    if (total) console.log(`  ${access.padEnd(7)} ${total}`);
  }
  console.log(`  risk:   ${RISK_LEVELS.map((risk) => `${risk} ${enabled.filter((entry) => entry.tool.risk === risk).length}`).join(', ')}`);
  for (const risk of ['critical', 'high'] as const) {
    const named = enabled.filter((entry) => entry.tool.risk === risk);
    if (named.length) console.log(`  ${risk === 'critical' ? 'Critical' : 'High'}-risk tools enabled: ${named.map((entry) => entry.tool.name).join(', ')}`);
  }
}
console.log('permissions.json is valid.');
