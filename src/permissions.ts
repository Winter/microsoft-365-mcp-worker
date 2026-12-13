/**
 * The permission manifest: what this server is allowed to do in Microsoft 365, for everyone.
 *
 * permissions.json has one section per endpoint ("user" and "admin"). In each, in order of
 * precedence:
 *   1. READ_ONLY=true disables every tool that is not access class "read".
 *   2. tools.<name>: true / false decides for that one tool.
 *   3. categories.<category> lists the access classes allowed in a category.
 *   4. categories."*" is the fallback for categories that are not listed.
 *   5. Anything else is denied.
 *
 * A manifest that mentions a tool, category or access class that does not exist is rejected
 * outright. A typo must never widen or silently narrow what the server can do.
 *
 * On top of the manifest, each person chooses at sign-in which of the allowed features their
 * connection gets, and Microsoft Graph applies their own permissions to every call.
 */
import { ACCESS_CLASSES, featureOf, PROFILES, type Access, type Feature, type Profile, type Tool } from './types.ts';

export interface ProfileManifest {
  categories: Record<string, 'none' | 'all' | Access[]>;
  tools?: Record<string, boolean>;
}

export interface Manifest {
  version: 1;
  user: ProfileManifest;
  admin: ProfileManifest;
}

export interface ResolvedTool {
  tool: Tool;
  enabled: boolean;
  /** Human-readable explanation of why the tool is on or off. */
  reason: string;
}

export interface Permissions {
  tools: Map<string, ResolvedTool>;
  readOnly: boolean;
  /** Per endpoint: the features at least one enabled tool uses, in catalogue order. */
  features: Record<Profile, Feature[]>;
}

export class ManifestError extends Error {
  readonly problems: string[];
  constructor(problems: string[]) {
    super(`permissions.json is invalid:\n${problems.map((problem) => `  - ${problem}`).join('\n')}`);
    this.name = 'ManifestError';
    this.problems = problems;
  }
}

const TOP_LEVEL_KEYS = ['$schema', 'version', ...PROFILES];
const PROFILE_KEYS = ['categories', 'tools'];

function isObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function editDistance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, index) => index);
  for (let i = 1; i <= a.length; i++) {
    let previous = row[0]!;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const current = row[j]!;
      row[j] = Math.min(row[j]! + 1, row[j - 1]! + 1, previous + (a[i - 1] === b[j - 1] ? 0 : 1));
      previous = current;
    }
  }
  return row[b.length]!;
}

function suggest(name: string, candidates: Iterable<string>): string {
  let best: string | undefined;
  let bestDistance = Math.max(3, Math.floor(name.length / 3));
  for (const candidate of candidates) {
    const distance = editDistance(name, candidate);
    if (distance < bestDistance) {
      best = candidate;
      bestDistance = distance;
    }
  }
  return best ? ` Did you mean "${best}"?` : '';
}

function parseCategoryValue(value: unknown, where: string, problems: string[]): Access[] {
  if (value === 'none') return [];
  if (value === 'all') return [...ACCESS_CLASSES];
  if (!Array.isArray(value)) {
    problems.push(`${where} must be "none", "all" or a list such as ["read", "write"]`);
    return [];
  }
  const classes: Access[] = [];
  for (const entry of value) {
    if (typeof entry === 'string' && (ACCESS_CLASSES as readonly string[]).includes(entry)) {
      if (!classes.includes(entry as Access)) classes.push(entry as Access);
    } else {
      problems.push(`${where} contains ${JSON.stringify(entry)}; allowed values are ${ACCESS_CLASSES.join(', ')}`);
    }
  }
  return classes;
}

/**
 * Validates a manifest against the catalogue and works out, tool by tool, what is allowed.
 * Throws ManifestError listing every problem found.
 */
export function resolvePermissions(manifest: unknown, catalog: readonly Tool[], options: { readOnly?: boolean } = {}): Permissions {
  const problems: string[] = [];
  const readOnly = options.readOnly ?? false;
  if (!isObject(manifest)) throw new ManifestError(['the file must contain a JSON object']);

  for (const key of Object.keys(manifest)) {
    if (!TOP_LEVEL_KEYS.includes(key)) problems.push(`unknown setting "${key}".${suggest(key, TOP_LEVEL_KEYS)}`);
  }
  if (manifest.version !== 1) problems.push('"version" must be 1');

  const categories = new Map<string, Access[]>();
  const fallbacks = new Map<Profile, Access[]>();
  const rules = new Map<string, boolean>();

  for (const profile of PROFILES) {
    const section = manifest[profile];
    const inProfile = catalog.filter((tool) => tool.profile === profile);
    const knownCategories = new Set(inProfile.map((tool) => tool.category));
    const byName = new Map(inProfile.map((tool) => [tool.name, tool]));
    if (!isObject(section)) {
      problems.push(`"${profile}" is required and must be an object with "categories"`);
      continue;
    }
    for (const key of Object.keys(section)) {
      if (!PROFILE_KEYS.includes(key)) problems.push(`${profile}: unknown setting "${key}".${suggest(key, PROFILE_KEYS)}`);
    }
    if (!isObject(section.categories)) {
      problems.push(`${profile}.categories is required and must be an object`);
    } else {
      for (const [category, value] of Object.entries(section.categories)) {
        const where = `${profile}.categories.${category}`;
        if (category === '*') {
          fallbacks.set(profile, parseCategoryValue(value, where, problems));
        } else if (!knownCategories.has(category)) {
          problems.push(`${profile}: unknown category "${category}".${suggest(category, knownCategories)}`);
        } else {
          categories.set(category, parseCategoryValue(value, where, problems));
        }
      }
    }
    if (section.tools !== undefined && !isObject(section.tools)) {
      problems.push(`${profile}.tools must be an object`);
    } else if (isObject(section.tools)) {
      for (const [name, value] of Object.entries(section.tools)) {
        if (!byName.has(name)) {
          const elsewhere = catalog.find((tool) => tool.name === name);
          problems.push(
            elsewhere ? `${profile}.tools: "${name}" belongs under "${elsewhere.profile}"` : `${profile}: unknown tool "${name}".${suggest(name, byName.keys())}`,
          );
        } else if (typeof value !== 'boolean') {
          problems.push(`${profile}.tools.${name} must be true or false`);
        } else {
          rules.set(name, value);
        }
      }
    }
  }

  if (problems.length) throw new ManifestError(problems);

  const tools = new Map<string, ResolvedTool>();
  const features: Record<Profile, Feature[]> = { user: [], admin: [] };
  for (const tool of catalog) {
    const rule = rules.get(tool.name);
    const listed = categories.has(tool.category);
    const fallback = fallbacks.get(tool.profile);
    const categoryAccess = categories.get(tool.category) ?? fallback ?? [];
    const categoryLabel = listed ? `${tool.profile}.categories.${tool.category}` : fallback ? `${tool.profile}.categories.*` : undefined;

    let enabled: boolean;
    let reason: string;
    if (rule !== undefined) {
      enabled = rule;
      reason = `${tool.profile}.tools.${tool.name} is ${rule}`;
    } else if (categoryAccess.includes(tool.access)) {
      enabled = true;
      reason = `${categoryLabel} allows "${tool.access}"`;
    } else {
      enabled = false;
      reason = categoryLabel ? `${categoryLabel} does not allow "${tool.access}"` : `category "${tool.category}" is not listed`;
    }
    if (enabled && readOnly && tool.access !== 'read') {
      enabled = false;
      reason = `READ_ONLY is on (would otherwise be allowed: ${reason})`;
    }
    const feature = featureOf(tool);
    if (enabled && !features[tool.profile].includes(feature)) features[tool.profile].push(feature);
    tools.set(tool.name, { tool, enabled, reason });
  }

  return { tools, readOnly, features };
}

/** True when a connection granted `granted` features may use this tool. */
export function isCallable(resolved: ResolvedTool, granted: readonly string[]): boolean {
  return resolved.enabled && granted.includes(featureOf(resolved.tool));
}

/** The Graph permissions the enabled tools of one endpoint need between them, sorted. */
export function graphScopesFor(permissions: Permissions, profile: Profile, features?: readonly string[]): string[] {
  const scopes = new Set<string>(['User.Read']);
  for (const resolved of permissions.tools.values()) {
    if (resolved.tool.profile !== profile || !resolved.enabled) continue;
    if (features && !features.includes(featureOf(resolved.tool))) continue;
    for (const scope of resolved.tool.scopes) scopes.add(scope);
  }
  return [...scopes].sort();
}

/** The SharePoint delegated permissions the enabled tools of one endpoint need between them, sorted. */
export function sharePointScopesFor(permissions: Permissions, profile: Profile): string[] {
  const scopes = new Set<string>();
  for (const resolved of permissions.tools.values()) {
    if (resolved.tool.profile !== profile || !resolved.enabled) continue;
    for (const scope of resolved.tool.sharePointScopes ?? []) scopes.add(scope);
  }
  return [...scopes].sort();
}
