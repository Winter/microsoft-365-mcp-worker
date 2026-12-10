/**
 * Word search over the tool catalogue for the find tool of each endpoint.
 *
 * Search only decides what is suggested. It never decides what may be called:
 * the caller filters results by permission, and every call is checked again.
 */
import { TOOLS } from './catalog/index.ts';
import type { Profile, Tool } from './types.ts';

const STOP_WORDS = new Set(
  ('a an the on of in for to and or by with from all get list show find my our is are be it its that this there ' +
    'what which who where how much many do does can has have me please about at as').split(' '),
);

function words(value: string): string[] {
  return value.toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
}

/** Trims endings so "patches", "patching" and "patched" all look for "patch", and "policy" finds "policies". */
function stem(term: string): string {
  if (term.length <= 4) return term;
  let base = term.replace(/(ies|es|s|y)$/, '');
  if (base.length > 5) base = base.replace(/(ing|ed)$/, '');
  if (/([a-z])\1$/.test(base) && base.length > 3) base = base.slice(0, -1); // "logg" -> "log"
  return base.length >= 3 ? base : term;
}

interface IndexEntry {
  name: string;
  /** Each distinct word of the tool, with the weight of the best place it appears. */
  weights: Map<string, number>;
}

const FIELD_WEIGHTS = { name: 4, keywords: 3, title: 2, rest: 1 } as const;

interface Index {
  entries: IndexEntry[];
  /** Every word worth correcting a typo to, with its ending trimmed. */
  vocabulary: { word: string; stem: string }[];
}

function buildIndex(tools: readonly Tool[]): Index {
  const entries = tools.map((tool) => {
    const weights = new Map<string, number>();
    const add = (list: string[], weight: number) => {
      for (const word of list) if ((weights.get(word) ?? 0) < weight) weights.set(word, weight);
    };
    add(words(`${tool.description} ${tool.category} ${Object.keys(tool.input).join(' ')}`), FIELD_WEIGHTS.rest);
    add(words(tool.title), FIELD_WEIGHTS.title);
    add(words((tool.keywords ?? []).join(' ')), FIELD_WEIGHTS.keywords);
    add(words(tool.name), FIELD_WEIGHTS.name);
    return { name: tool.name, weights };
  });
  const vocabulary = [...new Set(entries.flatMap((entry) => [...entry.weights.keys()]))]
    .filter((word) => word.length >= 4 && !STOP_WORDS.has(word))
    .map((word) => ({ word, stem: stem(word) }));
  return { entries, vocabulary };
}

// Each endpoint searches only its own tools: the user endpoint must not even suggest an admin tool.
const indexes = new Map<Profile, Index>();

function indexFor(profile: Profile): Index {
  let index = indexes.get(profile);
  if (!index) {
    index = buildIndex(TOOLS.filter((tool) => tool.profile === profile));
    indexes.set(profile, index);
  }
  return index;
}

/** Edit distance counting a swap of neighbouring letters as one change. Gives up past `limit`. */
function editDistance(a: string, b: string, limit: number): number {
  if (Math.abs(a.length - b.length) > limit) return limit + 1;
  let twoBack: number[] = [];
  let previous = Array.from({ length: b.length + 1 }, (_, column) => column);
  for (let row = 1; row <= a.length; row++) {
    const current = [row];
    let best = row;
    for (let column = 1; column <= b.length; column++) {
      const cost = a[row - 1] === b[column - 1] ? 0 : 1;
      let value = Math.min(previous[column]! + 1, current[column - 1]! + 1, previous[column - 1]! + cost);
      if (row > 1 && column > 1 && a[row - 1] === b[column - 2] && a[row - 2] === b[column - 1]) {
        value = Math.min(value, twoBack[column - 2]! + 1);
      }
      current.push(value);
      if (value < best) best = value;
    }
    if (best > limit) return limit + 1;
    twoBack = previous;
    previous = current;
  }
  return previous[b.length]!;
}

/**
 * A term matches a word it starts: "patch" matches "patches" and "patching".
 * Very short terms ("os", "ip", "av") must be the whole word, or they match half the catalogue.
 */
function directWeight(entry: IndexEntry, term: string): number {
  if (term.length <= 2) return entry.weights.get(term) ?? 0;
  let best = 0;
  for (const [word, weight] of entry.weights) {
    if (weight > best && word.startsWith(term)) best = weight;
  }
  return best;
}

/** How many wrong letters to forgive. Short words are one letter from too many others ("nope" from "node", "note") to guess at. */
function typoLimit(text: string): number {
  return text.length >= 8 ? 2 : text.length >= 5 ? 1 : 0;
}

function nearest(vocabulary: Index['vocabulary'], text: string, limit: number, form: (entry: Index['vocabulary'][number]) => string): string[] {
  let bestDistance = limit + 1;
  let best: string[] = [];
  for (const entry of vocabulary) {
    const distance = editDistance(text, form(entry), limit);
    if (distance < bestDistance) {
      bestDistance = distance;
      best = [entry.word];
    } else if (distance === bestDistance && distance <= limit) {
      best.push(entry.word);
    }
  }
  return best;
}

/** The catalogue words closest to a term nobody matched, if any are close enough to be a typo. */
function closestWords(vocabulary: Index['vocabulary'], term: string, raw: string): string[] {
  const limit = typoLimit(raw);
  if (!limit) return [];
  // The word as typed first. Only if that finds nothing, both with endings trimmed ("rebotting" against "reboot").
  const whole = nearest(vocabulary, raw, limit, (entry) => entry.word);
  if (whole.length || term === raw || !typoLimit(term)) return whole;
  return nearest(vocabulary, term, typoLimit(term), (entry) => entry.stem);
}

export interface SearchHit {
  name: string;
  /** How many of the query's words this tool matched. */
  matched: number;
  score: number;
}

export interface SearchResult {
  /** Best first. Empty when the query had no usable words. */
  hits: SearchHit[];
  /** Words nothing matched exactly, and what they were read as. */
  corrections: { from: string; to: string[] }[];
  /** Words that matched nothing at all. */
  unmatched: string[];
  terms: number;
}

const FUZZY_DISCOUNT = 0.6;
// Bounds the work one search can cost, whatever is typed into it.
const MAX_TERMS = 12;
const MAX_CORRECTIONS = 3;

export function searchTools(query: string, profile: Profile): SearchResult {
  const { entries: index, vocabulary } = indexFor(profile);
  const rawTerms = [...new Set(words(query.slice(0, 500)).filter((term) => !STOP_WORDS.has(term)))].slice(0, MAX_TERMS);
  const perTerm: Map<string, number>[] = [];
  const corrections: SearchResult['corrections'] = [];
  const unmatched: string[] = [];

  for (const raw of rawTerms) {
    const term = stem(raw);
    let weights = new Map<string, number>();
    for (const entry of index) {
      const weight = Math.max(directWeight(entry, term), term === raw ? 0 : directWeight(entry, raw));
      if (weight) weights.set(entry.name, weight);
    }
    if (!weights.size) {
      // Nothing uses this word. Before giving up on it, see whether it is a typo.
      const close = corrections.length < MAX_CORRECTIONS ? closestWords(vocabulary, term, raw) : [];
      if (close.length) {
        corrections.push({ from: raw, to: close });
        // Search for the corrected word as if it had been typed, so "tickts" finds "ticket" as well as "tickets".
        const corrected = [...new Set(close.map(stem))];
        weights = new Map();
        for (const entry of index) {
          const weight = Math.max(...corrected.map((word) => directWeight(entry, word)));
          if (weight) weights.set(entry.name, weight * FUZZY_DISCOUNT);
        }
      }
    }
    if (weights.size) perTerm.push(weights);
    else unmatched.push(raw);
  }

  const totals = new Map<string, SearchHit>();
  for (const weights of perTerm) {
    // A word few tools have says more than one most tools have ("restart" against "device").
    const rarity = Math.log(1 + index.length / weights.size);
    for (const [name, weight] of weights) {
      const hit = totals.get(name) ?? { name, matched: 0, score: 0 };
      hit.matched++;
      hit.score += weight * rarity;
      totals.set(name, hit);
    }
  }
  // Most words matched first, then the strongest match, then the shorter (usually more general) name.
  const hits = [...totals.values()].sort((a, b) => b.matched - a.matched || b.score - a.score || a.name.length - b.name.length || a.name.localeCompare(b.name));
  return { hits, corrections, unmatched, terms: perTerm.length };
}
