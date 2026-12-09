import fs from "fs";
import path from "path";

/**
 * Self-contained English spell checker (no external service, no npm deps).
 *
 * - Dictionary + word frequencies come from a bundled 50k word list
 *   (lib/data/en_50k.txt, "word count" per line).
 * - Suggestions: exact edit-distance-1 candidates first (cheap and precise),
 *   then a bounded-distance scan of the dictionary for anything harder.
 * - A seeded domain allow-list (survey / transport / logistics terms,
 *   British spellings) keeps real work vocabulary from being flagged.
 * - Callers may pass their own extra "known" words (the user's taught words).
 */

// ---- Dictionary load (once per server process) --------------------------

let FREQ: Map<string, number> | null = null;
/**
 * Dictionary words bucketed by length, so the fallback scan only looks at
 * words that could possibly be within the distance budget. A 9-letter typo
 * visits ~5 buckets instead of all 50,000 words.
 */
let BY_LEN: Map<number, string[]> | null = null;

function loadDict(): Map<string, number> {
  if (FREQ) return FREQ;
  const freq = new Map<string, number>();
  try {
    const file = path.join(process.cwd(), "lib", "data", "en_50k.txt");
    const text = fs.readFileSync(file, "utf8");
    for (const line of text.split("\n")) {
      const sp = line.indexOf(" ");
      if (sp <= 0) continue;
      const word = line.slice(0, sp).trim().toLowerCase();
      const count = Number(line.slice(sp + 1).trim()) || 1;
      // Keep purely-alphabetic words only (drop contractions / junk).
      if (!word || !/^[a-z]+$/.test(word)) continue;
      if (!freq.has(word)) freq.set(word, count);
    }
  } catch (e) {
    console.error("[spellcheck] dictionary load failed:", e);
  }
  // Seed domain + British-spelling vocabulary with a modest frequency so it
  // counts as "known" and can also surface as a suggestion.
  for (const w of EXTRA_WORDS) {
    const k = w.toLowerCase();
    if (/^[a-z]+$/.test(k) && !freq.has(k)) freq.set(k, 500);
  }
  // Drop the misspellings the word list carries as real entries. Done
  // before the length buckets are built so they can never be suggested
  // either.
  for (const bad of Object.keys(COMMON_MISSPELLINGS)) freq.delete(bad);
  FREQ = freq;

  const byLen = new Map<number, string[]>();
  // forEach, not for..of: this tsconfig targets ES5 without
  // downlevelIteration, so iterating a Map/Set directly is a compile error.
  freq.forEach((_count, w) => {
    const n = w.length;
    const bucket = byLen.get(n);
    if (bucket) bucket.push(w);
    else byLen.set(n, [w]);
  });
  BY_LEN = byLen;

  return freq;
}

function lengthBuckets(): Map<number, string[]> {
  if (!BY_LEN) loadDict();
  return BY_LEN as Map<number, string[]>;
}

// Survey / road / transport / logistics vocabulary + common British
// spellings that a 50k subtitle list often lacks. Lowercase, letters only.
const EXTRA_WORDS: string[] = [
  // road / survey engineering
  "chainage", "culvert", "culverts", "gantry", "gantries", "cantilever",
  "underpass", "overpass", "flyover", "flyovers", "median", "carriageway",
  "carriageways", "kerb", "kerbs", "kerbside", "verge", "verges", "embankment",
  "embankments", "overhang", "overhangs", "clearance", "clearances",
  "obstruction", "obstructions", "bollard", "bollards", "guardrail",
  "guardrails", "signage", "hoarding", "hoardings", "pylon", "pylons",
  "substation", "feeder", "conductor", "conductors", "encroachment",
  "encroachments", "demolish", "demolition", "dismantle", "dismantling",
  "realign", "realignment", "widen", "widening", "divert", "diversion",
  "diversions", "axle", "axles", "trailer", "trailers", "lowbed", "lowboy",
  "oversize", "oversized", "consignment", "consignments", "cargo", "convoy",
  "escort", "permit", "permits", "toll", "tollgate", "tollbooth",
  "roundabout", "roundabouts", "junction", "junctions", "intersection",
  "intersections", "bypass", "footpath", "drainage", "utility", "utilities",
  "overhead", "catenary", "railway", "crossing", "crossings", "parapet",
  "parapets", "retaining", "gradient", "gradients", "incline", "decline",
  "hairpin", "metalled", "bituminous", "tarmac", "laterite", "abutment",
  "abutments", "pier", "piers", "span", "spans", "girder", "girders", "deck",
  "approach", "approaches", "shoulder", "shoulders", "formation", "alignment",
  "turning", "radius", "swept", "swing", "tracking", "obstacle", "obstacles",
  "navigable", "traversable", "manoeuvre", "manoeuvrability", "maneuver",
  "maneuverability", "overswing", "offtake", "pavement", "potholes", "pothole",
  "widths", "heights", "terminal", "terminals", "gateway", "gateways",
  // India context place words
  "nagar", "chowk", "naka", "phata", "ghat", "maidan", "colony", "sector",
  "taluka", "tehsil", "mandal", "highway", "expressway", "marg",
  // British spellings
  "authorise", "authorised", "authorises", "authorising", "authorisation",
  "organise", "organised", "organises", "organisation", "colour", "colours",
  "coloured", "metre", "metres", "kilometre", "kilometres", "centre",
  "centres", "centred", "labour", "neighbour", "programme", "licence",
  "defence", "offence", "travelling", "travelled", "cancelled", "modelling",
  "levelling", "signalling", "recognise", "recognised", "utilise", "utilised",
  "analyse", "analysed", "favour", "favourable", "behaviour",
  // Indian road / transport bodies. Needed because a 5+ letter acronym in
  // an ALL-CAPS field is no longer assumed to be one.
  "morth", "nhai", "nhidcl", "mmrda", "cidco", "msrdc", "nhdp", "ghmc",
  "bbmp", "bharatmala", "pwd", "rto", "odc", "jnpt",
  // Web/addressing fragments that appear in pasted text and are not typos.
  "http", "https", "www", "com", "html", "pdf", "docx", "url", "api",
];

/**
 * Misspellings the DICTIONARY ITSELF contains, plus the classic English
 * ones, mapped to the correct word.
 *
 * en_50k.txt is built from subtitle text, so it carries what people
 * actually type: "seperate" (166), "occured" (281), "untill" (388),
 * "alot" (831) and "wich" (265) are all in it as ordinary entries. Every
 * one of those was therefore accepted silently and never offered a
 * correction. These are deleted from the dictionary at load, so they can
 * neither pass as correct nor be suggested, and the right word is put at
 * the head of their suggestions.
 */
const COMMON_MISSPELLINGS: Record<string, string> = {
  // present in en_50k.txt as real entries
  seperate: "separate", seperately: "separately", seperation: "separation",
  occured: "occurred", occuring: "occurring", occurence: "occurrence",
  untill: "until", wich: "which", alot: "a lot", teh: "the", adn: "and",
  recieved: "received", refered: "referred", stoped: "stopped",
  writting: "writing", truely: "truly", upto: "up to",
  // classic English slips
  recieve: "receive", definately: "definitely", accomodate: "accommodate",
  thier: "their", enviroment: "environment", maintainance: "maintenance",
  neccessary: "necessary", acheive: "achieve", begining: "beginning",
  beleive: "believe", calender: "calendar", collegue: "colleague",
  comming: "coming", commited: "committed", concious: "conscious",
  embarass: "embarrass", existance: "existence", foriegn: "foreign",
  goverment: "government", grammer: "grammar", independant: "independent",
  occassion: "occasion", priviledge: "privilege", publically: "publicly",
  recomend: "recommend", recomendation: "recommendation",
  relevent: "relevant", succesful: "successful", sucessful: "successful",
  succesfully: "successfully", tommorow: "tomorrow", wierd: "weird",
  arguement: "argument", basicly: "basically", bussiness: "business",
  completly: "completely", diffrent: "different", finaly: "finally",
  happend: "happened", intrested: "interested", knowlege: "knowledge",
  libary: "library", managment: "management", posible: "possible",
  prefered: "preferred", probaly: "probably", similiar: "similar",
  sincerly: "sincerely", suprise: "surprise",
  // the ones that keep turning up in route-survey wording
  lenght: "length", heigth: "height", hieght: "height", widht: "width",
  clearence: "clearance", crosisng: "crossing", crossign: "crossing",
  junciton: "junction", divertion: "diversion", obstruciton: "obstruction",
  vehical: "vehicle", transportaion: "transportation", aproach: "approach",
  availble: "available", requird: "required", mesurement: "measurement",
  underpas: "underpass", culvrt: "culvert", trafic: "traffic",
  hight: "height",
};

/**
 * The real dictionary: Hunspell's English, via nspell.
 *
 * The bundled en_50k.txt is a SUBTITLE frequency list. It has no affix
 * rules, so every inflection has to appear in it verbatim, and it carries
 * what people actually type - "seperate", "occured", "untill", "alot" and
 * "wich" are all in it as ordinary entries. Hunspell knows the affix rules
 * and rejects all five.
 *
 * en_50k is still loaded, but only for what it is good at: ranking
 * suggestions by how common the word actually is.
 *
 * null = tried and unavailable; the checker then falls back to the old
 * edit-distance engine rather than silently passing everything.
 */
type Speller = {
  correct: (word: string) => boolean;
  suggest: (word: string) => string[];
  add: (word: string) => void;
  remove?: (word: string) => void;
};
let SPELL: Speller | null | undefined;

function dictionaryFiles(): { aff: Buffer; dic: Buffer } | null {
  const candidates = [
    [path.join(process.cwd(), "lib", "data", "en.aff"), path.join(process.cwd(), "lib", "data", "en.dic")],
    // Straight from the package, for a dev server started without the
    // prebuild step having run.
    [
      path.join(process.cwd(), "node_modules", "dictionary-en", "index.aff"),
      path.join(process.cwd(), "node_modules", "dictionary-en", "index.dic"),
    ],
  ];
  for (const [affPath, dicPath] of candidates) {
    try {
      return { aff: fs.readFileSync(affPath), dic: fs.readFileSync(dicPath) };
    } catch {
      /* try the next location */
    }
  }
  return null;
}

function loadSpell(): Speller | null {
  if (SPELL !== undefined) return SPELL;
  try {
    // require, not import: nspell is CommonJS and this file is only ever
    // run on the server.
    // eslint-disable-next-line @typescript-eslint/no-var-requires
    const nspell = require("nspell");
    const files = dictionaryFiles();
    if (!files) throw new Error("en.aff / en.dic not found");
    const sp = nspell(files) as Speller;
    // Survey vocabulary and British spellings. The dictionary is US
    // English, so without these it flags kerb, metres, authorised,
    // chainage and manoeuvrability on every report.
    for (const w of EXTRA_WORDS) {
      try {
        sp.add(w);
      } catch {
        /* one bad word must not sink the dictionary */
      }
    }
    // And these must stay WRONG even if the dictionary would take them.
    for (const bad of Object.keys(COMMON_MISSPELLINGS)) {
      try {
        sp.remove?.(bad);
      } catch {
        /* ignore */
      }
    }
    SPELL = sp;
    console.log("[spellcheck] Hunspell dictionary loaded");
  } catch (err) {
    SPELL = null;
    console.error(
      "[spellcheck] Hunspell unavailable - falling back to the 50k word list:",
      err
    );
  }
  return SPELL;
}

const ALPHABET = "abcdefghijklmnopqrstuvwxyz";

function edits1(word: string): Set<string> {
  const splits: [string, string][] = [];
  for (let i = 0; i <= word.length; i++) splits.push([word.slice(0, i), word.slice(i)]);
  const out = new Set<string>();
  for (const [L, R] of splits) {
    if (R) out.add(L + R.slice(1)); // delete
    if (R.length > 1) out.add(L + R[1] + R[0] + R.slice(2)); // transpose
    for (const c of ALPHABET) {
      if (R) out.add(L + c + R.slice(1)); // replace
      out.add(L + c + R); // insert
    }
  }
  return out;
}

function known(words: Iterable<string>, dict: Map<string, number>): string[] {
  const out: string[] = [];
  for (const w of words) if (dict.has(w)) out.push(w);
  return out;
}

/**
 * Damerau-Levenshtein distance, abandoned as soon as it exceeds `max`.
 *
 * Returns `max + 1` to mean "further than the budget". Two rolling rows and
 * an early bail-out on the best value in a row keep this cheap enough to run
 * against a whole length-bucket of the dictionary.
 */
function boundedDistance(a: string, b: string, max: number): number {
  const la = a.length;
  const lb = b.length;
  if (Math.abs(la - lb) > max) return max + 1;
  if (a === b) return 0;

  let prevPrev: number[] = [];
  let prev: number[] = new Array(lb + 1);
  let cur: number[] = new Array(lb + 1);
  for (let j = 0; j <= lb; j++) prev[j] = j;

  for (let i = 1; i <= la; i++) {
    cur[0] = i;
    // Only cells within the diagonal band can be <= max.
    const from = Math.max(1, i - max);
    const to = Math.min(lb, i + max);
    if (from > 1) cur[from - 1] = max + 1;
    let best = max + 1;
    for (let j = from; j <= to; j++) {
      const cost = a.charCodeAt(i - 1) === b.charCodeAt(j - 1) ? 0 : 1;
      let v = Math.min(
        prev[j] + 1, // deletion
        cur[j - 1] + 1, // insertion
        prev[j - 1] + cost // substitution
      );
      // transposition ("teh" -> "the")
      if (
        i > 1 &&
        j > 1 &&
        a.charCodeAt(i - 1) === b.charCodeAt(j - 2) &&
        a.charCodeAt(i - 2) === b.charCodeAt(j - 1)
      ) {
        v = Math.min(v, prevPrev[j - 2] + 1);
      }
      cur[j] = v;
      if (v < best) best = v;
    }
    if (to < lb) cur[to + 1] = max + 1;
    if (best > max) return max + 1; // nothing in this row can still win
    prevPrev = prev;
    prev = cur;
    cur = new Array(lb + 1);
  }
  const d = prev[lb];
  return d > max ? max + 1 : d;
}

/** How far a suggestion may stray, by word length. */
function distanceBudget(len: number): number {
  if (len <= 4) return 1;
  if (len <= 7) return 2;
  return 3;
}

/**
 * Dictionary-only suggestions for a word, cached.
 *
 * Cached because the same typo repeats across a survey's points and across
 * fields, and because the fallback scan — while far cheaper than generating
 * every edit-distance-2 string — is still the most expensive thing here.
 */
const SUGGEST_CACHE = new Map<string, string[]>();
const SUGGEST_CACHE_MAX = 5000;

function sharedPrefix(a: string, b: string): number {
  const n = Math.min(a.length, b.length);
  let i = 0;
  while (i < n && a.charCodeAt(i) === b.charCodeAt(i)) i += 1;
  return i;
}

function rank(
  cands: Map<string, number>, // word -> distance
  dict: Map<string, number>,
  word: string
): string[] {
  return Array.from(cands.entries())
    .sort((a, b) => {
      // 1. closer edit distance wins
      if (a[1] !== b[1]) return a[1] - b[1];
      // 2. a candidate starting with the same letter is nearly always the
      //    intended word — typists rarely get the first letter wrong
      const aFirst = a[0][0] === word[0] ? 0 : 1;
      const bFirst = b[0][0] === word[0] ? 0 : 1;
      if (aFirst !== bFirst) return aFirst - bFirst;
      // 3. longer shared opening wins: a typist usually gets the start of
      //    the word right, and the slip is later in it. (Raw length was
      //    tried here and is worse - it ranks "require" over "required"
      //    for "requird", because a DROPPED letter is the commonest typo
      //    of all and makes the right word longer, not the same length.)
      const aPre = sharedPrefix(a[0], word);
      const bPre = sharedPrefix(b[0], word);
      if (aPre !== bPre) return bPre - aPre;
      // 4. then the more common English word
      return (dict.get(b[0]) || 0) - (dict.get(a[0]) || 0);
    })
    .map((e) => e[0])
    .slice(0, 6);
}

/**
 * Order candidates by what a person probably meant: the same opening
 * letter first (typists rarely get that wrong), then the commoner word.
 */
function rankByFrequency(
  candidates: string[],
  word: string,
  dict: Map<string, number>
): string[] {
  return candidates
    .slice(0, 24)
    .map((c, i) => ({ c, i }))
    .sort((a, b) => {
      const af = a.c[0]?.toLowerCase() === word[0] ? 0 : 1;
      const bf = b.c[0]?.toLowerCase() === word[0] ? 0 : 1;
      if (af !== bf) return af - bf;
      const freq =
        (dict.get(b.c.toLowerCase()) || 0) - (dict.get(a.c.toLowerCase()) || 0);
      if (freq !== 0) return freq;
      return a.i - b.i; // keep Hunspell's order for the rest
    })
    .map((x) => x.c)
    .slice(0, 6);
}

function dictSuggest(word: string): string[] {
  const cached = SUGGEST_CACHE.get(word);
  if (cached) return cached;

  const dict = loadDict();
  const cands = new Map<string, number>();

  // Pass 1 — exact edit-distance-1 hits. Generating ~54n strings and looking
  // each up is faster than any scan when the typo is a single slip, which is
  // most of them.
  for (const c of known(edits1(word), dict)) cands.set(c, 1);

  // Pass 2 — nothing within one edit, so walk the dictionary. The old code
  // built every edit-distance-2 string instead: 256,570 strings for a
  // 9-letter word, ~47 ms and a great deal of garbage, and it still gave up
  // whenever the right word was 3 edits away.
  if (cands.size === 0) {
    const max = distanceBudget(word.length);
    const buckets = lengthBuckets();
    for (let len = word.length - max; len <= word.length + max; len++) {
      const bucket = buckets.get(len);
      if (!bucket) continue;
      for (const cand of bucket) {
        const d = boundedDistance(word, cand, max);
        if (d <= max) cands.set(cand, d);
      }
    }
  }

  const out = rank(cands, dict, word);
  if (SUGGEST_CACHE.size >= SUGGEST_CACHE_MAX) SUGGEST_CACHE.clear();
  SUGGEST_CACHE.set(word, out);
  return out;
}

/** Ranked suggestions (best first) for a lowercase word. */
export function suggest(word: string, extra?: Set<string>): string[] {
  const dict = loadDict();
  const w = word.toLowerCase();
  const sp = loadSpell();
  const known = sp ? sp.correct(w) : dict.has(w);
  if ((known && !COMMON_MISSPELLINGS[w]) || (extra && extra.has(w))) return [];

  // A known misspelling has exactly one right answer — lead with it.
  const fix = COMMON_MISSPELLINGS[w];
  // Hunspell's own suggestions, re-ranked by how common the word really
  // is: for "wich" it offers rich / which / wick, and only the frequency
  // list knows which of those a person meant.
  const fromDict = sp ? rankByFrequency(sp.suggest(w), w, dict) : dictSuggest(w);
  if (fix) {
    const rest = fromDict.filter((x) => x !== fix);
    return [fix, ...rest].slice(0, 6);
  }
  if (!extra || extra.size === 0) return fromDict;

  // The caller's taught words are few, so check them directly and merge.
  const merged = new Map<string, number>();
  fromDict.forEach((s, i) => merged.set(s, 1 + i / 100)); // keep dictionary order
  const max = distanceBudget(w.length);
  extra.forEach((cand) => {
    if (!cand) return;
    const dist = boundedDistance(w, cand, max);
    if (dist <= max) merged.set(cand, dist);
  });
  return rank(merged, dict, w);
}

// ---- Full-text check -----------------------------------------------------

export type Misspelling = { word: string; suggestions: string[]; count: number };

// Match a word plus any trailing apostrophe-suffix (port's, don't).
const WORD_RE = /[A-Za-z][A-Za-z'’]*/g;
const SENTENCE_END = new Set([".", "!", "?", ":", ";", "\n", "\r", "•", "·", "-", "—", "–"]);
// URLs, emails and file names are not prose — blanking them keeps their
// fragments ("raceinnovations", "jpeg", "docx") out of the results.
const NON_PROSE_RE =
  /\b(?:https?:\/\/|www\.)\S+|\b[\w.+-]+@[\w.-]+\.\w+\b|\b[\w-]+\.(?:jpe?g|png|gif|webp|pdf|docx?|xlsx?|csv|zip|gpx)\b/gi;

function isAllUpper(s: string): boolean {
  return /[A-Z]/.test(s) && s === s.toUpperCase();
}

/**
 * True when the text carries no case information, because it was typed
 * entirely in capitals.
 *
 * Survey observations are very often written that way ("OVERHEAD CABLE
 * CROSSING WITH A HIGHT OF 5.2 M"). In such a field the ALL-CAPS acronym
 * rule below would skip every single word, so the whole field went
 * unchecked and the panel reported "no spelling mistakes found".
 */
function looksCaseless(text: string): boolean {
  let upperWords = 0;
  let casedWords = 0;
  const re = /[A-Za-z]{2,}/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    casedWords += 1;
    if (m[0] === m[0].toUpperCase()) upperWords += 1;
    if (casedWords >= 400) break; // a sample is enough to tell
  }
  if (casedWords < 2) return false;
  return upperWords / casedWords >= 0.8;
}

/**
 * Up to this many letters, an ALL-CAPS token is read as an acronym even in
 * a field typed wholly in capitals: NH, SH, KM, LHS, RHS, ODC, ICD, JNPT.
 * Longer ones are checked, because in caps-only text "NECCESSARY" looks
 * exactly like an acronym and must not get a free pass.
 */
const ACRONYM_MAX_LEN = 4;

/**
 * Indian place names, from the gazetteer the route search already ships.
 *
 * Needed because the two checks below no longer give every capitalised word
 * a free pass, so "Bilaspur" and "Chhattisgarh" have to be known as names
 * rather than exempt by their capital letter.
 */
let PLACES: Set<string> | null = null;

function placeNames(): Set<string> {
  if (PLACES) return PLACES;
  const set = new Set<string>();
  try {
    const file = path.join(process.cwd(), "lib", "data", "in_cities.json");
    const raw = JSON.parse(fs.readFileSync(file, "utf8")) as Record<string, unknown>;
    for (const key of Object.keys(raw)) {
      const k = key.toLowerCase();
      // Single words only, and long enough that a short typo cannot hide
      // behind a gazetteer oddity.
      if (k.length >= 4 && /^[a-z]+$/.test(k)) set.add(k);
    }
  } catch (e) {
    console.error("[spellcheck] place-name list unavailable:", e);
  }
  // A misspelling we know about stays a misspelling even when the
  // gazetteer happens to carry it ("alot" is in there as a place).
  for (const bad of Object.keys(COMMON_MISSPELLINGS)) set.delete(bad);
  PLACES = set;
  return set;
}

/**
 * True when a real English word sits exactly one keystroke away.
 *
 * This is what separates a typo from a name. A slip like "Hight", "Widht"
 * or "Clearence" always has such a neighbour (height, width, clearance); a
 * name like "Hatband", "Chhattisgarh" or "Bilaspur" almost never does. It
 * is the evidence required before reporting a word whose capitalisation
 * leaves it genuinely ambiguous. Measured on 50 Indian place names and 31
 * real survey typos: 30 of 31 typos caught, 2 names wrongly flagged.
 */
const NEIGHBOUR_CACHE = new Map<string, boolean>();

function hasCloseRealWord(word: string): boolean {
  const cached = NEIGHBOUR_CACHE.get(word);
  if (cached !== undefined) return cached;
  // The DICTIONARY only, never the caller’s taught words: the answer is
  // cached across requests, and a word one user taught must not change
  // what another report reports.
  const sp = loadSpell();
  const dict = loadDict();
  let hit = false;
  edits1(word).forEach((c) => {
    if (!hit && c.length >= 3 && (sp ? sp.correct(c) : dict.has(c))) hit = true;
  });
  if (NEIGHBOUR_CACHE.size >= 5000) NEIGHBOUR_CACHE.clear();
  NEIGHBOUR_CACHE.set(word, hit);
  return hit;
}

/**
 * True when the word is a regular inflection of something known, so
 * "culverts", "widening" and "realigned" pass on the strength of their stem
 * instead of each needing its own dictionary entry.
 */
function stemIsKnown(core: string, isKnown: (w: string) => boolean): boolean {
  const tries: string[] = [];
  const add = (w: string) => {
    if (w.length >= 3) tries.push(w);
  };
  if (core.endsWith("s")) {
    add(core.slice(0, -1));
    if (core.endsWith("es")) add(core.slice(0, -2));
    if (core.endsWith("ies")) add(core.slice(0, -3) + "y");
  }
  if (core.endsWith("ed")) {
    add(core.slice(0, -2));
    add(core.slice(0, -1));
    if (core.length > 4 && core[core.length - 3] === core[core.length - 4]) {
      add(core.slice(0, -3)); // "fitted" -> "fit"
    }
  }
  if (core.endsWith("ing")) {
    add(core.slice(0, -3));
    add(core.slice(0, -3) + "e"); // "widening" -> "widen"/"widene"? -> "widen"
    if (core.length > 5 && core[core.length - 4] === core[core.length - 5]) {
      add(core.slice(0, -4)); // "fitting" -> "fit"
    }
  }
  if (core.endsWith("ly")) add(core.slice(0, -2));
  return tries.some(isKnown);
}

/**
 * Find likely-misspelled words in `text`.
 * Skips: numbers, words < 3 letters, short acronyms, URLs / emails / file
 * names, Indian place names, regular inflections of known words, and
 * anything in the dictionary, the domain allow-list, or the caller's
 * `ignore` set.
 *
 * Words whose capitalisation makes them ambiguous - typed in a caps-only
 * field, or capitalised in the middle of a sentence - are reported only
 * when a real English word sits one keystroke away. That lets "a Widht of
 * 3.5 m" and "A HIGHT OF 5.2 M" be found while "Bilaspur" is left alone.
 */
export function checkText(text: string, ignore?: string[]): Misspelling[] {
  const dict = loadDict();
  const extra = new Set<string>((ignore || []).map((w) => w.toLowerCase().trim()).filter(Boolean));
  const original = String(text || "");
  if (!original.trim()) return [];
  // Blank out non-prose, keeping the offsets so the sentence-start test below
  // still reads the real surrounding characters.
  const raw = original.replace(NON_PROSE_RE, (m) => " ".repeat(m.length));

  const sp = loadSpell();
  // Hunspell knows the affix rules, so "culverts", "widening" and
  // "realigned" need no stem guessing. The stem rules below only run for
  // the fallback engine, which has no affix knowledge at all.
  const isKnown = (w: string) =>
    extra.has(w) || (sp ? sp.correct(w) : dict.has(w));
  // Whether capital letters mean anything in this particular text.
  const caseless = looksCaseless(raw);
  const found = new Map<string, Misspelling>();
  let m: RegExpExecArray | null;
  WORD_RE.lastIndex = 0;
  while ((m = WORD_RE.exec(raw)) !== null) {
    const token = m[0];
    const start = m.index;
    const core = token.replace(/['’]/g, "").toLowerCase();
    if (core.length < 3) continue;
    if (!/^[a-z]+$/.test(core)) continue;

    // A misspelling we know about is always reported: its stem may be a
    // real word ("occured" stems to "occur"), the word list may carry it,
    // and no capital letter should excuse it. The user's own taught words
    // still win, so an ignore is respected.
    const certain = !extra.has(core) && !!COMMON_MISSPELLINGS[core];

    // Capitalisation that leaves it unclear whether this is a name or a
    // typo. Such a word is still checked, but needs the extra evidence at
    // the bottom of the loop before it is reported. Previously both of
    // these simply skipped the word, which is why a mistake typed in
    // capitals, or in Title Case, was never found at all.
    let ambiguousCase = false;

    if (isAllUpper(token)) {
      // In ordinary prose an ALL-CAPS word is an acronym: JNPT, LHS, ODC.
      // In a field typed wholly in capitals that tells us nothing, so only
      // short tokens still count as acronyms.
      const isAcronym = !caseless || core.length <= ACRONYM_MAX_LEN;
      if (isAcronym) {
        if (!certain) continue;
      } else {
        ambiguousCase = true;
      }
    } else if (/[A-Z]/.test(token[0])) {
      // Capitalised. At the start of a sentence that means nothing; in the
      // middle of one it is usually a proper noun - but "a Widht of 3.5 m"
      // is not.
      let j = start - 1;
      while (j >= 0 && (raw[j] === " " || raw[j] === "\t" || raw[j] === '"' || raw[j] === "'" || raw[j] === "(")) j--;
      const sentenceStart = j < 0 || SENTENCE_END.has(raw[j]);
      if (!sentenceStart) ambiguousCase = true;
    }

    if (!certain) {
      // Ask the dictionary about the word AS TYPED before anything else.
      // Hunspell holds proper nouns with their capital - Mumbai, Delhi,
      // Nagpur, Gujarat, Maharashtra, Narmada - and every lookup here
      // lowercased the word first, which threw that away and left all of
      // them looking like misspellings.
      const asTyped = token.replace(/['’]/g, "");
      if (sp && asTyped !== core && sp.correct(asTyped)) continue;
      if (isKnown(core)) continue;
      if (!sp && stemIsKnown(core, isKnown)) continue;
      if (placeNames().has(core)) continue;
      if (ambiguousCase && !hasCloseRealWord(core)) continue;
    }

    // Key on the lowercase form so "Widht" and "widht" are one finding with a
    // combined count, instead of two rows saying the same thing.
    const existing = found.get(core);
    if (existing) {
      existing.count += 1;
    } else {
      found.set(core, { word: token, suggestions: suggest(core, extra), count: 1 });
    }
  }
  return Array.from(found.values());
}
