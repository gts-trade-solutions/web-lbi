/**
 * Self-contained English grammar checker (no external service, no npm deps,
 * nothing leaves the server).
 *
 * It sits beside lib/spellcheck.ts and runs on the same text, through the same
 * button: a surveyor presses "Check spelling & grammar" once and gets both.
 *
 * The text it reads is survey wording - short, telegraphic, often typed
 * entirely in capitals ("OVERHEAD CABLE CROSSING WITH A HIGHT OF 5.2 M").
 * A grammar checker tuned for essays would bury that in false alarms, so
 * every rule here is deliberately narrow: it fires only where the mistake is
 * unambiguous and the fix is certain. A rule that would argue with correct
 * survey English has been left out on purpose rather than tuned down.
 *
 * Each finding carries the exact span it covers, so one click replaces
 * exactly that text and nothing else.
 */

export type GrammarIssue = {
  /** Stable id for the rule, so findings can be grouped or suppressed. */
  rule: string;
  /** Plain-English explanation, written for someone who is not a writer. */
  message: string;
  /** Where the problem is, as indexes into the field's own text. */
  start: number;
  end: number;
  /** Exactly the text at [start, end) - what the button will replace. */
  text: string;
  /** What to put in its place. An empty string means "delete this". */
  suggestion: string;
};

// Addresses, emails and file names are not prose. They are blanked to spaces
// of the SAME LENGTH before the rules run, so every index still lines up with
// the original text.
const NON_PROSE_RE =
  /\b(?:https?:\/\/|www\.)\S+|\b[\w.+-]+@[\w.-]+\.\w+\b|\b[\w-]+\.(?:jpe?g|png|gif|webp|pdf|docx?|xlsx?|csv|zip|gpx)\b/gi;

/**
 * A character no rule looks at, used to mask out non-prose while keeping
 * every index lined up with the original. It is deliberately NOT a space:
 * masking an email address with spaces made the double-space rule offer to
 * "tidy" the address away.
 */
const MASK = "\u0001";

function blankNonProse(text: string): string {
  return text.replace(NON_PROSE_RE, (m) => MASK.repeat(m.length));
}

/** True when the wording carries no case information, because it is all caps. */
function isAllCaps(text: string): boolean {
  return /[A-Za-z]/.test(text) && text === text.toUpperCase();
}

/**
 * Words that are spelled with a vowel but SOUND like a consonant, so they
 * take "a" and not "an": a university, a one-way road, a user manual.
 */
const SOUNDS_LIKE_CONSONANT = [
  "uni", "use", "used", "user", "users", "using", "usual", "usually",
  "unit", "units", "unity", "union", "unions", "unique", "universal",
  "university", "universities", "utility", "utilities", "utensil",
  "european", "euro", "euros", "eulogy", "ewe", "ufo",
  "one", "once", "ones",
];

/**
 * Words that start with a silent letter and so SOUND like a vowel: an hour,
 * an honest mistake. ("herb" is left out - it is only silent in US English.)
 */
const SOUNDS_LIKE_VOWEL = [
  "hour", "hours", "hourly", "honest", "honestly", "honesty",
  "honour", "honours", "honor", "honors", "honourable", "honorable",
  "heir", "heirs",
];

/**
 * Put a replacement into the same case the writer used.
 *
 * A ONE-LETTER word is skipped for the all-capitals test: "A" is equal to
 * its own uppercase, so "a overhead" used to be corrected to "AN overhead"
 * in the middle of an ordinary sentence.
 */
function matchCase(hit: string, replacement: string, raw?: string): string {
  // A field typed wholly in capitals - which survey wording very often is -
  // must stay that way, even when the word being replaced is a single
  // letter that cannot say so for itself.
  if (raw !== undefined && isAllCaps(raw)) return replacement.toUpperCase();
  if (hit.length > 1 && /[A-Z]/.test(hit) && hit === hit.toUpperCase()) {
    return replacement.toUpperCase();
  }
  if (/^[A-Z]/.test(hit)) {
    return replacement.charAt(0).toUpperCase() + replacement.slice(1);
  }
  return replacement;
}

function startsWithAny(word: string, list: string[]): boolean {
  for (let i = 0; i < list.length; i += 1) {
    if (word === list[i]) return true;
  }
  return false;
}

/** "a" or "an" - which one belongs in front of this word. */
function articleFor(nextWord: string): "a" | "an" | null {
  // A hyphenated word is read by its FIRST part: "a one-way section" takes
  // its sound from "one", not from "one-way".
  const w = nextWord.toLowerCase().split("-")[0];
  if (!/^[a-z]/.test(w)) return null;
  if (startsWithAny(w, SOUNDS_LIKE_VOWEL)) return "an";
  if (startsWithAny(w, SOUNDS_LIKE_CONSONANT)) return "a";
  // Anything else beginning u- is a coin toss by sound (an umbrella, a uniform)
  // and not worth an argument, so it is left alone entirely.
  if (w.charAt(0) === "u") return null;
  return /^[aeio]/.test(w) ? "an" : "a";
}

/** Short words that end in a dot without ending a sentence. */
const ABBREVIATIONS = [
  "approx", "etc", "fig", "max", "min", "nos", "rd", "st", "mt", "mts",
  "kms", "hrs", "ltd", "pvt", "govt", "dept", "jn", "ch", "inc", "vs",
];

/** Pairs that really are written twice in a row. */
const LEGITIMATE_DOUBLES = ["had", "that", "is"];

type Rule = (text: string, raw: string, out: GrammarIssue[]) => void;

// ---- The rules ----------------------------------------------------------

/**
 * "the the road" - the same word typed twice in a row.
 *
 * Two rules keep real wording safe. Only a gap of spaces counts, so a word
 * repeated across a line break (a heading, then the detail under it) is
 * left alone. And a pair that is capitalised twice is a PLACE NAME, not a
 * slip - "North Dum Dum junction" is a real junction in Kolkata, and this
 * used to offer to delete half of it.
 */
const repeatedWord: Rule = (text, raw, out) => {
  const re = /\b([A-Za-z][A-Za-z'’]*)([ \t]+)\1\b/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const word = m[1].toLowerCase();
    if (startsWithAny(word, LEGITIMATE_DOUBLES)) continue;
    const second = m[0].slice(m[1].length + m[2].length);
    const bothCapitalised = /^[A-Z]/.test(m[1]) && /^[A-Z]/.test(second);
    if (bothCapitalised && !isAllCaps(raw)) continue;
    // Delete the second copy and the space in front of it.
    const start = m.index + m[1].length;
    const end = m.index + m[0].length;
    out.push({
      rule: "repeated-word",
      message: `"${m[1]}" is typed twice in a row.`,
      start,
      end,
      text: raw.slice(start, end),
      suggestion: "",
    });
  }
};

/** "a overhead cable" / "an road" - the wrong one of a / an. */
const wrongArticle: Rule = (text, raw, out) => {
  const re = /\b(an?)(\s+)([A-Za-z][A-Za-z'’-]*)/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const used = m[1].toLowerCase();
    const next = m[3];
    // An acronym is read letter by letter ("an MOU", "a UPS"), which this
    // cannot know, so short all-capitals words are left alone.
    if (next.length <= 5 && next === next.toUpperCase() && /[A-Z]/.test(next)) continue;
    const want = articleFor(next);
    if (!want || want === used) continue;
    const start = m.index;
    const end = m.index + m[1].length;
    const hit = raw.slice(start, end);
    // Keep the capitalisation the writer used.
    const fix = matchCase(hit, want, raw);
    out.push({
      rule: "a-an",
      message: `"${hit} ${next}" should be "${fix} ${next}".`,
      start,
      end,
      text: hit,
      suggestion: fix,
    });
  }
};

/** "should of" - almost always "should have". */
const haveNotOf: Rule = (text, raw, out) => {
  const re = /\b(should|would|could|must|might)(\s+)of\b/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index + m[1].length + m[2].length;
    const end = m.index + m[0].length;
    const hit = raw.slice(start, end);
    const fix = matchCase(hit, "have", raw);
    out.push({
      rule: "have-not-of",
      message: `"${m[1]} of" should be "${m[1]} have".`,
      start,
      end,
      text: hit,
      suggestion: fix,
    });
  }
};

/** "more then 3 m" - a comparison takes "than", not "then". */
const thanNotThen: Rule = (text, raw, out) => {
  const re = /\b(more|less|fewer|greater|higher|lower|bigger|smaller|wider|narrower|better|worse|rather|other)(\s+)then\b/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index + m[1].length + m[2].length;
    const end = m.index + m[0].length;
    const hit = raw.slice(start, end);
    const fix = matchCase(hit, "than", raw);
    out.push({
      rule: "than-not-then",
      message: `"${m[1]} then" should be "${m[1]} than".`,
      start,
      end,
      text: hit,
      suggestion: fix,
    });
  }
};

/** "its a bridge" - that one means "it is", so it takes an apostrophe. */
const itsApostrophe: Rule = (text, raw, out) => {
  const re = /\bits(\s+)(a|an|the|not|also|very|too|going|been|better|clear|possible)\b/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index;
    const end = m.index + 3;
    const hit = raw.slice(start, end);
    const fix = matchCase(hit, "it's", raw);
    out.push({
      rule: "its-apostrophe",
      message: `"${hit} ${m[2]}" means "it is", so it needs an apostrophe: "${fix}".`,
      start,
      end,
      text: hit,
      suggestion: fix,
    });
  }
};

/** "cable , pole" - a stray space in front of punctuation. */
const spaceBeforePunctuation: Rule = (text, raw, out) => {
  const re = /[A-Za-z0-9)\]]( +)([,.;:!?])/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index + 1;
    const end = start + m[1].length;
    out.push({
      rule: "space-before-punctuation",
      message: `There is a space before the "${m[2]}".`,
      start,
      end,
      text: raw.slice(start, end),
      suggestion: "",
    });
  }
};

/** "cable,pole" - no space after the comma. Numbers like 1,000 are left alone. */
const missingSpaceAfterComma: Rule = (text, raw, out) => {
  const re = /[A-Za-z](,|;)([A-Za-z])/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index + 1;
    const end = start + 1;
    out.push({
      rule: "missing-space-after-comma",
      message: `A space is missing after the "${m[1]}".`,
      start,
      end,
      text: raw.slice(start, end),
      suggestion: m[1] + " ",
    });
  }
};

/**
 * "cable.Overhead pole" - no space after a full stop. Only fires when a real
 * word ends the sentence and a capital starts the next, so "e.g." and "No.5"
 * and decimals are never touched.
 */
const missingSpaceAfterStop: Rule = (text, raw, out) => {
  const re = /[A-Za-z]{3,}(\.)([A-Z][a-z])/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index + m[0].indexOf(".");
    const end = start + 1;
    out.push({
      rule: "missing-space-after-stop",
      message: "A space is missing after the full stop.",
      start,
      end,
      text: raw.slice(start, end),
      suggestion: ". ",
    });
  }
};

/** ",," or "!!" - punctuation typed twice. "..." is a real thing and is kept. */
const doublePunctuation: Rule = (text, raw, out) => {
  const re = /([,;:!?])\1+|(?<![.])\.\.(?!\.)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index;
    const end = m.index + m[0].length;
    const ch = m[0].charAt(0);
    out.push({
      rule: "double-punctuation",
      message: `"${m[0]}" - that punctuation is typed more than once.`,
      start,
      end,
      text: raw.slice(start, end),
      suggestion: ch,
    });
  }
};

/** Two or more spaces between words. */
const doubleSpace: Rule = (text, raw, out) => {
  const re = /[^\s](  +)[^\s]/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index + 1;
    const end = start + m[1].length;
    out.push({
      rule: "double-space",
      message: `${m[1].length} spaces between two words.`,
      start,
      end,
      text: raw.slice(start, end),
      suggestion: " ",
    });
    re.lastIndex = end; // the trailing character may start the next gap
  }
};

/**
 * A lone lowercase "i" standing for the word I.
 *
 * Only where a verb follows, because in survey wording a bare "i" is
 * almost always a list marker - "• i - beams girder structure", roman
 * numeral one - and capitalising those was by far this checker's loudest
 * false alarm (113 of them across the real points).
 */
const loneI: Rule = (text, raw, out) => {
  const re = /(^|[^A-Za-z'’])i(?=\s+(?:am|was|will|have|had|think|thought|saw|see|found|find|would|could|should|can|did|do|does|went|got|believe|checked|noticed|measured)\b)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    const start = m.index + m[1].length;
    out.push({
      rule: "lone-i",
      message: 'The word "I" is always a capital.',
      start,
      end: start + 1,
      text: raw.slice(start, start + 1),
      suggestion: "I",
    });
  }
};

/**
 * A sentence that starts with a small letter. Skipped entirely when the
 * wording is typed in capitals, which carries no case information at all.
 */
const sentenceCapital: Rule = (text, raw, out) => {
  if (isAllCaps(raw)) return;
  const re = /(^|[.!?]\s+|\n\s*)([a-z])/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    // "e.g. the small one" and "No. 5 culvert" are not new sentences. The
    // short word in front of the dot gives an abbreviation away.
    if (m[1].charAt(0) === ".") {
      const before = (text.slice(0, m.index).match(/([A-Za-z]+)$/) || ["", ""])[1];
      if (before.length <= 2 || startsWithAny(before.toLowerCase(), ABBREVIATIONS)) continue;
    }
    const start = m.index + m[1].length;
    const letter = raw.charAt(start);
    // A unit or a measurement is written in small letters on purpose.
    const word = (text.slice(start).match(/^[A-Za-z]+/) || [""])[0];
    if (word.length <= 2 && word !== "a" && word !== "i") continue;
    out.push({
      rule: "sentence-capital",
      message: `A sentence starts with a small letter: "${word}".`,
      start,
      end: start + 1,
      text: letter,
      suggestion: letter.toUpperCase(),
    });
  }
};

const RULES: Rule[] = [
  repeatedWord,
  wrongArticle,
  haveNotOf,
  thanNotThen,
  itsApostrophe,
  spaceBeforePunctuation,
  missingSpaceAfterComma,
  missingSpaceAfterStop,
  doublePunctuation,
  doubleSpace,
  loneI,
  sentenceCapital,
];

/**
 * Every grammar problem in one field's wording, in the order they appear.
 *
 * Overlapping findings are dropped (the earlier one wins) so two rules can
 * never offer two different fixes for the same characters.
 */
export function checkGrammar(text: string): GrammarIssue[] {
  const raw = String(text ?? "");
  if (!raw.trim()) return [];
  // A runaway field is not worth scanning, and the rules are all linear.
  if (raw.length > 20000) return [];

  const scanned = blankNonProse(raw);
  const found: GrammarIssue[] = [];
  for (let i = 0; i < RULES.length; i += 1) {
    try {
      RULES[i](scanned, raw, found);
    } catch (e) {
      // One bad rule must never cost the writer the other eleven.
      console.error("[grammar] rule failed:", e);
    }
  }

  found.sort((a, b) => (a.start !== b.start ? a.start - b.start : a.end - b.end));
  const kept: GrammarIssue[] = [];
  let lastEnd = -1;
  for (let i = 0; i < found.length; i += 1) {
    const f = found[i];
    if (f.start < lastEnd) continue; // overlaps something already reported
    if (f.end <= f.start) continue;
    kept.push(f);
    lastEnd = f.end;
  }
  // A wall of findings helps nobody; the worst offenders are enough to act on.
  return kept.slice(0, 40);
}
