// ---------------------------------------------------------------------------
// Will this point's photo still fit on its own page?
//
// Each survey point prints as [table, then photo] on one A3 landscape page.
// When the OBSERVATION and REMARKS/ACTION cells carry a lot of text the table
// grows downwards, and past a certain length Word has no room left for the
// photo and drops it onto the next page - table alone on one page, photo alone
// on the next. The export already measures this and shrinks the text, then the
// photo, to avoid it (see the "MEASURED PAGE FIT" block in
// lib/reenaTemplateExport.ts), but once the text is long enough even those two
// shrinks cannot save it.
//
// This module answers the same question WITHOUT rendering anything, so the
// user can be warned before an export starts rather than after it finishes.
// It deliberately mirrors the export's own geometry and formula; the constants
// below are read off the real template and the real column maths:
//
//   page         A3 landscape, 23811 twips wide, 520-twip side margins
//   serial col   560 twips; category col  240px * 15 + 260 = 3860 twips
//   the rest     share the remainder as 17 : 6.8 : 17.5 : 32 : 16.2
//                (GPS, KM, LOCATION, OBSERVATION, REMARKS)
//   cells        140-twip margins all round, 28 twips before/after each para
//   body text    14pt (w:sz 28) with w:line="320"
//   photo        900 x 636 px = 9.38 x 6.63in at its standard size
//
// No Node-only APIs are used, so this runs in the browser as well as on the
// server - the warning is computed in the page, against exactly the points
// that are about to be exported.
// ---------------------------------------------------------------------------

const TWIPS_PER_IN = 1440;

/** Average glyph advance for mixed-case text, as a fraction of the font size. */
const CHAR_W_EM = 0.5;
/** Height of one single-spaced line, as a fraction of the font size. */
const SINGLE_LINE_EM = 1.17;

const BODY_PT = 14; // w:sz 28
const LINE_RAW = 320; // w:line, in 240ths of a line
const CELL_MAR_IN = 140 / TWIPS_PER_IN; // one side
const PARA_SPACING_IN = (28 + 28) / TWIPS_PER_IN; // before + after

/** How much height a point's page really has for [table + photo]. */
export const PHOTO_FIT_USABLE_IN = 9.2;
/** Below this the photo is too small to keep - Word puts it on the next page. */
export const PHOTO_FIT_MIN_H_IN = 2.3;
/** A photo at least this tall is a good size on A3; below it the text shrinks. */
export const PHOTO_FIT_GOOD_H_IN = 4.2;
/** Spare room kept under every photo, so a one-line measuring error is absorbed. */
export const PHOTO_FIT_SAFETY_IN = 0.5;
/** The photo's standard height: OBSERVATION_PHOTO_SIZE[1] (636px) at 96dpi. */
export const STD_PHOTO_H_IN = 636 / 96;
/** The text is never shrunk past this - below 70% the report stops being readable. */
const TEXT_SHRINK_FLOOR = 0.7;
/**
 * The green column-heading row, which never shrinks. An estimate: the heading
 * is one short line of bold 13pt text in cells with the same 140-twip margins.
 * It is the same on every point, so an error here shifts every measurement by
 * the same amount rather than misjudging one point against another.
 */
const HEADER_ROW_IN = 0.46;

// ---- Column widths, in inches, from the export's own maths ----------------
const CONTENT_DXA = 23811 - 520 - 520;
const TOTAL_DXA = CONTENT_DXA - 560;
const CATEGORY_COL_DXA = 240 * 15 + 260;
const OTHER_PCTS = [17, 6.8, 17.5, 32, 16.2];
const OTHER_SUM = OTHER_PCTS.reduce((a, b) => a + b, 0);
const REMAINING_DXA = Math.max(0, TOTAL_DXA - CATEGORY_COL_DXA);
const colIn = (pct: number) =>
  Math.round(REMAINING_DXA * (pct / OTHER_SUM)) / TWIPS_PER_IN;

const OBSERVATION_COL_IN = colIn(OTHER_PCTS[3]);
const REMARKS_COL_IN = colIn(OTHER_PCTS[4]);
const LOCATION_COL_IN = colIn(OTHER_PCTS[2]);

/** Height in inches of one cell holding `text`, at `scale` of full font size. */
function cellHeightIn(text: string, colWidthIn: number, scale: number): number {
  const pt = BODY_PT * scale;
  const textW = Math.max(0.2, colWidthIn - CELL_MAR_IN * 2);
  const lineH = (pt * SINGLE_LINE_EM * (LINE_RAW / 240)) / 72;
  const cpl = Math.max(4, Math.floor(textW / ((pt * CHAR_W_EM) / 72)));
  // Each hard break starts a new line, exactly as the export counts them.
  const paragraphs = String(text ?? "").split(/\r?\n/);
  let lines = 0;
  for (const p of paragraphs) lines += Math.max(1, Math.ceil(p.length / cpl));
  return CELL_MAR_IN * 2 + PARA_SPACING_IN + lines * lineH;
}

/**
 * The longest text a cell can hold before the photo stops fitting, found by
 * asking the same measurement above about longer and longer text.
 *
 * Each point prints as ONE table row, and that row is as tall as its TALLEST
 * cell - so a cell's own ceiling does not depend on what the other cells hold.
 * That is what makes a plain character limit honest: Observation can be told
 * "about 1,850 characters" whatever is in Remarks, because only the taller of
 * the two decides where the photo goes.
 *
 * The limit DOES depend on the line breaks already typed, because every hard
 * break starts a new line in Word - so a field full of short lines runs out
 * sooner, and the figure shown follows the text as it is actually written.
 */
const FIT_SEARCH_MAX = 20000;

/** `text` continued to `length` characters, keeping the breaks already typed. */
function atLength(text: string, length: number): string {
  const t = String(text ?? "");
  if (length <= t.length) return t.slice(0, length);
  return t + "x".repeat(length - t.length);
}

/** Does a cell of this text still leave the photo its page / its good size? */
function cellPasses(
  field: "observation" | "remarks",
  candidate: string,
  want: "fits" | "good"
): boolean {
  // Only this cell is filled in: the row takes the height of its tallest
  // cell, so this is exactly the point at which THIS cell becomes the one
  // that decides.
  const p: PointTextInput =
    field === "observation" ? { point: 0, observation: candidate } : { point: 0, remarks: candidate };
  const { roomLeftIn } = measurePointRoom(p);
  const { photoHeightIn, spills } = predictPhotoHeight(roomLeftIn);
  if (spills) return false;
  return want === "fits" ? true : photoHeightIn >= PHOTO_FIT_GOOD_H_IN;
}

/**
 * Answers already worked out, so typing does not re-run the search on every
 * key. The answer depends on the LINE BREAKS already typed and not on how
 * long the line being typed is: the search feeds the cell `text` continued
 * to N characters, and every length it tries works out to the same shape -
 * the finished lines, then one line being filled. So the key is the lengths
 * of the finished lines, and a surveyor typing into the last one hits it
 * every time. (`lastParagraphDoesNotMatter` in the tests proves the claim.)
 */
const limitCache = new Map<string, { limit: number; comfortable: number }>();
const LIMIT_CACHE_MAX = 400;

function limitCacheKey(field: string, text: string): string {
  const parts = String(text ?? "").split(/\r?\n/);
  parts.pop(); // the line being typed
  return field + "|" + parts.map((p) => p.length).join(",");
}

/**
 * How long this field may be: `limit` is where the photo leaves the page,
 * `comfortable` is where the photo starts printing smaller than full size.
 */
export function fieldLengthLimits(
  field: "observation" | "remarks",
  text: string
): { limit: number; comfortable: number } {
  const key = limitCacheKey(field, text);
  const hit = limitCache.get(key);
  if (hit) return hit;
  const largestPassing = (want: "fits" | "good"): number => {
    if (!cellPasses(field, atLength(text, 0), want)) return 0;
    let lo = 0;
    let hi = FIT_SEARCH_MAX;
    if (cellPasses(field, atLength(text, hi), want)) return hi;
    // lo always passes, hi always fails; close the gap.
    while (hi - lo > 1) {
      const mid = Math.floor((lo + hi) / 2);
      if (cellPasses(field, atLength(text, mid), want)) lo = mid;
      else hi = mid;
    }
    return lo;
  };
  const limit = largestPassing("fits");
  const answer = { limit, comfortable: Math.min(limit, largestPassing("good")) };
  // A plain cap: a form holds a handful of shapes, and an app left open all
  // day must not grow a map of every line the surveyor has ever typed.
  if (limitCache.size >= LIMIT_CACHE_MAX) limitCache.clear();
  limitCache.set(key, answer);
  return answer;
}

/**
 * Hold a cell to its limit as it is typed: the text that may be kept, and how
 * many characters were refused.
 *
 * Two rules decide everything here:
 *
 *  1. What is already written is NEVER shortened. An imported point can
 *     arrive longer than the limit, and silently eating a surveyor's words
 *     would be far worse than a photo printed on the next page. Such a point
 *     simply accepts nothing more until it is shortened by hand.
 *  2. Deleting is always allowed, so there is no way to get stuck.
 *
 * A pasted block that does not fit is trimmed to what does - keeping the
 * front of it, where the sense usually is - instead of being thrown away.
 *
 * `overhead` is text the report prints in this cell on top of what was
 * typed: the category sentence above an Observation. It takes room on the
 * page, so it is held back from the allowance.
 */
export function capCellText(
  field: "observation" | "remarks",
  prev: string,
  next: string,
  overhead = 0
): { text: string; blocked: number } {
  const p = String(prev ?? "");
  const n = String(next ?? "");
  const spare = Math.max(0, Math.floor(overhead) || 0);

  // Shorter than before - a deletion, or a selection replaced by less text.
  if (n.length <= p.length) return { text: n, blocked: 0 };

  // How long this exact text is allowed to be. Measured on the candidate
  // itself, so a new line break - which starts a new printed line and so
  // lowers the ceiling - is judged by the ceiling it creates.
  const allowanceFor = (candidate: string) =>
    Math.max(0, fieldLengthLimits(field, candidate).limit - spare);

  if (n.length <= allowanceFor(n)) return { text: n, blocked: 0 };

  // Over the limit. Work out what this edit keeps and what it adds, by
  // matching the two ends - so a paste in the middle trims the paste and not
  // the words around it, and replacing a selection replaces it.
  let head = 0;
  while (head < p.length && head < n.length && p[head] === n[head]) head++;
  let tail = 0;
  while (
    tail < p.length - head &&
    tail < n.length - head &&
    p[p.length - 1 - tail] === n[n.length - 1 - tail]
  ) tail++;
  const added = n.slice(head, n.length - tail);
  // What survives the edit on its own. Whatever the edit itself deletes is
  // the surveyor's own doing and is always allowed; it is only the ADDITION
  // that the limit holds back.
  const kept = p.slice(0, head) + p.slice(p.length - tail);
  const refused = (text: string) => ({ text, blocked: n.length - text.length });

  // Fit as much of the addition as the limit allows. Taking characters away
  // can itself raise the allowance - fewer lines - so this settles rather
  // than trusting the first answer.
  let room = Math.max(0, allowanceFor(kept) - kept.length);
  for (let tries = 0; tries < 4 && room > 0; tries++) {
    const candidate = p.slice(0, head) + added.slice(0, room) + p.slice(p.length - tail);
    const allowance = allowanceFor(candidate);
    if (candidate.length <= allowance) return refused(candidate);
    room = Math.max(0, room - Math.max(1, candidate.length - allowance));
  }
  // A full box with no room even for part of the addition: the edit is
  // refused whole and the wording is left exactly as it was. Keeping `kept`
  // here instead would quietly apply the deletion half of a replacement -
  // typing over a word in a full box would leave the word half-eaten.
  return refused(p);
}

/**
 * How close to the limit counts as "nearly full" and is worth a warning.
 *
 * The meter used to turn amber the moment the photo stopped printing at
 * FULL size - 253 characters in Remarks, against a limit of 899. Nothing
 * was wrong at that point: the photo simply prints a little smaller, which
 * is true of most points. All it did was make an ordinary remark look like
 * a mistake. A warning now means what it says - the box is nearly full -
 * and the photo's real size is reported in plain words at every length.
 */
export const NEAR_LIMIT_FRACTION = 0.85;

export type FieldTypingFit = {
  field: "observation" | "remarks";
  /** Characters typed so far. */
  chars: number;
  /** Past this the photo is moved to a page of its own. */
  limit: number;
  /** Past this the photo still fits, but prints smaller than full size. */
  comfortable: number;
  /** The length at which the box is called nearly full. */
  near: number;
  /** How far past the limit it is now; 0 while it is within it. */
  over: number;
  /** "ok" room to spare | "tight" nearly full | "spills" over the limit. */
  level: "ok" | "tight" | "spills";
};

/**
 * What to tell someone WHILE they type: how long each field is, how long it
 * may be, and what the photo will do about it. Pure arithmetic on the text,
 * so it can run on every keystroke.
 */
export function measureTypingFit(p: PointTextInput): {
  observation: FieldTypingFit;
  remarks: FieldTypingFit;
  /** The whole point, measured together, as the export measures it. */
  level: "ok" | "tight" | "spills";
  photoHeightIn: number;
  roomLeftIn: number;
  longest: PointTextFit["longest"];
} {
  const one = (field: "observation" | "remarks", text: string): FieldTypingFit => {
    const chars = String(text ?? "").length;
    const { limit, comfortable } = fieldLengthLimits(field, String(text ?? ""));
    const near = Math.round(limit * NEAR_LIMIT_FRACTION);
    return {
      field,
      chars,
      limit,
      comfortable,
      near,
      over: Math.max(0, chars - limit),
      // Judged against the LIMIT, not against the point where the photo
      // starts shrinking: a shrinking photo is normal and is said in words,
      // while a warning colour is kept for a box that is about to overflow.
      level: chars > limit ? "spills" : chars >= near ? "tight" : "ok",
    };
  };
  const { roomLeftIn, longest } = measurePointRoom(p);
  const { photoHeightIn, spills } = predictPhotoHeight(roomLeftIn);
  return {
    observation: one("observation", String(p.observation ?? "")),
    remarks: one("remarks", String(p.remarks ?? "")),
    level: spills ? "spills" : photoHeightIn >= PHOTO_FIT_GOOD_H_IN ? "ok" : "tight",
    photoHeightIn,
    roomLeftIn,
    longest,
  };
}

export type PointTextInput = {
  /** 1-based position of the point IN THE FILE THAT IS ABOUT TO BE EXPORTED. */
  point: number;
  /** The report's own id, so the warning can open that point for editing. */
  id?: string | null;
  km?: string | null;
  location?: string | null;
  observation?: string | null;
  remarks?: string | null;
};

export type PointTextFit = {
  point: number;
  /** The report's own id - the warning links straight to this point. */
  id: string;
  km: string;
  /** Inches left under the table once the text has shrunk as far as it may. */
  roomLeftIn: number;
  /** The height the photo will actually be printed at, margin included. */
  photoHeightIn: number;
  /** "spills" - the photo goes overleaf; "tight" - it prints but small. */
  level: "spills" | "tight";
  /** Which cell is the long one, so the user knows what to shorten. */
  longest: "observation" | "remarks" | "location";
  observationChars: number;
  remarksChars: number;
};

/**
 * The room left under each point's table, measured the way the export measures
 * it: shrink the body text in 2% steps down to 70%, then see what is left.
 */
export function measurePointRoom(p: PointTextInput): {
  roomLeftIn: number;
  longest: PointTextFit["longest"];
} {
  const obs = String(p.observation ?? "");
  const rem = String(p.remarks ?? "");
  const loc = String(p.location ?? "");
  const bodyRowIn = (scale: number) =>
    Math.max(
      cellHeightIn(obs, OBSERVATION_COL_IN, scale),
      cellHeightIn(rem, REMARKS_COL_IN, scale),
      cellHeightIn(loc, LOCATION_COL_IN, scale)
    );
  const tableIn = (scale: number) => HEADER_ROW_IN + bodyRowIn(scale);

  let scale = 1;
  if (PHOTO_FIT_USABLE_IN - tableIn(1) < PHOTO_FIT_GOOD_H_IN) {
    for (let step = 98; step >= TEXT_SHRINK_FLOOR * 100; step -= 2) {
      scale = Math.max(TEXT_SHRINK_FLOOR, step / 100);
      if (PHOTO_FIT_USABLE_IN - tableIn(scale) >= PHOTO_FIT_GOOD_H_IN) break;
    }
  }
  const heights: Array<[PointTextFit["longest"], number]> = [
    ["observation", cellHeightIn(obs, OBSERVATION_COL_IN, scale)],
    ["remarks", cellHeightIn(rem, REMARKS_COL_IN, scale)],
    ["location", cellHeightIn(loc, LOCATION_COL_IN, scale)],
  ];
  heights.sort((a, b) => b[1] - a[1]);
  return {
    roomLeftIn: PHOTO_FIT_USABLE_IN - tableIn(scale),
    longest: heights[0][0],
  };
}

/**
 * The height the photo will really be printed at, and whether Word will be
 * forced to move it to the next page. Mirrors `photoBudgetFor` and the photo
 * pass in lib/reenaTemplateExport.ts, safety margin included - so the figure
 * shown to the user is the figure that comes out of the printer.
 */
export function predictPhotoHeight(roomLeftIn: number): {
  photoHeightIn: number;
  spills: boolean;
} {
  const budget = Math.max(
    Math.min(roomLeftIn, PHOTO_FIT_MIN_H_IN),
    roomLeftIn - PHOTO_FIT_SAFETY_IN
  );
  if (budget >= STD_PHOTO_H_IN - 0.02) {
    return { photoHeightIn: STD_PHOTO_H_IN, spills: false };
  }
  if (budget >= PHOTO_FIT_MIN_H_IN) {
    return { photoHeightIn: budget, spills: false };
  }
  // Too small to be worth printing: the export leaves the photo at its standard
  // size and Word puts it on a page of its own.
  return { photoHeightIn: STD_PHOTO_H_IN, spills: true };
}

/**
 * Points whose text is long enough to cost their photo its size or its place.
 * Returns nothing for an ordinary report, which is nearly all of them.
 *
 * `points` must be the points that are ACTUALLY going to be exported, in the
 * order they will appear, so the numbers reported match the numbers in the
 * file - exporting a selection renumbers the points.
 */
export function findOverlongPoints(points: PointTextInput[]): PointTextFit[] {
  const out: PointTextFit[] = [];
  for (const p of points) {
    const { roomLeftIn, longest } = measurePointRoom(p);
    const { photoHeightIn, spills } = predictPhotoHeight(roomLeftIn);
    // Judge on the photo that will be PRINTED, not on the raw room: the safety
    // margin means a point can be shrunk without the raw room looking tight.
    if (!spills && photoHeightIn >= PHOTO_FIT_GOOD_H_IN) continue;
    out.push({
      point: p.point,
      id: String(p.id ?? ""),
      km: String(p.km ?? "").trim(),
      roomLeftIn: Math.round(roomLeftIn * 100) / 100,
      photoHeightIn: Math.round(photoHeightIn * 100) / 100,
      level: spills ? "spills" : "tight",
      longest,
      observationChars: String(p.observation ?? "").length,
      remarksChars: String(p.remarks ?? "").length,
    });
  }
  return out;
}
