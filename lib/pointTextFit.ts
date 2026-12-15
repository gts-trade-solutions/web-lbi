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
