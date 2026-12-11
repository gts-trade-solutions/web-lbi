// Cut a neighbouring photo's edge off an observation photo.
//
// Some photos arrive already damaged: they were cut out of a screenshot of a
// page that had two pictures side by side, and the cut was a few pixels too
// wide, so a thin slice of the NEXT picture came with them. In a report that
// slice prints as a stray line down the edge of the photo, which is what the
// client kept reporting as "the image is cut".
//
// A real example, measured out of a delivered PDF (Nagpur to Lakhnadon):
//
//        col 0 .......... 1037 | 1038-1042 | 1043 ....... 1059
//        white frame + the photo |  white   |  a DIFFERENT road
//                                 gutter      (the foreign strip)
//
// The giveaway is the gutter: a line of near-white running the full height of
// the picture, close to an edge, with real picture content on BOTH sides of
// it. Photographs do not contain those. Screenshots of a page of photos do.
//
// This finds that pattern and reports the rectangle worth keeping. It does
// NOT re-encode anything: the caller applies the rectangle inside its own
// sharp pipeline, so the photo loses no quality and keeps its colour profile.
//
// Every threshold below leans the same way: when the picture is at all
// ambiguous, change nothing. A photo that keeps a stray line is a much
// smaller failure than a photo with its real content shaved off.

/** A rectangle to keep, in pixels, as sharp's extract() wants it. */
export interface TrimBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** A pixel at least this bright on every channel counts as white. */
const WHITE_LEVEL = 235;
/** A line this white from end to end is a gutter, not picture content. */
const WHITE_SHARE = 0.97;
/** Only look this far in from each edge. A gutter in the middle is a subject. */
const EDGE_BAND = 0.15;
/** Never cut away more than this much of one side. */
const MAX_STRIP = 0.1;
/** A white run wider than this is open sky or a wall, not a gutter. */
const MAX_GUTTER = 0.035;
/** Below these the "gutter" is just noise or a compression artefact. */
const MIN_GUTTER_PX = 2;
const MIN_STRIP_PX = 2;
/** Icons and thumbnails are left alone. */
const MIN_SIDE_PX = 300;
/** Refuse any trim that would keep less than this much of the picture. */
const MIN_KEPT = 0.6;
/**
 * A strip whiter than this is not a neighbouring picture -- it is more of
 * the photo's own white border, or a blown-out sky. This is the rule that
 * separates the two: a real foreign strip is PICTURE. Measured on a
 * delivered report, the four damaged photos' strips were 96-100% picture,
 * while a hazy-sky photo that tripped every other test was 99% white.
 */
const MAX_STRIP_WHITE = 0.5;
/** Cap the work per line so a huge photo costs no more than a small one. */
const MAX_SAMPLES = 400;

/**
 * For every column (or row), what share of its pixels are near-white?
 *
 * Rows are sampled rather than all read: 400 samples decide a 0.97 threshold
 * far more tightly than it needs, and it keeps the cost flat as photos grow.
 */
function whiteShareByLine(
  data: Uint8Array | Buffer,
  width: number,
  height: number,
  channels: number,
  axis: "column" | "row"
): Float64Array {
  const lines = axis === "column" ? width : height;
  const across = axis === "column" ? height : width;
  const step = Math.max(1, Math.floor(across / MAX_SAMPLES));
  let samples = 0;
  for (let k = 0; k < across; k += step) samples += 1;
  const share = new Float64Array(lines);
  if (!samples) return share;

  for (let i = 0; i < lines; i += 1) {
    let white = 0;
    for (let k = 0; k < across; k += step) {
      const x = axis === "column" ? i : k;
      const y = axis === "column" ? k : i;
      const o = (y * width + x) * channels;
      if (data[o] >= WHITE_LEVEL && data[o + 1] >= WHITE_LEVEL && data[o + 2] >= WHITE_LEVEL) {
        white += 1;
      }
    }
    share[i] = white / samples;
  }
  return share;
}

/**
 * Which part of one axis to keep, as [lo, hi).
 *
 * Walks every run of white lines. A run counts as a gutter only when it has
 * real picture on BOTH sides -- a white border round the outside of the photo
 * touches an edge and so is never treated as one, which is deliberate: the
 * frame is harmless and cutting it risks eating a pale sky.
 *
 * When several gutters qualify on the same side, the one NEAREST the edge
 * wins, because that is the one that removes the least.
 */
export function keptRange(share: Float64Array): { lo: number; hi: number } {
  const n = share.length;
  if (n < MIN_SIDE_PX) return { lo: 0, hi: n };

  const isWhite = (i: number) => share[i] > WHITE_SHARE;
  const band = Math.floor(n * EDGE_BAND);
  const maxGutter = Math.max(MIN_GUTTER_PX, Math.floor(n * MAX_GUTTER));
  const maxStrip = Math.floor(n * MAX_STRIP);

  const headCuts: number[] = []; // keep FROM this index
  const tailCuts: number[] = []; // keep UP TO this index, exclusive

  /** Is this band a neighbouring picture, or just more white? */
  const mostlyPicture = (from: number, to: number) => {
    if (to < from) return false;
    let white = 0;
    for (let k = from; k <= to; k += 1) white += share[k];
    return white / (to - from + 1) <= MAX_STRIP_WHITE;
  };

  let i = 0;
  while (i < n) {
    if (!isWhite(i)) {
      i += 1;
      continue;
    }
    let e = i;
    while (e + 1 < n && isWhite(e + 1)) e += 1;

    const pictureBefore = i > 0 && !isWhite(i - 1);
    const pictureAfter = e < n - 1 && !isWhite(e + 1);
    const gutter = e - i + 1;

    if (pictureBefore && pictureAfter && gutter >= MIN_GUTTER_PX && gutter <= maxGutter) {
      const headStrip = i; // everything before the gutter
      const tailStrip = n - 1 - e; // everything after it
      if (
        e < band &&
        headStrip >= MIN_STRIP_PX &&
        headStrip <= maxStrip &&
        mostlyPicture(0, i - 1)
      ) {
        headCuts.push(e + 1);
      }
      if (
        i >= n - band &&
        tailStrip >= MIN_STRIP_PX &&
        tailStrip <= maxStrip &&
        mostlyPicture(e + 1, n - 1)
      ) {
        tailCuts.push(i);
      }
    }
    i = e + 1;
  }

  let lo = headCuts.length ? Math.min(...headCuts) : 0;
  let hi = tailCuts.length ? Math.max(...tailCuts) : n;
  if (hi - lo < n * MIN_KEPT) {
    lo = 0;
    hi = n;
  }
  return { lo, hi };
}

/**
 * The rectangle worth keeping, or null when the picture is already clean.
 *
 * `data` is raw, un-alpha'd RGB as sharp's .raw() hands it over, already
 * turned upright, so the coordinates match what the reader will see.
 */
export function findTrimBox(
  data: Uint8Array | Buffer,
  width: number,
  height: number,
  channels: number
): TrimBox | null {
  if (!data || width < MIN_SIDE_PX || height < MIN_SIDE_PX || channels < 3) return null;
  if (data.length < width * height * channels) return null;

  const cols = keptRange(whiteShareByLine(data, width, height, channels, "column"));
  const rows = keptRange(whiteShareByLine(data, width, height, channels, "row"));

  const box: TrimBox = {
    left: cols.lo,
    top: rows.lo,
    width: cols.hi - cols.lo,
    height: rows.hi - rows.lo,
  };
  if (box.left === 0 && box.top === 0 && box.width === width && box.height === height) {
    return null;
  }
  return box;
}

/**
 * Decode a photo far enough to look at its edges and report what to keep.
 *
 * Returns null -- meaning "leave this photo exactly as it is" -- for a clean
 * photo, for anything too small to judge, and for any failure at all. The
 * caller must treat null as the normal case.
 */
export async function findPhotoEdgeTrim(
  sharpLib: (input: Buffer) => any,
  input: Buffer,
  label: string
): Promise<TrimBox | null> {
  if (!input || !Buffer.isBuffer(input) || input.length === 0) return null;
  try {
    const { data, info } = await sharpLib(input)
      .rotate() // honour EXIF, so the edges are the ones a reader sees
      .toColourspace("srgb")
      .removeAlpha()
      .raw()
      .toBuffer({ resolveWithObject: true });

    const box = findTrimBox(data, info.width, info.height, info.channels);
    if (box) {
      console.log("[photo edge trim]", {
        photo: label,
        was: `${info.width}x${info.height}`,
        keeping: `${box.width}x${box.height}`,
        cutLeft: box.left,
        cutRight: info.width - (box.left + box.width),
        cutTop: box.top,
        cutBottom: info.height - (box.top + box.height),
        why: "a neighbouring picture's edge was caught in this photo",
      });
    }
    return box;
  } catch (err) {
    console.warn(
      "[photo edge trim] could not inspect photo, leaving it untouched:",
      label,
      (err as Error)?.message
    );
    return null;
  }
}
