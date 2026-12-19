// ---------------------------------------------------------------------------
// The one rule for a point's GPS coordinate.
//
// The third field that was decided in more than one place. The Word report and
// the Excel sheet each carried their own identical copy of this, and the
// points grid had a shorter version of its own:
//
//   report / Excel   latitude, lat, ne_latitude, ne_lat, loc_lat
//   the portal       latitude ?? loc_lat          (two columns only)
//
// Two faults came out of that:
//
//   * A coordinate stored in `lat`, `ne_latitude` or `ne_lat` - which the NE
//     coordinate upload and some imports write - showed in the report and the
//     spreadsheet but was BLANK on screen.
//   * `??` only falls through for null and undefined, so an EMPTY STRING in
//     `latitude` was read as the number 0 instead of falling back to loc_lat.
//     The point then sat at 0°, in the Atlantic off Africa, on screen and on
//     the map, while the report and the sheet had it in the right place.
//
// No Node-only APIs - the points grid in the browser imports this too.
// ---------------------------------------------------------------------------

type CoordRow = Record<string, unknown>;

/** Where a latitude can be stored, best first. */
export const LAT_COLUMNS = ["latitude", "lat", "ne_latitude", "ne_lat", "loc_lat"] as const;
/** Where a longitude can be stored, best first. */
export const LON_COLUMNS = [
  "longitude",
  "lng",
  "ne_longitude",
  "ne_lng",
  "lon",
  "loc_lon",
] as const;

/**
 * The first candidate that is a real number. Blank strings and whitespace are
 * skipped rather than converted - Number("") is 0, which would put the point
 * on the equator instead of moving on to the next column.
 */
export function firstFiniteCoord(candidates: unknown[]): number | null {
  for (const c of candidates) {
    if (c === null || typeof c === "undefined" || String(c).trim() === "") continue;
    const n = Number(c);
    if (Number.isFinite(n)) return n;
  }
  return null;
}

/** This point's latitude, or null when it has none. */
export function pickLat(row: CoordRow | null | undefined): number | null {
  if (!row) return null;
  return firstFiniteCoord(LAT_COLUMNS.map((c) => row[c]));
}

/** This point's longitude, or null when it has none. */
export function pickLon(row: CoordRow | null | undefined): number | null {
  if (!row) return null;
  return firstFiniteCoord(LON_COLUMNS.map((c) => row[c]));
}

/** True when the point has both halves of a usable coordinate. */
export function hasCoords(row: CoordRow | null | undefined): boolean {
  return pickLat(row) !== null && pickLon(row) !== null;
}
