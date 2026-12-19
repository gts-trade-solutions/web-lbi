// ---------------------------------------------------------------------------
// The one rule for a point's place name.
//
// This used to be worked out in three different places, three different ways,
// so the same point could show three different locations:
//
//   the portal   location, address, resolved_location, location_name
//   the Excel    resolved_location FIRST, then location, address, ...
//   the report   eight columns, skipping non-Latin text, then reverse-geocoding
//
// Two consequences, both reported from the field:
//
//   * Excel trusted the AUTOMATIC name over the one a surveyor had typed, so
//     the moment somebody corrected a location by hand the portal and the
//     spreadsheet disagreed with each other for good.
//   * Every export writes its reverse-geocoded name into resolved_location -
//     the first column the spreadsheet read - so simply exporting a report
//     could change what the next spreadsheet said, with nobody editing a thing.
//
// So: one order, in one file, used by all three. What a person typed wins.
// The automatic geocode is the LAST resort, never an override.
//
// No Node-only APIs here - the points grid in the browser imports it too.
// ---------------------------------------------------------------------------

/**
 * Where a place name can be stored, best first.
 *
 * `resolved_location` is deliberately last: it is the export's cache of a
 * reverse-geocoded name, a guess from a GPS coordinate, and it must never
 * outrank a name a human entered.
 */
export const LOCATION_COLUMNS = [
  "location",
  "address",
  "location_name",
  "location_text",
  "place",
  "landmark",
  "loc_text",
  "resolved_location",
] as const;

/**
 * True when a place name is written in a non-Latin Indian script, e.g.
 * Devanagari "गोसाईगंज". Imported reports sometimes carry the place name in the
 * local script; the report prints an English name instead, so the portal and
 * the spreadsheet have to agree and skip it too - otherwise the screen shows
 * one name and the document another.
 */
export function hasNonLatinScript(s: string | null | undefined): boolean {
  return /[ऀ-෿]/.test(String(s || ""));
}

type LocationRow = Record<string, unknown>;

/**
 * The place name stored for this point, by the rule above. "" when the point
 * has none - the Word export then works one out from the GPS coordinate and
 * saves it, after which every screen shows that same name.
 */
export function pickStoredLocation(row: LocationRow | null | undefined): string {
  if (!row) return "";
  for (const col of LOCATION_COLUMNS) {
    const raw = (row as LocationRow)[col];
    if (raw === null || typeof raw === "undefined") continue;
    const s = String(raw).trim();
    if (!s) continue;
    if (hasNonLatinScript(s)) continue;
    return s;
  }
  return "";
}

/**
 * Which column the name came from - for explaining a value to a user, and for
 * telling a typed name apart from an automatic one.
 */
export function locationSourceColumn(
  row: LocationRow | null | undefined
): (typeof LOCATION_COLUMNS)[number] | null {
  if (!row) return null;
  for (const col of LOCATION_COLUMNS) {
    const raw = (row as LocationRow)[col];
    if (raw === null || typeof raw === "undefined") continue;
    const s = String(raw).trim();
    if (!s || hasNonLatinScript(s)) continue;
    return col;
  }
  return null;
}

/** True when the only name this point has is the automatic reverse-geocode. */
export function isAutomaticLocation(row: LocationRow | null | undefined): boolean {
  return locationSourceColumn(row) === "resolved_location";
}
