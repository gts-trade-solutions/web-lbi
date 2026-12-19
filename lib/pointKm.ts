// ---------------------------------------------------------------------------
// The one rule for a point's KM (chainage).
//
// Like the place name, this was decided in three places in three ways:
//
//   the portal   the point's own kms/km, else the running distance, shown "~"
//   the report   the point's own kms/km, else the running distance
//   the Excel    ALWAYS the running distance - the stored KM was ignored
//
// So a chainage a surveyor had typed in, or one that combining two projects
// had renumbered, printed correctly in the report and on screen but was
// silently replaced in the spreadsheet by a distance measured off the GPS
// trail. On a route that doubles back, or where points are missing, the two
// are far apart.
//
// One rule now: the KM stored on the point wins. The running distance along
// the route is only a fallback, for points that never had a KM of their own.
//
// No Node-only APIs - the points grid in the browser imports this too.
// ---------------------------------------------------------------------------

type KmRow = Record<string, unknown>;

/**
 * The KM stored on this point, or NaN when it has none.
 *
 * Either column may hold it depending on where the point came from: `kms` is
 * written by the mobile capture and the KM upload, `km` by older imports.
 */
export function ownKm(row: KmRow | null | undefined): number {
  if (!row) return NaN;
  for (const col of ["kms", "km"]) {
    const raw = row[col];
    if (raw === null || typeof raw === "undefined") continue;
    const s = String(raw).trim();
    if (s === "") continue;
    const n = Number(s);
    if (Number.isFinite(n)) return n;
  }
  return NaN;
}

/** True when this point carries a KM of its own (rather than a measured one). */
export function hasOwnKm(row: KmRow | null | undefined): boolean {
  return Number.isFinite(ownKm(row));
}

/**
 * The KM to show for this point: its own if it has one, otherwise the running
 * distance along the route. NaN when neither is known.
 */
export function resolveKm(
  row: KmRow | null | undefined,
  cumulativeKm: number | null | undefined
): number {
  const own = ownKm(row);
  if (Number.isFinite(own)) return own;
  // Number(null) is 0 and Number("") is 0, so an unknown distance would have
  // become a chainage of 0.00 - a real-looking value in the spreadsheet for a
  // point whose KM nobody knows. Rule those out before converting.
  if (cumulativeKm === null || typeof cumulativeKm === "undefined") return NaN;
  const c = Number(cumulativeKm);
  return Number.isFinite(c) ? Math.round(c * 100) / 100 : NaN;
}

/**
 * Chainage is only meaningful to the metre, and adding distances in floating
 * point gives values like 0.41000000000000003 (0.19 + 0.22). Two decimals
 * everywhere, so the screen, the spreadsheet and the document read alike.
 */
export function formatKm(n: number): string {
  return Number.isFinite(n) ? (Math.round(n * 100) / 100).toFixed(2) : "";
}

/** Great-circle distance in kilometres. */
export function haversineKm(
  lat1: number,
  lon1: number,
  lat2: number,
  lon2: number
): number {
  const R = 6371;
  const toRad = (d: number) => (d * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a =
    Math.sin(dLat / 2) ** 2 +
    Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLon / 2) ** 2;
  return 2 * R * Math.asin(Math.min(1, Math.sqrt(a)));
}
