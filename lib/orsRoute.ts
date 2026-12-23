/* eslint-disable @typescript-eslint/no-explicit-any */
// OpenRouteService (openrouteservice.org) road-following directions — a free,
// OpenStreetMap-based alternative to Google Directions. Used server-side only
// so the API key never reaches the browser.

// The service moved house in November 2026: api.openrouteservice.org was
// retired and now answers 410 Gone to everything, while api.heigit.org
// serves the same thing with the same key. Until this was changed, every
// road-following request failed and quietly became a straight line - which
// is why the GPX track and the imported KM had stopped following the road.
export const ORS_DIRECTIONS_URL =
  "https://api.heigit.org/openrouteservice/v2/directions/driving-car/geojson";

// ORS free plan caps a single directions request at 50 locations.
export const ORS_MAX_COORDS = 50;

export type LatLng = { lat: number; lng: number };

// Our points are [lat, lng]; ORS wants [lng, lat]. Drop anything non-finite.
export function toOrsCoordinates(latlngs: Array<[number, number]>): Array<[number, number]> {
  const out: Array<[number, number]> = [];
  for (const c of latlngs) {
    const lat = Number(c?.[0]);
    const lng = Number(c?.[1]);
    if (Number.isFinite(lat) && Number.isFinite(lng)) out.push([lng, lat]);
  }
  return out;
}

// Pull the road geometry out of an ORS GeoJSON response as [{lat,lng}, ...].
export function orsGeometryToPath(orsJson: any): LatLng[] {
  const coords = orsJson?.features?.[0]?.geometry?.coordinates;
  if (!Array.isArray(coords)) return [];
  const path: LatLng[] = [];
  for (const c of coords) {
    const lng = Number(c?.[0]);
    const lat = Number(c?.[1]);
    if (Number.isFinite(lat) && Number.isFinite(lng)) path.push({ lat, lng });
  }
  return path;
}

export type OrsResult =
  | { ok: true; path: LatLng[] }
  | { ok: false; status: number; detail?: string };

/** Road distance of each leg, in metres - one per pair of stops. */
export type OrsLegsResult =
  | { ok: true; legMeters: number[] }
  | { ok: false; status: number; detail?: string };

type OrsJsonResult =
  | { ok: true; data: any }
  | { ok: false; status: number; detail?: string };

/**
 * One directions request. Both the road line and the per-leg distances come
 * out of the same answer, so the two can never disagree about the route.
 */
async function postOrs(
  latlngs: Array<[number, number]>,
  apiKey: string
): Promise<OrsJsonResult> {
  const coordinates = toOrsCoordinates(latlngs);
  if (coordinates.length < 2) return { ok: false, status: 400, detail: "need >= 2 coordinates" };
  if (coordinates.length > ORS_MAX_COORDS) {
    return { ok: false, status: 400, detail: `at most ${ORS_MAX_COORDS} coordinates per request` };
  }

  let res: Response;
  try {
    res = await fetch(ORS_DIRECTIONS_URL, {
      method: "POST",
      headers: { Authorization: apiKey, "Content-Type": "application/json" },
      // "recommended" favours the main road / highway (like Google's default);
      // it never picks the smaller-road "shortest" path.
      body: JSON.stringify({ coordinates, preference: "recommended" }),
    });
  } catch (e: any) {
    return { ok: false, status: 502, detail: e?.message || "request failed" };
  }

  const data = await res.json().catch(() => null);
  if (!res.ok) {
    const detail =
      data?.error?.message ||
      (typeof data?.error === "string" ? data.error : "") ||
      `HTTP ${res.status}`;
    return { ok: false, status: res.status, detail };
  }
  return { ok: true, data };
}

/**
 * The road distance of every leg, in metres, in order. ORS answers a
 * multi-stop request with one "segment" per pair of stops, so a whole route
 * costs one request rather than one per point.
 */
export function orsSegmentMeters(orsJson: any): number[] {
  const segs = orsJson?.features?.[0]?.properties?.segments;
  if (!Array.isArray(segs)) return [];
  return segs.map((seg: any) => {
    const n = Number(seg?.distance);
    return Number.isFinite(n) && n >= 0 ? n : NaN;
  });
}

// Fetch the road path for a set of [lat,lng] stops from ORS. Returns a
// discriminated result so the caller can react to config/quota errors.
export async function fetchOrsPath(
  latlngs: Array<[number, number]>,
  apiKey: string
): Promise<OrsResult> {
  const r = await postOrs(latlngs, apiKey);
  if (!r.ok) return r;
  return { ok: true, path: orsGeometryToPath(r.data) };
}

/**
 * The road distance of each leg between the given stops, in metres.
 * One request for the whole run of stops, up to ORS_MAX_COORDS of them.
 */
export async function fetchOrsLegMeters(
  latlngs: Array<[number, number]>,
  apiKey: string
): Promise<OrsLegsResult> {
  const r = await postOrs(latlngs, apiKey);
  if (!r.ok) return r;
  const legMeters = orsSegmentMeters(r.data);
  // One distance per leg, or the answer does not describe the route we asked
  // about and must not be trusted to line up with the points.
  const wanted = toOrsCoordinates(latlngs).length - 1;
  if (legMeters.length !== wanted || legMeters.some((m) => !Number.isFinite(m))) {
    return { ok: false, status: 502, detail: `expected ${wanted} leg distances, got ${legMeters.length}` };
  }
  return { ok: true, legMeters };
}
