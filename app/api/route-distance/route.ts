/* eslint-disable @typescript-eslint/no-explicit-any */
// Road distance between survey points, measured along the road rather than
// straight across country.
//
// Why this exists: the bulk grid used to ask a free public demo server for one
// leg at a time - one request per point, 300 of them in a burst for a long
// route - and whenever that server refused, the leg silently became a straight
// line. One KM column then held road distances for some legs and crow-flies
// distances for others, with nothing to tell them apart, and the total read
// short against Google.
//
// Now the whole route is asked for at once, through this project's own
// OpenRouteService key (the same one that draws the road line in the GPX),
// which the browser never sees. ORS answers a multi-stop request with one
// "segment" per pair of stops, so a 300-point route costs about seven
// requests instead of three hundred. Any leg that genuinely cannot be routed
// comes back MARKED as a straight line, so the person importing is told
// rather than left to find out from the report.
import { requireAuth } from "../../../lib/auth";
import { ORS_MAX_COORDS, fetchOrsLegMeters } from "../../../lib/orsRoute";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";
// A long route takes several requests to the directions service.
export const maxDuration = 120;

/** Most points we will measure in one call - a very long route is split by the caller. */
const MAX_POINTS = 1000;

/** Most directions requests one call may make, so a bad route cannot run away. */
const MAX_REQUESTS = 60;

/** Great-circle distance in kilometres - the fallback, and only when marked. */
function haversineKm(aLat: number, aLon: number, bLat: number, bLon: number): number {
  const R = 6371;
  const toRad = (d: number) => (d * Math.PI) / 180;
  const dLat = toRad(bLat - aLat);
  const dLon = toRad(bLon - aLon);
  const x =
    Math.sin(dLat / 2) ** 2 +
    Math.cos(toRad(aLat)) * Math.cos(toRad(bLat)) * Math.sin(dLon / 2) ** 2;
  return R * 2 * Math.atan2(Math.sqrt(x), Math.sqrt(1 - x));
}

type Pt = [number, number];

export async function POST(request: Request) {
  try {
    requireAuth(request);
  } catch {
    return Response.json({ error: "Unauthorized" }, { status: 401 });
  }

  const body = await request.json().catch(() => ({} as any));
  const raw = Array.isArray(body?.coordinates) ? body.coordinates : [];
  if (raw.length > MAX_POINTS) {
    return Response.json(
      { error: `at most ${MAX_POINTS} points in one request`, code: "TOO_MANY" },
      { status: 400 }
    );
  }

  // A point without usable GPS contributes no distance, but it still has to
  // keep its place in the list so each leg lines up with the right pair.
  const points: Array<Pt | null> = raw.map((c: any) => {
    const lat = Number(c?.[0]);
    const lon = Number(c?.[1]);
    return Number.isFinite(lat) && Number.isFinite(lon) ? ([lat, lon] as Pt) : null;
  });
  if (points.length < 2) {
    return Response.json({ error: "need >= 2 points" }, { status: 400 });
  }

  const key = process.env.ORS_API_KEY;

  // One answer per leg: how long it is, whether the road was really
  // measured, and whether there were two GPS points to measure between in
  // the first place. A leg with a point missing its GPS is nothing to warn
  // about - there is simply nothing there to measure.
  const legs: Array<{ km: number; routed: boolean; hasGps: boolean }> = [];
  for (let i = 1; i < points.length; i += 1) {
    const a = points[i - 1];
    const b = points[i];
    legs.push({
      km: a && b ? haversineKm(a[0], a[1], b[0], b[1]) : 0,
      routed: false,
      hasGps: !!(a && b),
    });
  }

  if (!key) {
    // Nothing is pretended: every leg is reported as a straight line.
    console.warn("[api/route-distance] ORS_API_KEY not set - straight-line distances only");
    return respond(legs, "UNCONFIGURED", "No directions key is set on the server.");
  }

  let requests = 0;
  let lastError = "";

  /**
   * Road distances for one unbroken run of points, written into `legs` at
   * `offset`. A run that will not route is halved and tried again, so one
   * awkward point costs its own leg rather than the whole chunk.
   */
  const measure = async (run: Pt[], offset: number): Promise<void> => {
    if (run.length < 2) return;
    if (requests >= MAX_REQUESTS) return;
    requests += 1;
    const r = await fetchOrsLegMeters(run, key);
    if (r.ok) {
      for (let i = 0; i < r.legMeters.length; i += 1) {
        legs[offset + i] = { km: r.legMeters[i] / 1000, routed: true, hasGps: true };
      }
      return;
    }
    lastError = r.detail || `HTTP ${r.status}`;
    // A single leg that will not route stays the straight line it already is.
    if (run.length === 2) return;
    const mid = Math.floor(run.length / 2);
    await measure(run.slice(0, mid + 1), offset);
    await measure(run.slice(mid), offset + mid);
  };

  // Walk the points, measuring each unbroken run of GPS points. ORS takes at
  // most ORS_MAX_COORDS stops at a time, and consecutive chunks share a point
  // so no leg is missed between them.
  let runStart = 0;
  const flush = async (endExclusive: number) => {
    const run = points.slice(runStart, endExclusive).filter(Boolean) as Pt[];
    if (run.length < 2) return;
    const step = Math.max(1, ORS_MAX_COORDS - 1);
    for (let i = 0; i < run.length - 1; i += step) {
      const chunk = run.slice(i, i + ORS_MAX_COORDS);
      if (chunk.length < 2) break;
      await measure(chunk, runStart + i);
    }
  };
  for (let i = 0; i < points.length; i += 1) {
    if (points[i] === null) {
      await flush(i);
      runStart = i + 1;
    }
  }
  await flush(points.length);

  const straight = legs.filter((l) => l.hasGps && !l.routed).length;
  if (straight > 0) {
    console.warn("[api/route-distance] legs that could not be routed:", {
      straight,
      total: legs.length,
      requests,
      lastError,
    });
  }
  return respond(
    legs,
    straight === 0 ? "OK" : "PARTIAL",
    straight === 0 ? "" : lastError || "Some legs could not be routed."
  );
}

function respond(
  legs: Array<{ km: number; routed: boolean; hasGps: boolean }>,
  code: string,
  detail: string
) {
  const measurable = legs.filter((l) => l.hasGps);
  const routedLegs = measurable.filter((l) => l.routed).length;
  return Response.json({
    legs,
    totalKm: legs.reduce((n, l) => n + l.km, 0),
    // Only the legs that HAD two GPS points are counted either way, so the
    // warning on screen never blames a missing coordinate on the router.
    measurableLegs: measurable.length,
    routedLegs,
    straightLegs: measurable.length - routedLegs,
    provider: "OpenRouteService",
    code,
    detail,
  });
}
