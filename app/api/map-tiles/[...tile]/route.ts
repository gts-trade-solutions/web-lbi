/**
 * Map tiles, fetched by this server and passed through to the browser.
 *
 * The route map used to point MapLibre straight at server.arcgisonline.com,
 * which only works if every computer running the survey app can reach that
 * host itself. On a network where it cannot - a firewall, or machines with
 * no general internet access - BOTH basemaps came up blank: a dark panel
 * with the pins floating on it and nothing on screen to say why.
 *
 * Going through this app's own origin means the browser only ever talks to
 * the server it already loaded the page from. No user data is involved, and
 * no sign-in is required, because a shared report link shows the same map
 * to someone without an account.
 *
 * Every failure is handled PER TILE: if this server cannot fetch one, the
 * request is redirected to Esri so a browser that can reach it still gets
 * its tile. An earlier version decided once per page, with a single probe
 * request, and pinned the whole session to whichever answer that one
 * request gave - so one slow reply (a cold server, a busy moment) left the
 * map blank until it was reloaded. That is what made the imagery come and
 * go.
 */

import crypto from "crypto";
import sharp from "sharp";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

/**
 * Esri's "Map data not yet available" tile.
 *
 * Where its imagery does not reach the zoom being asked for - which over
 * rural India is most of the route at close range - Esri does not fail.
 * It answers 200 with a grey panel carrying that sentence, so nothing in
 * the chain treats it as missing and the map fills with grey squares.
 *
 * It is one fixed image: sixteen of them, fetched at far-apart places,
 * came back byte for byte identical, and the streets basemap uses the
 * same one. Checking the length first means the digest is only computed
 * for the handful of tiles that are the right size to be it.
 */
const NO_DATA_BYTES = 2521;
const NO_DATA_SHA1 = "1660d86a87f57ef0ff580822e0e62f0feb48deee";

function isNoData(tile: Tile): boolean {
  if (tile.body.byteLength !== NO_DATA_BYTES) return false;
  return (
    crypto.createHash("sha1").update(Buffer.from(tile.body)).digest("hex") ===
    NO_DATA_SHA1
  );
}

/** How many zoom levels to climb looking for imagery that does exist. */
const MAX_ZOOM_OUT = 5;

/**
 * Cut the quarter of `parent` that this tile sits in and blow it back up to
 * full tile size.
 *
 * The result is the same picture a map library shows when it stretches a
 * lower zoom level over a missing one - softer, but actual ground instead
 * of a grey panel saying there is nothing here.
 */
async function upscaleQuadrant(parent: Tile, rightHalf: number, bottomHalf: number): Promise<Tile> {
  const buf = Buffer.from(parent.body);
  const meta = await sharp(buf).metadata();
  const size = meta.width || 256;
  const half = Math.floor(size / 2);
  // The labels layer is a see-through PNG laid over the imagery. Writing
  // it back as JPEG would fill its transparent parts in and hide the map
  // underneath, so the format it arrived in is kept.
  const png = (parent.type || "").includes("png");
  const cut = sharp(buf)
    .extract({ left: rightHalf * half, top: bottomHalf * half, width: half, height: half })
    .resize(size, size);
  const body = png ? await cut.png().toBuffer() : await cut.jpeg({ quality: 82 }).toBuffer();
  return {
    body: body.buffer.slice(body.byteOffset, body.byteOffset + body.byteLength) as ArrayBuffer,
    type: png ? "image/png" : "image/jpeg",
  };
}

/**
 * A fixed list. The name is looked UP here, never interpolated into a url,
 * so this cannot be pointed at any other host.
 */
const SERVICES: Record<string, string> = {
  imagery:
    "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile",
  labels:
    "https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile",
  streets:
    "https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile",
};

const MAX_ZOOM = 19;
const UPSTREAM_TIMEOUT_MS = 8000;

// ---- Tile cache ---------------------------------------------------------
//
// One map view asks for ~35 tiles, and a survey is looked at over and over
// along the same route, so without this every pan re-fetched imagery that
// had just been fetched. Caching makes the second look instant and keeps
// this server from leaning on Esri harder than it needs to. In memory
// only: a pm2 restart starts it empty, which is fine.

type Tile = { body: ArrayBuffer; type: string };

const CACHE = new Map<string, Tile>();
const MAX_CACHE_BYTES = 48 * 1024 * 1024;
let cacheBytes = 0;

function cacheGet(key: string): Tile | undefined {
  const hit = CACHE.get(key);
  if (!hit) return undefined;
  // Re-insert so the least recently USED is the one evicted, not the
  // oldest fetched - a route being worked on stays warm.
  CACHE.delete(key);
  CACHE.set(key, hit);
  return hit;
}

function cachePut(key: string, tile: Tile): void {
  if (CACHE.has(key)) return;
  CACHE.set(key, tile);
  cacheBytes += tile.body.byteLength;
  while (cacheBytes > MAX_CACHE_BYTES) {
    const oldest = CACHE.keys().next();
    if (oldest.done) break;
    const victim = CACHE.get(oldest.value);
    CACHE.delete(oldest.value);
    if (victim) cacheBytes -= victim.body.byteLength;
  }
}

/**
 * Requests already in flight, so thirty-five browsers asking for the same
 * tile at the same moment make ONE request upstream.
 */
const INFLIGHT = new Map<string, Promise<Tile | null>>();

// ---- Circuit breaker ----------------------------------------------------
//
// If this server has no outbound internet, every tile would otherwise wait
// the full timeout before failing - a map that takes minutes to give up.
// After a run of failures the fetch is skipped entirely and the browser is
// sent to Esri at once, with one attempt allowed through now and then to
// find out when the connection is back.

// Counted PER TILE SET. A shared counter meant a run of failures on one
// of them sent the other two straight to Esri as well, even though their
// host was answering perfectly - and on the network this whole route
// exists for, being sent to Esri means a blank tile.
//
// The threshold is deliberately high. Each failure has already survived a
// retry, so eight in a row is a server that cannot reach the internet, not
// a busy minute at Esri - and tripping this when the connection is in fact
// fine is the more harmful mistake of the two.
const BREAK_AFTER = 8;
const BREAK_FOR_MS = 60_000;
const failures = new Map<string, { count: number; openedAt: number }>();

function breakerFor(kind: string) {
  let b = failures.get(kind);
  if (!b) {
    b = { count: 0, openedAt: 0 };
    failures.set(kind, b);
  }
  return b;
}

function breakerIsOpen(kind: string): boolean {
  const b = breakerFor(kind);
  if (b.count < BREAK_AFTER) return false;
  if (Date.now() - b.openedAt > BREAK_FOR_MS) {
    // Let one request through to test the water.
    b.count = BREAK_AFTER - 1;
    return false;
  }
  return true;
}

function noteFailure(kind: string): void {
  const b = breakerFor(kind);
  b.count += 1;
  if (b.count === BREAK_AFTER) {
    b.openedAt = Date.now();
    console.error(
      "[map-tiles] " + kind + ": " + BREAK_AFTER + " upstream failures in a " +
        "row - sending browsers straight to Esri for the next " +
        BREAK_FOR_MS / 1000 + "s"
    );
  }
}

async function fetchOnce(url: string): Promise<Tile | null> {
  const abort = new AbortController();
  const timer = setTimeout(() => abort.abort(), UPSTREAM_TIMEOUT_MS);
  try {
    const res = await fetch(url, { signal: abort.signal, cache: "no-store" });
    if (!res.ok) return null;
    return {
      body: await res.arrayBuffer(),
      type: res.headers.get("content-type") || "image/jpeg",
    };
  } catch {
    return null;
  } finally {
    clearTimeout(timer);
  }
}

/** One upstream fetch per tile, with a single retry for a passing blip. */
function fetchTile(kind: string, key: string, url: string): Promise<Tile | null> {
  const already = INFLIGHT.get(key);
  if (already) return already;
  const job = (async () => {
    let tile = await fetchOnce(url);
    if (!tile) tile = await fetchOnce(url);
    if (tile) {
      breakerFor(kind).count = 0;
      // A "no data" panel is deliberately NOT kept: resolveTile replaces it
      // with real ground from a lower zoom, and that is what gets cached.
      if (!isNoData(tile)) cachePut(key, tile);
    } else {
      noteFailure(kind);
    }
    return tile;
  })().finally(() => {
    INFLIGHT.delete(key);
  });
  INFLIGHT.set(key, job);
  return job;
}

/**
 * Get a tile that actually shows ground.
 *
 * Normally that is just the tile that was asked for. Where Esri answers
 * with its "Map data not yet available" panel, this climbs to the zoom
 * below, takes the quarter of that tile covering the same ground, and
 * enlarges it. The picture is softer than true imagery at this zoom, but
 * it is the road and the fields instead of a grey square - and it is what
 * the surveyor needs to see where a point sits.
 *
 * The enlarged tile is cached under the key that was asked for, so panning
 * back over the same area costs nothing.
 */
async function resolveTile(
  kind: string,
  base: string,
  z: number,
  x: number,
  y: number,
  climbed: number
): Promise<{ tile: Tile; from: string } | null> {
  const key = `${kind}/${z}/${x}/${y}`;
  const hit = cacheGet(key);
  if (hit) return { tile: hit, from: climbed ? "cache-wide" : "cache" };

  const tile = await fetchTile(kind, key, `${base}/${z}/${y}/${x}`);
  if (!tile) return null;
  if (!isNoData(tile)) return { tile, from: climbed ? "upstream-wide" : "upstream" };

  // Nothing here at this zoom. Climb, unless there is nowhere left to go.
  if (z < 1 || climbed >= MAX_ZOOM_OUT) return { tile, from: "no-data" };
  const parent = await resolveTile(kind, base, z - 1, x >> 1, y >> 1, climbed + 1);
  if (!parent || parent.from === "no-data") return { tile, from: "no-data" };

  try {
    const wide = await upscaleQuadrant(parent.tile, x & 1, y & 1);
    cachePut(key, wide);
    return { tile: wide, from: "upscaled" };
  } catch (err) {
    console.error(`[map-tiles] ${key}: could not enlarge the wider tile`, err);
    return { tile, from: "no-data" };
  }
}

/** A tile coordinate: digits only, and within the grid for its zoom. */
function tileNumber(raw: string, max: number): number | null {
  if (!/^[0-9]{1,7}$/.test(raw)) return null;
  const n = Number(raw);
  return Number.isInteger(n) && n >= 0 && n <= max ? n : null;
}

export async function GET(
  _request: Request,
  { params }: { params: { tile?: string[] } }
) {
  const [kind, zRaw, xRaw, yRaw] = params.tile || [];
  const base = kind ? SERVICES[kind] : undefined;
  if (!base) return new Response("Unknown tile set", { status: 404 });

  const z = tileNumber(zRaw || "", MAX_ZOOM);
  if (z === null) return new Response("Bad zoom", { status: 400 });
  const limit = Math.pow(2, z) - 1;
  const x = tileNumber(xRaw || "", limit);
  const y = tileNumber(yRaw || "", limit);
  if (x === null || y === null) return new Response("Bad tile", { status: 400 });

  // ArcGIS orders its path row-then-column, the opposite of the {z}/{x}/{y}
  // every map client speaks, so the swap happens here and the style stays
  // ordinary.
  const url = `${base}/${z}/${y}/${x}`;
  const key = `${kind}/${z}/${x}/${y}`;

  const served = (tile: Tile, from: string) =>
    new Response(tile.body, {
      status: 200,
      headers: {
        "Content-Type": tile.type,
        // A tile at a given z/x/y does not change in any way that matters
        // to a survey, so let the browser keep it too.
        "Cache-Control": "public, max-age=86400",
        "X-Tile-Source": from,
      },
    });

  const cached = cacheGet(key);
  if (cached) return served(cached, "cache");

  // No outbound internet right now: do not make the browser wait for a
  // fetch that is going to time out.
  if (breakerIsOpen(kind)) return redirectToEsri(url);

  const got = await resolveTile(kind, base, z, x, y, 0);
  if (got) return served(got.tile, got.from);

  console.error(`[map-tiles] ${key}: could not fetch, redirecting to Esri`);
  return redirectToEsri(url);
}

/**
 * Hand the tile back to the browser to fetch. Never cached: this is a
 * fallback for a passing failure, not a decision to keep.
 */
function redirectToEsri(url: string): Response {
  return new Response(null, {
    status: 302,
    headers: { Location: url, "Cache-Control": "no-store" },
  });
}
