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
 * The client falls back to the direct Esri urls if this route cannot serve
 * a tile (see pickTileMode in lib/routeMapLibre.ts), so a server without
 * outbound internet is no worse off than before.
 */

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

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

  const abort = new AbortController();
  const timer = setTimeout(() => abort.abort(), 15000);
  try {
    const upstream = await fetch(url, { signal: abort.signal, cache: "no-store" });
    if (!upstream.ok) {
      console.error(
        `[map-tiles] ${kind} ${z}/${x}/${y}: upstream ${upstream.status}`
      );
      return new Response("Tile unavailable", { status: 502 });
    }
    const body = await upstream.arrayBuffer();
    return new Response(body, {
      status: 200,
      headers: {
        "Content-Type": upstream.headers.get("content-type") || "image/jpeg",
        // A tile at a given z/x/y does not change in any way that matters
        // to a survey, so let the browser keep it.
        "Cache-Control": "public, max-age=86400",
      },
    });
  } catch (err) {
    console.error(`[map-tiles] ${kind} ${z}/${x}/${y} failed:`, err);
    return new Response("Tile fetch failed", { status: 502 });
  } finally {
    clearTimeout(timer);
  }
}
