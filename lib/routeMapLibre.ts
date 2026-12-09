"use client";

/**
 * The route map, on MapLibre GL instead of Google Maps.
 *
 * Google rejected the key on the live host (billing / referrer), and a map
 * that needs a paid, correctly-configured key to show anything at all is a
 * liability for a survey tool. MapLibre is MIT-licensed and the tiles below
 * need NO key, so the page works the moment it is deployed.
 *
 * This is deliberately a thin adapter rather than a rewrite of the page: it
 * exposes the handful of calls the route map actually made on Google
 * (setCenter / setZoom / panTo / panBy / fitBounds, a marker, a popup, a
 * polyline), so the tour animation, the pins and the info window keep their
 * existing logic and only the map underneath changes.
 *
 * Tiles: Esri's World Imagery, with their boundaries-and-places layer on top
 * for the "hybrid" look Google's `mapTypeId: "hybrid"` gave. Both are plain
 * raster tile services, so the style needs no glyph or sprite server either -
 * the direction arrows along the route are drawn into a canvas here and
 * registered with `addImage`.
 */

import type {
  Map as MlMap,
  Marker as MlMarker,
  Popup as MlPopup,
  StyleSpecification,
} from "maplibre-gl";

export type LatLng = { lat: number; lng: number };
export type MapKind = "satellite" | "streets";

type MapLibreModule = typeof import("maplibre-gl");

let mlPromise: Promise<MapLibreModule> | null = null;

/**
 * Load the library once per page, and make sure it can start its worker.
 *
 * MapLibre v6 works out where its worker lives from its own
 * `import.meta.url`. Next/webpack inlines that as the BUILD MACHINE'S FILE
 * PATH ("/C:/Users/.../maplibre-gl.mjs"), which MapLibre then rejects with
 * `if (!/^https?:/.test(t)) return ""`. getWorkerUrl() comes back empty,
 * `new Worker("")` fails, and the worker never starts.
 *
 * Raster tiles and DOM markers do not need the worker, so the imagery and
 * the pins looked perfectly healthy — but GeoJSON is TILED IN THE WORKER,
 * so every GeoJSON source rendered nothing. That is the whole reason the
 * route line never appeared while everything else did.
 *
 * scripts/copy-maplibre-worker.mjs puts the matching worker in public/ on
 * every build; this points MapLibre at it.
 */
export function loadMapLibre(): Promise<MapLibreModule> {
  if (!mlPromise) {
    // The tile probe runs alongside the library download, so it costs no
    // extra wait: both have to finish before a map can be built anyway.
    const tiles = pickTileMode();
    mlPromise = import("maplibre-gl").then(async (m) => {
      const ml = ((m as any).default ?? m) as MapLibreModule;
      try {
        const api = ml as unknown as {
          getWorkerUrl?: () => string;
          setWorkerUrl?: (u: string) => void;
        };
        const current = typeof api.getWorkerUrl === "function" ? api.getWorkerUrl() : "";
        // Only step in when the bundler left it unusable; a build that
        // resolved a real http(s) url is left alone.
        if (!/^https?:/i.test(current || "") && typeof api.setWorkerUrl === "function") {
          const url = new URL(
            "/maplibre-gl-worker.mjs",
            window.location.origin
          ).href;
          api.setWorkerUrl(url);
          console.log("[routemap] worker url set to", url, "(was", JSON.stringify(current) + ")");
        }
      } catch (err) {
        console.warn("[routemap] could not set the worker url:", err);
      }
      await tiles;
      return ml;
    });
  }
  return mlPromise;
}

const ESRI_ATTR =
  'Imagery &copy; <a href="https://www.esri.com/">Esri</a>, Maxar, Earthstar Geographics';
const OSM_ATTR = '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a>';

const ESRI = {
  imagery:
    "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
  labels:
    "https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}",
  streets:
    "https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}",
};

type TileKind = keyof typeof ESRI;

/**
 * Where the basemap tiles come from.
 *
 * "proxy" - through this app's own server (/api/map-tiles). The browser
 *   then only ever talks to the host it loaded the page from, which is what
 *   makes the map work on a network that cannot reach arcgisonline.com.
 *   Both basemaps came up blank there, with no error a user could act on.
 * "direct" - straight to Esri, the old behaviour, used when this server
 *   cannot fetch a tile itself (no outbound internet). Then a browser that
 *   CAN reach Esri still gets its map.
 */
type TileMode = "proxy" | "direct";
let TILE_MODE: TileMode = "proxy";

function tileUrl(kind: TileKind): string {
  if (TILE_MODE === "direct") return ESRI[kind];
  const origin = typeof window !== "undefined" ? window.location.origin : "";
  // {z}/{x}/{y}, the ordinary order - the proxy swaps it for ArcGIS.
  return `${origin}/api/map-tiles/${kind}/{z}/{x}/{y}`;
}

/**
 * Ask the server for one tile before the map is built, and remember which
 * way round worked. One 256-byte request at zoom 0, once per page.
 */
async function pickTileMode(): Promise<void> {
  if (typeof window === "undefined") return;
  try {
    const abort = new AbortController();
    const timer = setTimeout(() => abort.abort(), 8000);
    const res = await fetch(`${window.location.origin}/api/map-tiles/imagery/0/0/0`, {
      signal: abort.signal,
      cache: "no-store",
    });
    clearTimeout(timer);
    TILE_MODE = res.ok ? "proxy" : "direct";
    if (!res.ok) {
      console.warn(
        "[routemap] the server could not fetch a map tile (" +
          res.status +
          ") - using Esri directly, which needs this computer to reach arcgisonline.com"
      );
    }
  } catch (err) {
    TILE_MODE = "direct";
    console.warn("[routemap] map tile proxy unreachable - using Esri directly:", err);
  }
  console.log("[routemap] basemap tiles via", TILE_MODE);
}

/** Which way the tiles are being fetched, for the on-screen diagnostic. */
export function tileMode(): TileMode {
  return TILE_MODE;
}

/** A raster-only style — no glyph or sprite server needed. */
export function styleFor(kind: MapKind): StyleSpecification {
  if (kind === "streets") {
    return {
      version: 8,
      sources: {
        base: {
          type: "raster",
          tiles: [tileUrl("streets")],
          tileSize: 256,
          maxzoom: 19,
          attribution: ESRI_ATTR + ", " + OSM_ATTR,
        },
      },
      layers: [
        { id: "bg", type: "background", paint: { "background-color": "#0f1e2b" } },
        { id: "base", type: "raster", source: "base" },
      ],
    } as StyleSpecification;
  }
  return {
    version: 8,
    sources: {
      imagery: {
        type: "raster",
        tiles: [tileUrl("imagery")],
        tileSize: 256,
        maxzoom: 19,
        attribution: ESRI_ATTR,
      },
      labels: {
        type: "raster",
        tiles: [tileUrl("labels")],
        tileSize: 256,
        maxzoom: 19,
      },
    },
    layers: [
      // A dark backdrop while imagery tiles load, instead of a white flash —
      // the same reason the Google map set backgroundColor.
      { id: "bg", type: "background", paint: { "background-color": "#0f1e2b" } },
      { id: "imagery", type: "raster", source: "imagery" },
      { id: "labels", type: "raster", source: "labels", paint: { "raster-opacity": 0.95 } },
    ],
  } as StyleSpecification;
}

/** Google-shaped bounds, so the page's `bounds.extend(...)` calls still read the same. */
export class Bounds {
  private minLat = Infinity;
  private maxLat = -Infinity;
  private minLng = Infinity;
  private maxLng = -Infinity;

  extend(p: LatLng): this {
    if (!Number.isFinite(p?.lat) || !Number.isFinite(p?.lng)) return this;
    if (p.lat < this.minLat) this.minLat = p.lat;
    if (p.lat > this.maxLat) this.maxLat = p.lat;
    if (p.lng < this.minLng) this.minLng = p.lng;
    if (p.lng > this.maxLng) this.maxLng = p.lng;
    return this;
  }

  isEmpty(): boolean {
    return !Number.isFinite(this.minLat) || !Number.isFinite(this.minLng);
  }

  getCenter(): LatLng {
    if (this.isEmpty()) return { lat: 0, lng: 0 };
    return { lat: (this.minLat + this.maxLat) / 2, lng: (this.minLng + this.maxLng) / 2 };
  }

  toArray(): [[number, number], [number, number]] {
    return [
      [this.minLng, this.minLat],
      [this.maxLng, this.maxLat],
    ];
  }
}

/** A valid, drawable “nothing” for a GeoJSON source. */
const EMPTY_GEOJSON: GeoJSON.FeatureCollection = {
  type: "FeatureCollection",
  features: [],
};

/** Draw the repeating direction arrow once and hand it to the style. */
function addArrowImage(map: MlMap): void {
  if (map.hasImage("route-arrow")) return;
  const S = 24;
  const c = document.createElement("canvas");
  c.width = S;
  c.height = S;
  const ctx = c.getContext("2d");
  if (!ctx) return;
  ctx.clearRect(0, 0, S, S);
  ctx.beginPath();
  ctx.moveTo(S * 0.3, S * 0.18);
  ctx.lineTo(S * 0.78, S * 0.5);
  ctx.lineTo(S * 0.3, S * 0.82);
  ctx.closePath();
  ctx.fillStyle = "#ffffff";
  ctx.fill();
  ctx.lineWidth = 2;
  ctx.strokeStyle = "#0b3d91";
  ctx.stroke();
  const data = ctx.getImageData(0, 0, S, S);
  map.addImage("route-arrow", { width: S, height: S, data: new Uint8Array(data.data.buffer) });
}

/**
 * One route line. Stands in for google.maps.Polyline: the animation calls
 * `setPath` on every frame and `setMap(null)` to clear, so both are kept.
 */
export class RouteLine {
  private map: MlMap;
  private id: string;
  private opts: { color: string; width: number; id: string; arrows?: boolean };
  /** The last path given, so it can be redrawn after a basemap swap. */
  private lastPath: LatLng[] = [];
  private removed = false;
  private onStyle: (() => void) | null = null;
  /** True when the source/layer could not be created at all. */
  failed = false;

  constructor(
    map: MlMap,
    opts: { color: string; width: number; id: string; arrows?: boolean }
  ) {
    this.map = map;
    this.id = opts.id;
    this.opts = opts;
    this.install();

    // Switching the base map calls setStyle(), and MapLibre throws away
    // EVERY source and layer added at runtime when it does - this line, its
    // casing and the direction arrows included. Nothing put them back, so
    // the route disappeared the moment anyone switched between Satellite
    // and Streets, and only a full page reload brought it back.
    this.onStyle = () => {
      if (this.removed) return;
      // Still there: an ordinary styledata tick (a tile batch, a layer
      // tweak), not a style swap.
      if (this.map.getSource(`line-${this.id}`)) return;
      this.install();
      if (this.lastPath.length >= 2) this.setPath(this.lastPath);
    };
    try {
      this.map.on("styledata", this.onStyle);
    } catch (err) {
      console.warn("[routemap] could not watch for basemap changes:", err);
    }
  }

  /** Add the source, the line layer and (optionally) the arrows. */
  private install(): void {
    const map = this.map;
    const opts = this.opts;
    const srcId = `line-${this.id}`;
    try {
      if (!map.getSource(srcId)) {
        map.addSource(srcId, {
          type: "geojson",
          // An EMPTY FeatureCollection, not an empty LineString: a
          // LineString needs two positions to be valid GeoJSON, and a source
          // whose data does not parse renders nothing.
          data: EMPTY_GEOJSON,
        });
      }
      if (!map.getLayer(srcId)) {
        map.addLayer({
          id: srcId,
          type: "line",
          source: srcId,
          layout: { "line-cap": "round", "line-join": "round" },
          paint: { "line-color": opts.color, "line-width": opts.width },
        });
      }
      this.failed = false;
    } catch (err) {
      // Loudly: with no source there is no route on the map, and silence
      // here is what made an empty map look like a routing problem.
      this.failed = true;
      console.error("[routemap] could not add the route line " + srcId + ":", err);
    }
    if (opts.arrows) {
      // The arrows are decoration. The WHOLE block is guarded, image and
      // layer alike: a throw here used to escape the constructor before
      // either line was given its path, so one unhappy symbol layer left
      // the map with no route on it at all.
      try {
        addArrowImage(map);
        const arrowId = `arrow-${this.id}`;
        if (map.hasImage("route-arrow") && !map.getLayer(arrowId)) {
          map.addLayer({
            id: arrowId,
            type: "symbol",
            source: srcId,
            layout: {
              "symbol-placement": "line",
              "symbol-spacing": 90,
              "icon-image": "route-arrow",
              "icon-size": 0.6,
              "icon-rotation-alignment": "map",
              "icon-allow-overlap": true,
              "icon-ignore-placement": true,
            },
          });
        }
      } catch (err) {
        console.warn("[routemap] direction arrows unavailable - line drawn plain:", err);
      }
    }
  }

  setPath(points: LatLng[]): void {
    if (this.removed) return;
    this.lastPath = points;
    const src = this.map.getSource(`line-${this.id}`) as
      | { setData: (d: unknown) => void }
      | undefined;
    if (!src || typeof src.setData !== "function") return;
    // Fewer than two positions is not a LineString. The draw animation's
    // first frames have exactly one, so without this the source was handed
    // invalid geometry before it ever got a real path.
    if (points.length < 2) {
      src.setData(EMPTY_GEOJSON);
      return;
    }
    src.setData({
      type: "Feature",
      properties: {},
      geometry: {
        type: "LineString",
        coordinates: points.map((p) => [p.lng, p.lat]),
      },
    });
  }

  /** `setMap(null)` removes it, matching the call the animation already makes. */
  setMap(target: unknown): void {
    if (target !== null || this.removed) return;
    this.removed = true;
    if (this.onStyle) {
      try {
        this.map.off("styledata", this.onStyle);
      } catch {
        /* map already gone */
      }
      this.onStyle = null;
    }
    const srcId = `line-${this.id}`;
    try {
      if (this.map.getLayer(`arrow-${this.id}`)) this.map.removeLayer(`arrow-${this.id}`);
      if (this.map.getLayer(srcId)) this.map.removeLayer(srcId);
      if (this.map.getSource(srcId)) this.map.removeSource(srcId);
    } catch {
      /* style already torn down */
    }
  }
}

/**
 * A numbered pin. Google took an SVG data-url in `icon`; MapLibre takes a DOM
 * element, which is simpler — the same SVG markup goes straight in.
 */
export class Pin {
  readonly marker: MlMarker;
  readonly el: HTMLDivElement;

  constructor(
    ml: MapLibreModule,
    map: MlMap,
    position: LatLng,
    svg: string,
    opts: { title?: string; anchorY: number; height: number; big?: boolean }
  ) {
    const el = document.createElement("div");
    el.innerHTML = svg;
    el.style.cursor = "pointer";
    el.style.lineHeight = "0";
    if (opts.title) el.title = opts.title;
    if (opts.big) el.style.zIndex = "1000";
    this.el = el;
    // MapLibre positions a marker by writing `transform` on THIS element
    // every frame, so the offset MUST go through the Marker options.
    // Setting el.style.transform here instead overwrote the positioning and
    // dropped every pin into normal document flow - they came out stacked
    // in a column down the map instead of on their coordinates.
    //
    // Google anchored the icon at the circle's centre rather than the
    // image's; with the default centre anchor, shifting by
    // (height/2 - anchorY) puts that same circle centre on the point, so
    // the date chip hangs below without moving the pin off its location.
    this.marker = new ml.Marker({
      element: el,
      offset: [0, opts.height / 2 - opts.anchorY],
    })
      .setLngLat([position.lng, position.lat])
      .addTo(map);
  }

  /** The difficulty filter hides pins rather than removing them. */
  setVisible(show: boolean): void {
    this.el.style.display = show ? "" : "none";
  }

  onClick(fn: () => void): void {
    this.el.addEventListener("click", (e) => {
      e.stopPropagation();
      fn();
    });
  }

  getLngLat(): LatLng {
    const ll = this.marker.getLngLat();
    return { lat: ll.lat, lng: ll.lng };
  }

  remove(): void {
    try {
      this.marker.remove();
    } catch {
      /* already gone */
    }
  }
}

/** Stands in for google.maps.InfoWindow (setContent / open / close). */
export class InfoPopup {
  private popup: MlPopup;
  private html = "";
  private at: LatLng | null = null;
  private map: MlMap | null = null;

  constructor(ml: MapLibreModule) {
    this.popup = new ml.Popup({
      closeButton: true,
      closeOnClick: false,
      maxWidth: "320px",
      // Google's disableAutoPan — opening a popup must not shove the camera.
      focusAfterOpen: false,
      anchor: "bottom",
      offset: 18,
    });
  }

  setContent(html: string): void {
    this.html = html;
    this.popup.setHTML(html);
  }

  /** `open(map, pin)` mirrors the Google call; the pin gives the anchor point. */
  open(map: MlMap, pin?: Pin | null, fallback?: LatLng | null): void {
    const at = pin ? pin.getLngLat() : fallback;
    if (!at) return;
    this.map = map;
    this.at = at;
    this.popup.setLngLat([at.lng, at.lat]).setHTML(this.html).addTo(map);
  }

  close(): void {
    try {
      this.popup.remove();
    } catch {
      /* not open */
    }
  }
}

/**
 * The map itself, with the Google-shaped camera calls the page already makes.
 */
export class RouteMap {
  readonly raw: MlMap;
  private ml: MapLibreModule;
  private kind: MapKind;

  constructor(
    ml: MapLibreModule,
    container: HTMLElement,
    opts: {
      center: LatLng;
      zoom: number;
      kind?: MapKind;
      /** MapLibre reports source, tile and worker failures here. */
      onError?: (message: string) => void;
    }
  ) {
    this.ml = ml;
    this.kind = opts.kind || "satellite";
    this.raw = new ml.Map({
      container,
      style: styleFor(this.kind),
      center: [opts.center.lng, opts.center.lat],
      zoom: opts.zoom,
      attributionControl: { compact: true },
      // The survey tour drives the camera itself; a rotated/tilted map would
      // make the pins and the drawn line harder to read.
      pitchWithRotate: false,
      dragRotate: false,
    });
    // MapLibre reports a failed source, tile or worker through `error` and
    // nowhere else. Ignoring it is how a GeoJSON source that never parsed
    // looked identical to one that was never added: raster tiles and DOM
    // markers carry on regardless, and only the line is missing.
    this.raw.on("error", (e: { error?: { message?: string } }) => {
      const msg = e?.error?.message || "unknown map error";
      console.error("[routemap] maplibre:", msg, e);
      try {
        opts.onError?.(msg);
      } catch {
        /* reporting must never throw */
      }
    });
    this.raw.touchZoomRotate?.disableRotation?.();
    this.raw.addControl(new ml.NavigationControl({ showCompass: false }), "top-right");
    this.raw.addControl(new ml.FullscreenControl(), "top-right");
  }

  /** Resolves once the style is in and layers may be added. */
  whenReady(): Promise<void> {
    if (this.raw.isStyleLoaded()) return Promise.resolve();
    return new Promise((resolve) => {
      let done = false;
      const finish = () => {
        if (done) return;
        done = true;
        resolve();
      };
      // Two chances plus a ceiling: if `load` had already fired before this
      // listener went on, waiting for it alone would hang for ever and
      // nothing after the await — pins, route, fitBounds — would ever run.
      this.raw.once("load", finish);
      this.raw.once("idle", finish);
      setTimeout(finish, 5000);
    });
  }

  setCenter(p: LatLng): void {
    this.raw.setCenter([p.lng, p.lat]);
  }

  setZoom(z: number): void {
    this.raw.setZoom(z);
  }

  getZoom(): number {
    return this.raw.getZoom();
  }

  panTo(p: LatLng): void {
    this.raw.panTo([p.lng, p.lat], { duration: 450 });
  }

  /** Pixel nudge, same sign convention the page used with Google. */
  panBy(x: number, y: number): void {
    this.raw.panBy([x, y], { duration: 300 });
  }

  /**
   * Move to a point in ONE camera animation.
   *
   * Opening a report used to be panTo() then setZoom() then panBy(). On
   * Google those settled; on MapLibre they are three animations that fight
   * each other — setZoom interrupts the pan, and panBy is relative to
   * wherever the camera happens to be mid-flight — so the view ended up
   * somewhere other than the point that was clicked.
   *
   * `offsetY` keeps the old intent: the point sits that many pixels BELOW
   * the centre, leaving room above it for the popup.
   */
  focusOn(p: LatLng, minZoom: number, offsetY = 0): void {
    const zoom = Math.max(this.raw.getZoom() || 0, minZoom);
    this.raw.easeTo({
      center: [p.lng, p.lat],
      zoom,
      offset: [0, offsetY],
      duration: 500,
    });
  }

  fitBounds(b: Bounds, paddingPx = 60): void {
    if (b.isEmpty()) return;
    this.raw.fitBounds(b.toArray(), { padding: paddingPx, duration: 0, maxZoom: 17 });
  }

  /** Swap satellite / streets, keeping the camera where it is. */
  async setKind(kind: MapKind): Promise<void> {
    if (kind === this.kind) return;
    this.kind = kind;
    this.raw.setStyle(styleFor(kind));
    await new Promise<void>((resolve) => this.raw.once("styledata", () => resolve()));
  }

  getKind(): MapKind {
    return this.kind;
  }

  resize(): void {
    try {
      this.raw.resize();
    } catch {
      /* not mounted */
    }
  }

  remove(): void {
    try {
      this.raw.remove();
    } catch {
      /* already gone */
    }
  }
}
