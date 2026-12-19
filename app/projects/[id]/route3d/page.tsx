"use client";

import React, { useEffect, useMemo, useRef, useState } from "react";

// The same photo editor the points grid opens, so a drawing made from the
// route map has every tool (curve arrow, measure, redo, dashed and filled
// shapes) and can be re-opened and edited later.
import PhotoAnnotator from "../../../../components/PhotoAnnotator";
import { toast } from "../../../../components/Toast";
import { confirmDialog } from "../../../../components/ConfirmDialog";

// The map runs on MapLibre GL with keyless raster tiles. Google rejected
// the key on the live host, and a survey map that shows nothing until a
// paid key is configured correctly is not worth the dependency.
import "maplibre-gl/dist/maplibre-gl.css";
import {
  Bounds,
  InfoPopup,
  Pin,
  RouteLine,
  RouteMap,
  loadMapLibre,
  type MapKind,
} from "../../../../lib/routeMapLibre";
import { useParams, useSearchParams, useRouter } from "next/navigation";
import { loadCanvasSafeImage } from "../../../../lib/authedImage";
import { formatNePair } from "../../../../lib/coordFormat";

type ReportPoint = {
  id: string;
  n: number;
  lat: number;
  lng: number;
  category: string;
  description: string;
  remarks: string;
  location: string;
  state: string;
  difficulty: "green" | "yellow" | "red" | "";
  date: string; // upload date+time shown on the pin (e.g. "16 Oct 2026, 14:30"); "" if none
};

// Format a report's created_at into the upload date AND time for the map pins,
// matching the "Created" date+time shown on the projects list (e.g.
// "20 Nov 2026, 18:59"). Time is 24-hour local, seconds dropped to keep the
// pin chip compact.
function fmtPointDate(raw: unknown): string {
  if (!raw) return "";
  const d = new Date(String(raw));
  if (isNaN(d.getTime())) return "";
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const datePart = `${String(d.getDate()).padStart(2, "0")} ${months[d.getMonth()]} ${d.getFullYear()}`;
  const timePart = `${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
  return `${datePart}, ${timePart}`;
}

// Normalise a report's route-difficulty into green / yellow / red / "" (not set),
// matching the project page's Difficulty filter.
function normDiff(v: unknown): "green" | "yellow" | "red" | "" {
  const s = String(v ?? "").toLowerCase();
  if (!s.trim()) return "";
  if (s.includes("green") || /normal|go\s*ahead|easy|clear|no\s*obstacle/.test(s)) return "green";
  if (s.includes("yellow") || s.includes("amber") || /caution|moderate|medium/.test(s)) return "yellow";
  if (s.includes("red") || /\bstop\b|block|difficult|not\s*(feasible|possible)|don'?t\s*go/.test(s)) return "red";
  return "";
}

const INDIAN_STATES = new Set([
  "andhra pradesh", "arunachal pradesh", "assam", "bihar", "chhattisgarh", "goa",
  "gujarat", "haryana", "himachal pradesh", "jharkhand", "karnataka", "kerala",
  "madhya pradesh", "maharashtra", "manipur", "meghalaya", "mizoram", "nagaland",
  "odisha", "punjab", "rajasthan", "sikkim", "tamil nadu", "telangana", "tripura",
  "uttar pradesh", "uttarakhand", "west bengal", "delhi", "jammu and kashmir",
  "ladakh", "puducherry", "chandigarh",
]);

// Short place name from a resolved-location string ("Alandur, Chennai, TN" -> "Alandur").
function placeName(value: unknown): string {
  let t = String(value ?? "").trim();
  if (!t) return "";
  // Old imported survey reports label the place cell as "Location - <name>"
  // (e.g. "Location – Ekalaghogra"); strip that leading label so the card
  // shows the place only. Requires a dash/colon so real names like
  // "Location Road" are left untouched.
  t = t.replace(/^location\s*[-–—:]+\s*/i, "").trim();
  const parts = t.split(",").map((x) => x.trim()).filter(Boolean);
  if (parts.length <= 2 && parts.every((p) => /^-?\d+(\.\d+)?$/.test(p))) return "";
  return parts[0] || "";
}

// State name from a resolved-location string.
function stateName(value: unknown): string {
  const t = String(value ?? "").trim();
  if (!t) return "";
  const parts = t.split(",").map((x) => x.trim()).filter(Boolean);
  const cleaned = parts.filter((p) => !/^\d{4,6}$/.test(p) && p.toLowerCase() !== "india");
  const match = cleaned.find((p) => INDIAN_STATES.has(p.toLowerCase()));
  return match || (cleaned.length > 1 ? cleaned[cleaned.length - 1] : "");
}

// Satellite imagery and labels come from Esri's public tile services and
// need no key, so there is nothing to configure for the map to work.

// The same list the points grid offers, so a category corrected on the map
// stays one of the values the report and the Word export already know.
const MAP_CATEGORY_OPTIONS = [
  "Footpath Bridge",
  "Low Tension Cable",
  "High Tension Cable",
  "Towerline Cable",
  "Take Diversion",
  "Towerline",
  "Underpass Bridge",
  "Tree Branches",
  "Bridge",
  "Petrol bunk",
  "Signboard",
  "Electric Sign Board",
  "Camera Pole",
  "Toll Plaza",
  "Junction left",
  "Bend",
  "Junction right",
] as const;

import {
  useSpellCheck,
  SpellCheckButton,
  SpellCheckFindings,
} from "../../../../components/SpellCheck";
import { useTextFit, TextFitMeter, useFieldCap } from "../../../../components/TextFitMeter";
import { composeObservation } from "../../../../lib/observationTemplates";

// This screen stacks three full-screen layers, and they used to share the
// highest z-index a browser accepts. That left no room above them for the
// app's own confirm dialog and toasts, which then opened BEHIND the photo
// viewer: the question was never seen, while the delete sat waiting for an
// answer. They now sit just below the dialogs, in the same order as before.
const Z_LIGHTBOX = 2147483000;
const Z_EDIT = 2147483100;
const Z_ANNOTATE = 2147483200;

function authHeaders(): Record<string, string> {
  const token =
    typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
  return token ? { Authorization: `Bearer ${token}` } : {};
}

// Photo URLs arrive presigned (…?X-Amz-…), and the signature can differ between
// responses, so compare photos by address without the query string.
function sameFile(a: string, b: string) {
  return !!a && !!b && a.split("?")[0] === b.split("?")[0];
}

export default function RouteMapPage() {
  const params = useParams();
  const search = useSearchParams();
  const router = useRouter();
  const projectId = useMemo(() => {
    const id = (params as any)?.id;
    return Array.isArray(id) ? id[0] : id;
  }, [params]);

  const selectedIds = useMemo(() => {
    // Preferred: selection stashed in localStorage (avoids huge URLs / HTTP 431).
    if (typeof window !== "undefined" && search?.get("sel") === "1" && projectId) {
      try {
        const raw = localStorage.getItem(`routemap_sel_${projectId}`);
        const arr = raw ? JSON.parse(raw) : [];
        if (Array.isArray(arr)) return arr.map((x: unknown) => String(x)).filter(Boolean);
      } catch {
        /* ignore */
      }
      return [];
    }
    // Backward-compatible: ids in the query string (only safe for small sets).
    const raw = search?.get("reports") || "";
    return raw.split(",").map((s) => s.trim()).filter(Boolean);
  }, [search, projectId]);

  // ---- Share mode ----
  // When the map is opened via a password-protected share link it carries
  // ?share=<token>. In that mode there is NO logged-in user: data comes from
  // the public /api/share/<token>/* endpoints, authorised by a short session
  // token the client got by entering the password on /share/<token>.
  const shareToken = useMemo(() => String(search?.get("share") || "").trim(), [search]);
  const isShare = !!shareToken;
  // Read the unlocked session synchronously on mount (lazy init). Reading it
  // in an effect instead would make the first render see no session and bounce
  // back to the password gate even when we DO have one — an endless loop.
  const [shareSession, setShareSession] = useState<string>(() => {
    if (typeof window === "undefined") return "";
    const t = new URLSearchParams(window.location.search).get("share") || "";
    if (!t) return "";
    try {
      return sessionStorage.getItem(`share_sess_${t}`) || "";
    } catch {
      return "";
    }
  });

  // "Share this report" dialog (authored side only, never in share view).
  const [shareOpen, setShareOpen] = useState(false);
  const [sharePassword, setSharePassword] = useState("");
  const [shareTitle, setShareTitle] = useState("");
  const [shareBusy, setShareBusy] = useState(false);
  const [shareErr, setShareErr] = useState<string | null>(null);
  const [shareLink, setShareLink] = useState<string>("");
  const [shareCopied, setShareCopied] = useState(false);
  // Existing (already-created) share links for this project, so a correction
  // reuses the SAME link instead of minting a new one each time.
  const [existingShares, setExistingShares] = useState<
    Array<{ id: string; token: string; path: string; title: string | null; selectedIds: string[] }>
  >([]);
  const [copiedToken, setCopiedToken] = useState<string>("");
  // Edit WHICH points an existing link shows — pre-filled from the link so
  // updating one point is a single tick/untick (not choosing from scratch).
  const [editShareId, setEditShareId] = useState<string>("");
  const [editShareSel, setEditShareSel] = useState<Set<string>>(new Set());
  const [editShareBusy, setEditShareBusy] = useState(false);
  // Change an existing link's password in place (blank = keep current one).
  const [editSharePw, setEditSharePw] = useState("");
  const [editSharePwShow, setEditSharePwShow] = useState(false);

  // Fetch road-following geometry for a batch of stops via our server proxy
  // (OpenRouteService). Sends the auth header when logged in, or the share
  // session + token in a client's share view. Returns null on any failure so
  // the caller can fall back to a straight segment.
  const fetchRoadPath = async (
    coords: Array<{ lat: number; lng: number }>
  ): Promise<Array<{ lat: number; lng: number }> | null> => {
    // 25s ceiling: a routing call that never answers would otherwise leave
    // the caller awaiting it for ever.
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 25000);
    try {
      const res = await fetch("/api/route-directions", {
        method: "POST",
        signal: ctrl.signal,
        headers: {
          "Content-Type": "application/json",
          ...(isShare ? { "X-Share-Session": shareSession } : authHeaders()),
        },
        ...(isShare ? {} : { credentials: "include" as RequestCredentials }),
        body: JSON.stringify({
          coordinates: coords.map((c) => [c.lat, c.lng]),
          token: isShare ? shareToken : undefined,
        }),
      });
      if (!res.ok) {
        console.warn("[routemap] route-directions said", res.status);
        return null;
      }
      const data = await res.json().catch(() => null);
      return Array.isArray(data?.path) && data.path.length >= 2 ? data.path : null;
    } catch (err) {
      console.warn("[routemap] route-directions call failed:", err);
      return null;
    } finally {
      clearTimeout(timer);
    }
  };

  const [points, setPoints] = useState<ReportPoint[]>([]);
  // Route-difficulty filter for the map pins (the full route line stays).
  const [diffFilter, setDiffFilter] = useState<"all" | "green" | "yellow" | "red" | "none">("all");
  useEffect(() => {
    const markers = markersRef.current;
    if (!markers || !markers.length) return;
    for (let i = 0; i < points.length; i += 1) {
      const m = markers[i];
      if (!m) continue;
      const d = points[i]?.difficulty;
      const show = diffFilter === "all" ? true : diffFilter === "none" ? d === "" : d === diffFilter;
      try {
        m.setVisible(show);
      } catch {
        /* ignore */
      }
    }
  }, [diffFilter, points]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [mapError, setMapError] = useState<string | null>(null);
  const [routeHint, setRouteHint] = useState<string | null>(null);
  // What the map itself reports, shown on screen rather than only in the
  // console - the people hitting these problems send screenshots.
  const [mapDiag, setMapDiag] = useState<string>("");
  // How many tiles / sources MapLibre has complained about. Counted live,
  // because the complaint about the imagery coming and going is the kind
  // of fault a single first-error message cannot show.
  const [mapErrorCount, setMapErrorCount] = useState(0);
  const [ready, setReady] = useState(false);
  const [current, setCurrent] = useState<number>(-1);
  const [playing, setPlaying] = useState(false);
  const [banner, setBanner] = useState<string>("");
  const [lightbox, setLightbox] = useState<{ url: string; reportId: string } | null>(null);
  // Editing a point straight from its map popup, so a surveyor can correct a
  // category or an observation without leaving the map. Never offered on a
  // share link - that visitor is a client, with no login and read-only access.
  const [edit, setEdit] = useState<{
    id: string;
    n: number;
    category: string;
    description: string;
    remarks: string;
    difficulty: ReportPoint["difficulty"];
  } | null>(null);
  const [editBusy, setEditBusy] = useState(false);
  const [editErr, setEditErr] = useState<string | null>(null);
  // Changing `points` rebuilds the map, which would otherwise drop the user
  // back to the whole-route view. This re-opens the edited point instead.
  const pendingFocusIdRef = useRef<string>("");
  // Carousel state for the lightbox: all photos for the open report + which
  // one is showing. Manual prev/next only — never auto-advances.
  const [lbPhotos, setLbPhotos] = useState<string[]>([]);
  // Photo ids in the SAME order as lbPhotos. PhotoAnnotator replaces the
  // photo it is given rather than adding one, so it needs the id, and the
  // carousel only ever carried urls.
  const [lbPhotoIds, setLbPhotoIds] = useState<string[]>([]);
  // The photo being drawn on, or null.
  const [annotate, setAnnotate] = useState<
    { url: string; reportId: string; photoId: string } | null
  >(null);
  const [lbIndex, setLbIndex] = useState(0);
  // Add a video / photo to the open point (authored view only). It uploads to
  // the report and then appears here AND in the shared link.
  const mediaInputRef = useRef<HTMLInputElement | null>(null);
  const [uploadingMedia, setUploadingMedia] = useState(false);
  const [deletingMedia, setDeletingMedia] = useState(false);

  // The lightbox image wrapper. The drawing engine that used to live here
  // was removed when the route map moved to the shared PhotoAnnotator.
  const imgWrapRef = useRef<HTMLDivElement | null>(null);

  const [view, setView] = useState<"map" | "locations">("map");
  // Locations map tour is prepared (not auto-played) after the flowchart.
  const [locReady, setLocReady] = useState(false);
  const [locMenuOpen, setLocMenuOpen] = useState(false);

  const containerRef = useRef<HTMLDivElement | null>(null);
  const mapRef = useRef<RouteMap | null>(null);
  // Satellite (imagery + labels) or plain streets, replacing Google's own
  // map-type control. Held in a ref too, so rebuilding the map after a point
  // edit keeps the view the user picked.
  const [mapKind, setMapKind] = useState<MapKind>("satellite");
  const mapKindRef = useRef<MapKind>("satellite");
  const markersRef = useRef<any[]>([]);
  const infoRef = useRef<any>(null);
  const photoCacheRef = useRef<Record<string, string | null>>({});
  const focusRef = useRef<((i: number) => void) | null>(null);
  const focusLocationRef = useRef<((i: number, pan?: boolean) => void) | null>(null);
  const fitAllRef = useRef<(() => void) | null>(null);
  const focusedRef = useRef<number>(-1);
  const playingRef = useRef(false);
  const animTimerRef = useRef<any>(null);

  const routePathRef = useRef<any[]>([]);
  const routeLinesRef = useRef<any[]>([]);
  const activeTourRef = useRef<"report" | "location" | null>(null);
  const locAnimRef = useRef<any>(null);
  // Bumped on every stop/start so a tile warm-up that was aborted mid-flight
  // (user paused / restarted during the ~1.6s warm) can be told apart from the
  // current one and won't kick off a duplicate animation loop.
  const warmGenRef = useRef(0);

  // ---- Animated tours: focus each stop in order, 3 seconds per stop ----
  const SECONDS_PER_POINT = 3;

  const stopAnim = () => {
    playingRef.current = false;
    setPlaying(false);
    setBanner("");
    activeTourRef.current = null;
    warmGenRef.current += 1; // invalidate any in-flight tile warm-up

    if (animTimerRef.current) {
      clearTimeout(animTimerRef.current);
      animTimerRef.current = null;
    }
    if (locAnimRef.current?.raf) {
      cancelAnimationFrame(locAnimRef.current.raf);
      locAnimRef.current.raf = 0;
    }
  };

  // Pre-load the satellite tiles for a spot before the tour reveals it, so play
  // never starts on the bare (grey/empty) map. Centres+zooms the camera there
  // and resolves once the map goes idle — or after a short timeout so
  // a slow network can never stall the tour.
  const warmTiles = (lat: number, lng: number, zoom: number) =>
    new Promise<void>((resolve) => {
      const map = mapRef.current;
      if (!map) return resolve();
      let done = false;
      const finish = () => {
        if (done) return;
        done = true;
        resolve();
      };
      // Listen BEFORE moving, so the tile load this triggers is the one
      // caught. MapLibre fires idle once every tile for the view is drawn.
      try { map.raw.once("idle", finish); } catch { /* ignore */ }
      try {
        map.setCenter({ lat, lng });
        map.setZoom(zoom);
      } catch { /* ignore */ }
      setTimeout(finish, 1600);
    });

  // Run an animated tour over a list of point indices.
  //   mode "report"   -> full report popup (category, observation, remarks, photo)
  //   mode "location" -> just the place-NAME popup (locations, not reports)
  const runTour = (indices: number[], mode: "report" | "location" = "report", from = 0) => {
    if (!indices.length) return;
    const fn = mode === "location" ? focusLocationRef.current : focusRef.current;
    if (!fn) return;
    stopAnim();
    activeTourRef.current = mode;
    playingRef.current = true;
    setPlaying(true);
    // Announce where the tour starts and ends so the direction is clear.
    const nameOf = (idx: number) =>
      points[idx]?.location || points[idx]?.category || `Point ${idx + 1}`;
    if (mode === "report") {
      setBanner(`▶ Start: ${nameOf(indices[0])}   →   End: ${nameOf(indices[indices.length - 1])}`);
    }
    let k = from < 0 ? 0 : from;
    const step = () => {
      if (!playingRef.current) return;
      fn(indices[k]);
      k += 1;
      if (k >= indices.length) {
        // Reached the end — STOP (no looping; auto-replay was confusing). Let
        // the last point dwell, then mark the tour complete.
        animTimerRef.current = setTimeout(() => {
          if (!playingRef.current) return;
          playingRef.current = false;
          setPlaying(false);
          activeTourRef.current = null;
          setBanner(
            `🏁 Tour complete — reached the end at ${nameOf(indices[indices.length - 1])}. Press ▶ to replay.`
          );
        }, SECONDS_PER_POINT * 1000);
        return;
      }
      animTimerRef.current = setTimeout(step, SECONDS_PER_POINT * 1000);
    };
    step();
  };

  // Build a pausable location tour: precompute the route geometry + the
  // distance at which the line reaches each location, draw the full line, and
  // frame the whole route. Does NOT start playing.
  const prepareLocationTour = () => {
    const map = mapRef.current;
    const rawPath = routePathRef.current;
    const stops = locationIndices();
    locAnimRef.current = null;
    setLocReady(false);
    if (!(map && rawPath && rawPath.length > 1) || !stops.length) return;

    const path = rawPath.map((p: any) =>
      typeof p.lat === "function" ? { lat: p.lat(), lng: p.lng() } : { lat: p.lat, lng: p.lng }
    );
    const seg: number[] = [];
    let total = 0;
    for (let i = 1; i < path.length; i++) {
      const dy = path[i].lat - path[i - 1].lat;
      const dx = (path[i].lng - path[i - 1].lng) * Math.cos(((path[i].lat + path[i - 1].lat) / 2) * (Math.PI / 180));
      const d = Math.sqrt(dx * dx + dy * dy);
      seg.push(d);
      total += d;
    }
    if (total <= 0) return;
    const cum: number[] = [0];
    for (let i = 0; i < seg.length; i++) cum.push(cum[i] + seg[i]);
    const coords = stops.map((i) => ({ lat: points[i].lat, lng: points[i].lng }));
    const reachDist = coords.map((lc) => {
      let best = 0;
      let bd = Infinity;
      for (let i = 0; i < path.length; i++) {
        const dy = path[i].lat - lc.lat;
        const dx = (path[i].lng - lc.lng) * Math.cos(((path[i].lat + lc.lat) / 2) * (Math.PI / 180));
        const d = dx * dx + dy * dy;
        if (d < bd) { bd = d; best = i; }
      }
      return cum[best];
    });

    // Fresh lines (full line visible). Reuse the shared store.
    for (const l of routeLinesRef.current) { try { l.setMap(null); } catch { /* ignore */ } }
    routeLinesRef.current = [];
    // Casing under, main line over, direction arrows along the main line —
    // the same three-part look the Google polylines had.
    const casing = new RouteLine(map.raw, { id: "loc-casing", color: LINE_CASING, width: 9 });
    const line = new RouteLine(map.raw, { id: "loc-main", color: LINE_MAIN, width: 5, arrows: true });
    casing.setPath(path);
    line.setPath(path);
    routeLinesRef.current = [casing, line];

    fitAllRef.current?.();
    locAnimRef.current = {
      path, seg, total, reachDist, fired: reachDist.map(() => false),
      // Slower crawl so each location can be read comfortably as the line
      // reaches it (was 12s / 2.6s-per-stop, which felt too fast).
      stops, casing, line, progress: 0, duration: Math.max(22000, stops.length * 5000),
      lastTs: 0, raf: 0,
    };
    setLocReady(true);
  };

  // Play / resume the location tour (pausable). The line draws slowly and each
  // location box pops when the line reaches it.
  const playLocationTour = () => {
    if (!locAnimRef.current) prepareLocationTour();
    const a = locAnimRef.current;
    if (!a) {
      runTour(locationIndices(), "location", 0); // fallback
      return;
    }
    stopAnim();
    activeTourRef.current = "location";
    playingRef.current = true;
    setPlaying(true);
    if (a.progress >= 1) {
      a.progress = 0;
      a.fired = a.fired.map(() => false);
    }
    const map = mapRef.current;
    if (a.progress === 0) {
      a.casing.setPath([a.path[0]]);
      a.line.setPath([a.path[0]]);
    }
    a.lastTs = 0;
    const tick = (ts: number) => {
      if (!playingRef.current || activeTourRef.current !== "location") return;
      if (!a.lastTs) a.lastTs = ts;
      const dt = ts - a.lastTs;
      a.lastTs = ts;
      a.progress = Math.min(1, a.progress + dt / a.duration);
      const target = a.progress * a.total;
      const out: Array<{ lat: number; lng: number }> = [a.path[0]];
      let acc = 0;
      for (let i = 0; i < a.seg.length; i++) {
        if (acc + a.seg[i] < target) { out.push(a.path[i + 1]); acc += a.seg[i]; }
        else {
          const fr = a.seg[i] > 0 ? (target - acc) / a.seg[i] : 0;
          out.push({ lat: a.path[i].lat + (a.path[i + 1].lat - a.path[i].lat) * fr, lng: a.path[i].lng + (a.path[i + 1].lng - a.path[i].lng) * fr });
          break;
        }
      }
      a.casing.setPath(out);
      a.line.setPath(out);
      // Smoothly follow the head of the line (live map).
      const head = out[out.length - 1];
      if (head && map) {
        try { map.setCenter(head); } catch { /* ignore */ }
      }
      for (let k = 0; k < a.reachDist.length; k++) {
        if (!a.fired[k] && target >= a.reachDist[k]) {
          a.fired[k] = true;
          focusLocationRef.current?.(a.stops[k], false);
        }
      }
      if (a.progress < 1) {
        a.raf = requestAnimationFrame(tick);
      } else {
        a.casing.setPath(a.path);
        a.line.setPath(a.path);
        playingRef.current = false;
        setPlaying(false);
        activeTourRef.current = null;
      }
    };
    // On a fresh start, warm the start tiles so the line doesn't begin drawing
    // over an empty grey map; otherwise resume ticking immediately.
    const beginTick = () => {
      a.lastTs = 0;
      a.raf = requestAnimationFrame(tick);
    };
    if (a.progress === 0 && map) {
      const startZoom = Math.min(16, Math.max((map.getZoom() || 12) + 2, 14));
      const gen = warmGenRef.current;
      warmTiles(a.path[0].lat, a.path[0].lng, startZoom).then(() => {
        if (warmGenRef.current === gen && playingRef.current && activeTourRef.current === "location") {
          beginTick();
        }
      });
    } else {
      beginTick();
    }
  };

  const toggleLocations = () => {
    if (playingRef.current && activeTourRef.current === "location") stopAnim();
    else playLocationTour();
  };

  const allIndices = () => points.map((_, i) => i);

  // Distinct main locations: collapse consecutive points with the same place
  // name into one stop (falls back to all points if no names are present).
  const locationIndices = () => {
    const out: number[] = [];
    let last = "";
    points.forEach((p, i) => {
      const loc = (p.location || "").toLowerCase();
      if (!loc) {
        out.push(i);
      } else if (loc !== last) {
        out.push(i);
        last = loc;
      }
    });
    return out.length ? out : allIndices();
  };

  const togglePlay = () => {
    if (playingRef.current && activeTourRef.current === "report") {
      stopAnim();
      return;
    }
    const idxs = allIndices();
    if (!idxs.length) return;
    // Resume from the current point, but if the tour already finished (we're at
    // or past the last point), replay from the start instead of the end.
    let start = current < 0 ? 0 : current;
    if (start >= idxs.length - 1) start = 0;
    const firstPt = points[idxs[start]] ?? points[idxs[0]];
    if (!firstPt) {
      runTour(idxs, "report", start);
      return;
    }
    // Flip the button to "playing" right away, warm the first point's tiles,
    // then start the tour so it never opens on an empty grey map. If the user
    // pauses during the (brief) warm-up, don't start.
    stopAnim();
    playingRef.current = true;
    setPlaying(true);
    activeTourRef.current = "report";
    const gen = warmGenRef.current;
    warmTiles(firstPt.lat, firstPt.lng, 16).then(() => {
      if (warmGenRef.current === gen && playingRef.current && activeTourRef.current === "report") {
        runTour(idxs, "report", start);
      }
    });
  };

  // Manual stepping: pause any auto-play and jump straight to one report.
  const jumpTo = (i: number) => {
    if (!points.length) return;
    const idx = Math.max(0, Math.min(points.length - 1, i));
    stopAnim();
    focusRef.current?.(idx);
  };
  const stepBack = () => jumpTo((current < 0 ? 0 : current) - 1);
  const stepForward = () => jumpTo((current < 0 ? -1 : current) + 1);
  const rewindStart = () => jumpTo(0);

  // ---- 1. Load report points ----
  useEffect(() => {
    // Share mode: wait for the session; bounce back to the password gate if
    // it's missing/expired. Normal mode: wait for the project id.
    // Read the session directly from storage (not just React state) so a
    // hydration-empty state never bounces us when a valid session exists — the
    // cause of the password-gate flip/blink loop.
    let sess = shareSession;
    if (isShare && !sess) {
      try {
        sess = sessionStorage.getItem(`share_sess_${shareToken}`) || "";
      } catch {
        /* ignore */
      }
      // A hydration-empty state but a valid session in storage: sync it into
      // state and re-run (so reports AND photo fetches use it) instead of
      // bouncing to the password gate — this is what breaks the flip/blink loop.
      if (sess) {
        setShareSession(sess);
        return;
      }
    }
    if (isShare) {
      if (!sess) {
        router.replace(`/share/${encodeURIComponent(shareToken)}`);
        return;
      }
    } else if (!projectId) {
      return;
    }
    (async () => {
      setLoading(true);
      setError(null);
      try {
        // Cache-buster (?t=) so a fresh copy is always fetched — defeats browser
        // AND any proxy/CDN cache (a unique URL can't be served from cache).
        const bust = `t=${Date.now()}`;
        const res = isShare
          ? await fetch(`/api/share/${encodeURIComponent(shareToken)}/reports?${bust}`, {
              method: "GET",
              cache: "no-store",
              headers: { "X-Share-Session": sess },
            })
          : await fetch(
              `/api/projects/${encodeURIComponent(projectId)}/reports?sort=asc&${bust}`,
              { method: "GET", cache: "no-store", credentials: "include", headers: authHeaders() }
            );
        const data = await res.json().catch(() => ({} as any));
        if (res.status === 401 && isShare) {
          // The server rejected the session (genuinely stale). Clear it so the
          // password gate shows the box instead of auto-bouncing back here — no
          // more loop.
          try {
            sessionStorage.removeItem(`share_sess_${shareToken}`);
            sessionStorage.removeItem(`share_proj_${shareToken}`);
          } catch {
            /* ignore */
          }
          router.replace(`/share/${encodeURIComponent(shareToken)}`);
          return;
        }
        if (!res.ok) throw new Error(data?.error || "Failed to load reports");

        let rows: any[] = Array.isArray(data?.reports) ? data.reports : [];
        // In share mode the server already returns exactly the shared set.
        if (!isShare && selectedIds.length) {
          const set = new Set(selectedIds);
          rows = rows.filter((r) => set.has(String(r.id)));
        }

        const pts: ReportPoint[] = [];
        let n = 0;
        for (const r of rows) {
          const lat = Number(r.latitude ?? r.loc_lat);
          const lng = Number(r.longitude ?? r.loc_lon);
          if (!Number.isFinite(lat) || !Number.isFinite(lng)) continue;
          if (Math.abs(lat) > 90 || Math.abs(lng) > 180) continue;
          // Skip (0,0) / near-null-island — a point with no real GPS that would
          // otherwise drag the route line off across the map.
          if (Math.abs(lat) < 0.001 && Math.abs(lng) < 0.001) continue;
          if (String(r.point_key || "") === "__NO_GPS__") continue;
          n += 1;
          pts.push({
            id: String(r.id),
            n,
            lat,
            lng,
            category: String(r.category || "Report"),
            description: String(r.description || ""),
            remarks: String(r.remarks_action || r.remarks || ""),
            location: placeName(
              r.resolved_location || r.location || r.location_name || r.address
            ),
            state: stateName(
              r.resolved_location || r.location || r.location_name || r.address
            ),
            difficulty: normDiff(r.difficulty ?? r.vehicle_movement),
            date: fmtPointDate(r.created_at ?? r.createdAt ?? r.created),
          });
        }
        setPoints(pts);
        if (!pts.length) setError("None of these reports have GPS coordinates to map.");
        // Preload each point's first photo (concurrency-limited) so the popup
        // shows the image instantly during the flythrough.
        preloadPhotos(pts.map((p) => p.id));
      } catch (e: any) {
        setError(e?.message || "Failed to load reports");
      } finally {
        setLoading(false);
      }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [projectId, selectedIds, isShare, shareToken, shareSession]);

  // Preload first photos for many reports with limited concurrency.
  const preloadPhotos = async (ids: string[]) => {
    const queue = [...ids];
    const worker = async () => {
      while (queue.length) {
        const id = queue.shift()!;
        // eslint-disable-next-line no-await-in-loop
        await fetchFirstPhoto(id);
      }
    };
    await Promise.all(Array.from({ length: 6 }, () => worker()));
  };

  // Lazy-load the first photo for a report (for the info window).
  const fetchFirstPhoto = async (reportId: string): Promise<string | null> => {
    if (reportId in photoCacheRef.current) return photoCacheRef.current[reportId];
    try {
      const res = isShare
        ? await fetch(
            `/api/share/${encodeURIComponent(shareToken)}/reports/${encodeURIComponent(
              reportId
            )}/photos`,
            { method: "GET", headers: { "X-Share-Session": shareSession } }
          )
        : await fetch(`/api/reports/${encodeURIComponent(reportId)}/photos`, {
            method: "GET",
            credentials: "include",
            headers: authHeaders(),
          });
      const data = await res.json().catch(() => ({} as any));
      const all: any[] = Array.isArray(data?.photos) ? data.photos : [];
      // The marker preview is an <img>, so videos can't be the thumbnail — pick
      // from the still images. (If a point has only videos, there's no preview.)
      const photos = all.filter((p) => !isVideoUrl(String(p?.url || p?.file_name || "")));
      // If the user has MANUALLY ordered this report's photos (any sort_order
      // set), honour that order — their first photo is the marker preview. Only
      // when there's no manual order do we prefer the annotated (drawn-on)
      // version, so the marker matches the report by default.
      const hasManualOrder = photos.some((p) => p?.sort_order != null);
      let chosen = photos[0];
      if (!hasManualOrder) {
        const annotated = photos.find((p) =>
          String(p?.file_name || p?.url || "").toLowerCase().includes("annotated")
        );
        chosen = annotated || photos[0];
      }
      const url = String(chosen?.url || "") || null;
      photoCacheRef.current[reportId] = url;
      return url;
    } catch {
      photoCacheRef.current[reportId] = null;
      return null;
    }
  };

  // Fetch ALL photo URLs for a report (for the lightbox carousel).
  const fetchAllPhotos = async (
    reportId: string
  ): Promise<Array<{ id: string; url: string }>> => {
    try {
      const res = isShare
        ? await fetch(
            `/api/share/${encodeURIComponent(shareToken)}/reports/${encodeURIComponent(
              reportId
            )}/photos`,
            { method: "GET", headers: { "X-Share-Session": shareSession } }
          )
        : await fetch(`/api/reports/${encodeURIComponent(reportId)}/photos`, {
            method: "GET",
            credentials: "include",
            headers: authHeaders(),
          });
      const data = await res.json().catch(() => ({} as any));
      const rows: any[] = Array.isArray(data?.photos) ? data.photos : [];
      // Respect the user's manual photo order when they've set one (any
      // sort_order present) — the API already returns them in that order. Only
      // when there's no manual order do we lead the carousel with annotated
      // photos so the drawn-on version shows first.
      const hasManualOrder = rows.some((p) => p?.sort_order != null);
      let ordered = rows;
      if (!hasManualOrder) {
        const isAnn = (p: any) =>
          String(p?.file_name || p?.url || "").toLowerCase().includes("annotated");
        ordered = [...rows].sort((a, b) => (isAnn(b) ? 1 : 0) - (isAnn(a) ? 1 : 0));
      }
      return ordered
        .map((x: any) => ({ id: String(x?.id || ""), url: String(x?.url || "") }))
        .filter((x: { url: string }) => !!x.url);
    } catch {
      return [];
    }
  };

  // When the lightbox opens, load every photo for that report so the user can
  // page through them with prev/next. Starts on the photo that was clicked.
  useEffect(() => {
    if (!lightbox) {
      setLbPhotos([]);
      setLbPhotoIds([]);
      setLbIndex(0);
      return;
    }
    let cancelled = false;
    (async () => {
      const rows = await fetchAllPhotos(lightbox.reportId);
      if (cancelled) return;
      const list = rows.length
        ? rows
        : lightbox.url
          ? [{ id: "", url: lightbox.url }]
          : [];
      const clickedAt = list.findIndex((p) => sameFile(p.url, lightbox.url));
      setLbPhotos(list.map((p) => p.url));
      setLbPhotoIds(list.map((p) => p.id));
      setLbIndex(clickedAt >= 0 ? clickedAt : 0);
    })();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [lightbox]);

  // Upload a video (or photo) and attach it to the currently open point, so it
  // shows in the route-map carousel here and in the client's shared link.
  const addMediaToPoint = async (file: File | null) => {
    if (!file || !lightbox || uploadingMedia) return;
    setUploadingMedia(true);
    try {
      const fd = new FormData();
      fd.append("file", file, file.name || `clip_${Date.now()}`);
      fd.append("folder", "uploads");
      fd.append("reportId", lightbox.reportId);
      const res = await fetch("/api/upload", {
        method: "POST",
        credentials: "include",
        headers: authHeaders(),
        body: fd,
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Upload failed");
      const newUrl = String(data?.url || data?.photo?.url || "");
      // Refresh this point's preview + carousel so the new clip appears.
      delete photoCacheRef.current[lightbox.reportId];
      const rows = await fetchAllPhotos(lightbox.reportId);
      if (rows.length) {
        setLbPhotos(rows.map((p) => p.url));
        setLbPhotoIds(rows.map((p) => p.id));
        const at = newUrl ? rows.findIndex((p) => sameFile(p.url, newUrl)) : -1;
        setLbIndex(at >= 0 ? at : rows.length - 1);
      }
    } catch (err) {
      toast((err as { message?: string })?.message || "Failed to add the video.");
    } finally {
      setUploadingMedia(false);
    }
  };

  /**
   * Remove the photo or clip currently on screen from this point.
   *
   * The points grid has had this for a long time; the route map had no way
   * to undo a wrong upload without leaving the map, finding the row and
   * doing it there.
   */
  const deleteCurrentMedia = async () => {
    if (!lightbox || deletingMedia) return;
    const photoId = lbPhotoIds[lbIndex] || "";
    if (!photoId) {
      toast("This photo cannot be deleted - reopen the point and try again.");
      return;
    }
    const what = isVideoUrl(lbPhotos[lbIndex] || "") ? "video" : "photo";
    const sure = await confirmDialog(
      `This ${what} will be removed from the point for good. It will go from the` +
        ` points list, the Word report and any share link already sent.`,
      { title: `Delete this ${what}?`, confirmText: `Delete ${what}`, danger: true }
    );
    if (!sure) return;
    setDeletingMedia(true);
    try {
      const res = await fetch(
        `/api/reports/${encodeURIComponent(lightbox.reportId)}/photos?photoId=${encodeURIComponent(photoId)}`,
        { method: "DELETE", credentials: "include", headers: authHeaders() }
      );
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Delete failed");
      // Drop the cached preview so the pin's thumbnail is fetched again
      // rather than still showing what was just deleted.
      delete photoCacheRef.current[lightbox.reportId];
      const rows = await fetchAllPhotos(lightbox.reportId);
      if (!rows.length) {
        // That was the only one - there is nothing left to look at.
        setLightbox(null);
        return;
      }
      setLbPhotos(rows.map((p) => p.url));
      setLbPhotoIds(rows.map((p) => p.id));
      // Stay on the same position, and step back when the last one went.
      setLbIndex((i) => Math.min(i, rows.length - 1));
    } catch (err) {
      toast((err as { message?: string })?.message || "Could not delete it.");
    } finally {
      setDeletingMedia(false);
    }
  };

  // Bridge clicks on the InfoWindow image (raw HTML) to the React lightbox.
  useEffect(() => {
    (window as any).__route3dLightbox = (url: string, reportId: string) => {
      // Pause the tour and close Google's info window so the lightbox (with
      // photo + details) isn't hidden behind it.
      stopAnim();
      infoRef.current?.close?.();
      setLightbox({ url, reportId });
    };
    return () => {
      delete (window as any).__route3dLightbox;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);


  // Open the point editor. Reached from the photo lightbox; the pin popup
  // deliberately has no Edit button - it is a small hover card and the
  // button crowded it.
  const openPointEditor = (p: ReportPoint | null | undefined) => {
    if (!p || isShare) return;
    setEditErr(null);
    spell.resetSpellCheck();
    obsCap.clearBlocked();
    remCap.clearBlocked();
    setEdit({
      id: p.id,
      n: p.n,
      category: p.category,
      description: p.description,
      remarks: p.remarks,
      difficulty: p.difficulty,
    });
  };

  // The checker works on plain strings, but this screen keeps the point
  // being edited as one object - so each field gets a small setter of the
  // shape the shared hook expects.
  const setEditField = (
    key: "description" | "remarks"
  ): React.Dispatch<React.SetStateAction<string>> => {
    return (value) =>
      setEdit((d) => {
        if (!d) return d;
        const next = typeof value === "function" ? (value as (p: string) => string)(d[key]) : value;
        return { ...d, [key]: next };
      });
  };
  const spell = useSpellCheck(
    edit?.description || "",
    setEditField("description"),
    edit?.remarks || "",
    setEditField("remarks")
  );

  // How much room the wording leaves for this point's photo, live - the same
  // measurement the export uses. See components/TextFitMeter.tsx. The place
  // name is not edited here, but it shares the table row, so it is read off
  // the point itself and counted in.
  const editLocation = points.find((p) => p.id === edit?.id)?.location || "";
  const textFit = useTextFit({
    observation: composeObservation(edit?.description || "", edit?.category || ""),
    remarks: edit?.remarks || "",
    location: editLocation,
  });

  // The boxes stop at the limit rather than letting the photo be pushed off
  // the page; nothing already written is shortened, and deleting always
  // works. See capCellText in lib/pointTextFit.ts.
  const obsCap = useFieldCap("observation");
  const remCap = useFieldCap("remarks");
  const obsOverhead = Math.max(
    0,
    textFit.observation.chars - (edit?.description || "").length
  );

  const saveEdit = async () => {
    if (!edit || editBusy) return;
    setEditBusy(true);
    setEditErr(null);
    try {
      const category = edit.category.trim() || "Report";
      const description = edit.description.trim();
      const remarks = edit.remarks.trim();
      const difficulty = edit.difficulty;
      const res = await fetch(`/api/reports/${encodeURIComponent(edit.id)}`, {
        method: "PUT",
        credentials: "include",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        body: JSON.stringify({
          category,
          description,
          remarks_action: remarks,
          difficulty: difficulty || null,
        }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to save the point.");
      // Re-open this point after the map rebuilds, so the user stays put.
      pendingFocusIdRef.current = edit.id;
      setPoints((prev) =>
        prev.map((p) =>
          p.id === edit.id ? { ...p, category, description, remarks, difficulty } : p
        )
      );
      setEdit(null);
    } catch (e: any) {
      setEditErr(e?.message || "Failed to save the point.");
    } finally {
      setEditBusy(false);
    }
  };

  const infoHtml = (p: ReportPoint, photoUrl: string | null) => {
    // onerror hides the image if the URL is broken — otherwise a blank
    // 150px white box is left at the bottom of the popup.

    const img = photoUrl
      ? `<img src="${photoUrl}" onclick="window.__route3dLightbox && window.__route3dLightbox('${photoUrl}','${p.id}')" onerror="this.style.display='none'" title="Click to enlarge" style="width:100%;max-width:260px;height:150px;object-fit:cover;border-radius:8px;margin-top:6px;cursor:pointer;background:#f1f5f9"/>`
      : "";
    return `
      <div style="font-family:system-ui,Segoe UI,Arial;max-width:280px">
        <div style="display:flex;gap:8px;align-items:center">
          <span style="background:#d50000;color:#fff;border-radius:999px;width:22px;height:22px;display:inline-flex;align-items:center;justify-content:center;font-weight:800;font-size:12px">${p.n}</span>
          <b style="font-size:14px;color:#0f172a">${escapeHtml(p.category)}</b>
        </div>
        ${p.date ? `<div style="font-size:12px;font-weight:800;color:#334155;margin-top:5px">📅 Surveyed: ${escapeHtml(p.date)}</div>` : ""}
        ${p.description ? `<div style="font-size:13px;font-weight:700;color:#0f172a;margin-top:6px"><b>Observation:</b> ${escapeHtml(p.description)}</div>` : ""}
        ${p.remarks ? `<div style="font-size:13px;font-weight:700;color:#0f172a;margin-top:4px"><b>Remarks / Action:</b> ${escapeHtml(p.remarks)}</div>` : ""}
        <div style="font-size:11px;color:#64748b;margin-top:6px">${formatNePair(p.lat, p.lng)}</div>

        ${img}
      </div>`;
  };

  // The basemap choice survives a map rebuild (which a point edit causes),
  // and switching it swaps the style on the live map.
  useEffect(() => {
    mapKindRef.current = mapKind;
    const map = mapRef.current;
    if (!map || map.getKind() === mapKind) return;
    map.setKind(mapKind).catch(() => {
      /* style failed to swap — the old one is still on screen */
    });
  }, [mapKind]);

  // ---- 2. Init the satellite map once points are loaded ----
  useEffect(() => {
    if (!points.length || !containerRef.current) return;
    let cancelled = false;
    // The map THIS run built. Teardown used to remove mapRef.current, but
    // the ref is only assigned after `await map.whenReady()` — so a rerun
    // before that resolved left the first map alive in the container while
    // the second was built on top of it. Two stacked canvases: tiles and
    // pins (DOM) still showed, and the route line, which is drawn INTO the
    // canvas, was hidden under the abandoned one.
    let created: RouteMap | null = null;

    (async () => {
      try {
        const ml = await loadMapLibre();
        if (cancelled || !containerRef.current) return;

        const bounds = new Bounds();
        points.forEach((p) => bounds.extend({ lat: p.lat, lng: p.lng }));

        const map = new RouteMap(ml, containerRef.current, {
          center: bounds.getCenter(),
          zoom: 10,
          kind: mapKindRef.current,
          onError: (msg) => {
            setMapErrorCount((n) => n + 1);
            setMapDiag((prev) => prev || `map error: ${msg}`);
          },
        });
        created = map;
        // Layers (the route line) can only be added once the style is in.
        await map.whenReady();
        if (cancelled) {
          map.remove();
          return;
        }
        map.fitBounds(bounds, 60);
        mapRef.current = map;

        // Re-fit to the whole route (end-to-end overview) on demand.
        fitAllRef.current = () => {
          const b = new Bounds();
          points.forEach((p) => b.extend({ lat: p.lat, lng: p.lng }));
          map.fitBounds(b, 60);
        };

        // The popup is anchored to the pin and never pans the camera, the
        // same reason the Google info window set disableAutoPan.
        const info = new InfoPopup(ml);
        infoRef.current = info;

        // Focus helper: open details + zoom in to the point.
        const focus = async (i: number) => {
          const p = points[i];
          if (!p) return;
          focusedRef.current = i;
          setCurrent(i);
          // One move: centre, zoom and the downward offset together. The
          // marker sits 140px below centre so the tall popup (photo +
          // remarks) has room above it instead of being clipped.
          map.focusOn({ lat: p.lat, lng: p.lng }, 16, 140);
          info.setContent(infoHtml(p, photoCacheRef.current[p.id] ?? null));
          info.open(map.raw, markersRef.current[i]);
          const url = await fetchFirstPhoto(p.id);
          // Only update if this point is still the one being shown.
          if (!cancelled && url && focusedRef.current === i) {
            info.setContent(infoHtml(p, url));
          }
        };
        focusRef.current = focus;

        // Location focus: pan/zoom and show only the place NAME (no report
        // details). Used by the Locations tour after the flowchart.
        const focusLocation = (i: number, pan = true) => {
          const p = points[i];
          if (!p) return;
          focusedRef.current = i;
          setCurrent(i);
          if (pan) {
            // Small downward offset so the name box is not clipped at the top.
            map.focusOn({ lat: p.lat, lng: p.lng }, 14, 60);
          }
          // Show the real place name; if a point has none, fall back to its
          // category, then a neutral "Stop N" — never the bare word "Location".
          const name = p.location || p.category || `Stop ${p.n}`;
          // Render the popup as a flowchart-style box: coloured rounded card
          // with a numbered white circle + the place name in white. Colour +
          // number come from the SAME per-city scheme as the flowchart, so each
          // city shows its one matching colour.
          const { fill, border, num } = cityInfoForPoint(points, i);
          info.setContent(
            `<div style="display:flex;gap:10px;align-items:center;background:${fill};border:2px solid ${border};padding:10px 16px;border-radius:14px;font-family:system-ui,Segoe UI,Arial;white-space:nowrap;line-height:1.1">
               <span style="background:#fff;color:${border};width:26px;height:26px;border-radius:999px;display:inline-flex;align-items:center;justify-content:center;font-weight:800;font-size:13px">${num}</span>
               <b style="color:#fff;font-size:16px;font-weight:800">${escapeHtml(name)}</b>
             </div>`
          );
          info.open(map.raw, markersRef.current[i]);
        };
        focusLocationRef.current = focusLocation;

        // Numbered markers — a custom SVG icon per pin: coloured circle with the
        // point number, and the survey DATE baked in as a small chip right below
        // it, so the date is ALWAYS visible on the map at every zoom level.
        const pinIcon = (n: number, color: string, big: boolean, date: string) => {
          const r = big ? 13 : 11;
          const cy = r + 2;
          const chipH = 15;
          const safeDate = String(date || "")
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;");
          const dateW = date ? Math.max(42, Math.round(safeDate.length * 6) + 10) : 0;
          const W = Math.max(dateW, (r + 2) * 2);
          const H = cy + r + (date ? chipH + 4 : 2);
          const stroke = big ? "#111827" : "#ffffff";
          const sw = big ? 3 : 1.5;
          const parts = [
            `<circle cx="${W / 2}" cy="${cy}" r="${r}" fill="${color}" stroke="${stroke}" stroke-width="${sw}"/>`,
            `<text x="${W / 2}" y="${cy + 4}" text-anchor="middle" font-family="Arial,Segoe UI,sans-serif" font-size="11" font-weight="800" fill="#ffffff">${n}</text>`,
          ];
          if (date) {
            const chipY = cy + r + 3;
            parts.push(
              `<rect x="${(W - dateW) / 2}" y="${chipY}" width="${dateW}" height="${chipH}" rx="7" fill="#111827" fill-opacity="0.92"/>`
            );
            parts.push(
              `<text x="${W / 2}" y="${chipY + 11}" text-anchor="middle" font-family="Arial,Segoe UI,sans-serif" font-size="9.5" font-weight="700" fill="#ffffff">${safeDate}</text>`
            );
          }
          const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">${parts.join("")}</svg>`;
          // MapLibre markers take a DOM element, so the SVG goes in as-is.
          // anchorY is the circle’s centre line and H the whole image: the
          // pin has to sit ON the coordinate, with the date chip hanging
          // below it rather than pushing it off the point.
          return { svg, anchorY: cy, height: H };
        };
        markersRef.current = points.map((p, i) => {
          const isStart = i === 0;
          const isEnd = i === points.length - 1;
          // Colour each pin by its ROUTE DIFFICULTY (green / yellow / red; grey
          // when not set). Start & end are drawn larger with a dark ring.
          const diffColor =
            p.difficulty === "green"
              ? "#16a34a"
              : p.difficulty === "yellow"
                ? "#eab308"
                : p.difficulty === "red"
                  ? "#dc2626"
                  : "#64748b";
          const big = isStart || isEnd;
          const icon = pinIcon(p.n, diffColor, big, p.date);
          const title =
            (isStart ? `START — ${p.category}` : isEnd ? `END — ${p.category}` : p.category) +
            (p.difficulty ? ` (${p.difficulty})` : "") +
            (p.date ? ` · ${p.date}` : "");
          const marker = new Pin(ml, map.raw, { lat: p.lat, lng: p.lng }, icon.svg, {
            title,
            anchorY: icon.anchorY,
            height: icon.height,
            big,
          });
          marker.onClick(() => {
            stopAnim();
            focus(i);
          });
          return marker;
        });

        // Usable NOW: the pins and the popup are up. The Points list is
        // disabled until `ready`, and this used to be set only after routing
        // had finished — so every ORS round trip was time the user could see
        // the map but not click a report on it.
        setReady(true);

        // The route line. Drawn independently of everything above, so a slow
        // or failing routing call never holds up the rest of the page.
        const routeInfo = await drawRoute(
          map,
          points,
          routeLinesRef,
          (p) => {
            routePathRef.current = p;
          },
          fetchRoadPath
        );

        if (cancelled) return;

        // What actually ended up on the map. If the route is missing after
        // all this, these two numbers say whether the layers were added and
        // whether anything else is sitting on top of them.
        // What actually ended up on the map, on screen as well as in the
        // console: canvases > 1 means maps are stacking, no route layers
        // means they were never added, and a feature count of 0 means the
        // source has the layers but no geometry.
        const canvases = containerRef.current?.querySelectorAll("canvas").length ?? 0;
        const routeLayers = (map.raw.getStyle()?.layers || [])
          .map((l: { id: string }) => l.id)
          .filter((id: string) => id.startsWith("line-") || id.startsWith("arrow-"));
        let lineCoords = 0;
        try {
          const src: any = map.raw.getSource("line-route-main");
          const data = src?._data ?? src?.serialize?.()?.data;
          lineCoords = data?.geometry?.coordinates?.length ?? 0;
        } catch {
          /* best effort */
        }
        console.log("[routemap] layers after draw", {
          canvases,
          routeLayers,
          lineCoords,
          allLayers: map.raw.getStyle()?.layers?.length ?? 0,
        });
        setMapDiag(
          (prev) =>
            prev ||
            `canvases ${canvases} · route layers ${routeLayers.length} · line points ${lineCoords} · path ${routeInfo.road ? "roads" : "straight"}`
        );

        // Explain a straight route when it happens. Roads come from Google when
        // its billing is on, otherwise from the free OpenRouteService proxy.
        if (!routeInfo.road) {
          setRouteHint(
            "Showing a straight route — road directions aren’t available yet. Add your free OpenRouteService key (ORS_API_KEY) on the server and restart to follow real roads."
          );
        } else if (routeInfo.straight) {
          setRouteHint("Most of the route follows roads; a few sections with no drivable road are shown straight.");
        } else {
          setRouteHint(null);
        }
        // A point was just edited: the `points` change rebuilt this map, so
        // re-open that point instead of leaving the user at the whole-route
        // view they never asked to go back to.
        const refocusId = pendingFocusIdRef.current;
        if (refocusId) {
          pendingFocusIdRef.current = "";
          const ri = points.findIndex((p) => p.id === refocusId);
          if (ri >= 0) focus(ri);
        }
      } catch (e: any) {
        console.error("[routemap] init failed:", e);
        if (!cancelled) {
          setMapError(
            e?.message ||
              "The map could not load. Check this machine can reach the tile server."
          );
        }
      }
    })();

    return () => {
      cancelled = true;
      // Remove the map THIS run created, assigned or not. MapLibre holds a
      // WebGL context, and browsers allow only a handful at once.
      try {
        created?.remove();
      } catch {
        /* already gone */
      }
      if (mapRef.current === created) mapRef.current = null;
      markersRef.current = [];
      routeLinesRef.current = [];
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [points]);

  // Stop any running animation on unmount. We do NOT auto-play — the map
  // opens fitted to the whole route end-to-end, and the user presses Play.
  useEffect(() => {
    return () => stopAnim();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Load the project's existing (non-revoked) share links so the dialog can
  // offer the SAME link to reuse — corrections to reports show on it live, so a
  // new link isn't needed.
  const loadExistingShares = async () => {
    if (!projectId) return;
    try {
      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/share`, {
        headers: authHeaders(),
        credentials: "include",
      });
      const data = await res.json().catch(() => ({} as any));
      const shares = (Array.isArray(data?.shares) ? data.shares : []).filter((s: any) => !s.revoked);
      setExistingShares(
        shares.map((s: any) => ({
          id: s.id,
          token: s.token,
          path: s.path,
          title: s.title,
          selectedIds: Array.isArray(s.selectedIds) ? s.selectedIds : [],
        }))
      );
    } catch {
      setExistingShares([]);
    }
  };

  // ---- Edit an existing link's points (pre-filled, PATCH keeps the same URL) --
  const startEditShareR = (s: { id: string; selectedIds: string[] }) => {
    const base = s.selectedIds && s.selectedIds.length ? s.selectedIds : points.map((p) => p.id);
    setEditShareSel(new Set(base));
    setEditShareId(s.id);
    setEditSharePw("");
    setEditSharePwShow(false);
    setShareErr(null);
  };
  const toggleEditPointR = (id: string) =>
    setEditShareSel((prev) => {
      const n = new Set(prev);
      if (n.has(id)) n.delete(id);
      else n.add(id);
      return n;
    });
  const saveEditShareR = async (id: string) => {
    if (editShareBusy) return;
    const ids = points.map((p) => p.id).filter((x) => editShareSel.has(x));
    if (!ids.length) {
      setShareErr("Tick at least one point for the link.");
      return;
    }
    const pw = editSharePw.trim();
    if (pw && pw.length < 4) {
      setShareErr("New password must be at least 4 characters.");
      return;
    }
    setEditShareBusy(true);
    setShareErr(null);
    try {
      const res = await fetch(
        `/api/projects/${encodeURIComponent(projectId)}/share?shareId=${encodeURIComponent(id)}`,
        {
          method: "PATCH",
          headers: { "Content-Type": "application/json", ...authHeaders() },
          credentials: "include",
          // Only send a password when one was typed — blank keeps the current one.
          body: JSON.stringify({ selectedIds: ids, ...(pw ? { password: pw } : {}) }),
        }
      );
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to update the link");
      setExistingShares((prev) => prev.map((s) => (s.id === id ? { ...s, selectedIds: ids } : s)));
      setEditSharePw("");
      setEditShareId("");
    } catch (e: any) {
      setShareErr(e?.message || "Failed to update the link");
    } finally {
      setEditShareBusy(false);
    }
  };
  useEffect(() => {
    if (shareOpen && !isShare) loadExistingShares();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shareOpen, isShare, projectId]);

  const copyExisting = async (token: string, url: string) => {
    try {
      await navigator.clipboard.writeText(url);
      setCopiedToken(token);
      setTimeout(() => setCopiedToken(""), 2000);
    } catch {
      /* clipboard may be blocked */
    }
  };

  // Create a password-protected share link for exactly the points now on the
  // map, so a client can watch the animated report without an app login.
  const createShare = async () => {
    if (shareBusy) return;
    if (!projectId) {
      setShareErr("No project to share.");
      return;
    }
    if (sharePassword.trim().length < 4) {
      setShareErr("Password must be at least 4 characters.");
      return;
    }
    setShareBusy(true);
    setShareErr(null);
    try {
      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/share`, {
        method: "POST",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        credentials: "include",
        body: JSON.stringify({
          password: sharePassword,
          title: shareTitle,
          // Lock the link to exactly the points currently shown.
          selectedIds: points.map((p) => p.id),
        }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok || !data?.ok) throw new Error(data?.error || "Failed to create link");
      const link =
        typeof window !== "undefined" ? `${window.location.origin}${data.path}` : String(data.path);
      setShareLink(link);
      setShareCopied(false);
    } catch (e: any) {
      setShareErr(e?.message || "Failed to create link");
    } finally {
      setShareBusy(false);
    }
  };

  const copyShareLink = async () => {
    if (!shareLink) return;
    try {
      await navigator.clipboard.writeText(shareLink);
      setShareCopied(true);
      setTimeout(() => setShareCopied(false), 2000);
    } catch {
      /* clipboard may be blocked; the field is selectable as a fallback */
    }
  };

  const resetShareDialog = () => {
    setShareOpen(false);
    setSharePassword("");
    setShareTitle("");
    setShareErr(null);
    setShareLink("");
    setShareCopied(false);
    setExistingShares([]);
    setCopiedToken("");
    setEditShareId("");
    setEditShareSel(new Set());
  };

  // Back button: router.back() silently does nothing when the page was opened
  // directly / in a new tab (no history). Navigate to the project page instead,
  // falling back to /projects if we somehow have no id.
  const handleBack = () => {
    if (projectId) router.push(`/projects/${encodeURIComponent(projectId)}`);
    else router.push("/projects");
  };

  // ---- Render ----
  return (
    <div style={styles.page}>
      <style>{`
        .maplibregl-popup-content { padding: 10px 12px; border-radius: 12px; box-shadow: 0 10px 30px rgba(2,6,23,0.35); }
        .maplibregl-popup-close-button { font-size: 18px; padding: 2px 7px; color: #475467; }
        .maplibregl-ctrl-attrib { font-size: 10px; }
      `}</style>
      <TopBar
        onBack={isShare ? undefined : handleBack}
        title="Route Map (satellite)"
        right={
          isShare ? null : (
            <button
              style={styles.shareBtn}
              onClick={() => setShareOpen(true)}
              title="Create a password-protected link to send to a client"
            >
              🔗 Share
            </button>
          )
        }
      />

      <div style={styles.layout}>
        <div style={styles.mapWrap}>
          {loading ? (
            <div style={styles.overlay}>Loading reports…</div>
          ) : error ? (
            <div style={styles.overlay}>{error}</div>
          ) : mapError ? (
            <div style={styles.overlay}>{mapError}</div>
          ) : null}
          <div ref={containerRef} style={{ width: "100%", height: "100%", background: "#0f1e2b" }} />

          {/* Race Innovations logo watermark (top-left of the map) */}
          <div style={styles.mapLogo}>
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img
              src="/images/race-innovations-logo.png"
              alt="Race Innovations"
              style={{
                height: 30,
                width: "auto",
                display: "block",
                // White halo so the dark logo stays legible over the map,
                // without a solid white box behind it.
                filter:
                  "drop-shadow(0 0 2px rgba(255,255,255,0.95)) drop-shadow(0 0 5px rgba(255,255,255,0.8))",
              }}
            />
          </div>

          {ready && banner ? (
            <div style={styles.banner}>{banner}</div>
          ) : null}

          {/* Map self-report. Authored view only — a client on a share
              link should never see this. Remove once the route line is
              confirmed working in the field. */}
          {!isShare && mapDiag ? (
            <div
              style={{
                position: "absolute",
                left: 10,
                bottom: 86,
                zIndex: 5,
                background: "rgba(2,6,23,0.82)",
                color: "#e2e8f0",
                border: "1px solid rgba(148,163,184,0.35)",
                borderRadius: 8,
                padding: "6px 10px",
                fontSize: 12,
                fontWeight: 700,
                maxWidth: "min(92vw, 640px)",
              }}
            >
              🛈 {mapDiag}
              {mapErrorCount ? ` · map errors ${mapErrorCount}` : ""}
            </div>
          ) : null}

          {ready && routeHint ? (
            <div style={styles.routeHint}>
              <span style={{ flex: 1, lineHeight: 1.35 }}>🛣️ {routeHint}</span>
              <button
                style={styles.routeHintClose}
                onClick={() => setRouteHint(null)}
                title="Dismiss"
              >
                ✕
              </button>
            </div>
          ) : null}

          {ready && (
            <div style={styles.controls}>
              <button style={styles.ctrlBtn} onClick={togglePlay}>
                {playing && activeTourRef.current === "report" ? "⏸ Pause" : "▶ Play reports"}
              </button>

              {/* Satellite or streets — replaces Google’s map-type control. */}
              <select
                value={mapKind}
                onChange={(e) => setMapKind(e.target.value as MapKind)}
                title="Switch the base map"
                style={{
                  height: 38,
                  borderRadius: 10,
                  border: "1px solid rgba(255,255,255,0.25)",
                  background: "#1f2937",
                  color: "#fff",
                  fontWeight: 800,
                  padding: "0 10px",
                  cursor: "pointer",
                  outline: "none",
                }}
              >
                <option value="satellite">🛰 Satellite</option>
                <option value="streets">🗺 Streets</option>
              </select>

              {/* Filter the map pins by route difficulty (the line stays whole). */}
              <select
                value={diffFilter}
                onChange={(e) => setDiffFilter(e.target.value as "all" | "green" | "yellow" | "red" | "none")}
                title="Show only points of a route difficulty"
                style={{
                  height: 38,
                  borderRadius: 10,
                  border: "1px solid rgba(255,255,255,0.25)",
                  background: "#1f2937",
                  color: "#fff",
                  fontWeight: 800,
                  padding: "0 10px",
                  cursor: "pointer",
                  outline: "none",
                }}
              >
                <option value="all">Difficulty: All</option>
                <option value="green">🟢 Green</option>
                <option value="yellow">🟡 Yellow</option>
                <option value="red">🔴 Red</option>
                <option value="none">Not set</option>
              </select>

              {/* Manual playback: rewind to start, step back, step forward. */}
              <button
                style={styles.ctrlIconBtn}
                onClick={rewindStart}
                title="Rewind to the first report"
                aria-label="Rewind to first report"
              >
                ⏮
              </button>
              <button
                style={styles.ctrlIconBtn}
                onClick={stepBack}
                disabled={current <= 0}
                title="Previous report"
                aria-label="Previous report"
              >
                ◀
              </button>
              <button
                style={styles.ctrlIconBtn}
                onClick={stepForward}
                disabled={current >= 0 && current >= points.length - 1}
                title="Next report"
                aria-label="Next report"
              >
                ▶
              </button>

              {playing && activeTourRef.current === "location" ? (
                <button
                  style={{ ...styles.ctrlBtn, background: "#0e7490" }}
                  onClick={stopAnim}
                  title="Pause the locations tour"
                >
                  ⏸ Pause
                </button>
              ) : (
                <div style={{ position: "relative" }}>
                  <button
                    style={{ ...styles.ctrlBtn, background: "#0e7490" }}
                    onClick={() => setLocMenuOpen((v) => !v)}
                    title="Locations options"
                  >
                    📍 Locations ▾
                  </button>
                  {locMenuOpen && (
                    <div style={styles.locMenu}>
                      <button
                        style={styles.locMenuItem}
                        onClick={() => {
                          setLocMenuOpen(false);
                          stopAnim();
                          setView("locations");
                        }}
                      >
                        🗺 Flowchart
                      </button>
                      <button
                        style={styles.locMenuItem}
                        onClick={() => {
                          setLocMenuOpen(false);
                          playLocationTour();
                        }}
                      >
                        ▶ Play on map
                      </button>
                    </div>
                  )}
                </div>
              )}

              <button
                style={styles.ctrlBtn}
                onClick={() => runTour(allIndices(), "report", 0)}
                title="Restart the reports tour from the first point"
              >
                ⟲ Restart
              </button>
              <button
                style={{ ...styles.ctrlBtn, background: "#334155" }}
                onClick={() => {
                  stopAnim();
                  setCurrent(-1);
                  infoRef.current?.close?.();
                  fitAllRef.current?.();
                }}
                title="Show the whole route end-to-end"
              >
                ⤢ Fit route
              </button>
              <span style={styles.ctrlInfo}>
                {current >= 0 ? `Point ${current + 1} / ${points.length}` : `${points.length} points`}
                {playing ? " • 3s each" : ""}
              </span>
            </div>
          )}

          {view === "locations" && (
            <LocationsFlow
              points={points}
              onClose={() => {
                setView("map");
                fitAllRef.current?.();
                infoRef.current?.close?.();
              }}
              onComplete={() => {
                // After the flowchart animation, return to the map and PREPARE
                // the locations tour (line drawn, route framed) but DON'T auto-
                // play — the user presses "Play locations" to start it.
                setView("map");
                setTimeout(() => prepareLocationTour(), 120);
              }}
            />
          )}
        </div>

        <div style={styles.side}>
          <div style={styles.sideHead}>Points ({points.length})</div>
          <div style={styles.list}>
            {points.map((p, i) => (
              <button
                key={p.id}
                style={{
                  ...styles.listItem,
                  background: i === current ? "#EFF6FF" : "#fff",
                  borderColor: i === current ? "#1d4ed8" : "#EAECF0",
                }}
                onClick={() => {
                  stopAnim();
                  focusRef.current?.(i);
                }}
                disabled={!ready}
              >
                <span style={styles.badge}>{p.n}</span>
                <span style={styles.listText}>
                  <b>{p.category}</b>
                  {p.description ? (
                    <span style={styles.listSub}>{p.description.slice(0, 60)}</span>
                  ) : null}
                </span>
              </button>
            ))}
          </div>
        </div>
      </div>

      {lightbox && (() => {
        const lp = points.find((p) => p.id === lightbox.reportId) || null;
        const total = lbPhotos.length;
        const curUrl = lbPhotos[lbIndex] || lightbox.url;
        return (
          <div style={styles.lightbox} onClick={() => setLightbox(null)}>
            <div style={styles.lightboxCard} onClick={(e) => e.stopPropagation()}>
              <div style={styles.lightboxImgWrap} ref={imgWrapRef}>
                {isVideoUrl(curUrl) ? (
                  <video src={curUrl} controls playsInline style={styles.lightboxImg} />
                ) : (
                  <img src={curUrl} alt="" style={styles.lightboxImg} />
                )}
                {total > 1 ? (
                  <>
                    <button
                      style={{ ...styles.lbNav, ...styles.lbNavPrev }}
                      onClick={(e) => {
                        e.stopPropagation();
                        setLbIndex((i) => (i - 1 + total) % total);
                      }}
                      aria-label="Previous photo"
                    >
                      ‹
                    </button>
                    <button
                      style={{ ...styles.lbNav, ...styles.lbNavNext }}
                      onClick={(e) => {
                        e.stopPropagation();
                        setLbIndex((i) => (i + 1) % total);
                      }}
                      aria-label="Next photo"
                    >
                      ›
                    </button>
                    <div style={styles.lbCounter}>
                      {lbIndex + 1} / {total}
                    </div>
                  </>
                ) : null}
              </div>

              <div style={styles.lightboxInfo}>
                <div style={styles.lightboxHeader}>
                  {lp ? <span style={styles.lightboxBadge}>{lp.n}</span> : null}
                  <div style={styles.lightboxTitle}>{lp?.category || "Report"}</div>
                </div>

                <div style={styles.lightboxBody}>
                  {lp?.description ? (
                    <div style={styles.lightboxField}>
                      <div style={styles.lightboxLabel}>Observation</div>
                      <div style={styles.lightboxValue}>{lp.description}</div>
                    </div>
                  ) : null}
                  {lp?.remarks ? (
                    <div style={styles.lightboxField}>
                      <div style={styles.lightboxLabel}>Remarks / Action</div>
                      <div style={styles.lightboxValue}>{lp.remarks}</div>
                    </div>
                  ) : null}
                  {lp ? (
                    <div style={styles.lightboxCoords}>
                      📍 {formatNePair(lp.lat, lp.lng)}
                    </div>
                  ) : null}
                </div>

                {/* Correct the point itself without leaving the photo. The
                    same dialog the pin popup opens. */}
                {!isShare && lp ? (
                  <div style={styles.drawPanel}>
                    <button
                      style={styles.drawBtn}
                      onClick={() => openPointEditor(lp)}
                      title="Edit this point's category, observation, remarks and difficulty"
                    >
                      ✏️ Edit details
                    </button>
                  </div>
                ) : null}

                {/* Drawing opens the SAME editor the points grid uses
                    (components/PhotoAnnotator). This panel used to be a second,
                    smaller canvas with its own tools, which drifted from it:
                    no curve arrow, no measure, no redo, no dashed/filled shapes,
                    no re-editing a saved drawing. */}
                {!isShare && !isVideoUrl(curUrl) ? (
                  <div style={styles.drawPanel}>
                    <button
                      style={styles.drawBtn}
                      onClick={() => {
                        const photoId = lbPhotoIds[lbIndex] || "";
                        if (!photoId) {
                          toast("This photo cannot be edited \u2014 reopen the point and try again.");
                          return;
                        }
                        setAnnotate({ url: curUrl, reportId: lightbox.reportId, photoId });
                      }}
                    >
                      ✏️ Draw on photo
                    </button>
                  </div>
                ) : null}

                {!isShare ? (
                  <div
                    style={{
                      marginTop: 10,
                      paddingTop: 10,
                      borderTop: "1px solid rgba(148,163,184,0.25)",
                      display: "flex",
                      gap: 8,
                      alignItems: "center",
                      flexWrap: "wrap",
                    }}
                  >
                    <input
                      ref={mediaInputRef}
                      type="file"
                      accept="video/*,image/*"
                      style={{ display: "none" }}
                      onChange={(e) => {
                        const f = e.target.files?.[0] || null;
                        addMediaToPoint(f);
                        if (mediaInputRef.current) mediaInputRef.current.value = "";
                      }}
                    />
                    <button
                      style={styles.drawBtn}
                      onClick={() => mediaInputRef.current?.click()}
                      disabled={uploadingMedia}
                    >
                      {uploadingMedia ? "Uploading…" : "📹 Add video / photo"}
                    </button>
                    <span style={{ fontSize: 11, fontWeight: 700, color: "#64748b" }}>
                      Adds to this point — shows in the shared link too.
                    </span>
                  </div>
                ) : null}

                {/* Last, and apart from the rest: this is the one that
                    throws something away. */}
                {!isShare && total > 0 ? (
                  <div style={styles.drawPanel}>
                    <button
                      style={{
                        ...styles.drawBtn,
                        border: "1px solid #FDA29B",
                        background: "#FEF3F2",
                        color: "#B42318",
                        opacity: deletingMedia ? 0.7 : 1,
                        cursor: deletingMedia ? "wait" : "pointer",
                      }}
                      onClick={deleteCurrentMedia}
                      disabled={deletingMedia}
                      title="Remove this photo or video from the point"
                    >
                      {deletingMedia
                        ? "Deleting…"
                        : `🗑 Delete this ${isVideoUrl(curUrl) ? "video" : "photo"}`}
                    </button>
                  </div>
                ) : null}
              </div>

              <button style={styles.lightboxClose} onClick={() => setLightbox(null)}>
                ✕
              </button>
            </div>
          </div>
        );
      })()}

      {edit && !isShare && (
        // Above the lightbox (which sits at the maximum z-index), so Edit
        // opened from the photo view is not hidden behind it.
        <div
          // No backdrop close: this is an edit form, and a stray click on
          // the dark area used to throw away what had been typed. Cancel
          // and the x button still close it.
          style={{ ...styles.modalOverlay, zIndex: Z_EDIT }}
        >
          <div
            style={{ ...styles.modalCard, maxWidth: 520 }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={styles.modalTitle}>{`\u270F\uFE0F Edit point ${edit.n}`}</div>
            <div style={styles.modalSub}>
              Saved straight to the report, so the points list, the Word export and
              any share link you have already sent all show the correction.
            </div>

            <label style={styles.modalLabel}>Category</label>
            <select
              value={
                (MAP_CATEGORY_OPTIONS as readonly string[]).includes(edit.category)
                  ? edit.category
                  : "__other__"
              }
              onChange={(e) =>
                setEdit((d) =>
                  d ? { ...d, category: e.target.value === "__other__" ? "" : e.target.value } : d
                )
              }
              style={{ ...styles.modalInput, cursor: "pointer" }}
            >
              {MAP_CATEGORY_OPTIONS.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
              <option value="__other__">Other (type it below)</option>
            </select>
            {!(MAP_CATEGORY_OPTIONS as readonly string[]).includes(edit.category) && (
              <input
                autoFocus
                value={edit.category}
                placeholder="Type the category"
                onChange={(e) => setEdit((d) => (d ? { ...d, category: e.target.value } : d))}
                style={{ ...styles.modalInput, marginTop: 8 }}
              />
            )}

            <label style={styles.modalLabel}>Observation</label>
            <textarea
              value={edit.description}
              rows={3}
              placeholder="e.g. Width 5.5, height no restriction"
              onChange={(e) => {
                const text = obsCap.apply(edit?.description || "", e.target.value, obsOverhead);
                setEdit((d) => (d ? { ...d, description: text } : d));
              }}
              style={{ ...styles.modalInput, resize: "vertical", lineHeight: 1.45, fontFamily: "inherit" }}
            />
            <TextFitMeter fit={textFit} field="observation" dark typedChars={(edit?.description || "").length} blocked={obsCap.blocked} />
            <SpellCheckFindings spell={spell} field="description" dark label="In Observation" />

            <label style={styles.modalLabel}>Remarks / Action</label>
            <textarea
              value={edit.remarks}
              rows={2}
              placeholder="What needs doing at this point"
              onChange={(e) => {
                const text = remCap.apply(edit?.remarks || "", e.target.value);
                setEdit((d) => (d ? { ...d, remarks: text } : d));
              }}
              style={{ ...styles.modalInput, resize: "vertical", lineHeight: 1.45, fontFamily: "inherit" }}
            />
            <TextFitMeter fit={textFit} field="remarks" dark typedChars={(edit?.remarks || "").length} blocked={remCap.blocked} />
            <SpellCheckFindings spell={spell} field="remarks" dark />

            <div style={{ marginTop: 12 }}>
              <SpellCheckButton spell={spell} dark />
            </div>

            <label style={styles.modalLabel}>Route difficulty (the pin colour)</label>
            <select
              value={edit.difficulty}
              onChange={(e) =>
                setEdit((d) =>
                  d ? { ...d, difficulty: e.target.value as ReportPoint["difficulty"] } : d
                )
              }
              style={{ ...styles.modalInput, cursor: "pointer" }}
            >
              <option value="green">{"\uD83D\uDFE2 Green"}</option>
              <option value="yellow">{"\uD83D\uDFE1 Yellow"}</option>
              <option value="red">{"\uD83D\uDD34 Red"}</option>
              <option value="">Not set</option>
            </select>

            {editErr ? <div style={styles.modalErr}>{editErr}</div> : null}

            <div style={styles.modalActions}>
              <button
                style={styles.modalCancel}
                onClick={() => setEdit(null)}
                disabled={editBusy}
              >
                Cancel
              </button>
              <button style={styles.modalCreate} onClick={saveEdit} disabled={editBusy}>
                {editBusy ? "Saving\u2026" : "Save"}
              </button>
            </div>
          </div>
        </div>
      )}

      {annotate && !isShare && (
        <PhotoAnnotator
          photoUrl={annotate.url}
          reportId={annotate.reportId}
          photoId={annotate.photoId}
          // Above the photo lightbox it is opened from, which sits at the
          // maximum z-index; at the component's default it opened behind
          // the photo and nothing appeared to happen.
          zIndex={Z_ANNOTATE}
          onClose={() => setAnnotate(null)}
          onSaved={async () => {
            const reportId = annotate.reportId;
            setAnnotate(null);
            // The drawing REPLACES the photo, so its url can be unchanged
            // and the browser would serve the old bytes from cache. Drop
            // this point's cached preview and re-read the carousel.
            delete photoCacheRef.current[reportId];
            const rows = await fetchAllPhotos(reportId);
            if (rows.length) {
              setLbPhotos(rows.map((p) => p.url));
              setLbPhotoIds(rows.map((p) => p.id));
            }
          }}
        />
      )}

      {shareOpen && !isShare && (
        <div style={styles.modalOverlay}>
          <div style={styles.modalCard} onClick={(e) => e.stopPropagation()}>
            <div style={styles.modalTitle}>🔗 Share animated report</div>
            {!shareLink ? (
              <>
                {existingShares.length > 0 && (
                  <div
                    style={{
                      border: "1px solid #D1FADF",
                      background: "#F6FEF9",
                      borderRadius: 12,
                      padding: 12,
                      marginBottom: 12,
                    }}
                  >
                    <div style={{ fontWeight: 800, color: "#027A48", marginBottom: 2 }}>
                      You already have a share link — reuse this one:
                    </div>
                    <div style={{ fontSize: 12.5, color: "#475467", marginBottom: 8 }}>
                      Any corrections you make to the reports show up on this same link
                      automatically — you don&apos;t need a new one.
                    </div>
                    {existingShares.map((s) => {
                      const url =
                        typeof window !== "undefined"
                          ? `${window.location.origin}${s.path}`
                          : s.path;
                      return (
                        <div key={s.token} style={{ marginBottom: 8 }}>
                          <div style={{ ...styles.linkRow }}>
                            <input
                              style={styles.linkInput}
                              readOnly
                              value={url}
                              onFocus={(e) => e.currentTarget.select()}
                              title={s.title || ""}
                            />
                            <button style={styles.copyBtn} onClick={() => copyExisting(s.token, url)}>
                              {copiedToken === s.token ? "✓ Copied" : "Copy"}
                            </button>
                            <button
                              style={styles.copyBtn}
                              onClick={() => (editShareId === s.id ? setEditShareId("") : startEditShareR(s))}
                              title="Change this link's password and/or which points it shows (keeps the same link)"
                            >
                              {editShareId === s.id ? "Close" : "✏️ Edit"}
                            </button>
                          </div>

                          {editShareId === s.id && (
                            <div
                              style={{
                                marginTop: 8,
                                border: "1px solid #D0D5DD",
                                borderRadius: 10,
                                padding: 10,
                                background: "#fff",
                              }}
                            >
                              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap", marginBottom: 6 }}>
                                <div style={{ fontWeight: 800, color: "#101828", fontSize: 12.5 }}>
                                  Tick the points this link shows — it&apos;s already set to the
                                  current ones, so just change what you need.
                                </div>
                                <div style={{ display: "flex", gap: 6 }}>
                                  <button style={{ ...styles.copyBtn, padding: "4px 8px" }} onClick={() => setEditShareSel(new Set(points.map((p) => p.id)))}>All</button>
                                  <button style={{ ...styles.copyBtn, padding: "4px 8px" }} onClick={() => setEditShareSel(new Set())}>None</button>
                                </div>
                              </div>
                              <div style={{ fontSize: 11.5, color: "#667085", marginBottom: 6 }}>
                                {editShareSel.size} of {points.length} points selected
                              </div>
                              <div style={{ maxHeight: 200, overflowY: "auto", border: "1px solid #EAECF0", borderRadius: 8, padding: 4 }}>
                                {points.map((p) => (
                                  <label key={p.id} style={{ display: "flex", alignItems: "center", gap: 8, padding: "4px 6px", borderRadius: 6, cursor: "pointer" }}>
                                    <input type="checkbox" checked={editShareSel.has(p.id)} onChange={() => toggleEditPointR(p.id)} style={{ width: 15, height: 15 }} />
                                    <span style={{ fontWeight: 800, color: "#475467", minWidth: 26 }}>#{p.n}</span>
                                    <span style={{ fontWeight: 700, color: "#101828", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                                      {p.category || "Report"}
                                    </span>
                                  </label>
                                ))}
                              </div>
                              <div style={{ borderTop: "1px dashed #EAECF0", marginTop: 10, paddingTop: 10 }}>
                                <div style={{ fontWeight: 800, color: "#101828", fontSize: 12.5, marginBottom: 6 }}>
                                  Change link password
                                </div>
                                <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                                  <input
                                    style={{ ...styles.linkInput, maxWidth: 240 }}
                                    type={editSharePwShow ? "text" : "password"}
                                    value={editSharePw}
                                    onChange={(e) => setEditSharePw(e.target.value)}
                                    placeholder="New password (leave blank to keep current)"
                                    autoComplete="new-password"
                                  />
                                  <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12, color: "#475467", cursor: "pointer" }}>
                                    <input
                                      type="checkbox"
                                      checked={editSharePwShow}
                                      onChange={(e) => setEditSharePwShow(e.target.checked)}
                                    />
                                    Show
                                  </label>
                                </div>
                                <div style={{ fontSize: 11.5, color: "#98A2B3", marginTop: 4 }}>
                                  The link URL stays the same — only the password people type to open it changes.
                                </div>
                              </div>
                              <div style={{ display: "flex", gap: 8, justifyContent: "flex-end", marginTop: 8 }}>
                                <button style={styles.modalCancel} onClick={() => setEditShareId("")} disabled={editShareBusy}>
                                  Cancel
                                </button>
                                <button style={styles.modalCreate} onClick={() => saveEditShareR(s.id)} disabled={editShareBusy}>
                                  {editShareBusy ? "Saving…" : "Save changes"}
                                </button>
                              </div>
                            </div>
                          )}
                        </div>
                      );
                    })}
                    <div style={{ fontSize: 12, color: "#98A2B3", marginTop: 4 }}>
                      Use ✏️ Edit above to change a link&apos;s password or points while keeping the
                      same URL. Create a new link below only if you want a separate, additional link.
                    </div>
                  </div>
                )}
                <div style={styles.modalSub}>
                  Creates a password-protected link. The client opens it, types the password, and
                  watches this report ({points.length} points) — no app login needed.
                </div>
                <label style={styles.modalLabel}>Label (optional)</label>
                <input
                  style={styles.modalInput}
                  value={shareTitle}
                  onChange={(e) => setShareTitle(e.target.value)}
                  placeholder="e.g. Delhi–Bhubaneswar route"
                />
                <label style={styles.modalLabel}>Password for the client</label>
                <input
                  style={styles.modalInput}
                  type="text"
                  value={sharePassword}
                  onChange={(e) => setSharePassword(e.target.value)}
                  placeholder="Set a password (min 4 characters)"
                />
                {shareErr ? <div style={styles.modalErr}>{shareErr}</div> : null}
                <div style={styles.modalActions}>
                  <button style={styles.modalCancel} onClick={resetShareDialog}>
                    Cancel
                  </button>
                  <button style={styles.modalCreate} onClick={createShare} disabled={shareBusy}>
                    {shareBusy ? "Creating…" : "Create link"}
                  </button>
                </div>
              </>
            ) : (
              <>
                <div style={styles.modalSub}>
                  Send this link to your client, and give them the password separately (phone / SMS).
                  It stays private until the password is entered.
                </div>
                <div style={styles.linkRow}>
                  <input
                    style={styles.linkInput}
                    readOnly
                    value={shareLink}
                    onFocus={(e) => e.currentTarget.select()}
                  />
                  <button style={styles.copyBtn} onClick={copyShareLink}>
                    {shareCopied ? "✓ Copied" : "Copy"}
                  </button>
                </div>
                <div style={styles.pwReminder}>
                  Password: <b>{sharePassword}</b>
                </div>
                <div style={styles.modalActions}>
                  <button style={styles.modalCreate} onClick={resetShareDialog}>
                    Done
                  </button>
                </div>
              </>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

// Google-directions style: a darker blue casing under a lighter blue line.
const LINE_CASING = "#1a46c8"; // darker outline
const LINE_MAIN = "#8ab4f8"; // light blue top

// Animate a blue polyline drawing smoothly from start to end along `path`.
// Interpolates *within* each segment (not vertex-by-vertex) and eases the
// progress so the line grows continuously rather than jumping.
function animateLineDraw(
  map: RouteMap,
  rawPath: any[],
  durationMs = 4500,
  store?: { current: any[] },
  // Optional: fire onReach(k) exactly when the drawn line reaches
  // locationCoords[k]. isActive() lets a caller stop the draw (pause).
  locationCoords?: Array<{ lat: number; lng: number }>,
  onReach?: (k: number) => void,
  isActive?: () => boolean
) {
  // Normalize to plain {lat,lng} (overview_path gives LatLng objects).
  const path = rawPath.map((p: any) =>
    typeof p.lat === "function" ? { lat: p.lat(), lng: p.lng() } : { lat: p.lat, lng: p.lng }
  );
  if (path.length < 2) return;

  // Clear any previously drawn route lines so we can redraw (e.g. slowly).
  if (store?.current) {
    for (const l of store.current) {
      try { l.setMap(null); } catch { /* ignore */ }
    }
    store.current = [];
  }

  // Per-segment lengths (equirectangular approx) + cumulative total.
  const seg: number[] = [];
  let totalDist = 0;
  for (let i = 1; i < path.length; i++) {
    const dy = path[i].lat - path[i - 1].lat;
    const dx =
      (path[i].lng - path[i - 1].lng) *
      Math.cos(((path[i].lat + path[i - 1].lat) / 2) * (Math.PI / 180));
    const d = Math.sqrt(dx * dx + dy * dy);
    seg.push(d);
    totalDist += d;
  }
  if (totalDist <= 0) return;

  // Cumulative distance at each vertex, and the distance at which the line
  // "reaches" each location (nearest vertex), for synced box popups.
  const cum: number[] = [0];
  for (let i = 0; i < seg.length; i++) cum.push(cum[i] + seg[i]);
  let reachDist: number[] | null = null;
  let fired: boolean[] = [];
  if (locationCoords && onReach) {
    reachDist = locationCoords.map((lc) => {
      let best = 0;
      let bestD = Infinity;
      for (let i = 0; i < path.length; i++) {
        const dy = path[i].lat - lc.lat;
        const dx = (path[i].lng - lc.lng) * Math.cos(((path[i].lat + lc.lat) / 2) * (Math.PI / 180));
        const d = dx * dx + dy * dy;
        if (d < bestD) { bestD = d; best = i; }
      }
      return cum[best];
    });
    fired = reachDist.map(() => false);
  }

  // Casing underneath, main line on top, repeating direction arrows along
  // the main line so travel direction and turns read at a glance.
  const casing = new RouteLine(map.raw, { id: "route-casing", color: LINE_CASING, width: 9 });
  const line = new RouteLine(map.raw, { id: "route-main", color: LINE_MAIN, width: 5, arrows: true });
  casing.setPath([path[0]]);
  line.setPath([path[0]]);

  if (store) store.current = [casing, line];

  // Linear progress when synced to location reach (so distance == time and
  // boxes line up); eased otherwise for a pretty solo draw.
  const linear = !!reachDist;

  let startTs: number | null = null;
  const tick = (ts: number) => {
    if (isActive && !isActive()) return; // paused/stopped
    if (startTs == null) startTs = ts;
    const t = Math.min(1, (ts - startTs) / durationMs);
    const te = linear ? t : t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2;
    const target = te * totalDist;

    const out: Array<{ lat: number; lng: number }> = [path[0]];
    let acc = 0;
    for (let i = 0; i < seg.length; i++) {
      if (acc + seg[i] < target) {
        out.push(path[i + 1]);
        acc += seg[i];
      } else {
        const frac = seg[i] > 0 ? (target - acc) / seg[i] : 0;
        out.push({
          lat: path[i].lat + (path[i + 1].lat - path[i].lat) * frac,
          lng: path[i].lng + (path[i + 1].lng - path[i].lng) * frac,
        });
        break;
      }
    }
    casing.setPath(out);
    line.setPath(out);

    // Fire location-reached callbacks as the line passes each location.
    if (reachDist && onReach) {
      for (let k = 0; k < reachDist.length; k++) {
        if (!fired[k] && target >= reachDist[k]) {
          fired[k] = true;
          try { onReach(k); } catch { /* ignore */ }
        }
      }
    }

    if (t < 1) requestAnimationFrame(tick);
    else {
      casing.setPath(path);
      line.setPath(path);
      if (reachDist && onReach) {
        for (let k = 0; k < reachDist.length; k++) {
          if (!fired[k]) { fired[k] = true; try { onReach(k); } catch { /* ignore */ } }
        }
      }
    }
  };
  requestAnimationFrame(tick);
}

type RouteBuild = {
  road: boolean; // did ANY section follow real roads?
  straight: boolean; // did ANY section fall back to a straight line?
  status: string; // why routing failed, if it did (for a user hint)
  via: "ors" | "straight"; // where the road geometry came from
};

// ORS free plan caps a directions request at 50 stops.
const ORS_MAX = 50;

// Build a road path from the free OpenRouteService proxy, in batches of up to
// ORS_MAX stops (overlapping by one so segments join). Any batch that fails
// falls back to a straight segment through its own points.
async function orsRoute(
  points: ReportPoint[],
  fetchRoad: (coords: Array<{ lat: number; lng: number }>) => Promise<Array<{ lat: number; lng: number }> | null>
): Promise<{ path: Array<{ lat: number; lng: number }>; road: boolean; straight: boolean }> {
  const path: Array<{ lat: number; lng: number }> = [];
  let road = false;
  let straight = false;
  for (let start = 0; start < points.length - 1; start += ORS_MAX - 1) {
    const batch = points.slice(start, start + ORS_MAX);
    if (batch.length < 2) break;
    // eslint-disable-next-line no-await-in-loop
    const seg = await fetchRoad(batch.map((p) => ({ lat: p.lat, lng: p.lng })));
    if (seg && seg.length >= 2) {
      for (const c of seg) path.push(c);
      road = true;
    } else {
      for (const p of batch) path.push({ lat: p.lat, lng: p.lng });
      straight = true;
    }
  }
  return { path, road, straight };
}

/**
 * Build the route line through the points and draw it.
 *
 * Road geometry comes from the free OpenRouteService proxy. Google
 * Directions used to be tried first, but it needed the same billed key the
 * map itself needed, and the map no longer uses one — so a route that fell
 * back to ORS anyway was paying for two round trips of latency first.
 */
async function drawRoute(
  map: RouteMap,
  points: ReportPoint[],
  store?: { current: any[] },
  onPath?: (path: any[]) => void,
  fetchRoad?: (
    coords: Array<{ lat: number; lng: number }>
  ) => Promise<Array<{ lat: number; lng: number }> | null>
): Promise<RouteBuild> {
  const build: RouteBuild = { road: false, straight: false, status: "", via: "straight" };
  if (points.length < 2) return build;

  // Draw the straight line through the points FIRST. Routing is one or
  // more network round trips, and the map used to sit there with no route
  // on it at all until they came back — or for good, if they never did.
  const straightPath = points.map((p) => ({ lat: p.lat, lng: p.lng }));
  let fullPath = straightPath;
  build.straight = true;
  onPath?.(straightPath);
  try {
    animateLineDraw(map, straightPath, 1500, store);
  } catch (e) {
    console.warn("[routemap] line draw failed:", e);
  }

  if (fetchRoad) {
    try {
      const ors = await orsRoute(points, fetchRoad);
      if (ors.road && ors.path.length >= 2) {
        fullPath = ors.path;
        build.road = true;
        build.straight = ors.straight;
        build.via = "ors";
        onPath?.(fullPath);
        // Swap the straight line for the road geometry in place — the
        // line is already on screen, so no second animation.
        for (const l of store?.current || []) {
          try {
            l.setPath(fullPath);
          } catch {
            /* that line is gone */
          }
        }
      }
    } catch (e) {
      console.warn("[routemap] ORS routing failed:", e);
      build.status = "ORS_FAILED";
    }
  }

  console.log("[routemap] route built", {
    points: points.length,
    pathPoints: fullPath.length,
    via: build.via,
    road: build.road,
    straight: build.straight,
    status: build.status,
  });

  return build;
}

function escapeHtml(s: string): string {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// A report media URL that points to a video (vs a photo).
function isVideoUrl(u?: string | null): boolean {
  return /\.(mp4|mov|m4v|webm|avi|mkv|3gp|ogv|qt)(\?|#|$)/i.test(String(u || ""));
}

// ---- Animated route-mapping flowchart (the "Locations" view) ----
function flowHsl(h: number, s: number, l: number): string {
  h = ((h % 360) + 360) % 360; s /= 100; l /= 100;
  const c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs(((h / 60) % 2) - 1)), m = l - c / 2;
  let r = 0, g = 0, b = 0;
  if (h < 60) [r, g, b] = [c, x, 0]; else if (h < 120) [r, g, b] = [x, c, 0];
  else if (h < 180) [r, g, b] = [0, c, x]; else if (h < 240) [r, g, b] = [0, x, c];
  else if (h < 300) [r, g, b] = [x, 0, c]; else [r, g, b] = [c, 0, x];
  const t = (v: number) => Math.round((v + m) * 255).toString(16).padStart(2, "0");
  return `#${t(r)}${t(g)}${t(b)}`;
}

// Per-city colour + number, matching the flowchart EXACTLY. "Cities" are
// consecutive-unique locations; the hue is spread 210..510 across the cities
// and rendered with flowHsl(58,60) fill / flowHsl(58,40) border. So a point's
// "Play on map" box gets the SAME one colour its city has in the flowchart.
function cityInfoForPoint(
  pts: Array<{ location?: string | null }>,
  i: number
): { fill: string; border: string; num: number } {
  let total = 0;
  let last = "";
  for (const q of pts) {
    if (!q?.location) continue;
    const k = q.location.toLowerCase();
    if (k !== last) {
      total++;
      last = k;
    }
  }
  let cityIdx = -1;
  last = "";
  for (let j = 0; j <= i && j < pts.length; j++) {
    const q = pts[j];
    if (!q?.location) continue;
    const k = q.location.toLowerCase();
    if (k !== last) {
      cityIdx++;
      last = k;
    }
  }
  const hue = 210 + (total > 1 && cityIdx >= 0 ? (cityIdx / (total - 1)) * 300 : 0);
  return {
    fill: flowHsl(hue, 58, 60),
    border: flowHsl(hue, 58, 40),
    num: (cityIdx >= 0 ? cityIdx : i) + 1,
  };
}

type FlowCell =
  | { kind: "start"; label: string }
  | { kind: "point"; n: number; label: string; state: string; hue: number };

function LocationsFlow({
  points,
  onClose,
  onComplete,
}: {
  points: ReportPoint[];
  onClose: () => void;
  onComplete: () => void;
}) {
  const doneRef = useRef(false);
  const scrollRef = useRef<HTMLDivElement>(null);
  const svgRef = useRef<SVGSVGElement>(null);
  // Distinct main locations (collapse consecutive same place names).
  const locs = useMemo(() => {
    const out: Array<{ label: string; state: string }> = [];
    let last = "";
    points.forEach((p) => {
      if (!p.location) return;
      const k = p.location.toLowerCase();
      if (k !== last) {
        out.push({ label: p.location, state: p.state });
        last = k;
      }
    });
    if (!out.length) points.forEach((p) => out.push({ label: p.category || "Point", state: p.state }));
    return out;
  }, [points]);

  const total = locs.length;
  const cells: FlowCell[] = [
    { kind: "start", label: "START" },
    ...locs.map((l, i) => ({
      kind: "point" as const,
      n: i + 1,
      label: l.label,
      state: l.state,
      hue: 210 + (total > 1 ? (i / (total - 1)) * 300 : 0),
    })),
  ];

  const PAD = 24, TITLE_H = 40, BOX_W = 168, BOX_H = 66, H_GAP = 40, HEADING_H = 26, ROW_V_GAP = 46;
  const perRow = Math.min(6, Math.max(3, cells.length));
  const rows: FlowCell[][] = [];
  for (let i = 0; i < cells.length; i += perRow) rows.push(cells.slice(i, i + perRow));

  const W = PAD * 2 + perRow * BOX_W + (perRow - 1) * H_GAP;
  const contentTop = PAD + TITLE_H;
  const blk = HEADING_H + BOX_H + ROW_V_GAP;
  const H = contentTop + rows.length * blk - ROW_V_GAP + PAD;
  const cellX = (c: number) => PAD + c * (BOX_W + H_GAP);
  const rowTop = (r: number) => contentTop + r * blk + HEADING_H;
  const flatIndex = (r: number, ci: number) => r * perRow + ci;

  // Reveal one cell at a time.
  const [revealed, setRevealed] = useState(1);
  useEffect(() => {
    if (revealed >= cells.length) return;
    const t = setTimeout(() => setRevealed((v) => v + 1), 1000);
    return () => clearTimeout(t);
  }, [revealed, cells.length]);

  // Crawl: auto-scroll the flowchart so the card being revealed stays in view
  // (keeps the "moving" chart following itself down the page for long routes).
  useEffect(() => {
    const cont = scrollRef.current;
    const svg = svgRef.current;
    if (!cont || !svg) return;
    const idx = Math.min(revealed - 1, cells.length - 1);
    const currentRow = Math.floor(idx / perRow);
    const scale = (svg.clientWidth || W) / W; // rendered px per viewBox unit
    const rowCenter = (rowTop(currentRow) + BOX_H / 2) * scale;
    const target = rowCenter - cont.clientHeight / 2;
    cont.scrollTo({ top: Math.max(0, target), behavior: "smooth" });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [revealed]);

  // When the whole flowchart has been revealed, hand off to the map tour.
  useEffect(() => {
    if (revealed >= cells.length && !doneRef.current) {
      doneRef.current = true;
      const t = setTimeout(() => onComplete(), 1400);
      return () => clearTimeout(t);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [revealed, cells.length]);

  const NAVY = "#16306b", LINE = "#1f3a93";

  return (
    <div style={styles.flowOverlay}>
      <div style={styles.flowBar}>
        <button style={styles.backBtn} onClick={onClose}>← Reports</button>
        <div style={{ fontWeight: 900 }}>Locations — Route Mapping</div>
        <button
          style={styles.backBtn}
          onClick={() => {
            doneRef.current = false;
            setRevealed(1);
          }}
          title="Replay"
        >
          ⟲ Replay
        </button>
      </div>
      <div style={styles.flowScroll} ref={scrollRef}>
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} width="100%" style={{ maxWidth: W, display: "block", margin: "0 auto" }}>
          <defs>
            <marker id="fa" markerWidth="9" markerHeight="9" refX="6" refY="3" orient="auto" markerUnits="userSpaceOnUse">
              <path d="M0,0 L6,3 L0,6 Z" fill={LINE} />
            </marker>
          </defs>
          <text x={W / 2} y={PAD + 26} textAnchor="middle" fontFamily="Segoe UI, Arial" fontSize={24} fontWeight={700} fill={NAVY}>
            ROUTE MAPPING
          </text>

          {rows.map((row, r) => {
            const bt = rowTop(r);
            const states: string[] = [];
            row.forEach((c) => { if (c.kind === "point" && c.state && !states.includes(c.state)) states.push(c.state); });
            const rowRevealed = row.some((_, ci) => flatIndex(r, ci) < revealed);
            return (
              <g key={r}>
                {states.length ? (
                  <text x={W / 2} y={bt - 8} textAnchor="middle" fontFamily="Segoe UI, Arial" fontSize={14} fontWeight={700}
                        fill={NAVY} opacity={rowRevealed ? 1 : 0.15} style={{ transition: "opacity .5s" }}>
                    {states.join(" / ").toUpperCase()}
                  </text>
                ) : null}

                {row.map((c, ci) => {
                  const x = cellX(ci);
                  const fi = flatIndex(r, ci);
                  const shown = fi < revealed;
                  const isStart = c.kind === "start";
                  const fill = isStart ? NAVY : flowHsl((c as any).hue, 58, 60);
                  const stroke = isStart ? "#0c1f4d" : flowHsl((c as any).hue, 58, 40);
                  return (
                    <g key={ci} opacity={shown ? 1 : 0.12} style={{ transition: "opacity .5s" }}>
                      <rect x={x} y={bt} width={BOX_W} height={BOX_H} rx={12} fill={fill} stroke={stroke} strokeWidth={2} />
                      {!isStart && (
                        <>
                          <circle cx={x + 18} cy={bt + 18} r={11} fill="#fff" />
                          <text x={x + 18} y={bt + 22} textAnchor="middle" fontFamily="Arial" fontSize={11} fontWeight={700} fill={stroke}>
                            {(c as any).n}
                          </text>
                        </>
                      )}
                      <text x={x + BOX_W / 2} y={bt + BOX_H / 2 + (isStart ? 4 : 12)} textAnchor="middle"
                            fontFamily="Segoe UI, Arial" fontSize={13} fontWeight={700} fill="#fff">
                        {String(c.label).length > 18 ? String(c.label).slice(0, 17) + "…" : c.label}
                      </text>
                      {ci < row.length - 1 && (
                        <line x1={x + BOX_W + 4} y1={bt + BOX_H / 2} x2={cellX(ci + 1) - 4} y2={bt + BOX_H / 2}
                              stroke={LINE} strokeWidth={2.5} markerEnd="url(#fa)"
                              opacity={flatIndex(r, ci + 1) < revealed ? 1 : 0.12} style={{ transition: "opacity .5s" }} />
                      )}
                    </g>
                  );
                })}

                {r < rows.length - 1 && (() => {
                  const lastCi = row.length - 1;
                  const lx = cellX(lastCi) + BOX_W / 2;
                  const by = bt + BOX_H;
                  const nextTop = rowTop(r + 1);
                  const fx = cellX(0) + BOX_W / 2;
                  const midY = by + ROW_V_GAP / 2;
                  const on = flatIndex(r + 1, 0) < revealed;
                  return (
                    <path d={`M ${lx} ${by} L ${lx} ${midY} L ${fx} ${midY} L ${fx} ${nextTop - 4}`}
                          fill="none" stroke={LINE} strokeWidth={2.5} markerEnd="url(#fa)"
                          opacity={on ? 1 : 0.12} style={{ transition: "opacity .5s" }} />
                  );
                })()}
              </g>
            );
          })}
        </svg>
      </div>
    </div>
  );
}

function TopBar({
  onBack,
  title,
  right,
}: {
  onBack?: () => void;
  title: string;
  right?: React.ReactNode;
}) {
  return (
    <div style={styles.topbar}>
      {onBack ? (
        <button style={styles.backBtn} onClick={onBack}>
          ← Back
        </button>
      ) : (
        <div style={{ width: 80 }} />
      )}
      <div style={styles.title}>{title}</div>
      <div style={{ minWidth: 80, display: "flex", justifyContent: "flex-end" }}>
        {right || null}
      </div>
    </div>
  );
}

const styles: Record<string, React.CSSProperties> = {
  page: { height: "100vh", display: "flex", flexDirection: "column", background: "#0b1220" },
  shareBtn: {
    padding: "8px 12px",
    borderRadius: 10,
    border: "1px solid #1d4ed8",
    background: "#2563eb",
    color: "#fff",
    fontWeight: 800,
    fontSize: 13,
    cursor: "pointer",
    whiteSpace: "nowrap",
  },
  routeHint: {
    position: "absolute",
    left: 12,
    bottom: 12,
    maxWidth: 420,
    display: "flex",
    alignItems: "flex-start",
    gap: 8,
    background: "rgba(15,23,42,0.92)",
    color: "#fde68a",
    border: "1px solid #a16207",
    borderRadius: 10,
    padding: "9px 12px",
    fontSize: 12.5,
    fontWeight: 600,
    zIndex: 40,
    boxShadow: "0 8px 24px rgba(0,0,0,0.35)",
  },
  routeHintClose: {
    background: "transparent",
    border: "none",
    color: "#fde68a",
    cursor: "pointer",
    fontWeight: 900,
    fontSize: 13,
    lineHeight: 1,
    padding: 2,
  },
  modalOverlay: {
    position: "fixed",
    inset: 0,
    background: "rgba(2,6,23,0.72)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    zIndex: 5000,
    padding: 16,
  },
  modalCard: {
    width: "100%",
    maxWidth: 440,
    background: "#0f172a",
    border: "1px solid #1e293b",
    borderRadius: 16,
    padding: "22px 22px 18px",
    color: "#e2e8f0",
    boxShadow: "0 24px 70px rgba(0,0,0,0.5)",
  },
  modalTitle: { fontSize: 18, fontWeight: 900, color: "#fff", marginBottom: 8 },
  modalSub: { fontSize: 13, lineHeight: 1.5, color: "#94a3b8", marginBottom: 16 },
  modalLabel: {
    display: "block",
    fontSize: 12,
    fontWeight: 800,
    color: "#cbd5e1",
    margin: "10px 0 6px",
    letterSpacing: 0.3,
  },
  modalInput: {
    width: "100%",
    boxSizing: "border-box",
    padding: "11px 13px",
    borderRadius: 10,
    border: "1px solid #334155",
    background: "#0b1220",
    color: "#fff",
    fontSize: 14,
    outline: "none",
  },
  modalErr: {
    background: "#3f1d1d",
    border: "1px solid #7f1d1d",
    color: "#fecaca",
    borderRadius: 9,
    padding: "8px 11px",
    fontSize: 12.5,
    marginTop: 12,
  },
  modalActions: { display: "flex", justifyContent: "flex-end", gap: 10, marginTop: 20 },
  modalCancel: {
    padding: "10px 16px",
    borderRadius: 10,
    border: "1px solid #334155",
    background: "#1e293b",
    color: "#e2e8f0",
    fontWeight: 800,
    cursor: "pointer",
  },
  modalCreate: {
    padding: "10px 18px",
    borderRadius: 10,
    border: "none",
    background: "#2563eb",
    color: "#fff",
    fontWeight: 900,
    cursor: "pointer",
  },
  linkRow: { display: "flex", gap: 8, marginBottom: 12 },
  linkInput: {
    flex: 1,
    minWidth: 0,
    padding: "11px 13px",
    borderRadius: 10,
    border: "1px solid #334155",
    background: "#0b1220",
    color: "#93c5fd",
    fontSize: 13,
    outline: "none",
  },
  copyBtn: {
    padding: "10px 16px",
    borderRadius: 10,
    border: "none",
    background: "#0e7490",
    color: "#fff",
    fontWeight: 800,
    cursor: "pointer",
    whiteSpace: "nowrap",
  },
  pwReminder: {
    fontSize: 12.5,
    color: "#cbd5e1",
    background: "#0b1220",
    border: "1px dashed #334155",
    borderRadius: 9,
    padding: "9px 12px",
  },
  topbar: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    padding: "10px 16px",
    background: "#0f172a",
    color: "#fff",
  },
  backBtn: {
    padding: "8px 12px",
    borderRadius: 10,
    border: "1px solid #334155",
    background: "#1e293b",
    color: "#fff",
    fontWeight: 800,
    cursor: "pointer",
  },
  title: { fontSize: 16, fontWeight: 900, letterSpacing: 0.3 },
  layout: { flex: 1, display: "flex", minHeight: 0 },
  mapWrap: { position: "relative", flex: 1, minWidth: 0, background: "#000" },
  mapLogo: {
    position: "absolute",
    top: 12,
    left: 12,
    zIndex: 5,
    pointerEvents: "none",
  },
  side: {
    width: 300,
    background: "#0f172a",
    color: "#e2e8f0",
    display: "flex",
    flexDirection: "column",
    borderLeft: "1px solid #1e293b",
  },
  sideHead: { padding: "12px 14px", fontWeight: 900, borderBottom: "1px solid #1e293b" },
  list: { overflowY: "auto", padding: 10, display: "flex", flexDirection: "column", gap: 8 },
  listItem: {
    display: "flex",
    gap: 10,
    alignItems: "center",
    textAlign: "left",
    padding: "10px 12px",
    borderRadius: 10,
    border: "1px solid #EAECF0",
    cursor: "pointer",
  },
  badge: {
    flexShrink: 0,
    width: 26,
    height: 26,
    borderRadius: 999,
    background: "#d50000",
    color: "#fff",
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    fontWeight: 900,
    fontSize: 12,
  },
  listText: { display: "flex", flexDirection: "column", color: "#0f172a", minWidth: 0 },
  listSub: { fontSize: 11, color: "#64748b" },
  controls: {
    position: "absolute",
    left: 16,
    bottom: 16,
    display: "flex",
    gap: 8,
    alignItems: "center",
    background: "rgba(15,23,42,0.85)",
    padding: "8px 10px",
    borderRadius: 12,
    zIndex: 6,
  },
  ctrlBtn: {
    padding: "8px 12px",
    borderRadius: 10,
    border: "none",
    background: "#1d4ed8",
    color: "#fff",
    fontWeight: 800,
    cursor: "pointer",
  },
  ctrlIconBtn: {
    padding: "8px 11px",
    borderRadius: 10,
    border: "none",
    background: "#334155",
    color: "#fff",
    fontWeight: 800,
    fontSize: 14,
    lineHeight: 1,
    cursor: "pointer",
    minWidth: 38,
  },
  ctrlInfo: { color: "#cbd5e1", fontWeight: 700, fontSize: 13, paddingLeft: 4 },
  locMenu: {
    position: "absolute",
    bottom: "calc(100% + 8px)",
    left: 0,
    background: "#0f172a",
    border: "1px solid #334155",
    borderRadius: 12,
    padding: 6,
    display: "flex",
    flexDirection: "column",
    gap: 4,
    minWidth: 170,
    boxShadow: "0 8px 24px rgba(0,0,0,0.4)",
    zIndex: 8,
  },
  locMenuItem: {
    textAlign: "left",
    padding: "10px 12px",
    borderRadius: 8,
    border: "none",
    background: "transparent",
    color: "#e2e8f0",
    fontWeight: 800,
    fontSize: 13,
    cursor: "pointer",
  },
  banner: {
    position: "absolute",
    top: 16,
    left: "50%",
    transform: "translateX(-50%)",
    background: "rgba(15,23,42,0.9)",
    color: "#fff",
    fontWeight: 900,
    fontSize: 20,
    letterSpacing: 0.5,
    padding: "10px 22px",
    borderRadius: 999,
    zIndex: 6,
    maxWidth: "80%",
    textAlign: "center",
    boxShadow: "0 6px 24px rgba(0,0,0,0.35)",
  },
  lightbox: {
    position: "fixed",
    inset: 0,
    background: "rgba(0,0,0,0.85)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    zIndex: Z_LIGHTBOX,
    cursor: "zoom-out",
  },
  lightboxCard: {
    position: "relative",
    background: "#fff",
    borderRadius: 16,
    overflow: "hidden",
    width: "min(1040px, 92vw)",
    maxHeight: "88vh",
    display: "flex",
    flexDirection: "row",
    boxShadow: "0 20px 60px rgba(0,0,0,0.5)",
    cursor: "default",
  },
  lightboxImgWrap: {
    flex: 1,
    minWidth: 0,
    background: "#0b1220",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    position: "relative",
  },
  lbNav: {
    position: "absolute",
    top: "50%",
    transform: "translateY(-50%)",
    width: 44,
    height: 44,
    borderRadius: "50%",
    border: "none",
    background: "rgba(0,0,0,0.55)",
    color: "#fff",
    fontSize: 26,
    lineHeight: "44px",
    fontWeight: 700,
    cursor: "pointer",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    zIndex: 3,
  },
  lbNavPrev: { left: 12 },
  lbNavNext: { right: 12 },
  drawPanel: {
    marginTop: "auto",
    paddingTop: 14,
    borderTop: "1px solid #eef0f3",
    display: "flex",
    flexDirection: "column",
    gap: 10,
  },
  drawBtn: {
    padding: "10px 14px",
    borderRadius: 10,
    border: "1px solid #d7dbe0",
    background: "#f8fafc",
    fontWeight: 700,
    fontSize: 14,
    cursor: "pointer",
    color: "#0f172a",
  },
  colorInput: { width: 38, height: 38, border: "1px solid #d7dbe0", borderRadius: 8, cursor: "pointer", padding: 2, background: "#fff" },
  swatch: {
    width: 30,
    height: 30,
    borderRadius: "50%",
    border: "1px solid rgba(0,0,0,0.15)",
    cursor: "pointer",
    outlineOffset: 2,
    flexShrink: 0,
  },
  widthSelect: { height: 38, borderRadius: 8, border: "1px solid #d7dbe0", padding: "0 8px", fontSize: 14, cursor: "pointer" },
  drawActions: { display: "flex", gap: 6, flexWrap: "wrap" },
  drawBtnGhost: {
    flex: 1,
    padding: "9px 10px",
    borderRadius: 8,
    border: "1px solid #d7dbe0",
    background: "#fff",
    fontWeight: 600,
    fontSize: 13,
    cursor: "pointer",
    color: "#0f172a",
  },
  drawBtnPrimary: {
    flex: 1,
    padding: "9px 10px",
    borderRadius: 8,
    border: "none",
    background: "#16a34a",
    color: "#fff",
    fontWeight: 700,
    fontSize: 13,
    cursor: "pointer",
  },
  lbCounter: {
    position: "absolute",
    bottom: 12,
    left: "50%",
    transform: "translateX(-50%)",
    background: "rgba(0,0,0,0.6)",
    color: "#fff",
    fontSize: 13,
    fontWeight: 600,
    padding: "4px 12px",
    borderRadius: 999,
    zIndex: 3,
  },
  lightboxImg: {
    // Fit within the photo area — never force-fill, so the image can't push the
    // report panel off screen. Caps at 82vh tall / full width of its column.
    maxWidth: "100%",
    maxHeight: "82vh",
    width: "auto",
    height: "auto",
    objectFit: "contain",
    display: "block",
    margin: "0 auto",
  },
  lightboxInfo: {
    width: 360,
    flexShrink: 0,
    padding: "20px 22px",
    overflowY: "auto",
    borderLeft: "1px solid #eef0f3",
    display: "flex",
    flexDirection: "column",
    gap: 14,
  },
  lightboxHeader: { display: "flex", gap: 12, alignItems: "center" },
  lightboxBadge: {
    flexShrink: 0,
    width: 34,
    height: 34,
    borderRadius: 999,
    background: "#d50000",
    color: "#fff",
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    fontWeight: 900,
    fontSize: 15,
  },
  lightboxTitle: { fontSize: 20, fontWeight: 900, color: "#0f172a", lineHeight: 1.2 },
  lightboxBody: { display: "flex", flexDirection: "column", gap: 14 },
  lightboxField: {
    background: "#f8fafc",
    border: "1px solid #eef0f3",
    borderRadius: 12,
    padding: "10px 12px",
  },
  lightboxLabel: {
    fontSize: 11,
    fontWeight: 900,
    letterSpacing: 0.6,
    textTransform: "uppercase",
    color: "#64748b",
    marginBottom: 4,
  },
  lightboxValue: { fontSize: 14, fontWeight: 600, color: "#0f172a", lineHeight: 1.5 },
  lightboxCoords: { fontSize: 12, fontWeight: 700, color: "#94a3b8" },
  flowOverlay: {
    position: "absolute",
    inset: 0,
    background: "#f8fafc",
    zIndex: 7,
    display: "flex",
    flexDirection: "column",
  },
  flowBar: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    padding: "10px 14px",
    background: "#0f172a",
    color: "#fff",
    flexShrink: 0,
  },
  flowScroll: { flex: 1, overflow: "auto", padding: 16 },
  lightboxClose: {
    position: "absolute",
    top: 12,
    right: 12,
    width: 40,
    height: 40,
    borderRadius: 999,
    border: "none",
    background: "rgba(15,23,42,0.55)",
    color: "#fff",
    fontSize: 18,
    fontWeight: 900,
    cursor: "pointer",
    zIndex: 2,
  },
  overlay: {
    position: "absolute",
    inset: 0,
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    color: "#fff",
    fontWeight: 800,
    background: "rgba(0,0,0,0.45)",
    zIndex: 5,
    padding: 24,
    textAlign: "center",
  },
  card: { margin: 24, padding: 20, background: "#fff", borderRadius: 14, maxWidth: 680 },
  h2: { fontSize: 18, fontWeight: 900, marginBottom: 8, color: "#0f172a" },
  p: { color: "#334155", lineHeight: 1.6, fontSize: 14 },
  pre: {
    background: "#0f172a",
    color: "#e2e8f0",
    padding: "10px 12px",
    borderRadius: 10,
    overflowX: "auto",
    fontSize: 13,
  },
};
