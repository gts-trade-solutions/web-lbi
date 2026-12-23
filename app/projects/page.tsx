"use client";

import { toast } from "../../components/Toast";
import { confirmDialog } from "../../components/ConfirmDialog";
import React, { useEffect, useMemo, useRef, useState } from "react";
import { useRouter } from "next/navigation";
import * as XLSX from "xlsx";
import { downloadProjectsCSV } from "../../lib/download";

type ProjectRow = {
  id: string;
  user_id?: string | null;
  name?: string | null;
  title?: string | null;
  project_name?: string | null;
  description?: string | null;
  created_at?: string | null;
  updated_at?: string | null;
  last_modified_by?: string | null;
  created_by?: string | null;
  deleted_at?: string | null;
  deleted_by?: string | null;
};

// The year a project belongs to, taken from the date the list already
// shows. Returns "" when there is no usable date, so those projects can be
// gathered under a choice of their own instead of vanishing from every year.
function projectYear(p: ProjectRow): string {
  const raw = (p as unknown as { created_at?: unknown })?.created_at;
  if (raw === null || typeof raw === "undefined" || raw === "") return "";
  const d = raw instanceof Date ? raw : new Date(String(raw));
  const t = d.getTime();
  if (!Number.isFinite(t)) return "";
  const y = d.getFullYear();
  // Anything outside this range is a broken date, not a real year.
  return y >= 1990 && y <= 2200 ? String(y) : "";
}

// One match returned by the smart "find a report" search (/api/search).
type SmartHit = {
  id: string;
  name: string;
  source?: string | null;
  status?: string | null;
  from: string;
  to: string;
  points: number;
  years: string;
  red: number;
  amber: number;
  green: number;
  keyObstacles: string[];
  matchedPlaces: string[];
  /** Where the words were found - the name, the other details, or the points. */
  matchedIn?: "name" | "details" | "points";
  score: number;
  summaryLine: string;
};

// Route-coverage mode: a report that covers part of the searched corridor.
type SmartSegment = {
  id: string;
  name: string;
  source?: string | null;
  status?: string | null;
  from: string;
  to: string;
  points: number;
  onRoutePoints: number;
  tStart: number;
  tEnd: number;
  coveragePct: number;
  years: string;
  red: number;
};
// A stretch of the corridor with no survey yet.
type SmartGap = { pctStart: number; pctEnd: number; fromLabel: string; toLabel: string };
type SmartCorridor = {
  from: { label: string; lat: number; lng: number };
  to: { label: string; lat: number; lng: number };
  km: number;
};

/**
 * One search result. Lifted out of the results list so the projects NAMED
 * for a route can be shown in the same shape under a route's coverage,
 * instead of the two lists drifting apart.
 */
function SmartResultCard({ h, onOpen }: { h: SmartHit; onOpen: () => void }) {
  const route = h.from && h.to ? `${h.from} → ${h.to}` : h.from || h.to || h.name;
  const isImported = h.source === "imported";
  const isFinished = String(h.status || "").toLowerCase() === "finished";
  return (
    <div
      style={styles.smartResult}
      role="button"
      tabIndex={0}
      onClick={onOpen}
      onKeyDown={(e) => {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          onOpen();
        }
      }}
    >
      <div style={styles.smartResultMain}>
        <div style={styles.smartRoute}>{route}</div>
        <div style={styles.smartResultName}>{h.name}</div>
        <div style={styles.smartSummaryLine}>
          {h.points ? `${h.points} point${h.points === 1 ? "" : "s"}` : "No points yet"}
          {h.years ? ` · ${h.years}` : ""}
          {h.red ? ` · ${h.red} difficult` : ""}
          {h.amber ? ` · ${h.amber} medium` : ""}
        </div>
        {h.keyObstacles.length ? (
          <div style={styles.smartObstacles}>
            <span style={styles.smartObstaclesLabel}>Key obstacles:</span>
            {h.keyObstacles.map((c) => (
              <span key={c} style={styles.smartChip}>{c}</span>
            ))}
          </div>
        ) : null}
        {h.matchedPlaces.length ? (
          <div style={styles.smartMatched}>
            {h.matchedIn === "name"
              ? "Matched in the project name: "
              : h.matchedIn === "details"
              ? "Matched in the project details: "
              : "Matched: "}
            {h.matchedPlaces.map((m) => (
              <span key={m} style={styles.smartMatchChip}>{m}</span>
            ))}
          </div>
        ) : null}
      </div>
      <div style={styles.smartResultSide}>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", justifyContent: "flex-end" }}>
          {isImported ? (
            <span style={{ ...styles.smartTag, background: "#FEF3C7", color: "#92400E" }}>📄 Imported</span>
          ) : (
            <span style={{ ...styles.smartTag, background: "#DCFCE7", color: "#166534" }}>📱 App</span>
          )}
          {isFinished ? (
            <span style={{ ...styles.smartTag, background: "#E5E7EB", color: "#374151" }}>✓ Finished</span>
          ) : null}
        </div>
        <span style={styles.smartOpenBtn}>Open report →</span>
      </div>
    </div>
  );
}

type ParsedPointRow = {
  point_key: string;
  latitude: number | null;
  longitude: number | null;
  category: string;
  normalizedCategory?: string | null;
  description?: string | null;
  difficulty?: string | null;
  remarks_action?: string | null;
};

type ParsedImageMapRow = {
  file_name: string;
  point_key: string | null;
  image_key?: string | null;
};

type ParsedCombinedRow = {
  point_key: string;
  // null when the row has no GPS — such rows are still imported/edited so a
  // no-GPS report isn't dropped.
  latitude: number | null;
  longitude: number | null;
  category: string;
  description?: string | null;
  file_name?: string | null;
  image_key?: string | null;
  difficulty?: string | null;
  remarks_action?: string | null;
};

type ImportSummary = {
  pointsRead: number;
  reportsCreatedOrUsed: number;
  imagesSelected: number;
  imagesUploaded: number;
  photosInserted: number;
  // Optional fields populated when the bulk-import API also performed a
  // server-side S3 lookup. Older callers ignore these.
  photosMatchedServer?: number;
  photosMissingServer?: number;
  photosMissingSamples?: string[];
  s3IndexSize?: number;
  totalPhotosResolved?: number;
  masterRowsReferencingImages?: number;
  reportsInserted?: number;
  reportsUpdated?: number;
  noGpsImages: string[];
  missingFilesInUpload: string[];
  extraFilesNotInMap: string[];
  errors: string[];
  duplicateSelectedImages: string[];
  duplicateMappingFiles: string[];
  missingPointKeysInPointsCsv: string[];
  invalidCategories: string[];
};

const CATEGORY_OPTIONS = [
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

const CATEGORY_ALIAS_MAP: Record<string, string> = {
  "footpath bridge": "Footpath Bridge",
  "footpathbridge": "Footpath Bridge",
  "foot bridge": "Footpath Bridge",
  "pedestrian bridge": "Footpath Bridge",

  "low tension cable": "Low Tension Cable",
  "low tension cables": "Low Tension Cable",
  "lt cable": "Low Tension Cable",
  "lt cables": "Low Tension Cable",
  "lt line": "Low Tension Cable",
  "lt lines": "Low Tension Cable",

  "high tension cable": "High Tension Cable",
  "high tension cables": "High Tension Cable",
  "ht cable": "High Tension Cable",
  "ht cables": "High Tension Cable",
  "ht line": "High Tension Cable",
  "ht lines": "High Tension Cable",

  "towerline cable": "Towerline Cable",
  "towerline cables": "Towerline Cable",
  "tower line cable": "Towerline Cable",
  "tower line cables": "Towerline Cable",

  "take diversion": "Take Diversion",
  diversion: "Take Diversion",
  diversions: "Take Diversion",
  "take diversions": "Take Diversion",

  towerline: "Towerline",
  "tower line": "Towerline",
  "tower lines": "Towerline",
  "transmission tower": "Towerline",

  "underpass bridge": "Underpass Bridge",
  underpass: "Underpass Bridge",
  "under bridge": "Underpass Bridge",

  "tree branches": "Tree Branches",
  "tree branch": "Tree Branches",
  branches: "Tree Branches",
  tree: "Tree Branches",

  bridge: "Bridge",
  bridges: "Bridge",
  flyover: "Bridge",

  "petrol bunk": "Petrol bunk",
  "petrol bunks": "Petrol bunk",
  "petrol pump": "Petrol bunk",
  "fuel station": "Petrol bunk",
  "fuel bunk": "Petrol bunk",

  signboard: "Signboard",
  signboards: "Signboard",
  "sign board": "Signboard",
  "sign boards": "Signboard",
  "road sign": "Signboard",

  "electric sign board": "Electric Sign Board",
  "electric signboard": "Electric Sign Board",
  "electric sign boards": "Electric Sign Board",
  "electrical sign board": "Electric Sign Board",
  "illuminated sign board": "Electric Sign Board",

  "camera pole": "Camera Pole",
  "camera poles": "Camera Pole",
  "cctv pole": "Camera Pole",
  "surveillance pole": "Camera Pole",

  "toll plaza": "Toll Plaza",
  "toll plazas": "Toll Plaza",
  toll: "Toll Plaza",

  "junction left": "Junction left",
  "left junction": "Junction left",
  "left turn junction": "Junction left",
  "left turn": "Junction left",

  bend: "Bend",
  bends: "Bend",
  curve: "Bend",
  curves: "Bend",

  "junction right": "Junction right",
  "right junction": "Junction right",
  "right turn junction": "Junction right",
  "right turn": "Junction right",
};

function normalizeHeader(h: string) {
  return h.trim().toLowerCase().replace(/\s+/g, "_");
}

function detectDelimiter(line: string) {
  return line.includes("\t") ? "\t" : ",";
}

function stripBom(text: string) {
  return text.replace(/^\uFEFF/, "");
}

function splitDelimitedLine(line: string, delim: string) {
  const out: string[] = [];
  let cur = "";
  let inQuotes = false;

  for (let i = 0; i < line.length; i++) {
    const ch = line[i];

    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }

    if (ch === delim && !inQuotes) {
      out.push(cur.trim());
      cur = "";
      continue;
    }

    cur += ch;
  }

  out.push(cur.trim());
  return out;
}

function normalizeCategoryName(input: string) {
  const raw = String(input || "").trim();
  if (!raw) return "Unknown";

  const lowered = raw
    .toLowerCase()
    .replace(/[_-]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  const exact = CATEGORY_OPTIONS.find((x) => x.toLowerCase() === lowered);
  if (exact) return exact;

  return CATEGORY_ALIAS_MAP[lowered] || raw;
}

function normalizeDifficulty(input: string) {
  return String(input || "").trim() || "green";
}

function parseCSVLike(text: string) {
  const raw = stripBom(text).replace(/\r/g, "").trim();
  if (!raw) return { headers: [] as string[], rows: [] as string[][] };

  const lines = raw.split("\n").filter((l) => l.trim());
  if (!lines.length) return { headers: [] as string[], rows: [] as string[][] };

  const delim = detectDelimiter(lines[0]);
  const headers = splitDelimitedLine(lines[0], delim).map((h) => normalizeHeader(h));
  const rows = lines
    .slice(1)
    .map((ln) => splitDelimitedLine(ln, delim).map((c) => c.trim()));

  return { headers, rows };
}

function colIndex(headers: string[], names: string[]) {
  for (const n of names) {
    const idx = headers.indexOf(n);
    if (idx >= 0) return idx;
  }
  return -1;
}

function isExcelFile(file: File) {
  const name = file.name.toLowerCase();
  return name.endsWith(".xlsx") || name.endsWith(".xls");
}

function parseNEToDecimalDecimalPart(value: string, kind: "lat" | "lon"): number | null {
  const raw = String(value || "")
    .replace(/\r/g, " ")
    .replace(/\n/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  if (!raw) return null;

  const regex =
    kind === "lat"
      ? /^([NS])\s*(\d{1,3}(?:\.\d+)?)$/i
      : /^([EW])\s*(\d{1,3}(?:\.\d+)?)$/i;

  const m = raw.match(regex);
  if (!m) return null;

  const dir = m[1].toUpperCase();
  let num = Number(m[2]);
  if (!Number.isFinite(num)) return null;

  if (dir === "S" || dir === "W") num = -num;
  return num;
}

function parseSeparateDMPart(value: string, kind: "lat" | "lon"): number | null {
  const raw = String(value || "")
    .replace(/\r/g, " ")
    .replace(/\n/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  if (!raw) return null;

  const regex =
    kind === "lat"
      ? /^([NS])\s*(\d{1,3})\s+(\d{1,2}(?:\.\d+)?)$/i
      : /^([EW])\s*(\d{1,3})\s+(\d{1,2}(?:\.\d+)?)$/i;

  const m = raw.match(regex);
  if (!m) return null;

  const dir = m[1].toUpperCase();
  const deg = Number(m[2]);
  const min = Number(m[3]);

  if (!Number.isFinite(deg) || !Number.isFinite(min)) return null;

  let valueNum = deg + min / 60;
  if (dir === "S" || dir === "W") valueNum = -valueNum;
  return valueNum;
}

// Robust coordinate parser. Reads every GPS format the survey files mix:
//   • plain decimal            26.878483   (and dirty "26.878483," with junk)
//   • degrees + decimal minutes N24 16.368  /  E72 29.293
//   • degrees-minutes-seconds   26° 3'49.42"N  (hemisphere letter at EITHER end)
// The hemisphere letter (N/S/E/W) sets the sign; S and W are negative. When no
// letter is present, a leading minus on the number is honoured. `kind` is kept
// for signature compatibility but no longer needed (the letter disambiguates).
function parseSingleCoordinate(value: string, _kind: "lat" | "lon"): number | null {
  let raw = String(value || "").trim();
  if (!raw) return null;
  // Strip surrounding quotes and stray leading/trailing commas or spaces.
  raw = raw.replace(/^[\s"',]+|[\s"',]+$/g, "").trim();
  if (!raw) return null;

  let sign = 1;
  const dirMatch = raw.match(/[NSEW]/i);
  if (dirMatch) {
    const d = dirMatch[0].toUpperCase();
    if (d === "S" || d === "W") sign = -1;
    raw = raw.replace(/[NSEW]/gi, " ");
  }

  // Split into numeric tokens on °, ', ", and whitespace → [deg, min?, sec?].
  const nums = raw
    .replace(/[°'"′″]/g, " ")
    .split(/\s+/)
    .map((s) => s.trim())
    .filter((s) => s !== "" && Number.isFinite(Number(s)))
    .map(Number);
  if (!nums.length) return null;

  const deg = Math.abs(nums[0]);
  let dec: number;
  if (nums.length === 1) dec = deg;
  else if (nums.length === 2) dec = deg + nums[1] / 60;
  else dec = deg + nums[1] / 60 + nums[2] / 3600;

  if (dirMatch) dec = sign * dec;
  else if (nums[0] < 0) dec = -dec;

  return Number.isFinite(dec) ? dec : null;
}

function haversineKm(lat1: number, lon1: number, lat2: number, lon2: number) {
  const toRad = (v: number) => (v * Math.PI) / 180;
  const R = 6371;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a =
    Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRad(lat1)) *
      Math.cos(toRad(lat2)) *
      Math.sin(dLon / 2) *
      Math.sin(dLon / 2);
  return 2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

/** One leg of the route: how long it is, and whether the road was measured. */
type RouteLeg = { km: number; routed: boolean };

/**
 * The road distance of every leg of a route, in one go.
 *
 * This used to ask a free public demo server for ONE LEG AT A TIME - three
 * hundred requests in a burst for a long route - and whenever that server
 * refused, the leg quietly became a straight line. One KM column then held
 * road distances for some legs and crow-flies distances for others, with
 * nothing to tell them apart, and the total read short against Google.
 *
 * The whole route now goes to our own server in one request, which measures
 * it with this project's OpenRouteService key - the same one that draws the
 * road line in the GPX. Any leg that truly cannot be routed comes back
 * marked, and the person importing is told how many.
 */
async function fetchRouteLegs(
  points: Array<[number, number] | null>,
  headers: Record<string, string>
): Promise<{
  legs: RouteLeg[];
  straightLegs: number;
  measurableLegs: number;
  detail: string;
  code: string;
}> {
  const straightLine = (): RouteLeg[] => {
    const out: RouteLeg[] = [];
    for (let i = 1; i < points.length; i += 1) {
      const a = points[i - 1];
      const b = points[i];
      out.push({ km: a && b ? haversineKm(a[0], a[1], b[0], b[1]) : 0, routed: false });
    }
    return out;
  };
  const measurable = () => {
    let n = 0;
    for (let i = 1; i < points.length; i += 1) if (points[i - 1] && points[i]) n += 1;
    return n;
  };
  if (points.length < 2) {
    return { legs: [], straightLegs: 0, measurableLegs: 0, detail: "", code: "OK" };
  }

  try {
    const res = await fetch("/api/route-distance", {
      method: "POST",
      credentials: "include",
      headers: { "Content-Type": "application/json", ...headers },
      body: JSON.stringify({ coordinates: points }),
    });
    const data = await res.json().catch(() => null);
    if (!res.ok || !Array.isArray(data?.legs) || data.legs.length !== points.length - 1) {
      const legs = straightLine();
      return {
        legs,
        straightLegs: measurable(),
        measurableLegs: measurable(),
        detail: String(data?.error || data?.detail || `HTTP ${res.status}`),
        code: String(data?.code || "FAILED"),
      };
    }
    const legs: RouteLeg[] = data.legs.map((l: any) => ({
      km: Number(l?.km) || 0,
      routed: l?.routed === true,
    }));
    return {
      legs,
      straightLegs: Number(data.straightLegs) || 0,
      measurableLegs: Number(data.measurableLegs) || measurable(),
      detail: String(data.detail || ""),
      code: String(data.code || "OK"),
    };
  } catch (e: any) {
    const legs = straightLine();
    return {
      legs,
      straightLegs: measurable(),
      measurableLegs: measurable(),
      detail: e?.message || "could not reach the server",
      code: "FAILED",
    };
  }
}

async function readWorkbookRows(file: File): Promise<string[][]> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });

  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) return [];

  const sheet = workbook.Sheets[firstSheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: false,
    defval: "",
  }) as any[][];

  return rows.map((row) => row.map((cell) => String(cell ?? "").trim()));
}

async function readTextFile(file: File): Promise<string> {
  if (!file) throw new Error("No file selected.");

  try {
    return await file.text();
  } catch {
    return await new Promise((resolve, reject) => {
      try {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ""));
        reader.onerror = () =>
          reject(
            new Error(
              `Failed to read file "${file.name}". Please re-select the file from a normal local folder and try again.`
            )
          );
        reader.readAsText(file);
      } catch (err: any) {
        reject(
          new Error(
            `Failed to read file "${file.name}". ${err?.message || String(err)}`
          )
        );
      }
    });
  }
}

async function readStructuredFile(file: File) {
  if (isExcelFile(file)) {
    const rows = await readWorkbookRows(file);
    if (!rows.length) return { headers: [] as string[], rows: [] as string[][] };

    const headers = rows[0].map((h) => normalizeHeader(String(h || "")));
    const dataRows = rows
      .slice(1)
      .filter((r) => r.some((c) => String(c || "").trim() !== ""))
      .map((r) => r.map((c) => String(c || "").trim()));

    return { headers, rows: dataRows };
  }

  const text = await readTextFile(file);
  return parseCSVLike(text);
}

async function parseCombinedFile(file: File): Promise<ParsedCombinedRow[]> {
  const { headers, rows } = await readStructuredFile(file);
  if (!headers.length) return [];

  const iKey = colIndex(headers, ["point_key", "point", "seq", "key"]);
  const iLat = colIndex(headers, ["latitude", "lat"]);
  const iLon = colIndex(headers, ["longitude", "lon", "lng"]);
  // Combined "lat, long" column — both coordinates in ONE cell.
  const iPair = colIndex(headers, [
    "lat_long",
    "latlong",
    "lat,_long",
    "lat_lng",
    "latlng",
    "lat/long",
    "coordinates",
    "coords",
    "gps",
    "location",
  ]);
  const iCat = colIndex(headers, ["category", "report_category"]);
  const iDesc = colIndex(headers, ["description", "report_description", "desc", "observations"]);
  // Spec: support every filename column alias the master file may carry
  // so a customer's column heading (e.g. "photo", "image_file") still
  // resolves to the row's image filename.
  const iFile = colIndex(headers, [
    "file_name",
    "filename",
    "file",
    "name",
    "image",
    "image_name",
    "photo",
    "photo_name",
    "image_file",
    "photo_file",
  ]);
  // Spec: image_key column may also be labelled photo_key.
  const iImgKey = colIndex(headers, [
    "image_key",
    "imagekey",
    "img_key",
    "imgkey",
    "photo_key",
    "photokey",
  ]);
  const iAction = colIndex(headers, [
    "action",
    "actions",
    "difficulty",
    "route_difficulty",
    "remarks_action",
    "remarks/action",
    "remarks_/_action",
    "vehicle_movement",
    "movement",
    "remarks_action_status",
  ]);

  if (iKey < 0 || iCat < 0 || ((iLat < 0 || iLon < 0) && iPair < 0)) {
    throw new Error(
      'Master file must include columns: point_key, category, and either latitude + longitude or one combined "lat, long" column'
    );
  }

  const out: ParsedCombinedRow[] = [];

  for (const r of rows) {
    const point_key = (r[iKey] ?? "").trim();
    if (!point_key) continue;

    let latitude: number | null = null;
    let longitude: number | null = null;
    if (iLat >= 0 && iLon >= 0) {
      latitude = parseSingleCoordinate((r[iLat] ?? "").trim(), "lat");
      longitude = parseSingleCoordinate((r[iLon] ?? "").trim(), "lon");
    }
    if ((!Number.isFinite(latitude) || !Number.isFinite(longitude)) && iPair >= 0) {
      const pair = parseLatLongCell((r[iPair] ?? "").trim());
      latitude = pair.lat;
      longitude = pair.lon;
    }

    if (!Number.isFinite(latitude) || !Number.isFinite(longitude)) continue;

    const rawAction = iAction >= 0 ? (r[iAction] ?? "").trim() : "";

    out.push({
      point_key,
      latitude: latitude as number,
      longitude: longitude as number,
      category: normalizeCategoryName((r[iCat] ?? "").trim()),
      description: iDesc >= 0 ? ((r[iDesc] ?? "").trim() || null) : null,
      file_name: iFile >= 0 ? ((r[iFile] ?? "").trim() || null) : null,
      image_key: iImgKey >= 0 ? ((r[iImgKey] ?? "").trim() || null) : null,
      difficulty: normalizeDifficulty(rawAction),
      remarks_action: rawAction || null,
    });
  }

  return out;
}

// ========= WEB GRID (type the master data in the browser instead of Excel) =========
// One editable row of the in-web bulk grid. All values are strings exactly as
// typed; parseGridRows() applies the SAME normalization as parseCombinedFile,
// so grid entry and Excel upload feed the import pipeline identically.
type BulkGridRow = {
  point_key: string;
  latlong: string; // ONE cell: "22.52518, 88.30578" (also N/E and deg-min formats)
  category: string;
  description: string;
  action: string; // difficulty (green/yellow/red) and/or remarks text
  file_name: string; // optional image filename(s), comma-separated like Excel
};

const GRID_COLUMNS: Array<{ key: keyof BulkGridRow; label: string; width: number }> = [
  { key: "point_key", label: "point_key", width: 80 },
  { key: "latlong", label: "lat, long (one cell)", width: 210 },
  { key: "category", label: "category", width: 170 },
  { key: "description", label: "description", width: 260 },
  { key: "action", label: "action / difficulty", width: 140 },
  { key: "file_name", label: "file_name (optional)", width: 180 },
];

function emptyGridRow(): BulkGridRow {
  return {
    point_key: "",
    latlong: "",
    category: "",
    description: "",
    action: "",
    file_name: "",
  };
}

// Split one "lat, long" cell into coordinates. Accepts "22.5, 88.3",
// "22.5 88.3", "N22.5 E88.3", "N 22 30.5, E 88 18.2" (deg-min) and
// semicolon separators — every format parseSingleCoordinate understands.
function parseLatLongCell(value: string): { lat: number | null; lon: number | null } {
  const raw = String(value || "").trim();
  if (!raw) return { lat: null, lon: null };

  let parts = raw.split(/[,;]+/).map((s) => s.trim()).filter(Boolean);
  if (parts.length === 1) parts = raw.split(/\s+/).map((s) => s.trim()).filter(Boolean);
  // "N 22.5 E 88.3" style: rejoin direction letters with their numbers.
  if (parts.length === 4 && /^[NS]$/i.test(parts[0]) && /^[EW]$/i.test(parts[2])) {
    parts = [`${parts[0]}${parts[1]}`, `${parts[2]}${parts[3]}`];
  }
  if (parts.length !== 2) return { lat: null, lon: null };
  return {
    lat: parseSingleCoordinate(parts[0], "lat"),
    lon: parseSingleCoordinate(parts[1], "lon"),
  };
}

// Standard description texts per category — offered as a dropdown in the
// grid's description cell so the operator picks instead of typing. Trailing
// spaces are intentional: the measured value is typed right after. Keys are
// lowercase canonical category names (after normalizeCategoryName).
const DESCRIPTION_TEMPLATES: Record<string, string[]> = {
  "low tension cable": ["Low tension cable cross above the road height is "],
  "high tension cable": ["High tension cable cross above the road height is "],
  "tree branches": ["Tree branches crossing above the road height is "],
  signboard: ["Signboard crossing above the road Height is "],
  "side signboard": ["Side Signboard crossing above the road Height is "],
  "electric sign board": ["Signboard crossing above the road Height is "],
  "camera pole": ["Camera Pole crossing above the road Height is "],
  "signal pole": ["Signal Pole Crossing above the road height is "],
  "towerline cable": ["Tower line cross above the road height is "],
  towerline: ["Tower line cross above the road height is "],
  "railway level crossing": ["Railway Barrier Height is m, Railway Crossing Cable Height is "],
  "take diversion": ["Take diversion Due to road work under Progress"],
  "toll plaza": ["Toll Plaza, Height is , Width is "],
  "underpass bridge": ["Underpass bridge crossing above the road height is "],
  "footpath bridge": ["Footpath Bridge crossing above the road height is "],
  parking: ["Parking place is available on LHS", "Parking place is available on RHS"],
  "petrol bunk": ["Petrol Bunk available in LHS", "Petrol Bunk available in RHS"],
  tunnel: ["Tunnel crossing above the road height is "],
  bridge: [
    "Bridge,\nspans of m length each,\n•i – beams girder structure,\n•No of beams – 4,\n•Width is 0.5m,\n•Height is 1.5m,\n•Road width is m,\n•Side wall height is 1m on both sides",
    "Bridge,\nspan of m length,\n•RCC Box slab structure\n•Width is 0.6m,\nRoad width is m.\nSide wall height is 1m on both sides",
  ],
};

// Templates for the row's category; unknown/empty category offers them all.
function descriptionTemplatesFor(category: string): string[] {
  const key = normalizeCategoryName(String(category || "")).toLowerCase().trim();
  const exact = DESCRIPTION_TEMPLATES[key];
  if (exact?.length) return exact;
  return Object.values(DESCRIPTION_TEMPLATES).flat();
}

// Every known template string (trimmed) — used to tell "still a default
// template" apart from a description the operator actually typed.
const ALL_DESCRIPTION_TEMPLATES = new Set(
  Object.values(DESCRIPTION_TEMPLATES)
    .flat()
    .map((s) => s.trim())
);

// When a row's category is set/changed, auto-fill the description with that
// category's standard template — but ONLY if the operator hasn't typed their
// own description yet (cell is empty, or still holds a known template). This
// never overwrites a real, edited description.
function descriptionForCategory(currentDescription: string, category: string): string {
  const cur = String(currentDescription || "").trim();
  const stillDefault = cur === "" || ALL_DESCRIPTION_TEMPLATES.has(cur);
  if (!stillDefault) return currentDescription;
  const key = normalizeCategoryName(String(category || "")).toLowerCase().trim();
  const exact = DESCRIPTION_TEMPLATES[key];
  return exact && exact.length ? exact[0] : currentDescription;
}

// localStorage key for the web-grid draft (auto-saved while typing).
const GRID_DRAFT_KEY = "bulk_grid_draft_v1";

// Restore a draft row defensively; also migrates drafts saved before the
// latitude/longitude columns were merged into one "lat, long" cell.
function draftToGridRow(x: any): BulkGridRow {
  const legacyPair = [x?.latitude, x?.longitude]
    .map((v) => String(v ?? "").trim())
    .filter(Boolean)
    .join(", ");
  return {
    point_key: String(x?.point_key ?? ""),
    latlong: String(x?.latlong ?? "").trim() || legacyPair,
    category: String(x?.category ?? ""),
    description: String(x?.description ?? ""),
    action: String(x?.action ?? ""),
    file_name: String(x?.file_name ?? ""),
  };
}

function parseGridRows(rows: BulkGridRow[]): ParsedCombinedRow[] {
  const out: ParsedCombinedRow[] = [];
  for (const r of rows) {
    const point_key = r.point_key.trim();
    if (!point_key) continue;

    const { lat, lon } = parseLatLongCell(r.latlong);
    const hasCoords = Number.isFinite(lat) && Number.isFinite(lon);

    const category = normalizeCategoryName(r.category.trim());
    const description = r.description.trim();
    const rawAction = r.action.trim();
    const fileName = r.file_name.trim();

    // Keep a row that has a point number AND at least one other value — even
    // with NO GPS — so no-GPS reports can be edited/added in the grid instead
    // of being silently dropped. A point number with nothing else is skipped
    // (a stray/leftover row).
    if (!hasCoords && !category && !description && !rawAction && !fileName) continue;

    out.push({
      point_key,
      latitude: hasCoords ? (lat as number) : null,
      longitude: hasCoords ? (lon as number) : null,
      category,
      description: description || null,
      file_name: fileName || null,
      image_key: null,
      difficulty: normalizeDifficulty(rawAction),
      remarks_action: rawAction || null,
    });
  }
  return out;
}

async function getImageSize(
  file: File
): Promise<{ width: number | null; height: number | null }> {
  try {
    const bmp = await createImageBitmap(file);
    const width = bmp.width ?? null;
    const height = bmp.height ?? null;
    bmp.close?.();
    return { width, height };
  } catch {
    return { width: null, height: null };
  }
}

// Replaces the old Supabase Storage uploader. Posts the file (and reportId)
// to /api/upload — the route streams to S3 and ALSO inserts a row into
// report_photos in the same transaction, so callers do NOT need a second
// /api/reports/[id]/photos call. Reuses session cookies for auth.
async function uploadFileToS3(args: {
  file: File;
  reportId: string;
  width?: number | null;
  height?: number | null;
  pointKey?: string | null;
  imageKey?: string | null;
  projectId?: string | null;
  fileName?: string | null;
}) {
  // Spec Part 2: log BEFORE the request so we can correlate the upload
  // attempt with whatever /api/upload reports back.
  console.log("[bulk] calling /api/upload", {
    projectId: args.projectId || null,
    reportId: args.reportId,
    pointKey: args.pointKey || null,
    imageKey: args.imageKey || null,
    fileName: args.fileName || args.file.name,
  });
  const fd = new FormData();
  fd.append("file", args.file);
  fd.append("reportId", args.reportId);
  if (args.width != null) fd.append("width", String(args.width));
  if (args.height != null) fd.append("height", String(args.height));
  if (args.pointKey) fd.append("pointKey", String(args.pointKey));
  if (args.imageKey) fd.append("imageKey", String(args.imageKey));
  if (args.projectId) fd.append("projectId", String(args.projectId));
  // fileName is sent so the server has the original (unsanitised) name
  // even if the multipart filename gets mangled by an intermediate proxy.
  fd.append("fileName", String(args.fileName || args.file.name));

  // Send the bearer token too (not just the cookie) so uploads still auth when
  // the cookie is missing (privacy settings / SameSite), matching every other
  // write call.
  const token =
    typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
  const res = await fetch("/api/upload", {
    method: "POST",
    body: fd,
    credentials: "include",
    headers: token ? { Authorization: `Bearer ${token}` } : {},
  });
  if (!res.ok) {
    const txt = await res.text().catch(() => "");
    throw new Error(`/api/upload ${res.status}: ${txt || res.statusText}`);
  }
  const json = (await res.json()) as {
    url: string;
    key: string;
    fileName?: string;
    reportPhoto?: {
      saved: boolean;
      reason?: string;
      verifiedCount?: number;
      verifiedRows?: Array<Record<string, unknown>>;
      verifiedProjectId?: string | null;
    };
  };
  return { path: json.key, publicUrl: json.url, fileName: json.fileName, reportPhoto: json.reportPhoto };
}

async function mapLimit<T>(
  items: T[],
  limit: number,
  worker: (item: T, index: number) => Promise<void>
) {
  let nextIndex = 0;

  async function runner() {
    while (true) {
      const i = nextIndex++;
      if (i >= items.length) return;
      await worker(items[i], i);
    }
  }

  await Promise.all(Array.from({ length: Math.max(1, limit) }, () => runner()));
}

function getDuplicates(values: string[]) {
  const seen = new Set<string>();
  const dup = new Set<string>();

  for (const v of values) {
    const key = v.trim();
    if (!key) continue;
    if (seen.has(key)) dup.add(key);
    else seen.add(key);
  }

  return Array.from(dup).sort((a, b) => a.localeCompare(b));
}


/**
 * Spec-mandated multi-image splitter. A single Excel cell may carry
 * `IMG_001.jpg, IMG_002.jpg, IMG_003.jpg` for one observation row.
 * This helper splits on comma, trims, and drops empty entries so the
 * downstream uploader can iterate every filename and insert a separate
 * `report_photos` row for each.
 */
function splitMultiImageRefs(value: unknown): string[] {
  return String(value || "")
    .split(",")
    .map((v) => v.trim())
    .filter(Boolean);
}

/**
 * Spec-mandated normalisation for matching master-file `file_name` against
 * uploaded image filenames. trim → URI-decode → strip folder path → lowercase.
 * Returns "" for empty/invalid input so callers can use the result as a Map
 * key without false-positive matches.
 */
function normalizeFileName(value: unknown): string {
  if (!value) return "";
  let v = String(value);
  try {
    v = decodeURIComponent(v);
  } catch {
    // ignore malformed percent escapes
  }
  return (
    v
      .trim()
      .replace(/\\/g, "/")
      .split("/")
      .pop()
      ?.trim()
      .toLowerCase() || ""
  );
}

function normalizeFileKey(value: string) {
  return String(value || "")
    .trim()
    .toLowerCase()
    .replace(/\\/g, "/")
    .split("/")
    .pop()
    ?.replace(/\s+/g, " ")
    .trim() || "";
}

// Filename without its extension ("IMG_001.webp" -> "img_001"). Lets a master
// row that says "IMG_001" or "IMG_001.jpg" match an uploaded "IMG_001.webp" —
// the user should never have to fix jpg/png/webp extensions by hand.
function fileNameStem(value: unknown): string {
  return normalizeFileName(value).replace(/\.[a-z0-9]{2,5}$/i, "");
}


export default function ProjectsPage() {
  const router = useRouter();

  const [projects, setProjects] = useState<ProjectRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [q, setQ] = useState("");
  // Year filter for the project list. "all" = every year; "none" = the
  // projects that carry no usable date at all, so they can still be found.
  const [yearFilter, setYearFilter] = useState<string>("all");
  const [exporting, setExporting] = useState(false);

  // ---- Smart "find a report" search (route-aware, searches inside points) ----
  const [smartQuery, setSmartQuery] = useState("");
  const [smartResults, setSmartResults] = useState<SmartHit[]>([]);
  const [smartLoading, setSmartLoading] = useState(false);
  const [smartError, setSmartError] = useState<string | null>(null);
  const [smartSearched, setSmartSearched] = useState(false);
  // Route-coverage mode (parts of a long route + combine into a new report).
  const [smartMode, setSmartMode] = useState<"simple" | "coverage">("simple");
  const [smartCorridor, setSmartCorridor] = useState<SmartCorridor | null>(null);
  const [smartSegments, setSmartSegments] = useState<SmartSegment[]>([]);
  const [smartGaps, setSmartGaps] = useState<SmartGap[]>([]);
  const [smartCoveredPct, setSmartCoveredPct] = useState(0);
  // Projects NAMED for the searched route that the corridor could not see:
  // their points carry no GPS, or they have no points yet. Listed under the
  // coverage so a search for a route never comes back without the project
  // that is called exactly that.
  const [smartNamed, setSmartNamed] = useState<SmartHit[]>([]);
  const [segSelected, setSegSelected] = useState<Record<string, boolean>>({});
  const [combineRouteName, setCombineRouteName] = useState("");
  const [combiningRoute, setCombiningRoute] = useState(false);

  const [lastModifiedMap, setLastModifiedMap] = useState<Record<string, string>>({});

  const [newOpen, setNewOpen] = useState(false);
  const [newName, setNewName] = useState("");
  const [newDesc, setNewDesc] = useState("");
  const [creating, setCreating] = useState(false);

  // Change-password dialog.
  const [pwOpen, setPwOpen] = useState(false);
  const [pwCurrent, setPwCurrent] = useState("");
  const [pwNew, setPwNew] = useState("");
  const [pwConfirm, setPwConfirm] = useState("");
  const [pwShow, setPwShow] = useState(false);
  const [pwBusy, setPwBusy] = useState(false);
  const [pwErr, setPwErr] = useState<string | null>(null);
  const [pwOk, setPwOk] = useState(false);

  const [editOpen, setEditOpen] = useState(false);
  const [editingProjectId, setEditingProjectId] = useState<string>("");
  const [editName, setEditName] = useState("");
  const [editDesc, setEditDesc] = useState("");

  // Combine projects: pick 2+ projects (in click order) → new merged project.
  const [combineOpen, setCombineOpen] = useState(false);
  const [combineSelected, setCombineSelected] = useState<string[]>([]);
  const [combineName, setCombineName] = useState("");
  // Per-project starting KM typed in the combine dialog (projectId -> text).
  const [combineStartKm, setCombineStartKm] = useState<Record<string, string>>({});
  const [combining, setCombining] = useState(false);
  const [savingEdit, setSavingEdit] = useState(false);
  const [deletingProjectId, setDeletingProjectId] = useState<string>("");
  const [finishingId, setFinishingId] = useState<string>("");

  const [binOpen, setBinOpen] = useState(false);
  const [trashed, setTrashed] = useState<ProjectRow[]>([]);
  const [trashLoading, setTrashLoading] = useState(false);
  const [trashError, setTrashError] = useState<string | null>(null);
  const [retentionDays, setRetentionDays] = useState(30);
  const [restoringId, setRestoringId] = useState<string>("");
  const [purgingId, setPurgingId] = useState<string>("");

  const [bulkOpen, setBulkOpen] = useState(false);
  const [bulkProjectId, setBulkProjectId] = useState<string>("");
  const [importing, setImporting] = useState(false);

  const [masterFile, setMasterFile] = useState<File | null>(null);
  const [imageFiles, setImageFiles] = useState<File[]>([]);

  // Bulk data entry mode: type/paste the data in an Excel-style grid right
  // in the browser (default), or upload an Excel master file.
  const [entryMode, setEntryMode] = useState<"file" | "grid">("grid");
  const [gridRows, setGridRows] = useState<BulkGridRow[]>(() =>
    Array.from({ length: 10 }, () => emptyGridRow())
  );
  const [gridSavedAt, setGridSavedAt] = useState<string>("");
  const [gridLoading, setGridLoading] = useState(false);

  // The project a restored draft belongs to. Used so the grid rows and the
  // selected project can never get out of sync (which used to let one project's
  // typed rows import into a DIFFERENT project after a reload).
  const draftProjectRef = useRef<string>("");

  // Restore the auto-saved grid draft once on load. The draft carries the
  // project id it was typed for, so we can re-select that project below and
  // never import into the wrong one. (Legacy drafts were a bare array.)
  useEffect(() => {
    try {
      const raw = localStorage.getItem(GRID_DRAFT_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw);
      const arr = Array.isArray(parsed) ? parsed : Array.isArray(parsed?.rows) ? parsed.rows : [];
      const draftProject = Array.isArray(parsed) ? "" : String(parsed?.projectId || "");
      const hasContent =
        Array.isArray(arr) &&
        arr.some((x) => x && Object.values(x).some((v) => String(v ?? "").trim() !== ""));
      if (hasContent) {
        setGridRows(arr.map(draftToGridRow));
        draftProjectRef.current = draftProject;
        // Pre-select the draft's project so the dropdown matches the rows; if
        // that project no longer exists, load() below validates and clears it.
        if (draftProject) setBulkProjectId(draftProject);
      }
    } catch {
      /* corrupt draft — start fresh */
    }
  }, []);

  // Auto-save the grid draft 2 seconds after the last edit, so typed data
  // survives a refresh or crash. Stored WITH the project id so rows never drift
  // onto another project. (Editing resets the 2 s timer.)
  useEffect(() => {
    const t = setTimeout(() => {
      try {
        localStorage.setItem(
          GRID_DRAFT_KEY,
          JSON.stringify({ projectId: bulkProjectId || "", rows: gridRows })
        );
        setGridSavedAt(new Date().toLocaleTimeString());
      } catch {
        /* storage full/blocked — typing continues, just no draft */
      }
    }, 2000);
    return () => clearTimeout(t);
  }, [gridRows, bulkProjectId]);

  // Clear the persisted grid draft (call after a successful import).
  const clearGridDraft = () => {
    try {
      localStorage.removeItem(GRID_DRAFT_KEY);
    } catch {
      /* ignore */
    }
    draftProjectRef.current = "";
  };

  // Load the selected project's EXISTING reports into the grid so they can be
  // edited (and new rows added) in the same Excel-style surface. On Run Import
  // the bulk API upserts by (project_id, point_key), so edited rows update the
  // existing reports in place and brand-new point_keys create new reports.
  // True when the grid has any non-empty cell (used to warn before replacing).
  const gridHasContent = () =>
    gridRows.some((r) => Object.values(r).some((v) => String(v ?? "").trim() !== ""));

  const loadProjectReportsIntoGrid = async (projectIdArg?: string) => {
    const pid = projectIdArg || bulkProjectId;
    if (!pid) return toast("Select a project first.");
    setGridLoading(true);
    try {
      const res = await fetch(
        `/api/projects/${encodeURIComponent(pid)}/reports?sort=asc`,
        { method: "GET", credentials: "include", headers: authHeaders() }
      );
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to load reports");
      const reports: any[] = Array.isArray(data?.reports) ? data.reports : [];
      if (!reports.length) {
        // Empty project: give a fresh grid ready for new reports.
        setGridRows(Array.from({ length: 10 }, () => emptyGridRow()));
        setEntryMode("grid");
        toast("This project has no reports yet — the grid is ready for you to add new ones.");
        return;
      }

      const rows: BulkGridRow[] = reports.map((r) => {
        const lat = r.loc_lat ?? r.latitude ?? "";
        const lon = r.loc_lon ?? r.longitude ?? "";
        const latlong = lat !== "" && lon !== "" ? `${lat}, ${lon}` : "";
        // Prefer the human remarks text; fall back to the difficulty colour.
        const action = String(r.remarks_action || r.difficulty || "").trim();
        return {
          point_key: String(r.point_key ?? "").trim(),
          latlong,
          category: String(r.category ?? "").trim(),
          description: String(r.description ?? "").trim(),
          action,
          file_name: "",
        };
      });
      // A couple of blank rows at the end so it's obvious where to add new ones.
      rows.push(emptyGridRow(), emptyGridRow());
      setGridRows(rows);
      setEntryMode("grid");
    } catch (e: any) {
      toast(e?.message || "Failed to load reports");
    } finally {
      setGridLoading(false);
    }
  };

  // Switch the selected project. In grid mode we reload that project's reports
  // straight into the grid (so "change project → grid changes"). If the grid
  // holds unsaved work, confirm before replacing it.
  const handleBulkProjectChange = async (newId: string) => {
    if (newId === bulkProjectId) return;
    if (entryMode === "grid" && gridHasContent()) {
      const ok = await confirmDialog(
        "Load this project's reports into the grid? Any unsaved changes in the grid will be replaced.",
        { title: "Replace grid?", confirmText: "Load" }
      );
      if (!ok) return;
    }
    setBulkProjectId(newId);
    setSummary(null);
    if (entryMode === "grid") {
      await loadProjectReportsIntoGrid(newId);
    }
  };

  // Create a brand-new project without leaving the bulk-import page, select it,
  // and give a fresh grid to start adding its reports.
  const createProjectInline = async () => {
    const name = window.prompt("New project name:");
    if (name == null) return;
    const trimmed = name.trim();
    if (!trimmed) return toast("Project name is required.");
    setGridLoading(true);
    try {
      const res = await fetch("/api/projects", {
        method: "POST",
        credentials: "include",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        body: JSON.stringify({ name: trimmed }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to create project");
      const newId = String(data?.project?.id || "").trim();
      await load();
      if (newId) setBulkProjectId(newId);
      setGridRows(Array.from({ length: 10 }, () => emptyGridRow()));
      setEntryMode("grid");
      setSummary(null);
      toast(`Project "${trimmed}" created. Add its reports in the grid, then Run Import.`);
    } catch (e: any) {
      toast(e?.message || "Failed to create project");
    } finally {
      setGridLoading(false);
    }
  };

  const masterInputRef = useRef<HTMLInputElement | null>(null);
  const imagesInputRef = useRef<HTMLInputElement | null>(null);
  const importDocxRef = useRef<HTMLInputElement | null>(null);
  const [importingDocx, setImportingDocx] = useState(false);
  // What the server is doing right now, for a big report that takes minutes.
  const [importProgress, setImportProgress] = useState("");
  // Old-report import must ask for the report's actual date/time — it is the
  // survey date on every point, which would otherwise be the import time.
  const [pendingImportFile, setPendingImportFile] = useState<File | null>(null);
  const [importDate, setImportDate] = useState<string>("");
  const pad2 = (n: number) => String(n).padStart(2, "0");
  const todayStr = () => {
    const d = new Date();
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  };

  // Convert an old survey report (Word .docx or PowerPoint .pptx) into a new
  // project. The server parses the report's tables + photos and creates the
  // project; then we open it so the user can review/fix in the grid.
  const importOldDocx = async (file: File, reportDate: string) => {
    setImportingDocx(true);
    try {
      const fd = new FormData();
      fd.append("file", file);
      if (reportDate) fd.append("reportDate", reportDate);
      setImportProgress("Uploading the file…");
      const res = await fetch("/api/projects/import-docx", {
        method: "POST",
        credentials: "include",
        headers: authHeaders(),
        body: fd,
      });
      const started = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(started?.detail || started?.error || "Import failed");

      // The server answers at once and keeps working. A 1000-page report takes
      // far longer than any single request may last, so we follow its progress
      // rather than holding a connection open and being cut off halfway.
      const jobId = String(started?.jobId || "");
      if (!jobId) throw new Error("The import did not start");
      let data: any = null;
      for (;;) {
        await new Promise((r) => setTimeout(r, 2000));
        const sres = await fetch(
          `/api/projects/import-docx?jobId=${encodeURIComponent(jobId)}`,
          { credentials: "include", headers: authHeaders() }
        );
        const job = await sres.json().catch(() => ({} as any));
        if (!sres.ok) throw new Error(job?.error || "Lost track of the import");
        if (job?.stage) {
          setImportProgress(
            job.total > 0 ? `${job.stage} — ${job.done} of ${job.total}` : job.stage
          );
        }
        if (job?.status === "done") { data = job.result || {}; break; }
        if (job?.status === "failed") throw new Error(job?.error || "Import failed");
      }
      await load();
      toast(
        `Imported "${data.projectName}"\n\n` +
          `Points: ${data.reportsCreated} (${data.withCoords} with GPS)\n` +
          `Photos: ${data.photosUploaded}` +
          (data.photosFailed ? ` (${data.photosFailed} failed)` : "") +
          `\n\nOpening the project so you can review it.`
      );
      if (data.projectId) router.push(`/projects/${data.projectId}`);
    } catch (e: any) {
      toast(e?.message || "Failed to import the report");
    } finally {
      setImportingDocx(false);
      setImportProgress("");
    }
  };

  const [summary, setSummary] = useState<ImportSummary | null>(null);
  const [masterPreview, setMasterPreview] = useState<string>("");
  const [previewRows, setPreviewRows] = useState<Record<string, any>[]>([]);
  const [previewFileName, setPreviewFileName] = useState<string>("master_preview.xlsx");
  const [previewReady, setPreviewReady] = useState(false);
  // How the KM in the preview was arrived at. A leg the road could not be
  // measured on is a straight line, and saying so here is the whole point:
  // it used to happen silently.
  const [routeMeasure, setRouteMeasure] = useState<{
    straightLegs: number;
    totalLegs: number;
    detail: string;
    code: string;
  } | null>(null);

  const filtered = useMemo(() => {
    let list = projects;
    if (yearFilter === "none") {
      list = list.filter((p) => !projectYear(p));
    } else if (yearFilter !== "all") {
      list = list.filter((p) => projectYear(p) === yearFilter);
    }
    const s = q.trim().toLowerCase();
    if (!s) return list;
    return list.filter((p) => JSON.stringify(p).toLowerCase().includes(s));
  }, [projects, q, yearFilter]);

  // The years to offer, newest first, each with how many projects it holds.
  // Counted over EVERY project, not the search results, so the list doesn't
  // shuffle about while the user is typing.
  const yearOptions = useMemo(() => {
    const counts = new Map<string, number>();
    let undated = 0;
    for (const p of projects) {
      const y = projectYear(p);
      if (!y) { undated += 1; continue; }
      counts.set(y, (counts.get(y) || 0) + 1);
    }
    const years = Array.from(counts.entries())
      .sort((a, b) => Number(b[0]) - Number(a[0]))
      .map(([year, count]) => ({ year, count }));
    return { years, undated };
  }, [projects]);

  // A year that no longer exists (the only project in it was deleted, or the
  // list was reloaded) would silently hide everything, so fall back to all.
  useEffect(() => {
    if (yearFilter === "all") return;
    if (yearFilter === "none") {
      if (!yearOptions.undated) setYearFilter("all");
      return;
    }
    if (!yearOptions.years.some((y) => y.year === yearFilter)) setYearFilter("all");
  }, [yearOptions, yearFilter]);

  const safeName = (p: ProjectRow) =>
    p.name || p.title || p.project_name || "Untitled Project";

  const redirectToLogin = () => {
    router.replace("/login");
  };

  const getAuthUser = async () => {
    const token =
      typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
    const res = await fetch("/api/auth/me", {
      method: "GET",
      credentials: "include",
      headers: token ? { Authorization: `Bearer ${token}` } : {},
    });
    if (!res.ok) return null;
    const data = await res.json().catch(() => ({} as any));
    return data?.user || null;
  };

  const authHeaders = () => {
    const token =
      typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
    return token ? { Authorization: `Bearer ${token}` } : {};
  };

  // ---- Smart "find a report" search ----
  const runSmartSearch = async (raw?: string) => {
    const query = (typeof raw === "string" ? raw : smartQuery).trim();
    if (query.length < 2) {
      setSmartResults([]);
      setSmartSearched(false);
      setSmartError(null);
      return;
    }
    setSmartLoading(true);
    setSmartError(null);
    try {
      const res = await fetch(`/api/search?q=${encodeURIComponent(query)}`, {
        method: "GET",
        credentials: "include",
        headers: authHeaders(),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Search failed");
      if (data?.mode === "coverage") {
        const segs: SmartSegment[] = Array.isArray(data?.segments) ? data.segments : [];
        setSmartMode("coverage");
        setSmartCorridor(data?.corridor || null);
        setSmartSegments(segs);
        setSmartGaps(Array.isArray(data?.gaps) ? data.gaps : []);
        setSmartCoveredPct(Number(data?.coveredPct) || 0);
        setSmartResults([]);
        setSmartNamed(Array.isArray(data?.nameMatches) ? data.nameMatches : []);
        // Pre-select every covering report; prefill the combined name.
        const sel: Record<string, boolean> = {};
        segs.forEach((s) => (sel[s.id] = true));
        setSegSelected(sel);
        const cf = data?.corridor?.from?.label || data?.from || "";
        const ct = data?.corridor?.to?.label || data?.to || "";
        setCombineRouteName(cf && ct ? `${cf} to ${ct}` : "");
      } else {
        setSmartMode("simple");
        setSmartResults(Array.isArray(data?.results) ? data.results : []);
        setSmartCorridor(null);
        setSmartSegments([]);
        setSmartGaps([]);
        setSmartNamed([]);
      }
      setSmartSearched(true);
    } catch (e) {
      setSmartError(e instanceof Error ? e.message : "Search failed");
      setSmartResults([]);
      setSmartNamed([]);
      setSmartSegments([]);
      setSmartCorridor(null);
      setSmartSearched(true);
    } finally {
      setSmartLoading(false);
    }
  };

  const clearSmartSearch = () => {
    setSmartQuery("");
    setSmartResults([]);
    setSmartNamed([]);
    setSmartSearched(false);
    setSmartError(null);
    setSmartMode("simple");
    setSmartCorridor(null);
    setSmartSegments([]);
    setSmartGaps([]);
    setSegSelected({});
    setCombineRouteName("");
  };

  // Combine the ticked covering reports (in route order) into one new report.
  const combineRouteSegments = async () => {
    const ordered = smartSegments.filter((s) => segSelected[s.id]).map((s) => s.id);
    if (ordered.length < 2) {
      setSmartError("Tick at least 2 reports to combine into a new route.");
      return;
    }
    const name = combineRouteName.trim();
    if (!name) {
      setSmartError("Give the new combined report a name.");
      return;
    }
    setCombiningRoute(true);
    setSmartError(null);
    try {
      const res = await fetch("/api/projects/combine", {
        method: "POST",
        credentials: "include",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        body: JSON.stringify({ sourceProjectIds: ordered, name }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok || !data?.ok) throw new Error(data?.error || "Combine failed");
      router.push(`/projects/${data.projectId}`);
    } catch (e) {
      setSmartError(e instanceof Error ? e.message : "Combine failed");
    } finally {
      setCombiningRoute(false);
    }
  };

  // ---- Combine projects ----
  const openCombine = () => {
    setCombineSelected([]);
    setCombineName("");
    setCombineOpen(true);
  };
  // Toggle a project in/out of the combine selection, preserving click order.
  const toggleCombine = (id: string) => {
    setCombineSelected((prev) =>
      prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
    );
  };
  const runCombine = async () => {
    if (combineSelected.length < 2) {
      return toast("Pick at least 2 projects to combine (tick them in the order you want).");
    }
    const name =
      combineName.trim() ||
      combineSelected
        .map((id) => safeName(projects.find((p) => p.id === id) || ({} as ProjectRow)))
        .join(" + ");
    // Build the per-project starting KM map (only entries the user actually
    // typed; blanks continue from the previous project automatically).
    const startKms: Record<string, number> = {};
    combineSelected.forEach((id, i) => {
      const raw = (combineStartKm[id] ?? (i === 0 ? "0" : "")).trim();
      if (raw !== "") {
        const n = Number(raw);
        if (Number.isFinite(n)) startKms[id] = n;
      }
    });
    setCombining(true);
    try {
      const res = await fetch("/api/projects/combine", {
        method: "POST",
        credentials: "include",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        body: JSON.stringify({ sourceProjectIds: combineSelected, name, startKms }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.detail || data?.error || "Combine failed");
      toast(
        `Combined ${data.sourcesCombined} projects into "${data.projectName}".\n` +
          `Reports: ${data.reportsCopied}, Photos: ${data.photosCopied}\n\n` +
          `The original projects are untouched. Opening the combined project.`
      );
      setCombineOpen(false);
      await load();
      if (data.projectId) router.push(`/projects/${data.projectId}`);
    } catch (e: any) {
      toast(e?.message || "Failed to combine projects");
    } finally {
      setCombining(false);
    }
  };

  const hydrateLastModifiedNames = async (rows: ProjectRow[]) => {
    const fallback: Record<string, string> = {};
    rows.forEach((p) => {
      if (p.last_modified_by) fallback[p.id] = p.last_modified_by.slice(0, 8);
    });
    setLastModifiedMap(fallback);
  };

  const load = async () => {
    setLoading(true);
    setLoadError(null);
    try {
      const res = await fetch("/api/projects", {
        method: "GET",
        credentials: "include",
        headers: authHeaders(),
      });
      const data = await res.json().catch(() => ({} as any));

      if (!res.ok) {
        throw new Error(data?.error || "Failed to fetch projects");
      }

      const rows = ((data?.projects || data || []) as ProjectRow[]).slice();
      rows.sort((a, b) => {
        const ta = a?.created_at ? new Date(a.created_at).getTime() : 0;
        const tb = b?.created_at ? new Date(b.created_at).getTime() : 0;
        return tb - ta;
      });
      setProjects(rows);
      await hydrateLastModifiedNames(rows);

      // Keep the bulk-import project selection valid. If a restored draft
      // pre-selected a project that still exists, keep it (rows stay with their
      // project); if it's gone, drop the stale draft so its rows can't import
      // into some other project. Otherwise default to the newest project.
      setBulkProjectId((cur) => {
        if (cur && rows.some((p) => p.id === cur)) return cur;
        if (cur && draftProjectRef.current === cur) {
          // The draft's project vanished — discard the orphaned rows.
          clearGridDraft();
          setGridRows(Array.from({ length: 10 }, () => emptyGridRow()));
        }
        return rows.length ? rows[0].id : "";
      });
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      setLoadError(e?.message || "Failed to fetch projects");
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    const init = async () => {
      try {
        const user = await getAuthUser();
        if (!user) {
          redirectToLogin();
          return;
        }

        await load();
      } catch {
        redirectToLogin();
      }
    };

    init();
  }, []);

  const logout = async () => {
    try {
      await fetch("/api/auth/logout", {
        method: "POST",
        credentials: "include",
      });
    } catch {}
    if (typeof window !== "undefined") {
      localStorage.removeItem("auth_token");
    }
    redirectToLogin();
  };

  const openChangePassword = () => {
    setPwCurrent("");
    setPwNew("");
    setPwConfirm("");
    setPwShow(false);
    setPwErr(null);
    setPwOk(false);
    setPwBusy(false);
    setPwOpen(true);
  };

  const submitChangePassword = async () => {
    setPwErr(null);
    setPwOk(false);
    if (!pwCurrent || !pwNew) {
      setPwErr("Please fill in your current and new password.");
      return;
    }
    if (pwNew.length < 6) {
      setPwErr("New password must be at least 6 characters.");
      return;
    }
    if (pwNew !== pwConfirm) {
      setPwErr("New password and confirmation do not match.");
      return;
    }
    try {
      setPwBusy(true);
      const res = await fetch("/api/auth/change-password", {
        method: "POST",
        credentials: "include",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ currentPassword: pwCurrent, newPassword: pwNew }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        setPwErr(data?.error || "Could not change password.");
        return;
      }
      setPwOk(true);
      setPwCurrent("");
      setPwNew("");
      setPwConfirm("");
    } catch {
      setPwErr("Network error. Please try again.");
    } finally {
      setPwBusy(false);
    }
  };

  const exportCSV = async () => {
    if (!filtered.length) return;
    try {
      setExporting(true);
      await downloadProjectsCSV(filtered);
    } finally {
      setExporting(false);
    }
  };

  const createProject = async () => {
    const name = newName.trim();
    if (!name) return toast("Project name is required");

    try {
      setCreating(true);
      const res = await fetch("/api/projects", {
        method: "POST",
        credentials: "include",
        headers: {
          "Content-Type": "application/json",
          ...authHeaders(),
        },
        body: JSON.stringify({
          name,
          description: newDesc.trim() || null,
        }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to create project");

      setNewOpen(false);
      setNewName("");
      setNewDesc("");
      await load();
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      toast(e?.message || String(e));
    } finally {
      setCreating(false);
    }
  };

  const openEditModal = (project: ProjectRow) => {
    setEditingProjectId(project.id);
    setEditName(safeName(project));
    setEditDesc(project.description || "");
    setEditOpen(true);
  };

  const updateProject = async () => {
    const name = editName.trim();
    if (!editingProjectId) return;
    if (!name) return toast("Project name is required");

    try {
      setSavingEdit(true);
      const res = await fetch(`/api/projects/${encodeURIComponent(editingProjectId)}`, {
        method: "PUT",
        credentials: "include",
        headers: {
          "Content-Type": "application/json",
          ...authHeaders(),
        },
        body: JSON.stringify({
          name,
          description: editDesc.trim() || null,
        }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to update project");

      setEditOpen(false);
      setEditingProjectId("");
      setEditName("");
      setEditDesc("");
      await load();
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      toast(e?.message || String(e));
    } finally {
      setSavingEdit(false);
    }
  };

  const deleteProject = async (project: ProjectRow) => {
    const projectName = safeName(project);
    const confirmed = await confirmDialog(
      `Move project "${projectName}" to the Recycle Bin? You can restore it within ${retentionDays} days, after which it is permanently deleted along with its reports, photos, path points, and bulk import history.`,
      { title: "Move to Recycle Bin?", confirmText: "Move to bin", danger: true }
    );

    if (!confirmed) return;

    try {
      setDeletingProjectId(project.id);
      const res = await fetch(`/api/projects/${encodeURIComponent(project.id)}`, {
        method: "DELETE",
        credentials: "include",
        headers: authHeaders(),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to delete project");

      if (bulkProjectId === project.id) {
        setBulkProjectId("");
      }

      await load();
      toast("Project moved to Recycle Bin.");
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      toast(e?.message || String(e));
    } finally {
      setDeletingProjectId("");
    }
  };

  // Mark a project "finished": it moves out of the main list into
  // "Finished projects" (reversible from there).
  const finishProject = async (project: ProjectRow) => {
    const projectName = safeName(project);
    const confirmed = await confirmDialog(
      `Move "${projectName}" to Finished projects? It will be hidden from this list. You can move it back any time from the Finished projects page.`,
      { title: "Move to Finished?", confirmText: "Move to Finished" }
    );
    if (!confirmed) return;
    try {
      setFinishingId(project.id);
      const res = await fetch(`/api/projects/${encodeURIComponent(project.id)}`, {
        method: "PUT",
        credentials: "include",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        body: JSON.stringify({ status: "finished" }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to move project");
      setProjects((prev) => prev.filter((x) => x.id !== project.id));
      toast(`Moved "${projectName}" to Finished projects.`);
    } catch (e: any) {
      toast(e?.message || String(e));
    } finally {
      setFinishingId("");
    }
  };

  const loadTrash = async () => {
    setTrashLoading(true);
    setTrashError(null);
    try {
      const res = await fetch("/api/projects/trash", {
        method: "GET",
        credentials: "include",
        headers: authHeaders(),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to load recycle bin");

      const rows = ((data?.projects || []) as ProjectRow[]).slice();
      setTrashed(rows);
      if (Number.isFinite(data?.retentionDays)) setRetentionDays(data.retentionDays);
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      setTrashError(e?.message || "Failed to load recycle bin");
    } finally {
      setTrashLoading(false);
    }
  };

  const openBin = async () => {
    setBinOpen(true);
    await loadTrash();
  };

  // Days left before a binned project is permanently purged.
  const daysLeft = (project: ProjectRow): number => {
    if (!project.deleted_at) return retentionDays;
    const deletedMs = new Date(project.deleted_at).getTime();
    if (!Number.isFinite(deletedMs)) return retentionDays;
    const expiresMs = deletedMs + retentionDays * 24 * 60 * 60 * 1000;
    const remaining = Math.ceil((expiresMs - Date.now()) / (24 * 60 * 60 * 1000));
    return Math.max(0, remaining);
  };

  const restoreProject = async (project: ProjectRow) => {
    try {
      setRestoringId(project.id);
      const res = await fetch(
        `/api/projects/${encodeURIComponent(project.id)}/restore`,
        {
          method: "POST",
          credentials: "include",
          headers: authHeaders(),
        }
      );
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to restore project");

      await Promise.all([loadTrash(), load()]);
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      toast(e?.message || String(e));
    } finally {
      setRestoringId("");
    }
  };

  const deleteForever = async (project: ProjectRow) => {
    const projectName = safeName(project);
    const confirmed = await confirmDialog(
      `Permanently delete "${projectName}"? This cannot be undone. All related reports, photos, path points, and bulk import history will be deleted.`,
      { title: "Delete forever?", confirmText: "Delete forever", danger: true }
    );
    if (!confirmed) return;

    try {
      setPurgingId(project.id);
      const res = await fetch(
        `/api/projects/${encodeURIComponent(project.id)}?permanent=true`,
        {
          method: "DELETE",
          credentials: "include",
          headers: authHeaders(),
        }
      );
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to delete project");

      await loadTrash();
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      toast(e?.message || String(e));
    } finally {
      setPurgingId("");
    }
  };

  const resetBulk = () => {
    setMasterFile(null);
    setImageFiles([]);
    setSummary(null);
    setMasterPreview("");
    setPreviewRows([]);
    setPreviewFileName("master_preview.xlsx");
    setPreviewReady(false);
    setRouteMeasure(null);

    if (masterInputRef.current) masterInputRef.current.value = "";
    if (imagesInputRef.current) imagesInputRef.current.value = "";
  };

  const getLocationName = async (lat: number, lng: number): Promise<string> => {
    try {
      const res = await fetch(
        `https://nominatim.openstreetmap.org/reverse?format=jsonv2&lat=${encodeURIComponent(
          lat
        )}&lon=${encodeURIComponent(
          lng
        )}&addressdetails=1&zoom=18`,
        {
          headers: {
            Accept: "application/json",
          },
        }
      );

      if (!res.ok) return `${lat}, ${lng}`;

      const data = await res.json();
      const addr = data?.address || {};

      const houseNumber = addr.house_number || "";
      const road =
        addr.road ||
        addr.pedestrian ||
        addr.footway ||
        addr.cycleway ||
        addr.path ||
        addr.residential ||
        "";
      const suburb =
        addr.suburb ||
        addr.neighbourhood ||
        addr.hamlet ||
        addr.village ||
        "";
      const city =
        addr.city ||
        addr.town ||
        addr.municipality ||
        addr.county ||
        addr.state_district ||
        "";
      const state = addr.state || "";
      const postcode = addr.postcode || "";

      const line1 = [houseNumber, road].filter(Boolean).join(" ").trim();

      const parts = [line1, suburb, city, state, postcode].filter(
        (value, index, arr) => value && arr.indexOf(value) === index
      );

      if (parts.length) return parts.join(", ");

      return data?.display_name || `${lat}, ${lng}`;
    } catch {
      return `${lat}, ${lng}`;
    }
  };

  const buildPreviewRows = async (rows: ParsedCombinedRow[]) => {
    const sorted = [...rows].sort((a, b) => {
      const na = Number(a.point_key);
      const nb = Number(b.point_key);
      if (Number.isFinite(na) && Number.isFinite(nb)) return na - nb;
      return String(a.point_key).localeCompare(String(b.point_key));
    });

    // The road distance of every leg, measured in one go rather than one
    // request per point. A point without GPS contributes no distance, but it
    // keeps its place in the list so each leg lines up with the right pair.
    const routePoints: Array<[number, number] | null> = sorted.map((r) =>
      r.latitude != null && r.longitude != null
        ? ([r.latitude, r.longitude] as [number, number])
        : null
    );
    const measured = await fetchRouteLegs(routePoints, authHeaders());
    setRouteMeasure({
      straightLegs: measured.straightLegs,
      totalLegs: measured.measurableLegs,
      detail: measured.detail,
      code: measured.code,
    });

    let cumulativeKm = 0;
    const previewRowsResult: Array<Record<string, any>> = [];

    for (let index = 0; index < sorted.length; index += 1) {
      const row = sorted[index];

      let legKm = 0;
      let legRouted = true;

      if (index > 0) {
        const leg = measured.legs[index - 1];
        const prev = sorted[index - 1];
        // Only count a leg when BOTH endpoints have GPS; a no-GPS point
        // doesn't contribute distance (and mustn't be read as 0,0).
        const bothHaveGps =
          prev.latitude != null &&
          prev.longitude != null &&
          row.latitude != null &&
          row.longitude != null;
        if (bothHaveGps && leg) {
          legKm = leg.km;
          legRouted = leg.routed;
          cumulativeKm += legKm;
        } else if (!bothHaveGps) {
          // Nothing to measure, so nothing is claimed about it either.
          legRouted = true;
        }
      }

      const location =
        row.latitude != null && row.longitude != null
          ? await getLocationName(row.latitude, row.longitude)
          : "";

      previewRowsResult.push({
        sl_no: index + 1,
        point_key: row.point_key,
        latitude: row.latitude,
        longitude: row.longitude,
        location,
        leg_kms: index === 0 ? "0.0000" : legKm.toFixed(4),
        kms: cumulativeKm.toFixed(4),
        // Said plainly in the sheet as well as on screen: a leg the road
        // could not be measured on is a straight line, not a road distance.
        km_measured_by: index === 0 ? "start" : legRouted ? "road" : "straight line",
        category: row.category || "",
        description: row.description || "",
        file_name: row.file_name || "",
        image_key: row.image_key || "",
        difficulty: row.difficulty || "",
        remarks_action: row.remarks_action || "",
      });
    }

    return previewRowsResult;
  };

  const downloadPreviewExcel = () => {
    if (!previewRows.length) {
      toast("No preview data available.");
      return;
    }

    const worksheet = XLSX.utils.json_to_sheet(previewRows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Preview");
    XLSX.writeFile(workbook, previewFileName || "master_preview.xlsx");
  };

  const handleMasterFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0] ?? null;
    setMasterFile(file);
    setSummary(null);
    setPreviewRows([]);
    setPreviewReady(false);
    setRouteMeasure(null);

    if (!file) {
      setMasterPreview("");
      setPreviewFileName("master_preview.xlsx");
      return;
    }

    try {
      if (isExcelFile(file)) {
        const { headers, rows } = await readStructuredFile(file);
        const previewLines = [
          headers.join(", "),
          ...rows.slice(0, 5).map((r) => r.join(", ")),
        ];
        setMasterPreview(previewLines.join("\n"));
      } else {
        const text = await readTextFile(file);
        setMasterPreview(text.split(/\r?\n/).slice(0, 6).join("\n"));
      }

      const combinedRows = await parseCombinedFile(file);
      const rowsForPreview = await buildPreviewRows(combinedRows);

      if (!rowsForPreview.length) {
        throw new Error(
          "No valid rows found to build preview. Check point_key, latitude, longitude, and category columns."
        );
      }

      setPreviewRows(rowsForPreview);
      setPreviewReady(true);
      setPreviewFileName(
        `${file.name.replace(/\.[^.]+$/, "") || "master"}_preview.xlsx`
      );
    } catch (err: any) {
      setMasterPreview("");
      setPreviewRows([]);
      setPreviewReady(false);
      setRouteMeasure(null);
      toast(err?.message || String(err));
    }
  };

  const handleImagesChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    setImageFiles(files);
    setSummary(null);
  };

  const runImportSingleMaster = async () => {
    if (!bulkProjectId) return toast("Select a project.");
    if (entryMode === "file" && !masterFile) return toast("Select master file.");
    if (entryMode === "grid" && !parseGridRows(gridRows).length) {
      return toast(
        "Fill at least one grid row — a point number plus a coordinate, category, description, action or file name. (GPS is optional, so no-GPS points can be added/edited.)"
      );
    }
    // imageFiles MAY be empty: the server-side S3 lookup will then try to
    // resolve the master file's file_name / image_key references against
    // images already uploaded to the bucket. The post-import summary will
    // tell the user how many references could not be resolved.

    // Spec-mandated entry log so we can verify, before anything else runs,
    // exactly which master file + image files the user has selected for
    // THIS project. If imageFilesCount is 0 here, the per-row /api/upload
    // step further down will have nothing to send — the only path to
    // report_photos for this project would then be the server-side S3
    // lookup.
    console.log("[BULK FRONTEND IMAGE SEND]", {
      projectId: bulkProjectId,
      masterFile: masterFile?.name || null,
      imageFilesCount: imageFiles?.length || 0,
      sampleImages: Array.from(imageFiles || []).slice(0, 10).map((f) => ({
        name: f.name,
        size: f.size,
        type: f.type,
      })),
    });

    setImporting(true);
    setSummary(null);

    const errors: string[] = [];

    try {
      const user = await getAuthUser();
      if (!user) {
        redirectToLogin();
        return;
      }

      // Master-file dedup history was a Supabase-only safety net. Skip it on
      // the MySQL stack — the bulk-import API upserts by (project_id, point_key)
      // so re-importing the same file is now safe (each point updates in place).

      const combinedRows =
        entryMode === "grid" ? parseGridRows(gridRows) : await parseCombinedFile(masterFile!);
      console.log("[bulk import] parsed rows:", combinedRows.length);
      console.log("[bulk import] selected images:", imageFiles.length);
      console.log("[bulk import] importing project:", bulkProjectId);

      // Spec-mandated trace: dump the first 10 parsed master rows so we can
      // confirm point_key / file_name / image_key / category survived parse.
      console.log("[BULK PHOTO TRACE parsed rows]", {
        totalRows: combinedRows.length,
        sampleRows: combinedRows.slice(0, 10).map((r: any) => ({
          point_key: r.point_key,
          file_name: r.file_name,
          image_key: r.image_key,
          category: r.category,
        })),
      });

      // Spec-mandated trace: dump the first 20 manually selected image files
      // so we can correlate them against master-file file_name values when
      // matching fails.
      console.log("[BULK PHOTO TRACE uploaded files]", {
        uploadedFilesCount: imageFiles.length,
        sampleFiles: imageFiles.slice(0, 20).map((f) => ({
          name: f.name,
          size: f.size,
          type: f.type,
          normalizedName: normalizeFileName(f.name),
        })),
      });

      if (!combinedRows.length) {
        throw new Error(
          "No valid rows found in master file. Check point_key, latitude, longitude, category, and file values."
        );
      }

      const incomingPointKeys = Array.from(
        new Set(
          combinedRows
            .map((row) => String(row.point_key || "").trim())
            .filter(Boolean)
        )
      );

      if (!incomingPointKeys.length) {
        throw new Error("No valid point_key values found in master file.");
      }

      // Build the per-point summary row (one report per unique point_key) and
      // the file→point_key image map (multiple files can map to one point).
      const pointsMap = new Map<string, ParsedPointRow>();
      const imageMap: ParsedImageMapRow[] = [];

      combinedRows.forEach((row) => {
        if (!pointsMap.has(row.point_key)) {
          pointsMap.set(row.point_key, {
            point_key: row.point_key,
            latitude: row.latitude,
            longitude: row.longitude,
            category: row.category || "Unknown",
            normalizedCategory: row.category || "Unknown",
            description: row.description || null,
            difficulty: row.difficulty || "green",
            remarks_action: row.remarks_action || null,
          });
        }

        if (row.file_name) {
          // Spec: one Excel cell may carry comma-separated filenames.
          // Expand into one imageMap entry per filename so multi-image
          // rows produce one report_photos row per file.
          const splitNames = splitMultiImageRefs(row.file_name);
          const splitKeys = splitMultiImageRefs(row.image_key || "");
          if (splitNames.length === 0) {
            imageMap.push({
              file_name: row.file_name,
              point_key: row.point_key,
              image_key: row.image_key || null,
            });
          } else {
            for (let nIdx = 0; nIdx < splitNames.length; nIdx += 1) {
              imageMap.push({
                file_name: splitNames[nIdx],
                point_key: row.point_key,
                image_key: splitKeys[nIdx] || splitKeys[0] || null,
              });
            }
          }
        }
      });

      const points = Array.from(pointsMap.values());

      const duplicateSelectedImages = getDuplicates(imageFiles.map((f) => f.name));
      const duplicateMappingFiles = getDuplicates(imageMap.map((r) => r.file_name));
      const invalidCategories: string[] = [];

      // Warn when the same point number appears on more than one row — only the
      // first is kept (they upsert to the same report), so this would otherwise
      // silently drop the later rows' data.
      const duplicatePointKeys = getDuplicates(
        combinedRows.map((r) => String(r.point_key || "").trim()).filter(Boolean)
      );
      if (duplicatePointKeys.length) {
        errors.push(
          `Duplicate point numbers found (only the first row of each is kept): ${duplicatePointKeys.join(", ")}`
        );
      }

      if (duplicateSelectedImages.length) {
        errors.push(
          `Duplicate selected image names found: ${duplicateSelectedImages.join(", ")}`
        );
      }

      if (duplicateMappingFiles.length) {
        errors.push(
          `Duplicate file_name values found in master file: ${duplicateMappingFiles.join(", ")}`
        );
      }

      const pointByKey = new Map<string, ParsedPointRow>();
      points.forEach((p) => {
        pointByKey.set(p.point_key, {
          ...p,
          category: normalizeCategoryName(p.category),
          difficulty: normalizeDifficulty(p.difficulty || "green"),
          remarks_action: p.remarks_action || null,
        });
      });

      const missingPointKeysInPointsCsv = Array.from(
        new Set(
          imageMap
            .map((m) => m.point_key)
            .filter((pk): pk is string => !!pk && !pointByKey.has(pk))
        )
      ).sort((a, b) => {
        const na = Number(a);
        const nb = Number(b);
        if (Number.isFinite(na) && Number.isFinite(nb)) return na - nb;
        return a.localeCompare(b);
      });

      if (missingPointKeysInPointsCsv.length) {
        throw new Error(
          `These point_key values are used in master file image mapping but missing in points data: ${missingPointKeysInPointsCsv.join(", ")}`
        );
      }

      // ---- Step A: send all unique points to the bulk-import API in one call.
      const sortedKeys = Array.from(pointByKey.keys()).sort((a, b) => {
        const na = Number(a);
        const nb = Number(b);
        if (Number.isFinite(na) && Number.isFinite(nb)) return na - nb;
        return a.localeCompare(b);
      });

      // Build per-point image refs from imageMap so the server can do its
      // own S3 lookup when the user did not manually select files. Multiple
      // file rows in the master can map to one point_key.
      const refsByPointKey = new Map<
        string,
        Array<{ file_name: string | null; image_key: string | null }>
      >();
      for (const m of imageMap) {
        if (!m.point_key) continue;
        if (!m.file_name && !m.image_key) continue;
        const list = refsByPointKey.get(m.point_key) || [];
        list.push({ file_name: m.file_name || null, image_key: m.image_key || null });
        refsByPointKey.set(m.point_key, list);
      }

      const apiRows = sortedKeys.map((key) => {
        const p = pointByKey.get(key)!;
        const refs = refsByPointKey.get(key) || [];
        return {
          point_key: key,
          latitude: p.latitude,
          longitude: p.longitude,
          category: p.category.trim() || "Unknown",
          description: p.description?.trim() || null,
          difficulty: normalizeDifficulty(p.difficulty || "green"),
          remarks_action: p.remarks_action?.trim() || null,
          // Pass the master-file file/key references so the server can resolve
          // them against S3 directly. file_name is the first ref's filename
          // (kept for the existing manual-upload code path), image_refs[]
          // covers all of them.
          file_name: refs[0]?.file_name || null,
          image_key: refs[0]?.image_key || null,
          image_refs: refs,
        };
      });

      const importRes = await fetch(
        `/api/projects/${encodeURIComponent(bulkProjectId)}/bulk-import`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json", ...authHeaders() },
          credentials: "include",
          body: JSON.stringify({
            rows: apiRows,
            // "S3 (configured server-side)" Storage option => always ask the
            // server to scan the bucket for any references the user did not
            // upload manually in this run.
            s3Lookup: {
              enabled: true,
              prefixes: [
                "reports/photos/",
                `reports/${bulkProjectId}/`,
                `reports/photos/${bulkProjectId}/`,
              ],
            },
          }),
        }
      );
      if (!importRes.ok) {
        const txt = await importRes.text().catch(() => "");
        throw new Error(`Bulk import API ${importRes.status}: ${txt || importRes.statusText}`);
      }
      const importJson = (await importRes.json()) as {
        ok: boolean;
        insertedCount: number;
        updatedCount: number;
        photosMatched?: number;
        photosMissing?: number;
        photosMissingSamples?: string[];
        s3LookupEnabled?: boolean;
        s3IndexSize?: number;
        reports: Array<{ point_key: string; report_id: string }>;
      };

      const reportIdByPointKey = new Map<string, string>();
      for (const r of importJson.reports) {
        reportIdByPointKey.set(r.point_key, r.report_id);
      }
      console.log("[bulk import] api result:", {
        inserted: importJson.insertedCount,
        updated: importJson.updatedCount,
        reportCount: reportIdByPointKey.size,
      });

      // ---- Step B: NO_GPS holding report. Created lazily via the same
      // bulk-import API with a sentinel point_key so it survives re-runs.
      const NO_GPS_KEY = "__NO_GPS__";
      let noGpsReportId: string | null = null;
      async function getOrCreateNoGpsReport() {
        if (noGpsReportId) return noGpsReportId;
        const r = await fetch(
          `/api/projects/${encodeURIComponent(bulkProjectId)}/bulk-import`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json", ...authHeaders() },
            credentials: "include",
            body: JSON.stringify({
              rows: [
                {
                  point_key: NO_GPS_KEY,
                  latitude: null,
                  longitude: null,
                  category: "NO_GPS Images",
                  description:
                    "Images that do not have GPS point mapping (bulk import).",
                  difficulty: "NO_GPS",
                },
              ],
            }),
          }
        );
        if (!r.ok) {
          const t = await r.text().catch(() => "");
          throw new Error(`NO_GPS report create failed: ${r.status} ${t}`);
        }
        const j = (await r.json()) as {
          reports: Array<{ point_key: string; report_id: string }>;
        };
        const found = j.reports.find((x) => x.point_key === NO_GPS_KEY);
        if (!found) throw new Error("NO_GPS report not returned by API");
        noGpsReportId = found.report_id;
        return noGpsReportId;
      }

      // ---- Step C: per-row chain. For every parsed master row:
      //    1. resolve the saved reportId from reportIdByPointKey,
      //    2. normalise the master row's file_name and look it up in
      //       uploadedImageMap (keyed by normalised filename),
      //    3. upload the matched File to S3 via /api/upload, which inserts
      //       the report_photos row using the EXACT reportId we pass.
      // The bulk-import API also performs server-side S3 lookup for any rows
      // we did NOT manually upload here, so this loop only needs to handle
      // rows whose images live in `imageFiles` for this run.
      const uploadedImageMap = new Map<string, File>();
      // Extension-insensitive index: "img_001" -> File, so "IMG_001" or
      // "IMG_001.jpg" in the master matches an uploaded "IMG_001.webp"
      // automatically (exact filename match still wins).
      const uploadedImageStemMap = new Map<string, File>();
      for (const file of imageFiles) {
        const normalized = normalizeFileName(file.name);
        if (normalized && !uploadedImageMap.has(normalized)) {
          uploadedImageMap.set(normalized, file);
        }
        const stem = fileNameStem(file.name);
        if (stem && !uploadedImageStemMap.has(stem)) {
          uploadedImageStemMap.set(stem, file);
        }
      }
      const findUploadedImage = (name: string): File | null => {
        const norm = normalizeFileName(name);
        if (!norm) return null;
        return (
          uploadedImageMap.get(norm) || uploadedImageStemMap.get(fileNameStem(name)) || null
        );
      };

      // AUTO multi-image by point number: selected images named "<pk>.<n>"
      // (1.1.jpg, 1.2.png, 1.3.webp → point 1) or exactly "<pk>" attach to
      // that point automatically — no need to type "1.1,1.2,1.3" in
      // file_name. Grouped by the integer part of the filename stem and
      // sorted by the sub-number so photo order is stable.
      const filesByPointGroup = new Map<string, Array<{ file: File; sub: number }>>();
      for (const file of imageFiles) {
        const stem = fileNameStem(file.name);
        const m = stem.match(/^(\d+)(?:[._-](\d+))?$/);
        if (!m) continue;
        const group = String(Number(m[1]));
        const sub = m[2] != null ? Number(m[2]) : 0;
        const list = filesByPointGroup.get(group) || [];
        list.push({ file, sub });
        filesByPointGroup.set(group, list);
      }
      for (const list of Array.from(filesByPointGroup.values())) {
        list.sort((a, b) => a.sub - b.sub);
      }
      // Safety: if two point_keys share the same integer part (e.g. "1.0"
      // and "1.5"), "1.x" images are ambiguous — auto-attach is skipped for
      // that group and only typed file_name matching applies.
      const pointGroupCounter = new Map<string, number>();
      for (const row of combinedRows) {
        const m = String(row.point_key || "").trim().match(/^(\d+)(?:\.\d+)?$/);
        if (!m) continue;
        const g = String(Number(m[1]));
        pointGroupCounter.set(g, (pointGroupCounter.get(g) || 0) + 1);
      }
      const pointGroupOf = (pk: string): string | null => {
        const m = String(pk || "").trim().match(/^(\d+)(?:\.0*)?$/);
        return m ? String(Number(m[1])) : null;
      };

      // Diagnostics retained for the existing UI summary.
      const mapByFileName = new Map<string, ParsedImageMapRow>();
      imageMap.forEach((r) => {
        const k = normalizeFileName(r.file_name);
        if (k && !mapByFileName.has(k)) mapByFileName.set(k, r);
      });
      const missingFilesInUpload: string[] = [];
      for (const [name] of mapByFileName) {
        if (!findUploadedImage(name)) missingFilesInUpload.push(name);
      }
      const mapStems = new Set<string>();
      imageMap.forEach((r) => {
        const s = fileNameStem(r.file_name);
        if (s) mapStems.add(s);
      });
      const extraFilesNotInMap: string[] = [];
      imageFiles.forEach((f) => {
        if (mapByFileName.has(normalizeFileName(f.name)) || mapStems.has(fileNameStem(f.name))) {
          return;
        }
        // Not referenced by file_name, but auto-attaches by point number
        // ("1.2.jpg" -> point 1) — not an "extra" file.
        const m = fileNameStem(f.name).match(/^(\d+)(?:[._-](\d+))?$/);
        const g = m ? String(Number(m[1])) : null;
        if (g && pointGroupCounter.get(g) === 1) return;
        extraFilesNotInMap.push(f.name);
      });

      // Spec-required tallies.
      let rowsWithFileName = 0;
      let matchedImagesCount = 0;
      let uploadedToS3Count = 0;
      let reportPhotosInsertedClient = 0;
      let missingImagesCount = 0;
      const noGpsImages: string[] = [];
      let imagesUploaded = 0;
      let photosInserted = 0; // legacy: still surfaced in the existing UI summary

      // Iterate the parsed master rows (one per point_key) so the chain is
      // strictly: save report → match image → upload → insert report_photos
      // keyed by THIS reportId. Concurrency-limited so we don't open hundreds
      // of S3 connections at once on a 400-row import.
      await mapLimit(combinedRows, 5, async (row) => {
        const point_key = row.point_key;
        // Spec Part 3: support every filename column alias the master file
        // may carry. parseCombinedFile already collapses these into
        // row.file_name, but we re-cascade defensively in case a row was
        // assembled from a different parser path.
        const r = row as Record<string, unknown>;
        const rawFileName =
          (r.file_name as string | null) ||
          (r.filename as string | null) ||
          (r.image as string | null) ||
          (r.image_name as string | null) ||
          (r.photo as string | null) ||
          (r.photo_name as string | null) ||
          (r.image_file as string | null) ||
          (r.photo_file as string | null) ||
          "";
        const normalizedFileName = normalizeFileName(rawFileName);
        if (rawFileName) rowsWithFileName += 1;

        console.log("[UPLOAD parsed row]", {
          point_key,
          file_name: rawFileName,
          normalizedFileName,
          image_key: row.image_key,
        });

        // Spec: split comma-separated filenames so multi-image rows
        // upload one file per piece.
        const splitFileNames = splitMultiImageRefs(rawFileName);
        const splitImageKeys = splitMultiImageRefs(row.image_key || "");
        const fileNamesToTry = splitFileNames.length > 0 ? splitFileNames : [rawFileName];

        // Match each split filename against the uploaded files map.
        const matches: Array<{
          rawName: string;
          normName: string;
          file: File;
          imageKey: string | null;
        }> = [];
        for (let mIdx = 0; mIdx < fileNamesToTry.length; mIdx += 1) {
          const candidateRaw = fileNamesToTry[mIdx];
          const candidateNorm = normalizeFileName(candidateRaw);
          // Exact match first, then extension-insensitive (jpg/png/webp).
          const candidateFile = findUploadedImage(candidateRaw);

          // Spec Part 3 log key — fires per split filename.
          console.log("[bulk] image match", {
            pointKey: point_key,
            rawFileName: candidateRaw,
            normalized: candidateNorm,
            matched: !!candidateFile,
            matchedFileName: candidateFile?.name || null,
          });

          // Spec-mandated multi-image match log.
          console.log("[BULK MULTI IMAGE MATCH]", {
            projectId: bulkProjectId,
            point_key,
            imgIndex: mIdx,
            rawFileName: candidateRaw,
            rawImageKey: splitImageKeys[mIdx] || splitImageKeys[0] || null,
            matched: !!candidateFile,
            matchedFileName: candidateFile?.name || null,
          });

          if (candidateFile) {
            matches.push({
              rawName: candidateRaw,
              normName: candidateNorm,
              file: candidateFile,
              imageKey: splitImageKeys[mIdx] || splitImageKeys[0] || null,
            });
          }
        }

        // AUTO multi-image: nothing typed in file_name → attach every
        // selected image named "<pk>" or "<pk>.<n>" for this point.
        if (!rawFileName) {
          const g = pointGroupOf(point_key);
          const autoFiles =
            g && pointGroupCounter.get(g) === 1 ? filesByPointGroup.get(g) || [] : [];
          for (const { file } of autoFiles) {
            matches.push({
              rawName: file.name,
              normName: normalizeFileName(file.name),
              file,
              imageKey: null,
            });
          }
          if (autoFiles.length) {
            console.log("[bulk] AUTO multi-image matched", {
              point_key,
              group: g,
              count: autoFiles.length,
              files: autoFiles.map((x) => x.file.name),
            });
          }
        }

        if (matches.length > 0) matchedImagesCount += matches.length;
        const matchedFile = matches[0]?.file || null;

        // Resolve the EXACT reports.id for this point. If the master row had
        // no GPS we fall through to the NO_GPS placeholder report so the
        // photo still has a parent.
        let reportId: string | undefined = reportIdByPointKey.get(point_key);
        if (!reportId) {
          if (matchedFile) {
            try {
              reportId = await getOrCreateNoGpsReport();
              noGpsImages.push(matchedFile.name);
            } catch (err) {
              console.error("[UPLOAD report saved] NO_GPS fallback failed:", err);
              return;
            }
          } else {
            // No file AND no report saved - the server-side S3 lookup will
            // try to find this row's file_name in the bucket. Nothing more
            // for the client to do here.
            if (row.file_name) missingImagesCount += 1;
            return;
          }
        }

        console.log("[UPLOAD report saved]", {
          point_key,
          reportId,
        });

        if (matches.length === 0) {
          if (row.file_name) {
            console.warn("[UPLOAD photo missing - no manual file]", {
              point_key,
              reportId,
              file_name: row.file_name,
            });
            // Spec-mandated skip log: makes "no match" failures visible
            // in the same key-space as the success path.
            console.warn("[BULK PHOTO SKIPPED]", {
              projectId: bulkProjectId,
              point_key,
              reportId,
              rawFileName: row.file_name,
              reason: "no matched uploaded file",
            });
            missingImagesCount += 1;
          }
          return;
        }

        // Upload every matched file. /api/upload dedups by
        // (report_id, file_name) so distinct filenames produce distinct
        // report_photos rows for the same report — multi-image support
        // without losing previously uploaded files.
        for (let upIdx = 0; upIdx < matches.length; upIdx += 1) {
          const m = matches[upIdx];
          // Spec-mandated per-row debug. Prove BEFORE the upload runs that
          // the file we matched and the savedReportId we are about to link
          // it to are exactly what we expect.
          console.log("[BULK PHOTO ROW DEBUG]", {
            point_key,
            file_name: m.rawName,
            normalizedFileName: m.normName,
            matchedFileName: m.file.name,
            reportId,
            multiImageIndex: upIdx,
            multiImageTotal: matches.length,
          });

          const { width, height } = await getImageSize(m.file);
          try {
            const uploaded = await uploadFileToS3({
              file: m.file,
              reportId,
              width,
              height,
              pointKey: point_key,
              imageKey: m.imageKey,
              projectId: bulkProjectId,
              fileName: m.rawName || m.file.name,
            });
          imagesUploaded += 1;
          uploadedToS3Count += 1;
          if (uploaded.reportPhoto?.saved) {
            photosInserted += 1;
            reportPhotosInsertedClient += 1;
          }

          console.log("[UPLOAD report_photo inserted]", {
            report_id: reportId,
            point_key,
            file_name: row.file_name,
            image_key: row.image_key,
            url: uploaded.publicUrl,
          });

          // Spec-mandated post-insert verify trace. Echoes the verify rows
          // /api/upload returned so the operator can confirm count > 0
          // for THIS reportId AND that the parent report belongs to the
          // current project (verifiedProjectId === bulkProjectId).
          const verifiedProjectId = uploaded.reportPhoto?.verifiedProjectId ?? null;
          const projectIdMatches =
            verifiedProjectId !== null &&
            String(verifiedProjectId) === String(bulkProjectId);
          console.log("[BULK REPORT_PHOTOS VERIFY]", {
            expectedProjectId: bulkProjectId,
            verifiedProjectId,
            projectIdMatches,
            reportId,
            point_key,
            count: uploaded.reportPhoto?.verifiedCount ?? 0,
            rows: uploaded.reportPhoto?.verifiedRows ?? null,
          });
          if (verifiedProjectId !== null && !projectIdMatches) {
            console.error("[BULK REPORT_PHOTOS VERIFY] PROJECT MISMATCH", {
              expectedProjectId: bulkProjectId,
              actualProjectId: verifiedProjectId,
              reportId,
              point_key,
            });
          }
        } catch (upErr: any) {
          errors.push(`${m.file.name}: upload failed - ${upErr?.message || String(upErr)}`);
          missingImagesCount += 1;
          console.error("[UPLOAD photo missing - upload threw]", {
            point_key,
            reportId,
            file_name: m.rawName,
            multiImageIndex: upIdx,
            error: upErr?.message,
          });
        }
        } // end for matches
      });

      console.log("[UPLOAD import summary]", {
        totalRows: combinedRows.length,
        rowsWithFileName,
        uploadedImagesCount: imageFiles.length,
        matchedImagesCount,
        uploadedToS3Count,
        reportPhotosInserted: reportPhotosInsertedClient,
        missingImagesCount,
      });

      // Spec-mandated final summary in the [BULK PHOTO ...] key-space.
      // Aggregates the per-row outcomes so a single log line tells the
      // operator whether the import populated report_photos for THIS
      // project. If insertedReportPhotos is 0 here, the post-import SQL
      // JOIN check will also be 0 and the DOCX export cannot show photos.
      console.log("[BULK PHOTO FINAL SUMMARY]", {
        projectId: bulkProjectId,
        totalRows: combinedRows.length,
        imagesReceived: imageFiles.length,
        rowsWithFileName,
        matchedImages: matchedImagesCount,
        uploadedToS3: uploadedToS3Count,
        insertedReportPhotos: reportPhotosInsertedClient,
        skippedNoMatch: missingImagesCount,
      });

      if (imageFiles.length > 0 && photosInserted === 0) {
        errors.push(
          "No report_photos rows were inserted. Most likely the uploaded file names do not exactly match the master file file_name values."
        );
      }

      // Server-side S3 lookup outcome.
      const refRows = combinedRows.filter((row) => row.file_name || row.image_key).length;
      const photosMatchedServer = importJson.photosMatched || 0;
      const photosMissingServer = importJson.photosMissing || 0;
      const totalPhotosResolved = photosInserted + photosMatchedServer;

      if (refRows > 0 && imageFiles.length === 0 && photosMatchedServer === 0) {
        // Hard warning per spec: master file references images, user selected
        // none, and the server-side S3 lookup matched none either.
        errors.push(
          `${refRows} rows reference image filenames, but 0 images were selected. Please select the image files or upload them to S3 first so the server-side lookup can find them.`
        );
      } else if (photosMissingServer > 0) {
        const sample = (importJson.photosMissingSamples || []).slice(0, 5).join(", ");
        errors.push(
          `${photosMissingServer} image reference${photosMissingServer === 1 ? "" : "s"} from the master file could not be found in S3${sample ? ` (e.g. ${sample})` : ""}.`
        );
      }

      setSummary({
        pointsRead: points.length,
        reportsCreatedOrUsed: sortedKeys.length + (noGpsReportId ? 1 : 0),
        imagesSelected: imageFiles.length,
        imagesUploaded,
        photosInserted,
        // New diagnostic fields - rendered alongside the existing summary,
        // never replacing it.
        photosMatchedServer,
        photosMissingServer,
        photosMissingSamples: importJson.photosMissingSamples || [],
        s3IndexSize: importJson.s3IndexSize || 0,
        totalPhotosResolved,
        masterRowsReferencingImages: refRows,
        reportsInserted: importJson.insertedCount,
        reportsUpdated: importJson.updatedCount,
        noGpsImages,
        missingFilesInUpload,
        extraFilesNotInMap,
        errors,
        duplicateSelectedImages,
        duplicateMappingFiles,
        missingPointKeysInPointsCsv,
        invalidCategories,
      });

      toast(
        errors.length
          ? "Bulk import completed with some warnings/errors. Check summary."
          : "Bulk import completed."
      );

      // Clear the saved draft so its (now-imported) rows can't be accidentally
      // re-imported into a different project after a reload.
      clearGridDraft();
      setBulkOpen(false);
      resetBulk();
      await load();
    } catch (e: any) {
      const msg = String(e?.message || e || "").toLowerCase();
      if (msg.includes("auth") || msg.includes("session") || msg.includes("jwt")) {
        redirectToLogin();
        return;
      }
      toast(e?.message || String(e));
    } finally {
      setImporting(false);
    }
  };

  return (
    <div style={styles.page}>
      <div style={styles.header}>
        <div>
          <div style={styles.title}>Projects</div>
          <div style={styles.subtitle}>
            Total: <b>{projects.length}</b> • Showing: <b>{filtered.length}</b>
          </div>
        </div>

        <div style={styles.headerRight}>
          <button
            style={{ ...styles.btnGhost, opacity: loading || exporting ? 0.7 : 1 }}
            onClick={load}
            disabled={loading || exporting}
          >
            {loading ? "Refreshing..." : "Refresh"}
          </button>

          <button style={styles.btnPrimary} onClick={() => setNewOpen(true)}>
            + New Project
          </button>

          <button style={styles.btnGhost} onClick={() => setBulkOpen(true)}>
            Bulk Import (Single Master File)
          </button>

          <button
            style={styles.btnGhost}
            onClick={openCombine}
            title="Join two or more projects into one new combined project"
          >
            🔗 Combine Projects
          </button>

          <button style={styles.btnGhost} onClick={openBin}>
            🗑 Recycle Bin
          </button>

          <button
            style={styles.btnGhost}
            onClick={() => router.push("/projects/finalized")}
            title="Projects that have a finalized Word report uploaded"
          >
            📎 Finished projects
          </button>

          <button style={styles.btnGhost} onClick={() => router.push("/activity")}>
            📜 Activity Log
          </button>

          <button style={styles.btnGhost} onClick={() => router.push("/app-download")}>
            📱 Download app
          </button>

          <input
            ref={importDocxRef}
            type="file"
            accept=".docx,.pptx,.pdf"
            style={{ display: "none" }}
            onChange={(e) => {
              const f = e.target.files?.[0] || null;
              if (f) {
                setPendingImportFile(f);
                setImportDate(todayStr());
              }
              if (importDocxRef.current) importDocxRef.current.value = "";
            }}
          />
          <button
            style={styles.btnGhost}
            onClick={() => importDocxRef.current?.click()}
            disabled={importingDocx}
            title="Convert an old survey report (Word .docx, PowerPoint .pptx or PDF) into a new project with points & photos"
          >
            {importingDocx ? "Converting…" : "📄➜ Import old report (Word/PPT/PDF)"}
          </button>

          <div style={styles.exportGroup}>
            <button
              style={{ ...styles.btnPrimary, opacity: exporting ? 0.7 : 1 }}
              onClick={exportCSV}
              disabled={!filtered.length || exporting}
            >
              {exporting ? "Exporting..." : "Export CSV"}
            </button>
          </div>

          <button
            style={styles.btnGhost}
            onClick={openChangePassword}
            title="Change your login password"
          >
            🔑 Change password
          </button>

          <button style={styles.btnDanger} onClick={logout}>
            Logout
          </button>
        </div>
      </div>

      {/* ---- Smart "find a report" (route-aware) search ---- */}
      <div style={styles.smartCard}>
        <div style={styles.smartHead}>
          <span style={styles.smartTitle}>🔎 Find a report</span>
          <span style={styles.smartHint}>
            Ask for a route — e.g. <b>“Chennai to Bangalore”</b> — and it finds the reports that cover it.
          </span>
        </div>
        <div style={styles.smartInputRow}>
          <input
            style={styles.smartInput}
            placeholder="e.g. I need reports for Chennai to Bangalore"
            value={smartQuery}
            onChange={(e) => setSmartQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                e.preventDefault();
                runSmartSearch();
              }
            }}
          />
          <button
            style={{ ...styles.smartBtn, opacity: smartLoading ? 0.7 : 1 }}
            onClick={() => runSmartSearch()}
            disabled={smartLoading || smartQuery.trim().length < 2}
          >
            {smartLoading ? "Searching…" : "Find"}
          </button>
          {smartSearched || smartQuery ? (
            <button style={styles.smartClearBtn} onClick={clearSmartSearch}>
              Clear
            </button>
          ) : null}
        </div>

        {smartError ? <div style={styles.smartError}>{smartError}</div> : null}

        {smartLoading ? (
          <div style={styles.smartState}>Looking through your reports…</div>
        ) : smartMode === "coverage" ? (
          <div style={styles.smartResults}>
            <div style={styles.smartResultsCount}>
              {smartCorridor ? `${smartCorridor.from.label} → ${smartCorridor.to.label}` : "Route coverage"}
              {smartCorridor?.km ? ` · ~${smartCorridor.km} km` : ""} · {smartCoveredPct}% covered by{" "}
              {smartSegments.length} report{smartSegments.length === 1 ? "" : "s"}
            </div>

            {/* Coverage bar: green = surveyed, red background = gap */}
            <div
              style={{
                position: "relative",
                height: 14,
                borderRadius: 999,
                background: "#FEE4E2",
                overflow: "hidden",
                border: "1px solid #FECACA",
              }}
            >
              {smartSegments.map((s) => (
                <div
                  key={s.id}
                  title={`${s.from} → ${s.to}`}
                  style={{
                    position: "absolute",
                    left: `${s.tStart * 100}%`,
                    width: `${Math.max(1, (s.tEnd - s.tStart) * 100)}%`,
                    top: 0,
                    bottom: 0,
                    background: "#6CE9A6",
                  }}
                />
              ))}
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, fontWeight: 700, color: "#6B7280" }}>
              <span>{smartCorridor?.from.label}</span>
              <span style={{ color: "#B42318" }}>red = no survey yet</span>
              <span>{smartCorridor?.to.label}</span>
            </div>

            {/* Covering reports, in route order, each selectable */}
            {smartSegments.map((s) => {
              const checked = !!segSelected[s.id];
              const isImported = s.source === "imported";
              return (
                <div key={s.id} style={styles.smartResult}>
                  <div style={{ display: "flex", gap: 10, alignItems: "flex-start", flex: 1, minWidth: 0 }}>
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={(e) => setSegSelected((m) => ({ ...m, [s.id]: e.target.checked }))}
                      style={{ marginTop: 4, width: 16, height: 16, cursor: "pointer" }}
                    />
                    <div style={styles.smartResultMain}>
                      <div style={styles.smartRoute}>{s.from && s.to ? `${s.from} → ${s.to}` : s.name}</div>
                      <div style={styles.smartResultName}>{s.name}</div>
                      <div style={styles.smartSummaryLine}>
                        covers ~{s.coveragePct}% of the route · {s.points} point{s.points === 1 ? "" : "s"}
                        {s.years ? ` · ${s.years}` : ""}
                        {s.red ? ` · ${s.red} difficult` : ""}
                      </div>
                    </div>
                  </div>
                  <div style={styles.smartResultSide}>
                    {isImported ? (
                      <span style={{ ...styles.smartTag, background: "#FEF3C7", color: "#92400E" }}>📄 Imported</span>
                    ) : (
                      <span style={{ ...styles.smartTag, background: "#DCFCE7", color: "#166534" }}>📱 App</span>
                    )}
                    <span
                      style={styles.smartOpenBtn}
                      role="button"
                      tabIndex={0}
                      onClick={() => router.push(`/projects/${s.id}`)}
                      onKeyDown={(e) => {
                        if (e.key === "Enter" || e.key === " ") {
                          e.preventDefault();
                          router.push(`/projects/${s.id}`);
                        }
                      }}
                    >
                      Open →
                    </span>
                  </div>
                </div>
              );
            })}

            {/* Gaps that still need a new survey */}
            {smartGaps.length ? (
              <div style={{ display: "grid", gap: 6 }}>
                {smartGaps.map((g, i) => (
                  <div
                    key={i}
                    style={{
                      display: "flex",
                      gap: 8,
                      alignItems: "center",
                      flexWrap: "wrap",
                      padding: "8px 12px",
                      borderRadius: 10,
                      background: "#FEF3F2",
                      border: "1px solid #FECACA",
                      fontSize: 13,
                      color: "#B42318",
                      fontWeight: 700,
                    }}
                  >
                    ⚠ No survey yet: {g.fromLabel} → {g.toLabel}
                    <span style={{ color: "#98A2B3", fontWeight: 600 }}>
                      (~{g.pctStart}–{g.pctEnd}% of the route — needs a new survey)
                    </span>
                  </div>
                ))}
              </div>
            ) : (
              <div style={{ fontSize: 13, fontWeight: 700, color: "#067647" }}>
                ✓ The whole route is covered by existing reports.
              </div>
            )}

            {/* Combine the ticked reports into one new report */}
            {smartSegments.length >= 2 ? (
              <>
                <div
                  style={{
                    display: "flex",
                    gap: 8,
                    alignItems: "center",
                    flexWrap: "wrap",
                    marginTop: 4,
                    paddingTop: 10,
                    borderTop: "1px solid #E5E7EB",
                  }}
                >
                  <input
                    value={combineRouteName}
                    onChange={(e) => setCombineRouteName(e.target.value)}
                    placeholder="New combined report name"
                    style={{ ...styles.smartInput, minWidth: 200 }}
                  />
                  <button
                    onClick={combineRouteSegments}
                    disabled={combiningRoute}
                    style={{ ...styles.smartBtn, opacity: combiningRoute ? 0.7 : 1 }}
                  >
                    {combiningRoute
                      ? "Combining…"
                      : `Combine ${smartSegments.filter((s) => segSelected[s.id]).length} selected → new report`}
                  </button>
                </div>
                <div style={{ fontSize: 12, color: "#6B7280" }}>
                  Combining copies the ticked reports (in route order) into one new report with continuous KM. Any gaps above still need a fresh survey.
                </div>
              </>
            ) : null}

            {smartNamed.length ? (
              <div style={{ marginTop: 18, display: "grid", gap: 10 }}>
                <div style={styles.smartResultsCount}>
                  {`${smartNamed.length} more project${smartNamed.length === 1 ? "" : "s"} match these words`}
                </div>
                <div style={{ fontSize: 12, color: "#6B7280", marginTop: -4 }}>
                  Matched by what they are called rather than by where their points sit, so they are
                  not counted in the coverage above. Open one to see what it holds.
                </div>
                {smartNamed.map((h) => (
                  <SmartResultCard
                    key={h.id}
                    h={h}
                    onOpen={() => router.push(`/projects/${h.id}`)}
                  />
                ))}
              </div>
            ) : null}
          </div>
        ) : smartSearched && smartResults.length === 0 ? (
          <div style={styles.smartState}>
            Nothing found for that. Try a place name on the route, part of the project&apos;s name, or a
            different spelling.
          </div>
        ) : smartResults.length ? (
          <div style={styles.smartResults}>
            <div style={styles.smartResultsCount}>
              {smartResults.length} matching report{smartResults.length === 1 ? "" : "s"} — best match first
            </div>
            {smartResults.map((h) => (
              <SmartResultCard
                key={h.id}
                h={h}
                onOpen={() => router.push(`/projects/${h.id}`)}
              />
            ))}
          </div>
        ) : null}
      </div>

      <div style={styles.searchBar}>
        <div style={styles.searchWrap}>
          <span style={styles.searchIcon}>⌕</span>
          <input
            style={styles.searchInput}
            placeholder="Search projects by name, id, any field..."
            value={q}
            onChange={(e) => setQ(e.target.value)}
          />
          {q ? (
            <button style={styles.clearBtn} onClick={() => setQ("")}>
              Clear
            </button>
          ) : null}
          <select
            aria-label="Filter projects by year"
            title="Show only the projects from one year"
            style={styles.yearSelect}
            value={yearFilter}
            onChange={(e) => setYearFilter(e.target.value)}
          >
            <option value="all">All years ({projects.length})</option>
            {yearOptions.years.map((y) => (
              <option key={y.year} value={y.year}>
                {y.year} ({y.count})
              </option>
            ))}
            {yearOptions.undated > 0 ? (
              <option value="none">No date ({yearOptions.undated})</option>
            ) : null}
          </select>
        </div>
        {yearFilter !== "all" ? (
          <div style={styles.yearNote}>
            Showing <b>{yearFilter === "none" ? "projects with no date" : yearFilter}</b> only.{" "}
            <button style={styles.yearClear} onClick={() => setYearFilter("all")}>
              Show all years
            </button>
          </div>
        ) : null}
      </div>

      {loading ? (
        <div style={styles.stateBox}>Loading projects...</div>
      ) : loadError ? (
        <div style={styles.stateBox}>{loadError}</div>
      ) : filtered.length === 0 ? (
        <div style={styles.stateBox}>No projects found</div>
      ) : (
        <div style={styles.grid}>
          {filtered.map((p) => {
            const name = safeName(p);
            const dt = p.created_at ? new Date(p.created_at).toLocaleString() : "";
            const modifiedBy = lastModifiedMap[p.id] || "—";
            const isDeleting = deletingProjectId === p.id;
            const isImported =
              (p as any).source === "imported" ||
              /^imported from/i.test(String((p as any).description || ""));

            return (
              <div key={p.id} style={styles.cardWrap}>
                <div
                  style={styles.card}
                  role="button"
                  tabIndex={0}
                  onClick={() => router.push(`/projects/${p.id}`)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter" || e.key === " ") {
                      e.preventDefault();
                      router.push(`/projects/${p.id}`);
                    }
                  }}
                >
                  <div style={styles.cardTop}>
                    <div style={styles.cardTitle}>{name}</div>
                    <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                      <span
                        title={isImported ? "Uploaded from an old report" : "Surveyed using the app"}
                        style={{
                          fontSize: 11,
                          fontWeight: 800,
                          padding: "2px 8px",
                          borderRadius: 999,
                          whiteSpace: "nowrap",
                          background: isImported ? "#FEF3C7" : "#DCFCE7",
                          color: isImported ? "#92400E" : "#166534",
                        }}
                      >
                        {isImported ? "📄 Imported" : "📱 App survey"}
                      </span>
                      <span style={styles.badge}>Open</span>
                    </div>
                  </div>

                  <div style={styles.metaRow}>
                    <span style={styles.metaLabel}>Project ID</span>
                    <span style={styles.metaValue} title={p.id}>
                      {p.id}
                    </span>
                  </div>

                  <div style={styles.metaRow}>
                    <span style={styles.metaLabel}>Created</span>
                    <span style={styles.metaValue}>{dt || "—"}</span>
                  </div>

                  <div style={styles.metaRow}>
                    <span style={styles.metaLabel}>Last modified by</span>
                    <span style={styles.metaValue} title={modifiedBy}>
                      {modifiedBy}
                    </span>
                  </div>

                  <div style={styles.cardHint}>Click to view reports →</div>
                </div>

                <div style={styles.cardActions}>
                  <button
                    type="button"
                    style={styles.btnGhostSmall}
                    onClick={(e) => {
                      e.stopPropagation();
                      openEditModal(p);
                    }}
                  >
                    Edit
                  </button>

                  <button
                    type="button"
                    style={{
                      ...styles.btnGhostSmall,
                      borderColor: "#12B76A",
                      color: "#027A48",
                      opacity: finishingId === p.id ? 0.7 : 1,
                    }}
                    disabled={finishingId === p.id}
                    title="Mark this project finished and move it to Finished projects"
                    onClick={(e) => {
                      e.stopPropagation();
                      finishProject(p);
                    }}
                  >
                    {finishingId === p.id ? "Moving…" : "✓ Finished"}
                  </button>

                  <button
                    type="button"
                    style={{ ...styles.btnDangerSmall, opacity: isDeleting ? 0.7 : 1 }}
                    disabled={isDeleting}
                    onClick={(e) => {
                      e.stopPropagation();
                      deleteProject(p);
                    }}
                  >
                    {isDeleting ? "Deleting..." : "Delete"}
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {binOpen && (
        <div style={styles.modalOverlay}>
          <div
            style={{ ...styles.modal, width: "min(720px, 96vw)", maxHeight: "85vh", overflowY: "auto" }}
            onClick={(e) => e.stopPropagation()}
          >
            <div
              style={{
                display: "flex",
                alignItems: "center",
                justifyContent: "space-between",
                marginBottom: 6,
              }}
            >
              <div style={{ fontSize: 18, fontWeight: 800 }}>🗑 Recycle Bin</div>
              <button style={styles.clearBtn} onClick={() => setBinOpen(false)}>
                Close
              </button>
            </div>

            <div style={{ ...styles.subtitle, marginBottom: 14 }}>
              Deleted projects are kept for {retentionDays} days, then permanently removed.
            </div>

            {trashLoading ? (
              <div style={styles.stateBox}>Loading recycle bin...</div>
            ) : trashError ? (
              <div style={styles.stateBox}>{trashError}</div>
            ) : trashed.length === 0 ? (
              <div style={styles.stateBox}>Recycle bin is empty</div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                {trashed.map((p) => {
                  const left = daysLeft(p);
                  const deletedDt = p.deleted_at
                    ? new Date(p.deleted_at).toLocaleString()
                    : "—";
                  const isRestoring = restoringId === p.id;
                  const isPurging = purgingId === p.id;
                  const busy = isRestoring || isPurging;

                  return (
                    <div
                      key={p.id}
                      style={{
                        border: "1px solid #e2e8f0",
                        borderRadius: 10,
                        padding: 12,
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "space-between",
                        gap: 12,
                      }}
                    >
                      <div style={{ minWidth: 0 }}>
                        <div style={{ fontWeight: 700, marginBottom: 4 }}>
                          {safeName(p)}
                        </div>
                        <div style={{ fontSize: 12, color: "#64748b" }}>
                          Deleted: {deletedDt}
                        </div>
                        <div
                          style={{
                            fontSize: 12,
                            fontWeight: 600,
                            color: left <= 3 ? "#dc2626" : "#0f766e",
                          }}
                        >
                          {left > 0
                            ? `${left} day${left === 1 ? "" : "s"} left before permanent deletion`
                            : "Will be permanently deleted soon"}
                        </div>
                      </div>

                      <div style={{ display: "flex", gap: 8, flexShrink: 0 }}>
                        <button
                          type="button"
                          style={{ ...styles.btnGhostSmall, opacity: busy ? 0.7 : 1 }}
                          disabled={busy}
                          onClick={() => restoreProject(p)}
                        >
                          {isRestoring ? "Restoring..." : "Restore"}
                        </button>
                        <button
                          type="button"
                          style={{ ...styles.btnDangerSmall, opacity: busy ? 0.7 : 1 }}
                          disabled={busy}
                          onClick={() => deleteForever(p)}
                        >
                          {isPurging ? "Deleting..." : "Delete forever"}
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      )}

      {pendingImportFile && (
        <div
          style={styles.modalOverlay}
        >
          <div style={styles.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 18, fontWeight: 800, marginBottom: 6 }}>
              Date of this report
            </div>
            <div style={{ fontSize: 13, color: "#667085", marginBottom: 12 }}>
              Enter the date the survey was actually done. This sets the survey
              date on every point (otherwise they would carry today&apos;s
              import date). File:{" "}
              <b>{pendingImportFile.name}</b>
            </div>
            <div style={styles.formRow}>
              <div style={styles.formLabel}>Survey date *</div>
              <input
                style={styles.input}
                type="date"
                value={importDate}
                max={todayStr()}
                onChange={(e) => setImportDate(e.target.value)}
              />
            </div>
            <div style={styles.modalActions}>
              <button
                style={styles.btnGhost}
                onClick={() => setPendingImportFile(null)}
                disabled={importingDocx}
              >
                Cancel
              </button>
              <button
                style={styles.btnPrimary}
                disabled={importingDocx || !importDate}
                onClick={() => {
                  if (!importDate) {
                    toast("Please set the report date.");
                    return;
                  }
                  const f = pendingImportFile;
                  setPendingImportFile(null);
                  if (f) importOldDocx(f, importDate);
                }}
              >
                {importingDocx ? importProgress || "Importing…" : "Import report"}
              </button>
            </div>
          </div>
        </div>
      )}

      {pwOpen && (
        <div
          style={styles.modalOverlay}
        >
          <div style={styles.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 18, fontWeight: 800, marginBottom: 10 }}>
              Change password
            </div>

            {pwOk ? (
              <>
                <div
                  style={{
                    background: "#dcfce7",
                    border: "1px solid #86efac",
                    color: "#166534",
                    borderRadius: 8,
                    padding: "10px 12px",
                    fontSize: 14,
                    marginBottom: 12,
                  }}
                >
                  ✓ Your password has been changed. Use the new password next
                  time you log in.
                </div>
                <div style={styles.modalActions}>
                  <button style={styles.btnPrimary} onClick={() => setPwOpen(false)}>
                    Done
                  </button>
                </div>
              </>
            ) : (
              <>
                <div style={styles.formRow}>
                  <div style={styles.formLabel}>Current password *</div>
                  <input
                    style={styles.input}
                    type={pwShow ? "text" : "password"}
                    value={pwCurrent}
                    onChange={(e) => setPwCurrent(e.target.value)}
                    placeholder="Your current password"
                    autoComplete="current-password"
                  />
                </div>

                <div style={styles.formRow}>
                  <div style={styles.formLabel}>New password *</div>
                  <input
                    style={styles.input}
                    type={pwShow ? "text" : "password"}
                    value={pwNew}
                    onChange={(e) => setPwNew(e.target.value)}
                    placeholder="At least 6 characters"
                    autoComplete="new-password"
                  />
                </div>

                <div style={styles.formRow}>
                  <div style={styles.formLabel}>Confirm new password *</div>
                  <input
                    style={styles.input}
                    type={pwShow ? "text" : "password"}
                    value={pwConfirm}
                    onChange={(e) => setPwConfirm(e.target.value)}
                    placeholder="Re-type the new password"
                    autoComplete="new-password"
                    onKeyDown={(e) => {
                      if (e.key === "Enter" && !pwBusy) submitChangePassword();
                    }}
                  />
                </div>

                <label
                  style={{
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                    fontSize: 13,
                    color: "#475569",
                    marginTop: 4,
                    cursor: "pointer",
                  }}
                >
                  <input
                    type="checkbox"
                    checked={pwShow}
                    onChange={(e) => setPwShow(e.target.checked)}
                  />
                  Show passwords
                </label>

                {pwErr ? (
                  <div
                    style={{
                      background: "#fee2e2",
                      border: "1px solid #fca5a5",
                      color: "#991b1b",
                      borderRadius: 8,
                      padding: "10px 12px",
                      fontSize: 14,
                      marginTop: 12,
                    }}
                  >
                    {pwErr}
                  </div>
                ) : null}

                <div style={styles.modalActions}>
                  <button
                    style={styles.btnGhost}
                    onClick={() => setPwOpen(false)}
                    disabled={pwBusy}
                  >
                    Cancel
                  </button>
                  <button
                    style={{ ...styles.btnPrimary, opacity: pwBusy ? 0.7 : 1 }}
                    onClick={submitChangePassword}
                    disabled={pwBusy}
                  >
                    {pwBusy ? "Saving…" : "Change password"}
                  </button>
                </div>
              </>
            )}
          </div>
        </div>
      )}

      {newOpen && (
        <div style={styles.modalOverlay}>
          <div style={styles.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 18, fontWeight: 800, marginBottom: 10 }}>
              Create Project
            </div>

            <div style={styles.formRow}>
              <div style={styles.formLabel}>Name *</div>
              <input
                style={styles.input}
                value={newName}
                onChange={(e) => setNewName(e.target.value)}
                placeholder="Project name"
              />
            </div>

            <div style={styles.formRow}>
              <div style={styles.formLabel}>Description</div>
              <textarea
                style={styles.textarea}
                value={newDesc}
                onChange={(e) => setNewDesc(e.target.value)}
                placeholder="Optional description"
              />
            </div>

            <div style={styles.modalActions}>
              <button style={styles.btnGhost} onClick={() => setNewOpen(false)}>
                Cancel
              </button>
              <button
                style={{ ...styles.btnPrimary, opacity: creating ? 0.7 : 1 }}
                onClick={createProject}
                disabled={creating}
              >
                {creating ? "Creating..." : "Create"}
              </button>
            </div>
          </div>
        </div>
      )}

      {editOpen && (
        <div
          style={styles.modalOverlay}
        >
          <div style={styles.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 18, fontWeight: 800, marginBottom: 10 }}>
              Edit Project
            </div>

            <div style={styles.formRow}>
              <div style={styles.formLabel}>Project name *</div>
              <input
                style={styles.input}
                value={editName}
                onChange={(e) => setEditName(e.target.value)}
                placeholder="Project name"
              />
            </div>

            <div style={styles.formRow}>
              <div style={styles.formLabel}>Description</div>
              <textarea
                style={styles.textarea}
                value={editDesc}
                onChange={(e) => setEditDesc(e.target.value)}
                placeholder="Optional description"
              />
            </div>

            <div style={styles.modalActions}>
              <button
                style={styles.btnGhost}
                onClick={() => setEditOpen(false)}
                disabled={savingEdit}
              >
                Cancel
              </button>
              <button
                style={{ ...styles.btnPrimary, opacity: savingEdit ? 0.7 : 1 }}
                onClick={updateProject}
                disabled={savingEdit}
              >
                {savingEdit ? "Saving..." : "Save Changes"}
              </button>
            </div>
          </div>
        </div>
      )}

      {combineOpen && (
        <div
          style={styles.modalOverlay}
        >
          <div
            style={{ ...styles.modal, maxHeight: "90vh", overflowY: "auto" }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{ fontSize: 18, fontWeight: 800, marginBottom: 4 }}>
              🔗 Combine Projects
            </div>
            <div style={{ fontSize: 13, color: "#667085", marginBottom: 12, lineHeight: 1.5 }}>
              Tick 2 or more projects <b>in the order you want them joined</b>. A new project is
              created with all their reports &amp; photos renumbered as one sequence. The original
              projects are <b>not changed</b>.
            </div>

            <div style={styles.formLabel}>Projects to combine</div>
            <div
              style={{
                maxHeight: 260,
                overflowY: "auto",
                border: "1px solid #E4E7EC",
                borderRadius: 10,
                padding: 6,
                marginBottom: 12,
              }}
            >
              {projects.map((p) => {
                const order = combineSelected.indexOf(p.id);
                const checked = order >= 0;
                return (
                  <label
                    key={p.id}
                    style={{
                      display: "flex",
                      alignItems: "center",
                      gap: 10,
                      padding: "8px 10px",
                      borderRadius: 8,
                      cursor: "pointer",
                      background: checked ? "#EFF6FF" : "transparent",
                    }}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleCombine(p.id)}
                      disabled={combining}
                    />
                    {checked && (
                      <span
                        style={{
                          background: "#111",
                          color: "#fff",
                          borderRadius: 999,
                          minWidth: 20,
                          height: 20,
                          display: "inline-flex",
                          alignItems: "center",
                          justifyContent: "center",
                          fontSize: 12,
                          fontWeight: 800,
                        }}
                      >
                        {order + 1}
                      </span>
                    )}
                    <span style={{ fontWeight: 600, color: "#111" }}>{safeName(p)}</span>
                  </label>
                );
              })}
              {!projects.length && (
                <div style={{ padding: 10, color: "#98A2B3" }}>No projects to combine.</div>
              )}
            </div>

            {combineSelected.length >= 2 && (
              <>
                <div style={styles.formLabel}>Starting KM for each project</div>
                <div
                  style={{
                    border: "1px solid #E4E7EC",
                    borderRadius: 10,
                    padding: 8,
                    marginBottom: 6,
                  }}
                >
                  {combineSelected.map((id, i) => {
                    const p = projects.find((x) => x.id === id) || ({} as ProjectRow);
                    return (
                      <div
                        key={id}
                        style={{ display: "flex", alignItems: "center", gap: 8, padding: "4px 2px" }}
                      >
                        <span
                          style={{
                            background: "#111",
                            color: "#fff",
                            borderRadius: 999,
                            minWidth: 20,
                            height: 20,
                            display: "inline-flex",
                            alignItems: "center",
                            justifyContent: "center",
                            fontSize: 12,
                            fontWeight: 800,
                            flexShrink: 0,
                          }}
                        >
                          {i + 1}
                        </span>
                        <span
                          style={{
                            flex: 1,
                            minWidth: 0,
                            fontWeight: 600,
                            color: "#111",
                            overflow: "hidden",
                            textOverflow: "ellipsis",
                            whiteSpace: "nowrap",
                          }}
                        >
                          {safeName(p)}
                        </span>
                        <input
                          inputMode="decimal"
                          placeholder={i === 0 ? "0" : "continue"}
                          value={combineStartKm[id] ?? (i === 0 ? "0" : "")}
                          onChange={(e) =>
                            setCombineStartKm((prev) => ({ ...prev, [id]: e.target.value }))
                          }
                          disabled={combining}
                          style={{
                            width: 96,
                            height: 34,
                            borderRadius: 8,
                            border: "1px solid #D0D5DD",
                            padding: "0 10px",
                            fontWeight: 700,
                            outline: "none",
                            textAlign: "right",
                          }}
                        />
                        <span style={{ fontSize: 12, color: "#667085", flexShrink: 0 }}>km</span>
                      </div>
                    );
                  })}
                </div>
                <div style={{ fontSize: 12, color: "#667085", marginBottom: 12, lineHeight: 1.5 }}>
                  Where each project&apos;s KM should begin. The first is usually <b>0</b>; leave a
                  box blank to continue from the project above it.
                </div>
              </>
            )}

            <div style={styles.formLabel}>New combined project name</div>
            <input
              style={styles.input as any}
              value={combineName}
              onChange={(e) => setCombineName(e.target.value)}
              placeholder={
                combineSelected.length
                  ? combineSelected
                      .map((id) => safeName(projects.find((p) => p.id === id) || ({} as ProjectRow)))
                      .join(" + ")
                  : "e.g. Full Route (Stage 1 + 2 + 3)"
              }
              disabled={combining}
            />

            {/* Sticky footer so Cancel/Combine stay visible once the KM list
                makes the modal taller than the screen (was scrolling off). */}
            <div
              style={{
                ...styles.modalActions,
                position: "sticky",
                bottom: 0,
                background: "#fff",
                paddingTop: 12,
                marginTop: 4,
                borderTop: "1px solid #EAECF0",
              }}
            >
              <button
                style={styles.btnGhost}
                onClick={() => setCombineOpen(false)}
                disabled={combining}
              >
                Cancel
              </button>
              <button
                style={{ ...styles.btnPrimary, opacity: combining || combineSelected.length < 2 ? 0.6 : 1 }}
                onClick={runCombine}
                disabled={combining || combineSelected.length < 2}
              >
                {combining
                  ? "Combining…"
                  : `Combine ${combineSelected.length || ""} project${combineSelected.length === 1 ? "" : "s"}`}
              </button>
            </div>
          </div>
        </div>
      )}

      {bulkOpen && (
        <div style={styles.bulkFullPage}>
          <div style={styles.bulkFullPageCard}>
            <div
              style={{
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
                gap: 10,
                flexWrap: "wrap",
              }}
            >
              <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
                <button
                  style={styles.btnGhost}
                  onClick={() => setBulkOpen(false)}
                  disabled={importing}
                  title="Back to the projects list"
                >
                  ← Back
                </button>
                <div style={{ fontSize: 18, fontWeight: 800 }}>
                  Bulk Import — enter data in the web or upload Excel
                </div>
              </div>
              <button style={styles.btnGhost} onClick={resetBulk} disabled={importing}>
                Clear
              </button>
            </div>

            <div style={{ marginTop: 10, fontSize: 13, color: "#475467", lineHeight: 1.6 }}>
              <b>Single master file format:</b>
              <br />
              Required columns:
              <br />
              <b>point_key</b>, <b>latitude</b>, <b>longitude</b>, <b>category</b>
              <br />
              Optional columns:
              <br />
              <b>description</b>, <b>file_name</b>, <b>image_key</b>, <b>action</b> / <b>actions</b> / <b>difficulty</b>
              <br />
              Supports <b>CSV, TXT, XLSX, XLS</b>
              <br />
              <br />
              <b>Accepted latitude / longitude examples:</b>
              <br />
              <b>19.17189</b> and <b>72.54298</b>
              <br />
              <b>N19.17189</b> and <b>E72.54298</b>
              <br />
              <b>N19 10.313</b> and <b>E72 32.578</b>
              <br />
              <br />
              Preview file now includes:
              <br />
              <b>location</b> = improved reverse geocoded address
              <br />
              <b>leg_kms</b> = road distance from the previous point
              <br />
              <b>kms</b> = cumulative road distance along the route
              <br />
              <b>km_measured_by</b> = &quot;road&quot;, or &quot;straight line&quot; for a leg that
              could not be routed
              <br />
              <br />
              One <b>point_key</b> inside one project can be imported only once.
            </div>

            <div
              style={{
                display: "grid",
                gridTemplateColumns: "1fr 1fr",
                gap: 10,
                marginTop: 12,
              }}
            >
              <div>
                <div style={styles.formLabel}>Select Project</div>
                <div style={{ display: "flex", gap: 8 }}>
                  <select
                    style={{ ...(styles.input as any), flex: 1 }}
                    value={bulkProjectId}
                    onChange={(e) => handleBulkProjectChange(e.target.value)}
                    disabled={importing || gridLoading}
                  >
                    {projects.map((p) => (
                      <option key={p.id} value={p.id}>
                        {safeName(p)} ({p.id.slice(0, 8)}…)
                      </option>
                    ))}
                  </select>
                  <button
                    type="button"
                    onClick={createProjectInline}
                    disabled={importing || gridLoading}
                    title="Create a brand-new project and start adding its reports here"
                    style={{
                      padding: "0 14px",
                      borderRadius: 10,
                      border: "1px solid #111",
                      background: "#111",
                      color: "#fff",
                      fontWeight: 900,
                      fontSize: 13,
                      cursor: "pointer",
                      whiteSpace: "nowrap",
                    }}
                  >
                    ＋ New project
                  </button>
                </div>
                {entryMode === "grid" && (
                  <div style={{ fontSize: 12, color: "#667085", marginTop: 6 }}>
                    Changing the project here loads <b>its</b> reports into the grid to edit.
                  </div>
                )}
              </div>

              <div>
                <div style={styles.formLabel}>Storage</div>
                <div style={{ ...styles.input, display: "flex", alignItems: "center", color: "#666" }}>
                  S3 (configured server-side)
                </div>
              </div>
            </div>

            <div style={{ marginTop: 10 }}>
              <div style={styles.formLabel}>Category / Difficulty Handling</div>
              <div style={styles.categoryHelpBox}>
                Known categories are normalized automatically. New/custom categories are allowed. The <b>action / actions / difficulty</b> column is saved exactly as provided into both the <b>difficulty</b> field and the <b>remarks_action</b> field in <b>reports</b>.
              </div>
            </div>

            {/* Data entry mode: upload the Excel master file, or type/paste the
                same data in an Excel-style grid right here in the web. */}
            <div style={{ display: "flex", gap: 8, marginTop: 12, flexWrap: "wrap" }}>
              {(
                [
                  { key: "grid", label: "⌨️ Enter data in web (Excel grid)" },
                  { key: "file", label: "📄 Upload Excel file" },
                ] as const
              ).map((m) => (
                <button
                  key={m.key}
                  type="button"
                  onClick={() => setEntryMode(m.key)}
                  disabled={importing}
                  style={{
                    padding: "9px 16px",
                    borderRadius: 999,
                    border: entryMode === m.key ? "2px solid #111" : "1px solid #D0D5DD",
                    background: entryMode === m.key ? "#111" : "#fff",
                    color: entryMode === m.key ? "#fff" : "#344054",
                    fontWeight: 900,
                    fontSize: 13,
                    cursor: "pointer",
                  }}
                >
                  {m.label}
                </button>
              ))}
            </div>

            <div
              style={{
                display: "grid",
                gridTemplateColumns: "1fr 1fr",
                gap: 10,
                marginTop: 12,
              }}
            >
              {entryMode === "file" ? (
                <div>
                  <div style={styles.formLabel}>Master file</div>
                  <input
                    ref={masterInputRef}
                    type="file"
                    accept=".csv,.txt,.xlsx,.xls"
                    onChange={handleMasterFileChange}
                  />
                  {masterFile && (
                    <div style={styles.fileMeta}>
                      {masterFile.name} • {masterFile.size} bytes
                    </div>
                  )}
                  {masterPreview && <pre style={styles.previewBox}>{masterPreview}</pre>}
                  {previewReady && routeMeasure && routeMeasure.totalLegs > 0 && (
                    <div
                      style={{
                        marginTop: 10,
                        padding: "10px 12px",
                        borderRadius: 12,
                        fontSize: 12,
                        fontWeight: 800,
                        lineHeight: 1.5,
                        border:
                          routeMeasure.straightLegs > 0
                            ? "1px solid #FEC84B"
                            : "1px solid #A6F4C5",
                        background: routeMeasure.straightLegs > 0 ? "#FFFAEB" : "#F6FEF9",
                        color: routeMeasure.straightLegs > 0 ? "#B54708" : "#027A48",
                      }}
                    >
                      {routeMeasure.straightLegs === 0 ? (
                        <>
                          ✓ All {routeMeasure.totalLegs} distances were measured along the road.
                        </>
                      ) : routeMeasure.straightLegs >= routeMeasure.totalLegs ? (
                        <>
                          ⚠ None of the {routeMeasure.totalLegs} distances could be measured along
                          the road, so every <b>kms</b> below is a straight line and will read
                          short against Google.
                          {routeMeasure.code === "UNCONFIGURED"
                            ? " No directions key is set on the server (ORS_API_KEY)."
                            : routeMeasure.detail
                              ? ` Reason: ${routeMeasure.detail}`
                              : ""}
                        </>
                      ) : (
                        <>
                          ⚠ {routeMeasure.straightLegs} of {routeMeasure.totalLegs} distances could
                          not be measured along the road and are straight lines, so those legs read
                          short. The <b>km_measured_by</b> column in the preview says which.
                          {routeMeasure.detail ? ` Reason: ${routeMeasure.detail}` : ""}
                        </>
                      )}
                    </div>
                  )}
                  {previewReady && (
                    <div style={{ marginTop: 10 }}>
                      <button
                        type="button"
                        style={styles.btnPrimary}
                        onClick={downloadPreviewExcel}
                      >
                        Download Preview Excel
                      </button>
                      <div style={{ fontSize: 12, color: "#667085", marginTop: 6 }}>
                        Download this file, correct location / kms if needed, then upload the corrected Excel again.
                      </div>
                    </div>
                  )}
                </div>
              ) : (
                <div>
                  <div style={styles.formLabel}>Master data (web grid)</div>
                  <button
                    type="button"
                    onClick={() => loadProjectReportsIntoGrid()}
                    disabled={importing || gridLoading || !bulkProjectId}
                    style={{
                      marginTop: 4,
                      marginBottom: 4,
                      padding: "9px 14px",
                      borderRadius: 10,
                      border: "1px solid #111",
                      background: "#111",
                      color: "#fff",
                      fontWeight: 900,
                      fontSize: 13,
                      cursor: "pointer",
                    }}
                    title="Load this project's existing reports into the grid so you can edit them and add new ones"
                  >
                    {gridLoading ? "Loading…" : "✎ Edit existing reports (load into grid)"}
                  </button>
                  <div style={{ fontSize: 12, color: "#667085", marginTop: 6 }}>
                    <b>To edit:</b> click the button above to pull this project&apos;s existing reports into the
                    grid — change any cell, and <b>add new rows at the bottom</b> for new reports. Saving keeps
                    existing points (matched by point_key) updated and inserts the new ones.
                    <br />
                    <b>To add fresh:</b> just type rows. Copy from Excel and <b>paste into any cell</b> (separate
                    lat + long columns merge automatically). Both coordinates go in <b>one cell</b>:{" "}
                    <b>22.52518, 88.30578</b>. Required per row: point_key, lat long, category. Auto-saved every
                    2 seconds.
                    <br />
                    <b>Photos attach automatically:</b> name images by point number —{" "}
                    <b>1.1.jpg, 1.2.jpg, 1.3.jpg</b> all go to point 1 (any of jpg/png/webp) — and leave
                    file_name <b>empty</b>. Typed file names still work and win when provided.
                  </div>
                </div>
              )}

              <div>
                <div style={styles.formLabel}>Select Images (bulk)</div>
                <input
                  ref={imagesInputRef}
                  type="file"
                  multiple
                  accept="image/*"
                  onChange={handleImagesChange}
                />
                <div style={{ fontSize: 12, color: "#667085", marginTop: 6 }}>
                  Selected: <b>{imageFiles.length}</b> images
                </div>
              </div>
            </div>

            {entryMode === "grid" && (
              <BulkExcelGrid
                rows={gridRows}
                setRows={setGridRows}
                disabled={importing}
                savedAt={gridSavedAt}
              />
            )}

            {summary && (
              <div style={{ ...styles.stateBox, marginTop: 12 }}>
                <div style={{ fontWeight: 800, marginBottom: 8 }}>Import Summary</div>

                <div style={{ fontSize: 13, lineHeight: 1.7 }}>
                  Points read: <b>{summary.pointsRead}</b>
                  <br />
                  Reports used: <b>{summary.reportsCreatedOrUsed}</b>
                  <br />
                  Images selected: <b>{summary.imagesSelected}</b>
                  <br />
                  Images uploaded: <b>{summary.imagesUploaded}</b>
                  <br />
                  report_photos inserted: <b>{summary.photosInserted}</b>
                </div>

                {summary.duplicateSelectedImages.length > 0 && (
                  <div style={{ marginTop: 10, color: "#B42318", fontSize: 13 }}>
                    <b>Duplicate selected image names:</b>
                    <div style={styles.scrollBox}>
                      {summary.duplicateSelectedImages.map((f) => (
                        <div key={f}>{f}</div>
                      ))}
                    </div>
                  </div>
                )}

                {summary.duplicateMappingFiles.length > 0 && (
                  <div style={{ marginTop: 10, color: "#B42318", fontSize: 13 }}>
                    <b>Duplicate file_name values in master file:</b>
                    <div style={styles.scrollBox}>
                      {summary.duplicateMappingFiles.map((f) => (
                        <div key={f}>{f}</div>
                      ))}
                    </div>
                  </div>
                )}

                {summary.missingPointKeysInPointsCsv.length > 0 && (
                  <div style={{ marginTop: 10, color: "#B42318", fontSize: 13 }}>
                    <b>point_key used in master file images but missing in points:</b>
                    <div style={styles.scrollBox}>
                      {summary.missingPointKeysInPointsCsv.map((f) => (
                        <div key={f}>{f}</div>
                      ))}
                    </div>
                  </div>
                )}

                {summary.noGpsImages.length > 0 && (
                  <div style={{ marginTop: 10, color: "#7A5AF8", fontSize: 13 }}>
                    <b>NO_GPS images:</b>
                    <div style={styles.scrollBox}>
                      {summary.noGpsImages.map((f) => (
                        <div key={f}>{f}</div>
                      ))}
                    </div>
                  </div>
                )}

                {summary.missingFilesInUpload.length > 0 && (
                  <div style={{ marginTop: 10, color: "#B42318", fontSize: 13 }}>
                    <b>In master file but not selected:</b>
                    <div style={styles.scrollBox}>
                      {summary.missingFilesInUpload.map((f) => (
                        <div key={f}>{f}</div>
                      ))}
                    </div>
                  </div>
                )}

                {summary.extraFilesNotInMap.length > 0 && (
                  <div style={{ marginTop: 10, color: "#475467", fontSize: 13 }}>
                    <b>Selected images not present in master file (skipped):</b>
                    <div style={styles.scrollBox}>
                      {summary.extraFilesNotInMap.map((f) => (
                        <div key={f}>{f}</div>
                      ))}
                    </div>
                  </div>
                )}

                {summary.errors.length > 0 && (
                  <div style={{ marginTop: 10, color: "#B42318", fontSize: 13 }}>
                    <b>Errors / Warnings:</b>
                    <div style={styles.scrollBox}>
                      {summary.errors.map((e, idx) => (
                        <div key={idx}>{e}</div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            )}

            <div style={styles.modalActions}>
              <button
                style={styles.btnGhost}
                onClick={() => setBulkOpen(false)}
                disabled={importing}
              >
                Close
              </button>
              <button
                style={{ ...styles.btnPrimary, opacity: importing ? 0.7 : 1 }}
                onClick={runImportSingleMaster}
                disabled={importing}
              >
                {importing ? "Importing..." : "Run Import"}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ========= In-web Excel-style grid for bulk data entry =========
const gridBtnSmall: React.CSSProperties = {
  padding: "7px 12px",
  borderRadius: 10,
  border: "1px solid #D0D5DD",
  background: "#fff",
  color: "#344054",
  fontWeight: 900,
  fontSize: 12,
  cursor: "pointer",
};
const gridTh: React.CSSProperties = {
  padding: "8px 8px",
  fontSize: 12,
  fontWeight: 900,
  color: "#475467",
  background: "#F9FAFB",
  borderBottom: "1px solid #EAECF0",
  borderRight: "1px solid #F2F4F7",
  textAlign: "left",
  whiteSpace: "nowrap",
};
const gridTd: React.CSSProperties = {
  padding: 0,
  borderBottom: "1px solid #F2F4F7",
  borderRight: "1px solid #F2F4F7",
};

function BulkExcelGrid({
  rows,
  setRows,
  disabled,
  savedAt,
}: {
  rows: BulkGridRow[];
  setRows: React.Dispatch<React.SetStateAction<BulkGridRow[]>>;
  disabled?: boolean;
  savedAt?: string;
}) {
  const validCount = parseGridRows(rows).length;

  const setCell = (rowIdx: number, key: keyof BulkGridRow, value: string) => {
    setRows((prev) =>
      prev.map((r, i) => {
        if (i !== rowIdx) return r;
        // Setting the category auto-fills the standard description for it
        // (unless the operator has already typed their own description).
        if (key === "category") {
          return {
            ...r,
            category: value,
            description: descriptionForCategory(r.description, value),
          };
        }
        return { ...r, [key]: value };
      })
    );
  };

  // Paste straight from Excel: a multi-cell clipboard (tabs/newlines) fills
  // the grid starting at the cell being pasted into, adding rows as needed.
  const handlePaste = (
    rowIdx: number,
    colIdx: number,
    e: React.ClipboardEvent<HTMLInputElement | HTMLTextAreaElement>
  ) => {
    const text = e.clipboardData.getData("text");
    if (!text || (!text.includes("\t") && !text.includes("\n"))) return;
    // A multi-line paste WITHOUT tabs into the description cell is one
    // multi-line description (e.g. a bridge template), not multiple rows —
    // let the textarea take it as-is.
    if (GRID_COLUMNS[colIdx]?.key === "description" && !text.includes("\t")) return;
    e.preventDefault();
    const lines = text.replace(/\r/g, "").split("\n").filter((l) => l.trim() !== "");
    if (!lines.length) return;
    setRows((prev) => {
      const next = prev.map((r) => ({ ...r }));
      lines.forEach((line, li) => {
        const cells = line.split("\t");
        const target = rowIdx + li;
        while (next.length <= target) next.push(emptyGridRow());
        // Walk clipboard cells and grid columns with independent indices:
        // when Excel still has SEPARATE latitude + longitude columns, the two
        // numeric cells are merged into the single "lat, long" grid column.
        let ci = 0;
        let gi = colIdx;
        while (ci < cells.length) {
          const col = GRID_COLUMNS[gi];
          if (!col) break;
          let value = cells[ci].trim();
          if (col.key === "latlong" && ci + 1 < cells.length) {
            const nextCell = cells[ci + 1].trim();
            const cellIsFullPair =
              parseLatLongCell(value).lat != null && parseLatLongCell(value).lon != null;
            if (
              !cellIsFullPair &&
              parseSingleCoordinate(value, "lat") != null &&
              parseSingleCoordinate(nextCell, "lon") != null
            ) {
              value = `${value}, ${nextCell}`;
              ci += 1;
            }
          }
          next[target][col.key] = value;
          ci += 1;
          gi += 1;
        }
      });
      return next;
    });
  };

  const addRows = (n: number) =>
    setRows((prev) => [...prev, ...Array.from({ length: n }, () => emptyGridRow())]);
  const removeRow = (idx: number) =>
    setRows((prev) => (prev.length > 1 ? prev.filter((_, i) => i !== idx) : [emptyGridRow()]));
  const clearAll = async () => {
    if (await confirmDialog("Clear all grid rows?", { title: "Clear grid?", confirmText: "Clear", danger: true }))
      setRows(Array.from({ length: 5 }, () => emptyGridRow()));
  };
  const autoNumber = () =>
    setRows((prev) => prev.map((r, i) => ({ ...r, point_key: String(i + 1) })));

  const cellInput: React.CSSProperties = {
    width: "100%",
    border: "none",
    outline: "none",
    padding: "8px 8px",
    fontSize: 13,
    fontWeight: 700,
    color: "#101828",
    background: "transparent",
  };

  return (
    <div style={{ marginTop: 12 }}>
      <datalist id="bulk-grid-categories">
        {CATEGORY_OPTIONS.map((c) => (
          <option key={c} value={c} />
        ))}
      </datalist>
      <datalist id="bulk-grid-actions">
        <option value="green" />
        <option value="yellow" />
        <option value="red" />
      </datalist>

      <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap", marginBottom: 8 }}>
        <button type="button" onClick={() => addRows(1)} disabled={disabled} style={gridBtnSmall}>
          + Add row
        </button>
        <button type="button" onClick={() => addRows(10)} disabled={disabled} style={gridBtnSmall}>
          + Add 10 rows
        </button>
        <button
          type="button"
          onClick={autoNumber}
          disabled={disabled}
          style={gridBtnSmall}
          title="Fill point_key as 1, 2, 3... in row order"
        >
          Auto-number
        </button>
        <button type="button" onClick={clearAll} disabled={disabled} style={gridBtnSmall}>
          Clear grid
        </button>
        <span
          style={{
            marginLeft: "auto",
            fontSize: 12,
            fontWeight: 900,
            color: validCount ? "#027A48" : "#B42318",
          }}
        >
          {validCount} valid row{validCount === 1 ? "" : "s"} ready to import
        </span>
        {savedAt ? (
          <span style={{ fontSize: 12, fontWeight: 800, color: "#667085" }}>
            ✓ Auto-saved {savedAt}
          </span>
        ) : null}
      </div>

      <div style={{ overflowX: "auto", border: "1px solid #EAECF0", borderRadius: 12, maxHeight: "62vh", overflowY: "auto" }}>
        <table style={{ borderCollapse: "collapse", width: "100%", minWidth: 1080 }}>
          <thead>
            <tr>
              <th style={{ ...gridTh, width: 40 }}>#</th>
              {GRID_COLUMNS.map((c) => (
                <th key={c.key} style={{ ...gridTh, minWidth: c.width }}>
                  {c.label}
                </th>
              ))}
              <th style={{ ...gridTh, width: 40 }} />
            </tr>
          </thead>
          <tbody>
            {rows.map((row, ri) => (
              <tr key={ri}>
                <td
                  style={{
                    ...gridTd,
                    textAlign: "center",
                    color: "#98A2B3",
                    fontWeight: 900,
                    fontSize: 12,
                    padding: "8px 4px",
                  }}
                >
                  {ri + 1}
                </td>
                {GRID_COLUMNS.map((c, ci) =>
                  c.key === "description" ? (
                    <td key={c.key} style={gridTd}>
                      <div style={{ display: "flex", alignItems: "stretch" }}>
                        <textarea
                          value={row.description}
                          disabled={disabled}
                          rows={row.description.includes("\n") ? 4 : 1}
                          onChange={(e) => setCell(ri, "description", e.target.value)}
                          onPaste={(e) => handlePaste(ri, ci, e)}
                          placeholder="Type — or pick a standard text ▸"
                          style={{ ...cellInput, resize: "vertical", lineHeight: 1.35 }}
                        />
                        <select
                          value=""
                          disabled={disabled}
                          onChange={(e) => {
                            if (e.target.value) setCell(ri, "description", e.target.value);
                          }}
                          title="Insert a standard description for this category"
                          style={{
                            width: 24,
                            border: "none",
                            borderLeft: "1px solid #F2F4F7",
                            background: "#F9FAFB",
                            cursor: "pointer",
                            color: "#475467",
                            fontWeight: 900,
                          }}
                        >
                          <option value="">▾</option>
                          {descriptionTemplatesFor(row.category).map((t) => (
                            <option key={t} value={t}>
                              {t.replace(/\n/g, " ").slice(0, 70)}
                              {t.replace(/\n/g, " ").length > 70 ? "…" : ""}
                            </option>
                          ))}
                        </select>
                      </div>
                    </td>
                  ) : (
                    <td key={c.key} style={gridTd}>
                      <input
                        value={row[c.key]}
                        disabled={disabled}
                        onChange={(e) => setCell(ri, c.key, e.target.value)}
                        onPaste={(e) => handlePaste(ri, ci, e)}
                        list={
                          c.key === "category"
                            ? "bulk-grid-categories"
                            : c.key === "action"
                              ? "bulk-grid-actions"
                              : undefined
                        }
                        placeholder={
                          c.key === "point_key"
                            ? String(ri + 1)
                            : c.key === "latlong"
                              ? "22.52518, 88.30578"
                              : ""
                        }
                        style={cellInput}
                      />
                    </td>
                  )
                )}
                <td style={{ ...gridTd, textAlign: "center" }}>
                  <button
                    type="button"
                    onClick={() => removeRow(ri)}
                    disabled={disabled}
                    title="Remove this row"
                    style={{
                      border: "none",
                      background: "transparent",
                      color: "#B42318",
                      fontWeight: 900,
                      cursor: "pointer",
                      fontSize: 14,
                    }}
                  >
                    ✕
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

const styles: Record<string, React.CSSProperties> = {
  page: {
    padding: 24,
    fontFamily: "system-ui, -apple-system, Segoe UI, Roboto, Arial, sans-serif",
    background: "#F7F8FA",
    minHeight: "100vh",
    maxWidth: 1400,
    margin: "0 auto",
  },
  header: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: 12,
    flexWrap: "wrap",
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 16,
    padding: 16,
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
  },
  title: { fontSize: 22, fontWeight: 800, color: "#101828", lineHeight: 1.2 },
  subtitle: { fontSize: 13, color: "#667085", marginTop: 6 },
  headerRight: {
    display: "flex",
    gap: 10,
    alignItems: "center",
    flexWrap: "wrap",
    justifyContent: "flex-end",
  },
  exportGroup: { display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" },
  btnPrimary: {
    padding: "10px 12px",
    borderRadius: 12,
    border: "1px solid #111",
    background: "#111",
    color: "#fff",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 13,
  },
  btnGhost: {
    padding: "10px 12px",
    borderRadius: 12,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 13,
    color: "#344054",
  },
  btnDanger: {
    padding: "10px 12px",
    borderRadius: 12,
    border: "1px solid #FDA29B",
    background: "#FEF3F2",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 13,
    color: "#B42318",
  },
  btnGhostSmall: {
    flex: 1,
    padding: "9px 10px",
    borderRadius: 10,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 12,
    color: "#344054",
  },
  btnDangerSmall: {
    flex: 1,
    padding: "9px 10px",
    borderRadius: 10,
    border: "1px solid #FDA29B",
    background: "#FEF3F2",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 12,
    color: "#B42318",
  },
  // ---- Smart "find a report" search ----
  smartCard: {
    marginTop: 16,
    marginBottom: 6,
    background: "linear-gradient(135deg, #EEF2FF 0%, #F5F3FF 100%)",
    border: "1px solid #C7D2FE",
    borderRadius: 16,
    padding: 16,
    boxShadow: "0 1px 3px rgba(16,24,40,0.08)",
  },
  smartHead: { display: "flex", flexDirection: "column", gap: 2, marginBottom: 10 },
  smartTitle: { fontSize: 16, fontWeight: 800, color: "#3730A3" },
  smartHint: { fontSize: 13, color: "#4B5563" },
  smartInputRow: { display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" },
  smartInput: {
    flex: 1,
    minWidth: 220,
    border: "1px solid #C7D2FE",
    outline: "none",
    fontSize: 14,
    color: "#101828",
    background: "#fff",
    borderRadius: 12,
    padding: "11px 14px",
  },
  smartBtn: {
    padding: "11px 22px",
    borderRadius: 12,
    border: "none",
    background: "#4F46E5",
    color: "#fff",
    cursor: "pointer",
    fontWeight: 800,
    fontSize: 14,
  },
  smartClearBtn: {
    padding: "11px 14px",
    borderRadius: 12,
    border: "1px solid #C7D2FE",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 13,
    color: "#4338CA",
  },
  smartError: {
    marginTop: 12,
    padding: "10px 12px",
    borderRadius: 10,
    background: "#FEF2F2",
    border: "1px solid #FECACA",
    color: "#B91C1C",
    fontSize: 13,
  },
  smartState: { marginTop: 12, fontSize: 13, color: "#4B5563" },
  smartResults: { marginTop: 14, display: "flex", flexDirection: "column", gap: 10 },
  smartResultsCount: { fontSize: 12, fontWeight: 700, color: "#6B7280", textTransform: "uppercase", letterSpacing: 0.3 },
  smartResult: {
    display: "flex",
    gap: 12,
    justifyContent: "space-between",
    alignItems: "flex-start",
    background: "#fff",
    border: "1px solid #E5E7EB",
    borderRadius: 12,
    padding: "12px 14px",
    cursor: "pointer",
    boxShadow: "0 1px 2px rgba(16,24,40,0.05)",
  },
  smartResultMain: { display: "flex", flexDirection: "column", gap: 4, minWidth: 0, flex: 1 },
  smartRoute: { fontSize: 15, fontWeight: 800, color: "#111827" },
  smartResultName: { fontSize: 12, color: "#6B7280", wordBreak: "break-word" },
  smartSummaryLine: { fontSize: 13, color: "#374151", marginTop: 2 },
  smartObstacles: { display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center", marginTop: 4 },
  smartObstaclesLabel: { fontSize: 12, fontWeight: 700, color: "#6B7280" },
  smartChip: {
    fontSize: 11,
    fontWeight: 700,
    padding: "2px 8px",
    borderRadius: 999,
    background: "#FEF3C7",
    color: "#92400E",
  },
  smartMatched: { fontSize: 12, color: "#6B7280", marginTop: 2, display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" },
  smartMatchChip: {
    fontSize: 11,
    fontWeight: 700,
    padding: "1px 7px",
    borderRadius: 999,
    background: "#DBEAFE",
    color: "#1E40AF",
  },
  smartResultSide: { display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 8, whiteSpace: "nowrap" },
  smartTag: { fontSize: 11, fontWeight: 800, padding: "2px 8px", borderRadius: 999 },
  smartOpenBtn: { fontSize: 13, fontWeight: 800, color: "#4F46E5" },

  searchBar: { marginTop: 14, marginBottom: 14 },
  searchWrap: {
    display: "flex",
    alignItems: "center",
    gap: 10,
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 14,
    padding: "10px 12px",
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
  },
  searchIcon: { color: "#667085", fontSize: 14 },
  yearSelect: {
    padding: "8px 10px",
    borderRadius: 10,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 12,
    color: "#344054",
    outline: "none",
  },
  yearNote: {
    marginTop: 8,
    fontSize: 12,
    fontWeight: 700,
    color: "#667085",
    display: "flex",
    alignItems: "center",
    gap: 8,
  },
  yearClear: {
    padding: "4px 8px",
    borderRadius: 8,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 800,
    fontSize: 11,
    color: "#175CD3",
  },
  searchInput: { flex: 1, border: "none", outline: "none", fontSize: 14, color: "#101828" },
  clearBtn: {
    padding: "8px 10px",
    borderRadius: 10,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 12,
    color: "#344054",
  },
  stateBox: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 16,
    padding: 18,
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
  },
  grid: { display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: 12 },
  cardWrap: {
    display: "flex",
    flexDirection: "column",
    gap: 8,
  },
  card: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 16,
    padding: 14,
    color: "#101828",
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
    cursor: "pointer",
  },
  cardActions: {
    display: "flex",
    gap: 8,
  },
  cardTop: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: 10,
    marginBottom: 10,
  },
  cardTitle: { fontSize: 16, fontWeight: 800, lineHeight: 1.2 },
  badge: {
    fontSize: 12,
    fontWeight: 800,
    padding: "4px 10px",
    borderRadius: 999,
    border: "1px solid #D0D5DD",
    background: "#F9FAFB",
    color: "#344054",
    whiteSpace: "nowrap",
  },
  metaRow: {
    display: "flex",
    justifyContent: "space-between",
    gap: 10,
    padding: "8px 0",
    borderTop: "1px dashed #EAECF0",
  },
  metaLabel: { fontSize: 12, color: "#667085", fontWeight: 700 },
  metaValue: {
    fontSize: 12,
    color: "#101828",
    fontWeight: 700,
    maxWidth: 190,
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
  },
  cardHint: { marginTop: 10, fontSize: 12, color: "#475467", fontWeight: 700 },
  modalOverlay: {
    position: "fixed",
    inset: 0,
    background: "rgba(0,0,0,0.35)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    padding: 16,
    zIndex: 9999,
  },
  modal: {
    width: "min(640px, 100%)",
    background: "#fff",
    borderRadius: 16,
    border: "1px solid #EAECF0",
    padding: 16,
    boxShadow: "0 10px 30px rgba(0,0,0,0.15)",
  },
  modalWide: {
    width: "min(980px, 100%)",
    background: "#fff",
    borderRadius: 16,
    border: "1px solid #EAECF0",
    padding: 16,
    boxShadow: "0 10px 30px rgba(0,0,0,0.15)",
    maxHeight: "90vh",
    overflow: "auto",
  },
  // Bulk import is a FULL PAGE (covers the projects list, scrolls like a
  // normal page) instead of a cramped modal — the web grid needs the room.
  bulkFullPage: {
    position: "fixed",
    inset: 0,
    background: "#F7F8FA",
    overflowY: "auto",
    zIndex: 9999,
    padding: 24,
  },
  bulkFullPageCard: {
    width: "min(1280px, 100%)",
    margin: "0 auto",
    background: "#fff",
    borderRadius: 16,
    border: "1px solid #EAECF0",
    padding: 20,
    boxShadow: "0 10px 30px rgba(0,0,0,0.08)",
  },
  formRow: { marginTop: 10 },
  formLabel: { fontSize: 12, fontWeight: 800, color: "#344054", marginBottom: 6 },
  input: {
    width: "100%",
    padding: "10px 12px",
    borderRadius: 12,
    border: "1px solid #D0D5DD",
    outline: "none",
    fontSize: 14,
  },
  textarea: {
    width: "100%",
    padding: "10px 12px",
    borderRadius: 12,
    border: "1px solid #D0D5DD",
    outline: "none",
    fontSize: 14,
    minHeight: 90,
    resize: "vertical",
  },
  modalActions: { display: "flex", justifyContent: "flex-end", gap: 10, marginTop: 14 },
  scrollBox: {
    maxHeight: 160,
    overflow: "auto",
    marginTop: 6,
    border: "1px solid #EAECF0",
    borderRadius: 10,
    padding: 8,
    background: "#fff",
  },
  fileMeta: { marginTop: 6, fontSize: 12, color: "#667085" },
  previewBox: {
    marginTop: 8,
    background: "#F8FAFC",
    border: "1px solid #EAECF0",
    borderRadius: 10,
    padding: 10,
    fontSize: 12,
    lineHeight: 1.5,
    color: "#101828",
    whiteSpace: "pre-wrap",
    wordBreak: "break-word",
    maxHeight: 140,
    overflow: "auto",
  },
  categoryHelpBox: {
    marginTop: 4,
    background: "#F8FAFC",
    border: "1px solid #EAECF0",
    borderRadius: 10,
    padding: 10,
    fontSize: 12,
    lineHeight: 1.6,
    color: "#101828",
  },
};
