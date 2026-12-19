"use client";

import { toast } from "../../../components/Toast";
import {
  useSpellCheck,
  SpellCheckButton,
  SpellCheckFindings,
} from "../../../components/SpellCheck";
import { confirmDialog } from "../../../components/ConfirmDialog";
import PhotoAnnotator from "../../../components/PhotoAnnotator";
import PhotoCropper from "../../../components/PhotoCropper";
import { formatNeLat, formatNeLon, formatNePair } from "../../../lib/coordFormat";
import React, { useEffect, useMemo, useRef, useState } from "react";
import Link from "next/link";
import { useParams } from "next/navigation";
import { Editor } from "@tinymce/tinymce-react";

import { dbClient } from "../../../lib/dbClient";
import {
  generateProjectGPX,
  generateProjectGPXByReportIds,
} from "../../../lib/download";
import { descriptionForCategory } from "../../../lib/observationTemplates";
import { fetchPhotoBlob, loadCanvasSafeImage } from "../../../lib/authedImage";
import { replacePhotoImage } from "../../../lib/replacePhoto";
import { photoThumbUrl, showOriginalInstead } from "../../../lib/photoThumb";
import { findOverlongPoints, STD_PHOTO_H_IN } from "../../../lib/pointTextFit";
import { useTextFit, TextFitMeter, useFieldCap } from "../../../components/TextFitMeter";
import { pickStoredLocation } from "../../../lib/pointLocation";
import {
  pickLat as sharedPickLat,
  pickLon as sharedPickLon,
} from "../../../lib/pointCoords";
import {
  ownKm as sharedOwnKm,
  formatKm,
  haversineKm as sharedHaversineKm,
} from "../../../lib/pointKm";
import { composeObservation } from "../../../lib/observationTemplates";
import { listWithNewPoint } from "../../../lib/insertPointLocally";
import {
  buildStandardConclusionHtml,
  STANDARD_OBJECTIVE_DEFAULT,
  STANDARD_HINDRANCE_ROWS,
  STANDARD_HINDRANCE_CONSIDERATIONS,
  buildStandardRouteSummaryHtml,
} from "../../../lib/standardReportText";
import PizZip from "pizzip";

type VehicleMovement = "green" | "yellow" | "red" | "";
type VMFilter = "all" | "green" | "yellow" | "red" | "unset";

type ExportFormat = "docx" | "pdf" | "gpx";
type ExportMode = "listed" | "selectedOne" | "selectedSplit" | "all";

type ProjectRow = {
  id: string;
  name?: string | null;
  title?: string | null;
  project_name?: string | null;
  created_at?: string | null;
  client_logo_url?: string | null;
};

type ReportRow = {
  id: string;
  project_id: string;
  route_id?: string | null;
  category?: string | null;
  description?: string | null;
  remarks_action?: string | null;
  created_at: string;
  difficulty?: VehicleMovement | null; // ✅ DB column
  // Per-point risk override for the SUMMARY report's Score column
  // ("low" | "medium" | "high" | null = derive from difficulty colour).
  summary_risk?: string | null;
  sort_order?: number | null; // ✅ NEW (for inserting at exact position)
  photos?: ReportPhotoRow[]; // ✅ per-photo Word-export checkboxes in the table
  // NE Coordinates — editable in the Edit-report form. latitude/longitude are the
  // primary columns; loc_lat/loc_lon are the mobile-capture fallback.
  latitude?: number | null;
  longitude?: number | null;
  loc_lat?: number | null;
  loc_lon?: number | null;
  // KM (chainage) of this point, as stored on the report. Either column may be
  // present depending on where the point came from (mobile capture / import).
  kms?: number | string | null;
  km?: number | string | null;
  // The place name printed in the report's LOCATION cell. Several columns
  // can carry it depending on where the point came from; the export reads
  // them in this order and so does rowLocation() below.
  location?: string | null;
  address?: string | null;
  resolved_location?: string | null;
  location_name?: string | null;
  /** Marked for the Summary report. Shared — everyone sees the same pins. */
  pinned?: number | boolean | null;
  /** 1 = print no category drawing for this point (the category itself stays). */
  hide_category_icon?: number | boolean | null;
};

type WatermarkOpts = { enabled: boolean; text: string };

type ManualPointRow = {
  report_id: string;
  user_id: string;
  seq: number;
  latitude: number;
  longitude: number;
  elevation?: number | null;
  accuracy?: number | null;
  timestamp?: string | null;
};
type PreparedFile = { fileName: string; blob: Blob | null; downloadUrl?: string };

// ========= ROUTE SURVEY TYPES =========
type PresetMap = { id: string; label: string; src: string };
type PickMode = "preset" | "upload";

// Which way round a GA / diagram drawing prints in the Word report.
// "landscape" lies flat across the page (the long-standing behaviour);
// "portrait" stands upright, same height, in its true proportions instead
// of being stretched sideways to fill the slot.
type GaOrient = "landscape" | "portrait";

// A picked diagram file is identified by name+size - the same key the
// wizard's duplicate check uses - so its orientation answer stays attached
// to the right drawing when another file is removed.
const gaFileKey = (f: { name: string; size: number }) => `${f.name}__${f.size}`;

// The landscape / portrait choice. Rendered as a plain function (not a
// component) so React keeps the buttons mounted across re-renders.
function renderGaOrientPicker(
  value: GaOrient,
  onChange: (next: GaOrient) => void,
  idPrefix: string
) {
  const opts: { key: GaOrient; label: string }[] = [
    { key: "landscape", label: "▭ Landscape" },
    { key: "portrait", label: "▯ Portrait" },
  ];
  return (
    <div style={{ display: "inline-flex", gap: 4 }} role="group" aria-label="Drawing orientation">
      {opts.map((o) => {
        const on = value === o.key;
        return (
          <button
            key={`${idPrefix}-${o.key}`}
            type="button"
            aria-pressed={on}
            onClick={() => onChange(o.key)}
            title={
              o.key === "landscape"
                ? "Prints lying flat across the page"
                : "Prints standing upright, in its true shape"
            }
            style={{
              padding: "4px 10px",
              borderRadius: 999,
              border: on ? "1px solid #1570EF" : "1px solid #D0D5DD",
              background: on ? "#EFF8FF" : "#FFFFFF",
              color: on ? "#175CD3" : "#667085",
              fontWeight: 900,
              fontSize: 12,
              cursor: "pointer",
              whiteSpace: "nowrap",
            }}
          >
            {o.label}
          </button>
        );
      })}
    </div>
  );
}

// ========= LOCATIONS TABLE ROW (OPTIONAL) =========
type RouteLocationRow = {
  id: string;
  label?: string | null;
  pin_type?: string | null;
  sort_order?: number | null;
};

function projectNameOf(p: ProjectRow | null) {
  return p?.name || p?.title || p?.project_name || "Project";
}

// A photo is an "annotation drawing" when it was made with the "Draw on photo"
// tool — those are uploaded as file_name "annotated_<timestamp>.jpg" and the S3
// url carries the same token. Used to offer the "Extract drawings" action.
function isDrawingPhoto(p: ReportPhotoRow): boolean {
  const fn = String(p?.file_name || "").toLowerCase();
  const url = String(p?.url || "").toLowerCase();
  return fn.startsWith("annotated") || url.includes("annotated");
}

function reportHasDrawings(r: ReportRow): boolean {
  return (r.photos || []).some(isDrawingPhoto);
}

// The KM (chainage) stored ON this report (what the Word export prints when a
// point has its own KM). Prefer `kms`, fall back to `km`. Returns NaN when the
// point has no numeric KM of its own (then the export computes a cumulative one).
// KM is decided in one place for the whole app - see lib/pointKm.ts - so the
// grid, the Excel sheet and the Word report can never disagree about it.
function ownKm(r: ReportRow): number {
  return sharedOwnKm(r as unknown as Record<string, unknown>);
}

/** This point's KM as text, blank when it has none of its own. */
function rowKmText(r: ReportRow): string {
  return formatKm(ownKm(r));
}

function rowLocation(r: ReportRow): string {
  // One shared rule - see lib/pointLocation.ts. The grid, the Excel sheet and
  // the Word report all used to decide this differently and disagree.
  return pickStoredLocation(r as unknown as Record<string, unknown>);
}

function fmtKm(n: number): string {
  return formatKm(n);
}

// Great-circle distance in km - the one formula, shared with the export and
// the Excel sheet so a measured chainage is identical in all three.
function haversineKm(lat1: number, lon1: number, lat2: number, lon2: number): number {
  return sharedHaversineKm(lat1, lon1, lat2, lon2);
}
// One shared rule - see lib/pointCoords.ts. The grid used to read only two
// columns, so a coordinate written by the NE upload into lat/ne_latitude was
// blank here while the report and the spreadsheet both had it.
function reportLat(r: ReportRow): number | null {
  return sharedPickLat(r as unknown as Record<string, unknown>);
}
function reportLon(r: ReportRow): number | null {
  return sharedPickLon(r as unknown as Record<string, unknown>);
}

// Scan points in display order and flag every point whose own KM is NOT greater
// than the previous point that had a KM — i.e. the chainage goes flat or
// backwards there (typically the "restart at 0" after combining projects).
// Returns a map: report id -> { prevKm } for the offending points.
function findKmOrderIssues(list: ReportRow[]): Map<string, { prevKm: number; thisKm: number }> {
  const issues = new Map<string, { prevKm: number; thisKm: number }>();
  let lastKm = NaN;
  for (const r of list) {
    const k = ownKm(r);
    if (Number.isFinite(k)) {
      if (Number.isFinite(lastKm) && k <= lastKm) {
        issues.set(r.id, { prevKm: lastKm, thisKm: k });
      }
      lastKm = k;
    }
  }
  return issues;
}

function sanitizeFileBaseName(name: string) {
  const cleaned = String(name || "")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, "_")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "");
  return cleaned.slice(0, 80) || "Export";
}

function displayDescription(raw: string) {
  const t = (raw || "").trim();
  if (!t) return "";
  return t.replace(/^considered\s*/i, "").trim();
}

function normalizeVM(v: any): VehicleMovement {
  const t = String(v ?? "").trim().toLowerCase();
  if (t === "green") return "green";
  if (t === "yellow" || t === "amber") return "yellow";
  if (t === "red") return "red";
  return "";
}

// The Remarks/Action text to show in the list — identical to what the Word/PDF
// report prints: the typed remark if there is one, otherwise the standard
// action for the point's colour. So every row always shows a line.
function remarksForList(r: { remarks_action?: string | null; difficulty?: any }): string {
  const note = String(r.remarks_action || "").trim();
  const COLOUR_ONLY = ["red", "yellow", "green", "-", "—", "--"];
  if (note && !COLOUR_ONLY.includes(note.toLowerCase())) return note;
  const k = normalizeVM(r.difficulty);
  if (k === "red") return "Don't go, Stop";
  if (k === "yellow") return "Go ahead with caution";
  return "Go ahead, Normal pass";
}

function vmDisplayToDb(v: string): VehicleMovement {
  const t = String(v || "").trim().toLowerCase();
  if (t === "green") return "green";
  if (t === "yellow") return "yellow";
  if (t === "red") return "red";
  return "";
}

async function getAuthUserFromApi() {
  const token =
    typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
  const res = await fetch("/api/auth/me", {
    method: "GET",
    credentials: "include",
    headers: token ? { Authorization: `Bearer ${token}` } : {},
  });
  if (!res.ok) throw new Error("Not logged in.");
  const data = await res.json().catch(() => ({} as any));
  const user = data?.user;
  if (!user?.id) throw new Error("Not logged in.");
  return user as { id: string };
}

function authHeaders() {
  const token =
    typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
  return token ? { Authorization: `Bearer ${token}` } : {};
}

async function parseJsonSafe(res: Response) {
  return res.json().catch(() => ({} as any));
}

async function apiRequestJson(url: string, init: RequestInit = {}) {
  const mergedHeaders: Record<string, string> = {
    ...(init.body ? { "Content-Type": "application/json" } : {}),
    ...authHeaders(),
    ...(init.headers as Record<string, string> | undefined),
  };
  const res = await fetch(url, {
    ...init,
    credentials: "include",
    headers: mergedHeaders,
  });
  const data = await parseJsonSafe(res);
  if (!res.ok) {
    // Spec: surface the server's `detail` field (real SQL error)
    // alongside `error`, with `code`/`sqlState` when present, so the
    // user-facing alert shows what actually went wrong instead of a
    // generic "Request failed".
    const detail =
      (data && (data.detail || data.error)) || `HTTP ${res.status}`;
    const codePart = data?.code ? ` [${data.code}]` : "";
    const sqlStatePart = data?.sqlState ? ` (sqlState ${data.sqlState})` : "";
    const err = new Error(`${detail}${codePart}${sqlStatePart}`) as Error & {
      status?: number;
      detail?: string;
      code?: string | null;
      sqlState?: string | null;
      response?: unknown;
    };
    err.status = res.status;
    err.detail = data?.detail || null;
    err.code = data?.code || null;
    err.sqlState = data?.sqlState || null;
    err.response = data;
    throw err;
  }
  return data;
}

async function updateReportVM(reportId: string, next: VehicleMovement) {
  const payload: any = { difficulty: next ? next : null };
  await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}`, {
    method: "PUT",
    body: JSON.stringify(payload),
  });
}

// Save the per-point "Summary risk" override (low/medium/high, "" = auto).
async function updateReportSummaryRisk(reportId: string, next: string) {
  await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}`, {
    method: "PUT",
    body: JSON.stringify({ summary_risk: next ? next : null }),
  });
}


async function uploadToBucket(bucket: string, path: string, file: File) {
  const normalizedPath = String(path || "").replace(/^\/+/, "").replace(/\\/g, "/");
  const slash = normalizedPath.lastIndexOf("/");
  const folderFromPath = slash > 0 ? normalizedPath.slice(0, slash) : normalizedPath || "uploads";
  const formData = new FormData();
  formData.append("folder", folderFromPath);
  formData.append("file", file);

  const res = await fetch("/api/upload", {
    method: "POST",
    credentials: "include",
    headers: authHeaders(),
    body: formData,
  });
  const data = await parseJsonSafe(res);
  if (!res.ok) throw new Error(data?.error || "Upload failed");
  return { path: String(data?.key || data?.path || path), publicUrl: String(data?.url || "") };
}

// A report_photos row can hold a photo OR a video; we tell them apart by the
// file extension on the URL/name (no schema change needed).
function isVideoUrl(u?: string | null): boolean {
  return /\.(mp4|mov|m4v|webm|avi|mkv|3gp|ogv|qt)(\?|#|$)/i.test(String(u || ""));
}

async function uploadReportPhotos(
  projectId: string,
  reportId: string,
  files: File[]
): Promise<ReportPhotoRow[]> {
  if (!files.length) return [];

  // Videos are large — cap at 50 MB so the upload path stays reliable.
  const MAX_VIDEO_BYTES = 50 * 1024 * 1024;
  for (const f of files) {
    const isVid = /^video\//i.test(f.type) || isVideoUrl(f.name);
    if (isVid && f.size > MAX_VIDEO_BYTES) {
      throw new Error(
        `Video "${f.name}" is ${(f.size / 1048576).toFixed(0)} MB — over the 50 MB limit. Please upload a shorter clip.`
      );
    }
  }

  // helper to read width/height
  async function getImageSize(file: File): Promise<{ width: number; height: number } | null> {
    try {
      const url = URL.createObjectURL(file);
      const img = new Image();
      const p = new Promise<{ width: number; height: number }>((resolve, reject) => {
        img.onload = () => resolve({ width: img.naturalWidth, height: img.naturalHeight });
        img.onerror = reject;
      });
      img.src = url;
      const size = await p;
      URL.revokeObjectURL(url);
      return size;
    } catch {
      return null;
    }
  }

  // Upload in parallel (faster) then insert DB rows once
  const uploads = await Promise.all(
    files.map(async (f, index) => {
      const safeName = f.name.replace(/[^\w.\-]+/g, "_");
      const uniquePrefix = `${Date.now()}_${index}_${Math.random().toString(36).slice(2, 8)}`;

      // Storage layout: reports/photos/<reportId>/<fileName>. The folder MUST
      // be keyed off the actual reports.id (NOT user.id, NOT projectId) so the
      // export query `WHERE report_id IN (...)` joins against report_photos.
      const storagePath = `reports/photos/${reportId}/${uniquePrefix}_${safeName}`;

      const size = await getImageSize(f);
      const uploaded = await uploadToBucket(REPORT_PHOTO_BUCKET, storagePath, f);

      return {
        report_id: reportId,
        url: uploaded.publicUrl,
        width: size?.width ?? null,
        height: size?.height ?? null,
      };
    })
  );

  const uniqueUploads = uploads.filter(
    (row, index, arr) => index === arr.findIndex((x) => x.url === row.url)
  );

  const res = await fetch(`/api/reports/${encodeURIComponent(reportId)}/photos`, {
    method: "POST",
    credentials: "include",
    headers: {
      "Content-Type": "application/json",
      ...authHeaders(),
    },
    body: JSON.stringify({
      photos: uniqueUploads.map((x) => ({
        url: x.url,
        width: x.width,
        height: x.height,
        file_name: x.url.split("/").pop() || null,
      })),
    }),
  });
  const data = await parseJsonSafe(res);
  if (!res.ok) {
    // Surface the server's actual detail (real SQL error) so the user
    // sees what failed instead of a generic "Failed to save report photos".
    console.error("[SAVE REPORT PHOTOS FRONTEND ERROR]", data);
    const detail =
      (data && (data.detail || data.error)) || `HTTP ${res.status}`;
    const codePart = data?.code ? ` [${data.code}]` : "";
    const sqlStatePart = data?.sqlState ? ` (sqlState ${data.sqlState})` : "";
    throw new Error(`${detail}${codePart}${sqlStatePart}`);
  }
  // The API answers with this report's photos, already signed, so the
  // caller can put them straight on the row without fetching anything.
  return (Array.isArray(data?.photos) ? data.photos : []) as ReportPhotoRow[];
}

function vmFilterLabel(f: VMFilter) {
  if (f === "all") return "ALL";
  if (f === "unset") return "UNSET";
  return f.toUpperCase();
}

function downloadBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

/**
 * Re-download a previously-prepared file. Prefers the local Blob (legacy
 * paths) but falls back to the server-side downloadUrl returned by the
 * two-step export flow, since the new export pipeline does not keep the
 * binary in memory on the client.
 */
function downloadPreparedFile(f: PreparedFile) {
  if (f.blob) {
    downloadBlob(f.blob, f.fileName);
    return;
  }
  if (f.downloadUrl) {
    const a = document.createElement("a");
    a.href = f.downloadUrl;
    a.download = f.fileName;
    a.rel = "noopener";
    document.body.appendChild(a);
    a.click();
    a.remove();
    return;
  }
  console.warn("[downloadPreparedFile] no blob and no downloadUrl");
}

/**
 * Result returned by fetchProjectExportDocx.
 *
 * Two-step delivery: the POST returns JSON with a downloadUrl that the
 * browser then GETs directly via a temporary <a download> click. `blob`
 * is left as null so the modal's existing `URL.createObjectURL(blob)`
 * download path is bypassed - the browser downloads the file from the
 * server URL natively, which sidesteps Chrome's "Failed to fetch / no
 * data found for resource" failure mode on large fetch responses.
 */
type OverlongPoint = { point: number; km: string; shortOfInches: number };
type ExportDocxResult = {
  blob: Blob | null;
  fileName: string;
  downloadUrl?: string;
  /** Points whose text pushed their photo onto the next page. */
  overlongPoints?: OverlongPoint[];
};

const DOCX_MIME =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

/**
 * Parse the filename out of a Content-Disposition header. Handles both the
 * RFC-5987 `filename*=UTF-8''...` form (which the route does not currently
 * emit but might in future) and the common `filename="..."` form.
 */
function parseContentDispositionFilename(headerValue: string | null): string | null {
  if (!headerValue) return null;
  const m = headerValue.match(/filename\*=UTF-8''([^;]+)|filename="?([^";]+)"?/i);
  const raw = m?.[1] || m?.[2];
  if (!raw) return null;
  try {
    return decodeURIComponent(raw.trim());
  } catch {
    return raw.trim();
  }
}

async function fetchProjectExportDocx(params: {
  projectId: string;
  reportIds?: string[];
  includePhotos?: boolean;
  includeGa?: boolean;
  fileName?: string;
  sort?: "asc" | "desc";
  format?: "docx" | "pdf";
  summaryMode?: boolean;
  watermark?: WatermarkOpts;
}): Promise<ExportDocxResult> {
  const token =
    typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
  const authHdrs: Record<string, string> = token ? { Authorization: `Bearer ${token}` } : {};
  const exportUrl = `/api/projects/${encodeURIComponent(params.projectId)}/export`;

  console.log("[EXPORT frontend start]", {
    projectId: params.projectId,
    selectedCount: params.reportIds?.length || 0,
    includePhotos: params.includePhotos,
  });

  // Use POST with a JSON body so the upstream Nginx never sees a multi-KB
  // ?reportIds=... query string (which triggers 414/431 above ~30 UUIDs).
  // Fall back to GET only when there is no selection at all.
  const useGet = !params.reportIds?.length;
  let res: Response;
  try {
    if (useGet) {
      const sp = new URLSearchParams();
      if (typeof params.includePhotos === "boolean") {
        sp.set("includePhotos", params.includePhotos ? "1" : "0");
      }
      if (typeof params.includeGa === "boolean") {
        sp.set("includeGa", params.includeGa ? "1" : "0");
      }
      if (params.fileName?.trim()) {
        sp.set("fileName", params.fileName.trim());
      }
      if (params.sort) sp.set("sort", params.sort);
      if (params.format === "pdf") sp.set("format", "pdf");
      if (params.watermark?.enabled && params.watermark.text.trim()) {
        sp.set("wm", "1");
        sp.set("wmText", params.watermark.text.trim());
      }
      const suffix = sp.toString() ? `?${sp.toString()}` : "";
      res = await fetch(`${exportUrl}${suffix}`, {
        method: "GET",
        credentials: "include",
        cache: "no-store",
        headers: { Accept: DOCX_MIME, ...authHdrs },
      });
    } else {
      res = await fetch(exportUrl, {
        method: "POST",
        credentials: "include",
        cache: "no-store",
        headers: {
          "Content-Type": "application/json",
          Accept: DOCX_MIME,
          ...authHdrs,
        },
        body: JSON.stringify({
          reportIds: params.reportIds,
          includePhotos: params.includePhotos,
          includeGa: params.includeGa,
          fileName: params.fileName?.trim() || undefined,
          sort: params.sort,
          format: params.format,
          summaryMode: params.summaryMode === true,
          watermark:
            params.watermark?.enabled && params.watermark.text.trim()
              ? { enabled: true, text: params.watermark.text.trim() }
              : undefined,
        }),
      });
    }
  } catch (err: any) {
    // Network-level abort (TLS, DNS, browser tab loss). Re-throw with the
    // full diagnostic so the catch in the modal logs it.
    console.error("[EXPORT frontend failed]", {
      name: err?.name,
      message: err?.message,
      stack: err?.stack,
    });
    throw err;
  }

  console.log("[EXPORT frontend response]", {
    ok: res.ok,
    status: res.status,
    contentType: res.headers.get("content-type"),
    contentLength: res.headers.get("content-length"),
    contentDisposition: res.headers.get("content-disposition"),
  });

  if (!res.ok) {
    // The route returns JSON on error; read it as text so we surface the
    // full body even if the server omitted Content-Type.
    const text = await res.text().catch(() => "");
    let parsedMessage: string | null = null;
    try {
      const j = JSON.parse(text);
      parsedMessage = j?.error || j?.message || null;
    } catch {
      // not JSON; fall through to raw text
    }
    throw new Error(parsedMessage || text || `Export failed with status ${res.status}`);
  }

  // Two-step delivery: parse the JSON envelope and trigger a native browser
  // download from the GET URL. We never read the DOCX body via fetch().
  let envelope: {
    success?: boolean;
    fileName?: string;
    downloadUrl?: string;
    bytes?: number;
    error?: string;
    overlongPoints?: Array<{ point: number; km: string; shortOfInches: number }>;
    missingPhotoPoints?: Array<{ point: number; km: string; reason: string }>;
  } = {};
  try {
    envelope = await res.json();
  } catch (err) {
    throw new Error("Export response was not JSON: " + (err as Error)?.message);
  }
  console.log("[EXPORT frontend envelope]", envelope);

  if (!envelope?.downloadUrl) {
    throw new Error(envelope?.error || "Export completed but download URL missing");
  }

  const ext = params.format === "pdf" ? "pdf" : "docx";
  const fileName =
    envelope.fileName ||
    (params.fileName?.trim()
      ? `${params.fileName.trim().replace(/\.(docx|pdf)$/i, "")}.${ext}`
      : `export.${ext}`);

  // Trigger native browser download. The browser fetches the binary itself
  // from the GET endpoint - no fetch() blob handling, no
  // ERR_CONTENT_LENGTH_MISMATCH, no "no data found for resource" race.
  if (typeof window !== "undefined") {
    try {
      const a = document.createElement("a");
      a.href = envelope.downloadUrl;
      a.download = fileName;
      a.rel = "noopener";
      document.body.appendChild(a);
      a.click();
      a.remove();
      console.log("[EXPORT frontend download triggered]", {
        downloadUrl: envelope.downloadUrl,
        fileName,
        bytes: envelope.bytes,
      });
    } catch (err) {
      console.error("[EXPORT frontend download click failed]", err);
      // Fall back to navigating the current window. The server sets
      // Content-Disposition: attachment so the browser will save the file
      // rather than navigate away from the app.
      window.location.href = envelope.downloadUrl;
    }
  }

  // Word puts a point's photo on the next page when its two text cells fill
  // the page on their own. The export measures that and says which points it
  // happened to, so the user can shorten them instead of finding out by
  // reading the finished report.
  const overlong = envelope.overlongPoints || [];
  if (overlong.length) {
    const where = overlong
      .slice(0, 6)
      .map((p) => (p.km ? `#${p.point} (KM ${p.km})` : `#${p.point}`))
      .join(', ');
    const more = overlong.length > 6 ? ` and ${overlong.length - 6} more` : '';
    const plural = overlong.length > 1 ? 's' : '';
    toast(
      `Photo moved to the next page on ${overlong.length} point${plural}: ${where}${more}.` +
        `\n\nThe Observation and Remarks on those points are too long to leave room ` +
        `for the picture. Shorten them and export again to keep each photo with its own table.`
    );
  }

  // A point whose photo could not be fetched prints "Photo not available".
  // That used to happen silently - the user only found it by reading the
  // finished report, which is exactly how it was reported to us.
  const noPhoto = envelope.missingPhotoPoints || [];
  if (noPhoto.length) {
    const where = noPhoto
      .slice(0, 6)
      .map((p) => (p.km ? `#${p.point} (KM ${p.km})` : `#${p.point}`))
      .join(", ");
    const more = noPhoto.length > 6 ? ` and ${noPhoto.length - 6} more` : "";
    const plural = noPhoto.length > 1 ? "s" : "";
    // Every point sharing one reason means one cause, worth naming.
    const reasons = Array.from(new Set(noPhoto.map((p) => p.reason)));
    const because =
      reasons.length === 1 && /deadline/i.test(reasons[0])
        ? "The export ran out of time fetching photos. Try exporting a smaller batch of points."
        : "Those photos could not be downloaded. Check they still open in the points list, then export again.";
    toast(
      `"Photo not available" printed on ${noPhoto.length} point${plural}: ${where}${more}.` +
        `\n\n${because}`
    );
  }

  return {
    blob: null,
    fileName,
    downloadUrl: envelope.downloadUrl,
    overlongPoints: overlong,
  };
}

function clamp(n: number, a: number, b: number) {
  return Math.max(a, Math.min(b, n));
}

function readAvgSecondsPerReport(includePhotos: boolean) {
  const key = includePhotos ? "docx_avg_sec_photo" : "docx_avg_sec_nophoto";
  const v = Number(localStorage.getItem(key) || "");
  return Number.isFinite(v) && v > 0 ? v : includePhotos ? 1.4 : 0.6;
}

function estimateSeconds(mode: ExportMode, count: number, includePhotos: boolean) {
  const per = readAvgSecondsPerReport(includePhotos);
  const base =
    mode === "all"
      ? 6
      : mode === "listed"
        ? 4
        : mode === "selectedOne"
          ? 3
          : mode === "selectedSplit"
            ? 4
            : 4;

  const est = Math.round(base + count * per);
  return clamp(est, 6, 10 * 60);
}

function parseStageRanges(input: string, total: number) {
  const out: Array<{ from: number; to: number; label: string }> = [];
  const parts = String(input || "")
    .split(",")
    .map((x) => x.trim())
    .filter(Boolean);

  const letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";

  for (let i = 0; i < parts.length; i++) {
    const p = parts[i];
    const m = p.match(/^(\d+)\s*-\s*(\d+)$/) || p.match(/^(\d+)$/);
    if (!m) continue;

    let from = Number(m[1]);
    let to = Number(m[2] ?? m[1]);

    if (!Number.isFinite(from) || !Number.isFinite(to)) continue;
    if (from < 1) from = 1;
    if (to < 1) to = 1;
    if (from > total) from = total;
    if (to > total) to = total;
    if (to < from) [from, to] = [to, from];

    const label = letters[i] || `S${i + 1}`;
    out.push({ from, to, label });
  }

  return out;
}

// ✅ fixed preview heights (ONLY sizing change; UI remains same)
const MAP_PREVIEW_HEIGHT = 320;
const GA_PREVIEW_HEIGHT = 220;

// Parse a single "lat, long" cell into numbers. Accepts comma or space
// separators and plain decimal degrees ("22.52518, 88.30578"). Returns null
// coords when the text can't be read as two numbers.
function parseLatLng(text: string): { lat: number | null; lon: number | null } {
  const raw = String(text || "").trim();
  if (!raw) return { lat: null, lon: null };
  let parts = raw.split(/[,;]+/).map((s) => s.trim()).filter(Boolean);
  if (parts.length === 1) parts = raw.split(/\s+/).map((s) => s.trim()).filter(Boolean);
  if (parts.length !== 2) return { lat: null, lon: null };
  const lat = Number(parts[0]);
  const lon = Number(parts[1]);
  return {
    lat: Number.isFinite(lat) ? lat : null,
    lon: Number.isFinite(lon) ? lon : null,
  };
}

// Row spacing (10, 20, 30, ...) and the decision about where an inserted
// row goes now both live on the server - see
// app/api/projects/[id]/reports/renumber and the afterReportId branch of
// app/api/projects/[id]/reports.


// ✅ Category options for new report creation (dropdown + custom)
// The Conclusion editor's toolbar. Deliberately limited to the formatting the
// Word export can actually render (see conclusionHtmlToOoxml in
// lib/reenaTemplateExport.ts) - a font-size or colour button would look like
// it worked in the box and then vanish from the document.
const CONCLUSION_TOOLS: Array<
  | { sep: true }
  | {
      cmd: string;
      label: string;
      title: string;
      style?: "b" | "i" | "u" | "s" | "hi";
      /** Argument for execCommand, e.g. the highlight colour. */
      value?: string;
      /**
       * Run this one with styleWithCSS ON. hiliteColor only works that way
       * in Chrome; everything else wants it OFF so the browser writes real
       * <b>/<i>/<u> tags rather than styled spans.
       */
      css?: boolean;
    }
> = [
  { cmd: "bold", label: "B", title: "Bold (Ctrl+B)", style: "b" },
  { cmd: "italic", label: "I", title: "Italic (Ctrl+I)", style: "i" },
  { cmd: "underline", label: "U", title: "Underline (Ctrl+U)", style: "u" },
  { cmd: "strikeThrough", label: "S", title: "Strikethrough", style: "s" },
  { sep: true },
  {
    cmd: "hiliteColor",
    value: "#FFFF00",
    css: true,
    label: "\u270E",
    title: "Highlight the selected text (yellow)",
    style: "hi",
  },
  {
    cmd: "hiliteColor",
    value: "transparent",
    css: true,
    label: "\u270E\u00D7",
    title: "Remove the highlight",
  },
  { sep: true },
  { cmd: "insertUnorderedList", label: "• List", title: "Bulleted list" },
  { cmd: "insertOrderedList", label: "1. List", title: "Numbered list" },
  { sep: true },
  { cmd: "justifyLeft", label: "\u2261\u2190", title: "Align left" },
  { cmd: "justifyCenter", label: "\u2261", title: "Centre" },
  { cmd: "justifyRight", label: "\u2192\u2261", title: "Align right" },
  { cmd: "justifyFull", label: "\u2261\u2261", title: "Justify" },
  { sep: true },
  { cmd: "removeFormat", label: "\u2715 Format", title: "Clear formatting" },
  { cmd: "undo", label: "\u21B6", title: "Undo (Ctrl+Z)" },
  { cmd: "redo", label: "\u21B7", title: "Redo (Ctrl+Y)" },
];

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


// ✅ report photos upload
const REPORT_PHOTO_BUCKET = "reports";
const REPORT_IMAGE_TABLE = "report_photos";

export default function ProjectReportsPage() {
  const params = useParams();
  const projectId = useMemo(() => {
    const id = (params as any)?.id;
    return Array.isArray(id) ? id[0] : id;
  }, [(params as any)?.id]);

  const [project, setProject] = useState<ProjectRow | null>(null);
  const [reports, setReports] = useState<ReportRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const fetchingRef = useRef(false);


  const [vmSaving, setVmSaving] = useState<Record<string, boolean>>({});
  // Saving state for the per-point "Summary risk" dropdown (Low/Medium/High).
  const [riskSaving, setRiskSaving] = useState<Record<string, boolean>>({});

  // Search + filter
  const [q, setQ] = useState("");
  const [vmFilter, setVmFilter] = useState<VMFilter>("all");

  // ✅ sorting UI label only (we still always keep "in-list order" by sort_order)
  const [sortDir, setSortDir] = useState<"asc" | "desc">("asc");

  // selection
  const [selected, setSelected] = useState<Record<string, boolean>>({});
  const [selMenuOpen, setSelMenuOpen] = useState(false);
  const selMenuRef = useRef<HTMLDivElement>(null);
  // Index of the last checkbox the user clicked — used for Shift+click range select.
  const lastSelectedIndexRef = useRef<number | null>(null);

  // watermark
  const [wmEnabled, setWmEnabled] = useState(true);
  const [wmText, setWmText] = useState("");
  const [wmDirty, setWmDirty] = useState(false);

  // Export modal
  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [exportFormat, setExportFormat] = useState<ExportFormat>("docx");
  const [exportMode, setExportMode] = useState<ExportMode>("listed");
  const [exportName, setExportName] = useState("");
  const [stageRanges, setStageRanges] = useState("1-12,13-14,15-25");
  const [includePhotos, setIncludePhotos] = useState(true);
  // Whether the GA drawing is included in the export (lets the user download a
  // "with GA" and a "without GA" version).
  const [includeGa, setIncludeGa] = useState(true);

  // Download progress modal
  const [dlOpen, setDlOpen] = useState(false);
  const [dlTitle, setDlTitle] = useState("");
  const [dlError, setDlError] = useState<string | null>(null);
  const [dlDone, setDlDone] = useState(false);
  const [dlSecondsLeft, setDlSecondsLeft] = useState(0);
  const [preparedFiles, setPreparedFiles] = useState<PreparedFile[]>([]);

  // ✅ GA setup modal gate before export
  const [gaSetupOpen, setGaSetupOpen] = useState(false);
  const [gaSetupReason, setGaSetupReason] = useState<string>("");

  // ✅ if GA already exists -> ask Edit or Skip
  const [gaChoiceOpen, setGaChoiceOpen] = useState(false);
  const [gaExistingPageId, setGaExistingPageId] = useState<string | null>(null);
  // When true, the GA setup modal was opened on its own (via the GA Drawing
  // button) to just edit — saving it returns to the list, not the export flow.
  const [gaStandalone, setGaStandalone] = useState(false);

  // ✅ Insert report modal (between rows)
  const [insertOpen, setInsertOpen] = useState(false);
  const [insertAfterId, setInsertAfterId] = useState<string | null>(null);

  // ✅ Manual points modal (report_path_points)
  const [manualPointsOpen, setManualPointsOpen] = useState(false);
  const [manualPointsReportId, setManualPointsReportId] = useState<string | null>(null);

  // ✅ Upload photos (for selected report)
  const [photoOpen, setPhotoOpen] = useState(false);
  const [photoReportId, setPhotoReportId] = useState<string | null>(null);

  // ✅ Edit report (category / description / remarks / difficulty)
  const [editOpen, setEditOpen] = useState(false);
  const [editReportRow, setEditReportRow] = useState<ReportRow | null>(null);

  // ✅ Create a new project from the selected reports
  const [creatingFromSel, setCreatingFromSel] = useState(false);
  const [fromSelOpen, setFromSelOpen] = useState(false);

  // Reorder-points modal (move any survey point to any position).
  const [reorderOpen, setReorderOpen] = useState(false);

  const projectName = projectNameOf(project);

  useEffect(() => {
    const def = `CONFIDENTIAL REPORT: ${projectName}`;
    setWmText((prev) => (wmDirty ? prev : prev?.trim() ? prev : def));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [projectName]);

  const watermarkOpts: WatermarkOpts = useMemo(() => {
    const def = `CONFIDENTIAL REPORT: ${projectName}`;
    return { enabled: wmEnabled, text: (wmText || def).trim() };
  }, [wmEnabled, wmText, projectName]);

  // ✅ NOTE:
  // We ALWAYS order the list by sort_order so insertion works exactly at a position.
  // sortDir controls ascending/descending display only.
  const fetchReports = async (searchText: string, dir: "asc" | "desc", filter: VMFilter) => {
    if (!projectId) return;
    if (fetchingRef.current) return;
    fetchingRef.current = true;

    try {
      const params = new URLSearchParams();
      const sText = searchText.trim();
      if (sText) params.set("search", sText);
      if (filter && filter !== "all") params.set("difficulty", filter);
      params.set("sort", dir);

      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/reports?${params.toString()}`, {
        method: "GET",
        credentials: "include",
        headers: authHeaders(),
      });
      const data = await parseJsonSafe(res);
      if (!res.ok) throw new Error(data?.error || "Failed to fetch reports");
      setReports(((data?.reports || data || []) as ReportRow[]) || []);
      setLoadError(null);
    } finally {
      fetchingRef.current = false;
    }
  };

  const load = async () => {
    if (!projectId) return;
    setLoading(true);
    setLoadError(null);
    try {
      const pRes = await fetch(`/api/projects/${encodeURIComponent(projectId)}`, {
        method: "GET",
        credentials: "include",
        headers: authHeaders(),
      });
      const pData = await parseJsonSafe(pRes);
      if (!pRes.ok) throw new Error(pData?.error || "Failed to fetch project");
      setProject((pData?.project || pData?.data || pData) as ProjectRow);

      await fetchReports(q, sortDir, vmFilter);
      setSelected({});
    } catch (e: any) {
      setLoadError(e?.message || "Failed to fetch reports");
    } finally {
      setLoading(false);
    }
  };

  const onChangeVM = async (reportId: string, value: string) => {
    const next = vmDisplayToDb(value);
    setVmSaving((p) => ({ ...p, [reportId]: true }));
    setReports((prev) => prev.map((r) => (r.id === reportId ? { ...r, difficulty: next || null } : r)));

    try {
      await updateReportVM(reportId, next);
    } catch (e: any) {
      await fetchReports(q, sortDir, vmFilter);
      toast(e?.message || String(e));
    } finally {
      setVmSaving((p) => ({ ...p, [reportId]: false }));
    }
  };

  // Per-point "Summary risk" dropdown: Low/Medium/High override that the
  // Summary report's Score column uses (blank = automatic from the colour).
  const onChangeSummaryRisk = async (reportId: string, value: string) => {
    const next = value === "low" || value === "medium" || value === "high" ? value : "";
    setRiskSaving((p) => ({ ...p, [reportId]: true }));
    setReports((prev) => prev.map((r) => (r.id === reportId ? { ...r, summary_risk: next || null } : r)));

    try {
      await updateReportSummaryRisk(reportId, next);
    } catch (e: any) {
      await fetchReports(q, sortDir, vmFilter);
      toast(e?.message || String(e));
    } finally {
      setRiskSaving((p) => ({ ...p, [reportId]: false }));
    }
  };

  // ✅ On page open, FORCE ascending fetch
  useEffect(() => {
    if (!projectId) return;

    (async () => {
      setLoading(true);
      setLoadError(null);
      try {
        setSortDir("asc");

        const pRes = await fetch(`/api/projects/${encodeURIComponent(projectId)}`, {
          method: "GET",
          credentials: "include",
          headers: authHeaders(),
        });
        const pData = await parseJsonSafe(pRes);
        if (!pRes.ok) throw new Error(pData?.error || "Failed to fetch project");
        setProject((pData?.project || pData?.data || pData) as ProjectRow);

        await fetchReports(q, "asc", vmFilter);
        setSelected({});
      } catch (e: any) {
        setLoadError(e?.message || "Failed to fetch reports");
      } finally {
        setLoading(false);
      }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [projectId]);

  useEffect(() => {
    if (!projectId) return;

    const t = setTimeout(() => {
      fetchReports(q, sortDir, vmFilter).catch((e: any) => {
        setLoadError(e?.message || "Failed to fetch reports");
      });
      setSelected({});
    }, 250);

    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [q, sortDir, vmFilter, projectId]);

  // close selection menu on outside click
  useEffect(() => {
    function onDown(e: MouseEvent) {
      if (!selMenuRef.current) return;
      if (!selMenuRef.current.contains(e.target as Node)) setSelMenuOpen(false);
    }
    function onKey(e: KeyboardEvent) {
      if (e.key === "Escape") setSelMenuOpen(false);
    }
    if (selMenuOpen) {
      document.addEventListener("mousedown", onDown);
      document.addEventListener("keydown", onKey);
    }
    return () => {
      document.removeEventListener("mousedown", onDown);
      document.removeEventListener("keydown", onKey);
    };
  }, [selMenuOpen]);

  const filteredSortedReports = useMemo(() => reports, [reports]);

  // Cumulative KM from the GPS points (first point = 0), exactly like the Word
  // export. Used to SHOW a KM when the point has no surveyed KM of its own, so
  // the list matches the report instead of showing a blank "—".
  const cumulativeKmById = useMemo(() => {
    const map = new Map<string, number>();
    let total = 0;
    filteredSortedReports.forEach((r, i) => {
      if (i === 0) {
        map.set(r.id, 0);
        return;
      }
      const prev = filteredSortedReports[i - 1];
      const lat = reportLat(r);
      const lon = reportLon(r);
      const plat = reportLat(prev);
      const plon = reportLon(prev);
      if (lat != null && lon != null && plat != null && plon != null) {
        total += haversineKm(plat, plon, lat, lon);
      }
      map.set(r.id, total);
    });
    return map;
  }, [filteredSortedReports]);
  // The KM to SHOW for a point: its own stored KM, else the cumulative GPS
  // distance (rounded) — same as the exported report.
  const displayKm = (r: ReportRow): number => {
    const own = ownKm(r);
    if (Number.isFinite(own)) return own;
    const c = cumulativeKmById.get(r.id);
    return c == null ? NaN : Math.round(c * 100) / 100;
  };

  // Points whose KM is not greater than the previous point's KM (chainage goes
  // flat/backwards). Drives the warning banner and the red KM highlight.
  const kmOrderIssues = useMemo(
    () => findKmOrderIssues(filteredSortedReports),
    [filteredSortedReports]
  );

  /**
   * Points with GPS but no place name stored.
   *
   * These are the rows reading "Set location". The report does work a name
   * out for them while it builds, so the document is not wrong - but the
   * name cannot be checked or corrected beforehand, and doing it during
   * the export is what makes a long export slow.
   */
  const missingLocationCount = useMemo(
    () =>
      reports.filter(
        (r) => !rowLocation(r) && reportLat(r) !== null && reportLon(r) !== null
      ).length,
    [reports]
  );

  const stats = useMemo(() => {
    const shown = filteredSortedReports.length;

    const last = filteredSortedReports.length
      ? new Date(
          [...filteredSortedReports].sort(
            (a, b) => new Date(b.created_at).getTime() - new Date(a.created_at).getTime()
          )[0].created_at
        ).toLocaleString()
      : "—";

    const selectedCount = filteredSortedReports.filter((r) => selected[r.id]).length;
    return { shown, last, selectedCount };
  }, [filteredSortedReports, selected]);

  // The points that the NEXT export will actually contain, in the order they
  // will appear in the file. "Selected points" renumbers them, so this - not
  // the whole project - is what the long-text warning must be measured on.
  const pointsForExport = useMemo(() => {
    if (exportMode === "selectedOne" || exportMode === "selectedSplit") {
      return filteredSortedReports.filter((r) => selected[r.id]);
    }
    if (exportMode === "all") return reports;
    return filteredSortedReports; // "listed"
  }, [exportMode, reports, filteredSortedReports, selected]);

  // Points whose OBSERVATION / REMARKS text is long enough to cost their photo
  // its size, or its place on the page. Measured here rather than on the
  // server so it always matches the points about to be exported, and so it
  // re-measures the moment the text or the selection changes.
  const longTextPoints = useMemo(
    () =>
      findOverlongPoints(
        pointsForExport.map((r, idx) => ({
          point: idx + 1,
          id: r.id,
          km: rowKmText(r),
          location: rowLocation(r),
          // The export prints composeObservation(description, category), so a
          // point with a blank description still shows its category sentence.
          observation: composeObservation(
            String(r.description ?? ""),
            String(r.category ?? "")
          ),
          remarks: String(r.remarks_action ?? ""),
        }))
      ),
    [pointsForExport]
  );

  const selectedIdsInOrder = useMemo(() => {
    return filteredSortedReports.filter((r) => selected[r.id]).map((r) => r.id);
  }, [filteredSortedReports, selected]);

  // In-page photo popup (lightbox) for the table thumbnails. Stores which
  // report + photo index is open; the photo list itself is derived from the
  // live `reports` state so the Word checkbox inside stays in sync.
  const [photoPreview, setPhotoPreview] = useState<{ reportId: string; index: number } | null>(null);
  // Drag position of the photo-preview modal (so it can be moved out of the
  // way). Reset to centre each time the modal opens.
  const [previewOffset, setPreviewOffset] = useState<{ x: number; y: number }>({ x: 0, y: 0 });
  const previewDragRef = useRef<{ sx: number; sy: number; bx: number; by: number } | null>(null);
  useEffect(() => {
    // Re-centre whenever the preview opens (or closes); keep the user's drag
    // while they page Prev/Next within the same report.
    setPreviewOffset({ x: 0, y: 0 });
  }, [photoPreview != null, photoPreview?.reportId]);
  // Draw-on-photo editor: which photo is being annotated (arrows / text labels).
  const [annotatePhoto, setAnnotatePhoto] = useState<{ url: string; reportId: string; photoId: string } | null>(null);
  const [cropPhoto, setCropPhoto] = useState<{ url: string; reportId: string; photoId: string } | null>(null);

  // Add a photo to a report straight from the photo preview.
  const addPhotoInputRef = useRef<HTMLInputElement | null>(null);
  const [addingPhoto, setAddingPhoto] = useState(false);
  const addPhotoToReport = async (reportId: string, files: FileList | null) => {
    const list = Array.from(files || []);
    if (!list.length || !projectId) return;
    setAddingPhoto(true);
    try {
      await uploadReportPhotos(projectId, reportId, list);
      await fetchReports(q, sortDir, vmFilter);
      // Jump the preview to the newly added (last) photo — the lightbox clamps
      // a too-big index to the last photo.
      setPhotoPreview((p) => (p && p.reportId === reportId ? { ...p, index: 9999 } : p));
      toast("Photo added.");
    } catch (e: any) {
      toast(e?.message || "Could not add the photo.");
    } finally {
      setAddingPhoto(false);
    }
  };

  // Tick/untick one photo of a report for the Word export, straight from the
  // table row. Optimistic update; reverts if the server rejects the change.
  const [photoToggling, setPhotoToggling] = useState<Record<string, boolean>>({});
  const togglePhotoInclude = async (reportId: string, photo: ReportPhotoRow) => {
    const currentlyIncluded =
      photo.include_in_export == null || Number(photo.include_in_export) !== 0;
    const next = !currentlyIncluded;
    const apply = (value: number) =>
      setReports((prev) =>
        prev.map((r) =>
          r.id === reportId
            ? {
                ...r,
                photos: (r.photos || []).map((p) =>
                  p.id === photo.id ? { ...p, include_in_export: value } : p
                ),
              }
            : r
        )
      );
    setPhotoToggling((prev) => ({ ...prev, [photo.id]: true }));
    apply(next ? 1 : 0);
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}/photos`, {
        method: "PATCH",
        body: JSON.stringify({ photoId: photo.id, include: next }),
      });
    } catch (e: any) {
      apply(next ? 0 : 1);
      toast(e?.message || "Failed to save photo selection");
    } finally {
      setPhotoToggling((prev) => {
        const copy = { ...prev };
        delete copy[photo.id];
        return copy;
      });
    }
  };

  // Open the animated route map (satellite flythrough over the report points).
  // Selection is stashed in localStorage so huge id lists don't blow up the URL.
  const openRouteMap = () => {
    if (!projectId) return;
    if (selectedIdsInOrder.length) {
      try {
        localStorage.setItem(`routemap_sel_${projectId}`, JSON.stringify(selectedIdsInOrder));
      } catch {
        /* ignore quota errors — page falls back to all reports */
      }
      window.open(`/projects/${encodeURIComponent(projectId)}/route3d?sel=1`, "_blank");
    } else {
      window.open(`/projects/${encodeURIComponent(projectId)}/route3d`, "_blank");
    }
  };

  // Finalized report manager (upload/download the stored .docx from S3).
  const openFinalized = () => {
    if (!projectId) return;
    window.open(`/projects/${encodeURIComponent(projectId)}/finalized`, "_blank");
  };

  // ---- Stage Summary editor: edit the category/count rows that go into the
  // Word export's Stage Summary table. Starts from the auto-computed rows; a
  // saved override replaces them in the export (in the saved order).
  type StageRow = { label: string; count: number };
  const [stageOpen, setStageOpen] = useState(false);
  const [stageRows, setStageRows] = useState<StageRow[]>([]);
  const [stageOverridden, setStageOverridden] = useState(false);
  const [stageLoading, setStageLoading] = useState(false);
  const [stageSaving, setStageSaving] = useState(false);
  const openStageSummary = async () => {
    if (!projectId) return;
    setStageOpen(true);
    setStageLoading(true);
    try {
      const data = await apiRequestJson(
        `/api/projects/${encodeURIComponent(projectId)}/stage-summary`,
        { method: "GET" }
      );
      setStageRows(((data?.rows || []) as StageRow[]).map((r) => ({ label: String(r.label ?? ""), count: Number(r.count) || 0 })));
      setStageOverridden(!!data?.overridden);
    } catch (e: any) {
      toast(e?.message || "Failed to load stage summary");
      setStageRows([]);
    } finally {
      setStageLoading(false);
    }
  };
  // Copy the Stage Summary table to the clipboard (tab-separated, so pasting
  // into Excel / a Word table lands each value in its own cell). Includes the
  // % column and Total row, same as the Word export's table.
  const copyStageSummary = async () => {
    const total = stageRows.reduce((a, r) => a + (Number(r.count) || 0), 0);
    const pctBase = total || 1;
    const lines = ["Category\tCount\t%"];
    for (const r of stageRows) {
      const c = Number(r.count) || 0;
      lines.push(`${String(r.label || "").replace(/[\r\n\t]+/g, " ")}\t${c}\t${Math.round((c / pctBase) * 100)}%`);
    }
    lines.push(`Total\t${total}\t100%`);
    try {
      await navigator.clipboard.writeText(lines.join("\r\n"));
      toast("Stage Summary copied — paste it into Excel or Word.");
    } catch {
      toast("Copy failed — the browser blocked clipboard access.");
    }
  };
  // Download the Stage Summary as a .csv file (opens directly in Excel).
  const downloadStageSummary = () => {
    const q = (v: string | number) => `"${String(v).replace(/"/g, '""')}"`;
    const total = stageRows.reduce((a, r) => a + (Number(r.count) || 0), 0);
    const pctBase = total || 1;
    const rows: (string | number)[][] = [["Category", "Count", "%"]];
    for (const r of stageRows) {
      const c = Number(r.count) || 0;
      rows.push([String(r.label || ""), c, `${Math.round((c / pctBase) * 100)}%`]);
    }
    rows.push(["Total", total, "100%"]);
    // BOM so Excel opens the UTF-8 CSV with correct characters.
    const csv = "﻿" + rows.map((cols) => cols.map(q).join(",")).join("\r\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `${sanitizeFileBaseName(projectName || "project")}-Stage-Summary.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  };
  const saveStageSummary = async () => {
    if (!projectId || stageSaving) return;
    const rows = stageRows.map((r) => ({ label: r.label.trim(), count: Number(r.count) || 0 })).filter((r) => r.label);
    if (!rows.length) {
      toast("Add at least one category row.");
      return;
    }
    setStageSaving(true);
    try {
      await apiRequestJson(`/api/projects/${encodeURIComponent(projectId)}/stage-summary`, {
        method: "PUT",
        body: JSON.stringify({ rows }),
      });
      setStageOverridden(true);
      toast("Stage Summary saved — it will be used in the Word export.");
      setStageOpen(false);
    } catch (e: any) {
      toast(e?.message || "Failed to save stage summary");
    } finally {
      setStageSaving(false);
    }
  };
  const resetStageSummary = async () => {
    if (!projectId || stageSaving) return;
    if (!(await confirmDialog("Reset the Stage Summary to the auto-calculated counts?", { confirmText: "Reset" }))) return;
    setStageSaving(true);
    try {
      const data = await apiRequestJson(`/api/projects/${encodeURIComponent(projectId)}/stage-summary`, {
        method: "DELETE",
      });
      setStageRows(((data?.rows || []) as StageRow[]).map((r) => ({ label: String(r.label ?? ""), count: Number(r.count) || 0 })));
      setStageOverridden(false);
      toast("Reset to auto-calculated counts.");
    } catch (e: any) {
      toast(e?.message || "Failed to reset stage summary");
    } finally {
      setStageSaving(false);
    }
  };

  const toggleOne = (id: string) => setSelected((prev) => ({ ...prev, [id]: !prev[id] }));

  // Checkbox click handler that supports Shift+click range selection.
  // Plain click toggles a single row; Shift+click selects (or clears) every
  // row between the previously clicked row and this one.
  const handleRowSelect = (index: number, id: string, shiftKey: boolean) => {
    const list = filteredSortedReports;
    const nextChecked = !selected[id];
    const prevIndex = lastSelectedIndexRef.current;

    if (shiftKey && prevIndex !== null && prevIndex !== index) {
      const from = Math.min(prevIndex, index);
      const to = Math.max(prevIndex, index);
      setSelected((prev) => {
        const next = { ...prev };
        for (let i = from; i <= to; i += 1) {
          const row = list[i];
          if (row) next[row.id] = nextChecked;
        }
        return next;
      });
    } else {
      setSelected((prev) => ({ ...prev, [id]: nextChecked }));
    }

    lastSelectedIndexRef.current = index;
  };

  const selectAllVisible = () => {
    const next: Record<string, boolean> = { ...selected };
    for (const r of filteredSortedReports) next[r.id] = true;
    setSelected(next);
    setSelMenuOpen(false);
  };

  const clearSelection = () => {
    setSelected({});
    setSelMenuOpen(false);
  };

  // Bulk-delete every selected report. Each goes through DELETE /api/reports/:id
  // so it stays audit-logged. Hard delete — confirms first, can't be undone.
  const [bulkDeleting, setBulkDeleting] = useState(false);
  const bulkDeleteSelected = async () => {
    if (bulkDeleting) return;
    const ids = selectedIdsInOrder;
    if (!ids.length) return;
    if (
      !(await confirmDialog(
        `Delete ${ids.length} selected report${ids.length === 1 ? "" : "s"} (and their photos)? This cannot be undone.`,
        { confirmText: `Delete ${ids.length}`, danger: true }
      ))
    )
      return;
    setBulkDeleting(true);
    let done = 0;
    let failed = 0;
    try {
      for (const id of ids) {
        try {
          await apiRequestJson(`/api/reports/${encodeURIComponent(id)}`, { method: "DELETE" });
          done += 1;
        } catch {
          failed += 1;
        }
      }
      const gone = new Set(ids);
      setReports((prev) => prev.filter((r) => !gone.has(r.id)));
      clearSelection();
      toast(failed ? `Deleted ${done}, ${failed} failed.` : `Deleted ${done} report${done === 1 ? "" : "s"}.`);
    } finally {
      setBulkDeleting(false);
    }
  };

  // ========= Export modal helpers =========
  const openExportModal = () => {
    // If the user has points selected, default to exporting ONLY those selected
    // points. Previously the mode stayed "listed"/"all", so a selection was
    // silently ignored and the whole project downloaded instead. Conversely, if
    // nothing is selected but a selection mode was left over from a prior run,
    // fall back to "listed" so the export isn't blocked/empty.
    let mode = exportMode;
    if (stats.selectedCount > 0) {
      if (mode !== "selectedOne" && mode !== "selectedSplit") {
        mode = "selectedOne";
        setExportMode("selectedOne");
      }
    } else if (mode === "selectedOne" || mode === "selectedSplit") {
      mode = "listed";
      setExportMode("listed");
    }

    const baseListed = `${projectName}-${vmFilterLabel(vmFilter)}-${stats.shown}`;
    const baseSelectedOne = `${projectName}-SELECTED-${stats.selectedCount}`;
    const baseSelectedSplit = `${projectName}`;
    const baseAll = `${projectName}-ALL-REPORTS`;

    const defName =
      mode === "listed"
        ? baseListed
        : mode === "selectedOne"
          ? baseSelectedOne
          : mode === "selectedSplit"
            ? baseSelectedSplit
            : baseAll;

    setExportName((p) => (p?.trim() ? p : defName));
    setExportModalOpen(true);
  };

  // ✅ Check GA drawing setup before export, else open GA modal
  const onClickExport = async () => {
    if (!projectId) return;
    setGaStandalone(false);

    try {
      const token =
        typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/export?check=1`, {
        method: "GET",
        credentials: "include",
        headers: token ? { Authorization: `Bearer ${token}` } : {},
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok) throw new Error(data?.error || "Failed to export");

      const pageId = data?.pageId ? String(data.pageId) : null;
      const hasSetup = Boolean(data?.hasSetup);
      const hasImages = Boolean(data?.hasImages);

      if (!hasSetup) {
        setGaSetupReason("GA drawing setup not found for this project. Please fill it before exporting.");
        setGaExistingPageId(null);
        setGaSetupOpen(true);
        return;
      }

      if (!hasImages) {
        setGaSetupReason("GA drawing files are not added for this project. Please upload at least 1 image or PDF.");
        setGaExistingPageId(pageId);
        setGaSetupOpen(true);
        return;
      }

      // GA is already set up (saved) — go straight to export, don't keep asking.
      setGaExistingPageId(pageId);
      openExportModal();
    } catch (e: any) {
      console.error("[export] failed:", e);
      setDlTitle("Export");
      setDlError("Failed to export");
      setDlDone(true);
      setDlOpen(true);
    }
  };

  // ✅ Open the GA drawing / route-page setup on its own (to view or edit it),
  // separate from the export flow.
  const [gaEditorBusy, setGaEditorBusy] = useState(false);
  const openGaEditor = async () => {
    if (!projectId) return;
    try {
      setGaEditorBusy(true);
      // Find the existing route-page id (if any) so the modal edits it.
      let pageId: string | null = null;
      try {
        const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/export?check=1`, {
          method: "GET",
          credentials: "include",
          headers: authHeaders(),
        });
        const data = await res.json().catch(() => ({} as any));
        if (res.ok && data?.pageId) pageId = String(data.pageId);
      } catch {
        /* open blank if the check fails */
      }
      setGaExistingPageId(pageId);
      setGaStandalone(true);
      setGaSetupReason("GA drawing & route page — edit the Objective, Map, Locations, GA images and Conclusion.");
      setGaSetupOpen(true);
    } finally {
      setGaEditorBusy(false);
    }
  };

  // ---- Client logo (optional; shown top-RIGHT of the exported report, with
  // the RACE logo mandatory on the left). Stored per project. ----
  const [clientLogoOpen, setClientLogoOpen] = useState(false);
  const [clientLogoBusy, setClientLogoBusy] = useState(false);
  const clientLogoInputRef = useRef<HTMLInputElement | null>(null);
  const uploadClientLogo = async (file: File | null) => {
    if (!file || !projectId) return;
    try {
      setClientLogoBusy(true);
      const fd = new FormData();
      fd.append("file", file, file.name || "client_logo.png");
      fd.append("folder", `projects/${projectId}/client-logo`);
      const res = await fetch("/api/upload", {
        method: "POST",
        credentials: "include",
        headers: authHeaders(),
        body: fd,
      });
      const data = await parseJsonSafe(res);
      if (!res.ok) throw new Error(data?.error || "Upload failed");
      const url = String(data?.url || data?.photo?.url || ""); // canonical → stored in DB
      if (!url) throw new Error("Upload did not return a URL");
      const displayUrl = String(data?.signedUrl || url); // signed → for immediate display
      await apiRequestJson(`/api/projects/${encodeURIComponent(projectId)}`, {
        method: "PUT",
        body: JSON.stringify({ client_logo_url: url }),
      });
      setProject((p) => (p ? { ...p, client_logo_url: displayUrl } : p));
      toast("Client logo saved — it will appear top-right on the next report you generate.");
    } catch (e: any) {
      toast(e?.message || "Could not save the client logo");
    } finally {
      setClientLogoBusy(false);
    }
  };
  const removeClientLogo = async () => {
    if (!projectId) return;
    try {
      setClientLogoBusy(true);
      await apiRequestJson(`/api/projects/${encodeURIComponent(projectId)}`, {
        method: "PUT",
        body: JSON.stringify({ client_logo_url: "" }),
      });
      setProject((p) => (p ? { ...p, client_logo_url: null } : p));
      toast("Client logo removed.");
    } catch (e: any) {
      toast(e?.message || "Could not remove the client logo");
    } finally {
      setClientLogoBusy(false);
    }
  };

  // ---- Share links list (view / copy / revoke the project's share links) ----
  type ShareLinkRow = {
    id: string;
    token: string;
    title: string | null;
    createdAt: string | null;
    revoked: boolean;
    reportCount: number;
    selectedIds: string[];
    path: string;
  };
  const [shareLinksOpen, setShareLinksOpen] = useState(false);
  const [shareLinks, setShareLinks] = useState<ShareLinkRow[]>([]);
  const [shareLinksLoading, setShareLinksLoading] = useState(false);
  const [copiedShareId, setCopiedShareId] = useState<string>("");
  const loadShareLinks = async () => {
    if (!projectId) return;
    try {
      setShareLinksLoading(true);
      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/share`, {
        headers: authHeaders(),
        credentials: "include",
      });
      const data = await parseJsonSafe(res);
      setShareLinks(Array.isArray(data?.shares) ? (data.shares as ShareLinkRow[]) : []);
    } catch {
      setShareLinks([]);
    } finally {
      setShareLinksLoading(false);
    }
  };
  const openShareLinks = () => {
    setShareLinksOpen(true);
    loadShareLinks();
  };
  const copyShareRow = async (id: string, url: string) => {
    try {
      await navigator.clipboard.writeText(url);
      setCopiedShareId(id);
      setTimeout(() => setCopiedShareId(""), 2000);
    } catch {
      /* clipboard may be blocked */
    }
  };
  const deleteShareLink = async (id: string) => {
    const ok = await confirmDialog(
      "Delete this share link? The client's link will stop working for good.",
      { title: "Delete link?", confirmText: "Delete", danger: true }
    );
    if (!ok) return;
    try {
      await apiRequestJson(
        `/api/projects/${encodeURIComponent(projectId)}/share?shareId=${encodeURIComponent(id)}`,
        { method: "DELETE" }
      );
      setShareLinks((prev) => prev.filter((s) => s.id !== id));
      toast("Share link deleted.");
    } catch (e: any) {
      toast(e?.message || "Could not delete the link");
    }
  };

  // Editing a link = choosing WHICH points appear in the shared summary
  // (add / remove points). The link / URL and password are unchanged.
  const [editShareId, setEditShareId] = useState<string>("");
  const [editShareSel, setEditShareSel] = useState<Set<string>>(new Set());
  const [savingShareEdit, setSavingShareEdit] = useState(false);
  // Change an existing link's password in place (blank = keep current one).
  const [editSharePw, setEditSharePw] = useState("");
  const [editSharePwShow, setEditSharePwShow] = useState(false);
  const startEditShare = (s: ShareLinkRow) => {
    setEditShareId(s.id);
    setEditSharePw("");
    setEditSharePwShow(false);
    // Start PRE-TICKED with the link's current points so updating one point is
    // a single toggle (not re-picking from scratch). Empty = "all points".
    const base = s.selectedIds && s.selectedIds.length ? s.selectedIds : reports.map((r) => r.id);
    setEditShareSel(new Set(base));
  };
  const toggleEditPoint = (id: string) =>
    setEditShareSel((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  const saveShareEdit = async (id: string) => {
    // Use the full ticked set (ordered by the full list) — NOT just the rows
    // visible under the current search/filter — so editing one point never
    // silently drops points that happen to be filtered out of view.
    const ids = reports.map((r) => r.id).filter((x) => editShareSel.has(x));
    if (!ids.length) {
      toast("Select at least one point for the shared summary.");
      return;
    }
    const pw = editSharePw.trim();
    if (pw && pw.length < 4) {
      toast("New password must be at least 4 characters.");
      return;
    }
    try {
      setSavingShareEdit(true);
      await apiRequestJson(
        `/api/projects/${encodeURIComponent(projectId)}/share?shareId=${encodeURIComponent(id)}`,
        // Only send a password when one was typed — blank keeps the current one.
        { method: "PATCH", body: JSON.stringify({ selectedIds: ids, ...(pw ? { password: pw } : {}) }) }
      );
      setShareLinks((prev) =>
        prev.map((s) => (s.id === id ? { ...s, selectedIds: ids, reportCount: ids.length } : s))
      );
      setEditSharePw("");
      setEditShareId("");
      toast(
        pw
          ? `Shared summary updated to ${ids.length} point(s) and password changed — same link.`
          : `Shared summary updated to ${ids.length} point(s) — same link.`
      );
    } catch (e: any) {
      toast(e?.message || "Could not update the link");
    } finally {
      setSavingShareEdit(false);
    }
  };

  // ✅ Download KM + coordinates only, as an Excel (.xlsx) file. Uses the same
  // cumulative-KM logic as the Word export so the values match. If reports are
  // selected, only those are exported; otherwise all reports in the project.
  const [xlsxLoading, setXlsxLoading] = useState(false);
  const downloadCoordinatesXlsx = async () => {
    if (!projectId) return;
    try {
      setXlsxLoading(true);
      const ids = selectedIdsInOrder;
      const sp = new URLSearchParams();
      if (ids.length) sp.set("reportIds", ids.join(","));
      const suffix = sp.toString() ? `?${sp.toString()}` : "";

      const res = await fetch(
        `/api/projects/${encodeURIComponent(projectId)}/coordinates-xlsx${suffix}`,
        {
          method: "GET",
          credentials: "include",
          cache: "no-store",
          headers: authHeaders(),
        }
      );
      if (!res.ok) {
        const data = await parseJsonSafe(res);
        throw new Error(data?.error || `Failed with status ${res.status}`);
      }

      const blob = await res.blob();
      const cd = res.headers.get("content-disposition");
      const fileName =
        parseContentDispositionFilename(cd) ||
        `${sanitizeFileBaseName(projectName)}-KM-Coordinates.xlsx`;
      downloadBlob(blob, fileName);
    } catch (e: any) {
      toast("Excel export error: " + (e?.message || String(e)));
    } finally {
      setXlsxLoading(false);
    }
  };

  // ✅ Upload KM values in bulk from an Excel sheet (pairs with the download
  // above): download → fix the KM column → upload here to set every point's KM.
  const kmUploadRef = useRef<HTMLInputElement | null>(null);
  const [kmUploading, setKmUploading] = useState(false);
  const uploadKmXlsx = async (file: File) => {
    if (!projectId) return;
    try {
      setKmUploading(true);
      const fd = new FormData();
      fd.append("file", file);
      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/km-upload`, {
        method: "POST",
        credentials: "include",
        headers: authHeaders(),
        body: fd,
      });
      const data = await parseJsonSafe(res);
      if (!res.ok) throw new Error(data?.error || `Failed with status ${res.status}`);
      toast(`KM updated for ${data.updated} of ${data.totalPoints} point(s).`);
      await fetchReports(q, sortDir, vmFilter);
    } catch (e: any) {
      toast("KM upload error: " + (e?.message || String(e)));
    } finally {
      setKmUploading(false);
    }
  };

  // ✅ Inline KM edit: click the "KM:" line on a point to change it right there.
  const [kmEditId, setKmEditId] = useState<string>("");
  const [kmEditVal, setKmEditVal] = useState<string>("");
  const [kmSaving, setKmSaving] = useState(false);
  const saveInlineKm = async (r: ReportRow) => {
    const raw = kmEditVal.trim();
    const km = raw === "" ? null : Number(raw.replace(/[^0-9.\-]/g, ""));
    if (raw !== "" && (km == null || !Number.isFinite(km))) {
      toast("Enter a number for KM.");
      return;
    }
    // Validation: a point's KM should be greater than the point before it and
    // less than the one after. Warn (but allow) if it isn't.
    if (km != null) {
      const idx = filteredSortedReports.findIndex((x) => x.id === r.id);
      let prevKm: number | null = null;
      let nextKm: number | null = null;
      for (let j = idx - 1; j >= 0; j -= 1) {
        const kk = ownKm(filteredSortedReports[j]);
        if (Number.isFinite(kk)) { prevKm = kk; break; }
      }
      for (let j = idx + 1; j < filteredSortedReports.length; j += 1) {
        const kk = ownKm(filteredSortedReports[j]);
        if (Number.isFinite(kk)) { nextKm = kk; break; }
      }
      const problems: string[] = [];
      if (prevKm != null && km <= prevKm) problems.push(`the previous point is ${prevKm} km`);
      if (nextKm != null && km >= nextKm) problems.push(`the next point is ${nextKm} km`);
      if (problems.length && !window.confirm(`KM ${km} looks out of order: ${problems.join("; ")}.\n\nSave anyway?`)) {
        return;
      }
    }
    try {
      setKmSaving(true);
      // Store to 2 decimals (metre precision) so float addition never leaves
      // 0.41000000000000003 in the database.
      // null = the user cleared the field, which clears the point’s own KM;
      // rounding it would silently store 0 instead.
      const kmRounded = km == null ? null : Math.round(km * 100) / 100;
      await apiRequestJson(`/api/reports/${encodeURIComponent(r.id)}`, {
        method: "PUT",
        body: JSON.stringify({ kms: kmRounded, km: kmRounded }),
      });
      setReports((prev) =>
        prev.map((x) => (x.id === r.id ? { ...x, kms: kmRounded, km: kmRounded } : x))
      );
      setKmEditId("");
    } catch (e: any) {
      toast(e?.message || "Could not save KM");
    } finally {
      setKmSaving(false);
    }
  };

  // ✅ Inline NE-coordinate edit: click the Lat/Lon on a point to change them
  // right in the list (replaces the old "Report ID" column so coordinates are
  // easy to see and fix). Prefers latitude/longitude, falls back to loc_lat/lon.
  const rowLat = (r: ReportRow): number | null => {
    const v = r.latitude ?? r.loc_lat;
    return v == null || !Number.isFinite(Number(v)) ? null : Number(v);
  };
  const rowLon = (r: ReportRow): number | null => {
    const v = r.longitude ?? r.loc_lon;
    return v == null || !Number.isFinite(Number(v)) ? null : Number(v);
  };
  const [coordEditId, setCoordEditId] = useState<string>("");
  const [coordLatVal, setCoordLatVal] = useState<string>("");
  const [coordLonVal, setCoordLonVal] = useState<string>("");
  const [coordSaving, setCoordSaving] = useState(false);
  // Work out the missing place names from GPS, in one go.
  const [fillLocBusy, setFillLocBusy] = useState(false);
  // What the button says while it works, so a job lasting several minutes
  // shows it is still moving instead of looking frozen.
  const [fillLocNote, setFillLocNote] = useState("");
  const fillLocStopRef = useRef(false);

  /**
   * Work out the place name for every point that has none.
   *
   * The free map service allows about one lookup a second, so the server
   * does a batch at a time rather than holding one request open for the
   * whole job. This used to mean the surveyor had to press the button
   * again for each batch - on a 300-point route, five more presses - and
   * most people pressed once, saw a few names appear and reported the
   * locations as missing. It now keeps going by itself until the project
   * is done, reporting progress as it goes.
   */
  const fillLocations = async () => {
    if (fillLocBusy || !projectId) return;
    if (!reports.some((r) => !rowLocation(r))) {
      toast("Every point already has a location.");
      return;
    }
    const missing = reports.filter(
      (r) => !rowLocation(r) && reportLat(r) !== null && reportLon(r) !== null
    ).length;
    if (!missing) {
      toast("The points with no place name have no GPS either, so there is nothing to work one out from.");
      return;
    }
    const mins = Math.max(1, Math.round((missing * 1.1) / 60));
    const ok = await confirmDialog(
      `Work out the place name for ${missing} point(s) from their GPS?\n\n` +
        `The free map service allows about one lookup a second, so this takes ` +
        `around ${mins} minute${mins === 1 ? "" : "s"}. It carries on by itself until ` +
        `every point is done - keep this page open. Anything you typed yourself is ` +
        `left alone, and you can stop it at any time.`,
      { confirmText: "Fill locations" }
    );
    if (!ok) return;

    fillLocStopRef.current = false;
    setFillLocBusy(true);
    let filledTotal = 0;
    let last: any = null;
    // Set when a whole batch came back with nothing named and there was
    // still work left: that is the lookup service being unreachable, not
    // bad data, and saying so stops people hunting for a fault here.
    let serviceDown = false;
    try {
      for (;;) {
        if (fillLocStopRef.current) break;
        const data = await apiRequestJson(
          `/api/projects/${encodeURIComponent(projectId)}/resolve-locations`,
          { method: "POST" }
        );
        last = data;
        const filled = Number(data?.filled || 0);
        const remaining = Number(data?.remaining || 0);
        filledTotal += filled;
        await fetchReports(q, sortDir, vmFilter);
        if (remaining <= 0) break;
        // A batch that named nothing will not do any better on the next
        // one: it just tried every point that is left and all of them
        // failed. Stopping here avoids looping forever over them.
        if (filled === 0) {
          serviceDown = true;
          break;
        }
        setFillLocNote(`${filledTotal} done, ${remaining} to go`);
      }
      // The final batch saw every point that was still unnamed, so its own
      // counts are the true end state - adding up the batches would count
      // a point that failed in each one over and over.
      const failed = Number(last?.failed || 0);
      const noGps = Number(last?.noGps || 0);
      if (serviceDown) {
        toast(
          `Stopped after ${filledTotal} location(s): the place-name service did not ` +
            `answer for a whole batch. It is a free service and is sometimes busy - ` +
            `press Fill locations again in a few minutes to carry on from here.`
        );
      } else {
        toast(
          (fillLocStopRef.current
            ? `Stopped. Filled ${filledTotal} location(s).`
            : `Filled ${filledTotal} location(s).`) +
            (failed ? ` ${failed} could not be worked out - type those in.` : "") +
            (noGps ? ` ${noGps} have no GPS.` : "")
        );
      }
    } catch (e: any) {
      toast(
        (filledTotal ? `Filled ${filledTotal} before it stopped. ` : "") +
          (e?.message || "Could not work out the locations")
      );
    } finally {
      fillLocStopRef.current = false;
      setFillLocNote("");
      setFillLocBusy(false);
    }
  };

  // Inline edit of the point's place name, straight from the grid.
  const [locEditId, setLocEditId] = useState<string>("");
  const [locEditVal, setLocEditVal] = useState<string>("");
  const [locSaving, setLocSaving] = useState(false);

  const saveInlineLocation = async (r: ReportRow) => {
    const name = locEditVal.trim();
    try {
      setLocSaving(true);
      // resolved_location is the export's reverse-geocode cache. Clearing
      // it with the same save stops an old cached name reappearing, and
      // lets a BLANK entry mean "geocode it again".
      await apiRequestJson(`/api/reports/${encodeURIComponent(r.id)}`, {
        method: "PUT",
        body: JSON.stringify({ location: name || null, resolved_location: null }),
      });
      setReports((prev) =>
        prev.map((x) =>
          x.id === r.id
            ? { ...x, location: name || null, resolved_location: null }
            : x
        )
      );
      setLocEditId("");
    } catch (e: any) {
      toast(e?.message || "Could not save the location");
    } finally {
      setLocSaving(false);
    }
  };

  const saveInlineCoord = async (r: ReportRow) => {
    const latRaw = coordLatVal.trim();
    const lonRaw = coordLonVal.trim();
    const lat = latRaw === "" ? null : Number(latRaw.replace(/[^0-9.\-]/g, ""));
    const lon = lonRaw === "" ? null : Number(lonRaw.replace(/[^0-9.\-]/g, ""));
    if (
      (latRaw !== "" && (lat == null || !Number.isFinite(lat))) ||
      (lonRaw !== "" && (lon == null || !Number.isFinite(lon)))
    ) {
      toast("Enter valid numbers for latitude and longitude.");
      return;
    }
    try {
      setCoordSaving(true);
      await apiRequestJson(`/api/reports/${encodeURIComponent(r.id)}`, {
        method: "PUT",
        body: JSON.stringify({ latitude: lat, longitude: lon, loc_lat: lat, loc_lon: lon }),
      });
      setReports((prev) =>
        prev.map((x) =>
          x.id === r.id ? { ...x, latitude: lat, longitude: lon, loc_lat: lat, loc_lon: lon } : x
        )
      );
      setCoordEditId("");
    } catch (e: any) {
      toast(e?.message || "Could not save coordinates");
    } finally {
      setCoordSaving(false);
    }
  };

  // ---- Drag-and-drop reordering of the report rows, directly in the list ----
  const [dragRow, setDragRow] = useState<number | null>(null);
  const [dragOverRow, setDragOverRow] = useState<number | null>(null);
  const [savingOrder, setSavingOrder] = useState(false);

  // Pinned points — the points the Summary report is built from.
  //
  // These used to live in this browser's localStorage, which meant one
  // surveyor's pins were invisible to everyone else and disappeared when
  // they cleared their browser. They are a property of the POINT, so they
  // live on the report row and everyone sees the same ones.
  const [pinnedIds, setPinnedIds] = useState<Record<string, boolean>>({});
  const pinStorageKey = useMemo(
    () => (projectId ? `lbi_pinned_points_${projectId}` : ""),
    [projectId]
  );

  // Mirror whatever the server says, every time the list reloads.
  useEffect(() => {
    const map: Record<string, boolean> = {};
    for (const r of reports) {
      if (r.pinned === 1 || r.pinned === true) map[String(r.id)] = true;
    }
    setPinnedIds(map);
  }, [reports]);

  // One-time lift of this browser's old pins into the project, so nobody
  // loses the set they had already marked up. Only runs when the project
  // has no shared pins yet, so it can never resurrect pins somebody has
  // deliberately cleared.
  const pinsMigratedRef = useRef<string>("");
  useEffect(() => {
    if (!projectId || !reports.length || typeof window === "undefined") return;
    if (pinsMigratedRef.current === projectId) return;
    pinsMigratedRef.current = projectId;
    if (reports.some((r) => r.pinned === 1 || r.pinned === true)) return;
    let old: string[] = [];
    try {
      const raw = localStorage.getItem(pinStorageKey) || "[]";
      const arr = JSON.parse(raw);
      if (Array.isArray(arr)) old = arr.map((x: unknown) => String(x));
    } catch {
      return;
    }
    const mine = new Set(reports.map((r) => String(r.id)));
    const toPin = old.filter((id) => mine.has(id));
    if (!toPin.length) return;
    (async () => {
      try {
        await Promise.all(
          toPin.map((id) =>
            apiRequestJson(`/api/reports/${encodeURIComponent(id)}`, {
              method: "PUT",
              body: JSON.stringify({ pinned: 1 }),
            })
          )
        );
        localStorage.removeItem(pinStorageKey);
        setPinnedIds(Object.fromEntries(toPin.map((id) => [id, true])));
        setReports((prev) =>
          prev.map((r) => (toPin.includes(String(r.id)) ? { ...r, pinned: 1 } : r))
        );
        toast(`Moved ${toPin.length} pin(s) to the project — everyone can see them now.`);
      } catch {
        /* non-fatal: the old pins stay in this browser until next time */
      }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [projectId, reports]);

  const [pinBusy, setPinBusy] = useState<Record<string, boolean>>({});
  const togglePinned = async (id: string) => {
    if (pinBusy[id]) return;
    const next = !pinnedIds[id];
    // Optimistic: the pin is a highlight, and waiting on a round trip to
    // show it makes the grid feel broken.
    setPinnedIds((prev) => {
      const copy = { ...prev };
      if (next) copy[id] = true;
      else delete copy[id];
      return copy;
    });
    setPinBusy((p) => ({ ...p, [id]: true }));
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(id)}`, {
        method: "PUT",
        body: JSON.stringify({ pinned: next ? 1 : 0 }),
      });
      setReports((prev) =>
        prev.map((r) => (String(r.id) === id ? { ...r, pinned: next ? 1 : 0 } : r))
      );
    } catch (e: any) {
      // Put it back — the server is the truth.
      setPinnedIds((prev) => {
        const copy = { ...prev };
        if (next) delete copy[id];
        else copy[id] = true;
        return copy;
      });
      toast(e?.message || "Could not save the pin");
    } finally {
      setPinBusy((p) => {
        const copy = { ...p };
        delete copy[id];
        return copy;
      });
    }
  };

  // Export a Summary report from the PINNED points only (reuses the Word
  // engine with summaryMode: adds the category + key-obstacle summary tables).
  // "" = idle; otherwise the format being built, so each button shows its
  // own "Building…" while the other one stays disabled.
  const [summaryBusy, setSummaryBusy] = useState<"" | "docx" | "pdf">("");
  const exportPinnedSummary = async (format: "docx" | "pdf") => {
    const ids = filteredSortedReports.filter((r) => pinnedIds[r.id]).map((r) => String(r.id));
    if (!ids.length) {
      alert("Pin at least one point (📌) first — the Summary report includes only pinned points.");
      return;
    }
    setSummaryBusy(format);
    try {
      await fetchProjectExportDocx({
        projectId,
        reportIds: ids,
        includePhotos,
        includeGa: true,
        fileName: `${projectName} Summary`,
        summaryMode: true,
        format,
      });
    } catch (e: any) {
      alert("Summary report failed: " + (e?.message || "unknown error"));
    } finally {
      setSummaryBusy("");
    }
  };

  const reorderByDrag = async (from: number, to: number) => {
    if (from == null || to == null || from === to) return;
    const arr = [...filteredSortedReports];
    if (from < 0 || from >= arr.length || to < 0 || to >= arr.length) return;
    const [moved] = arr.splice(from, 1);
    arr.splice(to, 0, moved);
    setReports(arr); // optimistic — the list re-numbers immediately
    try {
      setSavingOrder(true);
      await apiRequestJson(`/api/projects/${encodeURIComponent(projectId)}/reports`, {
        method: "PATCH",
        body: JSON.stringify({ order: arr.map((r) => r.id) }),
      });
      toast("New order saved.");
    } catch (e: any) {
      toast(e?.message || "Could not save the new order");
      await fetchReports(q, sortDir, vmFilter); // revert to server order
    } finally {
      setSavingOrder(false);
    }
  };

  // If user switches to GPX, force allowed modes
  useEffect(() => {
    if (!exportModalOpen) return;

    if (exportFormat === "gpx") {
      if (exportMode === "listed" || exportMode === "selectedSplit") {
        setExportMode(stats.selectedCount ? "selectedOne" : "all");
      }
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [exportFormat, exportModalOpen]);

  const closeDl = () => {
    setDlOpen(false);
    setDlTitle("");
    setDlError(null);
    setDlDone(false);
    setDlSecondsLeft(0);
    setPreparedFiles([]);
  };

  // countdown timer (reverse)
  useEffect(() => {
    if (!dlOpen) return;
    if (dlDone) return;

    const t = setInterval(() => {
      setDlSecondsLeft((p) => (p > 0 ? p - 1 : 0));
    }, 1000);

    return () => clearInterval(t);
  }, [dlOpen, dlDone]);

  const startDlUI = (title: string, estSeconds: number) => {
    setDlTitle(title);
    setDlError(null);
    setDlDone(false);
    setPreparedFiles([]);
    setDlSecondsLeft(estSeconds);
    setDlOpen(true);
  };

  
  // ✅ Ensure reports have route_id before DOCX/GPX export (prevents "Points not found" for newly added reports)
  async function ensureRouteIdForMissingReports(reportIds: string[]) {
    if (!projectId) return;
    if (!reportIds.length) return;

    const missing = filteredSortedReports.filter((r) => reportIds.includes(r.id) && !r.route_id);
    if (!missing.length) return;

    const routeData = await apiRequestJson(
      `/api/projects/${encodeURIComponent(projectId)}/reports?sort=desc&limit=1`,
      {
        method: "GET",
      }
    );
    const routeId = String((routeData?.reports || [])[0]?.route_id || "").trim() || undefined;
    if (!routeId) return; // no route exists

    const ids = missing.map((m) => m.id);
    await Promise.all(
      ids.map((id) =>
        apiRequestJson(`/api/reports/${encodeURIComponent(id)}`, {
          method: "PUT",
          body: JSON.stringify({ route_id: routeId }),
        })
      )
    );

    setReports((prev) => prev.map((r) => (ids.includes(r.id) ? { ...r, route_id: routeId } : r)));
  }

  const runExport = async () => {
    if (!projectId) return;

    if (exportMode === "selectedOne" && stats.selectedCount === 0) {
      toast("Please select at least 1 report.");
      return;
    }

    setExportModalOpen(false);

    try {
      if (exportFormat === "gpx") {
        const base = sanitizeFileBaseName(exportName || projectName);
        const fileName = `${base}.gpx`;

        const countForEst = exportMode === "selectedOne" ? stats.selectedCount : Math.max(stats.shown, 1);
        const est = estimateSeconds(exportMode, countForEst, false);
        startDlUI("Preparing GPX export…", est);

        // ✅ attach route_id for any newly added reports included in export
        if (exportMode === "all") {
          await ensureRouteIdForMissingReports(filteredSortedReports.map((r) => r.id));
        } else {
          await ensureRouteIdForMissingReports(selectedIdsInOrder);
        }

        if (exportMode !== "all" && exportMode !== "selectedOne") {
          throw new Error("GPX supports only: Selected reports or All reports.");
        }

        // Server builds the GPX directly from the recorded track
        // (report_path_points) + an observation waypoint per report — reliable
        // and includes the full GPS track for the route survey.
        const sp = new URLSearchParams();
        sp.set("name", exportName || projectName);
        if (exportMode === "selectedOne") sp.set("reportIds", selectedIdsInOrder.join(","));
        const token = typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
        const res = await fetch(
          `/api/projects/${encodeURIComponent(projectId)}/gpx?${sp.toString()}`,
          { headers: token ? { Authorization: `Bearer ${token}` } : {}, credentials: "include" }
        );
        if (!res.ok) {
          const d = await res.json().catch(() => ({}));
          throw new Error(d?.error || "GPX export failed");
        }
        const blob = await res.blob();
        setPreparedFiles([{ fileName, blob }]);
        setDlDone(true);
        return;
      }

      const count =
        exportMode === "listed"
          ? stats.shown
          : exportMode === "selectedOne" || exportMode === "selectedSplit"
            ? stats.selectedCount
            : Math.max(stats.shown, 1);

      // "pdf" is the SAME report as the Word file, just converted on the server.
      const docFormat: "docx" | "pdf" = exportFormat === "pdf" ? "pdf" : "docx";
      const docExt = docFormat;

      const est = estimateSeconds(exportMode, count, includePhotos);
      startDlUI(
        docFormat === "pdf" ? "Preparing PDF export…" : "Preparing DOCX export…",
        est + (docFormat === "pdf" ? 10 : 0)
      );

      // ✅ attach route_id for any newly added reports included in export
      if (exportMode === "all" || exportMode === "listed") {
        await ensureRouteIdForMissingReports(filteredSortedReports.map((r) => r.id));
      } else {
        await ensureRouteIdForMissingReports(selectedIdsInOrder);
      }

      // Watermark options from the dialog (checkbox + text). Passed to the
      // server export so the Word/PDF gets the diagonal page watermark.
      const wm = watermarkOpts.enabled ? watermarkOpts : { enabled: false, text: "" };

      if (exportMode === "all") {
        const fileName = `${sanitizeFileBaseName(exportName || `${projectName}-ALL-REPORTS`)}.${docExt}`;
        const { blob, fileName: serverFileName, downloadUrl } = await fetchProjectExportDocx({
          projectId,
          includePhotos,
          includeGa,
          fileName,
          sort: sortDir,
          format: docFormat,
          watermark: wm,
        });
        setPreparedFiles([{ fileName: serverFileName || fileName, blob, downloadUrl }]);
        setDlDone(true);
        return;
      }

      if (exportMode === "listed") {
        const ids = filteredSortedReports.map((r) => r.id);
        if (!ids.length) throw new Error("No reports available to export.");

        const fileName = `${sanitizeFileBaseName(
          exportName || `${projectName}-${vmFilterLabel(vmFilter)}-${ids.length}`
        )}.${docExt}`;

        const { blob, fileName: serverFileName, downloadUrl } = await fetchProjectExportDocx({
          projectId,
          reportIds: ids,
          includePhotos,
          includeGa,
          fileName,
          sort: sortDir,
          format: docFormat,
          watermark: wm,
        });

        setPreparedFiles([{ fileName: serverFileName || fileName, blob, downloadUrl }]);
        setDlDone(true);
        return;
      }

      if (exportMode === "selectedOne") {
        const ids = selectedIdsInOrder;
        const fileName = `${sanitizeFileBaseName(exportName || `${projectName}-SELECTED-${ids.length}`)}.${docExt}`;

        const { blob, fileName: serverFileName, downloadUrl } = await fetchProjectExportDocx({
          projectId,
          reportIds: ids,
          includePhotos,
          includeGa,
          fileName,
          sort: sortDir,
          format: docFormat,
          watermark: wm,
        });

        setPreparedFiles([{ fileName: serverFileName || fileName, blob, downloadUrl }]);
        setDlDone(true);
        return;
      }

      if (exportMode === "selectedSplit") {
        const ids = selectedIdsInOrder;
        const stages = parseStageRanges(stageRanges, ids.length);

        if (!stages.length) {
          throw new Error(`Invalid stage ranges.\nExample: "1-12,13-14,15-25"\nTotal selected: ${ids.length}`);
        }

        const base = sanitizeFileBaseName(exportName || projectName);
        const files: PreparedFile[] = [];

        for (const st of stages) {
          const subset = ids.slice(st.from - 1, st.to);
          if (!subset.length) continue;

          const fileName = `${base}-${st.label}.${docExt}`;
          const { blob, fileName: serverFileName, downloadUrl } = await fetchProjectExportDocx({
            projectId,
            reportIds: subset,
            includePhotos,
            includeGa,
            fileName,
            sort: sortDir,
            format: docFormat,
            watermark: wm,
          });

          files.push({ fileName: serverFileName || fileName, blob, downloadUrl });
        }

        if (!files.length) throw new Error("No stage files generated (check your stage ranges).");

        setPreparedFiles(files);
        setDlDone(true);
      }
    } catch (e: any) {
      console.error("[EXPORT frontend failed]", {
        name: e?.name,
        message: e?.message,
        stack: e?.stack,
      });
      setDlError(e?.message || String(e));
      setDlDone(true);
    }
  };


  const openManualPoints = (reportId: string) => {
    setManualPointsReportId(reportId);
    setManualPointsOpen(true);
  };

  const closeManualPoints = () => {
    setManualPointsOpen(false);
    setManualPointsReportId(null);
  };

  const saveManualPoints = async (reportId: string, text: string) => {
    const raw = String(text || "").trim();
    if (!raw) throw new Error("Please enter at least 1 point. Format: lat,lon (one per line).");

    const lines = raw
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);

    const parsed: Array<{ lat: number; lon: number }> = [];
    for (const line of lines) {
      const parts = line.split(/[, \t]+/).map((p) => p.trim()).filter(Boolean);
      if (parts.length < 2) continue;
      const lat = Number(parts[0]);
      const lon = Number(parts[1]);
      if (!Number.isFinite(lat) || !Number.isFinite(lon)) continue;
      if (Math.abs(lat) > 90 || Math.abs(lon) > 180) continue;
      parsed.push({ lat, lon });
    }
    if (!parsed.length) throw new Error('No valid points found. Use format: "12.9716,77.5946" (one per line).');

    const lastRowsRes = await apiRequestJson("/api/db/query", {
      method: "POST",
      body: JSON.stringify({
        table: "report_path_points",
        action: "select",
        select: "seq",
        filters: [{ type: "eq", column: "report_id", value: reportId }],
        orders: [{ column: "seq", ascending: false }],
        limit: 1,
        maybeSingle: true,
      }),
    });
    const lastRow = lastRowsRes?.data || null;

    const authUser = await getAuthUserFromApi();
    const userId = authUser.id;

    const startSeq = (lastRow as any)?.seq ? Number((lastRow as any).seq) + 1 : 1;
    const nowIso = new Date().toISOString();

    const rows: ManualPointRow[] = parsed.map((p, idx) => ({
      report_id: reportId,
      user_id: userId,
      seq: startSeq + idx,
      latitude: p.lat,
      longitude: p.lon,
      elevation: null,
      accuracy: null,
      timestamp: nowIso,
    }));

    await apiRequestJson("/api/[table]".replace("[table]", "report_path_points"), {
      method: "POST",
      body: JSON.stringify(rows),
    });
  };

  // ✅ open insert modal after a row (between rows)
  // afterReportId is null for the FIRST point of an empty project: there is
  // no row to put it after.
  const openInsertModal = (afterReportId: string | null) => {
    // Spec-mandated click log. If this never fires, the button's
    // onClick wiring is broken.
    console.log("[ADD REPORT CLICK]", {
      projectId,
      afterReportId,
      afterIndex: filteredSortedReports.findIndex((x) => x.id === afterReportId) + 1,
      afterSortOrder:
        filteredSortedReports.find((x) => x.id === afterReportId)?.sort_order ?? null,
    });
    setInsertAfterId(afterReportId);
    setInsertOpen(true);
  };


  // ✅ open photo upload modal for exactly 1 selected report
  const openPhotoUpload = () => {
    if (stats.selectedCount !== 1) {
      toast("Please select exactly 1 report to upload photos.");
      return;
    }
    const rid = selectedIdsInOrder[0];
    setPhotoReportId(rid);
    setPhotoOpen(true);
  };

  // Erase a drawing/crop and bring back the untouched original photo (works
  // when the original is still stored — anno_base_url for new drawings, or the
  // image_key for older ones). Server decides and reports if it can't.
  const [removingDrawingId, setRemovingDrawingId] = useState<string | null>(null);
  const removeDrawing = async (reportId: string, photo: ReportPhotoRow) => {
    if (!photo?.id) return;
    const ok = await confirmDialog(
      "Remove the drawing and bring back the original photo (before the arrows / labels)? This works only if the original photo is still stored.",
      { confirmText: "Remove drawing" }
    );
    if (!ok) return;
    setRemovingDrawingId(photo.id);
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}/photos`, {
        method: "PATCH",
        body: JSON.stringify({ photoId: photo.id, restoreOriginal: true }),
      });
      await fetchReports(q, sortDir, vmFilter);
      setPhotoPreview(null);
      toast("Drawing removed — original photo restored.");
    } catch (e: any) {
      toast(e?.message || "Could not restore the original photo.");
    } finally {
      setRemovingDrawingId(null);
    }
  };

  // View the untouched original of a drawn/cropped photo (without changing it).
  const [viewingOriginal, setViewingOriginal] = useState(false);
  const [originalUrl, setOriginalUrl] = useState<string | null>(null);
  const [resolvingOriginal, setResolvingOriginal] = useState(false);
  const openOriginalView = async (reportId: string, photo: ReportPhotoRow) => {
    // Prefer an original we already have on the row; otherwise ask the server
    // (covers older photos recoverable only via image_key).
    const direct = photo.original_url || photo.anno_base_url || null;
    if (direct) {
      setOriginalUrl(direct);
      setViewingOriginal(true);
      return;
    }
    setResolvingOriginal(true);
    try {
      const data = await apiRequestJson(
        `/api/reports/${encodeURIComponent(reportId)}/photos?resolveOriginal=${encodeURIComponent(photo.id)}`
      );
      if (data?.originalUrl) {
        setOriginalUrl(String(data.originalUrl));
        setViewingOriginal(true);
      } else {
        toast("No stored original for this photo — it was modified before originals were kept.");
      }
    } catch (e: any) {
      toast(e?.message || "Could not load the original photo.");
    } finally {
      setResolvingOriginal(false);
    }
  };
  // Always start on the edited image when the previewed photo changes.
  useEffect(() => {
    setViewingOriginal(false);
    setOriginalUrl(null);
  }, [photoPreview?.reportId, photoPreview?.index]);

  // ---- Photo downloads from the click-a-thumbnail preview (single + zip).
  // Bytes go through the login-gated /api/image-proxy (fetchPhotoBlob).
  const [dlPhotoBusy, setDlPhotoBusy] = useState(false);
  const [dlZipBusy, setDlZipBusy] = useState(false);

  const photoDlName = (p: ReportPhotoRow, idx: number) => {
    let name = String(p?.file_name || "").trim();
    if (!name && p?.url) {
      try {
        name = decodeURIComponent(new URL(p.url).pathname.split("/").pop() || "");
      } catch {
        name = "";
      }
    }
    if (!name) name = `photo_${idx}`;
    if (!/\.[a-z0-9]{2,5}$/i.test(name)) name += ".jpg";
    return name;
  };

  const downloadSinglePhoto = async (p: ReportPhotoRow, idx: number) => {
    if (!p?.url) return;
    setDlPhotoBusy(true);
    try {
      const blob = await fetchPhotoBlob(p.url);
      downloadBlob(blob, photoDlName(p, idx));
    } catch (e: any) {
      toast(e?.message || "Photo download failed");
    } finally {
      setDlPhotoBusy(false);
    }
  };

  const downloadReportPhotosZip = async (reportId: string, list: ReportPhotoRow[]) => {
    const photos = list.filter((p) => p.url && !isVideoUrl(p.url));
    if (!photos.length) {
      toast("No photos to download.");
      return;
    }
    setDlZipBusy(true);
    try {
      const zip = new PizZip();
      let added = 0;
      let failed = 0;
      for (let i = 0; i < photos.length; i += 1) {
        try {
          const blob = await fetchPhotoBlob(photos[i].url!);
          zip.file(
            `${String(i + 1).padStart(3, "0")}_${photoDlName(photos[i], i + 1)}`,
            await blob.arrayBuffer()
          );
          added += 1;
        } catch {
          failed += 1;
        }
      }
      if (!added) {
        toast("Could not download any photos.");
        return;
      }
      const content = zip.generate({ type: "blob", compression: "DEFLATE" } as any) as unknown as Blob;
      downloadBlob(content, `report-${reportId}-photos.zip`);
      if (failed) toast(`Downloaded ${added} photo(s); ${failed} could not be fetched.`);
    } catch (e: any) {
      toast(e?.message || "Bulk download failed");
    } finally {
      setDlZipBusy(false);
    }
  };

  // Download the PHOTOS ONLY (no Word file) of the selected reports — or all
  // listed reports when nothing is selected — as one ZIP, one folder per
  // report. Built in the browser, so very large sets should be done in batches.
  const [dlSelBusy, setDlSelBusy] = useState(false);
  const downloadSelectedReportPhotos = async () => {
    const base = filteredSortedReports;
    const chosen = base.some((r) => selected[r.id]) ? base.filter((r) => selected[r.id]) : base;
    const items: Array<{ folder: string; name: string; url: string }> = [];
    chosen.forEach((r, ri) => {
      const photos = (r.photos || []).filter((p) => p?.url && !isVideoUrl(p.url as string));
      const cat =
        String(r.category || "report").replace(/[^\w\- ]+/g, "").trim().slice(0, 40) || "report";
      const folder = `${String(ri + 1).padStart(3, "0")}_${cat}`;
      photos.forEach((p, pi) => {
        let nm = String(p.file_name || "").trim();
        if (!nm) {
          try {
            nm = decodeURIComponent(new URL(p.url as string).pathname.split("/").pop() || "");
          } catch {
            nm = "";
          }
        }
        if (!nm) nm = `photo_${pi + 1}`;
        if (!/\.[a-z0-9]{2,5}$/i.test(nm)) nm += ".jpg";
        items.push({ folder, name: `${String(pi + 1).padStart(2, "0")}_${nm}`, url: p.url as string });
      });
    });
    if (!items.length) {
      toast("No photos in those reports.");
      return;
    }
    if (items.length > 120) {
      const ok = await confirmDialog(
        `This will build a ZIP of ${items.length} photos in your browser, which can be slow / memory-heavy for very large sets. For thousands of photos, select fewer reports and download in batches. Continue?`,
        { confirmText: "Download" }
      );
      if (!ok) return;
    }
    setDlSelBusy(true);
    try {
      const zip = new PizZip();
      let added = 0;
      let failed = 0;
      for (const it of items) {
        try {
          const blob = await fetchPhotoBlob(it.url);
          zip.file(`${it.folder}/${it.name}`, await blob.arrayBuffer());
          added += 1;
        } catch {
          failed += 1;
        }
      }
      if (!added) {
        toast("Could not download any photos.");
        return;
      }
      const content = zip.generate({ type: "blob", compression: "DEFLATE" } as any) as unknown as Blob;
      downloadBlob(content, `photos_${(projectName || projectId || "project").toString().slice(0, 40)}.zip`);
      toast(`Downloaded ${added} photo(s)${failed ? `; ${failed} failed` : ""}.`);
    } catch (e: any) {
      toast(e?.message || "Photo download failed");
    } finally {
      setDlSelBusy(false);
    }
  };

  // ✅ Convert the currently selected reports into a brand-new project.
  // The source project is left untouched; reports, photos and path points
  // (and optionally the GA setup) are copied into the new project.
  // Returns the result so the modal can show an in-modal success view;
  // throws on failure so the modal can show the error inline.
  const submitProjectFromSelected = async (opts: {
    name: string;
    includePhotos: boolean;
    includeGaSetup: boolean;
  }): Promise<{ projectId: string; name: string; reportsCopied: number }> => {
    if (!projectId) throw new Error("Project not loaded.");
    const ids = selectedIdsInOrder;
    if (!ids.length) {
      throw new Error("Select at least one report first (use the checkboxes).");
    }

    const finalName = opts.name.trim() || `${projectName} (subset ${ids.length})`;

    setCreatingFromSel(true);
    try {
      const data = await apiRequestJson("/api/projects/from-reports", {
        method: "POST",
        body: JSON.stringify({
          name: finalName,
          sourceProjectId: projectId,
          reportIds: ids,
          includePhotos: opts.includePhotos,
          includeGaSetup: opts.includeGaSetup,
        }),
      });

      const newId = String(data?.project?.id || "").trim();
      if (!newId) throw new Error("Project was created but no id was returned.");

      clearSelection();
      return {
        projectId: newId,
        name: finalName,
        reportsCopied: Number(data?.reportsCopied || 0),
      };
    } finally {
      setCreatingFromSel(false);
    }
  };

  // ✅ open the edit modal for any report
  const openEditReport = (r: ReportRow) => {
    setEditReportRow(r);
    setEditOpen(true);
  };

  // ✅ save edits to an existing report via PUT /api/reports/:id
  const saveEditReport = async (payload: {
    category: string;
    description: string;
    remarksAction: string;
    difficulty: VehicleMovement;
    latitude: number | null;
    longitude: number | null;
    km: number | null;
    hideCategoryIcon: boolean;
  }) => {
    if (!editReportRow) return;
    const reportId = editReportRow.id;

    const finalCategory = payload.category.trim() || "Report";
    const finalDescription = payload.description.trim() ? payload.description.trim() : null;
    const finalRemarks = payload.remarksAction.trim() ? payload.remarksAction.trim() : null;
    const finalDifficulty = payload.difficulty ? payload.difficulty : null;
    const finalLat = payload.latitude;
    const finalLon = payload.longitude;
    // Round to 2 decimals (metre precision) — see fmtKm.
    const finalKm =
      typeof payload.km === "number" && Number.isFinite(payload.km)
        ? Math.round(payload.km * 100) / 100
        : payload.km;

    await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}`, {
      method: "PUT",
      body: JSON.stringify({
        category: finalCategory,
        description: finalDescription,
        remarks_action: finalRemarks,
        difficulty: finalDifficulty,
        // NE Coordinates — write both the primary and fallback columns so the
        // report + export stay consistent wherever they read the location from.
        latitude: finalLat,
        longitude: finalLon,
        loc_lat: finalLat,
        loc_lon: finalLon,
        // KM (chainage) — write both column names; the API keeps only the ones
        // that exist on this install. null clears the point's own KM so the
        // export falls back to a computed cumulative distance.
        kms: finalKm,
        km: finalKm,
        // 1 = this point prints no category drawing. The category itself is
        // untouched, so the grid and the summary tables still use it.
        hide_category_icon: payload.hideCategoryIcon ? 1 : 0,
      }),
    });

    // Update the row in place so the table reflects the edit immediately.
    setReports((prev) =>
      prev.map((r) =>
        r.id === reportId
          ? {
              ...r,
              category: finalCategory,
              description: finalDescription,
              remarks_action: finalRemarks,
              difficulty: finalDifficulty,
              latitude: finalLat,
              longitude: finalLon,
              loc_lat: finalLat,
              loc_lon: finalLon,
              kms: finalKm,
              km: finalKm,
              hide_category_icon: payload.hideCategoryIcon ? 1 : 0,
            }
          : r
      )
    );
  };

  // ✅ Move a report's annotation DRAWINGS into a new separate report (inserted
  // right after it). The source report keeps its other images (photos / route
  // map / stage-summary table). Nothing is duplicated — the drawings are
  // re-parented, so each becomes its own report/observation.
  const [extractingDrawings, setExtractingDrawings] = useState<Record<string, boolean>>({});
  const extractDrawings = async (reportId: string) => {
    if (extractingDrawings[reportId]) return;
    const ok = window.confirm(
      "Move the drawing images from this report into a NEW separate report (placed right after it)?\n\nThe table / route-map / photo images stay on this report."
    );
    if (!ok) return;
    setExtractingDrawings((p) => ({ ...p, [reportId]: true }));
    try {
      const data = await apiRequestJson(
        `/api/reports/${encodeURIComponent(reportId)}/extract-drawings`,
        { method: "POST" }
      );
      const moved = Number(data?.movedPhotos || 0);
      toast(`Moved ${moved} drawing${moved === 1 ? "" : "s"} into a new report.`);
      await fetchReports(q, sortDir, vmFilter);
    } catch (e: any) {
      toast(e?.message || "Failed to extract drawings");
    } finally {
      setExtractingDrawings((p) => ({ ...p, [reportId]: false }));
    }
  };

  // ✅ Split a report that bundles several photos into ONE report PER photo.
  // The source keeps its first photo; every other photo is moved to a new
  // report inserted right after it — each keeping the SAME category AND
  // description. Nothing is duplicated or deleted (photos are re-parented).
  const [splittingPhotos, setSplittingPhotos] = useState<Record<string, boolean>>({});
  const splitPhotos = async (reportId: string) => {
    if (splittingPhotos[reportId]) return;
    const count = reports.find((r) => r.id === reportId)?.photos?.length || 0;
    const ok = window.confirm(
      `Split this report's ${count} photos into ${count} separate reports (one per photo), each keeping the SAME category and description?\n\nThe first photo stays on this report; the rest become new reports placed right after it.`
    );
    if (!ok) return;
    setSplittingPhotos((p) => ({ ...p, [reportId]: true }));
    try {
      const data = await apiRequestJson(
        `/api/reports/${encodeURIComponent(reportId)}/split-photos`,
        { method: "POST" }
      );
      const made = Number(data?.newReports || 0);
      toast(`Split into ${made + 1} reports (${made} new).`);
      await fetchReports(q, sortDir, vmFilter);
    } catch (e: any) {
      toast(e?.message || "Failed to split photos");
    } finally {
      setSplittingPhotos((p) => ({ ...p, [reportId]: false }));
    }
  };

  // ✅ Delete an entire report (hard delete via DELETE /api/reports/:id, which
  // also writes the audit log). Confirms first — it can't be undone.
  const [deletingReport, setDeletingReport] = useState<Record<string, boolean>>({});
  const deleteReport = async (reportId: string) => {
    if (deletingReport[reportId]) return;
    if (
      !(await confirmDialog(
        "Delete this entire report (and its photos)? This cannot be undone.",
        { confirmText: "Delete", danger: true }
      ))
    )
      return;
    setDeletingReport((p) => ({ ...p, [reportId]: true }));
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}`, { method: "DELETE" });
      setReports((prev) => prev.filter((r) => r.id !== reportId));
      toast("Report deleted.");
    } catch (e: any) {
      toast(e?.message || "Failed to delete report");
    } finally {
      setDeletingReport((p) => ({ ...p, [reportId]: false }));
    }
  };

  // ✅ re-number all reports in this project to have safe gaps (10,20,30...)
  // Space the rows out again as 10, 20, 30, ... The server does the whole
  // project in one statement. This used to fetch every report and send one
  // PUT per row - 450 round trips on a real survey, minutes of waiting.
  const renumberSortOrders = async () => {
    if (!projectId) return;
    await apiRequestJson(
      `/api/projects/${encodeURIComponent(projectId)}/reports/renumber`,
      { method: "POST" }
    );
  };

  // ✅ insert a report exactly after 'afterId'
// ✅ Insert manual points into report_path_points (used by Add Report modal too)
  async function insertManualPoints(reportId: string, text: string) {
    const raw = String(text || "").trim();
    if (!raw) return;

    const lines = raw
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);

    const parsed: Array<{ lat: number; lon: number }> = [];
    for (const line of lines) {
      const parts = line.split(/[, \t]+/).map((p) => p.trim()).filter(Boolean);
      if (parts.length < 2) continue;
      const lat = Number(parts[0]);
      const lon = Number(parts[1]);
      if (!Number.isFinite(lat) || !Number.isFinite(lon)) continue;
      if (Math.abs(lat) > 90 || Math.abs(lon) > 180) continue;
      parsed.push({ lat, lon });
    }
    if (!parsed.length) return;

    const lastRowsRes = await apiRequestJson("/api/db/query", {
      method: "POST",
      body: JSON.stringify({
        table: "report_path_points",
        action: "select",
        select: "seq",
        filters: [{ type: "eq", column: "report_id", value: reportId }],
        orders: [{ column: "seq", ascending: false }],
        limit: 1,
        maybeSingle: true,
      }),
    });
    const lastRow = lastRowsRes?.data || null;

    const startSeq = (lastRow as any)?.seq ? Number((lastRow as any).seq) + 1 : 1;
    const nowIso = new Date().toISOString();

    const rows = parsed.map((p, idx) => ({
      report_id: reportId,
      seq: startSeq + idx,
      latitude: p.lat,
      longitude: p.lon,
      elevation: null,
      accuracy: null,
      timestamp: nowIso,
    }));

    await apiRequestJson("/api/report_path_points", {
      method: "POST",
      body: JSON.stringify(rows),
    });
  }

  const insertReportAfter = async (afterId: string | null, payload: { category: string; description: string; remarksAction: string; difficulty: VehicleMovement; files: File[]; pointsText?: string; latlong?: string }) => {
    if (!projectId) return;

    // The very first point of a project has nothing to go after. The API's
    // "insert after" branch needs a previous row both to shift the numbering
    // and to copy its NOT NULL defaults from, so an empty project asks for
    // number 1 outright and lets the API fill the rest in.
    const isFirstPoint = !afterId;

    // make sure we have latest list order in memory
    const list = filteredSortedReports;
    const idx = isFirstPoint ? -1 : list.findIndex((x) => x.id === afterId);
    if (!isFirstPoint && idx === -1) throw new Error("Insert position not found.");

    // The SERVER places the new row: it shifts every row after this one
    // up by one and takes the freed number, in a single statement.
    //
    // This used to be worked out here instead, by halving the gap to the
    // next row - and bulk import numbers points 1, 2, 3, ..., so the gap
    // was always 1, every insert fell into the "too tight" branch, and it
    // renumbered the WHOLE project before adding anything. On a 450-point
    // survey that was hundreds of requests; anyone who gave up waiting and
    // refreshed found their point had never been created.
    if (!isFirstPoint) {
      const after = list[idx];

      // A row with no sort_order at all (older data) still has to be spaced
      // out first, or the server has nothing to insert after. Note the
      // explicit null check: Number(null) is 0, which IS finite, so testing
      // the converted value alone would let an unordered row through and the
      // new point would land at the top of the list instead.
      if (
        after.sort_order === null ||
        after.sort_order === undefined ||
        !Number.isFinite(Number(after.sort_order))
      ) {
        await renumberSortOrders();
        await fetchReports(q, sortDir, vmFilter);
        return insertReportAfter(afterId, payload);
      }
    }

    // No /api/auth/me round trip here. The API authenticates this request
    // and already falls back to the signed-in user for user_id and
    // created_by, so asking the server who we are first bought nothing and
    // cost a full round trip on every single point added.
    const nowIso = new Date().toISOString();

    // Parse the typed "lat, long" so the new report gets ITS OWN location
    // instead of inheriting the previous row's coordinates.
    const { lat: newLat, lon: newLon } = parseLatLng(payload.latlong || "");
    const coordFields =
      newLat != null && newLon != null
        ? { latitude: newLat, longitude: newLon, loc_lat: newLat, loc_lon: newLon }
        : {};

    let ins: { report?: { id?: string; sort_order?: number } } = {};
    try {
      ins = await apiRequestJson(`/api/projects/${encodeURIComponent(projectId)}/reports`, {
        method: "POST",
        body: JSON.stringify({
          // afterReportId triggers the API's "shift sort_order +1 for
          // every following row" branch and fills NOT NULL defaults
          // from the previous row. The first point of a project has no
          // such row, so it asks for number 1 directly instead.
          ...(isFirstPoint ? { sort_order: 1 } : { afterReportId: afterId }),
          category: payload.category || "Report",
          description: payload.description || null,
          remarks_action: payload.remarksAction?.trim() || null,
          difficulty: payload.difficulty ? payload.difficulty : "green",
          created_at: nowIso,
          // No sort_order here when there IS a row to go after: sending one
          // makes the API use it verbatim and skip the shift, which is what
          // forced the renumber-the-whole-project path above.
          ...coordFields,
        }),
      });
    } catch (err: any) {
      console.error("[ADD REPORT API ERROR]", {
        projectId,
        afterReportId: afterId,
        error: err?.message || String(err),
        detail: err?.detail || null,
        code: err?.code || null,
        sqlState: err?.sqlState || null,
        response: err?.response || null,
      });
      throw new Error(err?.message || `Failed to add report: ${String(err)}`);
    }

    const newId = String(ins?.report?.id || "").trim();
    if (!newId) {
      console.error("[ADD REPORT API ERROR]", {
        projectId,
        afterReportId: afterId,
        error: "API returned no report id",
        response: ins,
      });
      throw new Error("Failed to add report: API returned no report id");
    }
    console.log("[ADD REPORT API SUCCESS]", {
      projectId,
      afterReportId: afterId,
      newReportId: newId,
      newSortOrder: ins?.report?.sort_order ?? null,
    });

    // ✅ Photos (optional)
    let newPhotos: ReportPhotoRow[] = [];
    if (newId && payload.files?.length) {
      newPhotos = await uploadReportPhotos(projectId, newId, payload.files);
    }

    // ✅ Manual points -> report_path_points (optional)
    if (newId && payload.pointsText?.trim()) {
      await insertManualPoints(newId, payload.pointsText);
    }

    // Put the new point straight into the list rather than downloading the
    // whole project again.
    //
    // The refresh used to re-read every report in the project AND every
    // photo of every one of them, each with a freshly signed S3 URL. On a
    // 300-point survey that measured 552 KB, sent again for each point
    // added, with the Add dialog held open until it arrived -- so the more
    // points a survey had, the slower adding the next one got.
    //
    // The server shifted sort_order by +1 for every row that followed the
    // one we inserted behind, so doing exactly that here leaves the two
    // copies identical.
    //
    // Two cases still have to ask the server: a search or a difficulty
    // filter means the list holds only matching rows and the new point may
    // not be one of them, and a reply without a usable sort_order leaves
    // nothing to position the row by.
    const created = (ins?.report || null) as ReportRow | null;
    const createdSort = Number(created?.sort_order);
    const listIsFiltered = !!q.trim() || (vmFilter && vmFilter !== "all");

    if (!created?.id || !Number.isFinite(createdSort) || listIsFiltered) {
      await fetchReports(q, sortDir, vmFilter);
    } else {
      const row: ReportRow = { ...created, photos: newPhotos };
      setReports((prev) => listWithNewPoint(prev, row, sortDir));
    }
    setSelected({});
  };

  return (
    <div style={styles.containerFluid}>
      <div style={styles.pageInner}>
        {/* ✅ INSERT REPORT MODAL */}
        {insertOpen && projectId && (
          <InsertReportModal
            afterIndex={
              insertAfterId
                ? filteredSortedReports.findIndex((x) => x.id === insertAfterId) + 1
                : 0
            }
            onClose={() => setInsertOpen(false)}
            onCreate={async (p) => {
              try {
                await insertReportAfter(insertAfterId, p);
                setInsertOpen(false);
              } catch (e: any) {
                toast(e?.message || String(e));
              }
            }}
          />
        )}


        {/* ✅ PHOTO UPLOAD MODAL (for selected report) */}
        {photoOpen && projectId && photoReportId && (
          <PhotoUploadModal
            reportId={photoReportId}
            onClose={() => setPhotoOpen(false)}
            onUploaded={async () => {
              setPhotoOpen(false);
              await fetchReports(q, sortDir, vmFilter);
            }}
          />
        )}

        {/* ✅ PHOTO PREVIEW POPUP (click a table thumbnail) */}
        {/* ✅ DRAW ON PHOTO — the drawing REPLACES the photo in place */}
        {annotatePhoto && (
          <PhotoAnnotator
            photoUrl={annotatePhoto.url}
            reportId={annotatePhoto.reportId}
            photoId={annotatePhoto.photoId}
            onClose={() => setAnnotatePhoto(null)}
            onSaved={async (newUrl) => {
              const rid = annotatePhoto.reportId;
              const pid = annotatePhoto.photoId;
              setAnnotatePhoto(null);
              try {
                await fetchReports(q, sortDir, vmFilter);
              } catch {
                /* ignore refresh error — the photo saved regardless */
              }
              // The drawing replaces the photo in place, so its URL can be the
              // same and the browser would show the cached (old) image. Force a
              // reload of just this photo with a cache-buster, so the grid and
              // the open preview update immediately — no page refresh needed.
              const bust = (u: string) => (u ? `${u}${u.includes("?") ? "&" : "?"}e=${Date.now()}` : u);
              setReports((prev) =>
                prev.map((r) =>
                  r.id === rid
                    ? {
                        ...r,
                        photos: (r.photos || []).map((p) =>
                          p.id === pid ? { ...p, url: bust(newUrl || (p.url as string) || "") } : p
                        ),
                      }
                    : r
                )
              );
            }}
          />
        )}

        {/* ✅ PHOTO CROP MODAL — the crop REPLACES the photo in place */}
        {cropPhoto && (
          <PhotoCropper
            photoUrl={cropPhoto.url}
            reportId={cropPhoto.reportId}
            photoId={cropPhoto.photoId}
            onClose={() => setCropPhoto(null)}
            onSaved={async () => {
              setCropPhoto(null);
              try {
                await fetchReports(q, sortDir, vmFilter);
              } catch {
                /* ignore refresh error — the crop saved regardless */
              }
            }}
          />
        )}

        {photoPreview &&
          (() => {
            const rep = reports.find((r) => r.id === photoPreview.reportId);
            const list = rep?.photos || [];
            if (!list.length) return null;
            const idx = Math.max(0, Math.min(photoPreview.index, list.length - 1));
            const cur = list[idx];
            const included =
              cur.include_in_export == null || Number(cur.include_in_export) !== 0;
            const go = (dir: number) =>
              setPhotoPreview((p) =>
                p ? { ...p, index: (idx + dir + list.length) % list.length } : p
              );

            // Reorder the photos straight from this preview. Only the still
            // images are reordered (videos keep to the end), matching the Edit
            // modal and Report Photos modal. The preview stays on the SAME photo
            // as it moves, so "make the 4th photo the 2nd" is just two taps of
            // "◀ Move earlier".
            const stills = list.filter((p) => !isVideoUrl(p.url));
            const curStillIdx =
              cur.url && !isVideoUrl(cur.url) ? stills.findIndex((p) => p.id === cur.id) : -1;
            const canMoveEarlier = curStillIdx > 0;
            const canMoveLater = curStillIdx >= 0 && curStillIdx < stills.length - 1;
            const moveCur = async (dir: -1 | 1) => {
              if (curStillIdx < 0) return;
              const j = curStillIdx + dir;
              if (j < 0 || j >= stills.length) return;
              const newStills = stills.slice();
              [newStills[curStillIdx], newStills[j]] = [newStills[j], newStills[curStillIdx]];
              const videos = list.filter((p) => isVideoUrl(p.url));
              const newAll = [...newStills, ...videos];
              // optimistic: update the report's photos and keep the preview on
              // the moved photo
              setReports((prev) =>
                prev.map((r) => (r.id === photoPreview.reportId ? { ...r, photos: newAll } : r))
              );
              const newIndex = newAll.findIndex((p) => p.id === cur.id);
              setPhotoPreview((p) => (p ? { ...p, index: newIndex >= 0 ? newIndex : idx } : p));
              try {
                await apiRequestJson(
                  `/api/reports/${encodeURIComponent(photoPreview.reportId)}/photos`,
                  { method: "PATCH", body: JSON.stringify({ order: newStills.map((p) => p.id) }) }
                );
              } catch (e: any) {
                toast(e?.message || "Could not move the photo");
                await fetchReports(q, sortDir, vmFilter); // revert to server order
              }
            };
            return (
              <div
                style={{ ...styles.modalOverlay, zIndex: 1200 }}
                onMouseDown={() => setPhotoPreview(null)}
              >
                <div
                  style={{
                    background: "#fff",
                    borderRadius: 18,
                    border: "1px solid #EAECF0",
                    boxShadow: "0 20px 60px rgba(16,24,40,0.35)",
                    padding: 14,
                    width: "min(880px, 96vw)",
                    display: "grid",
                    gap: 10,
                    transform: `translate(${previewOffset.x}px, ${previewOffset.y}px)`,
                  }}
                  onMouseDown={(e) => e.stopPropagation()}
                  role="dialog"
                  aria-modal="true"
                  aria-label="Photo preview"
                >
                  {/* Drag the header to move this window out of the way. */}
                  <div
                    style={{ display: "flex", alignItems: "center", gap: 10, cursor: "move", touchAction: "none" }}
                    onPointerDown={(e) => {
                      // Don't start a drag from a button (e.g. the ✕ close).
                      if ((e.target as HTMLElement).closest("button")) return;
                      previewDragRef.current = { sx: e.clientX, sy: e.clientY, bx: previewOffset.x, by: previewOffset.y };
                      try { (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId); } catch {}
                    }}
                    onPointerMove={(e) => {
                      const d = previewDragRef.current;
                      if (!d) return;
                      setPreviewOffset({ x: d.bx + (e.clientX - d.sx), y: d.by + (e.clientY - d.sy) });
                    }}
                    onPointerUp={(e) => {
                      previewDragRef.current = null;
                      try { (e.currentTarget as HTMLElement).releasePointerCapture(e.pointerId); } catch {}
                    }}
                    title="Drag to move this window"
                  >
                    <div style={{ minWidth: 0, flex: 1 }}>
                      <div style={{ fontWeight: 950, color: "#101828", fontSize: 15 }}>
                        {rep?.category || "Report photo"}
                      </div>
                      <div
                        style={{
                          fontSize: 12,
                          fontWeight: 800,
                          color: "#667085",
                          whiteSpace: "nowrap",
                          overflow: "hidden",
                          textOverflow: "ellipsis",
                        }}
                      >
                        {viewingOriginal
                          ? "Original photo (before drawing)"
                          : list.length > 1
                          ? `Photo ${idx + 1} of ${list.length}`
                          : "Report photo"}
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() => setPhotoPreview(null)}
                      style={{
                        width: 36,
                        height: 36,
                        borderRadius: 12,
                        border: "1px solid #EAECF0",
                        background: "#fff",
                        fontWeight: 900,
                        fontSize: 16,
                        cursor: "pointer",
                        flexShrink: 0,
                      }}
                      title="Close (or click outside)"
                    >
                      ✕
                    </button>
                  </div>

                  {cur.url ? (
                    isVideoUrl(cur.url) ? (
                      <video
                        src={cur.url}
                        controls
                        playsInline
                        style={{
                          width: "100%",
                          maxHeight: "70vh",
                          objectFit: "contain",
                          borderRadius: 12,
                          background: "#0B1220",
                        }}
                      />
                    ) : (
                      // eslint-disable-next-line @next/next/no-img-element
                      <img
                        src={viewingOriginal && originalUrl ? originalUrl : (cur.url as string)}
                        alt={cur.file_name || "Report photo"}
                        style={{
                          // Hug the picture instead of filling a fixed box.
                          // A photo narrower than the panel used to leave the
                          // dark panel showing down both sides, which reads as
                          // black bars burnt into the photo - they never were.
                          display: "block",
                          margin: "0 auto",
                          width: "auto",
                          maxWidth: "100%",
                          maxHeight: "70vh",
                          objectFit: "contain",
                          borderRadius: 12,
                        }}
                      />
                    )
                  ) : (
                    <div style={{ height: 240, borderRadius: 12, background: "#0B1220" }} />
                  )}

                  {/* Thumbnail strip — shows the photo ORDER (numbered), highlights the
                      current one, and reorders live as you Move earlier/later so you can
                      SEE which photo goes where. Tap a thumbnail to jump to it. */}
                  {stills.length > 1 && (
                    <div style={{ display: "flex", gap: 6, overflowX: "auto", padding: "2px 0" }}>
                      {stills.map((ph, si) => {
                        const active = ph.id === cur.id;
                        return (
                          <button
                            key={ph.id}
                            type="button"
                            onClick={() =>
                              setPhotoPreview((pp) =>
                                pp ? { ...pp, index: list.findIndex((x) => x.id === ph.id) } : pp
                              )
                            }
                            title={`Photo ${si + 1} — tap to view`}
                            style={{
                              position: "relative",
                              flexShrink: 0,
                              width: 72,
                              height: 54,
                              borderRadius: 8,
                              border: active ? "3px solid #175CD3" : "2px solid #D0D5DD",
                              overflow: "hidden",
                              padding: 0,
                              cursor: "pointer",
                              background: "#F2F4F7",
                            }}
                          >
                            {ph.url ? (
                              // eslint-disable-next-line @next/next/no-img-element
                              <img
                                src={photoThumbUrl(ph.url, 200)}
                                onError={(e) => showOriginalInstead(e, ph.url)}
                                loading="lazy"
                                decoding="async"
                                alt=""
                                style={{ width: "100%", height: "100%", objectFit: "cover", display: "block" }}
                              />
                            ) : null}
                            <span
                              style={{
                                position: "absolute",
                                bottom: 0,
                                right: 0,
                                background: active ? "#175CD3" : "rgba(16,24,40,0.78)",
                                color: "#fff",
                                fontSize: 10,
                                fontWeight: 900,
                                padding: "0 5px",
                                borderTopLeftRadius: 6,
                              }}
                            >
                              {si + 1}
                            </span>
                          </button>
                        );
                      })}
                    </div>
                  )}

                  <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
                    {cur.url && !isVideoUrl(cur.url) ? (
                      <button
                        type="button"
                        style={{ ...styles.btnGhost, borderColor: "#7C3AED", color: "#6D28D9", fontWeight: 900 }}
                        onClick={() =>
                          setAnnotatePhoto({
                            url: cur.url as string,
                            reportId: photoPreview.reportId,
                            photoId: cur.id,
                          })
                        }
                        title="Draw or edit arrows / text labels on this photo (reopens your saved drawing so you can move or re-type it)"
                      >
                        ✏️ Draw / edit
                      </button>
                    ) : null}
                    <input
                      ref={addPhotoInputRef}
                      type="file"
                      accept="image/*,video/*,.pdf,application/pdf"
                      multiple
                      style={{ display: "none" }}
                      onChange={(e) => {
                        addPhotoToReport(photoPreview.reportId, e.target.files);
                        e.currentTarget.value = "";
                      }}
                    />
                    <button
                      type="button"
                      style={{ ...styles.btnGhost, borderColor: "#12B76A", color: "#027A48", fontWeight: 900, opacity: addingPhoto ? 0.6 : 1 }}
                      onClick={() => addPhotoInputRef.current?.click()}
                      disabled={addingPhoto}
                      title="Add another photo to this report"
                    >
                      {addingPhoto ? "Adding…" : "➕ Add photo"}
                    </button>
                    {cur.url && !isVideoUrl(cur.url) ? (
                      <button
                        type="button"
                        style={{ ...styles.btnGhost, borderColor: "#7C3AED", color: "#6D28D9", fontWeight: 900 }}
                        onClick={() =>
                          setCropPhoto({
                            url: cur.url as string,
                            reportId: photoPreview.reportId,
                            photoId: cur.id,
                          })
                        }
                        title="Crop this photo (the crop replaces it)"
                      >
                        ✂️ Crop photo
                      </button>
                    ) : null}
                    {(cur.url && /annotated|cropped/i.test(cur.url)) ||
                    (cur.file_name && /annotated|cropped/i.test(cur.file_name)) ? (
                      <button
                        type="button"
                        style={{ ...styles.btnGhost, borderColor: "#F79009", color: "#B54708", fontWeight: 900, opacity: removingDrawingId === cur.id ? 0.6 : 1 }}
                        onClick={() => removeDrawing(photoPreview.reportId, cur)}
                        disabled={removingDrawingId === cur.id}
                        title="Remove the drawing and restore the original photo (if the original is still stored)"
                      >
                        {removingDrawingId === cur.id ? "Restoring…" : "🧹 Remove drawing"}
                      </button>
                    ) : null}
                    {(cur.url && /annotated|cropped/i.test(cur.url)) ||
                    (cur.file_name && /annotated|cropped/i.test(cur.file_name)) ||
                    cur.original_url ||
                    cur.anno_base_url ? (
                      <button
                        type="button"
                        style={{ ...styles.btnGhost, borderColor: "#1570EF", color: "#175CD3", fontWeight: 900, opacity: resolvingOriginal ? 0.6 : 1 }}
                        onClick={() =>
                          viewingOriginal
                            ? setViewingOriginal(false)
                            : openOriginalView(photoPreview.reportId, cur)
                        }
                        disabled={resolvingOriginal}
                        title="See the original photo before the drawing"
                      >
                        {resolvingOriginal
                          ? "Loading…"
                          : viewingOriginal
                          ? "↩ Show edited"
                          : "🔍 View original"}
                      </button>
                    ) : null}
                    <button
                      type="button"
                      style={{ ...styles.btnGhost, borderColor: "#FDA29B", color: "#B42318", fontWeight: 900 }}
                      onClick={async () => {
                        if (
                          !(await confirmDialog(
                            "Delete this photo from the report? (e.g. remove the old one with the date stamp, keeping your cropped copy)",
                            { confirmText: "Delete", danger: true }
                          ))
                        )
                          return;
                        try {
                          await apiRequestJson(
                            `/api/reports/${encodeURIComponent(photoPreview.reportId)}/photos?photoId=${encodeURIComponent(cur.id)}`,
                            { method: "DELETE" }
                          );
                          await fetchReports(q, sortDir, vmFilter);
                          setPhotoPreview((p) => (p ? { ...p, index: Math.max(0, idx - 1) } : p));
                        } catch (e: any) {
                          toast(e?.message || "Failed to delete photo");
                        }
                      }}
                      title="Delete this photo from the report"
                    >
                      🗑 Delete photo
                    </button>
                    {list.length > 1 && (
                      <>
                        <button type="button" style={styles.btnGhost} onClick={() => go(-1)}>
                          ← Prev
                        </button>
                        <button type="button" style={styles.btnGhost} onClick={() => go(1)}>
                          Next →
                        </button>
                        <span style={{ fontSize: 12, fontWeight: 900, color: "#475467" }}>
                          Photo {idx + 1} / {list.length}
                        </span>
                      </>
                    )}
                    {stills.length > 1 && curStillIdx >= 0 && (
                      <>
                        <button
                          type="button"
                          style={{ ...styles.btnGhost, borderColor: "#B2DDFF", color: "#175CD3", fontWeight: 900, opacity: canMoveEarlier ? 1 : 0.4, cursor: canMoveEarlier ? "pointer" : "not-allowed" }}
                          onClick={() => moveCur(-1)}
                          disabled={!canMoveEarlier}
                          title="Move this photo one place earlier (changes its order in the report & Word file)"
                        >
                          ◀ Move earlier
                        </button>
                        <button
                          type="button"
                          style={{ ...styles.btnGhost, borderColor: "#B2DDFF", color: "#175CD3", fontWeight: 900, opacity: canMoveLater ? 1 : 0.4, cursor: canMoveLater ? "pointer" : "not-allowed" }}
                          onClick={() => moveCur(1)}
                          disabled={!canMoveLater}
                          title="Move this photo one place later (changes its order in the report & Word file)"
                        >
                          Move later ▶
                        </button>
                      </>
                    )}
                    <label
                      style={{
                        marginLeft: "auto",
                        display: "inline-flex",
                        alignItems: "center",
                        gap: 8,
                        padding: "8px 14px",
                        borderRadius: 12,
                        border: included ? "2px solid #12B76A" : "2px solid #D0D5DD",
                        background: included ? "#F6FEF9" : "#fff",
                        cursor: "pointer",
                        fontWeight: 900,
                        fontSize: 13,
                        color: included ? "#027A48" : "#667085",
                        opacity: photoToggling[cur.id] ? 0.6 : 1,
                      }}
                    >
                      <input
                        type="checkbox"
                        checked={included}
                        disabled={!!photoToggling[cur.id]}
                        onChange={() => togglePhotoInclude(photoPreview.reportId, cur)}
                        style={{ width: 18, height: 18, cursor: "pointer", accentColor: "#12B76A" }}
                      />
                      {included ? "In Word file" : "Not in Word file"}
                    </label>
                  </div>
                </div>
              </div>
            );
          })()}

        {/* ✅ STAGE SUMMARY EDITOR MODAL */}
        {stageOpen && (
          <div style={styles.modalOverlay}>
            <div
              style={{ ...styles.modalCard, width: "min(680px, 96vw)", maxHeight: "88vh", display: "grid", gap: 12, overflow: "hidden" }}
              onMouseDown={(e) => e.stopPropagation()}
              role="dialog"
              aria-modal="true"
              aria-label="Edit Stage Summary"
            >
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                <div style={{ minWidth: 0, flex: 1 }}>
                  <div style={styles.modalTitle}>📊 Stage Summary</div>
                  <div style={styles.modalHint}>
                    {stageOverridden
                      ? "Custom (edited) — this is what the Word export uses."
                      : "Auto-calculated from the reports. Edit any value to override it in the export."}
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => setStageOpen(false)}
                  style={{ width: 36, height: 36, borderRadius: 12, border: "1px solid #EAECF0", background: "#fff", fontWeight: 900, fontSize: 16, cursor: "pointer", flexShrink: 0 }}
                  title="Close"
                >
                  ✕
                </button>
              </div>

              {stageLoading ? (
                <div style={{ padding: 30, textAlign: "center", fontWeight: 800, color: "#667085" }}>Loading…</div>
              ) : (
                <>
                  <div style={{ overflow: "auto", maxHeight: "56vh", border: "1px solid #EAECF0", borderRadius: 12 }}>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 84px 96px", alignItems: "stretch" }}>
                      <div style={{ fontWeight: 900, fontSize: 12, color: "#475467", padding: "10px 12px", background: "#F9FAFB", borderBottom: "1px solid #EAECF0" }}>Category</div>
                      <div style={{ fontWeight: 900, fontSize: 12, color: "#475467", padding: "10px 12px", background: "#F9FAFB", borderBottom: "1px solid #EAECF0", textAlign: "center" }}>Count</div>
                      <div style={{ fontWeight: 900, fontSize: 12, color: "#475467", padding: "10px 12px", background: "#F9FAFB", borderBottom: "1px solid #EAECF0", textAlign: "center" }}>Row</div>
                      {stageRows.map((row, i) => (
                        <React.Fragment key={i}>
                          <input
                            value={row.label}
                            onChange={(e) => setStageRows((prev) => prev.map((r, j) => (j === i ? { ...r, label: e.target.value } : r)))}
                            placeholder="Category name"
                            style={{ border: "none", borderBottom: "1px solid #F2F4F7", padding: "10px 12px", fontWeight: 700, outline: "none", minWidth: 0 }}
                          />
                          <input
                            value={String(row.count)}
                            inputMode="numeric"
                            onChange={(e) => {
                              const n = e.target.value.replace(/[^0-9]/g, "");
                              setStageRows((prev) => prev.map((r, j) => (j === i ? { ...r, count: n === "" ? 0 : Number(n) } : r)));
                            }}
                            style={{ border: "none", borderBottom: "1px solid #F2F4F7", padding: "10px 12px", fontWeight: 800, textAlign: "center", outline: "none", minWidth: 0 }}
                          />
                          <div style={{ display: "inline-flex", gap: 2, alignItems: "center", justifyContent: "center", borderBottom: "1px solid #F2F4F7" }}>
                            <button type="button" title="Move up" disabled={i === 0} onClick={() => setStageRows((prev) => { if (i === 0) return prev; const c = [...prev]; [c[i - 1], c[i]] = [c[i], c[i - 1]]; return c; })} style={{ width: 24, height: 24, borderRadius: 6, border: "1px solid #EAECF0", background: "#fff", cursor: i === 0 ? "default" : "pointer", opacity: i === 0 ? 0.4 : 1, fontWeight: 900 }}>↑</button>
                            <button type="button" title="Move down" disabled={i === stageRows.length - 1} onClick={() => setStageRows((prev) => { if (i >= prev.length - 1) return prev; const c = [...prev]; [c[i + 1], c[i]] = [c[i], c[i + 1]]; return c; })} style={{ width: 24, height: 24, borderRadius: 6, border: "1px solid #EAECF0", background: "#fff", cursor: i === stageRows.length - 1 ? "default" : "pointer", opacity: i === stageRows.length - 1 ? 0.4 : 1, fontWeight: 900 }}>↓</button>
                            <button type="button" title="Remove row" onClick={() => setStageRows((prev) => prev.filter((_, j) => j !== i))} style={{ width: 24, height: 24, borderRadius: 6, border: "1px solid #FDA29B", background: "#fff", color: "#B42318", cursor: "pointer", fontWeight: 900 }}>✕</button>
                          </div>
                        </React.Fragment>
                      ))}
                      {!stageRows.length && (
                        <div style={{ gridColumn: "1 / -1", padding: 20, textAlign: "center", color: "#667085", fontWeight: 700 }}>No rows — add one below.</div>
                      )}
                    </div>
                  </div>

                  <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
                    <button type="button" onClick={() => setStageRows((prev) => [...prev, { label: "", count: 0 }])} style={styles.btnGhost}>
                      + Add row
                    </button>
                    <span style={{ fontSize: 12, fontWeight: 800, color: "#667085" }}>
                      Total: {stageRows.reduce((a, r) => a + (Number(r.count) || 0), 0)}
                    </span>
                    <button
                      type="button"
                      onClick={copyStageSummary}
                      disabled={!stageRows.length}
                      style={{ ...styles.btnGhost, opacity: stageRows.length ? 1 : 0.5 }}
                      title="Copy the table — paste it into Excel or Word"
                    >
                      📋 Copy
                    </button>
                    <button
                      type="button"
                      onClick={downloadStageSummary}
                      disabled={!stageRows.length}
                      style={{ ...styles.btnGhost, opacity: stageRows.length ? 1 : 0.5 }}
                      title="Download as a CSV file (opens in Excel)"
                    >
                      ⬇ Download
                    </button>
                    {stageOverridden && (
                      <button type="button" onClick={resetStageSummary} disabled={stageSaving} style={{ ...styles.btnGhost, borderColor: "#FDA29B", color: "#B42318", marginLeft: "auto" }}>
                        Reset to auto
                      </button>
                    )}
                    <button type="button" onClick={saveStageSummary} disabled={stageSaving} style={{ ...styles.btnPrimary, marginLeft: stageOverridden ? 0 : "auto" }}>
                      {stageSaving ? "Saving…" : "Save"}
                    </button>
                  </div>
                </>
              )}
            </div>
          </div>
        )}

        {/* ✅ EDIT REPORT MODAL */}
        {editOpen && editReportRow && projectId && (
          <EditReportModal
            report={editReportRow}
            projectId={projectId}
            prevKm={(() => {
              const idx = filteredSortedReports.findIndex((x) => x.id === editReportRow.id);
              for (let j = idx - 1; j >= 0; j -= 1) {
                const k = ownKm(filteredSortedReports[j]);
                if (Number.isFinite(k)) return k;
              }
              return null;
            })()}
            nextKm={(() => {
              const idx = filteredSortedReports.findIndex((x) => x.id === editReportRow.id);
              for (let j = idx + 1; j < filteredSortedReports.length; j += 1) {
                const k = ownKm(filteredSortedReports[j]);
                if (Number.isFinite(k)) return k;
              }
              return null;
            })()}
            onClose={() => setEditOpen(false)}
            onSave={async (p) => {
              try {
                await saveEditReport(p);
                setEditOpen(false);
              } catch (e: any) {
                toast(e?.message || String(e));
              }
            }}
          />
        )}

        {/* ✅ REORDER SURVEY POINTS MODAL */}
        {reorderOpen && projectId && (
          <ReorderReportsModal
            projectId={projectId}
            onClose={() => setReorderOpen(false)}
            onSaved={async () => {
              setReorderOpen(false);
              await fetchReports(q, sortDir, vmFilter);
              toast("Point order saved.");
            }}
          />
        )}

        {clientLogoOpen && (
          <div style={styles.modalOverlay}>
            <div
              style={{ ...styles.modalCard, width: "min(520px, 96vw)" }}
              onMouseDown={(e) => e.stopPropagation()}
              role="dialog"
              aria-modal="true"
              aria-label="Client logo"
            >
              <div style={styles.modalTitle}>🏢 Client Logo</div>
              <div style={styles.modalHint}>
                Optional. The client&apos;s logo appears at the <b>top-right</b> of every page of the
                exported report. The RACE logo stays at the top-left (always included).
              </div>

              <input
                ref={clientLogoInputRef}
                type="file"
                accept="image/png,image/jpeg,image/*"
                style={{ display: "none" }}
                onChange={(e) => {
                  const f = e.target.files?.[0] || null;
                  uploadClientLogo(f);
                  if (clientLogoInputRef.current) clientLogoInputRef.current.value = "";
                }}
              />

              {project?.client_logo_url ? (
                <div style={{ marginTop: 12, display: "flex", flexDirection: "column", gap: 10, alignItems: "flex-start" }}>
                  <div style={{ fontWeight: 800, color: "#475467", fontSize: 13 }}>Current client logo:</div>
                  <div style={{ border: "1px solid #EAECF0", borderRadius: 12, padding: 10, background: "#fff" }}>
                    {/* eslint-disable-next-line @next/next/no-img-element */}
                    <img src={project.client_logo_url} alt="Client logo" style={{ maxWidth: 260, maxHeight: 90, display: "block" }} />
                  </div>
                </div>
              ) : (
                <div style={{ marginTop: 12, padding: 14, borderRadius: 12, border: "1px dashed #D0D5DD", background: "#F9FAFB", fontWeight: 700, color: "#667085" }}>
                  No client logo yet. Use a PNG with a transparent background for the cleanest result.
                </div>
              )}

              <div style={{ display: "flex", gap: 10, marginTop: 16, flexWrap: "wrap" }}>
                <button
                  style={styles.btnPrimary}
                  onClick={() => clientLogoInputRef.current?.click()}
                  disabled={clientLogoBusy}
                >
                  {clientLogoBusy ? "Saving…" : project?.client_logo_url ? "Replace logo" : "Upload logo"}
                </button>
                {project?.client_logo_url ? (
                  <button style={styles.btnGhost} onClick={removeClientLogo} disabled={clientLogoBusy}>
                    Remove
                  </button>
                ) : null}
                <button style={styles.btnGhost} onClick={() => setClientLogoOpen(false)} disabled={clientLogoBusy}>
                  Close
                </button>
              </div>
            </div>
          </div>
        )}

        {/* ✅ NEW PROJECT FROM SELECTED REPORTS MODAL */}
        {fromSelOpen && (
          <CreateProjectFromSelectedModal
            count={stats.selectedCount}
            listedCount={stats.shown}
            baseName={projectName}
            saving={creatingFromSel}
            onSelectAll={selectAllVisible}
            onClose={() => setFromSelOpen(false)}
            onCreate={submitProjectFromSelected}
          />
        )}

        {/* ✅ MANUAL POINTS MODAL */}
        {manualPointsOpen && manualPointsReportId && (
          <ManualPointsModal
            reportId={manualPointsReportId}
            onClose={closeManualPoints}
            onSave={async (text) => {
              try {
                await saveManualPoints(manualPointsReportId, text);
                closeManualPoints();
                toast("Points saved.");
              } catch (e: any) {
                toast(e?.message || String(e));
              }
            }}
          />

        )}

        {/* ✅ GA CHOICE MODAL (Edit or Skip) */}
        {gaChoiceOpen && projectId && (
          <div style={styles.modalOverlay}>
            <div
              style={{ ...styles.modalCard, width: "min(560px, 96vw)" }}
              onMouseDown={(e) => e.stopPropagation()}
              role="dialog"
              aria-modal="true"
              aria-label="GA exists"
            >
              <div style={styles.modalTitle}>GA Setup Already Exists</div>

              <div style={styles.modalHint}>
                GA setup already exists for this project. Do you want to <b>Edit</b> it (Objective + Map + Locations +
                GA images + Conclusion) or <b>Skip</b> and continue export?
              </div>


              <div style={styles.modalActions}>
                <button
                  style={styles.btnGhost}
                  onClick={() => {
                    setGaChoiceOpen(false);
                    openExportModal();
                  }}
                >
                  Skip
                </button>

                <button
                  style={styles.btnPrimary}
                  onClick={() => {
                    setGaChoiceOpen(false);
                    setGaSetupReason("Edit GA setup (Objective, Map, Locations, GA images, Conclusion).");
                    setGaSetupOpen(true);
                  }}
                >
                  Edit
                </button>
              </div>

              <div style={styles.modalNote}>Locations inputs are near “Upload map” (4 inputs).</div>
            </div>
          </div>
        )}

        {/* ✅ GA SETUP MODAL (before export) */}
        {gaSetupOpen && projectId && (
          <RouteSetupModal
            projectId={projectId}
            reason={gaSetupReason}
            existingPageId={gaExistingPageId}
            onClose={() => setGaSetupOpen(false)}
            onSaved={() => {
              setGaSetupOpen(false);
              if (gaStandalone) {
                toast("GA drawing saved.");
              } else {
                openExportModal();
              }
            }}
          />
        )}

        {/* ========= SHARE LINKS LIST MODAL ========= */}
        {shareLinksOpen && (
          <div style={styles.modalOverlay}>
            <div
              style={{ ...styles.modalCard, width: "min(720px, 96vw)", maxHeight: "85vh", overflowY: "auto" }}
              onMouseDown={(e) => e.stopPropagation()}
              role="dialog"
              aria-modal="true"
              aria-label="Share links"
            >
              <div style={styles.modalTitle}>🔗 Share Links</div>
              <div style={styles.modalHint}>
                Password-protected links to this project&apos;s animated report. Corrections to
                reports show on the same link automatically. Create new links from the route map
                (open a point → map → Share).
              </div>

              {shareLinksLoading ? (
                <div style={{ padding: 18, color: "#667085" }}>Loading…</div>
              ) : shareLinks.length === 0 ? (
                <div style={{ padding: 18, color: "#98A2B3", fontWeight: 700 }}>
                  No share links yet. Open the route map and click <b>Share</b> to create one.
                </div>
              ) : (
                <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 8 }}>
                  {shareLinks.map((s) => {
                    const url = typeof window !== "undefined" ? `${window.location.origin}${s.path}` : s.path;
                    return (
                      <div
                        key={s.id}
                        style={{
                          border: "1px solid #EAECF0",
                          borderRadius: 12,
                          padding: 12,
                          background: s.revoked ? "#FEF3F2" : "#FCFCFD",
                          opacity: s.revoked ? 0.75 : 1,
                        }}
                      >
                        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap" }}>
                          <div style={{ fontWeight: 800, color: "#101828" }}>
                            {s.title || "Shared report"}
                            {s.revoked ? <span style={{ color: "#B42318", fontWeight: 800 }}> — revoked</span> : null}
                          </div>
                          <div style={{ fontSize: 12, color: "#98A2B3", fontWeight: 700 }}>
                            {s.reportCount ? `${s.reportCount} points` : "all points"}
                            {s.createdAt ? ` · ${new Date(s.createdAt).toLocaleDateString()}` : ""}
                          </div>
                        </div>
                        <div style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 8, flexWrap: "wrap" }}>
                          <input
                            readOnly
                            value={url}
                            onFocus={(e) => e.currentTarget.select()}
                            style={{ flex: 1, minWidth: 180, height: 36, borderRadius: 8, border: "1px solid #D0D5DD", padding: "0 10px", fontWeight: 700, background: "#fff", textDecoration: s.revoked ? "line-through" : "none" }}
                          />
                          {!s.revoked && (
                            <>
                              <button style={{ ...styles.btnGhost, height: 36 }} onClick={() => copyShareRow(s.id, url)}>
                                {copiedShareId === s.id ? "✓ Copied" : "🔗 Share"}
                              </button>
                              <button style={{ ...styles.btnGhost, height: 36 }} onClick={() => startEditShare(s)}>
                                ✏️ Edit
                              </button>
                              <button
                                style={{ ...styles.btnGhost, height: 36, borderColor: "#FDA29B", color: "#B42318" }}
                                onClick={() => deleteShareLink(s.id)}
                              >
                                🗑 Delete
                              </button>
                            </>
                          )}
                        </div>

                        {editShareId === s.id && (
                          <div style={{ marginTop: 10, paddingTop: 10, borderTop: "1px dashed #EAECF0", display: "grid", gap: 8 }}>
                            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 8, flexWrap: "wrap" }}>
                              <div style={{ fontWeight: 800, color: "#101828", fontSize: 13 }}>
                                Choose the points in this summary — tick to add, untick to remove (same link)
                              </div>
                              <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                                <button
                                  type="button"
                                  style={{ ...styles.btnGhost, height: 28, fontSize: 12 }}
                                  onClick={() => setEditShareSel(new Set(filteredSortedReports.map((r) => r.id)))}
                                >
                                  All
                                </button>
                                <button
                                  type="button"
                                  style={{ ...styles.btnGhost, height: 28, fontSize: 12 }}
                                  onClick={() => setEditShareSel(new Set())}
                                >
                                  None
                                </button>
                                {/* Quick pick: set the link to ONLY one route difficulty. */}
                                {(["green", "yellow", "red"] as const).map((d) => (
                                  <button
                                    key={d}
                                    type="button"
                                    style={{
                                      ...styles.btnGhost,
                                      height: 28,
                                      fontSize: 12,
                                      borderColor: d === "green" ? "#12B76A" : d === "yellow" ? "#eab308" : "#F04438",
                                      color: d === "green" ? "#027A48" : d === "yellow" ? "#854d0e" : "#B42318",
                                    }}
                                    title={`Set the link to only the ${d} points`}
                                    onClick={() =>
                                      setEditShareSel(
                                        new Set(
                                          filteredSortedReports
                                            .filter((r) => normalizeVM(r.difficulty) === d)
                                            .map((r) => r.id)
                                        )
                                      )
                                    }
                                  >
                                    {d === "green" ? "🟢" : d === "yellow" ? "🟡" : "🔴"} Only {d}
                                  </button>
                                ))}
                              </div>
                            </div>
                            <div style={{ fontSize: 12, color: "#667085" }}>
                              {editShareSel.size} of {filteredSortedReports.length} points selected
                            </div>
                            <div
                              style={{
                                maxHeight: 220,
                                overflowY: "auto",
                                border: "1px solid #EAECF0",
                                borderRadius: 8,
                                padding: 6,
                                background: "#fff",
                              }}
                            >
                              {filteredSortedReports.map((r, ri) => (
                                <label
                                  key={r.id}
                                  style={{ display: "flex", alignItems: "center", gap: 8, padding: "5px 6px", borderRadius: 6, cursor: "pointer" }}
                                >
                                  <input
                                    type="checkbox"
                                    checked={editShareSel.has(r.id)}
                                    onChange={() => toggleEditPoint(r.id)}
                                    style={{ width: 16, height: 16 }}
                                  />
                                  <span style={{ fontWeight: 800, color: "#475467", minWidth: 28 }}>#{ri + 1}</span>
                                  <span style={{ fontWeight: 700, color: "#101828", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                                    {r.category || "Report"}
                                    {Number.isFinite(ownKm(r)) ? ` — KM ${ownKm(r)}` : ""}
                                  </span>
                                </label>
                              ))}
                            </div>
                            <div style={{ borderTop: "1px dashed #EAECF0", marginTop: 10, paddingTop: 10 }}>
                              <div style={{ fontWeight: 800, color: "#101828", fontSize: 13, marginBottom: 6 }}>
                                🔑 Change link password
                              </div>
                              <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
                                <input
                                  style={{ ...styles.input, maxWidth: 280, height: 34 }}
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
                            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end", marginTop: 10 }}>
                              <button style={{ ...styles.btnGhost, height: 34 }} onClick={() => setEditShareId("")} disabled={savingShareEdit}>
                                Cancel
                              </button>
                              <button
                                style={{ ...styles.btnPrimary, height: 34, opacity: savingShareEdit ? 0.6 : 1 }}
                                onClick={() => saveShareEdit(s.id)}
                                disabled={savingShareEdit}
                              >
                                {savingShareEdit ? "Saving…" : "Save changes"}
                              </button>
                            </div>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}

              <div style={{ ...styles.modalActions, marginTop: 14 }}>
                <button style={styles.btnGhost} onClick={() => setShareLinksOpen(false)}>
                  Close
                </button>
              </div>
            </div>
          </div>
        )}

        {/* ========= EXPORT MODAL ========= */}
        {exportModalOpen && (
          <div style={styles.modalOverlay}>
            <div
              style={{ ...styles.modalCard, width: "min(720px, 96vw)" }}
              onMouseDown={(e) => e.stopPropagation()}
              role="dialog"
              aria-modal="true"
              aria-label="Export"
            >
              <div style={styles.modalTitle}>Export</div>

              <div style={styles.modalHint}>
                Generate file first (with an estimated timer), then click <b>Download now</b>.
              </div>

              {exportFormat !== "gpx" && longTextPoints.length > 0 && (
                <div
                  style={{
                    marginTop: 10,
                    padding: "10px 12px",
                    borderRadius: 10,
                    border:
                      "1px solid " +
                      (longTextPoints.some((p) => p.level === "spills") ? "#F0A8A8" : "#F2D08A"),
                    background: longTextPoints.some((p) => p.level === "spills")
                      ? "#FDF2F2"
                      : "#FFF9EC",
                    color: "#5A3A12",
                    fontSize: 13,
                    lineHeight: 1.5,
                  }}
                >
                  <div style={{ fontWeight: 700, marginBottom: 4 }}>
                    {longTextPoints.some((p) => p.level === "spills")
                      ? "Text too long - the photo will move to the next page"
                      : "Text is long - the photo will be printed smaller"}
                  </div>
                  <div>
                    {longTextPoints.some((p) => p.level === "spills")
                      ? "On these points the OBSERVATION / REMARKS text fills the page, so the photo cannot print under its own table. Shorten the text on them, then export."
                      : "On these points the text leaves less room, so the photo is shrunk to fit under its table. Shorten the text if you want a bigger photo."}
                  </div>
                  <ul style={{ margin: "6px 0 0", paddingLeft: 18 }}>
                    {longTextPoints.slice(0, 8).map((p) => (
                      <li key={p.id || p.point}>
                        <button
                          type="button"
                          title="Open this point and shorten its text"
                          onClick={() => {
                            const row = pointsForExport.find((r) => r.id === p.id);
                            if (!row) return;
                            // Leave the Export dialog and open the point. The
                            // warning is a useMemo over the reports, so saving
                            // re-measures it before the next export.
                            setExportModalOpen(false);
                            openEditReport(row);
                          }}
                          style={{
                            background: "none",
                            border: 0,
                            padding: 0,
                            font: "inherit",
                            fontWeight: 900,
                            color: "#1D4ED8",
                            textDecoration: "underline",
                            cursor: "pointer",
                          }}
                        >
                          Point #{p.point}
                        </button>
                        {p.km ? ` (KM ${p.km})` : ""} —{" "}
                        {p.longest === "remarks"
                          ? "REMARKS"
                          : p.longest === "location"
                            ? "LOCATION"
                            : "OBSERVATION"}{" "}
                        is the long one
                        {p.level === "spills"
                          ? " · photo goes to the next page"
                          : ` · photo printed at ${p.photoHeightIn.toFixed(1)}in instead of ${STD_PHOTO_H_IN.toFixed(1)}in`}
                      </li>
                    ))}
                  </ul>
                  {longTextPoints.length > 8 && (
                    <div style={{ marginTop: 4 }}>…and {longTextPoints.length - 8} more.</div>
                  )}
                </div>
              )}

              <div style={{ marginTop: 4 }}>
                <div style={styles.routeLabel}>Format</div>
                <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
                  <label style={styles.radioRow}>
                    <input
                      type="radio"
                      name="fmt"
                      checked={exportFormat === "docx"}
                      onChange={() => setExportFormat("docx")}
                    />
                    <div>
                      <div style={styles.radioTitle}>Word (DOCX)</div>
                      <div style={styles.radioSub}>Editable Word file with photos</div>
                    </div>
                  </label>

                  <label style={styles.radioRow}>
                    <input
                      type="radio"
                      name="fmt"
                      checked={exportFormat === "pdf"}
                      onChange={() => setExportFormat("pdf")}
                    />
                    <div>
                      <div style={styles.radioTitle}>PDF</div>
                      <div style={styles.radioSub}>Same report as Word, as a PDF</div>
                    </div>
                  </label>

                  <label style={styles.radioRow}>
                    <input type="radio" name="fmt" checked={exportFormat === "gpx"} onChange={() => setExportFormat("gpx")} />
                    <div>
                      <div style={styles.radioTitle}>GPX</div>
                      <div style={styles.radioSub}>NE coordinate track points only</div>
                    </div>
                  </label>
                </div>
              </div>

              {/* Mode + options */}
              <div style={styles.exportGrid}>
                <div style={styles.routeLabel}>What to export</div>

                <div style={{ display: "grid", gap: 10 }}>
                  {exportFormat === "gpx" ? (
                    <>
                      <label style={{ ...styles.radioRow, opacity: stats.selectedCount ? 1 : 0.5 }}>
                        <input
                          type="radio"
                          name="mode"
                          disabled={!stats.selectedCount}
                          checked={exportMode === "selectedOne"}
                          onChange={() => setExportMode("selectedOne")}
                        />
                        <div>
                          <div style={styles.radioTitle}>Selected reports (one GPX)</div>
                          <div style={styles.radioSub}>Exports {stats.selectedCount} selected reports</div>
                        </div>
                      </label>

                      <label style={styles.radioRow}>
                        <input type="radio" name="mode" checked={exportMode === "all"} onChange={() => setExportMode("all")} />
                        <div>
                          <div style={styles.radioTitle}>All reports (Project)</div>
                          <div style={styles.radioSub}>Exports every report in this project</div>
                        </div>
                      </label>
                    </>
                  ) : (
                    <>
                      <label style={styles.radioRow}>
                        <input type="radio" name="mode" checked={exportMode === "listed"} onChange={() => setExportMode("listed")} />
                        <div>
                          <div style={styles.radioTitle}>Listed (current filter/search)</div>
                          <div style={styles.radioSub}>Exports {stats.shown} reports currently shown</div>
                        </div>
                      </label>

                      <label style={{ ...styles.radioRow, opacity: stats.selectedCount ? 1 : 0.5 }}>
                        <input
                          type="radio"
                          name="mode"
                          disabled={!stats.selectedCount}
                          checked={exportMode === "selectedOne"}
                          onChange={() => setExportMode("selectedOne")}
                        />
                        <div>
                          <div style={styles.radioTitle}>Selected (one DOCX)</div>
                          <div style={styles.radioSub}>Exports {stats.selectedCount} selected reports into one file</div>
                        </div>
                      </label>

                      <label style={{ ...styles.radioRow, opacity: stats.selectedCount ? 1 : 0.5 }}>
                        <input
                          type="radio"
                          name="mode"
                          disabled={!stats.selectedCount}
                          checked={exportMode === "selectedSplit"}
                          onChange={() => setExportMode("selectedSplit")}
                        />
                        <div>
                          <div style={styles.radioTitle}>Selected (split by stages)</div>
                          <div style={styles.radioSub}>Generates multiple DOCX files (A, B, C…)</div>
                        </div>
                      </label>

                      <label style={styles.radioRow}>
                        <input type="radio" name="mode" checked={exportMode === "all"} onChange={() => setExportMode("all")} />
                        <div>
                          <div style={styles.radioTitle}>All reports (Project)</div>
                          <div style={styles.radioSub}>Exports every report in this project</div>
                        </div>
                      </label>
                    </>
                  )}
                </div>

                {/* Name */}
                <div style={styles.routeLabel}>File name</div>
                <input
                  style={styles.input}
                  value={exportName}
                  onChange={(e) => setExportName(e.target.value)}
                  placeholder="Example: TSPL to Nallur"
                />

                {/* Word + PDF: Split ranges (PDF is the same report, converted
                    on the server, so every DOCX option applies to it too —
                    these used to be gated on "docx" alone, which greyed the
                    watermark out whenever PDF was picked). */}
                <div style={styles.routeLabel}>Stage split</div>
                <input
                  style={{
                    ...styles.input,
                    opacity: exportFormat !== "gpx" && exportMode === "selectedSplit" ? 1 : 0.5,
                  }}
                  disabled={exportFormat === "gpx" || exportMode !== "selectedSplit"}
                  value={stageRanges}
                  onChange={(e) => setStageRanges(e.target.value)}
                  placeholder='Example: "1-12,13-14,15-25"'
                />

                {/* Word + PDF: Options */}
                <div style={styles.routeLabel}>Options</div>
                {exportFormat !== "gpx" ? (
                  <div style={{ display: "flex", gap: 12, flexWrap: "wrap", alignItems: "center" }}>
                    <label style={{ display: "inline-flex", gap: 8, alignItems: "center", fontWeight: 800 }}>
                      <input
                        type="checkbox"
                        checked={includePhotos}
                        onChange={(e) => setIncludePhotos(e.target.checked)}
                        style={{ width: 16, height: 16 }}
                      />
                      Include photos
                    </label>

                    <label style={{ display: "inline-flex", gap: 8, alignItems: "center", fontWeight: 800 }}>
                      <input
                        type="checkbox"
                        checked={includeGa}
                        onChange={(e) => setIncludeGa(e.target.checked)}
                        style={{ width: 16, height: 16 }}
                      />
                      Include GA drawing
                    </label>

                    <label style={{ display: "inline-flex", gap: 8, alignItems: "center", fontWeight: 800 }}>
                      <input
                        type="checkbox"
                        checked={wmEnabled}
                        onChange={(e) => setWmEnabled(e.target.checked)}
                        style={{ width: 16, height: 16 }}
                      />
                      Watermark
                    </label>
                  </div>
                ) : (
                  <div style={{ fontSize: 12, fontWeight: 800, color: "#667085" }}>
                    GPX exports only NE coordinate points (no photos / watermark).
                  </div>
                )}

                {/* Word + PDF: Watermark text */}
                <div style={styles.routeLabel}>Watermark text</div>
                <input
                  style={{ ...styles.input, opacity: exportFormat !== "gpx" && wmEnabled ? 1 : 0.5 }}
                  value={wmText}
                  disabled={exportFormat === "gpx" || !wmEnabled}
                  placeholder={`CONFIDENTIAL REPORT: ${projectName}`}
                  onChange={(e) => {
                    setWmDirty(true);
                    setWmText(e.target.value);
                  }}
                />
              </div>

              <div style={styles.modalActions}>
                <button style={styles.btnGhost} onClick={() => setExportModalOpen(false)}>
                  Cancel
                </button>
                <button style={styles.btnPrimary} onClick={runExport}>
                  Generate
                </button>
              </div>

              {exportFormat !== "gpx" ? (
                <div style={styles.modalNote}>
                  Tip: If export is slow, try disabling <b>Include photos</b>.
                </div>
              ) : (
                <div style={styles.modalNote}>Tip: Select only needed reports for smaller GPX.</div>
              )}
            </div>
          </div>
        )}

        {/* ========= DOWNLOAD PROGRESS MODAL ========= */}
        {dlOpen && (
          <div style={styles.modalOverlay}>
            <div
              style={{ ...styles.modalCard, width: "min(640px, 96vw)" }}
              onMouseDown={(e) => e.stopPropagation()}
              role="dialog"
              aria-modal="true"
              aria-label="Download progress"
            >
              <div style={styles.modalTitle}>{dlTitle || "Working…"}</div>

              {!dlDone ? (
                <>
                  <div style={styles.modalHint}>
                    Estimated remaining: <b>{dlSecondsLeft}s</b>
                    {dlSecondsLeft === 0 ? (
                      <span style={{ marginLeft: 6, color: "#b42318" }}>(still working…)</span>
                    ) : null}
                  </div>
                  <div style={styles.progressBarOuter}>
                    <div style={styles.progressBarInner} />
                  </div>
                  <div style={styles.modalNote}>Please keep this tab open until generation finishes.</div>
                </>
              ) : dlError ? (
                <>
                  <div style={{ ...styles.modalHint, color: "#b42318" }}>{dlError}</div>
                  <div style={styles.modalActions}>
                    <button style={styles.btnPrimary} onClick={closeDl}>
                      Close
                    </button>
                  </div>
                </>
              ) : (
                <>
                  <div style={styles.modalHint}>Ready. Click download below.</div>

                  <div style={{ display: "grid", gap: 10, marginTop: 8 }}>
                    {preparedFiles.map((f) => (
                      <button
                        key={f.fileName}
                        style={styles.btnPrimary}
                        onClick={() => downloadPreparedFile(f)}
                        title="Download now"
                      >
                        Download: {f.fileName}
                      </button>
                    ))}
                  </div>

                  <div style={styles.modalActions}>
                    <button style={styles.btnGhost} onClick={closeDl}>
                      Close
                    </button>
                  </div>

                  <div style={styles.modalNote}>
                    If your browser blocks multiple downloads (split stages), click each file button one-by-one.
                  </div>
                </>
              )}
            </div>
          </div>
        )}

        {/* ========= HEADER ========= */}
        <div style={styles.headerCard}>
          <div style={{ display: "grid", gap: 6, minWidth: 240 }}>
            <Link href="/projects" style={styles.backLink}>
              ← Back to Projects
            </Link>

            <div style={styles.title}>{projectName}</div>

            <div style={styles.metaRow}>
              <span style={styles.pill}>Project ID: {projectId}</span>
              <span style={styles.pill}>Showing: {stats.shown}</span>
              <span style={styles.pill}>Filter: {vmFilterLabel(vmFilter)}</span>
              <span style={styles.pill}>Last: {stats.last}</span>
              <span style={styles.pill}>Selected: {stats.selectedCount}</span>
              <span style={{ ...styles.pill, background: "#EFF6FF", color: "#1D4ED8" }}>
                Tip: click one, then Shift+click another to select a range
              </span>
            </div>
          </div>

          <div style={styles.actions}>
            <button style={styles.btnGhost} onClick={load} disabled={loading}>
              {loading ? "Refreshing..." : "Refresh"}
            </button>

            <button
              style={styles.btnGhost}
              onClick={() => setSortDir((p) => (p === "asc" ? "desc" : "asc"))}
              disabled={loading}
              title="Toggle ascending/descending"
            >
              Sort: {sortDir === "asc" ? "Ascending" : "Descending"}
            </button>

            {/* ✅ KM + coordinates only, as Excel */}
            <button
              style={styles.btnGhost}
              onClick={downloadCoordinatesXlsx}
              disabled={loading || xlsxLoading}
              title={
                stats.selectedCount
                  ? `Download KM & coordinates for ${stats.selectedCount} selected report(s)`
                  : "Download KM & coordinates for all reports"
              }
            >
              {xlsxLoading ? "Preparing…" : "KM + Coords (Excel)"}
            </button>

            {/* ✅ Upload KM values in bulk from an Excel sheet */}
            <input
              ref={kmUploadRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              style={{ display: "none" }}
              onChange={(e) => {
                const f = e.target.files?.[0] || null;
                if (f) uploadKmXlsx(f);
                if (kmUploadRef.current) kmUploadRef.current.value = "";
              }}
            />
            <button
              style={styles.btnGhost}
              onClick={() => kmUploadRef.current?.click()}
              disabled={loading || kmUploading}
              title="Upload an Excel sheet (S.No + KM columns) to set each point's KM in bulk"
            >
              {kmUploading ? "Uploading…" : "⬆ Upload KM (Excel)"}
            </button>

            {/* Download the photos ONLY (no Word file) of the selected/listed reports. */}
            <button
              style={{ ...styles.btnGhost, opacity: dlSelBusy ? 0.6 : 1 }}
              onClick={downloadSelectedReportPhotos}
              disabled={loading || dlSelBusy}
              title={
                stats.selectedCount
                  ? `Download the photos (only) of ${stats.selectedCount} selected report(s) as a ZIP`
                  : "Download the photos (only) of all listed reports as a ZIP"
              }
            >
              {dlSelBusy
                ? "Zipping photos…"
                : `⬇ Photos${stats.selectedCount ? ` (${stats.selectedCount})` : ""}`}
            </button>

            {/* Reorder is now done by dragging a row directly in the list below,
                so the separate "Reorder points" button was removed. */}

            {/* ✅ Edit the GA drawing / route page on its own (export no longer
                asks about GA every time once it's set up). */}
            <button
              style={styles.btnGhost}
              onClick={openGaEditor}
              disabled={loading || gaEditorBusy}
              title="View or edit the GA drawing / route page (Objective, Map, Locations, GA images, Conclusion)"
            >
              {gaEditorBusy ? "Opening…" : "🖼 GA Drawing"}
            </button>

            {/* ✅ Client logo — optional, shown top-right of the exported report
                (the RACE logo stays top-left, mandatory). */}
            <button
              style={styles.btnGhost}
              onClick={() => setClientLogoOpen(true)}
              disabled={loading}
              title="Add the client's logo (shown top-right of the report). The RACE logo stays top-left."
            >
              {project?.client_logo_url ? "🏢 Client Logo ✓" : "🏢 Client Logo"}
            </button>

            <button
              style={styles.btnGhost}
              onClick={openShareLinks}
              title="See all the share links for this project (copy or revoke them)"
            >
              🔗 Share Links
            </button>

            {/* ✅ only change: Export button now uses gate */}
            <button style={styles.btnPrimary} onClick={onClickExport} disabled={loading}>
              Export
            </button>

            {/* Delete selected — moved up here to the top header so it's easy
                to reach; shows only when at least one report is selected. */}
            {stats.selectedCount > 0 && (
              <button
                style={{
                  ...styles.btnGhost,
                  borderColor: "#FDA29B",
                  background: "#FEF3F2",
                  color: "#B42318",
                  fontWeight: 900,
                  opacity: bulkDeleting ? 0.6 : 1,
                  cursor: bulkDeleting ? "not-allowed" : "pointer",
                }}
                onClick={bulkDeleteSelected}
                disabled={bulkDeleting}
                title="Delete all selected reports"
              >
                {bulkDeleting ? "Deleting…" : `🗑 Delete selected (${stats.selectedCount})`}
              </button>
            )}
          </div>
        </div>

        {/* ========= REPORTS CONTROLS ========= */}
        <div style={styles.card}>
          <div style={styles.cardHeader}>
            <div style={styles.cardTitle}>Reports</div>
            <div style={styles.cardHint}>{q.trim() ? `Results for “${q.trim()}”` : `Showing ${stats.shown} reports`}</div>
          </div>

          <div style={styles.controlsRow}>
            <div style={{ position: "relative", flex: 1, minWidth: 280 }}>
              <input
                style={{ ...styles.input, paddingRight: 38 }}
                placeholder='Search (FTS): try "bridge", "culvert", "tspl", "red"...'
                value={q}
                onChange={(e) => setQ(e.target.value)}
              />
              {q ? (
                <button style={styles.inputClearBtn} onClick={() => setQ("")} title="Clear search">
                  ×
                </button>
              ) : null}
            </div>

            <select
              value={vmFilter}
              onChange={(e) => setVmFilter(e.target.value as VMFilter)}
              style={styles.select}
              title="Filter by route difficulty"
            >
              <option value="all">Difficulty: All</option>
              <option value="green">Green</option>
              <option value="yellow">Yellow</option>
              <option value="red">Red</option>
              <option value="unset">Not set</option>
            </select>

            <button
              style={styles.btnGhost}
              onClick={() => {
                setQ("");
                setVmFilter("all");
              }}
              disabled={!q && vmFilter === "all"}
              title="Clear search + filter"
            >
              Clear all
            </button>

            {/* Selection dropdown */}
            <div ref={selMenuRef} style={{ position: "relative" }}>
              <button style={styles.btnGhost} onClick={() => setSelMenuOpen((v) => !v)} title="Selection actions">
                Selection ▾
              </button>

              {selMenuOpen && (
                <div style={styles.menu}>
                  <button style={styles.menuItem} onClick={selectAllVisible} disabled={!stats.shown}>
                    Select all listed
                  </button>
                  <button style={styles.menuItem} onClick={clearSelection} disabled={!stats.selectedCount}>
                    Clear selection
                  </button>
                </div>
              )}
            </div>

            <button
              style={styles.btnGhost}
              onClick={openPhotoUpload}
              disabled={stats.selectedCount !== 1}
              title={
                stats.selectedCount !== 1
                  ? "Select exactly 1 report"
                  : "View/upload photos and choose which go into the Word file"
              }
            >
              Photos
            </button>

            <button
              style={styles.btnGhost}
              onClick={openRouteMap}
              disabled={loading || !filteredSortedReports.length}
              title={
                stats.selectedCount
                  ? `Animated route map of ${stats.selectedCount} selected reports`
                  : "Animated route map of all reports"
              }
            >
              🗺️ Route map
            </button>

            <button
              style={styles.btnGhost}
              onClick={openFinalized}
              title="Upload / download the finalized Word report (stored in S3)"
            >
              📎 Finalized
            </button>

            <button
              style={styles.btnGhost}
              onClick={openStageSummary}
              title="Edit the Stage Summary (category counts) used in the Word export"
            >
              📊 Stage Summary
            </button>

            <button
              style={styles.btnPrimary}
              onClick={() => setFromSelOpen(true)}
              disabled={creatingFromSel}
              title="Create a new project from selected reports"
            >
              {creatingFromSel
                ? "Creating..."
                : `Create project from selected${stats.selectedCount ? ` (${stats.selectedCount})` : ""}`}
            </button>
          </div>
        </div>

        {/* ========= TABLE ========= */}
        {loading ? (
          <div style={styles.stateCard}>Loading...</div>
        ) : loadError ? (
          <div style={styles.stateCard}>{loadError}</div>
        ) : filteredSortedReports.length === 0 ? (
          <div style={styles.stateCard}>
            {q.trim() || vmFilter !== "all" ? (
              <>
                <div style={{ fontWeight: 900, color: "#101828" }}>No reports found</div>
                <div style={{ marginTop: 6, color: "#667085", fontWeight: 700 }}>
                  Try a different search keyword or filter.
                </div>
              </>
            ) : (
              // Nothing is hidden by a search or a filter -- the project is
              // genuinely empty. Every other way of adding a point hangs off
              // an existing row's insert button, so without this there is no
              // way to create the first one.
              <>
                <div style={{ fontWeight: 900, color: "#101828" }}>No points yet</div>
                <div style={{ marginTop: 6, color: "#667085", fontWeight: 700 }}>
                  This project is empty. Add the first point to start the survey.
                </div>
                <button
                  type="button"
                  style={{ ...styles.btnPrimary, marginTop: 14 }}
                  onClick={() => openInsertModal(null)}
                >
                  ➕ Add the first point
                </button>
              </>
            )}
          </div>
        ) : (
          <div style={styles.tableCard}>
            {kmOrderIssues.size > 0 && (
              <div
                style={{
                  margin: "0 0 12px",
                  padding: "10px 14px",
                  borderRadius: 10,
                  background: "#FEF3F2",
                  border: "1px solid #FDA29B",
                  color: "#B42318",
                  fontWeight: 800,
                  display: "flex",
                  flexDirection: "column",
                  gap: 4,
                }}
              >
                <div>
                  ⚠ KM is not increasing at {kmOrderIssues.size} point
                  {kmOrderIssues.size === 1 ? "" : "s"}. Each point's KM should be greater than the
                  point before it.
                </div>
                <div style={{ fontWeight: 700, color: "#912018" }}>
                  {filteredSortedReports
                    .map((r, i) => ({ r, i }))
                    .filter(({ r }) => kmOrderIssues.has(r.id))
                    .slice(0, 8)
                    .map(({ r, i }) => {
                      const iss = kmOrderIssues.get(r.id)!;
                      return `#${i + 1} (${iss.thisKm} km ≤ previous ${iss.prevKm} km)`;
                    })
                    .join(",  ")}
                  {kmOrderIssues.size > 8 ? " …" : ""}
                </div>
                <div style={{ fontWeight: 700, color: "#912018" }}>
                  Open the point (Edit) and set a correct KM to fix it.
                </div>
              </div>
            )}
            {missingLocationCount > 0 && !fillLocBusy && (
              <div
                style={{
                  margin: "0 0 12px",
                  padding: "10px 14px",
                  borderRadius: 10,
                  background: "#FFFAEB",
                  border: "1px solid #FEC84B",
                  color: "#B54708",
                  fontWeight: 800,
                  display: "flex",
                  alignItems: "center",
                  gap: 12,
                  flexWrap: "wrap",
                }}
              >
                <span>
                  📍 {missingLocationCount} point
                  {missingLocationCount === 1 ? " has" : "s have"} no place name yet
                  {missingLocationCount === 1 ? "" : " (they read \u201cSet location\u201d)"}.
                </span>
                <span style={{ fontWeight: 700, color: "#93370D" }}>
                  The report works them out while it builds, which is what makes a long
                  export slow. Fill them in now and you can check them first.
                </span>
                <button
                  type="button"
                  onClick={fillLocations}
                  style={{
                    marginLeft: "auto",
                    padding: "8px 14px",
                    borderRadius: 10,
                    fontWeight: 900,
                    fontSize: 13,
                    cursor: "pointer",
                    whiteSpace: "nowrap",
                    border: "1px solid #B54708",
                    background: "#B54708",
                    color: "#fff",
                  }}
                >
                  📍 Fill them in
                </button>
              </div>
            )}
            <div
              style={{
                display: "flex",
                alignItems: "center",
                gap: 6,
                margin: "2px 0 8px",
                fontSize: 13,
                fontWeight: 700,
                color: "#667085",
              }}
            >
              <span style={{ fontSize: 15, color: "#98A2B3" }}>⠿</span>
              Drag any row up or down to reorder the points — grab it anywhere except the
              buttons, tick-boxes and photos.
              {(() => {
                const pinnedCount = filteredSortedReports.filter((r) => pinnedIds[r.id]).length;
                const idle = summaryBusy === "";
                const canExport = pinnedCount > 0 && idle;
                // Same report in either format — the server renders the DOCX
                // and converts it with LibreOffice when PDF is asked for.
                const btnBase = {
                  padding: "8px 14px",
                  borderRadius: 10,
                  fontWeight: 900,
                  fontSize: 13,
                  cursor: canExport ? "pointer" : "not-allowed",
                  whiteSpace: "nowrap" as const,
                };
                const tip =
                  pinnedCount === 0
                    ? "Pin points (📌) to build a Summary report from them"
                    : `Build a Summary report from the ${pinnedCount} pinned point(s)`;
                return (
                  <span style={{ marginLeft: "auto", display: "inline-flex", gap: 8 }}>
                    {/* The report works the LOCATION cell out from GPS at
                        export time, so a fresh project has no place name
                        stored and every row reads "Set location". This
                        resolves them now, into the grid. */}
                    <button
                      type="button"
                      onClick={fillLocations}
                      disabled={fillLocBusy}
                      title="Work out the missing place names from each point's GPS and show them here. Anything you typed yourself is left alone."
                      style={{
                        ...btnBase,
                        cursor: fillLocBusy ? "wait" : "pointer",
                        border: "1px solid #D0D5DD",
                        background: "#fff",
                        color: "#344054",
                      }}
                    >
                      {fillLocBusy
                        ? `📍 ${fillLocNote || "Working…"}`
                        : `📍 Fill locations${missingLocationCount ? ` (${missingLocationCount})` : ""}`}
                    </button>
                    {fillLocBusy ? (
                      <button
                        type="button"
                        onClick={() => {
                          fillLocStopRef.current = true;
                          setFillLocNote("stopping…");
                        }}
                        title="Stop after the batch running now. Everything already worked out is kept."
                        style={{
                          ...btnBase,
                          cursor: "pointer",
                          border: "1px solid #FDA29B",
                          background: "#FEF3F2",
                          color: "#B42318",
                        }}
                      >
                        Stop
                      </button>
                    ) : null}
                    <button
                      type="button"
                      onClick={() => exportPinnedSummary("docx")}
                      disabled={!canExport}
                      title={tip + " (Word)"}
                      style={{
                        ...btnBase,
                        border: "1px solid " + (pinnedCount ? "#1D4ED8" : "#E4E7EC"),
                        background: canExport ? "#2563EB" : "#F2F4F7",
                        color: canExport ? "#fff" : "#98A2B3",
                      }}
                    >
                      {summaryBusy === "docx"
                        ? "Building…"
                        : `📋 Summary report (Word)${pinnedCount ? ` — ${pinnedCount} pinned` : ""}`}
                    </button>
                    <button
                      type="button"
                      onClick={() => exportPinnedSummary("pdf")}
                      disabled={!canExport}
                      title={tip + " (PDF)"}
                      style={{
                        ...btnBase,
                        border: "1px solid " + (pinnedCount ? "#1D4ED8" : "#E4E7EC"),
                        background: "#FFFFFF",
                        color: canExport ? "#1D4ED8" : "#98A2B3",
                      }}
                    >
                      {summaryBusy === "pdf" ? "Building…" : "📕 PDF"}
                    </button>
                  </span>
                );
              })()}
            </div>
            <div style={styles.tableWrapNoScroll}>
              <table style={styles.table}>
                <thead>
                  <tr>
                    <th className="col-idx" style={styles.th}>
                      #
                    </th>
                    <th className="col-sel" style={styles.th}>
                      <label
                        style={{ display: "inline-flex", alignItems: "center", gap: 6, cursor: "pointer" }}
                        title="Select / clear all listed reports"
                      >
                        <input
                          type="checkbox"
                          checked={
                            filteredSortedReports.length > 0 &&
                            filteredSortedReports.every((r) => selected[r.id])
                          }
                          onChange={(e) =>
                            e.target.checked ? selectAllVisible() : clearSelection()
                          }
                          style={{ width: 18, height: 18, cursor: "pointer" }}
                        />
                        All
                      </label>
                    </th>
                    <th className="col-id" style={styles.th}>
                      NE Coordinates &amp; Location
                    </th>
                    <th className="col-cat" style={styles.th}>
                      Category
                    </th>
                    <th className="col-desc" style={styles.th}>
                      Description &amp; Remarks
                    </th>
                    <th className="col-photos" style={styles.th}>
                      Photos (tick = in Word)
                    </th>
                    <th className="col-vm" style={styles.th}>
                      Route difficulty
                    </th>
                    <th className="col-created" style={styles.th}>
                      Created
                    </th>
                    <th className="col-act" style={{ ...styles.th, textAlign: "right" }}>
                      Actions
                    </th>
                  </tr>
                </thead>

                <tbody>
                  {filteredSortedReports.map((r, i) => {
                    const created = r.created_at ? new Date(r.created_at).toLocaleString() : "—";
                    const desc = displayDescription((r.description || "").trim());
                    const vmValue = normalizeVM(r.difficulty);
                    const riskValue =
                      r.summary_risk === "low" || r.summary_risk === "medium" || r.summary_risk === "high"
                        ? r.summary_risk
                        : "";

                    return (
                      <React.Fragment key={r.id}>
                        <tr
                          draggable={!savingOrder}
                          onDragStart={(e) => {
                            // Drag from anywhere on the row EXCEPT its interactive
                            // controls (buttons, inputs, selects, photos, KM edit).
                            const t = e.target as HTMLElement;
                            if (t.closest("button, input, select, textarea, a, img, video, [data-no-drag]")) {
                              e.preventDefault();
                              return;
                            }
                            setDragRow(i);
                            try {
                              e.dataTransfer.effectAllowed = "move";
                              e.dataTransfer.setData("text/plain", String(i));
                            } catch {
                              /* ignore */
                            }
                          }}
                          onDragEnd={() => {
                            setDragRow(null);
                            setDragOverRow(null);
                          }}
                          onDragOver={(e) => {
                            if (dragRow == null) return;
                            e.preventDefault();
                            if (dragOverRow !== i) setDragOverRow(i);
                          }}
                          onDrop={(e) => {
                            if (dragRow == null) return;
                            e.preventDefault();
                            const from = dragRow;
                            setDragRow(null);
                            setDragOverRow(null);
                            reorderByDrag(from, i);
                          }}
                          style={{
                            cursor: savingOrder ? "wait" : "grab",
                            ...(pinnedIds[r.id] ? { background: "#DBEAFE" } : {}),
                            ...(dragOverRow === i && dragRow != null && dragRow !== i
                              ? { outline: "2px dashed #2563EB", outlineOffset: -2, background: "#EFF6FF" }
                              : {}),
                          }}
                        >
                          <td className="col-idx" style={{ ...styles.td, cursor: savingOrder ? "wait" : "grab", whiteSpace: "nowrap" }}>
                            <span
                              title="Drag the row to reorder this point"
                              style={{ color: "#98A2B3", fontSize: 16, marginRight: 4, userSelect: "none" }}
                            >
                              ⠿
                            </span>
                            {i + 1}
                            <button
                              type="button"
                              data-no-drag
                              onClick={(e) => {
                                e.stopPropagation();
                                togglePinned(r.id);
                              }}
                              title={pinnedIds[r.id] ? "Unpin this point" : "Pin this point to highlight it"}
                              aria-pressed={!!pinnedIds[r.id]}
                              style={{
                                marginLeft: 6,
                                padding: 0,
                                border: "none",
                                background: "transparent",
                                cursor: "pointer",
                                fontSize: 16,
                                lineHeight: 1,
                                verticalAlign: "middle",
                                opacity: pinnedIds[r.id] ? 1 : 0.4,
                                filter: pinnedIds[r.id] ? "none" : "grayscale(1)",
                              }}
                            >
                              📌
                            </button>
                          </td>

                          <td className="col-sel" style={styles.td}>
                            <input
                              type="checkbox"
                              checked={!!selected[r.id]}
                              onChange={(e) =>
                                handleRowSelect(
                                  i,
                                  r.id,
                                  (e.nativeEvent as MouseEvent)?.shiftKey === true
                                )
                              }
                              style={{ width: 18, height: 18, cursor: "pointer" }}
                            />
                          </td>

                          <td className="col-id" style={styles.td}>
                            {(() => {
                              const lat = rowLat(r);
                              const lon = rowLon(r);
                              if (coordEditId === r.id) {
                                return (
                                  <div
                                    data-no-drag
                                    style={{ display: "flex", flexDirection: "column", gap: 4 }}
                                    onClick={(e) => e.stopPropagation()}
                                  >
                                    <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                                      <span style={{ fontSize: 11, fontWeight: 800, color: "#475467", width: 26 }}>N</span>
                                      <input
                                        autoFocus
                                        value={coordLatVal}
                                        inputMode="decimal"
                                        placeholder="latitude"
                                        onChange={(e) => setCoordLatVal(e.target.value)}
                                        onKeyDown={(e) => {
                                          if (e.key === "Enter") saveInlineCoord(r);
                                          if (e.key === "Escape") setCoordEditId("");
                                        }}
                                        style={{ width: 112, height: 26, borderRadius: 7, border: "1px solid #D0D5DD", padding: "0 6px", fontWeight: 700, fontSize: 12, outline: "none" }}
                                      />
                                    </div>
                                    <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                                      <span style={{ fontSize: 11, fontWeight: 800, color: "#475467", width: 26 }}>E</span>
                                      <input
                                        value={coordLonVal}
                                        inputMode="decimal"
                                        placeholder="longitude"
                                        onChange={(e) => setCoordLonVal(e.target.value)}
                                        onKeyDown={(e) => {
                                          if (e.key === "Enter") saveInlineCoord(r);
                                          if (e.key === "Escape") setCoordEditId("");
                                        }}
                                        style={{ width: 112, height: 26, borderRadius: 7, border: "1px solid #D0D5DD", padding: "0 6px", fontWeight: 700, fontSize: 12, outline: "none" }}
                                      />
                                    </div>
                                    <div style={{ display: "flex", gap: 4 }}>
                                      <button
                                        type="button"
                                        onClick={() => saveInlineCoord(r)}
                                        disabled={coordSaving}
                                        title="Save coordinates"
                                        style={{ height: 26, padding: "0 8px", borderRadius: 7, border: "none", background: "#12B76A", color: "#fff", fontWeight: 900, cursor: "pointer", fontSize: 12 }}
                                      >
                                        {coordSaving ? "…" : "✓ Save"}
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => setCoordEditId("")}
                                        title="Cancel"
                                        style={{ height: 26, padding: "0 8px", borderRadius: 7, border: "1px solid #D0D5DD", background: "#fff", color: "#475467", fontWeight: 900, cursor: "pointer", fontSize: 12 }}
                                      >
                                        ✕
                                      </button>
                                    </div>
                                  </div>
                                );
                              }
                              return (
                                <div
                                  data-no-drag
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setCoordEditId(r.id);
                                    setCoordLatVal(lat == null ? "" : String(lat));
                                    setCoordLonVal(lon == null ? "" : String(lon));
                                  }}
                                  title="Click to edit the NE coordinates"
                                  style={{ cursor: "pointer", display: "inline-flex", flexDirection: "column", gap: 1, fontSize: 12, fontWeight: 700, color: "#475467", lineHeight: 1.3 }}
                                >
                                  <span>{lat == null ? "N —" : formatNeLat(lat)}</span>
                                  <span>{lon == null ? "E —" : formatNeLon(lon)}</span>
                                  <span style={{ fontSize: 11, color: "#1570EF", fontWeight: 800 }}>✏️ edit</span>
                                </div>
                              );
                            })()}

                            {/* The place name the report prints in its LOCATION
                                cell. Blank = the export reverse-geocodes one. */}
                            {(() => {
                              const place = rowLocation(r);
                              if (locEditId === r.id) {
                                return (
                                  <div
                                    data-no-drag
                                    style={{ display: "flex", flexDirection: "column", gap: 4, marginTop: 6 }}
                                    onClick={(e) => e.stopPropagation()}
                                  >
                                    <input
                                      autoFocus
                                      value={locEditVal}
                                      placeholder="e.g. Ennore Port, Tamil Nadu"
                                      onChange={(e) => setLocEditVal(e.target.value)}
                                      onKeyDown={(e) => {
                                        if (e.key === "Enter") saveInlineLocation(r);
                                        if (e.key === "Escape") setLocEditId("");
                                      }}
                                      style={{ width: "100%", boxSizing: "border-box", height: 26, borderRadius: 7, border: "1px solid #D0D5DD", padding: "0 6px", fontWeight: 700, fontSize: 12, outline: "none" }}
                                    />
                                    <div style={{ display: "flex", gap: 4 }}>
                                      <button
                                        type="button"
                                        onClick={() => saveInlineLocation(r)}
                                        disabled={locSaving}
                                        title="Save the location"
                                        style={{ height: 26, padding: "0 8px", borderRadius: 7, border: "none", background: "#12B76A", color: "#fff", fontWeight: 900, cursor: "pointer", fontSize: 12 }}
                                      >
                                        {locSaving ? "…" : "✓ Save"}
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => setLocEditId("")}
                                        title="Cancel"
                                        style={{ height: 26, padding: "0 8px", borderRadius: 7, border: "1px solid #D0D5DD", background: "#fff", color: "#475467", fontWeight: 900, cursor: "pointer", fontSize: 12 }}
                                      >
                                        ✕
                                      </button>
                                    </div>
                                  </div>
                                );
                              }
                              return (
                                <div
                                  data-no-drag
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setLocEditId(r.id);
                                    setLocEditVal(place);
                                  }}
                                  title={
                                    place
                                      ? "The place name this point shows in the report. Click to change it."
                                      : "No place name stored — the report works one out from the GPS. Click to set your own."
                                  }
                                  style={{
                                    marginTop: 6,
                                    cursor: "pointer",
                                    fontSize: 11.5,
                                    fontWeight: 700,
                                    color: place ? "#475467" : "#98A2B3",
                                    lineHeight: 1.35,
                                  }}
                                >
                                  📍 {place || "Set location"}{" "}
                                  <span style={{ fontSize: 11, opacity: 0.6 }}>✏️</span>
                                </div>
                              );
                            })()}
                          </td>

                          <td className="col-cat" style={styles.td}>
                            <div style={styles.catTitle}>{r.category || "Report"}</div>
                            {(() => {
                              const k = ownKm(r);
                              const bad = kmOrderIssues.has(r.id);
                              if (kmEditId === r.id) {
                                return (
                                  <div
                                    data-no-drag
                                    style={{ display: "flex", alignItems: "center", gap: 4, marginTop: 3 }}
                                    onClick={(e) => e.stopPropagation()}
                                  >
                                    <span style={{ fontSize: 12, fontWeight: 800, color: "#475467" }}>KM</span>
                                    <input
                                      autoFocus
                                      value={kmEditVal}
                                      inputMode="decimal"
                                      onChange={(e) => setKmEditVal(e.target.value)}
                                      onKeyDown={(e) => {
                                        if (e.key === "Enter") saveInlineKm(r);
                                        if (e.key === "Escape") setKmEditId("");
                                      }}
                                      style={{ width: 72, height: 28, borderRadius: 7, border: "1px solid #D0D5DD", padding: "0 7px", fontWeight: 800, outline: "none" }}
                                    />
                                    <button
                                      type="button"
                                      onClick={() => saveInlineKm(r)}
                                      disabled={kmSaving}
                                      title="Save KM"
                                      style={{ height: 28, padding: "0 8px", borderRadius: 7, border: "none", background: "#12B76A", color: "#fff", fontWeight: 900, cursor: "pointer" }}
                                    >
                                      {kmSaving ? "…" : "✓"}
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => setKmEditId("")}
                                      title="Cancel"
                                      style={{ height: 28, padding: "0 8px", borderRadius: 7, border: "1px solid #D0D5DD", background: "#fff", color: "#475467", fontWeight: 900, cursor: "pointer" }}
                                    >
                                      ✕
                                    </button>
                                  </div>
                                );
                              }
                              return (
                                <div
                                  data-no-drag
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setKmEditId(r.id);
                                    setKmEditVal(Number.isFinite(k) ? fmtKm(k) : "");
                                  }}
                                  title="KM for this point. A value with ~ is estimated from the GPS distance (same as the report); click to set the exact KM."
                                  style={{
                                    ...styles.subtle,
                                    color: bad ? "#B42318" : "#475467",
                                    fontWeight: bad ? 900 : 700,
                                    cursor: "pointer",
                                    display: "inline-flex",
                                    alignItems: "center",
                                    gap: 4,
                                  }}
                                >
                                  {bad ? "⚠ " : ""}KM:{" "}
                                  {Number.isFinite(k)
                                    ? fmtKm(k)
                                    : Number.isFinite(displayKm(r))
                                      ? `~${fmtKm(displayKm(r))}`
                                      : "—"}
                                  <span style={{ fontSize: 11, opacity: 0.6 }}>✏️</span>
                                </div>
                              );
                            })()}
                          </td>

                          <td className="col-desc" style={styles.td}>
                            <div style={styles.descCell}>
                              {desc ? desc : <span style={{ color: "#98A2B3", fontWeight: 800 }}>No description</span>}
                            </div>
                            <div
                              style={{
                                marginTop: 6,
                                fontSize: 12,
                                fontWeight: 700,
                                color: "#475467",
                                lineHeight: 1.4,
                                whiteSpace: "normal",
                                wordBreak: "break-word",
                              }}
                            >
                              <span style={{ fontWeight: 900, color: "#B54708" }}>Remarks / Action: </span>
                              {remarksForList(r)}
                            </div>
                          </td>

                          <td className="col-photos" style={styles.td}>
                            {!r.photos?.length ? (
                              <span style={{ color: "#98A2B3", fontWeight: 800 }}>—</span>
                            ) : (
                              <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
                                {r.photos.map((p) => {
                                  const included =
                                    p.include_in_export == null ||
                                    Number(p.include_in_export) !== 0;
                                  return (
                                    <div
                                      key={p.id}
                                      style={{
                                        position: "relative",
                                        width: 92,
                                        height: 92,
                                        borderRadius: 8,
                                        overflow: "hidden",
                                        border: included ? "2px solid #12B76A" : "2px solid #D0D5DD",
                                        opacity: photoToggling[p.id] ? 0.5 : included ? 1 : 0.55,
                                        flexShrink: 0,
                                      }}
                                      title={`${p.file_name || "Photo"} — ${included ? "in Word file" : "NOT in Word file"}. Click the image to view full size.`}
                                    >
                                      {p.url ? (
                                        isVideoUrl(p.url) ? (
                                          <div
                                            onClick={() =>
                                              setPhotoPreview({
                                                reportId: r.id,
                                                index: (r.photos || []).findIndex((x) => x.id === p.id),
                                              })
                                            }
                                            style={{
                                              position: "relative",
                                              width: "100%",
                                              height: "100%",
                                              cursor: "pointer",
                                            }}
                                            title="Video — click to play"
                                          >
                                            <video
                                              src={p.url}
                                              muted
                                              preload="metadata"
                                              style={{
                                                width: "100%",
                                                height: "100%",
                                                objectFit: "cover",
                                                display: "block",
                                                background: "#0B1220",
                                              }}
                                            />
                                            <span
                                              style={{
                                                position: "absolute",
                                                inset: 0,
                                                display: "flex",
                                                alignItems: "center",
                                                justifyContent: "center",
                                                fontSize: 20,
                                                color: "#fff",
                                                textShadow: "0 1px 4px rgba(0,0,0,0.8)",
                                                pointerEvents: "none",
                                              }}
                                            >
                                              ▶
                                            </span>
                                          </div>
                                        ) : (
                                          // eslint-disable-next-line @next/next/no-img-element
                                          <img
                                            src={photoThumbUrl(p.url, 400)}
                                            onError={(e) => showOriginalInstead(e, p.url)}
                                            loading="lazy"
                                            decoding="async"
                                            alt={p.file_name || "Report photo"}
                                            onClick={() =>
                                              setPhotoPreview({
                                                reportId: r.id,
                                                index: (r.photos || []).findIndex((x) => x.id === p.id),
                                              })
                                            }
                                            style={{
                                              width: "100%",
                                              height: "100%",
                                              objectFit: "cover",
                                              cursor: "pointer",
                                              display: "block",
                                              background: "#F2F4F7",
                                            }}
                                          />
                                        )
                                      ) : (
                                        <div style={{ width: "100%", height: "100%", background: "#F2F4F7" }} />
                                      )}
                                      {p.url && !isVideoUrl(p.url) && (
                                        <button
                                          type="button"
                                          onClick={(e) => {
                                            e.stopPropagation();
                                            setAnnotatePhoto({ url: p.url as string, reportId: r.id, photoId: p.id });
                                          }}
                                          title="Draw on this photo (arrows, lines, labels)"
                                          style={{
                                            position: "absolute",
                                            bottom: 2,
                                            right: 2,
                                            width: 22,
                                            height: 22,
                                            borderRadius: 6,
                                            border: "none",
                                            background: "rgba(109,40,217,0.94)",
                                            color: "#fff",
                                            fontSize: 12,
                                            lineHeight: 1,
                                            cursor: "pointer",
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "center",
                                            padding: 0,
                                          }}
                                        >
                                          ✏️
                                        </button>
                                      )}
                                      <input
                                        type="checkbox"
                                        checked={included}
                                        disabled={!!photoToggling[p.id]}
                                        onChange={() => togglePhotoInclude(r.id, p)}
                                        title={included ? "Untick to leave out of the Word file" : "Tick to include in the Word file"}
                                        style={{
                                          position: "absolute",
                                          top: 2,
                                          left: 2,
                                          width: 16,
                                          height: 16,
                                          cursor: "pointer",
                                          accentColor: "#12B76A",
                                          background: "#fff",
                                        }}
                                      />
                                    </div>
                                  );
                                })}
                              </div>
                            )}
                          </td>

                          <td className="col-vm" style={styles.td}>
                            <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                              <select
                                value={vmValue || ""}
                                disabled={!!vmSaving[r.id]}
                                onChange={(e) => onChangeVM(r.id, e.target.value)}
                                style={{
                                  ...pillSelect(vmValue || "", {
                                    height: 30,
                                    fontSize: 12,
                                    minWidth: 104,
                                    idleBg: "#F2F4F7",
                                    idleFg: "#475467",
                                  }),
                                  cursor: vmSaving[r.id] ? "not-allowed" : "pointer",
                                  opacity: vmSaving[r.id] ? 0.7 : 1,
                                }}
                                title="Update route difficulty"
                              >
                                <option value="">Not set</option>
                                <option value="green">Green</option>
                                <option value="yellow">Yellow</option>
                                <option value="red">Red</option>
                              </select>

                              {/* Summary-report risk: the Score column in the
                                  pinned Summary report uses this choice; blank
                                  = automatic from the colour above. */}
                              <select
                                value={riskValue}
                                disabled={!!riskSaving[r.id]}
                                onChange={(e) => onChangeSummaryRisk(r.id, e.target.value)}
                                style={{
                                  ...pillSelect(riskValue || "", {
                                    height: 30,
                                    fontSize: 12,
                                    minWidth: 104,
                                    idleBg: "#F9FAFB",
                                    idleFg: "#667085",
                                  }),
                                  cursor: riskSaving[r.id] ? "not-allowed" : "pointer",
                                  opacity: riskSaving[r.id] ? 0.7 : 1,
                                }}
                                title="Risk shown in the Summary report's Score column (blank = automatic from the colour)"
                              >
                                <option value="">Risk: auto</option>
                                <option value="low">Low risk</option>
                                <option value="medium">Medium risk</option>
                                <option value="high">High risk</option>
                              </select>
                            </div>
                          </td>

                          <td className="col-created" style={styles.td}>
                            <span style={{ ...styles.mutedWrap, fontSize: 12 }}>{created}</span>
                          </td>

                          <td className="col-act" style={{ ...styles.td, textAlign: "right" }}>
                            <div style={{ display: "inline-flex", gap: 5, justifyContent: "flex-end", flexWrap: "wrap" }}>
                              <button
                                type="button"
                                onClick={() => openEditReport(r)}
                                style={{
                                  padding: "5px 9px",
                                  borderRadius: 9,
                                  border: "1px solid #D0D5DD",
                                  background: "#111",
                                  color: "#fff",
                                  fontWeight: 900,
                                  fontSize: 11,
                                  height: 30,
                                  cursor: "pointer",
                                  whiteSpace: "nowrap",
                                }}
                                title="Edit category, description, remarks and difficulty"
                              >
                                Edit
                              </button>

                              <button
                                type="button"
                                onClick={() => openManualPoints(r.id)}
                                style={{
                                  padding: "5px 9px",
                                  borderRadius: 9,
                                  border: "1px solid #EAECF0",
                                  background: "#fff",
                                  color: "#344054",
                                  fontWeight: 900,
                                  fontSize: 11,
                                  height: 30,
                                  cursor: "pointer",
                                  whiteSpace: "nowrap",
                                }}
                                title="Add manual lat/long points"
                              >
                                Points
                              </button>

                              {reportHasDrawings(r) && (
                                <button
                                  type="button"
                                  onClick={() => extractDrawings(r.id)}
                                  disabled={!!extractingDrawings[r.id]}
                                  style={{
                                    padding: "5px 9px",
                                    borderRadius: 9,
                                    border: "1px solid #C6B6F0",
                                    background: "#F4F0FF",
                                    color: "#5B2AB3",
                                    fontWeight: 900,
                                    fontSize: 11,
                                    height: 30,
                                    cursor: extractingDrawings[r.id] ? "not-allowed" : "pointer",
                                    whiteSpace: "nowrap",
                                    opacity: extractingDrawings[r.id] ? 0.6 : 1,
                                  }}
                                  title="Move the drawing images out into a new separate report (right after this one)"
                                >
                                  {extractingDrawings[r.id] ? "Extracting…" : "Extract photos"}
                                </button>
                              )}

                              {(r.photos?.length || 0) >= 2 && (
                                <button
                                  type="button"
                                  onClick={() => splitPhotos(r.id)}
                                  disabled={!!splittingPhotos[r.id]}
                                  style={{
                                    padding: "5px 9px",
                                    borderRadius: 9,
                                    border: "1px solid #A6E7CE",
                                    background: "#ECFDF3",
                                    color: "#067647",
                                    fontWeight: 900,
                                    fontSize: 11,
                                    height: 30,
                                    cursor: splittingPhotos[r.id] ? "not-allowed" : "pointer",
                                    whiteSpace: "nowrap",
                                    opacity: splittingPhotos[r.id] ? 0.6 : 1,
                                  }}
                                  title="Split each photo into its own separate report (same category & description)"
                                >
                                  {splittingPhotos[r.id] ? "Splitting…" : "Split photos"}
                                </button>
                              )}

                              <Link href={`/reports/${r.id}`} style={styles.btnOpen} title="Open report">
                                Open
                              </Link>

                              <button
                                type="button"
                                onClick={() => deleteReport(r.id)}
                                disabled={!!deletingReport[r.id]}
                                style={{
                                  padding: "5px 9px",
                                  borderRadius: 9,
                                  border: "1px solid #FDA29B",
                                  background: "#FEF3F2",
                                  color: "#B42318",
                                  fontWeight: 900,
                                  fontSize: 11,
                                  height: 30,
                                  cursor: deletingReport[r.id] ? "not-allowed" : "pointer",
                                  whiteSpace: "nowrap",
                                  opacity: deletingReport[r.id] ? 0.6 : 1,
                                }}
                                title="Delete this entire report"
                              >
                                {deletingReport[r.id] ? "Deleting…" : "🗑 Delete"}
                              </button>
                            </div>
                          </td>
                        </tr>

                        {/* ✅ BUTTON BETWEEN ROWS (Insert after this row) */}
                        <tr>
                          <td colSpan={9} style={{ padding: 0, borderBottom: "1px solid #F2F4F7" }}>
                            <div style={{ padding: "8px 12px", display: "flex", justifyContent: "center" }}>
                              <button
                                type="button"
                                style={{
                                  padding: "8px 12px",
                                  borderRadius: 12,
                                  border: "1px dashed #D0D5DD",
                                  background: "#fff",
                                  cursor: "pointer",
                                  fontWeight: 900,
                                  fontSize: 12,
                                  color: "#344054",
                                }}
                                onClick={() => openInsertModal(r.id)}
                                title="Insert a new report after this row"
                              >
                                + Add report here (after #{i + 1})
                              </button>
                            </div>
                          </td>
                        </tr>
                      </React.Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <style jsx>{`
              table {
                width: 100%;
              }
              .col-desc,
              .col-created,
              .col-id,
              .col-vm {
                word-break: break-word;
              }
              .col-idx {
                width: 66px;
              }
              .col-sel {
                width: 56px;
              }
              .col-cat {
                width: 150px;
              }
              .col-desc {
                width: 240px;
              }
              .col-photos {
                width: 210px;
              }
              .col-created {
                width: 96px;
              }
              .col-id {
                width: 132px;
              }
              .col-vm {
                width: 124px;
              }
              .col-act {
                width: 300px;
              }
              @media (max-width: 1200px) {
                .col-desc {
                  display: none;
                }
              }
              @media (max-width: 992px) {
                .col-id {
                  display: none;
                }
              }
              @media (max-width: 820px) {
                .col-created {
                  display: none;
                }
              }
              @media (max-width: 640px) {
                .col-idx {
                  display: none;
                }
                .col-sel {
                  width: 64px;
                }
                .col-cat {
                  width: 150px;
                }
                .col-vm {
                  width: auto;
                }
                .col-act {
                  width: 160px;
                }
              }
            `}</style>
          </div>
        )}
      </div>
    </div>
  );
}

/** ✅ Small modal to create a new report exactly at a position */
function InsertReportModal({
  afterIndex,
  onClose,
  onCreate,
}: {
  afterIndex: number;
  onClose: () => void;
  onCreate: (payload: { category: string; description: string; remarksAction: string; difficulty: VehicleMovement; files: File[]; pointsText?: string; latlong?: string }) => void | Promise<void>;
}) {
  const [category, setCategory] = useState("");
  const [customCategory, setCustomCategory] = useState("");
  const [description, setDescription] = useState("");
  const [remarksAction, setRemarksAction] = useState("");
  const [latlong, setLatlong] = useState("");
  const [pointsText, setPointsText] = useState("");
  const [difficulty, setDifficulty] = useState<VehicleMovement>("");
  const [files, setFiles] = useState<File[]>([]);
  const fileRef = useRef<HTMLInputElement | null>(null);
  const [saving, setSaving] = useState(false);
  // Same in-app spell check the Edit form has, so a NEW point can be checked too.
  const spell = useSpellCheck(description, setDescription, remarksAction, setRemarksAction);

  // How much room this point's wording leaves for its photo, measured as it
  // is typed. The report prints composeObservation(description, category) -
  // the category sentence takes room on the page too, so it is measured.
  const fitCategory =
    category === "__custom__" ? customCategory.trim() || "Report" : category.trim() || "Report";
  const textFit = useTextFit({
    observation: composeObservation(description, fitCategory),
    remarks: remarksAction,
    location: "",
  });

  // The boxes stop accepting text at the limit rather than letting the photo
  // be pushed off the page. Nothing already written is ever shortened, and
  // deleting always works - see capCellText in lib/pointTextFit.ts.
  const obsCap = useFieldCap("observation");
  const remCap = useFieldCap("remarks");
  // The category sentence the report prints above the wording takes room in
  // the same cell, so it is held back from what may be typed.
  const obsOverhead = Math.max(0, textFit.observation.chars - description.length);

  const addFiles = (list: FileList | null) => {
    if (!list?.length) return;
    const next = Array.from(list);
    const existingKeys = new Set(files.map((f) => `${f.name}__${f.size}`));
    const filtered = next.filter((f) => !existingKeys.has(`${f.name}__${f.size}`));
    setFiles((p) => [...p, ...filtered]);
  };

  const submit = async () => {
    setSaving(true);
    try {
      const finalCategory =
        category === "__custom__"
          ? (customCategory.trim() || "Report")
          : (category.trim() || "Report");

      await onCreate({
      category: finalCategory,
      description: description.trim(),
      remarksAction: remarksAction.trim(),
      difficulty,
      files,
      latlong: latlong.trim(),
      pointsText: pointsText.trim(),
    });
    } finally {
      setSaving(false);
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div
        style={{ ...styles.modalCard, width: "min(620px, 96vw)" }}
        onMouseDown={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Insert report"
      >
        <div style={styles.modalTitle}>
          {afterIndex > 0 ? `Add Report (insert after #${afterIndex})` : "Add the first point"}
        </div>
        <div style={styles.modalHint}>
          This will create a new report and place it immediately after the selected row.
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Category</div>

          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <select
              value={category}
              onChange={(e) => {
                const v = e.target.value;
                setCategory(v);
                if (v !== "__custom__") setCustomCategory("");
                // Auto-fill the standard observation text for this category
                // (only if description is empty or still a default template).
                if (v && v !== "__custom__") {
                  setDescription((prev) => descriptionForCategory(prev, v));
                }
              }}
              style={{
                height: 44,
                borderRadius: 14,
                border: "1px solid #D0D5DD",
                padding: "0 14px",
                fontWeight: 900,
                outline: "none",
                background: "#fff",
              }}
            >
              <option value="">Select category…</option>
              {CATEGORY_OPTIONS.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
              <option value="__custom__">+ Custom…</option>
            </select>

            <input
              value={customCategory}
              onChange={(e) => setCustomCategory(e.target.value)}
              disabled={category !== "__custom__"}
              placeholder="Type custom category"
              style={{
                height: 44,
                borderRadius: 14,
                border: "1px solid #D0D5DD",
                padding: "0 14px",
                fontWeight: 900,
                outline: "none",
                background: "#fff",
                opacity: category === "__custom__" ? 1 : 0.6,
              }}
            />
          </div>
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Location (lat, long)</div>
          <div style={styles.modalHint}>
            The new report&apos;s own position — shown on the map and used in exports. Put both in one box:{" "}
            <b>22.52518, 88.30578</b>. Leave blank to copy the row above.
          </div>
          <input
            value={latlong}
            onChange={(e) => setLatlong(e.target.value)}
            placeholder="22.52518, 88.30578"
            style={{
              height: 44,
              borderRadius: 14,
              border: "1px solid #D0D5DD",
              padding: "0 14px",
              fontWeight: 800,
              outline: "none",
              background: "#fff",
            }}
          />
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Description</div>
          <textarea
            value={description}
            onChange={(e) => setDescription(obsCap.apply(description, e.target.value, obsOverhead))}
            placeholder="Optional description..."
            spellCheck
            lang="en"
            style={{
              width: "100%",
              minHeight: 90,
              borderRadius: 14,
              border: "1px solid #D0D5DD",
              padding: "12px 12px",
              fontSize: 14,
              fontWeight: 700,
              outline: "none",
              resize: "vertical",
            }}
          />
          <TextFitMeter fit={textFit} field="observation" typedChars={description.length} blocked={obsCap.blocked} />
          <SpellCheckButton spell={spell} />
          <SpellCheckFindings spell={spell} field="description" />
        </div>


        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Remarks / Action</div>
          <textarea
            value={remarksAction}
            onChange={(e) => setRemarksAction(remCap.apply(remarksAction, e.target.value))}
            placeholder="Type remarks / action"
            spellCheck
            lang="en"
            style={{
              width: "100%",
              minHeight: 90,
              borderRadius: 14,
              border: "1px solid #D0D5DD",
              padding: "12px 14px",
              fontSize: 14,
              fontWeight: 700,
              outline: "none",
              resize: "vertical",
            }}
          />
          <TextFitMeter fit={textFit} field="remarks" typedChars={remarksAction.length} blocked={remCap.blocked} />
          <SpellCheckFindings spell={spell} field="remarks" />
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Route difficulty</div>
          <select
            value={difficulty || ""}
            onChange={(e) => setDifficulty(vmDisplayToDb(e.target.value))}
            style={{
              ...pillSelect(difficulty || "", {
                height: 36,
                fontSize: 13,
                minWidth: 126,
                idleBg: "#fff",
                idleFg: "#344054",
                border: "1px solid #D0D5DD",
              }),
            }}
            title="Set difficulty for new report"
          >
            <option value="">Not set</option>
            <option value="green">Green</option>
            <option value="yellow">Yellow</option>
            <option value="red">Red</option>
          </select>
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Photos (optional)</div>

          <input
            ref={fileRef}
            type="file"
            accept="image/*,video/*,.pdf,application/pdf"
            multiple
            style={{ display: "none" }}
            onChange={(e) => {
              addFiles(e.target.files);
              if (fileRef.current) fileRef.current.value = "";
            }}
          />

          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <button type="button" style={styles.btnPrimary} onClick={() => fileRef.current?.click()} disabled={saving}>
              Choose photos
            </button>
            <button type="button" style={styles.btnGhost} onClick={() => setFiles([])} disabled={!files.length || saving}>
              Clear
            </button>
          </div>

          {files.length ? (
            <div style={{ fontSize: 12, fontWeight: 800, color: "#667085" }}>
              Selected: {files.length} file(s)
            </div>
          ) : (
            <div style={{ fontSize: 12, fontWeight: 800, color: "#98A2B3" }}>No photos selected.</div>
          )}
        </div>


        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Points (optional)</div>
          <div style={styles.modalHint}>
            Paste <b>lat,lon</b> (one per line). Example:{" "}
            <span style={{ fontFamily: "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace" }}>
              12.9716,77.5946
            </span>
          </div>

          <textarea
            value={pointsText}
            onChange={(e) => setPointsText(e.target.value)}
            placeholder="lat,lon (one per line)"
            style={{
              width: "100%",
              minHeight: 120,
              borderRadius: 14,
              border: "1px solid #D0D5DD",
              padding: "12px 12px",
              fontSize: 14,
              fontWeight: 700,
              outline: "none",
              resize: "vertical",
            }}
          />
        </div>

        <div style={styles.modalActions}>
          <button style={styles.btnGhost} onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <button style={styles.btnPrimary} onClick={submit} disabled={saving}>
            {saving ? "Adding..." : "Add Report"}
          </button>
        </div>

        <div style={styles.modalNote}>
          Note: This requires <b>reports.sort_order</b> column (integer/number). Existing reports should be backfilled with
          10,20,30... for stable insertion.
        </div>
      </div>
    </div>
  );
}

/** ✅ Modal to create a new project from the currently selected reports */
function CreateProjectFromSelectedModal({
  count,
  listedCount,
  baseName,
  saving,
  onSelectAll,
  onClose,
  onCreate,
}: {
  count: number;
  listedCount: number;
  baseName: string;
  saving: boolean;
  onSelectAll: () => void;
  onClose: () => void;
  onCreate: (opts: {
    name: string;
    includePhotos: boolean;
    includeGaSetup: boolean;
  }) => Promise<{ projectId: string; name: string; reportsCopied: number }>;
}) {
  const [name, setName] = useState(`${baseName} (subset ${count})`);
  const [nameDirty, setNameDirty] = useState(false);
  const [includePhotos, setIncludePhotos] = useState(true);
  const [includeGaSetup, setIncludeGaSetup] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [done, setDone] = useState<{ projectId: string; name: string; reportsCopied: number } | null>(
    null
  );

  // Keep the suggested name in sync with the live selection count until the
  // user edits it manually.
  useEffect(() => {
    if (!nameDirty) setName(`${baseName} (subset ${count})`);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [count, baseName]);

  const submit = async () => {
    setError(null);
    if (!count) {
      setError("Select at least one report (use the checkboxes, or Select all below).");
      return;
    }
    try {
      const result = await onCreate({ name, includePhotos, includeGaSetup });
      setDone(result);
    } catch (e: any) {
      setError(e?.message || String(e));
    }
  };

  // ----- Success view -----
  if (done) {
    return (
      <div style={styles.modalOverlay}>
        <div
          style={{ ...styles.modalCard, width: "min(520px, 96vw)" }}
          onMouseDown={(e) => e.stopPropagation()}
          role="dialog"
          aria-modal="true"
          aria-label="Project created"
        >
          <div style={{ fontSize: 40, textAlign: "center", marginBottom: 6 }}>✅</div>
          <div style={{ ...styles.modalTitle, textAlign: "center" }}>Project created</div>
          <div style={{ ...styles.modalHint, textAlign: "center" }}>
            <b>{done.name}</b> was created with <b>{done.reportsCopied}</b> report
            {done.reportsCopied === 1 ? "" : "s"}.
          </div>

          <div style={styles.modalActions}>
            <button style={styles.btnGhost} onClick={onClose}>
              Stay here
            </button>
            <button
              style={styles.btnPrimary}
              onClick={() => {
                window.location.href = `/projects/${done.projectId}`;
              }}
            >
              Open new project
            </button>
          </div>
        </div>
      </div>
    );
  }

  // ----- Form view -----
  return (
    <div style={styles.modalOverlay}>
      <div
        style={{ ...styles.modalCard, width: "min(560px, 96vw)" }}
        onMouseDown={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Create project from selected reports"
      >
        <div style={styles.modalTitle}>New Project from Selected</div>
        <div style={styles.modalHint}>
          Creates a brand-new project containing copies of the selected reports. The
          current project is left unchanged.
        </div>

        {/* Selection summary + quick select helpers */}
        <div
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "space-between",
            gap: 10,
            flexWrap: "wrap",
            padding: "10px 12px",
            borderRadius: 12,
            border: "1px solid #EAECF0",
            background: count ? "#F0FDF4" : "#FFF7ED",
            marginTop: 8,
          }}
        >
          <div style={{ fontWeight: 900, color: count ? "#067647" : "#9A3412" }}>
            {count
              ? `${count} report${count === 1 ? "" : "s"} selected`
              : "No reports selected yet"}
          </div>
          <button
            style={{ ...styles.btnGhost, height: 34 }}
            onClick={onSelectAll}
            disabled={!listedCount || saving}
            title="Select every report currently listed"
          >
            Select all listed ({listedCount})
          </button>
        </div>

        <div style={{ display: "grid", gap: 8, marginTop: 12 }}>
          <div style={styles.routeLabel}>New project name</div>
          <input
            style={styles.input}
            value={name}
            onChange={(e) => {
              setName(e.target.value);
              setNameDirty(true);
            }}
            placeholder="Example: TSPL Bridges only"
            autoFocus
          />
        </div>

        <div style={{ display: "grid", gap: 10, marginTop: 12 }}>
          <label style={{ display: "flex", gap: 10, alignItems: "center", cursor: "pointer" }}>
            <input
              type="checkbox"
              checked={includePhotos}
              onChange={(e) => setIncludePhotos(e.target.checked)}
              style={{ width: 18, height: 18, cursor: "pointer" }}
            />
            <span style={{ fontWeight: 800, color: "#344054" }}>Copy report photos</span>
          </label>

          <label style={{ display: "flex", gap: 10, alignItems: "center", cursor: "pointer" }}>
            <input
              type="checkbox"
              checked={includeGaSetup}
              onChange={(e) => setIncludeGaSetup(e.target.checked)}
              style={{ width: 18, height: 18, cursor: "pointer" }}
            />
            <span style={{ fontWeight: 800, color: "#344054" }}>
              Copy GA drawing &amp; route setup
            </span>
          </label>
        </div>

        {error ? (
          <div
            style={{
              marginTop: 12,
              padding: "10px 12px",
              borderRadius: 12,
              border: "1px solid #FECDCA",
              background: "#FEF3F2",
              color: "#B42318",
              fontWeight: 800,
              fontSize: 13,
            }}
          >
            {error}
          </div>
        ) : null}

        <div style={styles.modalActions}>
          <button style={styles.btnGhost} onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <button
            style={{ ...styles.btnPrimary, opacity: saving || !count ? 0.7 : 1 }}
            onClick={submit}
            disabled={saving || !count}
          >
            {saving ? "Creating..." : `Create project${count ? ` (${count})` : ""}`}
          </button>
        </div>
      </div>
    </div>
  );
}

type ReportPhotoRow = {
  id: string;
  url?: string | null;
  file_name?: string | null;
  include_in_export?: number | boolean | null;
  // Untouched original image kept when a photo is drawn on / cropped.
  original_url?: string | null;
  anno_base_url?: string | null;
  sort_order?: number | null;
};

/**
 * ✅ Reorder the survey points (reports) of a project.
 *
 * Works on the FULL list in ascending order, independent of whatever search /
 * filter / sort the table currently shows, so the saved order is always the
 * true project order. Each row can be nudged up/down, or sent to any position
 * by typing the target number — so "move the 10th point to the top" is one step.
 */
type ReorderRow = { id: string; point_key?: string | null; category?: string | null; description?: string | null };

function ReorderReportsModal({
  projectId,
  onClose,
  onSaved,
}: {
  projectId: string;
  onClose: () => void;
  onSaved: () => void | Promise<void>;
}) {
  const [rows, setRows] = useState<ReorderRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [dirty, setDirty] = useState(false);
  const [dragIndex, setDragIndex] = useState<number | null>(null);

  // Live element refs so a drag can tell which row the finger/mouse is over,
  // and the scroll box so a drag near the edge of a long list auto-scrolls.
  const rowRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const listRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    let alive = true;
    (async () => {
      setLoading(true);
      try {
        const data = await apiRequestJson(
          `/api/projects/${encodeURIComponent(projectId)}/reports?sort=asc`,
          { method: "GET" }
        );
        const list = ((data?.reports || data || []) as ReportRow[]).map((r) => ({
          id: r.id,
          point_key: (r as any).point_key ?? null,
          category: r.category ?? null,
          description: r.description ?? null,
        }));
        if (alive) setRows(list);
      } catch (e: any) {
        toast(e?.message || "Could not load the points.");
      } finally {
        if (alive) setLoading(false);
      }
    })();
    return () => {
      alive = false;
    };
  }, [projectId]);

  const moveTo = (from: number, to: number) => {
    setRows((prev) => {
      const n = prev.length;
      const dest = Math.max(0, Math.min(n - 1, to));
      if (from === dest || from < 0 || from >= n) return prev;
      const next = prev.slice();
      const [item] = next.splice(from, 1);
      next.splice(dest, 0, item);
      return next;
    });
    setDirty(true);
  };

  // ---- Drag and drop (pointer events: one code path for mouse AND touch) ----
  const startDrag = (e: React.PointerEvent, index: number) => {
    e.preventDefault();
    try {
      (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
    } catch {
      /* capture is best-effort */
    }
    setDragIndex(index);
  };

  const onDragMove = (e: React.PointerEvent) => {
    if (dragIndex == null) return;
    e.preventDefault();
    const y = e.clientY;

    // Auto-scroll when the pointer is near the top/bottom of the scroll box so
    // a point can be dragged across a long list.
    const lc = listRef.current;
    if (lc) {
      const lr = lc.getBoundingClientRect();
      if (y < lr.top + 44) lc.scrollTop -= 16;
      else if (y > lr.bottom - 44) lc.scrollTop += 16;
    }

    // Which row is the pointer over now?
    let target = dragIndex;
    for (let k = 0; k < rows.length; k++) {
      const el = rowRefs.current[rows[k].id];
      if (!el) continue;
      const rect = el.getBoundingClientRect();
      if (y < rect.top) {
        target = k;
        break;
      }
      target = k; // pointer is at or below this row so far
      if (y <= rect.bottom) break;
    }
    if (target !== dragIndex) {
      moveTo(dragIndex, target);
      setDragIndex(target);
    }
  };

  const endDrag = (e: React.PointerEvent) => {
    try {
      (e.currentTarget as HTMLElement).releasePointerCapture(e.pointerId);
    } catch {
      /* ignore */
    }
    setDragIndex(null);
  };

  const save = async () => {
    if (!rows.length) return;
    setSaving(true);
    try {
      await apiRequestJson(`/api/projects/${encodeURIComponent(projectId)}/reports`, {
        method: "PATCH",
        body: JSON.stringify({ order: rows.map((r) => r.id) }),
      });
      await onSaved();
    } catch (e: any) {
      toast(e?.message || "Could not save the new order.");
    } finally {
      setSaving(false);
    }
  };

  const label = (r: ReorderRow) => {
    const parts = [r.point_key ? String(r.point_key) : "", r.category || "Report"].filter(Boolean);
    const head = parts.join(" · ");
    const desc = displayDescription((r.description || "").trim());
    return desc ? `${head} — ${desc}` : head;
  };

  return (
    <div style={styles.modalOverlay}>
      <div
        style={{ ...styles.modalCard, width: "min(640px, 96vw)", maxHeight: "90vh", display: "flex", flexDirection: "column" }}
        onMouseDown={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Reorder survey points"
      >
        <div style={styles.modalTitle}>Reorder survey points</div>
        <div style={styles.modalHint}>
          <b>Drag</b> a point by the <b>⠿</b> handle to move it anywhere — drop it where you want it.
          You can also use the <b>▲ ▼</b> buttons for small moves.
        </div>

        {loading ? (
          <div style={{ padding: 16, fontWeight: 800, color: "#667085" }}>Loading points…</div>
        ) : !rows.length ? (
          <div style={{ padding: 16, fontWeight: 800, color: "#667085" }}>No points to reorder.</div>
        ) : (
          <div ref={listRef} style={{ overflowY: "auto", marginTop: 8, border: "1px solid #EAECF0", borderRadius: 12 }}>
            {rows.map((r, i) => {
              const dragging = dragIndex === i;
              return (
                <div
                  key={r.id}
                  ref={(el) => {
                    rowRefs.current[r.id] = el;
                  }}
                  style={{
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                    padding: "8px 10px",
                    borderBottom: i === rows.length - 1 ? "none" : "1px solid #F2F4F7",
                    background: dragging ? "#EFF8FF" : i % 2 ? "#FCFCFD" : "#fff",
                    boxShadow: dragging ? "0 8px 20px rgba(16,24,40,0.18)" : "none",
                    position: "relative",
                    zIndex: dragging ? 2 : 1,
                    userSelect: "none",
                  }}
                >
                  {/* Drag handle — the only part that grabs the pointer, so the
                      list still scrolls normally everywhere else on touch. */}
                  <div
                    onPointerDown={(e) => startDrag(e, i)}
                    onPointerMove={onDragMove}
                    onPointerUp={endDrag}
                    onPointerCancel={endDrag}
                    title="Drag to move this point"
                    style={{
                      flexShrink: 0,
                      width: 40,
                      height: 40,
                      display: "flex",
                      alignItems: "center",
                      justifyContent: "center",
                      borderRadius: 8,
                      border: "1px solid #EAECF0",
                      background: dragging ? "#D1E9FF" : "#F9FAFB",
                      color: "#475467",
                      fontSize: 20,
                      fontWeight: 900,
                      cursor: dragging ? "grabbing" : "grab",
                      touchAction: "none", // stop the page from scrolling while dragging on touch
                      lineHeight: 1,
                    }}
                  >
                    ⠿
                  </div>

                  <div
                    style={{
                      flexShrink: 0,
                      minWidth: 34,
                      height: 34,
                      padding: "0 8px",
                      display: "flex",
                      alignItems: "center",
                      justifyContent: "center",
                      borderRadius: 999,
                      background: "#F2F4F7",
                      fontWeight: 900,
                      color: "#344054",
                      fontSize: 13,
                    }}
                  >
                    {i + 1}
                  </div>

                  <div style={{ flex: 1, minWidth: 0, fontWeight: 800, color: "#101828", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                    {label(r)}
                  </div>
                  <button
                    type="button"
                    title="Move up"
                    disabled={i === 0}
                    onClick={() => moveTo(i, i - 1)}
                    style={{ width: 34, height: 34, flexShrink: 0, borderRadius: 8, border: "1px solid #D0D5DD", background: "#fff", cursor: i === 0 ? "not-allowed" : "pointer", opacity: i === 0 ? 0.4 : 1, fontWeight: 900 }}
                  >
                    ▲
                  </button>
                  <button
                    type="button"
                    title="Move down"
                    disabled={i === rows.length - 1}
                    onClick={() => moveTo(i, i + 1)}
                    style={{ width: 34, height: 34, flexShrink: 0, borderRadius: 8, border: "1px solid #D0D5DD", background: "#fff", cursor: i === rows.length - 1 ? "not-allowed" : "pointer", opacity: i === rows.length - 1 ? 0.4 : 1, fontWeight: 900 }}
                  >
                    ▼
                  </button>
                </div>
              );
            })}
          </div>
        )}

        <div style={{ ...styles.modalActions, marginTop: 12 }}>
          <button style={styles.btnGhost} onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <button
            style={{ ...styles.btnPrimary, opacity: saving || !dirty || !rows.length ? 0.6 : 1 }}
            onClick={save}
            disabled={saving || !dirty || !rows.length}
            title={dirty ? "Save the new order" : "Move a point first"}
          >
            {saving ? "Saving…" : "Save order"}
          </button>
        </div>
      </div>
    </div>
  );
}

/** ✅ Modal to edit an existing report's core fields */
function EditReportModal({
  report,
  projectId,
  prevKm,
  nextKm,
  onClose,
  onSave,
}: {
  report: ReportRow;
  projectId: string;
  prevKm: number | null;
  nextKm: number | null;
  onClose: () => void;
  onSave: (payload: {
    category: string;
    description: string;
    remarksAction: string;
    difficulty: VehicleMovement;
    latitude: number | null;
    longitude: number | null;
    km: number | null;
    hideCategoryIcon: boolean;
  }) => void | Promise<void>;
}) {
  const initialCategory = (report.category || "").trim();
  const isKnownCategory = (CATEGORY_OPTIONS as readonly string[]).includes(initialCategory);

  const [category, setCategory] = useState(
    initialCategory ? (isKnownCategory ? initialCategory : "__custom__") : ""
  );
  const [customCategory, setCustomCategory] = useState(
    isKnownCategory ? "" : initialCategory
  );
  const [description, setDescription] = useState(report.description || "");
  const [remarksAction, setRemarksAction] = useState(report.remarks_action || "");
  // Off by default: nearly every point wants its category drawing.
  const [hideCategoryIcon, setHideCategoryIcon] = useState(
    Number(report.hide_category_icon ?? 0) === 1
  );
  const [difficulty, setDifficulty] = useState<VehicleMovement>(normalizeVM(report.difficulty));
  const [saving, setSaving] = useState(false);

  // ---- In-app spell check (offline, server-side dictionary) ----
  // The same hook the Add form and the Route map's Edit box use, so a
  // correction behaves the same wherever a point is written.
  const spell = useSpellCheck(description, setDescription, remarksAction, setRemarksAction);

  // The live length meter under each box - see components/TextFitMeter.tsx.
  // The LOCATION cell shares the row, so a long place name is counted in.
  const fitCategory =
    category === "__custom__" ? customCategory.trim() || "Report" : category.trim() || "Report";
  const textFit = useTextFit({
    observation: composeObservation(description, fitCategory),
    remarks: remarksAction,
    location: rowLocation(report),
  });

  // The boxes stop accepting text at the limit rather than letting the photo
  // be pushed off the page. Nothing already written is ever shortened, and
  // deleting always works - see capCellText in lib/pointTextFit.ts.
  const obsCap = useFieldCap("observation");
  const remCap = useFieldCap("remarks");
  // The category sentence the report prints above the wording takes room in
  // the same cell, so it is held back from what may be typed.
  const obsOverhead = Math.max(0, textFit.observation.chars - description.length);

  // NE Coordinates (editable). Prefer latitude/longitude, fall back to loc_*.
  const initLat =
    (report as { latitude?: number | null }).latitude ??
    (report as { loc_lat?: number | null }).loc_lat;
  const initLon =
    (report as { longitude?: number | null }).longitude ??
    (report as { loc_lon?: number | null }).loc_lon;
  const [latStr, setLatStr] = useState(initLat != null ? String(initLat) : "");
  const [lonStr, setLonStr] = useState(initLon != null ? String(initLon) : "");

  // KM (chainage) — editable. Prefer `kms`, fall back to `km`.
  const initKm = ownKm(report);
  const [kmStr, setKmStr] = useState(Number.isFinite(initKm) ? String(initKm) : "");

  // ---- Photo management (view existing, remove, add) ----
  const [photos, setPhotos] = useState<ReportPhotoRow[]>([]);
  const [photosLoading, setPhotosLoading] = useState(true);
  const [removingId, setRemovingId] = useState<string>("");
  const [uploadingPhotos, setUploadingPhotos] = useState(false);
  const photoInputRef = useRef<HTMLInputElement | null>(null);

  const loadPhotos = async () => {
    setPhotosLoading(true);
    try {
      const res = await fetch(`/api/reports/${encodeURIComponent(report.id)}/photos`, {
        method: "GET",
        credentials: "include",
        headers: authHeaders(),
      });
      const data = await parseJsonSafe(res);
      if (!res.ok) throw new Error(data?.error || "Failed to load photos");
      setPhotos(((data?.photos || []) as ReportPhotoRow[]) || []);
    } catch (e: any) {
      console.error("[edit report photos load]", e);
    } finally {
      setPhotosLoading(false);
    }
  };

  useEffect(() => {
    loadPhotos();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [report.id]);

  const removePhoto = async (photoId: string) => {
    if (!(await confirmDialog("Remove this photo from the report?", { confirmText: "Remove", danger: true })))
      return;
    try {
      setRemovingId(photoId);
      const res = await fetch(
        `/api/reports/${encodeURIComponent(report.id)}/photos?photoId=${encodeURIComponent(photoId)}`,
        { method: "DELETE", credentials: "include", headers: authHeaders() }
      );
      const data = await parseJsonSafe(res);
      if (!res.ok) throw new Error(data?.error || "Failed to remove photo");
      setPhotos((prev) => prev.filter((p) => p.id !== photoId));
    } catch (e: any) {
      toast(e?.message || String(e));
    } finally {
      setRemovingId("");
    }
  };

  // Move a photo earlier/later within the report and save the new order, so it
  // sticks in the app and the Word export. Only the still images are reordered
  // (videos keep to the end), mirroring the Report Photos modal.
  const [reorderingPhoto, setReorderingPhoto] = useState(false);
  const movePhoto = async (photoId: string, dir: -1 | 1) => {
    if (reorderingPhoto) return;
    const visible = photos.filter((x) => !isVideoUrl(x.url));
    const idx = visible.findIndex((x) => x.id === photoId);
    if (idx === -1) return;
    const j = idx + dir;
    if (j < 0 || j >= visible.length) return;
    const newVisible = visible.slice();
    [newVisible[idx], newVisible[j]] = [newVisible[j], newVisible[idx]];
    const videos = photos.filter((x) => isVideoUrl(x.url));
    setPhotos([...newVisible, ...videos]); // optimistic
    setReorderingPhoto(true);
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(report.id)}/photos`, {
        method: "PATCH",
        body: JSON.stringify({ order: newVisible.map((x) => x.id) }),
      });
    } catch (e: any) {
      toast(e?.message || "Could not reorder photos");
      await loadPhotos(); // revert to server order
    } finally {
      setReorderingPhoto(false);
    }
  };

  // Rotate / straighten a photo (90° left or right). Re-encodes via canvas and
  // replaces the photo in place, so the straightened version flows to the grid
  // and the Word export.
  const [rotatingId, setRotatingId] = useState<string>("");
  const rotatePhoto = async (p: ReportPhotoRow, dir: 1 | -1) => {
    if (!p.url || isVideoUrl(p.url) || rotatingId) return;
    setRotatingId(p.id);
    let revoke = () => {};
    try {
      const safe = await loadCanvasSafeImage(p.url as string);
      revoke = safe.revoke;
      const img = new Image();
      await new Promise<void>((res, rej) => {
        img.onload = () => res();
        img.onerror = () => rej(new Error("Could not load the photo to rotate."));
        img.src = safe.src;
      });
      const w = img.naturalWidth || 1;
      const h = img.naturalHeight || 1;
      const canvas = document.createElement("canvas");
      canvas.width = h; // 90° swaps dimensions
      canvas.height = w;
      const ctx = canvas.getContext("2d");
      if (!ctx) throw new Error("Canvas not available.");
      ctx.translate(canvas.width / 2, canvas.height / 2);
      ctx.rotate(((dir * 90) * Math.PI) / 180);
      ctx.drawImage(img, -w / 2, -h / 2);
      const blob: Blob | null = await new Promise((res) => canvas.toBlob((b) => res(b), "image/jpeg", 0.92));
      if (!blob) throw new Error("Couldn't rotate — the photo host blocked canvas export.");
      await replacePhotoImage({
        reportId: report.id,
        photoId: p.id,
        blob,
        fileName: `rotated_${Date.now()}.jpg`,
        width: canvas.width,
        height: canvas.height,
      });
      await loadPhotos();
    } catch (e: any) {
      toast(e?.message || "Could not rotate the photo");
    } finally {
      revoke();
      setRotatingId("");
    }
  };

  // Drag-and-drop reorder of the photos (grab the ⠿ grip and drop onto another
  // photo). Pointer events so it works on desktop AND touch.
  const photoCellRefs = useRef<Record<string, HTMLDivElement | null>>({});
  const dragPhotoRef = useRef<string | null>(null);
  const [dragPhotoId, setDragPhotoId] = useState<string | null>(null);
  const startPhotoDrag = (e: React.PointerEvent, id: string) => {
    e.preventDefault();
    dragPhotoRef.current = id;
    setDragPhotoId(id);
    try { (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId); } catch {}
  };
  const onPhotoDragMove = (e: React.PointerEvent) => {
    const id = dragPhotoRef.current;
    if (!id) return;
    const vis = photos.filter((p) => !isVideoUrl(p.url));
    let overId: string | null = null;
    for (const p of vis) {
      const el = photoCellRefs.current[p.id];
      if (!el) continue;
      const r = el.getBoundingClientRect();
      if (e.clientX >= r.left && e.clientX <= r.right && e.clientY >= r.top && e.clientY <= r.bottom) {
        overId = p.id;
        break;
      }
    }
    if (overId && overId !== id) {
      setPhotos((prev) => {
        const v = prev.filter((p) => !isVideoUrl(p.url));
        const vids = prev.filter((p) => isVideoUrl(p.url));
        const from = v.findIndex((p) => p.id === id);
        const to = v.findIndex((p) => p.id === overId);
        if (from < 0 || to < 0 || from === to) return prev;
        const next = v.slice();
        const [it] = next.splice(from, 1);
        next.splice(to, 0, it);
        return [...next, ...vids];
      });
    }
  };
  const endPhotoDrag = async (e: React.PointerEvent) => {
    const id = dragPhotoRef.current;
    dragPhotoRef.current = null;
    setDragPhotoId(null);
    try { (e.currentTarget as HTMLElement).releasePointerCapture(e.pointerId); } catch {}
    if (!id) return;
    const vis = photos.filter((p) => !isVideoUrl(p.url));
    setReorderingPhoto(true);
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(report.id)}/photos`, {
        method: "PATCH",
        body: JSON.stringify({ order: vis.map((p) => p.id) }),
      });
    } catch (err: any) {
      toast(err?.message || "Could not reorder photos");
      await loadPhotos();
    } finally {
      setReorderingPhoto(false);
    }
  };

  const addPhotos = async (list: FileList | null) => {
    const files = Array.from(list || []);
    if (!files.length) return;
    try {
      setUploadingPhotos(true);
      await uploadReportPhotos(projectId, report.id, files);
      await loadPhotos();
    } catch (e: any) {
      toast(e?.message || String(e));
    } finally {
      setUploadingPhotos(false);
      if (photoInputRef.current) photoInputRef.current.value = "";
    }
  };

  const submit = async () => {
    setSaving(true);
    try {
      const finalCategory =
        category === "__custom__"
          ? customCategory.trim() || "Report"
          : category.trim() || "Report";

      const latTrim = latStr.trim();
      const lonTrim = lonStr.trim();
      const latNum = latTrim === "" ? null : Number(latTrim);
      const lonNum = lonTrim === "" ? null : Number(lonTrim);

      const kmTrim = kmStr.trim();
      const kmNum = kmTrim === "" ? null : Number(kmTrim);
      const finalKm = kmTrim !== "" && Number.isFinite(kmNum) ? kmNum : null;

      // Chainage sanity check: a point's KM should sit BETWEEN the previous and
      // next point's KM. Warn (but allow) if it doesn't, so a genuine fix isn't
      // blocked but an accidental "0 km" restart gets caught.
      if (finalKm != null) {
        const problems: string[] = [];
        if (prevKm != null && finalKm <= prevKm)
          problems.push(`the previous point is ${prevKm} km (this KM should be greater)`);
        if (nextKm != null && finalKm >= nextKm)
          problems.push(`the next point is ${nextKm} km (this KM should be smaller)`);
        if (problems.length) {
          const ok = window.confirm(
            `KM ${finalKm} looks out of order: ${problems.join("; ")}.\n\nSave this KM anyway?`
          );
          if (!ok) {
            setSaving(false);
            return;
          }
        }
      }

      await onSave({
        category: finalCategory,
        description: description.trim(),
        remarksAction: remarksAction.trim(),
        difficulty,
        latitude: latTrim !== "" && Number.isFinite(latNum) ? latNum : null,
        longitude: lonTrim !== "" && Number.isFinite(lonNum) ? lonNum : null,
        km: finalKm,
        hideCategoryIcon,
      });
    } finally {
      setSaving(false);
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div
        style={{ ...styles.modalCard, width: "min(620px, 96vw)" }}
        onMouseDown={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Edit report"
      >
        <div style={styles.modalTitle}>Edit Report</div>
        <div style={styles.modalHint}>
          Update this report&apos;s category, description, remarks/action and route difficulty.
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Category</div>

          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <select
              value={category}
              onChange={(e) => {
                const v = e.target.value;
                setCategory(v);
                if (v !== "__custom__") setCustomCategory("");
                // Auto-fill the standard observation text for this category
                // (only if description is empty or still a default template).
                if (v && v !== "__custom__") {
                  setDescription((prev) => descriptionForCategory(prev, v));
                }
              }}
              style={{
                height: 44,
                borderRadius: 14,
                border: "1px solid #D0D5DD",
                padding: "0 14px",
                fontWeight: 900,
                outline: "none",
                background: "#fff",
              }}
            >
              <option value="">Select category…</option>
              {CATEGORY_OPTIONS.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
              <option value="__custom__">+ Custom…</option>
            </select>

            <input
              value={customCategory}
              onChange={(e) => setCustomCategory(e.target.value)}
              disabled={category !== "__custom__"}
              placeholder="Type custom category"
              style={{
                height: 44,
                borderRadius: 14,
                border: "1px solid #D0D5DD",
                padding: "0 14px",
                fontWeight: 900,
                outline: "none",
                background: "#fff",
                opacity: category === "__custom__" ? 1 : 0.6,
              }}
            />
          </div>

          {/* Some points are better off without the category drawing - the
              symbol says nothing useful there, or it is the wrong picture
              for what was actually seen. This hides it for THIS point only;
              the category itself is kept, so the grid, the summary tables
              and the sorting are all unaffected. */}
          <label
            style={{
              display: "flex",
              alignItems: "center",
              gap: 8,
              cursor: "pointer",
              fontSize: 13,
              fontWeight: 800,
              color: "#475467",
            }}
          >
            <input
              type="checkbox"
              checked={hideCategoryIcon}
              onChange={(e) => setHideCategoryIcon(e.target.checked)}
              style={{ width: 16, height: 16, cursor: "pointer" }}
            />
            Do not print the category symbol for this point
          </label>
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>NE Coordinates (latitude, longitude)</div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <input
              value={latStr}
              onChange={(e) => setLatStr(e.target.value)}
              inputMode="decimal"
              placeholder="N — latitude (e.g. 21.204813)"
              style={{ height: 44, borderRadius: 14, border: "1px solid #D0D5DD", padding: "0 14px", fontWeight: 900, outline: "none", background: "#fff" }}
            />
            <input
              value={lonStr}
              onChange={(e) => setLonStr(e.target.value)}
              inputMode="decimal"
              placeholder="E — longitude (e.g. 81.860966)"
              style={{ height: 44, borderRadius: 14, border: "1px solid #D0D5DD", padding: "0 14px", fontWeight: 900, outline: "none", background: "#fff" }}
            />
          </div>
          <div style={{ fontSize: 12, fontWeight: 700, color: "#667085" }}>
            {(() => {
              const la = latStr.trim() === "" ? null : Number(latStr);
              const lo = lonStr.trim() === "" ? null : Number(lonStr);
              const laOk = la != null && Number.isFinite(la);
              const loOk = lo != null && Number.isFinite(lo);
              if (!laOk && !loOk) return "Shown everywhere as: N …, E …";
              return `Shown everywhere as: ${formatNePair(laOk ? la : null, loOk ? lo : null)}`;
            })()}
          </div>
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>KM (chainage)</div>
          <input
            value={kmStr}
            onChange={(e) => setKmStr(e.target.value)}
            inputMode="decimal"
            placeholder="e.g. 12.50  — leave blank to auto-calculate"
            style={{ height: 44, borderRadius: 14, border: "1px solid #D0D5DD", padding: "0 14px", fontWeight: 900, outline: "none", background: "#fff" }}
          />
          <div style={{ fontSize: 12, fontWeight: 700, color: "#667085" }}>
            {prevKm != null ? `Previous point: ${prevKm} km. ` : ""}
            {nextKm != null ? `Next point: ${nextKm} km. ` : ""}
            This point&apos;s KM should be greater than the previous and less than the next.
          </div>
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Description</div>
          <textarea
            value={description}
            onChange={(e) => setDescription(obsCap.apply(description, e.target.value, obsOverhead))}
            placeholder="Optional description..."
            spellCheck
            lang="en"
            style={{
              width: "100%",
              minHeight: 90,
              borderRadius: 14,
              border: "1px solid #D0D5DD",
              padding: "12px 12px",
              fontSize: 14,
              fontWeight: 700,
              outline: "none",
              resize: "vertical",
            }}
          />
          <TextFitMeter fit={textFit} field="observation" typedChars={description.length} blocked={obsCap.blocked} />
          <SpellCheckButton spell={spell} />
          <SpellCheckFindings spell={spell} field="description" />
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Remarks / Action</div>
          <textarea
            value={remarksAction}
            onChange={(e) => setRemarksAction(remCap.apply(remarksAction, e.target.value))}
            placeholder="Type remarks / action"
            spellCheck
            lang="en"
            style={{
              width: "100%",
              minHeight: 90,
              borderRadius: 14,
              border: "1px solid #D0D5DD",
              padding: "12px 14px",
              fontSize: 14,
              fontWeight: 700,
              outline: "none",
              resize: "vertical",
            }}
          />
          <TextFitMeter fit={textFit} field="remarks" typedChars={remarksAction.length} blocked={remCap.blocked} />
          <SpellCheckFindings spell={spell} field="remarks" />
        </div>

        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Route difficulty</div>
          <select
            value={difficulty || ""}
            onChange={(e) => setDifficulty(vmDisplayToDb(e.target.value))}
            style={{
              ...pillSelect(difficulty || "", {
                height: 36,
                fontSize: 13,
                minWidth: 126,
                idleBg: "#fff",
                idleFg: "#344054",
                border: "1px solid #D0D5DD",
              }),
            }}
            title="Set route difficulty"
          >
            <option value="">Not set</option>
            <option value="green">Green</option>
            <option value="yellow">Yellow</option>
            <option value="red">Red</option>
          </select>
        </div>


        {/* ---- Photos ---- */}
        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Photos</div>
          {photos.filter((x) => !isVideoUrl(x.url)).length > 1 && (
            <div style={{ fontSize: 12, fontWeight: 700, color: "#667085" }}>
              Use <b>◀ ▶</b> on a photo to change its order (the number shows its position).
            </div>
          )}

          <input
            ref={photoInputRef}
            type="file"
            accept="image/*,video/*,.pdf,application/pdf"
            multiple
            style={{ display: "none" }}
            onChange={(e) => addPhotos(e.target.files)}
          />

          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <button
              type="button"
              style={styles.btnPrimary}
              onClick={() => photoInputRef.current?.click()}
              disabled={uploadingPhotos}
            >
              {uploadingPhotos ? "Uploading..." : "Add photos"}
            </button>
            <button
              type="button"
              style={styles.btnGhost}
              onClick={loadPhotos}
              disabled={photosLoading || uploadingPhotos}
            >
              Refresh
            </button>
          </div>

          {photosLoading ? (
            <div style={{ fontSize: 12, fontWeight: 800, color: "#98A2B3" }}>Loading photos...</div>
          ) : photos.length === 0 ? (
            <div style={{ fontSize: 12, fontWeight: 800, color: "#98A2B3" }}>No photos yet.</div>
          ) : (
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fill, minmax(120px, 1fr))",
                gap: 10,
              }}
            >
              {photos.map((p) => {
                const stills = photos.filter((x) => !isVideoUrl(x.url));
                const isStill = !isVideoUrl(p.url);
                const vIdx = isStill ? stills.findIndex((x) => x.id === p.id) : -1;
                const canReorder = isStill && stills.length > 1;
                const beingDragged = dragPhotoId === p.id;
                return (
                <div
                  key={p.id}
                  ref={(el) => {
                    photoCellRefs.current[p.id] = el;
                  }}
                  style={{
                    position: "relative",
                    borderRadius: 12,
                    border: beingDragged ? "2px solid #6D28D9" : "1px solid #EAECF0",
                    overflow: "hidden",
                    background: "#F9FAFB",
                    opacity: beingDragged ? 0.6 : 1,
                  }}
                >
                  {canReorder && (
                    <div
                      onPointerDown={(e) => startPhotoDrag(e, p.id)}
                      onPointerMove={onPhotoDragMove}
                      onPointerUp={endPhotoDrag}
                      onPointerCancel={endPhotoDrag}
                      title="Drag to reorder this photo"
                      style={{
                        position: "absolute",
                        top: 4,
                        left: 4,
                        zIndex: 3,
                        width: 24,
                        height: 24,
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "center",
                        borderRadius: 6,
                        background: "rgba(16,24,40,0.72)",
                        color: "#fff",
                        fontWeight: 900,
                        fontSize: 13,
                        cursor: "grab",
                        touchAction: "none",
                      }}
                    >
                      ⠿
                    </div>
                  )}
                  {p.url ? (
                    isVideoUrl(p.url) ? (
                      <a
                        href={p.url}
                        target="_blank"
                        rel="noreferrer"
                        style={{ position: "relative", display: "block" }}
                      >
                        <video
                          src={p.url}
                          muted
                          preload="metadata"
                          style={{ width: "100%", height: 90, objectFit: "cover", display: "block", background: "#0B1220" }}
                        />
                        <span
                          style={{
                            position: "absolute",
                            inset: 0,
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "center",
                            fontSize: 22,
                            color: "#fff",
                            textShadow: "0 1px 4px rgba(0,0,0,0.8)",
                            pointerEvents: "none",
                          }}
                        >
                          ▶
                        </span>
                      </a>
                    ) : (
                      <a href={p.url} target="_blank" rel="noreferrer">
                        <img
                          src={photoThumbUrl(p.url, 300)}
                          onError={(e) => showOriginalInstead(e, p.url)}
                          loading="lazy"
                          decoding="async"
                          alt={p.file_name || ""}
                          style={{ width: "100%", height: 90, objectFit: "cover", display: "block" }}
                        />
                      </a>
                    )
                  ) : (
                    <div
                      style={{
                        height: 90,
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "center",
                        fontSize: 11,
                        color: "#98A2B3",
                        padding: 6,
                        textAlign: "center",
                      }}
                    >
                      {p.file_name || "file"}
                    </div>
                  )}
                  <button
                    type="button"
                    onClick={() => removePhoto(p.id)}
                    disabled={removingId === p.id}
                    title="Remove photo"
                    style={{
                      position: "absolute",
                      top: 4,
                      right: 4,
                      width: 26,
                      height: 26,
                      borderRadius: 8,
                      border: "none",
                      background: "rgba(180,35,24,0.92)",
                      color: "#fff",
                      fontWeight: 900,
                      fontSize: 14,
                      cursor: "pointer",
                      lineHeight: 1,
                      opacity: removingId === p.id ? 0.6 : 1,
                    }}
                  >
                    {removingId === p.id ? "…" : "✕"}
                  </button>

                  {isStill && (
                    <div
                      style={{
                        position: "absolute",
                        left: 0,
                        right: 0,
                        bottom: 0,
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "center",
                        gap: 8,
                        padding: "3px 0",
                        background: "rgba(16,24,40,0.60)",
                      }}
                    >
                      <button
                        type="button"
                        onClick={() => rotatePhoto(p, -1)}
                        disabled={rotatingId === p.id}
                        title="Rotate left (straighten)"
                        style={{ border: "none", background: "transparent", color: "#fff", fontSize: 15, fontWeight: 900, cursor: "pointer", opacity: rotatingId === p.id ? 0.4 : 1, lineHeight: 1 }}
                      >
                        ↺
                      </button>
                      {canReorder && (
                        <>
                          <button
                            type="button"
                            onClick={() => movePhoto(p.id, -1)}
                            disabled={vIdx === 0 || reorderingPhoto}
                            title="Move this photo earlier"
                            style={{ border: "none", background: "transparent", color: "#fff", fontSize: 15, fontWeight: 900, cursor: vIdx === 0 ? "not-allowed" : "pointer", opacity: vIdx === 0 ? 0.4 : 1, lineHeight: 1 }}
                          >
                            ◀
                          </button>
                          <span style={{ color: "#fff", fontSize: 11, fontWeight: 900 }}>#{vIdx + 1}</span>
                          <button
                            type="button"
                            onClick={() => movePhoto(p.id, 1)}
                            disabled={vIdx === stills.length - 1 || reorderingPhoto}
                            title="Move this photo later"
                            style={{ border: "none", background: "transparent", color: "#fff", fontSize: 15, fontWeight: 900, cursor: vIdx === stills.length - 1 ? "not-allowed" : "pointer", opacity: vIdx === stills.length - 1 ? 0.4 : 1, lineHeight: 1 }}
                          >
                            ▶
                          </button>
                        </>
                      )}
                      <button
                        type="button"
                        onClick={() => rotatePhoto(p, 1)}
                        disabled={rotatingId === p.id}
                        title="Rotate right (straighten)"
                        style={{ border: "none", background: "transparent", color: "#fff", fontSize: 15, fontWeight: 900, cursor: "pointer", opacity: rotatingId === p.id ? 0.4 : 1, lineHeight: 1 }}
                      >
                        ↻
                      </button>
                    </div>
                  )}
                </div>
                );
              })}
            </div>
          )}
        </div>

        <div style={styles.modalActions}>
          <button style={styles.btnGhost} onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <button style={styles.btnPrimary} onClick={submit} disabled={saving}>
            {saving ? "Saving..." : "Save changes"}
          </button>
        </div>
      </div>
    </div>
  );
}

/** ✅ Modal to upload photos for one report (from list page) */
function PhotoUploadModal({
  reportId,
  onClose,
  onUploaded,
}: {
  reportId: string;
  onClose: () => void;
  onUploaded: () => void | Promise<void>;
}) {
  const params = useParams();
  const projectId = useMemo(() => {
    const id = (params as any)?.id;
    return Array.isArray(id) ? id[0] : id;
  }, [(params as any)?.id]);

  const [files, setFiles] = useState<File[]>([]);
  const [saving, setSaving] = useState(false);

  // Existing photos of this report, with per-photo "include in Word" ticks.
  const [existing, setExisting] = useState<ReportPhotoRow[]>([]);
  const [loadingExisting, setLoadingExisting] = useState(true);
  const [togglingId, setTogglingId] = useState<string | null>(null);

  const isIncluded = (p: ReportPhotoRow) =>
    p.include_in_export == null || Number(p.include_in_export) !== 0;

  const loadExisting = async () => {
    setLoadingExisting(true);
    try {
      const data = await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}/photos`);
      setExisting(Array.isArray(data?.photos) ? data.photos : []);
    } catch {
      setExisting([]);
    } finally {
      setLoadingExisting(false);
    }
  };

  useEffect(() => {
    loadExisting();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [reportId]);

  const toggleInclude = async (p: ReportPhotoRow) => {
    const next = !isIncluded(p);
    setTogglingId(p.id);
    setExisting((prev) =>
      prev.map((x) => (x.id === p.id ? { ...x, include_in_export: next ? 1 : 0 } : x))
    );
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}/photos`, {
        method: "PATCH",
        body: JSON.stringify({ photoId: p.id, include: next }),
      });
    } catch (e: any) {
      // Revert the optimistic tick on failure.
      setExisting((prev) =>
        prev.map((x) => (x.id === p.id ? { ...x, include_in_export: next ? 0 : 1 } : x))
      );
      toast(e?.message || "Failed to save photo selection");
    } finally {
      setTogglingId(null);
    }
  };

  // Move a photo earlier/later in the report. Reorders the visible (non-video)
  // photos and saves the new order, so it sticks in the app and the Word export.
  const [reordering, setReordering] = useState(false);
  const movePhoto = async (idx: number, dir: -1 | 1) => {
    if (reordering) return;
    const visible = existing.filter((x) => !isVideoUrl(x.url));
    const j = idx + dir;
    if (j < 0 || j >= visible.length) return;
    const newVisible = visible.slice();
    [newVisible[idx], newVisible[j]] = [newVisible[j], newVisible[idx]];
    const videos = existing.filter((x) => isVideoUrl(x.url));
    setExisting([...newVisible, ...videos]); // optimistic
    setReordering(true);
    try {
      await apiRequestJson(`/api/reports/${encodeURIComponent(reportId)}/photos`, {
        method: "PATCH",
        body: JSON.stringify({ order: newVisible.map((x) => x.id) }),
      });
    } catch (e: any) {
      toast(e?.message || "Could not reorder photos");
      await loadExisting(); // revert to server order
    } finally {
      setReordering(false);
    }
  };

  const inputRef = useRef<HTMLInputElement | null>(null);

  const addFiles = (list: FileList | null) => {
    if (!list?.length) return;
    const next = Array.from(list);
    const existingKeys = new Set(files.map((f) => `${f.name}__${f.size}`));
    const filtered = next.filter((f) => !existingKeys.has(`${f.name}__${f.size}`));
    setFiles((p) => [...p, ...filtered]);
  };

  const removeAt = (idx: number) => setFiles((p) => p.filter((_, i) => i !== idx));

  const upload = async () => {
    if (!projectId) return;
    if (!files.length) {
      toast("Please choose at least 1 photo.");
      return;
    }

    setSaving(true);
    try {
      await uploadReportPhotos(projectId, reportId, files);
      await onUploaded();
    } catch (e: any) {
      toast(e?.message || String(e));
    } finally {
      setSaving(false);
    }
  };

  // ---- Photo downloads (single + bulk zip). Photos live in a login-gated
  // bucket, so the bytes are fetched through the auth'd /api/image-proxy.
  const [downloadingId, setDownloadingId] = useState<string | null>(null);
  const [downloadingAll, setDownloadingAll] = useState(false);

  const photoFileName = (p: ReportPhotoRow, idx: number) => {
    let name = String(p.file_name || "").trim();
    if (!name && p.url) {
      try {
        name = decodeURIComponent(new URL(p.url).pathname.split("/").pop() || "");
      } catch {
        name = "";
      }
    }
    if (!name) name = `photo_${idx}`;
    if (!/\.[a-z0-9]{2,5}$/i.test(name)) name += ".jpg";
    return name;
  };

  const downloadablePhotos = () => existing.filter((p) => p.url && !isVideoUrl(p.url));

  const downloadOnePhoto = async (p: ReportPhotoRow, idx: number) => {
    if (!p.url) return;
    setDownloadingId(p.id);
    try {
      const blob = await fetchPhotoBlob(p.url);
      downloadBlob(blob, photoFileName(p, idx));
    } catch (e: any) {
      toast(e?.message || "Photo download failed");
    } finally {
      setDownloadingId(null);
    }
  };

  const downloadAllPhotos = async () => {
    const list = downloadablePhotos();
    if (!list.length) {
      toast("No photos to download.");
      return;
    }
    setDownloadingAll(true);
    try {
      const zip = new PizZip();
      let added = 0;
      let failed = 0;
      for (let i = 0; i < list.length; i += 1) {
        const p = list[i];
        try {
          const blob = await fetchPhotoBlob(p.url!);
          const buf = await blob.arrayBuffer();
          zip.file(`${String(i + 1).padStart(3, "0")}_${photoFileName(p, i + 1)}`, buf);
          added += 1;
        } catch {
          failed += 1;
        }
      }
      if (!added) {
        toast("Could not download any photos.");
        return;
      }
      const content = zip.generate({ type: "blob", compression: "DEFLATE" } as any) as unknown as Blob;
      downloadBlob(content, `report-${reportId}-photos.zip`);
      if (failed) toast(`Downloaded ${added} photo(s); ${failed} could not be fetched.`);
    } catch (e: any) {
      toast(e?.message || "Bulk download failed");
    } finally {
      setDownloadingAll(false);
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div
        style={{ ...styles.modalCard, width: "min(760px, 96vw)" }}
        onMouseDown={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Upload photos"
      >
        <div style={styles.modalTitle}>Report Photos</div>
        <div style={styles.modalHint}>
          Tick the photos you want in the Word file — unticked photos stay saved but are left out of the
          export. Use <b>◀ ▶</b> to change a photo&apos;s order (the number shows its position).
        </div>

        {!loadingExisting && downloadablePhotos().length > 0 && (
          <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 4 }}>
            <button
              type="button"
              style={{ ...styles.btnGhost, opacity: downloadingAll ? 0.6 : 1 }}
              onClick={downloadAllPhotos}
              disabled={downloadingAll}
              title="Download all photos of this report as a ZIP"
            >
              {downloadingAll
                ? "Preparing ZIP…"
                : `⬇ Download all (${downloadablePhotos().length})`}
            </button>
          </div>
        )}

        {loadingExisting ? (
          <div style={{ padding: 12, fontWeight: 800, color: "#667085" }}>Loading photos...</div>
        ) : !existing.length ? (
          <div
            style={{
              padding: 12,
              borderRadius: 14,
              border: "1px dashed #D0D5DD",
              background: "#F9FAFB",
              fontWeight: 800,
              color: "#667085",
            }}
          >
            No photos uploaded for this report yet.
          </div>
        ) : (
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fill, minmax(160px, 1fr))",
              gap: 10,
            }}
          >
            {existing.filter((p) => !isVideoUrl(p.url)).map((p, idx) => {
              const included = isIncluded(p);
              return (
                <label
                  key={p.id}
                  title={p.file_name || undefined}
                  style={{
                    border: included ? "2px solid #12B76A" : "2px solid #EAECF0",
                    background: included ? "#F6FEF9" : "#fff",
                    borderRadius: 12,
                    padding: 6,
                    cursor: "pointer",
                    opacity: togglingId === p.id ? 0.6 : 1,
                    display: "grid",
                    gap: 6,
                  }}
                >
                  {p.url ? (
                    // eslint-disable-next-line @next/next/no-img-element
                    <img
                      src={photoThumbUrl(p.url, 300)}
                      onError={(e) => showOriginalInstead(e, p.url)}
                      loading="lazy"
                      decoding="async"
                      alt={p.file_name || "Report photo"}
                      style={{
                        width: "100%",
                        height: 110,
                        objectFit: "cover",
                        borderRadius: 8,
                        background: "#F2F4F7",
                      }}
                      onError={(e) => {
                        (e.currentTarget as HTMLImageElement).style.opacity = "0.25";
                      }}
                    />
                  ) : (
                    <div style={{ width: "100%", height: 110, borderRadius: 8, background: "#F2F4F7" }} />
                  )}
                  {existing.filter((x) => !isVideoUrl(x.url)).length > 1 && (
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 6 }}>
                      <button
                        type="button"
                        onClick={(e) => { e.preventDefault(); e.stopPropagation(); movePhoto(idx, -1); }}
                        disabled={idx === 0 || reordering}
                        title="Move this photo earlier"
                        style={{ border: "1px solid #D0D5DD", background: "#fff", borderRadius: 8, padding: "1px 10px", fontSize: 14, fontWeight: 900, cursor: idx === 0 ? "not-allowed" : "pointer", color: "#344054", opacity: idx === 0 ? 0.4 : 1 }}
                      >
                        ◀
                      </button>
                      <span style={{ fontSize: 11, fontWeight: 900, color: "#475467" }}>#{idx + 1}</span>
                      <button
                        type="button"
                        onClick={(e) => { e.preventDefault(); e.stopPropagation(); movePhoto(idx, 1); }}
                        disabled={reordering || idx === existing.filter((x) => !isVideoUrl(x.url)).length - 1}
                        title="Move this photo later"
                        style={{ border: "1px solid #D0D5DD", background: "#fff", borderRadius: 8, padding: "1px 10px", fontSize: 14, fontWeight: 900, cursor: "pointer", color: "#344054", opacity: idx === existing.filter((x) => !isVideoUrl(x.url)).length - 1 ? 0.4 : 1 }}
                      >
                        ▶
                      </button>
                    </div>
                  )}
                  <div style={{ display: "flex", alignItems: "center", gap: 6, minWidth: 0 }}>
                    <input
                      type="checkbox"
                      checked={included}
                      onChange={() => toggleInclude(p)}
                      disabled={togglingId === p.id}
                      style={{ width: 16, height: 16, cursor: "pointer", flexShrink: 0 }}
                    />
                    <span
                      style={{
                        fontSize: 11,
                        fontWeight: 800,
                        color: included ? "#027A48" : "#667085",
                        whiteSpace: "nowrap",
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                      }}
                    >
                      {included ? "In Word file" : "Not in Word"}
                    </span>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.preventDefault();
                        e.stopPropagation();
                        downloadOnePhoto(p, idx + 1);
                      }}
                      disabled={downloadingId === p.id}
                      title="Download this photo"
                      style={{
                        marginLeft: "auto",
                        flexShrink: 0,
                        border: "1px solid #D0D5DD",
                        background: "#fff",
                        borderRadius: 8,
                        padding: "2px 8px",
                        fontSize: 12,
                        fontWeight: 900,
                        cursor: "pointer",
                        color: "#344054",
                        opacity: downloadingId === p.id ? 0.5 : 1,
                      }}
                    >
                      {downloadingId === p.id ? "…" : "⬇"}
                    </button>
                  </div>
                </label>
              );
            })}
          </div>
        )}

        <div style={{ fontWeight: 950, color: "#101828", fontSize: 13, marginTop: 6 }}>Add more photos</div>
        <div style={styles.modalHint}>
          Upload photos for this report. (Bucket: <b>{REPORT_PHOTO_BUCKET}</b>, Table: <b>{REPORT_IMAGE_TABLE}</b>)
        </div>

        <input
          ref={inputRef}
          type="file"
          accept="image/*"
          multiple
          style={{ display: "none" }}
          onChange={(e) => {
            addFiles(e.target.files);
            if (inputRef.current) inputRef.current.value = "";
          }}
        />

        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <button type="button" style={styles.btnPrimary} onClick={() => inputRef.current?.click()} disabled={saving}>
            Choose photos
          </button>
          <button type="button" style={styles.btnGhost} onClick={() => setFiles([])} disabled={!files.length || saving}>
            Clear
          </button>
        </div>

        {!files.length ? (
          <div
            style={{
              padding: 14,
              borderRadius: 14,
              border: "1px dashed #D0D5DD",
              background: "#F9FAFB",
              fontWeight: 800,
              color: "#667085",
              marginTop: 6,
            }}
          >
            No photos selected.
          </div>
        ) : (
          <div style={{ display: "grid", gap: 10, marginTop: 6 }}>
            {files.map((f, idx) => (
              <div
                key={`${f.name}-${idx}`}
                style={{
                  border: "1px solid #EAECF0",
                  borderRadius: 14,
                  padding: 10,
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "space-between",
                  gap: 10,
                }}
              >
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 950, color: "#101828", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
                    {f.name}
                  </div>
                  <div style={{ fontSize: 12, fontWeight: 800, color: "#667085" }}>{(f.size / 1024).toFixed(1)} KB</div>
                </div>
                <button
                  type="button"
                  onClick={() => removeAt(idx)}
                  style={{
                    padding: "8px 10px",
                    borderRadius: 12,
                    border: "1px solid #FECDD6",
                    background: "#FFF1F3",
                    color: "#B42318",
                    fontWeight: 900,
                    cursor: "pointer",
                  }}
                  disabled={saving}
                >
                  Remove
                </button>
              </div>
            ))}
          </div>
        )}

        <div style={styles.modalActions}>
          <button style={styles.btnGhost} onClick={onClose} disabled={saving}>
            Close
          </button>
          <button style={styles.btnPrimary} onClick={upload} disabled={saving}>
            {saving ? "Uploading..." : "Upload"}
          </button>
        </div>
      </div>
    </div>
  );
}


/** ✅ Modal that collects Objective + Map + GA images + Locations + Conclusion and saves to dbClient */
function RouteSetupModal({
  projectId,
  reason,
  existingPageId,
  onClose,
  onSaved,
}: {
  projectId: string;
  reason: string;
  existingPageId?: string | null;
  onClose: () => void;
  onSaved: () => void;
}) {
  const [saving, setSaving] = useState(false);
  const [err, setErr] = useState<string | null>(null);

  // Step-by-step wizard, in the SAME order as the reference report so the user
  // uploads each part in sequence:
  // 0 Route(From→To) · 1 Objective & Map · 2 Diagrams · 3 Summary of
  // Observations · 4 Hindrance Solutions · 5 Stage Summary · 6 Conclusion ·
  // 7 Review
  const [step, setStep] = useState(0);
  // The old step 1 ("Route — From → To" stop chain) was removed on 2026-11-26:
  // the Conclusion now takes From/To straight from the Route Summary step, so
  // the same names were being typed twice.
  const WIZARD_STEPS = [
    "Objective & Map",
    "Diagrams",
    "Route Summary",
    "Hindrance",
    "Stage Summary",
    "Conclusion",
    "Review",
  ];

  // Objective keeps the fixed standard sentence as a starting point.
  const [objective, setObjective] = useState(STANDARD_OBJECTIVE_DEFAULT);

  // ----- #4 Summary of Observations (editable) -----
  const [soFrom, setSoFrom] = useState("");
  const [soTo, setSoTo] = useState("");
  const [soDistance, setSoDistance] = useState("");
  const [soKeyLocations, setSoKeyLocations] = useState("");
  const [soFlowChartFile, setSoFlowChartFile] = useState<File | null>(null);
  const [soFlowChartUrl, setSoFlowChartUrl] = useState("");
  // Distinguishes "the user removed the chart" from "the form has no chart
  // in it yet". Only the first may blank a chart that is already saved.
  const [soFlowChartCleared, setSoFlowChartCleared] = useState(false);
  // The Route Summary section as free text. The four fields above still
  // feed the automatic version (and the Conclusion's From/To); this is what
  // the report actually prints once the user has touched it.
  const [soBodyHtml, setSoBodyHtml] = useState("");
  const [soBodyTouched, setSoBodyTouched] = useState(false);
  const soBodyRef = useRef<HTMLDivElement | null>(null);

  // Same toolbar mechanism as the Conclusion box — see runConclusionCmd for
  // why the command must not write back to React state mid-edit.
  const runSoBodyCmd = (cmd: string, value?: string, useCss?: boolean) => {
    const el = soBodyRef.current;
    if (!el) return;
    el.focus();
    try {
      document.execCommand("styleWithCSS", false, useCss ? "true" : "false");
    } catch {
      /* tags are the default anyway */
    }
    try {
      document.execCommand(cmd, false, value);
    } catch {
      /* a refused command is a no-op */
    }
    if (useCss) {
      try {
        document.execCommand("styleWithCSS", false, "false");
      } catch {
        /* ignore */
      }
    }
    if (!soBodyTouched) setSoBodyTouched(true);
  };

  // The automatic wording for the current four values.
  const autoRouteSummaryHtml = () =>
    buildStandardRouteSummaryHtml({
      from: soFrom,
      to: soTo,
      distance: soDistance,
      keyLocations: soKeyLocations,
    });

  // ----- #5 Hindrance Solutions (editable table + considerations) -----
  const [hindranceRows, setHindranceRows] = useState<{ hindrance: string; solution: string }[]>(
    () => STANDARD_HINDRANCE_ROWS.map((r) => ({ ...r }))
  );
  const [considerations, setConsiderations] = useState<string[]>(() => [
    ...STANDARD_HINDRANCE_CONSIDERATIONS,
  ]);

  // ----- #6 Stage Summary image (optional, replaces the auto table) -----
  const [stageImageFile, setStageImageFile] = useState<File | null>(null);
  const [stageImageUrl, setStageImageUrl] = useState("");
  // Pressing "Remove image" is the ONLY thing that deletes a saved image.
  // Without this flag, reopening the wizard and pressing Save wiped it: the
  // form had no URL yet (the section GET had not answered) and wrote null
  // over the stored one, so the picture vanished from the report.
  const [stageImageCleared, setStageImageCleared] = useState(false);

  // Shared field styles + row handlers for the new wizard steps.
  const wzInput = {
    height: 44,
    borderRadius: 12,
    border: "1px solid #D0D5DD",
    padding: "0 12px",
    fontWeight: 700,
    outline: "none",
    background: "#fff",
    width: "100%",
  } as const;
  const wzArea = {
    minHeight: 70,
    borderRadius: 12,
    border: "1px solid #D0D5DD",
    padding: "10px 12px",
    fontWeight: 600,
    outline: "none",
    background: "#fff",
    width: "100%",
    fontFamily: "inherit",
  } as const;
  const wzFieldLabel = {
    display: "grid",
    gap: 6,
    fontWeight: 900,
    fontSize: 12,
    color: "#344054",
  } as const;
  const setHinRow = (i: number, field: "hindrance" | "solution", val: string) =>
    setHindranceRows((p) => p.map((r, idx) => (idx === i ? { ...r, [field]: val } : r)));
  const addHinRow = () => setHindranceRows((p) => [...p, { hindrance: "", solution: "" }]);
  const rmHinRow = (i: number) => setHindranceRows((p) => p.filter((_, idx) => idx !== i));
  const setConsid = (i: number, val: string) =>
    setConsiderations((p) => p.map((s, idx) => (idx === i ? val : s)));
  const addConsid = () => setConsiderations((p) => [...p, ""]);
  const rmConsid = (i: number) => setConsiderations((p) => p.filter((_, idx) => idx !== i));

  const [loadingExisting, setLoadingExisting] = useState(false);
  const [existingMapUrl, setExistingMapUrl] = useState<string>("");

  // ✅ Conclusion HTML — starts from the standard From→To wording, but the user
  // can edit it freely. Once edited (or loaded from a saved report), it stops
  // auto-regenerating from From→To so the user's changes are never clobbered.
  const [conclusionHtml, setConclusionHtml] = useState<string>(() =>
    buildStandardConclusionHtml("", "")
  );
  // The editable box is uncontrolled (contentEditable) so typing never loses the
  // caret; we read its innerHTML from this ref when saving.
  const conclusionRef = useRef<HTMLDivElement | null>(null);

  // Pictures in the Conclusion — entirely optional. The bucket is private,
  // so the editor needs a SIGNED url to display one while the export needs
  // the object key to fetch it again later; data-key carries the key so the
  // signature can be refreshed every time the wizard reopens.
  const conclusionImgInputRef = useRef<HTMLInputElement | null>(null);
  const [conclusionImgBusy, setConclusionImgBusy] = useState(false);

  const signStoredImages = async (html: string): Promise<string> => {
    if (!html || html.indexOf("data-key=") === -1) return html;
    const keys: string[] = [];
    const re = /data-key="([^"]+)"/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(html)) !== null) if (!keys.includes(m[1])) keys.push(m[1]);
    let out = html;
    for (const key of keys) {
      try {
        const d = await apiRequestJson("/api/storage/signed-url", {
          method: "POST",
          body: JSON.stringify({ path: key, expiresIn: 3600 }),
        });
        const fresh = String(d?.url || "");
        if (!fresh) continue;
        // Replace the src of every img carrying this key.
        out = out.replace(
          new RegExp(
            '<img([^>]*?)data-key="' +
              key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") +
              '"([^>]*?)>',
            "gi"
          ),
          (tag) =>
            tag.replace(/\bsrc\s*=\s*"[^"]*"/i, `src="${fresh}"`)
        );
      } catch {
        /* leave this one as it is; the export can still fetch it */
      }
    }
    return out;
  };

  const addConclusionImage = async (file: File | null) => {
    if (!file || conclusionImgBusy) return;
    try {
      setConclusionImgBusy(true);
      const ext = file.name.split(".").pop() || "png";
      const up = await uploadToBucket(
        "conclusion",
        `projects/${projectId}/${Date.now()}_conclusion.${ext}`,
        file
      );
      const display = up.signedUrl || up.publicUrl;
      if (!display) throw new Error("The upload returned no address.");
      const el = conclusionRef.current;
      if (el) {
        el.focus();
        const img =
          `<img src="${display}" data-key="${up.path}" ` +
          `style="max-width:100%;height:auto;display:block;margin:8px 0" alt="" />`;
        try {
          document.execCommand("insertHTML", false, img);
        } catch {
          el.insertAdjacentHTML("beforeend", img);
        }
        setConclusionHtml(el.innerHTML);
      }
      if (!conclusionTouched) setConclusionTouched(true);
    } catch (e: any) {
      toast(e?.message || "Could not add the image");
    } finally {
      setConclusionImgBusy(false);
      if (conclusionImgInputRef.current) conclusionImgInputRef.current.value = "";
    }
  };

  // Apply a toolbar command to the current selection in the Conclusion box.
  // document.execCommand is the only API a plain contentEditable has for
  // this; it is deprecated but every browser still implements it, and it is
  // what a lightweight in-page editor uses.
  const runConclusionCmd = (cmd: string, value?: string, useCss?: boolean) => {
    const el = conclusionRef.current;
    if (!el) return;
    el.focus();
    try {
      // Normally false, so the browser emits <b>/<i>/<u> TAGS rather than
      // <span style>. Highlighting is the exception: hiliteColor only
      // works with CSS styling on, and the export reads the background
      // colour off the span it produces.
      document.execCommand("styleWithCSS", false, useCss ? "true" : "false");
    } catch {
      /* not supported - the tags are the default anyway */
    }
    try {
      document.execCommand(cmd, false, value);
    } catch {
      /* a command the browser refuses is a no-op, never a crash */
    }
    if (useCss) {
      try {
        // Leave the editor back on tag mode for the next command.
        document.execCommand("styleWithCSS", false, "false");
      } catch {
        /* ignore */
      }
    }
    // Deliberately NOT setConclusionHtml here: the box renders from that
    // state via dangerouslySetInnerHTML, so writing it back mid-edit would
    // re-set innerHTML and throw the caret to the start. onBlur captures the
    // html, and the save reads conclusionRef.current.innerHTML directly.
    if (!conclusionTouched) setConclusionTouched(true);
  };
  // ---- Tables in the Conclusion -------------------------------------
  //
  // The report's Conclusion often carries a small table - cargo length,
  // width and payload with and against civil works. Until now the only
  // way to get one was to paste it in from Word; there was no way to
  // make one here, and no way to take one out again.
  //
  // execCommand has no table support in any browser, so these work on
  // the box's own HTML. They deliberately do NOT write the result back
  // into React state: the box renders from that state, so setting it
  // mid-edit would replace the HTML under the cursor and throw the
  // cursor to the top. Leaving the box captures the edit, and saving
  // reads the box directly.

  // Borders have to be on the TABLE tag as well as the cells: the Word
  // converter decides whether to draw lines by looking for border="1"
  // or a solid border in the markup.
  const CONC_CELL_CSS = "border:1px solid #BFC6CF;padding:6px 8px;vertical-align:top";
  const CONC_HEAD_CSS =
    "border:1px solid #BFC6CF;padding:6px 8px;background:#F2F4F7;text-align:left";

  /** The table cell the cursor is sitting in, if it is in one. */
  const conclusionCellAt = (): HTMLTableCellElement | null => {
    const el = conclusionRef.current;
    if (!el) return null;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0) return null;
    let node: Node | null = sel.getRangeAt(0).startContainer;
    while (node && node !== el) {
      const tag = (node as HTMLElement).tagName;
      if (tag === "TD" || tag === "TH") return node as HTMLTableCellElement;
      node = node.parentNode;
    }
    return null;
  };

  const conclusionTableAt = () => {
    const el = conclusionRef.current;
    const cell = conclusionCellAt();
    if (!el || !cell) return null;
    const row = cell.parentElement as HTMLTableRowElement | null;
    const table = cell.closest("table") as HTMLTableElement | null;
    // Only ever touch a table inside this box.
    if (!row || !table || !el.contains(table)) return null;
    return { cell, row, table };
  };

  const needCursorInTable = () => {
    toast("Click inside the table first, then use this button.");
  };

  const afterTableEdit = () => {
    conclusionRef.current?.focus();
    if (!conclusionTouched) setConclusionTouched(true);
  };

  const insertConclusionTable = () => {
    const el = conclusionRef.current;
    if (!el) return;
    el.focus();
    const cols = 3;
    const head = Array.from(
      { length: cols },
      (_, i) => `<th style="${CONC_HEAD_CSS}">Heading ${i + 1}</th>`
    ).join("");
    const blank =
      "<tr>" +
      Array.from({ length: cols }, () => `<td style="${CONC_CELL_CSS}"><br></td>`).join("") +
      "</tr>";
    const html =
      `<table border="1" style="border-collapse:collapse;width:100%;margin:8px 0">` +
      `<tbody><tr>${head}</tr>${blank}${blank}</tbody></table>` +
      // Somewhere to carry on typing: a table at the very end of a
      // contentEditable box leaves nowhere to put the cursor after it.
      "<p><br></p>";
    try {
      document.execCommand("insertHTML", false, html);
    } catch {
      el.insertAdjacentHTML("beforeend", html);
    }
    if (!conclusionTouched) setConclusionTouched(true);
  };

  const conclusionAddRow = () => {
    const t = conclusionTableAt();
    if (!t) return needCursorInTable();
    const tr = document.createElement("tr");
    for (let i = 0; i < t.row.cells.length; i += 1) {
      const td = document.createElement("td");
      td.setAttribute("style", CONC_CELL_CSS);
      td.innerHTML = "<br>";
      tr.appendChild(td);
    }
    t.row.parentNode?.insertBefore(tr, t.row.nextSibling);
    afterTableEdit();
  };

  const conclusionAddColumn = () => {
    const t = conclusionTableAt();
    if (!t) return needCursorInTable();
    const at = t.cell.cellIndex;
    Array.from(t.table.rows).forEach((r) => {
      // A heading row keeps heading cells, so the new column gets a
      // heading at the top and plain cells below it.
      const isHead = !!r.cells[0] && r.cells[0].tagName === "TH";
      const c = document.createElement(isHead ? "th" : "td");
      c.setAttribute("style", isHead ? CONC_HEAD_CSS : CONC_CELL_CSS);
      c.innerHTML = isHead ? "Heading" : "<br>";
      r.insertBefore(c, r.cells[at + 1] || null);
    });
    afterTableEdit();
  };

  const conclusionDeleteRow = () => {
    const t = conclusionTableAt();
    if (!t) return needCursorInTable();
    // Taking the last row away would leave an invisible empty table
    // behind, which is worse than nothing.
    if (t.table.rows.length <= 1) {
      t.table.remove();
      afterTableEdit();
      return;
    }
    t.row.remove();
    afterTableEdit();
  };

  const conclusionDeleteColumn = () => {
    const t = conclusionTableAt();
    if (!t) return needCursorInTable();
    const at = t.cell.cellIndex;
    if (t.row.cells.length <= 1) {
      t.table.remove();
      afterTableEdit();
      return;
    }
    Array.from(t.table.rows).forEach((r) => {
      if (r.cells[at]) r.deleteCell(at);
    });
    afterTableEdit();
  };

  const conclusionDeleteTable = async () => {
    const t = conclusionTableAt();
    if (!t) return needCursorInTable();
    const ok = await confirmDialog("Remove this table from the Conclusion?", {
      confirmText: "Remove table",
    });
    if (!ok) return;
    t.table.remove();
    afterTableEdit();
  };

  const CONCLUSION_TABLE_TOOLS: Array<{
    label: string;
    title: string;
    run: () => void;
    danger?: boolean;
  }> = [
    {
      label: "\u229E Table",
      title: "Put a table here (3 columns, with a heading row)",
      run: insertConclusionTable,
    },
    { label: "+ Row", title: "Add a row below the one the cursor is in", run: conclusionAddRow },
    { label: "+ Col", title: "Add a column to the right of the cursor", run: conclusionAddColumn },
    {
      label: "\u2212 Row",
      title: "Delete the row the cursor is in",
      run: conclusionDeleteRow,
      danger: true,
    },
    {
      label: "\u2212 Col",
      title: "Delete the column the cursor is in",
      run: conclusionDeleteColumn,
      danger: true,
    },
    {
      label: "\uD83D\uDDD1 Table",
      title: "Remove the whole table the cursor is in",
      run: conclusionDeleteTable,
      danger: true,
    },
  ];

  // True once the user has typed in the Conclusion (or a saved one was loaded):
  // From→To changes then no longer overwrite it.
  const [conclusionTouched, setConclusionTouched] = useState(false);


  // From / To for the standard Conclusion text come from the Route Summary
  // step ("From (start)" / "To (destination)"), the same two names that fill
  // the report’s A. Surveyed Route line. They are the ONLY things that change
  // the Conclusion, which is regenerated whenever either one changes.
  const fromLabel = soFrom.trim();
  const toLabel = soTo.trim();
  useEffect(() => {
    // Keep the standard text in sync with From→To ONLY while the user hasn't
    // edited the Conclusion themselves. Once they edit it, their text wins.
    if (!conclusionTouched) {
      setConclusionHtml(buildStandardConclusionHtml(fromLabel, toLabel));
    }
  }, [fromLabel, toLabel, conclusionTouched]);

  const presetMaps: PresetMap[] = useMemo(
    () => [
      // If you want preset maps, add here:
      // { id: "route1", label: "Route Map 1", src: "/maps/route1.png" },
    ],
    []
  );

  const [mapPickMode, setMapPickMode] = useState<PickMode>("upload");
  const [selectedPresetMapId, setSelectedPresetMapId] = useState(presetMaps[0]?.id || "");
  const [uploadedMapFile, setUploadedMapFile] = useState<File | null>(null);
  const mapInputRef = useRef<HTMLInputElement | null>(null);

  const uploadedMapPreview = useMemo(() => {
    if (!uploadedMapFile) return "";
    return URL.createObjectURL(uploadedMapFile);
  }, [uploadedMapFile]);

  const selectedPresetMap = useMemo(() => {
    return presetMaps.find((m) => m.id === selectedPresetMapId) || null;
  }, [presetMaps, selectedPresetMapId]);

  const finalMapPreview = mapPickMode === "upload" ? (uploadedMapPreview || existingMapUrl) : selectedPresetMap?.src || "";

  const [gaFiles, setGaFiles] = useState<File[]>([]);
  // Each GA file is tagged with the diagram slot it was added to, so each
  // diagram can be uploaded separately under its own heading.
  const [gaLabels, setGaLabels] = useState<string[]>([]);
  // Which way round each drawing prints. Asked when the file is picked and
  // pre-answered from the picture's own pixels, so the normal case needs no
  // thought; the answer rides along to the Word export, which shapes that
  // drawing to match instead of stretching it into the same wide box as
  // every other diagram. Keyed by name+size (the same key the duplicate
  // check uses) rather than by position, so removing a file can't shift
  // everyone else's answer onto the wrong drawing.
  const [gaOrients, setGaOrients] = useState<Record<string, GaOrient>>({});
  const gaInputRef = useRef<HTMLInputElement | null>(null);
  // Which diagram slot the next file picked belongs to.
  const pendingGaLabelRef = useRef<string>("Other");

  const gaPreviews = useMemo(() => {
    return gaFiles.map((f) => ({
      name: f.name,
      size: f.size,
      url: URL.createObjectURL(f),
    }));
  }, [gaFiles]);

  // Read the picture's real pixel size to answer the landscape/portrait
  // question for the user. A PDF can't be measured until page 1 is
  // converted at save time, so it starts as landscape for them to flip.
  const detectGaOrientation = (file: File): Promise<GaOrient> =>
    new Promise((resolve) => {
      if (typeof window === "undefined" || isPdfFile(file)) {
        resolve("landscape");
        return;
      }
      const url = URL.createObjectURL(file);
      const img = new window.Image();
      const done = (orient: GaOrient) => {
        URL.revokeObjectURL(url);
        resolve(orient);
      };
      img.onload = () =>
        done(img.naturalHeight > img.naturalWidth ? "portrait" : "landscape");
      img.onerror = () => done("landscape");
      img.src = url;
    });

  const addGaFilesWithLabel = (files: FileList | null, label: string) => {
    if (!files?.length) return;
    const next = Array.from(files);
    const existingKeys = new Set(gaFiles.map((f) => `${f.name}__${f.size}`));
    const filtered = next.filter((f) => !existingKeys.has(`${f.name}__${f.size}`));
    if (!filtered.length) return;
    setGaFiles((p) => [...p, ...filtered]);
    setGaLabels((p) => [...p, ...filtered.map(() => label)]);
    setGaOrients((p) => {
      const nextOrients = { ...p };
      filtered.forEach((fl) => {
        nextOrients[gaFileKey(fl)] = "landscape";
      });
      return nextOrients;
    });
    filtered.forEach((fl) => {
      detectGaOrientation(fl)
        .then((orient) =>
          setGaOrients((p) => ({ ...p, [gaFileKey(fl)]: orient }))
        )
        .catch(() => {
          /* keep landscape - the user can flip it */
        });
    });
  };

  const removeGaAt = (idx: number) => {
    setGaFiles((p) => p.filter((_, i) => i !== idx));
    setGaLabels((p) => p.filter((_, i) => i !== idx));
  };

  // GA drawing images already saved for this page (when editing). Kept so the
  // user can ADD a new point / location WITHOUT re-uploading the GA drawing
  // from scratch. They are sent back on save (unless removed here), so the
  // server's replace-all write doesn't wipe them.
  const [existingGaImages, setExistingGaImages] = useState<
    {
      file_url: string;
      file_name: string;
      mime_type: string;
      file_size: number | null;
      orientation: GaOrient;
    }[]
  >([]);
  const removeExistingGaAt = (idx: number) =>
    setExistingGaImages((p) => p.filter((_, i) => i !== idx));
  // Flip an already-saved diagram without having to upload it again.
  const setExistingGaOrientAt = (idx: number, orientation: GaOrient) =>
    setExistingGaImages((p) =>
      p.map((x, i) => (i === idx ? { ...x, orientation } : x))
    );
  // The route-page id discovered when loading existing GA (used so a save
  // targets the SAME page even when no pageId was passed into the editor).
  const [loadedPageId, setLoadedPageId] = useState<string | null>(null);

  const isPdfFile = (file: File) => {
    const name = String(file?.name || "").toLowerCase();
    const type = String(file?.type || "").toLowerCase();
    return type === "application/pdf" || name.endsWith(".pdf");
  };

  const PDF_JS_PROMISE_KEY = "__gaUploadPdfJsPromise";
  const PDF_JS_SCRIPT_ID = "ga-upload-pdfjs-script";
  const PDF_JS_CDN = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js";
  const PDF_JS_WORKER_CDN = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

  async function getPdfJsForGaUpload() {
    if (typeof window === "undefined") throw new Error("PDF conversion works only in browser.");

    const win = window as any;
    if (win.pdfjsLib) {
      if (!win.pdfjsLib.GlobalWorkerOptions.workerSrc) {
        win.pdfjsLib.GlobalWorkerOptions.workerSrc = PDF_JS_WORKER_CDN;
      }
      return win.pdfjsLib;
    }

    if (!win[PDF_JS_PROMISE_KEY]) {
      win[PDF_JS_PROMISE_KEY] = new Promise((resolve, reject) => {
        const existing = document.getElementById(PDF_JS_SCRIPT_ID) as HTMLScriptElement | null;

        const finish = () => {
          if (win.pdfjsLib) {
            if (!win.pdfjsLib.GlobalWorkerOptions.workerSrc) {
              win.pdfjsLib.GlobalWorkerOptions.workerSrc = PDF_JS_WORKER_CDN;
            }
            resolve(win.pdfjsLib);
          } else {
            reject(new Error("PDF library failed to load."));
          }
        };

        if (existing) {
          if ((existing as any).dataset.loaded === "true") {
            finish();
            return;
          }
          existing.addEventListener("load", finish, { once: true });
          existing.addEventListener("error", () => reject(new Error("Failed to load PDF library.")), { once: true });
          return;
        }

        const script = document.createElement("script");
        script.id = PDF_JS_SCRIPT_ID;
        script.src = PDF_JS_CDN;
        script.async = true;
        script.onload = () => {
          (script as any).dataset.loaded = "true";
          finish();
        };
        script.onerror = () => reject(new Error("Failed to load PDF library."));
        document.head.appendChild(script);
      });
    }

    return win[PDF_JS_PROMISE_KEY];
  }

  async function convertPdfFirstPageToPngFile(file: File): Promise<File> {
    const pdfjsLib = await getPdfJsForGaUpload();
    const buffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
    const page = await pdf.getPage(1);
    const viewport = page.getViewport({ scale: 2.2 });

    const canvas = document.createElement("canvas");
    const context = canvas.getContext("2d");
    if (!context) throw new Error("Unable to create canvas for PDF conversion.");

    canvas.width = Math.ceil(viewport.width);
    canvas.height = Math.ceil(viewport.height);

    await page.render({ canvasContext: context, viewport }).promise;

    const pngBlob: Blob = await new Promise((resolve, reject) => {
      canvas.toBlob((blob) => {
        if (blob) resolve(blob);
        else reject(new Error("Failed to convert PDF to PNG."));
      }, "image/png");
    });

    const baseName = file.name.replace(/\.[^.]+$/i, "") || "ga_drawing";
    return new File([pngBlob], `${baseName}.png`, {
      type: "image/png",
      lastModified: Date.now(),
    });
  }


  // ✅ Load existing setup when editing (best-effort). Always fetch — even when
  // no pageId was passed — because the GET falls back to this project's latest
  // route page, so the "🖼 GA Drawing" button always shows the saved GA to edit
  // instead of opening a blank form.
  useEffect(() => {
    (async () => {
      setLoadingExisting(true);
      setErr(null);

      try {
        const token =
          typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
        // Load the editable report sections (Summary of Observations, Hindrance
        // Solutions, Stage-Summary image). These are per-project and independent
        // of the page. Any missing section keeps its default.
        try {
          const secHeaders = token ? { Authorization: `Bearer ${token}` } : undefined;
          const getSection = async (key: string) => {
            const r = await fetch(
              `/api/projects/${encodeURIComponent(projectId)}/report-sections/${key}`,
              { method: "GET", credentials: "include", headers: secHeaders }
            );
            const j = await r.json().catch(() => ({} as any));
            return r.ok ? j?.data ?? null : null;
          };
          const [obs, hin, stg] = await Promise.all([
            getSection("observation-summary"),
            getSection("hindrance"),
            getSection("stage-image"),
          ]);
          if (obs) {
            setSoFrom(String(obs.fromText || ""));
            setSoTo(String(obs.toText || ""));
            setSoDistance(String(obs.distance || ""));
            setSoKeyLocations(String(obs.keyLocations || ""));
            setSoFlowChartUrl(String(obs.flowChartUrl || ""));
            const savedBody = String(obs.bodyHtml || "").trim();
            if (savedBody) {
              // Saved wording is the user's own — keep it verbatim and do
              // not let the four fields regenerate over it.
              setSoBodyHtml(savedBody);
              setSoBodyTouched(true);
            }
          }
          if (hin) {
            if (Array.isArray(hin.rows) && hin.rows.length) {
              setHindranceRows(
                hin.rows.map((r: any) => ({
                  hindrance: String(r?.hindrance || ""),
                  solution: String(r?.solution || ""),
                }))
              );
            }
            if (Array.isArray(hin.considerations) && hin.considerations.length) {
              setConsiderations(hin.considerations.map((s: any) => String(s || "")));
            }
          }
          if (stg && stg.imageUrl) {
            setStageImageUrl(String(stg.imageUrl || ""));
            // Reopening the wizard forgets an earlier Remove that was
            // never saved, so cancelling really does cancel.
            setStageImageCleared(false);
          }
        } catch {
          /* non-fatal: keep defaults */
        }

        const qs = existingPageId ? `?pageId=${encodeURIComponent(existingPageId)}` : "";
        const res = await fetch(
          `/api/projects/${encodeURIComponent(projectId)}/ga-drawing${qs}`,
          {
            method: "GET",
            credentials: "include",
            headers: token ? { Authorization: `Bearer ${token}` } : {},
          }
        );
        const data = await res.json().catch(() => ({} as any));
        if (!res.ok) throw new Error(data?.error || "Failed to load GA drawing");
        const page = data?.page || null;

        if (page) {
          if ((page as any).id) setLoadedPageId(String((page as any).id));
          setObjective((page as any).objective || STANDARD_OBJECTIVE_DEFAULT);
          setMapPickMode(((page as any).map_mode as PickMode) || "preset");
          setSelectedPresetMapId((page as any).preset_map_key || presetMaps[0]?.id || "");
          setExistingMapUrl((page as any).map_file_url || "");
          const savedConclusion = String((page as any).conclusion_html || "").trim();
          if (savedConclusion) {
            // A saved conclusion is the user's own text — keep it verbatim and
            // don't let From→To regenerate over it.
            setConclusionHtml(savedConclusion);
            setConclusionTouched(true);
            // Any pictures in it were saved with a signed url that has since
            // expired; re-sign them from the stored key so they still show.
            signStoredImages(savedConclusion)
              .then((fresh) => {
                if (fresh !== savedConclusion) {
                  setConclusionHtml(fresh);
                  if (conclusionRef.current) conclusionRef.current.innerHTML = fresh;
                }
              })
              .catch(() => {
                /* the stale urls stay; the export fetches by key anyway */
              });
          }
        }

        // data.locations is still returned by the API but no longer loaded:
        // the Route step that edited it is gone, and the Conclusion takes its
        // From/To from the Route Summary step instead.

        // Load the GA drawing images already saved for this page so the user
        // can just add a point without re-uploading the whole GA drawing.
        const imgs = Array.isArray((data as any)?.images) ? ((data as any).images as any[]) : [];
        setExistingGaImages(
          imgs
            .map((x) => ({
              file_url: String(x?.file_url || x?.url || ""),
              file_name: String(x?.file_name || ""),
              mime_type: String(x?.mime_type || ""),
              file_size: Number.isFinite(Number(x?.file_size)) ? Number(x?.file_size) : null,
              orientation: (String(x?.orientation || "").trim().toLowerCase() === "portrait"
                ? "portrait"
                : "landscape") as GaOrient,
            }))
            .filter((x) => x.file_url)
        );

      } catch (e: any) {
        setErr(e?.message || String(e));
      } finally {
        setLoadingExisting(false);
      }
    })();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [existingPageId]);

  async function uploadToBucket(bucket: string, path: string, file: File) {
    const normalizedPath = String(path || "").replace(/^\/+/, "").replace(/\\/g, "/");
    const slash = normalizedPath.lastIndexOf("/");
    const folderFromPath = slash > 0 ? normalizedPath.slice(0, slash) : normalizedPath || "uploads";
    const formData = new FormData();
    formData.append("folder", folderFromPath);
    formData.append("file", file);

    const token =
      typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;

    const res = await fetch("/api/upload", {
      method: "POST",
      credentials: "include",
      headers: token ? { Authorization: `Bearer ${token}` } : {},
      body: formData,
    });
    const data = await res.json().catch(() => ({} as any));
    if (!res.ok) throw new Error(data?.error || "Failed to upload image");
    return {
      path: String(data?.key || data?.path || path),
      publicUrl: String(data?.url || ""),
      // The bucket is private: anything shown in the browser right away
      // needs the signed one.
      signedUrl: String(data?.signedUrl || ""),
    };
  }

  const saveAll = async () => {
    setSaving(true);
    setErr(null);
    // Set when the flow chart could not be stored. Everything else still
    // saves; this is reported at the end instead of closing as though it had
    // worked.
    let flowChartWarning = "";
    let stageImageWarning = "";

    try {
      // ---- Persist the editable report sections FIRST ----
      // #4 Summary of Observations, #5 Hindrance Solutions, #6 Stage-Summary
      // image. These are saved BEFORE the GA-drawing / route-map checks below
      // so that filling in (say) just the Hindrance table or Stage pie always
      // saves — previously the checks threw first and the sections were lost.
      // Each image upload is isolated so a failed upload can't stop the text
      // sections (Hindrance / Summary) from saving. Non-fatal throughout.
      try {
        const secToken =
          typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
        let flowChartUrl = soFlowChartUrl;
        if (soFlowChartFile) {
          try {
            const ext = soFlowChartFile.name.split(".").pop() || "png";
            const up = await uploadToBucket(
              "ga-drawings",
              `projects/${projectId}/${Date.now()}_flowchart.${ext}`,
              soFlowChartFile
            );
            flowChartUrl = up.publicUrl;
            if (!flowChartUrl) {
              flowChartWarning =
                "The flow chart uploaded but no address came back, so the report cannot show it. Everything else was saved.";
            }
          } catch (upErr) {
            console.warn("[setup] flow-chart upload failed:", upErr);
            flowChartWarning =
              "The flow chart image could not be uploaded, so it will NOT appear in the report. Everything else was saved - try a smaller image (under 8 MB) and press Save again.";
          }
        } else if (!flowChartUrl && !soFlowChartCleared) {
          // Nothing new was chosen and the form holds no chart - usually
          // because this modal was reopened to edit the GA drawing and the
          // section GET had not answered yet. Writing "" would QUIETLY delete
          // a chart uploaded earlier, so keep whatever is stored unless the
          // user pressed Remove.
          try {
            const r = await fetch(
              `/api/projects/${encodeURIComponent(projectId)}/report-sections/observation-summary`,
              {
                method: "GET",
                credentials: "include",
                headers: secToken ? { Authorization: `Bearer ${secToken}` } : undefined,
              }
            );
            const j = await r.json().catch(() => ({} as any));
            const prior = String(j?.data?.flowChartUrl || "");
            if (prior) flowChartUrl = prior;
          } catch {
            /* non-fatal: leave it blank */
          }
        }
        let stageImgUrl = stageImageUrl;
        if (stageImageFile) {
          try {
            const ext = stageImageFile.name.split(".").pop() || "png";
            const up = await uploadToBucket(
              "ga-drawings",
              `projects/${projectId}/${Date.now()}_stage.${ext}`,
              stageImageFile
            );
            stageImgUrl = up.publicUrl;
            if (!stageImgUrl) {
              stageImageWarning =
                "The Stage Summary image uploaded but no address came back, so the report cannot show it. Everything else was saved.";
            }
          } catch (upErr) {
            console.warn("[setup] stage-image upload failed:", upErr);
            stageImageWarning =
              "The Stage Summary image could not be uploaded, so it will NOT appear in the report. Everything else was saved - try a smaller image (under 8 MB) and press Save again.";
          }
        } else if (!stageImgUrl && !stageImageCleared) {
          // Same trap the flow chart had: nothing new was chosen and the
          // form holds no address, usually because this modal was reopened
          // and the section GET had not answered yet. Writing null here
          // would quietly delete an image uploaded earlier.
          try {
            const r = await fetch(
              `/api/projects/${encodeURIComponent(projectId)}/report-sections/stage-image`,
              {
                method: "GET",
                credentials: "include",
                headers: secToken ? { Authorization: `Bearer ${secToken}` } : undefined,
              }
            );
            const j = await r.json().catch(() => ({} as any));
            const prior = String(j?.data?.imageUrl || "");
            if (prior) stageImgUrl = prior;
          } catch {
            /* non-fatal: leave it blank */
          }
        }
        const putSection = (key: string, data: any) =>
          fetch(`/api/projects/${encodeURIComponent(projectId)}/report-sections/${key}`, {
            method: "PUT",
            credentials: "include",
            headers: {
              "Content-Type": "application/json",
              ...(secToken ? { Authorization: `Bearer ${secToken}` } : {}),
            },
            body: JSON.stringify({ data }),
          });
        await Promise.all([
          putSection("observation-summary", {
            fromText: soFrom.trim(),
            toText: soTo.trim(),
            distance: soDistance.trim(),
            keyLocations: soKeyLocations.trim(),
            flowChartUrl: flowChartUrl || "",
            // Only once the user has actually edited it. Untouched means
            // the report keeps generating the section from the fields, so
            // changing From/To later still updates what it prints.
            bodyHtml: soBodyTouched
              ? String(soBodyRef.current?.innerHTML ?? soBodyHtml ?? "").trim()
              : "",
          }),
          putSection("hindrance", {
            rows: hindranceRows
              .map((r) => ({ hindrance: r.hindrance.trim(), solution: r.solution.trim() }))
              .filter((r) => r.hindrance || r.solution),
            considerations: considerations.map((s) => s.trim()).filter(Boolean),
          }),
          putSection("stage-image", stageImgUrl ? { imageUrl: stageImgUrl } : null),
        ]);
      } catch (secErr) {
        console.warn("[setup] saving report sections failed (non-fatal):", secErr);
      }

      // Must have at least 1 GA image to proceed — either one already saved
      // (kept) or a newly added file. This is what lets the user add a point
      // without re-uploading the GA drawing every time.
      if (!gaFiles.length && !existingGaImages.length) {
        throw new Error("Please add at least 1 GA drawing file (image or PDF).");
      }

      let preset_map_key: string | null = null;
      let map_file_url: string | null = null;

      if (mapPickMode === "preset") {
        preset_map_key = selectedPresetMapId || null;
        map_file_url = null;
      } else {
        preset_map_key = null;

        if (uploadedMapFile) {
          const ext = uploadedMapFile.name.split(".").pop() || "png";
          const storagePath = `projects/${projectId}/${Date.now()}_map.${ext}`;
          const uploaded = await uploadToBucket("route-maps", storagePath, uploadedMapFile);
          map_file_url = uploaded.publicUrl;
        } else if (existingMapUrl) {
          map_file_url = existingMapUrl;
        } else {
          throw new Error("Please upload a route map image.");
        }
      }

      // Prefer what's actually in the editable box (the user may have typed into
      // it without React state updating); fall back to the generated standard text.
      const currentConclusion = String(
        conclusionRef.current?.innerHTML ?? conclusionHtml ?? ""
      ).trim();

      // Upload GA files + insert rows
      // ✅ Important fix:
      // If user uploads a PDF GA drawing, convert page 1 to PNG first and store that PNG in storage + DB.
      // This makes project_route_page_images behave like normal image rows, so DOCX export can retrieve them directly.
      const rows: any[] = [];
      // Keep the GA images already saved for this page (the server replaces all
      // image rows on save, so we must send these back or they'd be deleted).
      for (const ex of existingGaImages) {
        rows.push({
          file_url: ex.file_url,
          imageUrl: ex.file_url,
          imageKey: "",
          file_name: ex.file_name,
          fileName: ex.file_name,
          mime_type: ex.mime_type || "image/png",
          mimeType: ex.mime_type || "image/png",
          file_size: ex.file_size,
          fileSize: ex.file_size,
          orientation: ex.orientation || "landscape",
        });
      }
      // Upload the diagrams in a stable slot order so the Word export shows
      // Without Load → With Load → Turning Circle → Stability. Each file's slot
      // is encoded as a short tag in its stored file name (e.g.
      // "GAWOL__drawing.png") so the export can print every diagram under its
      // OWN heading instead of stacking them together.
      const gaSlotOrder = [
        "GA Drawing — Without Load",
        "GA Drawing — With Load",
        "Turning Circle Drawing",
        "Stability Drawing",
      ];
      const gaSlotTag: Record<string, string> = {
        "GA Drawing — Without Load": "GAWOL",
        "GA Drawing — With Load": "GAWL",
        "Turning Circle Drawing": "TURN",
        "Stability Drawing": "STAB",
      };
      const orderedGa = gaFiles
        .map((f, i) => ({ f, label: gaLabels[i] || "Stability Drawing" }))
        .sort((a, b) => {
          const pa = gaSlotOrder.indexOf(a.label);
          const pb = gaSlotOrder.indexOf(b.label);
          return (pa === -1 ? 99 : pa) - (pb === -1 ? 99 : pb);
        });
      for (const { f: originalFile, label } of orderedGa) {
        const storageFile = isPdfFile(originalFile)
          ? await convertPdfFirstPageToPngFile(originalFile)
          : originalFile;

        const safeName = storageFile.name.replace(/[^\w.\-]+/g, "_");
        const storagePath = `projects/${projectId}/${Date.now()}_${safeName}`;
        const uploaded = await uploadToBucket("ga-drawings", storagePath, storageFile);

        // Tag the stored file name with the diagram slot so the Word export
        // knows which heading this drawing belongs under.
        const slotTag = gaSlotTag[label] || "";
        const taggedName = slotTag ? `${slotTag}__${storageFile.name}` : storageFile.name;

        rows.push({
          file_url: uploaded.publicUrl,
          imageUrl: uploaded.publicUrl,
          imageKey: uploaded.path,
          file_name: taggedName,
          fileName: taggedName,
          mime_type: storageFile.type || "image/png",
          mimeType: storageFile.type || "image/png",
          file_size: storageFile.size || null,
          fileSize: storageFile.size || null,
          orientation: gaOrients[gaFileKey(originalFile)] || "landscape",
        });
      }

      const token =
        typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
      const saveRes = await fetch(`/api/projects/${encodeURIComponent(projectId)}/ga-drawing`, {
        method: "POST",
        credentials: "include",
        headers: {
          "Content-Type": "application/json",
          ...(token ? { Authorization: `Bearer ${token}` } : {}),
        },
        body: JSON.stringify({
          pageId: existingPageId || loadedPageId || null,
          objective,
          mapMode: mapPickMode,
          presetMapKey: preset_map_key,
          mapFileUrl: map_file_url,
          conclusionHtml: currentConclusion || null,
          // routeLocations is no longer collected (the Route step is gone and
          // the Key Points page was removed). Not sent, so any previously saved
          // locations are left as they are rather than blanked.
          gaImages: rows,
          imageUrl: rows[0]?.file_url || null,
          imageKey: rows[0]?.imageKey || null,
          fileName: rows[0]?.file_name || null,
        }),
      });
      const saveData = await saveRes.json().catch(() => ({} as any));
      if (!saveRes.ok) {
        throw new Error(saveData?.error || "Failed to save GA drawing");
      }

      if (flowChartWarning || stageImageWarning) {
        // Everything is saved - say plainly why a picture will be missing
        // rather than closing the wizard as if nothing had gone wrong.
        setErr([flowChartWarning, stageImageWarning].filter(Boolean).join(" "));
        return;
      }
      onSaved();
    } catch (e: any) {
      setErr(e?.message || "Failed to save GA drawing");
    } finally {
      setSaving(false);
    }
  };

  // Use same overlay style as your page (NO change to existing styles object)
  return (
    <div style={styles.modalOverlay}>
      <div
        style={{ ...styles.modalCard, width: "min(920px, 96vw)", maxHeight: "92vh", overflow: "auto" as any }}
        onMouseDown={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="GA Drawing Setup"
      >
        <div style={styles.modalTitle}>Report Setup — Step by Step</div>

        {/* Stepper */}
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", margin: "6px 0 2px" }}>
          {WIZARD_STEPS.map((label, i) => (
            <button
              key={label}
              type="button"
              onClick={() => setStep(i)}
              disabled={saving}
              style={{
                height: 30,
                padding: "0 12px",
                borderRadius: 999,
                border: "1px solid " + (i === step ? "#111" : "#E4E7EC"),
                background: i === step ? "#111" : i < step ? "#EEF2FF" : "#fff",
                color: i === step ? "#fff" : "#344054",
                fontWeight: 900,
                fontSize: 12,
                cursor: "pointer",
              }}
            >
              {i + 1}. {label}
            </button>
          ))}
        </div>

        {reason ? (
          <div style={{ ...styles.modalHint, color: "#b42318", fontWeight: 900 }}>
            {reason}
          </div>
        ) : null}

        {loadingExisting ? <div style={styles.modalHint}>Loading existing setup…</div> : null}

        {err ? <div style={{ ...styles.modalHint, color: "#b42318", fontWeight: 900 }}>{err}</div> : null}

        {/* ===== STEP 0 · Route (From → To) ===== */}

        {/* ===== STEP 3 · Texts: Objective ===== */}
        {step === 0 && (
        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Objective (edit the cargo size as needed)</div>
          <textarea
            value={objective}
            onChange={(e) => setObjective(e.target.value)}
            placeholder="Type objective..."
            spellCheck
            lang="en"
            style={{
              width: "100%",
              minHeight: 90,
              borderRadius: 14,
              border: "1px solid #EAECF0",
              padding: "12px 12px",
              fontSize: 14,
              fontWeight: 700,
              outline: "none",
            }}
          />
        </div>
        )}

        {/* ===== STEP 1 · Route Map ===== */}
        {step === 0 && (
        <>
        {/* Map picker */}
        <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <div style={styles.routeLabel}>Route Map</div>

          <button
            type="button"
            style={{
              ...styles.btnGhost,
              height: 36,
              borderRadius: 12,
              background: mapPickMode === "preset" ? "#111" : "#fff",
              color: mapPickMode === "preset" ? "#fff" : "#344054",
              borderColor: mapPickMode === "preset" ? "#111" : "#EAECF0",
            }}
            onClick={() => setMapPickMode("preset")}
          >
            Preset
          </button>

          <button
            type="button"
            style={{
              ...styles.btnGhost,
              height: 36,
              borderRadius: 12,
              background: mapPickMode === "upload" ? "#111" : "#fff",
              color: mapPickMode === "upload" ? "#fff" : "#344054",
              borderColor: mapPickMode === "upload" ? "#111" : "#EAECF0",
            }}
            onClick={() => setMapPickMode("upload")}
          >
            Upload
          </button>
        </div>

        <div style={{ display: "grid", gridTemplateColumns: "340px 1fr", gap: 12, alignItems: "start" }}>
          <div style={{ border: "1px solid #EAECF0", borderRadius: 16, padding: 12 }}>
            {mapPickMode === "preset" ? (
              <>
                <div style={styles.routeLabel}>Select preset map</div>
                <select
                  value={selectedPresetMapId}
                  onChange={(e) => setSelectedPresetMapId(e.target.value)}
                  disabled={!presetMaps.length}
                  style={{
                    marginTop: 8,
                    width: "100%",
                    height: 40,
                    borderRadius: 12,
                    border: "1px solid #EAECF0",
                    padding: "0 10px",
                    fontWeight: 900,
                    background: "#fff",
                  }}
                >
                  {presetMaps.length ? (
                    presetMaps.map((m) => (
                      <option key={m.id} value={m.id}>
                        {m.label}
                      </option>
                    ))
                  ) : (
                    <option value="">No preset maps</option>
                  )}
                </select>
              </>
            ) : (
              <>
                <div style={styles.routeLabel}>Upload map</div>
                <input
                  ref={mapInputRef}
                  type="file"
                  accept="image/*"
                  style={{ display: "none" }}
                  onChange={(e) => setUploadedMapFile(e.target.files?.[0] || null)}
                />
                <button type="button" style={{ ...styles.btnPrimary, width: "100%" }} onClick={() => mapInputRef.current?.click()}>
                  Choose map file
                </button>
                {uploadedMapFile ? (
                  <div style={{ marginTop: 8, fontSize: 12, fontWeight: 800, color: "#475467" }}>
                    Selected: {uploadedMapFile.name}
                  </div>
                ) : null}
              </>
            )}
          </div>

          <div style={{ border: "1px solid #EAECF0", borderRadius: 16, padding: 12, background: "#F9FAFB" }}>
            <div style={styles.routeLabel}>Map preview</div>
            <div
              style={{
                marginTop: 8,
                border: "1px solid #EAECF0",
                borderRadius: 14,
                overflow: "hidden",
                background: "#fff",
                height: MAP_PREVIEW_HEIGHT,
              }}
            >
              {finalMapPreview ? (
                // eslint-disable-next-line @next/next/no-img-element
                <img
                  src={finalMapPreview}
                  alt="Map preview"
                  style={{ width: "100%", height: "100%", objectFit: "contain" }}
                />
              ) : (
                <div
                  style={{
                    height: MAP_PREVIEW_HEIGHT,
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "center",
                    fontWeight: 800,
                    color: "#667085",
                  }}
                >
                  No map selected
                </div>
              )}
            </div>
          </div>
        </div>
        </>
        )}

        {/* ===== STEP 2 · Diagrams (each uploaded separately, under its heading) ===== */}
        {step === 1 && (
        <div style={{ display: "grid", gap: 8 }}>
          <div style={styles.routeLabel}>Diagrams — upload each separately</div>
          <div style={styles.modalNote}>
            Upload each drawing under its own heading. At least one is required. Images or PDF.
            Each drawing is marked <b>Landscape</b> or <b>Portrait</b> — guessed from the picture
            itself, change it if the guess is wrong. Portrait drawings print standing upright in
            their true shape instead of being stretched across the page.
          </div>

          <input
            ref={gaInputRef}
            type="file"
            accept="image/*,video/*,.pdf,application/pdf"
            multiple
            style={{ display: "none" }}
            onChange={(e) => {
              const files = e.target.files;
              if (!files?.length) return;
              addGaFilesWithLabel(files, pendingGaLabelRef.current || "Other");
              if (gaInputRef.current) gaInputRef.current.value = "";
            }}
          />

          <div style={{ display: "grid", gap: 10 }}>
            {["GA Drawing — Without Load", "GA Drawing — With Load", "Turning Circle Drawing", "Stability Drawing"].map((slot) => {
              const slotFiles = gaFiles
                .map((f, i) => ({ f, i }))
                .filter(({ i }) => (gaLabels[i] || "Other") === slot);
              return (
                <div key={slot} style={{ border: "1px solid #EAECF0", borderRadius: 14, padding: 12 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
                    <div style={{ fontWeight: 900, color: "#101828" }}>{slot}</div>
                    <button
                      type="button"
                      style={{ ...styles.btnPrimary, height: 34 }}
                      onClick={() => {
                        pendingGaLabelRef.current = slot;
                        gaInputRef.current?.click();
                      }}
                    >
                      + Add file
                    </button>
                  </div>
                  {slotFiles.length ? (
                    <div style={{ display: "grid", gap: 6, marginTop: 8 }}>
                      {slotFiles.map(({ f, i }) => (
                        <div
                          key={`${f.name}-${i}`}
                          style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, fontSize: 13, fontWeight: 800, color: "#344054" }}
                        >
                          <span style={{ minWidth: 0, flex: 1, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                            {isPdfFile(f) ? "📄 " : "🖼 "}
                            {f.name}
                          </span>
                          {renderGaOrientPicker(
                            gaOrients[gaFileKey(f)] || "landscape",
                            (next) =>
                              setGaOrients((p) => ({ ...p, [gaFileKey(f)]: next })),
                            `new-${i}`
                          )}
                          <button
                            type="button"
                            onClick={() => removeGaAt(i)}
                            style={{ padding: "4px 8px", borderRadius: 8, border: "1px solid #FECDD6", background: "#FFF1F3", color: "#B42318", fontWeight: 900, cursor: "pointer" }}
                          >
                            Remove
                          </button>
                        </div>
                      ))}
                    </div>
                  ) : (
                    <div style={{ marginTop: 8, fontSize: 12, fontWeight: 700, color: "#98A2B3" }}>No file yet.</div>
                  )}
                </div>
              );
            })}
          </div>

          {existingGaImages.length > 0 && (
            <div style={{ marginTop: 4 }}>
              <div style={{ fontWeight: 900, color: "#101828", marginBottom: 6 }}>
                Already-saved GA drawings ({existingGaImages.length}) — kept automatically. You don&apos;t
                need to upload them again; just add your new point. Remove one only if you want to replace it.
              </div>
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
                {existingGaImages.map((img, idx) => (
                  <div key={`ex-${idx}`} style={{ border: "1px solid #EAECF0", borderRadius: 16, padding: 12 }}>
                    <div style={{ display: "flex", justifyContent: "space-between", gap: 10, alignItems: "center" }}>
                      <div style={{ minWidth: 0, fontWeight: 900, color: "#101828", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
                        {img.file_name || "GA drawing"}
                      </div>
                      <button
                        type="button"
                        onClick={() => removeExistingGaAt(idx)}
                        style={{ padding: "6px 10px", borderRadius: 10, border: "1px solid #FECDD6", background: "#FFF1F3", color: "#B42318", fontWeight: 900, cursor: "pointer" }}
                      >
                        Remove
                      </button>
                    </div>
                    <div style={{ marginTop: 8 }}>
                      {renderGaOrientPicker(
                        img.orientation || "landscape",
                        (next) => setExistingGaOrientAt(idx, next),
                        `saved-${idx}`
                      )}
                    </div>
                    {/\.(png|jpe?g|webp|gif)(\?|$)/i.test(img.file_url) && (
                      <div style={{ marginTop: 10, borderRadius: 14, overflow: "hidden", border: "1px solid #EAECF0" }}>
                        {/* eslint-disable-next-line @next/next/no-img-element */}
                        <img src={img.file_url} alt={img.file_name || "GA drawing"} style={{ width: "100%", display: "block" }} />
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </div>
          )}

        </div>
        )}

        {/* ===== STEP 3 · Route Summary (editable) ===== */}
        {step === 2 && (
          <div style={{ display: "grid", gap: 12 }}>
            <div style={styles.routeLabel}>Route Summary</div>
            <div style={styles.modalNote}>
              These four values build the report&apos;s <b>Route Summary</b> section. Leave a field
              blank to use the automatic value from the points. You can then edit the finished
              wording in the box at the bottom.
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
              <label style={wzFieldLabel}>
                From (start)
                <input
                  value={soFrom}
                  onChange={(e) => setSoFrom(e.target.value)}
                  placeholder="e.g. Sameep Engineering, Navsari"
                  style={wzInput}
                />
              </label>
              <label style={wzFieldLabel}>
                To (destination)
                <input
                  value={soTo}
                  onChange={(e) => setSoTo(e.target.value)}
                  placeholder="e.g. Mundra Port"
                  style={wzInput}
                />
              </label>
            </div>
            <label style={wzFieldLabel}>
              Distance
              <input
                value={soDistance}
                onChange={(e) => setSoDistance(e.target.value)}
                placeholder="e.g. 381.65 km  (blank = auto from points)"
                style={wzInput}
              />
            </label>
            <label style={wzFieldLabel}>
              Key Locations (the route chain — type it as it should read)
              <textarea
                value={soKeyLocations}
                onChange={(e) => setSoKeyLocations(e.target.value)}
                placeholder="India - Maharashtra - Salem - Kallakurichi - ... - Mundra Port"
                style={wzArea}
              />
            </label>
            <div style={wzFieldLabel}>
              Route Survey Flow Chart image (optional)
              <input
                type="file"
                accept="image/png,image/jpeg,image/gif,image/bmp,image/webp"
                onChange={(e) => {
                  setSoFlowChartFile(e.target.files?.[0] || null);
                  setSoFlowChartCleared(false);
                }}
                style={{ fontWeight: 600 }}
              />
              {(soFlowChartFile || soFlowChartUrl) && (
                <div style={{ ...styles.modalNote, display: "flex", alignItems: "center", gap: 10 }}>
                  <span>
                    {soFlowChartFile ? `Selected: ${soFlowChartFile.name}` : "Kept (already uploaded)"}
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setSoFlowChartFile(null);
                      setSoFlowChartUrl("");
                      setSoFlowChartCleared(true);
                    }}
                    style={{
                      border: "1px solid #D0D5DD",
                      background: "#fff",
                      borderRadius: 6,
                      padding: "2px 8px",
                      fontWeight: 700,
                      cursor: "pointer",
                    }}
                  >
                    Remove
                  </button>
                </div>
              )}
            </div>

            {/* The section as it will actually print. Pre-filled from the
                four fields above; once edited, the edit is what the report
                uses and the fields only feed the Conclusion. */}
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, flexWrap: "wrap", marginTop: 4 }}>
              <div style={styles.routeLabel}>Route Summary text (editable)</div>
              <button
                type="button"
                onClick={() => {
                  const fresh = autoRouteSummaryHtml();
                  setSoBodyHtml(fresh);
                  setSoBodyTouched(false);
                  if (soBodyRef.current) soBodyRef.current.innerHTML = fresh;
                }}
                style={{
                  padding: "7px 12px",
                  borderRadius: 10,
                  border: "1px solid #E5E7EB",
                  background: "#fff",
                  color: "#475467",
                  fontWeight: 800,
                  fontSize: 12,
                  cursor: "pointer",
                }}
                title="Rebuild the wording from the four fields above, dropping any edits"
              >
                ↺ Reset to automatic
              </button>
            </div>
            <div style={styles.modalNote}>
              <b>Edit it like a Word document</b> — select text and use the buttons for bold,
              italic, underline, lists and alignment. Everything here comes out the same way in
              the Word and PDF report, under the <b>OBSERVATIONS</b> heading.
            </div>

            {/* Same toolbar as the Conclusion: only formatting the export renders. */}
            <div
              style={{
                display: "flex",
                flexWrap: "wrap",
                gap: 4,
                alignItems: "center",
                border: "1px solid #D0D5DD",
                borderBottom: "none",
                borderRadius: "16px 16px 0 0",
                background: "#F9FAFB",
                padding: "7px 10px",
                marginBottom: -8,
              }}
            >
              {CONCLUSION_TOOLS.map((t, i) =>
                "sep" in t ? (
                  <span
                    key={`rssep${i}`}
                    style={{ width: 1, alignSelf: "stretch", background: "#E5E7EB", margin: "0 5px" }}
                  />
                ) : (
                  <button
                    key={`rs-${t.cmd}-${t.value || ""}`}
                    type="button"
                    title={t.title}
                    aria-label={t.title}
                    onMouseDown={(e) => {
                      e.preventDefault();
                      runSoBodyCmd(t.cmd, t.value, t.css);
                    }}
                    style={{
                      minWidth: 32,
                      padding: "4px 8px",
                      borderRadius: 8,
                      border: "1px solid #E5E7EB",
                      // The highlighter button wears its own colour.
                      background: t.style === "hi" ? "#FEF08A" : "#fff",
                      color: "#344054",
                      fontSize: 13,
                      fontWeight: t.style === "b" ? 900 : 700,
                      fontStyle: t.style === "i" ? "italic" : "normal",
                      textDecoration:
                        t.style === "u"
                          ? "underline"
                          : t.style === "s"
                            ? "line-through"
                            : "none",
                      cursor: "pointer",
                      lineHeight: 1.4,
                    }}
                  >
                    {t.label}
                  </button>
                )
              )}
            </div>
            <div
              ref={soBodyRef}
              contentEditable
              suppressContentEditableWarning
              onInput={() => {
                if (!soBodyTouched) setSoBodyTouched(true);
              }}
              onBlur={(e) => {
                // Capture into state so the text survives leaving this step
                // (the box unmounts) and is there when saving from Review.
                setSoBodyHtml((e.currentTarget as HTMLDivElement).innerHTML);
              }}
              style={{
                border: "1px solid #D0D5DD",
                borderRadius: "0 0 16px 16px",
                background: "#fff",
                padding: 16,
                maxHeight: 300,
                minHeight: 150,
                overflow: "auto",
                fontSize: 13,
                lineHeight: 1.5,
                color: "#1F2937",
                outline: "none",
              }}
              dangerouslySetInnerHTML={{ __html: soBodyHtml || autoRouteSummaryHtml() }}
            />
          </div>
        )}

        {/* ===== STEP 4 · Hindrance Solutions (editable table + considerations) ===== */}
        {step === 3 && (
          <div style={{ display: "grid", gap: 12 }}>
            <div style={styles.routeLabel}>Hindrance Solutions</div>
            <div style={styles.modalNote}>
              A table of <b>hindrance → solution</b>, plus the <b>Additional Considerations</b> list.
              Pre-filled with the standard wording — edit as needed. This section appears in the report
              once you save it here.
            </div>
            <div style={{ display: "grid", gap: 8 }}>
              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "1fr 2fr 36px",
                  gap: 8,
                  fontWeight: 900,
                  fontSize: 12,
                  color: "#344054",
                }}
              >
                <div>Hindrance</div>
                <div>Solution</div>
                <div />
              </div>
              {hindranceRows.map((r, i) => (
                <div
                  key={i}
                  style={{ display: "grid", gridTemplateColumns: "1fr 2fr 36px", gap: 8, alignItems: "start" }}
                >
                  <textarea
                    value={r.hindrance}
                    onChange={(e) => setHinRow(i, "hindrance", e.target.value)}
                    placeholder="e.g. Major Obstacles"
                    style={{ ...wzArea, minHeight: 54 }}
                  />
                  <textarea
                    value={r.solution}
                    onChange={(e) => setHinRow(i, "solution", e.target.value)}
                    placeholder="e.g. Height / width clearance identified and prioritized if any."
                    style={{ ...wzArea, minHeight: 54 }}
                  />
                  <button
                    type="button"
                    onClick={() => rmHinRow(i)}
                    title="Remove row"
                    style={{
                      height: 40,
                      width: 36,
                      borderRadius: 10,
                      border: "1px solid #E4E7EC",
                      background: "#fff",
                      color: "#B91C2A",
                      fontSize: 20,
                      cursor: "pointer",
                    }}
                  >
                    ×
                  </button>
                </div>
              ))}
              <button
                type="button"
                onClick={addHinRow}
                style={{
                  alignSelf: "start",
                  height: 34,
                  padding: "0 12px",
                  borderRadius: 10,
                  border: "1px dashed #6F7A8F",
                  background: "#F8FAFC",
                  color: "#1F2937",
                  fontWeight: 700,
                  cursor: "pointer",
                }}
              >
                + Add hindrance row
              </button>
            </div>
            <div style={styles.routeLabel}>Additional Considerations</div>
            <div style={{ display: "grid", gap: 8 }}>
              {considerations.map((c, i) => (
                <div
                  key={i}
                  style={{ display: "grid", gridTemplateColumns: "24px 1fr 36px", gap: 8, alignItems: "start" }}
                >
                  <div style={{ paddingTop: 10, fontWeight: 900, color: "#344054" }}>{i + 1}.</div>
                  <textarea
                    value={c}
                    onChange={(e) => setConsid(i, e.target.value)}
                    placeholder="e.g. Regulatory Compliance: Confirm all permits and compliance..."
                    style={{ ...wzArea, minHeight: 54 }}
                  />
                  <button
                    type="button"
                    onClick={() => rmConsid(i)}
                    title="Remove"
                    style={{
                      height: 40,
                      width: 36,
                      borderRadius: 10,
                      border: "1px solid #E4E7EC",
                      background: "#fff",
                      color: "#B91C2A",
                      fontSize: 20,
                      cursor: "pointer",
                    }}
                  >
                    ×
                  </button>
                </div>
              ))}
              <button
                type="button"
                onClick={addConsid}
                style={{
                  alignSelf: "start",
                  height: 34,
                  padding: "0 12px",
                  borderRadius: 10,
                  border: "1px dashed #6F7A8F",
                  background: "#F8FAFC",
                  color: "#1F2937",
                  fontWeight: 700,
                  cursor: "pointer",
                }}
              >
                + Add consideration
              </button>
            </div>
          </div>
        )}

        {/* ===== STEP 5 · Stage Summary image (optional, replaces the auto table) ===== */}
        {step === 4 && (
          <div style={{ display: "grid", gap: 12 }}>
            <div style={styles.routeLabel}>Stage Summary</div>
            <div style={styles.modalNote}>
              By default the report builds the Stage Summary table automatically (category / count / %).
              If you have a <b>pie chart image</b> made elsewhere, upload it here and it will be used
              <b> instead of</b> the table.
            </div>
            <div style={wzFieldLabel}>
              Stage Summary image (optional — e.g. a pie chart)
              <input
                type="file"
                accept="image/*"
                onChange={(e) => {
                  setStageImageFile(e.target.files?.[0] || null);
                  setStageImageCleared(false);
                }}
                style={{ fontWeight: 600 }}
              />
            </div>
            {(stageImageFile || stageImageUrl) && (
              <div style={{ display: "grid", gap: 6 }}>
                <div style={styles.modalNote}>
                  {stageImageFile
                    ? `Selected: ${stageImageFile.name}`
                    : "An image is saved — it will replace the auto table."}
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setStageImageFile(null);
                    setStageImageUrl("");
                    setStageImageCleared(true);
                  }}
                  style={{
                    alignSelf: "start",
                    height: 34,
                    padding: "0 12px",
                    borderRadius: 10,
                    border: "1px solid #E4E7EC",
                    background: "#fff",
                    color: "#B91C2A",
                    fontWeight: 700,
                    cursor: "pointer",
                  }}
                >
                  Remove image (use the auto table)
                </button>
              </div>
            )}
          </div>
        )}

        {/* ===== STEP 6 · Conclusion (locked, From→To only) ===== */}
        {step === 5 && (
          <div style={{ display: "grid", gap: 8 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
              <div style={styles.routeLabel}>Conclusion &amp; Certification (editable)</div>
              <button
                type="button"
                onClick={() => {
                  // Regenerate the standard wording for the current From→To and
                  // drop any edits. Remount the box (key) so it shows fresh text.
                  const fresh = buildStandardConclusionHtml(fromLabel, toLabel);
                  setConclusionHtml(fresh);
                  setConclusionTouched(false);
                  if (conclusionRef.current) conclusionRef.current.innerHTML = fresh;
                }}
                style={{
                  padding: "7px 12px",
                  borderRadius: 10,
                  border: "1px solid #E5E7EB",
                  background: "#fff",
                  color: "#475467",
                  fontWeight: 800,
                  fontSize: 12,
                  cursor: "pointer",
                }}
                title="Replace with the standard certification text for the current From → To"
              >
                ↺ Reset to standard text
              </button>
            </div>
            <div style={styles.modalNote}>
              Starts from the standard RACE certification (auto-filled with{" "}
              <b>{fromLabel || "[From]"} → {toLabel || "[To]"}</b>). <b>Edit it like a Word
              document</b> — select text and use the buttons below for bold, italic,
              underline, lists and alignment. Everything on this toolbar comes out the
              same way in the Word and PDF report.
            </div>

            {/* Word-style toolbar. Every button here is formatting the export
                renders, so what you see is what the report gets. */}
            <div
              style={{
                display: "flex",
                flexWrap: "wrap",
                gap: 4,
                alignItems: "center",
                border: "1px solid #D0D5DD",
                borderBottom: "none",
                borderRadius: "16px 16px 0 0",
                // The step is a grid with gap 8; pull the toolbar flush onto the box.
                marginBottom: -8,
                background: "#F9FAFB",
                padding: "7px 10px",
              }}
            >
              {CONCLUSION_TOOLS.map((t, i) =>
                "sep" in t ? (
                  <span
                    key={`sep${i}`}
                    style={{ width: 1, alignSelf: "stretch", background: "#E5E7EB", margin: "0 5px" }}
                  />
                ) : (
                  <button
                    key={`${t.cmd}-${t.value || ""}`}
                    type="button"
                    title={t.title}
                    aria-label={t.title}
                    // onMouseDown + preventDefault: a plain onClick would move
                    // focus to the button first and the browser would drop the
                    // text selection the command is supposed to act on.
                    onMouseDown={(e) => {
                      e.preventDefault();
                      runConclusionCmd(t.cmd, t.value, t.css);
                    }}
                    style={{
                      minWidth: 32,
                      padding: "4px 8px",
                      borderRadius: 8,
                      border: "1px solid #E5E7EB",
                      // The highlighter button wears its own colour.
                      background: t.style === "hi" ? "#FEF08A" : "#fff",
                      color: "#344054",
                      fontSize: 13,
                      fontWeight: t.style === "b" ? 900 : 700,
                      fontStyle: t.style === "i" ? "italic" : "normal",
                      textDecoration:
                        t.style === "u"
                          ? "underline"
                          : t.style === "s"
                            ? "line-through"
                            : "none",
                      cursor: "pointer",
                      lineHeight: 1.4,
                    }}
                  >
                    {t.label}
                  </button>
                )
              )}
              <span
                style={{ width: 1, alignSelf: "stretch", background: "#E5E7EB", margin: "0 5px" }}
              />
              {/* Tables. execCommand cannot make one, so these act on the box's
                  own HTML - see insertConclusionTable and the helpers with it. */}
              {CONCLUSION_TABLE_TOOLS.map((t) => (
                <button
                  key={t.label}
                  type="button"
                  title={t.title}
                  aria-label={t.title}
                  // Same as the buttons above: keep the cursor where it is, or
                  // the command has no cell to act on.
                  onMouseDown={(e) => {
                    e.preventDefault();
                    t.run();
                  }}
                  style={{
                    minWidth: 32,
                    padding: "4px 8px",
                    borderRadius: 8,
                    border: "1px solid " + (t.danger ? "#FDA29B" : "#E5E7EB"),
                    background: t.danger ? "#FEF3F2" : "#fff",
                    color: t.danger ? "#B42318" : "#344054",
                    fontSize: 13,
                    fontWeight: 700,
                    cursor: "pointer",
                    lineHeight: 1.4,
                    whiteSpace: "nowrap",
                  }}
                >
                  {t.label}
                </button>
              ))}
              <span
                style={{ width: 1, alignSelf: "stretch", background: "#E5E7EB", margin: "0 5px" }}
              />
              <button
                type="button"
                onClick={() => conclusionImgInputRef.current?.click()}
                disabled={conclusionImgBusy}
                title="Put a picture in the conclusion (optional)"
                style={{
                  padding: "4px 10px",
                  borderRadius: 8,
                  border: "1px solid #E5E7EB",
                  background: "#fff",
                  color: "#344054",
                  fontSize: 13,
                  fontWeight: 700,
                  cursor: conclusionImgBusy ? "wait" : "pointer",
                  lineHeight: 1.4,
                }}
              >
                {conclusionImgBusy ? "Uploading…" : "🖼 Image"}
              </button>
            </div>
            <input
              ref={conclusionImgInputRef}
              type="file"
              accept="image/png,image/jpeg,image/gif,image/bmp,image/webp"
              style={{ display: "none" }}
              onChange={(e) => addConclusionImage(e.target.files?.[0] || null)}
            />
            <div
              ref={conclusionRef}
              contentEditable
              suppressContentEditableWarning
              onInput={() => {
                if (!conclusionTouched) setConclusionTouched(true);
              }}
              onBlur={(e) => {
                // Capture edits into state so they survive leaving this step
                // (the box unmounts) and are available when saving from Review.
                setConclusionHtml((e.currentTarget as HTMLDivElement).innerHTML);
              }}
              style={{
                border: "1px solid #D0D5DD",
                borderRadius: "0 0 16px 16px",
                background: "#fff",
                padding: 16,
                maxHeight: 360,
                minHeight: 200,
                overflow: "auto",
                fontSize: 13,
                lineHeight: 1.5,
                color: "#1F2937",
                outline: "none",
              }}
              dangerouslySetInnerHTML={{ __html: conclusionHtml }}
            />
          </div>
        )}

        {/* ===== STEP 7 · Review & Save ===== */}
        {step === 6 && (
          <div style={{ display: "grid", gap: 10 }}>
            <div style={styles.routeLabel}>Review</div>
            <div
              style={{
                border: "1px solid #EAECF0",
                borderRadius: 14,
                padding: 14,
                background: "#F9FAFB",
                display: "grid",
                gap: 8,
                fontWeight: 800,
                color: "#344054",
                fontSize: 13,
              }}
            >
              <div>🧭 <b>From:</b> {fromLabel || <span style={{ color: "#B42318" }}>not set</span>}</div>
              <div>🏁 <b>To:</b> {toLabel || <span style={{ color: "#B42318" }}>not set</span>}</div>
              <div>🗺 <b>Map:</b> {uploadedMapFile ? uploadedMapFile.name : existingMapUrl ? "kept (already uploaded)" : <span style={{ color: "#B42318" }}>none</span>}</div>
              <div>📐 <b>Diagrams:</b> {gaFiles.length + existingGaImages.length} file(s)</div>
              <div>📝 <b>Objective:</b> {objective?.trim() ? "set" : "empty"}</div>
              <div>📄 <b>Conclusion:</b> {conclusionTouched ? "edited" : "standard (auto-filled with From → To)"}</div>
            </div>
            <div style={styles.modalNote}>Press <b>Save</b> to store this setup. Export opens automatically.</div>
          </div>
        )}

        <div style={styles.modalActions}>
          <button style={styles.btnGhost} onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <div style={{ display: "flex", gap: 10, marginLeft: "auto" }}>
            {step > 0 && (
              <button
                type="button"
                style={styles.btnGhost}
                onClick={() => setStep((s) => Math.max(0, s - 1))}
                disabled={saving}
              >
                ← Back
              </button>
            )}
            {step < WIZARD_STEPS.length - 1 ? (
              <button
                type="button"
                style={styles.btnPrimary}
                onClick={() => setStep((s) => Math.min(WIZARD_STEPS.length - 1, s + 1))}
                disabled={saving}
              >
                Next →
              </button>
            ) : (
              <button style={styles.btnPrimary} onClick={saveAll} disabled={saving}>
                {saving ? "Saving..." : "Save GA Drawing"}
              </button>
            )}
          </div>
        </div>

        <div style={styles.modalNote}>
          {false
            ? "Tip: set Start (From) and End (To) — they auto-fill the Conclusion. You can still continue without them."
            : step < WIZARD_STEPS.length - 1
              ? `Step ${step + 1} of ${WIZARD_STEPS.length} — ${WIZARD_STEPS[step]}.`
              : "After saving, Export will open automatically."}
        </div>
      </div>
    </div>
  );
}

/** ✅ Manual points modal that writes to report_path_points (lat,lon per line) */
function ManualPointsModal({
  reportId,
  onClose,
  onSave,
}: {
  reportId: string;
  onClose: () => void;
  onSave: (text: string) => void | Promise<void>;
}) {
  const [text, setText] = useState("");
  const [saving, setSaving] = useState(false);

  const submit = async () => {
    setSaving(true);
    try {
      await onSave(text);
    } finally {
      setSaving(false);
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div
        style={{ ...styles.modalCard, width: "min(720px, 96vw)" }}
        onMouseDown={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Manual points"
      >
        <div style={styles.modalTitle}>Add Points (Manual)</div>

        <div style={styles.modalHint}>
          Enter points as <b>lat,lon</b> (one per line). Example:
          <div style={{ marginTop: 6, fontFamily: "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace" }}>
            12.9716,77.5946<br />
            12.9719,77.5952<br />
            12.9723,77.5960
          </div>
        </div>

        <textarea
          value={text}
          onChange={(e) => setText(e.target.value)}
          placeholder="lat,lon (one per line)"
          style={{
            width: "100%",
            minHeight: 180,
            borderRadius: 14,
            border: "1px solid #D0D5DD",
            padding: "12px 12px",
            fontSize: 14,
            fontWeight: 700,
            outline: "none",
            resize: "vertical",
          }}
        />

        <div style={styles.modalActions}>
          <button style={styles.btnGhost} onClick={onClose} disabled={saving}>
            Cancel
          </button>
          <button style={styles.btnPrimary} onClick={submit} disabled={saving}>
            {saving ? "Saving..." : "Save Points"}
          </button>
        </div>

        <div style={styles.modalNote}>
          Saved to <b>report_path_points</b> for report: <span style={{ fontWeight: 900 }}>{reportId.slice(0, 8)}...</span>
        </div>
      </div>
    </div>
  );
}

/** Tone colours shared by the difficulty (green / yellow / red) and the
 *  summary-risk (low / medium / high) dropdowns. */
const PILL_TONES: Record<string, { bg: string; fg: string }> = {
  green: { bg: "#EAFBF0", fg: "#067647" },
  yellow: { bg: "#FFFBEB", fg: "#92400E" },
  red: { bg: "#FEF2F2", fg: "#B42318" },
  low: { bg: "#EAFBF0", fg: "#067647" },
  medium: { bg: "#FFFBEB", fg: "#92400E" },
  high: { bg: "#FEF2F2", fg: "#B42318" },
};

/**
 * The compact coloured dropdown used for difficulty and risk.
 *
 * The arrow is drawn into the control rather than left to the browser.
 * Chrome's own arrow is grey, sits hard against the border and gets clipped
 * in a narrow table cell, so the control read as a plain coloured label and
 * nobody could tell it was a dropdown. Room is reserved for the arrow on the
 * right, and it takes the same colour as the text.
 */
const pillSelect = (
  value: string,
  o: {
    height: number;
    fontSize: number;
    minWidth?: number;
    idleBg: string;
    idleFg: string;
    border?: string;
  }
): React.CSSProperties => {
  const tone = PILL_TONES[value] || { bg: o.idleBg, fg: o.idleFg };
  const big = o.height >= 36;
  const arrow = encodeURIComponent(
    `<svg xmlns="http://www.w3.org/2000/svg" width="12" height="8" viewBox="0 0 12 8"><path d="M1 1.6 6 6.4 11 1.6" fill="none" stroke="${tone.fg}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/></svg>`
  );
  return {
    height: o.height,
    minWidth: o.minWidth,
    borderRadius: 10,
    border: o.border || "1px solid #EAECF0",
    padding: big ? "0 30px 0 12px" : "0 26px 0 10px",
    fontWeight: 800,
    fontSize: o.fontSize,
    backgroundColor: tone.bg,
    color: tone.fg,
    outline: "none",
    cursor: "pointer",
    appearance: "none",
    WebkitAppearance: "none",
    MozAppearance: "none",
    backgroundImage: `url("data:image/svg+xml,${arrow}")`,
    backgroundRepeat: "no-repeat",
    backgroundPosition: big ? "right 11px center" : "right 9px center",
    backgroundSize: "11px 7px",
  };
};

const locStyles: Record<string, React.CSSProperties> = {
  circle: { width: 12, height: 12, borderRadius: 999, border: "2px solid #111", background: "#fff" },
  dots: {
    width: 2,
    height: 18,
    borderRadius: 2,
    background: "repeating-linear-gradient(to bottom, #111 0 3px, transparent 3px 7px)",
  },
  pin: { fontSize: 18, lineHeight: "18px", color: "#B42318" },
};

// ✅ keep your existing styles object EXACTLY as-is below (unchanged)
const styles: Record<string, React.CSSProperties> = {
  containerFluid: { background: "#F7F8FA", minHeight: "100vh", padding: "18px 18px" },
  pageInner: {
    width: "100%",
    margin: 0,
    display: "grid",
    gap: 14,
    fontFamily: "system-ui, -apple-system, Segoe UI, Roboto, Arial, sans-serif",
  },

  headerCard: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 18,
    padding: 16,
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: 14,
    flexWrap: "wrap",
  },
  backLink: { textDecoration: "none", color: "#344054", fontWeight: 800, fontSize: 13 },
  title: { fontSize: 22, fontWeight: 900, color: "#101828", lineHeight: 1.2 },
  metaRow: { display: "flex", gap: 8, flexWrap: "wrap", marginTop: 2 },
  pill: {
    fontSize: 12,
    fontWeight: 800,
    color: "#475467",
    background: "#F2F4F7",
    border: "1px solid #EAECF0",
    borderRadius: 999,
    padding: "6px 10px",
  },

  actions: { display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" },
  btnPrimary: {
    padding: "10px 12px",
    borderRadius: 12,
    border: "1px solid #111",
    background: "#111",
    color: "#fff",
    cursor: "pointer",
    fontWeight: 900,
    fontSize: 13,
    height: 40,
    whiteSpace: "nowrap",
  },
  btnGhost: {
    padding: "10px 12px",
    borderRadius: 12,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 900,
    fontSize: 13,
    color: "#344054",
    height: 40,
    whiteSpace: "nowrap",
  },

  select: {
    height: 40,
    borderRadius: 12,
    border: "1px solid #EAECF0",
    padding: "0 10px",
    fontWeight: 900,
    color: "#101828",
    background: "#fff",
    minWidth: 180,
  },

  card: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 18,
    padding: 14,
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
  },
  cardHeader: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "baseline",
    gap: 10,
    marginBottom: 10,
  },
  cardTitle: { fontSize: 14, fontWeight: 900, color: "#101828" },
  cardHint: { fontSize: 12, fontWeight: 800, color: "#667085" },

  controlsRow: { display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" },
  input: {
    flex: 1,
    minWidth: 220,
    padding: "12px 14px",
    borderRadius: 12,
    border: "1px solid #EAECF0",
    outline: "none",
    fontSize: 14,
    background: "#fff",
  },
  inputClearBtn: {
    position: "absolute",
    right: 8,
    top: "50%",
    transform: "translateY(-50%)",
    width: 28,
    height: 28,
    borderRadius: 10,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 900,
    color: "#667085",
    lineHeight: "26px",
  },

  stateCard: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 18,
    padding: 18,
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
  },

  tableCard: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 18,
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
    overflow: "hidden",
  },
  tableWrapNoScroll: { width: "100%", overflowX: "hidden" },
  table: { width: "100%", borderCollapse: "separate", borderSpacing: 0, tableLayout: "fixed" },
  th: {
    textAlign: "left",
    fontSize: 12,
    letterSpacing: 0.2,
    fontWeight: 900,
    color: "#475467",
    background: "#F9FAFB",
    borderBottom: "1px solid #EAECF0",
    padding: "12px 12px",
    position: "sticky",
    top: 0,
    zIndex: 1,
    whiteSpace: "nowrap",
  },
  td: {
    padding: "12px 12px",
    borderBottom: "1px solid #F2F4F7",
    verticalAlign: "top",
    fontSize: 13,
    color: "#101828",
    overflow: "hidden",
  },
  catTitle: { fontWeight: 900, fontSize: 13, color: "#101828" },
  descCell: { color: "#475467", lineHeight: 1.45, fontWeight: 700, whiteSpace: "normal", wordBreak: "break-word" },
  subtle: { fontSize: 12, fontWeight: 800, color: "#667085" },
  mutedWrap: { fontSize: 12, fontWeight: 800, color: "#667085", whiteSpace: "normal", wordBreak: "break-word" },
  codePillWrap: {
    display: "inline-block",
    fontSize: 12,
    fontWeight: 900,
    color: "#344054",
    background: "#F2F4F7",
    border: "1px solid #EAECF0",
    borderRadius: 999,
    padding: "6px 10px",
    whiteSpace: "nowrap",
  },
  btnOpen: {
    textDecoration: "none",
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    padding: "5px 9px",
    borderRadius: 9,
    border: "1px solid #B2DDFF",
    background: "#EFF8FF",
    color: "#175CD3",
    fontWeight: 900,
    fontSize: 11,
    height: 30,
    whiteSpace: "nowrap",
  },

  // menus
  menu: {
    position: "absolute",
    top: "calc(100% + 8px)",
    right: 0,
    width: 220,
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 14,
    boxShadow: "0 12px 32px rgba(16,24,40,0.12)",
    padding: 6,
    zIndex: 50,
  },
  menuItem: {
    width: "100%",
    textAlign: "left",
    padding: "10px 10px",
    borderRadius: 12,
    border: "none",
    background: "transparent",
    cursor: "pointer",
    fontWeight: 900,
    fontSize: 13,
    color: "#101828",
  },

  // modal
  modalOverlay: {
    position: "fixed",
    inset: 0,
    background: "rgba(16,24,40,0.45)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    padding: 14,
    zIndex: 9999,
  },
  modalCard: {
    width: "min(520px, 96vw)",
    background: "#fff",
    borderRadius: 18,
    border: "1px solid #EAECF0",
    boxShadow: "0 20px 60px rgba(16,24,40,0.25)",
    padding: 16,
    display: "grid",
    gap: 10,
    // Tall content (e.g. many photos picked in the Edit/Add report modals)
    // must scroll inside the card instead of overflowing the screen.
    maxHeight: "90vh",
    overflowY: "auto",
  },
  modalTitle: { fontSize: 16, fontWeight: 950, color: "#101828" },
  modalHint: { fontSize: 12, fontWeight: 800, color: "#667085", lineHeight: 1.35 },
  modalActions: { display: "flex", justifyContent: "flex-end", gap: 10, marginTop: 6 },
  modalNote: { fontSize: 12, fontWeight: 750, color: "#667085" },

  exportGrid: { display: "grid", gridTemplateColumns: "160px 1fr", gap: 10, alignItems: "start", marginTop: 6 },
  routeLabel: { fontSize: 12, fontWeight: 900, color: "#475467" },

  radioRow: {
    display: "flex",
    gap: 10,
    alignItems: "flex-start",
    padding: "10px 10px",
    borderRadius: 14,
    border: "1px solid #EAECF0",
    background: "#fff",
    cursor: "pointer",
  },
  radioTitle: { fontWeight: 950, color: "#101828", fontSize: 13 },
  radioSub: { fontWeight: 800, color: "#667085", fontSize: 12, marginTop: 2 },

  progressBarOuter: {
    height: 10,
    borderRadius: 999,
    background: "#F2F4F7",
    border: "1px solid #EAECF0",
    overflow: "hidden",
    marginTop: 6,
  },
  progressBarInner: {
    height: "100%",
    width: "65%",
    borderRadius: 999,
    background: "#111",
    animation: "pulse 1.1s ease-in-out infinite",
  },
};
