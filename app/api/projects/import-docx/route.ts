/* eslint-disable @typescript-eslint/no-explicit-any */
// Import an OLD survey report .docx and turn it into a new website project:
// one report per observation point (coords, KM, location, category,
// observation, remarks) plus the road photos uploaded to S3. Reuses the same
// tables the rest of the app reads, so an imported project behaves exactly
// like a normally-created one and can be reviewed/edited in the grid.
import { promises as fsp } from "fs";
import {
  startImportJob,
  noteImportStage,
  finishImportJob,
  failImportJob,
  getImportJob,
} from "../../../../lib/importJobs";
import path from "path";
import { v4 as uuidv4 } from "uuid";
import pool from "../../../../lib/db";
import { requireAuth } from "../../../../lib/auth";
import { parseSurveyReport } from "../../../../lib/docxReportImport";
import { parsePdfReport } from "../../../../lib/pdfReportImport";
import { renderAnnotatedPhotos } from "../../../../lib/docxRenderAnnotated";
import { uploadBufferToS3 } from "../../../../lib/s3";
import { logActivity } from "../../../../lib/activityLog";
import { ensureSourceColumn } from "../../../../lib/projects-trash";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";
export const maxDuration = 300;

async function columnsOf(table: string): Promise<Set<string>> {
  const [rows] = await pool.query(`SHOW COLUMNS FROM ${table}`);
  return new Set(
    (Array.isArray(rows) ? rows : []).map((r) => String((r as any)?.Field || "").toLowerCase())
  );
}

// Insert only the columns that actually exist on this install.
async function insertRow(table: string, payload: Record<string, unknown>, cols: Set<string>) {
  const keys = Object.keys(payload).filter((k) => cols.has(k.toLowerCase()));
  if (!keys.length) return;
  const placeholders = keys.map(() => "?").join(", ");
  await pool.query(
    `INSERT INTO ${table} (${keys.join(", ")}) VALUES (${placeholders})`,
    keys.map((k) => payload[k])
  );
}

function projectNameFromFile(fileName: string): string {
  return (
    fileName
      .replace(/\.[^.]+$/, "")
      .replace(/detail(?:ed)?\s*(survey\s*)?report/i, "")
      .replace(/route\s*sou?rvey\s*report/i, "")
      .replace(/-all-\d+/i, "")
      .replace(/\(\s*\d+\s*\)/g, "")
      .replace(/[_]+/g, " ")
      .replace(/\s{2,}/g, " ")
      .trim() || "Imported report"
  );
}

function contentTypeFor(name: string): string {
  const ext = (name.split(".").pop() || "").toLowerCase();
  if (ext === "png") return "image/png";
  if (ext === "webp") return "image/webp";
  if (ext === "gif") return "image/gif";
  return "image/jpeg";
}

// Save a photo to public/uploads so Next.js serves it at /uploads/... . Used as
// a fallback when S3 is not configured (e.g. local dev with placeholder keys)
// or when the S3 upload fails, so the imported report still shows its images.
async function saveBufferLocally(key: string, body: Buffer): Promise<string> {
  const rel = key.replace(/^\/+/, "");
  const dest = path.join(process.cwd(), "public", "uploads", rel);
  await fsp.mkdir(path.dirname(dest), { recursive: true });
  await fsp.writeFile(dest, body);
  return `/uploads/${rel}`;
}

// Try S3 first; if it isn't configured or fails, keep the image locally.
async function storePhoto(
  key: string,
  body: Buffer,
  contentType: string
): Promise<{ url: string; local: boolean }> {
  try {
    const { url } = await uploadBufferToS3({ key, body, contentType });
    return { url, local: false };
  } catch (err) {
    console.error("[import-docx] S3 upload failed, saving locally:", key, (err as any)?.message);
    const url = await saveBufferLocally(key, body);
    return { url, local: true };
  }
}

export async function POST(request: Request) {
  try {
    const authUser = requireAuth(request);

    const form = await request.formData();
    const file = form.get("file");
    if (!(file instanceof File)) {
      return Response.json({ error: "Upload a .docx, .pptx or .pdf file in the 'file' field" }, { status: 400 });
    }
    if (!/\.(docx|pptx|pdf)$/i.test(file.name)) {
      return Response.json({ error: "Only .docx, .pptx or .pdf files are supported" }, { status: 400 });
    }
    const reportDateRaw = String(form.get("reportDate") || "").trim();
    const buffer = Buffer.from(await file.arrayBuffer());
    const fileName = file.name;

    // A 1000-page report takes far longer to rebuild than any one request may
    // last: nginx cuts a request off after ten minutes and a browser gives up
    // sooner, which is why a big import looked like it hung. The upload now
    // answers straight away with a ticket; the work carries on behind it and
    // the page follows it through GET ?jobId=... below.
    const jobId = startImportJob(fileName);
    void runImport({ buffer, fileName, reportDateRaw, authUser, request, jobId }).then(
      (result) => finishImportJob(jobId, result),
      (err) => failImportJob(jobId, err)
    );
    return Response.json({ ok: true, jobId, fileName }, { status: 202 });
  } catch (error: any) {
    if (error?.message === "Unauthorized") {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/projects/import-docx] could not start:", error);
    return Response.json(
      { error: "Failed to start the import", detail: error?.message || String(error) },
      { status: 500 }
    );
  }
}

/** How far along an import is. The page asks for this every couple of seconds. */
export async function GET(request: Request) {
  try {
    requireAuth(request);
  } catch {
    return Response.json({ error: "Unauthorized" }, { status: 401 });
  }
  const jobId = String(new URL(request.url).searchParams.get("jobId") || "").trim();
  const job = getImportJob(jobId);
  if (!job) return Response.json({ error: "That import is no longer being tracked" }, { status: 404 });
  return Response.json(job);
}

async function runImport(args: {
  buffer: Buffer;
  fileName: string;
  reportDateRaw: string;
  authUser: any;
  request: Request;
  jobId: string;
}) {
  const { buffer, fileName, reportDateRaw, authUser, request, jobId } = args;
  const file = { name: fileName };
  const isPdf = /\.pdf$/i.test(fileName);

  // Report date/time entered at import: the date the SURVEY was done.
  // Written to created_at on the POINTS only, so each point carries the
  // real survey date rather than the day the file was imported.
  // Deliberately NOT applied to the project row - see the insert below.
  // Defaults the time to 09:00 if none given.
  let importCreatedAt: string | null = null;
  {
    const m = reportDateRaw.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/);
    if (m) {
      importCreatedAt = `${m[1]}-${m[2]}-${m[3]} ${m[4] || "09"}:${m[5] || "00"}:00`;
    }
  }
  const createdAtField = importCreatedAt ? { created_at: importCreatedAt } : {};
  try {

    // Keep the raw uploaded file so server-side render tests / the
    // annotation-render step can run against it without needing scp. Overwritten
    // each import; best-effort so it never affects the import.
    try {
      await fsp.writeFile(isPdf ? "/tmp/lbi-last-import.pdf" : "/tmp/lbi-last-import.docx", buffer);
    } catch (err) {
      console.warn("[import-docx] could not stash raw upload to /tmp (non-fatal):", err);
    }

    // PDF reports are parsed with pdfjs (text + embedded photos); Word/PPT with
    // the zip-based parser. Both return the SAME shape, so everything below is
    // identical.
    const { points, frontImages, objective, getPhoto } = isPdf
      ? await parsePdfReport(buffer)
      : parseSurveyReport(buffer, file.name);
    if (!points.length) {
      throw new Error(
        isPdf
          ? "No survey points found in this PDF. It may be a scanned/image-only PDF, or use a layout we can't read yet."
          : "No survey points found in this file. Is it the table-style report?"
      );
    }
    noteImportStage(jobId, `Found ${points.length} points`);

    // Render photos that have drawings EXACTLY as Word shows them (every line,
    // freehand included), using LibreOffice when it's available on the server.
    // Any photo not rendered here falls back to getPhoto (clean photo + the
    // vector-drawn overlay). Never fatal to the import.
    let renderedPhotos = new Map<string, Buffer>();
    noteImportStage(jobId, "Rebuilding photos that have drawings on them");
    if (/\.docx$/i.test(file.name)) {
      try {
        renderedPhotos = await renderAnnotatedPhotos(buffer);
        if (renderedPhotos.size) {
          console.log(`[import-docx] LibreOffice rendered ${renderedPhotos.size} annotated photo(s) exactly.`);
        }
      } catch (err) {
        console.warn("[import-docx] annotated-photo render unavailable, using fallback:", err);
      }
    }
    // A photo's bytes: the exact LibreOffice render if we have it, else the
    // extracted photo with the vector overlay drawn on.
    const photoBytes = async (zipPath: string): Promise<Buffer | null> => {
      const r = renderedPhotos.get(zipPath);
      if (r) return r;
      return getPhoto(zipPath);
    };

    // Make sure the `source` column exists BEFORE reading the column list, so
    // the project's source="imported" marker is actually saved (otherwise it is
    // silently dropped and the import shows as "App survey" on the list).
    await ensureSourceColumn();
    const projectCols = await columnsOf("projects");
    const reportCols = await columnsOf("reports");
    const photoCols = await columnsOf("report_photos");

    // 1) Create the project (named from the file).
    const projectId = uuidv4();
    const projectName = projectNameFromFile(file.name);
    await insertRow(
      "projects",
      {
        id: projectId,
        name: projectName,
        description: `Imported from ${file.name}`,
        status: "active",
        source: "imported",
        created_by: authUser.id,
        last_modified_by: authUser.id,
        user_id: authUser.id,
        // NOT ...createdAtField. The date typed at import is the date the
        // SURVEY was done, and it belongs on the points. Putting it on the
        // project too overwrote the project’s own created_at, so the projects
        // list and the Finished page showed the old survey date instead of the
        // day the report was actually imported, and the import date was lost
        // for good.
      },
      projectCols
    );

    // 2) One report per point, + photos.
    let reportsCreated = 0;
    let photosUploaded = 0;
    let photosFailed = 0;
    let photosLocal = 0;
    let sortOrder = 10;

    for (const p of points) {
      const reportId = uuidv4();
      // Parse the point's own KM. A blank/absent KM must stay NULL (NOT 0 —
      // Number("") is 0), so points without a surveyed KM don't all collapse to
      // kilometre zero and break the chainage order.
      const kmStr = String(p.km ?? "").replace(/[^\d.]/g, "");
      const kmNum = kmStr === "" ? NaN : Number(kmStr);
      await insertRow(
        "reports",
        {
          id: reportId,
          user_id: authUser.id,
          created_by: authUser.id,
          project_id: projectId,
          category: p.category || "Report",
          description: p.observation || null,
          remarks_action: p.remarks || null,
          difficulty: p.difficulty || "green",
          status: "active",
          sort_order: sortOrder,
          point_key: p.point_key,
          latitude: p.latitude,
          longitude: p.longitude,
          loc_lat: p.latitude,
          loc_lon: p.longitude,
          resolved_location: p.location || null,
          location: p.location || null,
          kms: Number.isFinite(kmNum) ? kmNum : null,
          source: "imported",
          ...createdAtField,
        },
        reportCols
      );
      reportsCreated += 1;
      noteImportStage(jobId, "Saving points and photos", reportsCreated, points.length);
      sortOrder += 10;

      // Upload this point's photos.
      let photoIdx = 0;
      for (const zipPath of p.photoNames) {
        const bytes = await photoBytes(zipPath);
        if (!bytes || bytes.length < 1000) continue; // skip empties/icons that slipped through
        photoIdx += 1;
        const rendered = renderedPhotos.has(zipPath);
        // A LibreOffice-rendered photo is always PNG, so store it as .png with
        // the right content type regardless of the original file's extension.
        const rawBase = zipPath.split("/").pop() || `photo_${photoIdx}`;
        const base = rendered ? rawBase.replace(/\.[a-z0-9]+$/i, "") + ".png" : rawBase;
        const contentType = rendered ? "image/png" : contentTypeFor(base);
        const key = `reports/photos/imported/${projectId}/${reportId}/${p.point_key}_${photoIdx}_${base}`;
        try {
          const { url, local } = await storePhoto(key, bytes, contentType);
          await insertRow(
            "report_photos",
            {
              id: uuidv4(),
              report_id: reportId,
              url,
              file_name: base,
              point_key: p.point_key,
              image_key: `${p.point_key}.${photoIdx}`,
              user_id: authUser.id,
              include_in_export: 1,
              latitude: p.latitude,
              longitude: p.longitude,
              has_gps: p.latitude != null ? 1 : 0,
            },
            photoCols
          );
          photosUploaded += 1;
          if (local) photosLocal += 1;
        } catch (err) {
          console.error("[import-docx] photo save failed:", key, err);
          photosFailed += 1;
        }
      }
    }

    // 3) Front matter: route map + engineering drawings. The route map goes
    // into the project's route page (rendered in the export's route section);
    // the vehicle / turning-circle / flow-chart drawings become a single
    // leading "Route & Vehicle Drawings" report so they appear at the top of
    // the exported report. Wrapped so a failure here never fails the import.
    let routeMapSaved = false;
    let drawingsSaved = 0;
    try {
      const uploadFront = async (fi: { label: string; zipPath: string }) => {
        const bytes = await getPhoto(fi.zipPath);
        if (!bytes || bytes.length < 1000) return null; // skip tiny logos/icons
        const base = fi.zipPath.split("/").pop() || "image.png";
        const key = `reports/photos/imported/${projectId}/front/${fi.label.replace(/\s+/g, "_")}_${base}`;
        const { url } = await storePhoto(key, bytes, contentTypeFor(base));
        return { url, base };
      };

      const routeMap = frontImages.find((f) => /route\s*map/i.test(f.label));
      const drawings = frontImages.filter((f) => f !== routeMap);

      // Route map → project_route_pages (+ objective text when present).
      if (routeMap) {
        const up = await uploadFront(routeMap);
        if (up) {
          const routeCols = await columnsOf("project_route_pages");
          await insertRow(
            "project_route_pages",
            {
              id: uuidv4(),
              project_id: projectId,
              user_id: authUser.id,
              objective: objective || null,
              map_file_url: up.url,
            },
            routeCols
          );
          routeMapSaved = true;
        }
      }

      // Drawings → one leading report (sort_order 1, before the points which
      // start at 10) whose photos are the vehicle / turning-circle / flow-chart
      // images.
      if (drawings.length) {
        const drawReportId = uuidv4();
        await insertRow(
          "reports",
          {
            id: drawReportId,
            user_id: authUser.id,
            created_by: authUser.id,
            project_id: projectId,
            category: "Route & Vehicle Drawings",
            description: objective || "Vehicle and route drawings from the survey report.",
            difficulty: "green",
            status: "active",
            sort_order: 1,
            point_key: "0",
            source: "imported",
            ...createdAtField,
          },
          reportCols
        );
        reportsCreated += 1;
        let di = 0;
        for (const d of drawings) {
          const up = await uploadFront(d);
          if (!up) continue;
          di += 1;
          await insertRow(
            "report_photos",
            {
              id: uuidv4(),
              report_id: drawReportId,
              url: up.url,
              file_name: `${d.label}.${up.base.split(".").pop() || "png"}`,
              point_key: "0",
              image_key: `0.${di}`,
              user_id: authUser.id,
              include_in_export: 1,
            },
            photoCols
          );
          drawingsSaved += 1;
        }
      }
    } catch (err) {
      console.error("[import-docx] front-matter (route map / drawings) failed:", err);
    }

    await logActivity(request, {
      action: "import_docx",
      table: "projects",
      entityId: projectId,
      projectId,
      rowCount: reportsCreated,
      details: {
        file: file.name,
        points: points.length,
        photosUploaded,
        photosFailed,
        photosLocal,
        routeMapSaved,
        drawingsSaved,
      },
    });

    return {
      ok: true,
      projectId,
      projectName,
      pointsFound: points.length,
      reportsCreated,
      photosUploaded,
      photosFailed,
      photosLocal,
      routeMapSaved,
      drawingsSaved,
      withCoords: points.filter((p) => Number.isFinite(p.latitude) && Number.isFinite(p.longitude)).length,
    };
  } catch (error: any) {
    console.error("[api/projects/import-docx] import failed:", error);
    throw error;
  }
}
