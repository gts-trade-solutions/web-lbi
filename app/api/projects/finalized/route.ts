/* eslint-disable @typescript-eslint/no-explicit-any */
// Every project that has an uploaded finalized report, grouped by project, so
// the "Finished projects" page can list them all in one place. Static sibling
// of the [id] segment (like /api/projects/combine), so it never collides with
// /api/projects/<id>.
import pool from "../../../../lib/db";
import { requireAuth } from "../../../../lib/auth";
import { ensureStatusColumn } from "../../../../lib/projects-trash";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

export async function GET(request: Request) {
  try {
    requireAuth(request);

    // The table may not exist yet if nothing has been uploaded — create it so
    // the query returns cleanly instead of erroring.
    await pool.query(
      `CREATE TABLE IF NOT EXISTS project_files (
         id VARCHAR(64) NOT NULL PRIMARY KEY,
         project_id VARCHAR(64) NOT NULL,
         kind VARCHAR(32) NOT NULL DEFAULT 'finalized_report',
         file_name VARCHAR(255) NOT NULL,
         s3_key VARCHAR(512) NOT NULL,
         content_type VARCHAR(160) NULL,
         size_bytes BIGINT NULL,
         uploaded_by VARCHAR(64) NULL,
         created_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
         KEY idx_project (project_id)
       ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4`
    );

    const [rows] = await pool.query(
      `SELECT pf.id, pf.project_id, pf.file_name, pf.size_bytes, pf.created_at,
              p.name AS project_name, p.created_at AS project_created_at
         FROM project_files pf
         JOIN projects p ON p.id = pf.project_id
        WHERE pf.kind = 'finalized_report'
        ORDER BY pf.created_at DESC`
    );

    // mysql2 hands a DATETIME back as a JS Date, and String(date) reads
    // "Wed Mar 04 2026 08:15:00 GMT+0530 (India Standard Time)". Sorting
    // those as TEXT ordered the page by WEEKDAY NAME - every Friday before
    // every Monday before every Saturday - which is why the finished list
    // came out in no sensible order. Dates go out as ISO (which the browser
    // parses the same everywhere) and are compared as real moments.
    const whenMs = (v: unknown): number => {
      if (v instanceof Date) return v.getTime();
      if (v === null || typeof v === "undefined" || v === "") return 0;
      const t = Date.parse(String(v));
      return Number.isFinite(t) ? t : 0;
    };
    const isoOf = (v: unknown): string => {
      const ms = whenMs(v);
      return ms ? new Date(ms).toISOString() : "";
    };

    // uploadedAt is the NEWEST finalized file (the rows arrive newest
    // first, so it is the first one seen). projectCreatedAt is the project
    // itself, which is the only date a finished project with no uploaded
    // file has. The page shows one or the other and says which.
    const byProject = new Map<
      string,
      {
        projectId: string;
        projectName: string;
        files: any[];
        latest: string;
        finished: boolean;
        uploadedAt: string | null;
        projectCreatedAt: string | null;
      }
    >();
    for (const r of Array.isArray(rows) ? (rows as any[]) : []) {
      const pid = String(r.project_id);
      if (!byProject.has(pid)) {
        byProject.set(pid, {
          projectId: pid,
          projectName: String(r.project_name || "Untitled project"),
          files: [],
          latest: isoOf(r.created_at),
          finished: false,
          uploadedAt: isoOf(r.created_at) || null,
          projectCreatedAt: isoOf(r.project_created_at) || null,
        });
      }
      byProject.get(pid)!.files.push({
        id: r.id,
        fileName: r.file_name,
        size: Number(r.size_bytes || 0),
        createdAt: r.created_at,
      });
    }

    // Also include projects the user marked "finished" (which may have no
    // uploaded report), so they show up here and are hidden from the main list.
    try {
      await ensureStatusColumn();
      const [finRows] = await pool.query(
        `SELECT id, name, created_at FROM projects
          WHERE COALESCE(status,'active') = 'finished' AND deleted_at IS NULL`
      );
      for (const r of Array.isArray(finRows) ? (finRows as any[]) : []) {
        const pid = String(r.id);
        const existing = byProject.get(pid);
        if (existing) {
          existing.finished = true;
          if (!existing.projectCreatedAt && r.created_at) {
            existing.projectCreatedAt = isoOf(r.created_at) || null;
          }
        } else {
          byProject.set(pid, {
            projectId: pid,
            projectName: String(r.name || "Untitled project"),
            files: [],
            latest: isoOf(r.created_at),
            finished: true,
            uploadedAt: null,
            projectCreatedAt: isoOf(r.created_at) || null,
          });
        }
      }
    } catch (e) {
      console.warn("[api/projects/finalized] status merge skipped:", e);
    }

    // Most-recently-finalized projects first. Compared as real moments,
    // not as text (see whenMs above). A project with no usable date at all
    // sorts last, by name, instead of landing somewhere arbitrary.
    const projects = Array.from(byProject.values()).sort((a, b) => {
      const ta = whenMs(a.latest);
      const tb = whenMs(b.latest);
      if (ta !== tb) return tb - ta;
      return a.projectName.localeCompare(b.projectName);
    });

    return Response.json({ projects });
  } catch (error) {
    if ((error as { message?: string })?.message === "Unauthorized") {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/projects/finalized] GET error:", error);
    return Response.json({ error: "Failed to list finalized projects" }, { status: 500 });
  }
}
