import pool from "../../../../lib/db";
import { requireAuth } from "../../../../lib/auth";
import { logActivity } from "../../../../lib/activityLog";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

type DbColumnRow = { Field?: string };
type Ctx = { params: { id: string } };

async function getColumns() {
  const [rows] = await pool.query("SHOW COLUMNS FROM reports");
  return new Set(
    (Array.isArray(rows) ? rows : []).map((r) =>
      String((r as DbColumnRow).Field || "").toLowerCase()
    )
  );
}

function unauthorized(error: unknown) {
  return (error as { message?: string })?.message === "Unauthorized";
}

export async function GET(request: Request, context: Ctx) {
  try {
    requireAuth(request);
    const reportId = String(context.params?.id || "").trim();
    if (!reportId) return Response.json({ error: "Report id is required" }, { status: 400 });

    const [rows] = await pool.query("SELECT * FROM reports WHERE id = ? LIMIT 1", [reportId]);
    const report = Array.isArray(rows) && rows.length ? rows[0] : null;
    if (!report) return Response.json({ error: "Report not found" }, { status: 404 });
    return Response.json({ report });
  } catch (error) {
    if (unauthorized(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/reports/:id] GET error:", error);
    return Response.json({ error: "Failed to fetch report" }, { status: 500 });
  }
}

export async function PUT(request: Request, context: Ctx) {
  try {
    requireAuth(request);
    const reportId = String(context.params?.id || "").trim();
    if (!reportId) return Response.json({ error: "Report id is required" }, { status: 400 });

    const body = await request.json().catch(() => ({} as any));
    const cols = await getColumns();

    // Self-healing summary_risk column — the per-point Low/Medium/High
    // override for the Summary report's Score column. Migration-free, same
    // on-demand ALTER pattern as the other optional columns.
    if (Object.prototype.hasOwnProperty.call(body, "summary_risk")) {
      if (!cols.has("summary_risk")) {
        try {
          await pool.query("ALTER TABLE reports ADD COLUMN summary_risk VARCHAR(10) NULL");
          cols.add("summary_risk");
          console.log("[api/reports/:id] added reports.summary_risk column");
        } catch (e) {
          console.error("[api/reports/:id] summary_risk ALTER failed:", e);
        }
      }
      const v = String(body.summary_risk || "").toLowerCase().trim();
      body.summary_risk = v === "low" || v === "medium" || v === "high" ? v : null;
    }

    // Self-healing pinned column. A pin marks a point for the Summary
    // report, and it used to live in the browser's localStorage — so one
    // surveyor's pins were invisible to everyone else, and vanished when
    // they cleared their browser. It belongs on the report.
    if (Object.prototype.hasOwnProperty.call(body, "pinned")) {
      if (!cols.has("pinned")) {
        try {
          await pool.query(
            "ALTER TABLE reports ADD COLUMN pinned TINYINT(1) NOT NULL DEFAULT 0"
          );
          cols.add("pinned");
          console.log("[api/reports/:id] added reports.pinned column");
        } catch (e) {
          console.error("[api/reports/:id] pinned ALTER failed:", e);
        }
      }
      body.pinned = body.pinned ? 1 : 0;
    }

    // Self-healing location column. The points grid lets the user correct
    // the place name the report prints in its LOCATION cell; on a schema
    // that never had the column, add it rather than silently dropping the
    // edit. Same on-demand ALTER pattern as summary_risk above.
    if (Object.prototype.hasOwnProperty.call(body, "location")) {
      if (!cols.has("location")) {
        try {
          await pool.query("ALTER TABLE reports ADD COLUMN location TEXT NULL");
          cols.add("location");
          console.log("[api/reports/:id] added reports.location column");
        } catch (e) {
          console.error("[api/reports/:id] location ALTER failed:", e);
        }
      }
      const v = String(body.location ?? "").trim();
      // Blank means "work it out again": the export falls back to the
      // reverse-geocoded name once both stored values are empty.
      body.location = v ? v : null;
    }

    // Self-healing hide_category_icon column. Most points print the drawing
    // for their category in the CATEGORY cell, but on some points the
    // surveyor does not want one - the symbol says nothing useful there, or
    // it is simply the wrong picture for what was seen. This turns it off
    // for that one point without changing its category.
    if (Object.prototype.hasOwnProperty.call(body, "hide_category_icon")) {
      if (!cols.has("hide_category_icon")) {
        try {
          await pool.query(
            "ALTER TABLE reports ADD COLUMN hide_category_icon TINYINT(1) NOT NULL DEFAULT 0"
          );
          cols.add("hide_category_icon");
          console.log("[api/reports/:id] added reports.hide_category_icon column");
        } catch (e) {
          console.error("[api/reports/:id] hide_category_icon ALTER failed:", e);
        }
      }
      body.hide_category_icon = body.hide_category_icon ? 1 : 0;
    }

    const allowed = [
      "route_id",
      "category",
      "description",
      "remarks_action",
      "difficulty",
      "summary_risk",
      "sort_order",
      "status",
      "point_key",
      "latitude",
      "longitude",
      "loc_lat",
      "loc_lon",
      "kms",
      "km",
      // The LOCATION cell of the report. `location` is the first value the
      // export looks at; `resolved_location` is its reverse-geocode cache,
      // cleared alongside so an old cached name cannot come back.
      "location",
      "resolved_location",
      "pinned",
      "hide_category_icon",
    ];
    const updates = allowed.filter((k) => cols.has(k) && Object.prototype.hasOwnProperty.call(body, k));
    if (!updates.length) {
      return Response.json({ error: "No valid fields to update" }, { status: 400 });
    }

    const setSql = updates.map((k) => `${k} = ?`).join(", ");
    const args = [...updates.map((k) => body[k]), reportId];
    const [result] = await pool.query(`UPDATE reports SET ${setSql} WHERE id = ?`, args);
    const affectedRows = Number((result as any)?.affectedRows || 0);
    if (!affectedRows) return Response.json({ error: "Report not found" }, { status: 404 });

    const [rows] = await pool.query("SELECT * FROM reports WHERE id = ? LIMIT 1", [reportId]);
    const report = Array.isArray(rows) && rows.length ? rows[0] : null;

    // AUDIT: report edited from the web UI (category / difficulty / etc.).
    await logActivity(request, {
      action: "update",
      table: "reports",
      entityId: reportId,
      projectId: (report as any)?.project_id ? String((report as any).project_id) : null,
      rowCount: affectedRows,
      details: { changedFields: updates },
    });

    return Response.json({ report });
  } catch (error) {
    if (unauthorized(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/reports/:id] PUT error:", error);
    return Response.json({ error: "Failed to update report" }, { status: 500 });
  }
}

export async function DELETE(request: Request, context: Ctx) {
  try {
    requireAuth(request);
    const reportId = String(context.params?.id || "").trim();
    if (!reportId) return Response.json({ error: "Report id is required" }, { status: 400 });

    // Capture the report BEFORE deletion so the audit log records what was removed.
    let preRow: any = null;
    try {
      const [pre] = await pool.query("SELECT * FROM reports WHERE id = ? LIMIT 1", [reportId]);
      preRow = Array.isArray(pre) && pre.length ? pre[0] : null;
    } catch {
      /* best-effort pre-image */
    }

    const [result] = await pool.query("DELETE FROM reports WHERE id = ?", [reportId]);
    const affectedRows = Number((result as any)?.affectedRows || 0);
    if (!affectedRows) return Response.json({ error: "Report not found" }, { status: 404 });

    // AUDIT: report deleted from the web UI.
    await logActivity(request, {
      action: "delete",
      table: "reports",
      entityId: reportId,
      projectId: preRow?.project_id ? String(preRow.project_id) : null,
      rowCount: affectedRows,
      details: preRow
        ? { category: preRow.category, point_key: preRow.point_key, description: String(preRow.description || "").slice(0, 200) }
        : null,
    });

    return Response.json({ ok: true });
  } catch (error) {
    if (unauthorized(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/reports/:id] DELETE error:", error);
    return Response.json({ error: "Failed to delete report" }, { status: 500 });
  }
}
