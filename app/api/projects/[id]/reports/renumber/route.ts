/**
 * Renumber a project's reports to 10, 20, 30, ... in ONE request.
 *
 * The page used to do this from the browser: fetch every report, then send
 * one PUT per row. On a 450-point survey that is 450 round trips, taking
 * minutes - and inserting a point ran it FIRST and only added the point
 * afterwards, so anyone who gave up and refreshed found no new point at
 * all. Bulk import numbers points 1, 2, 3, ..., so the gap between
 * neighbours was always 1 and the insert path took that route every time.
 *
 * Rows are renumbered in their current order, with rows that have no
 * sort_order yet placed after the ones that do, then by creation time.
 */
import pool from "../../../../../../lib/db";
import { requireAuth } from "../../../../../../lib/auth";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

type Ctx = { params: { id: string } };

/** The spacing the page uses, so an insert has room between neighbours. */
const SORT_STEP = 10;
/** Rows per UPDATE. 450 points become three statements, not 450 requests. */
const CHUNK = 200;

export async function POST(request: Request, { params }: Ctx) {
  const projectId = String(params?.id || "").trim();
  try {
    requireAuth(request);
    if (!projectId) {
      return Response.json({ error: "Project id is required" }, { status: 400 });
    }

    const conn = await pool.getConnection();
    try {
      const [rows] = await conn.query(
        "SELECT id, sort_order FROM reports WHERE project_id = ? " +
          "ORDER BY (sort_order IS NULL), sort_order, created_at, id",
        [projectId]
      );
      const list = (Array.isArray(rows) ? rows : []) as Array<{
        id: string;
        sort_order: number | null;
      }>;

      // Only the rows whose number actually changes, so a project already
      // in order costs nothing.
      const changed = list
        .map((r, i) => ({ id: String(r.id), order: (i + 1) * SORT_STEP, was: r.sort_order }))
        .filter((r) => Number(r.was) !== r.order);

      if (!changed.length) {
        return Response.json({ ok: true, total: list.length, renumbered: 0 });
      }

      await conn.beginTransaction();
      try {
        for (let i = 0; i < changed.length; i += CHUNK) {
          const part = changed.slice(i, i + CHUNK);
          // One UPDATE per chunk: CASE id WHEN ? THEN ? ... END
          const cases = part.map(() => "WHEN ? THEN ?").join(" ");
          const holes = part.map(() => "?").join(",");
          const ids = part.map((r) => r.id);
          const caseArgs: Array<string | number> = [];
          part.forEach((r) => caseArgs.push(r.id, r.order));
          await conn.query(
            `UPDATE reports SET sort_order = CASE id ${cases} END ` +
              `WHERE project_id = ? AND id IN (${holes})`,
            [...caseArgs, projectId, ...ids]
          );
        }
        await conn.commit();
      } catch (err) {
        await conn.rollback().catch(() => {});
        throw err;
      }

      return Response.json({ ok: true, total: list.length, renumbered: changed.length });
    } finally {
      conn.release();
    }
  } catch (error) {
    if ((error as { message?: string })?.message === "Unauthorized") {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/projects/[id]/reports/renumber] POST error:", error);
    return Response.json({ error: "Could not renumber the reports" }, { status: 500 });
  }
}
