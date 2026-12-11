import { v4 as uuidv4 } from "uuid";
import pool from "../../../../../lib/db";
import { requireAuth } from "../../../../../lib/auth";
import { signRowUrls } from "../../../../../lib/s3";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

type DbColumnRow = { Field?: string };
type Ctx = { params: { id: string } };

// The table layout is re-read on every list and every insert, but it only
// changes when a migration runs. Holding it briefly takes a burst of added
// points from one SHOW COLUMNS each (two, counting the fuller metadata
// below) down to one a minute, while a migration is still picked up within
// the minute without anyone restarting anything.
const COLUMN_CACHE_MS = 60_000;
const columnCache = new Map<string, { at: number; cols: Set<string> }>();

async function getColumns(table: string) {
  const hit = columnCache.get(table);
  if (hit && Date.now() - hit.at < COLUMN_CACHE_MS) return hit.cols;
  const [rows] = await pool.query(`SHOW COLUMNS FROM ${table}`);
  const cols = new Set(
    (Array.isArray(rows) ? rows : []).map((r) =>
      String((r as DbColumnRow).Field || "").toLowerCase()
    )
  );
  columnCache.set(table, { at: Date.now(), cols });
  return cols;
}

function has(cols: Set<string>, col: string) {
  return cols.has(col.toLowerCase());
}

function toDirection(value: string | null) {
  return String(value || "").toLowerCase() === "desc" ? "DESC" : "ASC";
}

function unauthorized(error: unknown) {
  return (error as { message?: string })?.message === "Unauthorized";
}

export async function GET(request: Request, context: Ctx) {
  try {
    requireAuth(request);
    const projectId = String(context.params?.id || "").trim();
    if (!projectId) {
      return Response.json({ error: "Project id is required" }, { status: 400 });
    }

    const cols = await getColumns("reports");
    const url = new URL(request.url);
    const search = String(url.searchParams.get("search") || "").trim();
    const difficulty = String(url.searchParams.get("difficulty") || "").trim().toLowerCase();
    const sort = toDirection(url.searchParams.get("sort"));
    const limitRaw = Number(url.searchParams.get("limit") || 0);
    const offsetRaw = Number(url.searchParams.get("offset") || 0);
    const limit = Number.isFinite(limitRaw) && limitRaw > 0 ? Math.min(limitRaw, 1000) : 0;
    const offset = Number.isFinite(offsetRaw) && offsetRaw > 0 ? offsetRaw : 0;

    const where: string[] = ["project_id = ?"];
    const args: unknown[] = [projectId];

    if (difficulty === "unset") {
      if (has(cols, "difficulty")) where.push("(difficulty IS NULL OR difficulty = '')");
    } else if (difficulty && difficulty !== "all" && has(cols, "difficulty")) {
      where.push("difficulty = ?");
      args.push(difficulty);
    }

    if (search) {
      const searchable = ["category", "description", "remarks_action", "point_key", "id"].filter((c) =>
        has(cols, c)
      );
      if (searchable.length) {
        const like = `%${search}%`;
        where.push(`(${searchable.map((c) => `LOWER(${c}) LIKE LOWER(?)`).join(" OR ")})`);
        searchable.forEach(() => args.push(like));
      }
    }

    const orderParts: string[] = [];
    if (has(cols, "sort_order")) orderParts.push(`sort_order ${sort}`);
    if (has(cols, "created_at")) orderParts.push(`created_at ${sort}`);
    // Deterministic final tie-breaker: sort_order + second-precision created_at
    // can both tie (bulk-import inserts many rows/second with sort_order i+1),
    // which would let rows swap order between reloads and exports.
    if (has(cols, "id")) orderParts.push(`id ${sort}`);
    if (!orderParts.length) orderParts.push("id ASC");

    const limitSql = limit ? " LIMIT ? OFFSET ?" : "";
    if (limit) {
      args.push(limit);
      args.push(offset);
    }

    const [rows] = await pool.query(
      `SELECT * FROM reports WHERE ${where.join(" AND ")} ORDER BY ${orderParts.join(", ")}${limitSql}`,
      args
    );
    const reports = Array.isArray(rows) ? (rows as Record<string, unknown>[]) : [];

    // Attach each report's photos (one bulk query) so the UI can show
    // per-photo Word-export checkboxes directly in the reports table.
    if (reports.length) {
      try {
        const ids = reports.map((r) => String(r.id || "").trim()).filter(Boolean);
        const placeholders = ids.map(() => "?").join(",");
        let photoRows: Record<string, unknown>[] = [];
        try {
          // Column-aware query so the MANUAL photo order (sort_order) is ALWAYS
          // honoured when that column exists — regardless of whether the other
          // optional columns (include_in_export / anno_*) are present. (The old
          // code selected all optional columns in one query, so a single missing
          // column dropped it to a created_at-only fallback and the saved reorder
          // was silently ignored on reload.)
          const pcols = await getColumns("report_photos");
          const wanted = [
            "id",
            "report_id",
            "url",
            "file_name",
            "include_in_export",
            "original_url",
            "anno_base_url",
            "sort_order",
            "created_at",
          ].filter((c) => has(pcols, c));
          const selectCols = wanted.length ? wanted.join(", ") : "*";
          const orderParts2: string[] = [];
          if (has(pcols, "sort_order")) orderParts2.push("(sort_order IS NULL)", "sort_order ASC");
          if (has(pcols, "created_at")) orderParts2.push("created_at ASC");
          const orderBy2 = orderParts2.length ? `ORDER BY ${orderParts2.join(", ")}` : "";
          const [pr] = await pool.query(
            `SELECT ${selectCols} FROM report_photos WHERE report_id IN (${placeholders}) ${orderBy2}`,
            ids
          );
          photoRows = Array.isArray(pr) ? (pr as Record<string, unknown>[]) : [];
        } catch {
          const [pr] = await pool.query(
            `SELECT * FROM report_photos WHERE report_id IN (${placeholders})`,
            ids
          );
          photoRows = Array.isArray(pr) ? (pr as Record<string, unknown>[]) : [];
        }
        await signRowUrls("report_photos", photoRows);
        const byReport = new Map<string, Record<string, unknown>[]>();
        for (const p of photoRows) {
          const key = String(p.report_id || "").trim();
          if (!key) continue;
          if (!byReport.has(key)) byReport.set(key, []);
          byReport.get(key)!.push(p);
        }
        for (const r of reports) {
          (r as Record<string, unknown>).photos = byReport.get(String(r.id || "").trim()) || [];
        }
      } catch (photoErr) {
        // Photos are decoration here — never fail the reports list over them.
        console.error("[api/projects/[id]/reports] photos attach failed:", photoErr);
      }
    }

    return Response.json({ reports });
  } catch (error) {
    if (unauthorized(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/projects/[id]/reports] GET error:", error);
    return Response.json({ error: "Failed to fetch reports" }, { status: 500 });
  }
}

/**
 * Schema-aware introspection. Captures every column on `reports` so
 * we can satisfy NOT NULL no-default columns even on installs that
 * have shape drift from the canonical schema.
 */
type ColumnMeta = {
  name: string;
  isNullable: boolean;
  hasDefault: boolean;
  isAuto: boolean;
  type: string;
};
let reportMetaCache: { at: number; meta: ColumnMeta[] } | null = null;

async function getReportColumnsMeta(): Promise<ColumnMeta[]> {
  if (reportMetaCache && Date.now() - reportMetaCache.at < COLUMN_CACHE_MS) {
    return reportMetaCache.meta;
  }
  const [rows] = await pool.query("SHOW COLUMNS FROM reports");
  const out: ColumnMeta[] = [];
  for (const r of Array.isArray(rows) ? rows : []) {
    const row = r as {
      Field?: string;
      Null?: string;
      Default?: string | null;
      Extra?: string;
      Type?: string;
    };
    const name = String(row.Field || "").toLowerCase();
    if (!name) continue;
    const extra = String(row.Extra || "").toLowerCase();
    out.push({
      name,
      isNullable: String(row.Null || "").toUpperCase() === "YES",
      hasDefault: row.Default !== null && typeof row.Default !== "undefined",
      isAuto: extra.includes("auto_increment") || extra.includes("default_generated"),
      type: String(row.Type || "").toLowerCase(),
    });
  }
  reportMetaCache = { at: Date.now(), meta: out };
  return out;
}

function placeholderForType(type: string): unknown {
  // Per-type default for NOT NULL no-default columns we don't have
  // explicit data for. Numeric → 0; everything else → "" (MySQL
  // coerces appropriately for varchar/text). Date/time columns are
  // NEVER routed through this function — they get the inline NOW()
  // treatment in the INSERT builder so MySQL writes its own DATETIME.
  if (
    type.startsWith("int") ||
    type.startsWith("tinyint") ||
    type.startsWith("smallint") ||
    type.startsWith("mediumint") ||
    type.startsWith("bigint") ||
    type.startsWith("decimal") ||
    type.startsWith("numeric") ||
    type.startsWith("float") ||
    type.startsWith("double") ||
    type.startsWith("real")
  ) {
    return 0;
  }
  return "";
}

export async function POST(request: Request, context: Ctx) {
  const projectId = String(context.params?.id || "").trim();
  let body: any = {};
  let payload: Record<string, unknown> | null = null;
  try {
    const authUser = requireAuth(request);
    if (!projectId) {
      return Response.json({ error: "Project id is required" }, { status: 400 });
    }

    body = await request.json().catch(() => ({} as any));
    const colsMeta = await getReportColumnsMeta();
    const cols = new Set(colsMeta.map((c) => c.name));

    const afterReportId = String(body?.afterReportId || "").trim();
    const reportId = uuidv4();

    // ---- Resolve the "after" row when the caller used afterReportId
    // mode. We use it both as a defaults source (to satisfy NOT NULL
    // columns the body doesn't carry) AND to compute sort_order.
    let prevReport: Record<string, unknown> | null = null;
    if (afterReportId && cols.has("id") && cols.has("project_id")) {
      try {
        const [prevRows] = await pool.query(
          "SELECT * FROM reports WHERE id = ? AND project_id = ? LIMIT 1",
          [afterReportId, projectId]
        );
        if (Array.isArray(prevRows) && prevRows.length > 0) {
          prevReport = prevRows[0] as Record<string, unknown>;
        }
      } catch (err) {
        console.warn("[api/projects/[id]/reports] previous-row lookup failed:", err);
      }
    }
    const cp = (k: string) =>
      prevReport ? (prevReport as Record<string, unknown>)[k] : undefined;

    // ---- Resolve sort_order. Three modes, in priority:
    //   1. Body already includes sort_order (existing client path) →
    //      use it verbatim.
    //   2. afterReportId given AND prev row found → SHIFT every row
    //      strictly after prev.sort_order by +1, take prev+1 ourselves.
    //   3. Neither → leave null (DB will keep current default).
    let resolvedSortOrder: number | null = null;
    if (cols.has("sort_order")) {
      const bodySortOrder = Number(body?.sort_order);
      if (Number.isFinite(bodySortOrder)) {
        resolvedSortOrder = bodySortOrder;
      } else if (
        prevReport &&
        prevReport.sort_order !== null &&
        typeof prevReport.sort_order !== "undefined"
      ) {
        // null is excluded above on purpose: Number(null) is 0, so an
        // unordered previous row would otherwise shift the whole project
        // and put the new one at the very top.
        const afterSortOrderRaw = Number(prevReport.sort_order);
        if (Number.isFinite(afterSortOrderRaw)) {
          try {
            // Highest first. Without the ORDER BY, MySQL can hit a row
            // whose new number still belongs to the row in front of it,
            // which a unique index on (project_id, sort_order) rejects.
            await pool.query(
              "UPDATE reports SET sort_order = sort_order + 1 " +
                "WHERE project_id = ? AND sort_order > ? ORDER BY sort_order DESC",
              [projectId, afterSortOrderRaw]
            );
          } catch (shiftErr) {
            console.warn("[api/projects/[id]/reports] sort_order shift failed:", shiftErr);
          }
          resolvedSortOrder = afterSortOrderRaw + 1;
        }
      }
    }

    // ---- Build the INSERT payload from columns that ACTUALLY exist
    // on this install. Defaults copied from the previous report (when
    // the caller used afterReportId) so NOT NULL columns the body
    // doesn't carry don't blow the insert up.
    payload = {
      id: reportId,
      project_id: projectId,
      route_id: body?.route_id ?? cp("route_id") ?? null,
      category: body?.category ?? "Unknown",
      description: body?.description ?? "",
      remarks_action: body?.remarks_action ?? "",
      difficulty: body?.difficulty ?? "green",
      vehicle_movement: body?.vehicle_movement ?? cp("vehicle_movement") ?? null,
      status: body?.status ?? "active",
      created_by: authUser.id,
      user_id: body?.user_id ?? cp("user_id") ?? authUser.id,
      sort_order: resolvedSortOrder,
      // point_key & coords carry forward from the previous row when
      // present so geographic continuity is preserved; the user can
      // edit the new row in the UI afterwards.
      point_key:
        body?.point_key ??
        (cp("point_key") != null ? String(cp("point_key")) : null),
      latitude: body?.latitude ?? cp("latitude") ?? null,
      longitude: body?.longitude ?? cp("longitude") ?? null,
      loc_lat: body?.loc_lat ?? cp("loc_lat") ?? null,
      loc_lon: body?.loc_lon ?? cp("loc_lon") ?? null,
      location: body?.location ?? "",
      // created_at / updated_at are NEVER passed as parameters here.
      // MySQL DATETIME truncates ISO strings ("2026-05-04T13:53:18.523Z")
      // → ER_TRUNCATED_WRONG_VALUE. The columns are emitted INLINE as
      // NOW() further below so the DB writes its own correct datetime.
    };

    // Only emit columns that exist in the live schema AND that we have
    // a defined value for. EXCLUDE created_at / updated_at — they get
    // appended as inline NOW() placeholders (NOT parameter values).
    const keys = Object.keys(payload).filter(
      (k) =>
        cols.has(k.toLowerCase()) &&
        typeof payload![k] !== "undefined" &&
        k !== "created_at" &&
        k !== "updated_at"
    );
    const values = keys.map((k) => payload![k]);
    const placeholders: string[] = keys.map(() => "?");

    // For every NOT NULL no-default column we did NOT already fill,
    // emit a per-type placeholder so the INSERT doesn't throw with
    // "Field 'X' doesn't have a default value".
    // Skip every datetime/timestamp column here too — those go in via
    // the inline NOW() block below, never as a parameter value.
    const filled = new Set(keys.map((k) => k.toLowerCase()));
    for (const c of colsMeta) {
      if (filled.has(c.name)) continue;
      if (c.isNullable) continue;
      if (c.hasDefault) continue;
      if (c.isAuto) continue;
      if (
        c.name === "created_at" ||
        c.name === "updated_at" ||
        c.name === "timestamp"
      )
        continue;
      // Skip ALL date-ish types from the parameter path — they always
      // get the inline NOW() treatment below to avoid datetime
      // truncation.
      if (
        c.type.startsWith("datetime") ||
        c.type.startsWith("timestamp") ||
        c.type.startsWith("date")
      ) {
        continue;
      }
      const ph = placeholderForType(c.type);
      console.warn(
        `[api/projects/[id]/reports] filling NOT NULL column "${c.name}" with placeholder`,
        { type: c.type, value: ph }
      );
      keys.push(c.name);
      values.push(ph);
      placeholders.push("?");
    }

    // Inline NOW() for created_at / updated_at / timestamp when the
    // schema declares them. NO parameter value pushed — the SQL placeholder
    // IS the function call, so MySQL writes its own DATETIME without
    // any format negotiation.
    if (cols.has("created_at")) {
      keys.push("created_at");
      placeholders.push("NOW()");
    }
    if (cols.has("updated_at")) {
      keys.push("updated_at");
      placeholders.push("NOW()");
    }
    if (cols.has("timestamp")) {
      keys.push("timestamp");
      placeholders.push("NOW()");
    }
    // Datetime columns that are NOT NULL with no default and aren't
    // one of the well-known names above also need NOW() inline so the
    // INSERT succeeds.
    for (const c of colsMeta) {
      if (filled.has(c.name)) continue;
      if (keys.includes(c.name)) continue;
      if (c.isNullable) continue;
      if (c.hasDefault) continue;
      if (c.isAuto) continue;
      if (
        c.type.startsWith("datetime") ||
        c.type.startsWith("timestamp") ||
        c.type.startsWith("date")
      ) {
        keys.push(c.name);
        placeholders.push("NOW()");
        console.warn(
          `[api/projects/[id]/reports] filling NOT NULL date column "${c.name}" with NOW()`,
          { type: c.type }
        );
      }
    }

    if (!keys.includes("id") || !keys.includes("project_id")) {
      return Response.json({ error: "Reports table schema is invalid" }, { status: 500 });
    }

    const sql = `INSERT INTO reports (${keys.join(", ")}) VALUES (${placeholders.join(", ")})`;
    console.log("[ADD REPORT INSERT]", {
      projectId,
      afterReportId: afterReportId || null,
      reportId,
      resolvedSortOrder,
      columns: keys,
    });
    // Spec-mandated insert log. valuesCount MUST equal the number of "?"
    // placeholders (NOT the total placeholder count, which includes
    // NOW() literals). If they diverge, the param binding is wrong.
    console.log("[ADD REPORT INSERT SQL]", {
      keys,
      placeholders,
      valuesCount: values.length,
      questionMarkCount: placeholders.filter((p) => p === "?").length,
      values,
    });

    await pool.query(sql, values);

    const [rows] = await pool.query("SELECT * FROM reports WHERE id = ? LIMIT 1", [reportId]);
    const report = Array.isArray(rows) && rows.length ? rows[0] : null;

    return Response.json({ ok: true, report }, { status: 201 });
  } catch (error) {
    if (unauthorized(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    const e = error as {
      message?: string;
      code?: string;
      errno?: number;
      sqlState?: string;
      sqlMessage?: string;
      sql?: string;
      stack?: string;
    };
    // Spec-mandated detailed server log so the operator can see the
    // exact SQL error in the terminal.
    console.error("[ADD REPORT CREATE FAILED]", {
      projectId,
      afterReportId: body?.afterReportId || null,
      payload,
      message: e?.message,
      code: e?.code,
      errno: e?.errno,
      sqlState: e?.sqlState,
      sqlMessage: e?.sqlMessage,
      sql: e?.sql,
      stack: e?.stack,
    });
    return Response.json(
      {
        error: "Failed to create report",
        detail: e?.sqlMessage || e?.message || String(error),
        code: e?.code || null,
        sqlState: e?.sqlState || null,
      },
      { status: 500 }
    );
  }
}

// Reorder the reports (survey points) of a project in one shot. The client
// sends the full list of report ids in the order it wants; we write
// sort_order = 10, 20, 30 ... so the gaps stay wide enough for later inserts
// (insertReportAfter puts a new report at the midpoint of a gap).
//
// Body: { order: string[] }  (report ids, desired top-to-bottom order)
export async function PATCH(request: Request, context: Ctx) {
  try {
    requireAuth(request);
    const projectId = String(context.params?.id || "").trim();
    if (!projectId) {
      return Response.json({ error: "Project id is required" }, { status: 400 });
    }

    const cols = await getColumns("reports");
    if (!has(cols, "sort_order")) {
      return Response.json(
        { error: "This install has no sort_order column, so reports cannot be reordered." },
        { status: 400 }
      );
    }

    const body = await request.json().catch(() => null);
    const order: unknown = body?.order;
    if (!Array.isArray(order) || !order.length) {
      return Response.json({ error: "Body must be { order: [reportId, ...] }." }, { status: 400 });
    }
    const ids = order.map((x) => String(x || "").trim()).filter(Boolean);
    if (!ids.length) {
      return Response.json({ error: "No report ids given." }, { status: 400 });
    }

    // Only touch rows that really belong to this project — never let a stray id
    // reorder (or renumber) a report in another project.
    const placeholders = ids.map(() => "?").join(",");
    const [ownRows] = await pool.query(
      `SELECT id FROM reports WHERE project_id = ? AND id IN (${placeholders})`,
      [projectId, ...ids]
    );
    const ownIds = new Set(
      (Array.isArray(ownRows) ? ownRows : []).map((r) => String((r as { id: unknown }).id))
    );

    const conn = await pool.getConnection();
    try {
      await conn.beginTransaction();
      let position = 0;
      for (const id of ids) {
        if (!ownIds.has(id)) continue; // skip ids not in this project
        position += 1;
        await conn.query(
          "UPDATE reports SET sort_order = ? WHERE id = ? AND project_id = ?",
          [position * 10, id, projectId]
        );
      }
      await conn.commit();
      return Response.json({ ok: true, count: position }, { status: 200 });
    } catch (txErr) {
      try {
        await conn.rollback();
      } catch {
        /* ignore rollback failure */
      }
      throw txErr;
    } finally {
      conn.release();
    }
  } catch (error) {
    if (unauthorized(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    const e = error as { message?: string; sqlMessage?: string };
    console.error("[REORDER REPORTS FAILED]", {
      projectId: context.params?.id,
      message: e?.message,
      sqlMessage: e?.sqlMessage,
    });
    return Response.json(
      { error: "Failed to reorder reports", detail: e?.sqlMessage || e?.message || String(error) },
      { status: 500 }
    );
  }
}
