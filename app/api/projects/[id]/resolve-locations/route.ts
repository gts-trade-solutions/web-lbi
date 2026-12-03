import { requireAuth } from "../../../../../lib/auth";
import { fillProjectLocations } from "../../../../../lib/reenaTemplateExport";
import { logActivity } from "../../../../../lib/activityLog";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";
// Nominatim is throttled to ~1 request a second, so a long route legitimately
// takes minutes. Without this the platform default would cut the work short
// and the grid would come back only part-filled.
export const maxDuration = 600;

type Ctx = { params: { id: string } };

function unauthorized(error: unknown) {
  return (error as { message?: string })?.message === "Unauthorized";
}

/**
 * POST → work out the place name for every point that has none, from its GPS,
 * and cache it on the report.
 *
 * The Word report's LOCATION cell has always been resolved at export time and
 * cached in reports.resolved_location. That left the points grid with nothing
 * to show until an export had run. This runs the same resolve on demand, so
 * the names appear in the grid where they can be checked and corrected — and
 * the next export reuses what this stored instead of geocoding again.
 *
 * A name already stored (typed by the user, or carried in from an import) is
 * never overwritten.
 */
export async function POST(request: Request, context: Ctx) {
  try {
    requireAuth(request);
    const projectId = String(context.params?.id || "").trim();
    if (!projectId) {
      return Response.json({ error: "Project id is required" }, { status: 400 });
    }

    const result = await fillProjectLocations(projectId);

    await logActivity(request, {
      action: "update",
      table: "reports",
      entityId: null,
      projectId,
      rowCount: result.filled,
      details: { resolvedLocations: result },
    });

    return Response.json({ ok: true, ...result });
  } catch (error) {
    if (unauthorized(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/projects/:id/resolve-locations] error:", error);
    return Response.json({ error: "Failed to resolve locations" }, { status: 500 });
  }
}
