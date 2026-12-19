import { requireAuth } from "../../../lib/auth";
import { checkText, type Misspelling } from "../../../lib/spellcheck";
import { checkGrammar, type GrammarIssue } from "../../../lib/grammar";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

function isUnauthorizedError(e: unknown) {
  return (e as { message?: string })?.message === "Unauthorized";
}

/**
 * POST { fields: { <name>: text, ... }, ignore?: string[] }
 * →    { results: { <name>: Misspelling[] },
 *        grammar: { <name>: GrammarIssue[] },
 *        total: number, grammarTotal: number }
 *
 * Runs the self-contained English spell checker AND the grammar checker (no
 * external service, nothing leaves the server) on each field's text, so one
 * press of the button answers both. `ignore` holds the user's taught words
 * (sent from the client); it applies to spelling only.
 *
 * `grammar` is a separate key from `results`, so an older page that only
 * knows about spelling keeps working unchanged.
 */
export async function POST(request: Request) {
  try {
    requireAuth(request);
    const body = await request.json().catch(() => ({} as any));
    const fields = (body?.fields && typeof body.fields === "object") ? body.fields : {};
    const ignore: string[] = Array.isArray(body?.ignore)
      ? body.ignore.map((w: unknown) => String(w || "")).filter(Boolean)
      : [];

    const results: Record<string, Misspelling[]> = {};
    const grammar: Record<string, GrammarIssue[]> = {};
    let total = 0;
    let grammarTotal = 0;
    for (const [name, value] of Object.entries(fields)) {
      const text = String(value ?? "");
      const miss = checkText(text, ignore);
      results[name] = miss;
      total += miss.length;
      // A grammar rule must never cost the writer their spelling results.
      let issues: GrammarIssue[] = [];
      try {
        issues = checkGrammar(text);
      } catch (e) {
        console.error("[api/spellcheck] grammar check failed for", name, e);
      }
      grammar[name] = issues;
      grammarTotal += issues.length;
    }

    return Response.json({ results, grammar, total, grammarTotal });
  } catch (error) {
    if (isUnauthorizedError(error)) {
      return Response.json({ error: "Unauthorized" }, { status: 401 });
    }
    console.error("[api/spellcheck] POST error:", error);
    return Response.json({ error: "Spell check failed" }, { status: 500 });
  }
}
