// Place a newly added point in the list the page is already holding, instead
// of downloading the whole project again.
//
// The server, in one statement, does:
//
//   UPDATE reports SET sort_order = sort_order + 1
//   WHERE project_id = ? AND sort_order > <the row it was added behind>
//
// gives the new row sort_order = <that row> + 1, and lists the result with
//
//   ORDER BY sort_order, created_at, id
//
// Everything here exists to reproduce that exactly, so the page's copy and
// the database agree without a round trip to find out.

export interface OrderedRow {
  id: string;
  sort_order?: number | null;
  created_at?: string | number | Date | null;
}

const isUnset = (v: unknown) => v === null || typeof v === "undefined";

/** created_at as a number, so differently formatted dates still compare. */
function when(v: unknown): number {
  if (isUnset(v)) return 0;
  const n = Date.parse(String(v instanceof Date ? v.toISOString() : v));
  return Number.isFinite(n) ? n : 0;
}

/**
 * The server's ORDER BY, as a comparator: sort_order, then created_at, then
 * id. MySQL sorts NULL before everything in ASC, so an unnumbered row sorts
 * to the top -- and, because DESC is this reversed, to the bottom there.
 */
function compareAscending(a: OrderedRow, b: OrderedRow): number {
  const aNull = isUnset(a.sort_order);
  const bNull = isUnset(b.sort_order);
  if (aNull !== bNull) return aNull ? -1 : 1;
  if (!aNull) {
    const as = Number(a.sort_order);
    const bs = Number(b.sort_order);
    if (as !== bs) return as < bs ? -1 : 1;
  }
  const ac = when(a.created_at);
  const bc = when(b.created_at);
  if (ac !== bc) return ac < bc ? -1 : 1;
  const ai = String(a.id);
  const bi = String(b.id);
  return ai < bi ? -1 : ai > bi ? 1 : 0;
}

/**
 * The list as it will be once `created` has been added.
 *
 * `prev` must already be in the order the server returned it, and `dir` is
 * the direction it is being shown in.
 *
 * The new row is placed by the same key the database sorts on rather than by
 * counting positions. That matters when two rows share a sort_order: the
 * shift leaves the twin where it is, so the new point belongs AFTER it, which
 * counting positions gets wrong.
 *
 * Rows are copied, never mutated, so React still sees new objects.
 */
export function listWithNewPoint<T extends OrderedRow>(
  prev: T[],
  created: T,
  dir: "asc" | "desc"
): T[] {
  const createdSort = Number(created.sort_order);

  // Everything past the new point's number moves up by one -- the same rows,
  // and the same +1, that the UPDATE above just applied. A row with no number
  // never moves: in SQL, NULL > anything is not true, so the UPDATE skips it,
  // and reading null as 0 here would move it.
  const shifted = prev.map((r) => {
    if (isUnset(r.sort_order) || !Number.isFinite(createdSort)) return r;
    const s = Number(r.sort_order);
    return Number.isFinite(s) && s >= createdSort ? ({ ...r, sort_order: s + 1 } as T) : r;
  });

  const sign = dir === "desc" ? -1 : 1;
  let at = shifted.findIndex((row) => sign * compareAscending(created, row) < 0);
  if (at === -1) at = shifted.length;

  const next = shifted.slice();
  next.splice(at, 0, created);
  return next;
}
