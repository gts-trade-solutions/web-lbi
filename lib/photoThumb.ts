/**
 * Addresses for the small photo copies the grids draw.
 *
 * A stored photo on this install averages 6.3 megapixels; a grid square shows
 * it about 150px wide. Pointing the grid at /api/photo-thumb instead of the
 * stored file is the difference between a few tens of kilobytes and a few
 * megabytes, per photo, per page.
 *
 * The signature is stripped from the address deliberately: a signed S3 link is
 * re-issued every few hours, so leaving it in would give the same picture a new
 * address each time and the browser would download it all over again. The route
 * reads the object's name from the path and signs for itself.
 */
export function photoThumbUrl(url: string | null | undefined, width: number): string {
  const raw = String(url || "").trim();
  if (!raw) return "";
  // blob:/data:/relative addresses are already local - nothing to fetch or scale.
  if (!/^https?:\/\//i.test(raw)) return raw;
  const stable = raw.split("?")[0];
  if (!stable) return raw;
  return `/api/photo-thumb?w=${Math.round(width)}&u=${encodeURIComponent(stable)}`;
}

/**
 * If the small copy cannot be served - no session cookie, a picture stored
 * outside our bucket, anything - show the stored photo rather than a hole in
 * the grid. Tried once per image, so a failing address can never loop.
 */
export function showOriginalInstead(
  e: { currentTarget: HTMLImageElement },
  original: string | null | undefined
): void {
  const el = e.currentTarget;
  const src = String(original || "").trim();
  if (!src || !el || el.dataset.thumbFellBack === "1") return;
  el.dataset.thumbFellBack = "1";
  el.src = src;
}
