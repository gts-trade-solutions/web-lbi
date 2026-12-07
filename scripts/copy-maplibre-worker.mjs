/**
 * Copy MapLibre's worker into public/ so it can be served from our own origin.
 *
 * MapLibre v6 works out where its worker lives from its own `import.meta.url`.
 * Next/webpack inlines that as the BUILD MACHINE'S FILE PATH, e.g.
 *
 *   "/C:/Users/.../node_modules/maplibre-gl/dist/maplibre-gl.mjs"
 *
 * and MapLibre's own guard then rejects it:
 *
 *   if (!/^https?:/.test(t)) return "";
 *
 * So getWorkerUrl() returns an empty string, `new Worker("")` fails, and the
 * worker never starts. Raster tiles and DOM markers carry on regardless —
 * they need no worker — but GeoJSON is TILED IN THE WORKER, so every GeoJSON
 * source silently renders nothing. That is why the satellite imagery and the
 * pins appeared while the route line never did.
 *
 * Shipping the worker ourselves and pointing setWorkerUrl() at it is the
 * documented way out. Runs from prebuild/predev, so the copy always matches
 * the installed version and never goes stale.
 */
import { copyFile, mkdir, stat } from "node:fs/promises";
import { createRequire } from "node:module";
import path from "node:path";

const require = createRequire(import.meta.url);

async function main() {
  const pkgPath = require.resolve("maplibre-gl/package.json");
  const dist = path.join(path.dirname(pkgPath), "dist");
  const src = path.join(dist, "maplibre-gl-worker.mjs");

  try {
    await stat(src);
  } catch {
    console.error(
      "[maplibre worker] " + src + " is missing — is maplibre-gl installed? Skipping."
    );
    // Not fatal: the build should still produce a site, the map just won't
    // draw GeoJSON. The on-screen diagnostic will say so.
    return;
  }

  const outDir = path.join(process.cwd(), "public");
  await mkdir(outDir, { recursive: true });
  const dest = path.join(outDir, "maplibre-gl-worker.mjs");
  await copyFile(src, dest);

  const { size } = await stat(dest);
  const { version } = require("maplibre-gl/package.json");
  console.log(
    `[maplibre worker] copied v${version} -> public/maplibre-gl-worker.mjs (${Math.round(
      size / 1024
    )} KB)`
  );
}

main().catch((err) => {
  console.error("[maplibre worker] copy failed:", err);
  // Never break the build over this.
});
