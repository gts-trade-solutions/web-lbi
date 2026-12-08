/**
 * Copy the Hunspell English dictionary into lib/data/ so the spell checker can
 * read it without depending on node_modules layout at runtime.
 *
 * `dictionary-en` is an ESM-only package whose "exports" map hides everything
 * but index.js, so its .aff/.dic cannot be reached with require.resolve. They
 * are plain data files, so the build copies them next to the frequency list
 * that was already there. Next's file tracing never has to find them, and the
 * copy cannot drift from the installed version.
 */
import { copyFile, mkdir, stat } from "node:fs/promises";
import path from "node:path";

const FILES = [
  ["index.aff", "en.aff"],
  ["index.dic", "en.dic"],
];

async function main() {
  const src = path.join(process.cwd(), "node_modules", "dictionary-en");
  const outDir = path.join(process.cwd(), "lib", "data");

  try {
    await stat(path.join(src, "index.dic"));
  } catch {
    console.error(
      "[dictionary] node_modules/dictionary-en is missing — run npm install. " +
        "The spell checker will fall back to the bundled 50k word list."
    );
    return;
  }

  await mkdir(outDir, { recursive: true });
  let total = 0;
  for (const [from, to] of FILES) {
    const dest = path.join(outDir, to);
    await copyFile(path.join(src, from), dest);
    const { size } = await stat(dest);
    total += size;
  }
  console.log(
    `[dictionary] copied Hunspell en -> lib/data/en.aff + en.dic (${Math.round(
      total / 1024
    )} KB)`
  );
}

main().catch((err) => {
  console.error("[dictionary] copy failed:", err);
  // Never break the build over this; the checker falls back on its own.
});
