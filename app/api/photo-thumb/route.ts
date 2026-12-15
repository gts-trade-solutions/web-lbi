// Small same-origin copies of stored photos, for the grids.
//
// The report grids draw each photo a couple of centimetres wide but were fed
// the stored original: 353 of this install's photos are 4096x3072 (12.6MP),
// averaging 6.3MP across 834. A project with 300 points therefore pulled
// several hundred multi-megabyte files to paint thumbnails, which is what made
// the page crawl. This route hands back a copy scaled to the size actually
// drawn - a few tens of kilobytes instead of a few megabytes.
//
// Login required, and only objects in OUR bucket are read, with the S3 SDK and
// server credentials: the same rules as /api/image-proxy, so a private bucket
// works and this can never be used as an open proxy. `requireAuth` accepts the
// auth cookie as well as a header, which is what lets a plain <img src> use it.
//
// The caller passes the photo's address WITHOUT its signature, so the address
// of a given thumbnail never changes and the browser can cache it for good.
import { GetObjectCommand } from "@aws-sdk/client-s3";
import sharp from "sharp";
import { requireAuth } from "../../../lib/auth";
import { getBucketName, s3Client, s3KeyFromUrl } from "../../../lib/s3";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

const MIN_WIDTH = 64;
const MAX_WIDTH = 1024;
const DEFAULT_WIDTH = 400;
const QUALITY = 72;

// A modest in-process cache so a second viewer of the same project does not
// re-fetch and re-scale what is already to hand. Bounded by count, oldest out
// first, because this server runs alongside a dozen other apps.
const MAX_CACHED = 300;
const cache = new Map<string, Buffer>();

function remember(key: string, buf: Buffer) {
  if (cache.has(key)) cache.delete(key);
  cache.set(key, buf);
  while (cache.size > MAX_CACHED) {
    const oldest = cache.keys().next().value;
    if (oldest === undefined) break;
    cache.delete(oldest);
  }
}

function respond(buf: Buffer, contentType: string) {
  return new Response(new Uint8Array(buf), {
    status: 200,
    headers: {
      "Content-Type": contentType,
      // The address carries no signature, so it identifies exactly these
      // pixels for ever: the browser never needs to ask for them twice.
      "Cache-Control": "private, max-age=31536000, immutable",
    },
  });
}

export async function GET(request: Request) {
  try {
    requireAuth(request);
  } catch {
    return new Response("Unauthorized", { status: 401 });
  }

  const { searchParams } = new URL(request.url);
  const target = searchParams.get("u") || searchParams.get("url") || "";
  if (!target) return new Response("Missing url", { status: 400 });

  const asked = Number(searchParams.get("w"));
  const width = Number.isFinite(asked)
    ? Math.min(MAX_WIDTH, Math.max(MIN_WIDTH, Math.round(asked)))
    : DEFAULT_WIDTH;

  const key = s3KeyFromUrl(target);
  if (!key) return new Response("Host not allowed", { status: 403 });

  const cacheKey = `${key}@${width}`;
  const hit = cache.get(cacheKey);
  if (hit) return respond(hit, "image/jpeg");

  let original: Buffer;
  let originalType = "image/jpeg";
  try {
    const obj = await s3Client.send(new GetObjectCommand({ Bucket: getBucketName(), Key: key }));
    if (!obj.Body) return new Response("Not found", { status: 404 });
    original = Buffer.from(await obj.Body.transformToByteArray());
    originalType = obj.ContentType || originalType;
  } catch (err: any) {
    const status = err?.$metadata?.httpStatusCode;
    if (status === 404 || err?.name === "NoSuchKey") return new Response("Not found", { status: 404 });
    console.error("[api/photo-thumb] S3 read failed:", key, err?.name || err);
    return new Response("Fetch failed", { status: 502 });
  }

  try {
    const small = await sharp(original)
      // Honour the camera's orientation flag, or portrait shots arrive on
      // their side - the grid has no chance to correct that afterwards.
      .rotate()
      .resize({ width, withoutEnlargement: true })
      // Imported photos can be PNGs with a transparent background, and JPEG
      // has no transparency: without a matte those areas would come out black.
      .flatten({ background: "#FFFFFF" })
      .jpeg({ quality: QUALITY, mozjpeg: true })
      .toBuffer();
    remember(cacheKey, small);
    return respond(small, "image/jpeg");
  } catch (err) {
    // A picture we cannot scale is still a picture: send the stored one rather
    // than leaving a hole in the grid.
    console.warn("[api/photo-thumb] could not scale, sending the original:", key, err);
    return respond(original, originalType);
  }
}
