// Rules for the Word-like editing boxes (the Conclusion and the Route Summary
// text), kept apart from the page so each one can be checked on its own.
//
// Two jobs:
//
//  1. Sizes and fonts. The boxes let a person set a point size and a typeface
//     the way Word does, and the Word export reads them back off the markup,
//     so what is on the screen is what prints.
//
//  2. Cleaning what is pasted in. Word and web pages carry an enormous amount
//     of markup with them - conditional comments, stylesheets, mso- settings,
//     class names, stray namespaces. Dropped into the box as it comes, it
//     looks right for a moment and then prints wrong, and its tables and
//     sizes cannot be edited afterwards. This turns a paste into the small
//     vocabulary both the box and the export understand, keeping the wording,
//     the bold and italic, the size, the colour, the alignment, the lists and
//     the tables, and throwing the rest away.

/** The sizes offered in the toolbar, in points, as Word offers them. */
export const FONT_SIZES_PT = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48];

/** The typefaces offered. "" means the report's own font, which is the default. */
export const FONT_FAMILIES = [
  "Calibri",
  "Arial",
  "Times New Roman",
  "Cambria",
  "Georgia",
  "Verdana",
  "Tahoma",
  "Trebuchet MS",
  "Courier New",
];

/** The point size a report line prints at when nothing is set on it. */
export const DEFAULT_BODY_PT = 16;

/** <font size="1..7">, the old HTML sizes, in points. */
const FONT_TAG_PT = [8, 10, 12, 14, 18, 24, 36];

export function fontTagSizeToPt(n: number): number {
  const i = Math.round(Number(n));
  if (!Number.isFinite(i) || i < 1 || i > 7) return 0;
  return FONT_TAG_PT[i - 1];
}

/**
 * A CSS size as a round number of points. Word writes "14.0pt", browsers
 * write pixels, and a paste can carry either. Anything relative (em, %,
 * "larger") has no fixed size, so it is left alone rather than guessed at.
 */
export function cssSizeToPt(value: string): number {
  const v = String(value || "").trim().toLowerCase();
  if (!v) return 0;
  const m = v.match(/^(-?\d+(?:\.\d+)?)\s*(pt|px|pc|in|cm|mm)?$/);
  if (!m) return 0;
  const n = parseFloat(m[1]);
  if (!Number.isFinite(n) || n <= 0) return 0;
  const unit = m[2] || "px";
  const pt =
    unit === "pt" ? n
    : unit === "px" ? n * 0.75
    : unit === "pc" ? n * 12
    : unit === "in" ? n * 72
    : unit === "cm" ? n * 28.3465
    : n * 2.83465; // mm
  const round = Math.round(pt);
  // Nothing sensible prints below 5pt or above 200pt; a figure outside that
  // is a unit we have misread, so it is safer to set no size at all.
  return round >= 5 && round <= 200 ? round : 0;
}

/** The first real family out of a CSS font-family list, quotes removed. */
export function cssFontFamily(value: string): string {
  const first = String(value || "").split(",")[0] || "";
  const name = first.trim().replace(/^["']|["']$/g, "").trim();
  if (!name) return "";
  // Word writes these; they are not typefaces anyone chose.
  if (/^(inherit|initial|unset|serif|sans-serif|monospace|cursive|fantasy)$/i.test(name)) return "";
  if (!/^[\w .&'-]{1,64}$/.test(name)) return "";
  return name;
}

/** A colour that is really a colour. Word's "windowtext" and the like are not. */
function usableColor(value: string): string {
  const v = String(value || "").trim().toLowerCase();
  if (!v) return "";
  if (/^(windowtext|inherit|initial|unset|currentcolor|auto|none|transparent)$/.test(v)) return "";
  return v;
}

/** A background worth keeping: white on white would print as nothing. */
function usableBackground(value: string): string {
  const v = usableColor(value).toLowerCase();
  if (!v) return "";
  if (/^(white|#fff|#ffffff|rgb\(\s*255\s*,\s*255\s*,\s*255\s*\))$/.test(v.replace(/\s+/g, ""))) return "";
  return v;
}

const VOID_TAGS = new Set(["br", "hr", "img", "col", "wbr"]);

/** Tags the box and the export both understand. Everything else is unwrapped. */
const KEEP_TAGS = new Set([
  "p", "div", "br",
  "span", "font", "b", "strong", "i", "em", "u", "s", "strike", "del", "mark",
  "ul", "ol", "li",
  "h1", "h2", "h3", "h4", "h5", "h6",
  "table", "thead", "tbody", "tfoot", "tr", "td", "th",
]);

/** Tags whose contents go too - a stylesheet has no place in a report. */
const KILL_TAGS = new Set(["style", "script", "head", "title", "meta", "link", "xml", "o:p", "v:shapetype", "v:shape"]);

/** The style properties worth carrying across, by the tag that may hold them. */
function keepStyle(tag: string, prop: string, raw: string): string {
  const p = prop.toLowerCase().trim();
  const value = String(raw || "").trim().replace(/\s*!important$/i, "");
  if (!value) return "";
  // Everything Word invents for itself.
  if (p.startsWith("mso-") || p.startsWith("-")) return "";
  const cell = tag === "td" || tag === "th" || tag === "table" || tag === "tr";

  if (p === "font-size") {
    const pt = cssSizeToPt(value);
    return pt ? `font-size:${pt}pt` : "";
  }
  if (p === "font-family") {
    const f = cssFontFamily(value);
    return f ? `font-family:${f}` : "";
  }
  if (p === "font-weight") {
    const n = Number(value);
    return /bold/i.test(value) || (Number.isFinite(n) && n >= 600) ? "font-weight:bold" : "";
  }
  if (p === "font-style") return /italic|oblique/i.test(value) ? "font-style:italic" : "";
  if (p === "text-decoration" || p === "text-decoration-line") {
    const bits: string[] = [];
    if (/underline/i.test(value)) bits.push("underline");
    if (/line-through/i.test(value)) bits.push("line-through");
    return bits.length ? `text-decoration:${bits.join(" ")}` : "";
  }
  if (p === "color") {
    const c = usableColor(value);
    return c ? `color:${c}` : "";
  }
  if (p === "background-color" || p === "background") {
    const c = usableBackground(p === "background" ? value.split(/\s+/)[0] : value);
    return c ? `background-color:${c}` : "";
  }
  if (p === "text-align") {
    return /^(left|center|right|justify)$/i.test(value) ? `text-align:${value.toLowerCase()}` : "";
  }
  if (p === "vertical-align" && cell) {
    return /^(top|middle|bottom)$/i.test(value) ? `vertical-align:${value.toLowerCase()}` : "";
  }
  // Borders decide whether the Word export draws lines, so they are kept on
  // tables and cells and nowhere else.
  if (cell && /^border(-(top|right|bottom|left))?(-(style|width|color))?$/.test(p)) {
    if (/^(none|0|0px|hidden)$/i.test(value)) return "";
    // Word writes "solid windowtext 1.0pt", which no browser draws.
    const style = (value.match(/\b(solid|double|dashed|dotted)\b/i) || [])[1];
    return style ? `${p}:1px ${style.toLowerCase()} #BFC6CF` : "";
  }
  if (p === "border-collapse" && cell) return "border-collapse:collapse";
  if (p === "width" && cell) {
    return /^\d+(\.\d+)?(%|px|pt)$/.test(value) ? `width:${value}` : "";
  }
  return "";
}

/** The attributes worth carrying across, by tag. */
function keepAttrs(tag: string, raw: string): string {
  const out: string[] = [];
  const attrRe = /([a-zA-Z_:][-\w:.]*)\s*(?:=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+)))?/g;
  let m: RegExpExecArray | null;
  while ((m = attrRe.exec(String(raw || ""))) !== null) {
    const name = m[1].toLowerCase();
    const value = (m[2] ?? m[3] ?? m[4] ?? "").trim();
    if (name === "style") {
      const kept: string[] = [];
      for (const bit of value.split(";")) {
        const at = bit.indexOf(":");
        if (at < 0) continue;
        const one = keepStyle(tag, bit.slice(0, at), bit.slice(at + 1));
        if (one) kept.push(one);
      }
      if (kept.length) out.push(`style="${kept.join(";")}"`);
      continue;
    }
    if (name === "align" && /^(left|center|right|justify)$/i.test(value)) {
      out.push(`align="${value.toLowerCase()}"`);
      continue;
    }
    if (tag === "font" && (name === "face" || name === "color" || name === "size")) {
      if (name === "face") {
        const f = cssFontFamily(value);
        if (f) out.push(`face="${f}"`);
      } else if (name === "size") {
        if (/^[1-7]$/.test(value)) out.push(`size="${value}"`);
      } else {
        const c = usableColor(value);
        if (c) out.push(`color="${c.replace(/"/g, "")}"`);
      }
      continue;
    }
    if ((tag === "td" || tag === "th") && (name === "colspan" || name === "rowspan")) {
      if (/^\d{1,2}$/.test(value)) out.push(`${name}="${value}"`);
      continue;
    }
    if (tag === "table" && name === "border" && /^\d+$/.test(value)) {
      out.push(`border="${value}"`);
      continue;
    }
  }
  return out.length ? " " + out.join(" ") : "";
}

/** Does this markup ask for lines to be drawn round its cells? */
function wantsBorders(html: string): boolean {
  return (
    /\bborder\s*=\s*["']?[1-9]/i.test(html) ||
    /border[a-z-]*\s*:\s*[^;"']*\b(solid|double|dashed|dotted)\b/i.test(html)
  );
}

export const PASTED_CELL_CSS = "border:1px solid #BFC6CF;padding:6px 8px;vertical-align:top";
export const PASTED_HEAD_CSS =
  "border:1px solid #BFC6CF;padding:6px 8px;background-color:#F2F4F7;text-align:left";
export const PASTED_TABLE_CSS = "border-collapse:collapse;width:100%;margin:8px 0";

/**
 * A pasted table, given the look the editor's own tables have, so it can be
 * seen, edited with the row and column buttons, and printed with its lines.
 * Only done when the paste asked for borders in the first place.
 */
function dressTables(html: string): string {
  return html.replace(/<table\b([^>]*)>([\s\S]*?)<\/table\s*>/gi, (whole, attrs, inner) => {
    if (!wantsBorders(whole)) return whole;
    const dressed = String(inner).replace(
      /<(t[dh])\b([^>]*)>/gi,
      (_cell, tag: string, cellAttrs: string) => {
        const base = tag.toLowerCase() === "th" ? PASTED_HEAD_CSS : PASTED_CELL_CSS;
        // Keep a span and an alignment the paste carried; replace its borders.
        const keptBits = String(cellAttrs)
          .replace(/\sstyle\s*=\s*("[^"]*"|'[^']*')/gi, "")
          .trim();
        const align = (String(cellAttrs).match(/text-align\s*:\s*(left|center|right|justify)/i) || [])[1];
        const style = align ? `${base};text-align:${align.toLowerCase()}` : base;
        return `<${tag}${keptBits ? " " + keptBits : ""} style="${style}">`;
      }
    );
    return `<table border="1" style="${PASTED_TABLE_CSS}">${dressed}</table>`;
  });
}

export type CleanResult = {
  /** The markup to drop into the box. */
  html: string;
  /** Pictures taken out, which the box cannot store. */
  droppedImages: number;
};

/**
 * Turn whatever the clipboard carried into markup the box and the Word export
 * both understand.
 */
export function cleanPastedHtml(raw: string): CleanResult {
  let src = String(raw || "");
  if (!src.trim()) return { html: "", droppedImages: 0 };

  // Comments first: Word hides whole stylesheets inside conditional ones.
  src = src.replace(/<!--[\s\S]*?-->/g, "");
  src = src.replace(/<!\[[^\]]*\]>/g, "");
  src = src.replace(/<!DOCTYPE[^>]*>/gi, "");

  // Tags whose contents go with them.
  for (const tag of Array.from(KILL_TAGS)) {
    const safe = tag.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    src = src.replace(new RegExp(`<${safe}\\b[^>]*>[\\s\\S]*?<\\/${safe}\\s*>`, "gi"), "");
    src = src.replace(new RegExp(`<\\/?${safe}\\b[^>]*>`, "gi"), "");
  }

  let droppedImages = 0;
  const out: string[] = [];
  // Tags we unwrapped: their closing tag has to go too, or the markup is
  // left with closes that match nothing.
  const unwrapped: string[] = [];
  const tagRe = /<\/?([a-zA-Z][\w:-]*)\b([^>]*)>/g;
  let pos = 0;
  let m: RegExpExecArray | null;
  while ((m = tagRe.exec(src)) !== null) {
    out.push(src.slice(pos, m.index));
    pos = tagRe.lastIndex;
    const name = m[1].toLowerCase().replace(/^[a-z]+:/, "");
    const closing = m[0].charAt(1) === "/";

    if (closing) {
      if (unwrapped.length && unwrapped[unwrapped.length - 1] === name) unwrapped.pop();
      else if (KEEP_TAGS.has(name) && !VOID_TAGS.has(name)) out.push(`</${name}>`);
      continue;
    }

    if (name === "img") {
      // A picture from the clipboard has nowhere to live: the report fetches
      // its images from the project's own storage. The 🖼 button puts one in
      // properly; this one would show in the box and then print as nothing.
      droppedImages += 1;
      continue;
    }
    if (name === "br") { out.push("<br>"); continue; }
    if (!KEEP_TAGS.has(name)) {
      if (!/\/\s*>$/.test(m[0])) unwrapped.push(name);
      continue;
    }
    out.push(`<${name}${keepAttrs(name, m[2] || "")}>`);
  }
  out.push(src.slice(pos));

  let html = out.join("");
  html = dressTables(html);
  // A span or font left with nothing to say is only noise.
  html = html.replace(/<(span|font)>([\s\S]*?)<\/\1>/gi, "$2");
  html = html.replace(/<(span|font)>([\s\S]*?)<\/\1>/gi, "$2");
  // Word ends every paragraph with its own empty one.
  html = html.replace(/<p[^>]*>(?:\s|&nbsp;|<br\s*\/?>)*<\/p>/gi, "<p><br></p>");
  html = html.replace(/(?:<p><br><\/p>\s*){3,}/gi, "<p><br></p><p><br></p>");
  html = html.replace(/\s{2,}/g, " ");

  return { html: html.trim(), droppedImages };
}

/** Plain text as paragraphs, for a paste that carried no markup at all. */
export function textToHtml(text: string): string {
  const esc = (s: string) =>
    s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const lines = String(text || "").replace(/\r\n?/g, "\n").split("\n");
  if (!lines.some((l) => l.trim())) return "";
  return lines.map((l) => (l.trim() ? `<p>${esc(l)}</p>` : "<p><br></p>")).join("");
}
