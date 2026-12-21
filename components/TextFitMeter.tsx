"use client";

import React, { useMemo, useState } from "react";
import {
  measureTypingFit,
  capCellText,
  type FieldTypingFit,
  STD_PHOTO_H_IN,
} from "../lib/pointTextFit";

/**
 * How much more can be typed into a point's OBSERVATION and REMARKS before the
 * photo is pushed off the page - shown live, under the box being typed in.
 *
 * Each point prints as one table row followed by its photo, on one A3
 * landscape page. The longer the two text cells, the taller the row, and past
 * a certain length Word has no room left and drops the photo onto a page of
 * its own - table on one page, picture on the next. That was only ever
 * reported AFTER an export finished, by which time the wording had to be
 * found and shortened again.
 *
 * The limits come from lib/pointTextFit.ts - the same measurement the export
 * itself uses - so the figure on screen is the figure the printer agrees with.
 *
 * Both colour schemes are built in: pass `dark` on a dark background, exactly
 * like components/SpellCheck.tsx, which sits beside this under the same boxes.
 */

export type TypingFit = ReturnType<typeof measureTypingFit>;

/**
 * Measure a point as it is being typed.
 *
 * `observation` should be the text that will be PRINTED, which for a point
 * with a category is composeObservation(description, category) - the category
 * sentence takes room on the page too.
 */
export function useTextFit(input: {
  observation: string;
  remarks: string;
  location?: string;
}): TypingFit {
  const { observation, remarks, location } = input;
  return useMemo(
    () =>
      measureTypingFit({
        point: 0,
        observation,
        remarks,
        location: location || "",
      }),
    [observation, remarks, location]
  );
}

/**
 * Hold one box to its limit.
 *
 * `apply` goes in the box's onChange: give it the text as it was and the
 * text the browser is offering, and it answers with the text to keep. What
 * it refused is remembered in `blocked`, so the meter underneath can say
 * why the typing stopped instead of the box going quietly dead.
 *
 * Nothing already written is ever shortened, and deleting always works -
 * see capCellText in lib/pointTextFit.ts.
 */
export function useFieldCap(field: "observation" | "remarks") {
  const [blocked, setBlocked] = useState(0);
  const apply = (prev: string, next: string, overhead = 0): string => {
    const r = capCellText(field, prev, next, overhead);
    setBlocked(r.blocked);
    return r.text;
  };
  /** Forget the warning - for a form that is reused for the next point. */
  const clearBlocked = () => setBlocked(0);
  return { apply, blocked, clearBlocked };
}

type MeterTheme = {
  ok: string;
  tight: string;
  spills: string;
  track: string;
  note: string;
};

const LIGHT: MeterTheme = {
  ok: "#667085",
  tight: "#B54708",
  spills: "#B42318",
  track: "#EAECF0",
  note: "#98A2B3",
};

const DARK: MeterTheme = {
  ok: "#94A3B8",
  tight: "#FCD34D",
  spills: "#FCA5A5",
  track: "#1E293B",
  note: "#64748B",
};

/** 1856 -> "1,856" - written out rather than left to the browser's locale, so
 *  the server and the page always render the same characters. */
function group(n: number): string {
  const s = String(Math.max(0, Math.round(n)));
  let out = "";
  for (let i = 0; i < s.length; i++) {
    if (i > 0 && (s.length - i) % 3 === 0) out += ",";
    out += s[i];
  }
  return out;
}

/** 2.3 -> "2.3 in" */
function inches(n: number): string {
  return `${Math.round(n * 10) / 10} in`;
}

/**
 * The sentence under the box, in the surveyor's own terms.
 *
 * The photo's size is reported at EVERY length, because it starts shrinking
 * long before the box is full and saying "prints full size" when it does
 * not would be a plain untruth. The wording only turns into a warning when
 * the box is genuinely near its limit.
 */
export function fitMessage(fit: FieldTypingFit, photoHeightIn: number): string {
  const used = `${group(fit.chars)} of ${group(fit.limit)} characters`;
  // A quarter of an inch off full size is not worth mentioning - rounded to
  // one decimal it is the same number on the page.
  const fullSize = photoHeightIn >= STD_PHOTO_H_IN - 0.25;
  const photoLine = fullSize
    ? "the photo prints full size"
    : `the photo will print about ${inches(photoHeightIn)} tall, against ${inches(STD_PHOTO_H_IN)} at full size`;

  if (fit.level === "spills") {
    return (
      `⚠ ${group(fit.over)} characters too many (${used}). ` +
      `The photo will print on the next page, away from this table. ` +
      `Shorten the wording by about ${group(fit.over)} characters to bring it back.`
    );
  }
  if (fit.level === "tight") {
    const size = fullSize
      ? ""
      : ` It will print about ${inches(photoHeightIn)} tall, against ${inches(STD_PHOTO_H_IN)} at full size.`;
    return `${used} - nearly full. Past ${group(fit.limit)} the photo moves to the next page.${size}`;
  }
  return `${used} - ${photoLine}.`;
}

/**
 * One field's length meter: a bar, and a line of plain English. Put it
 * directly under the textarea it belongs to.
 *
 * `typed` is what the surveyor actually typed; when the report adds a category
 * sentence on top of it, that is said out loud rather than leaving them to
 * wonder why the count is higher than what they can see.
 */
export function TextFitMeter({
  fit,
  field,
  dark = false,
  typedChars,
  blocked = 0,
}: {
  fit: TypingFit;
  field: "observation" | "remarks";
  dark?: boolean;
  typedChars?: number;
  /** Characters the limit just refused, from useFieldCap. */
  blocked?: number;
}) {
  const t = dark ? DARK : LIGHT;
  const f = field === "observation" ? fit.observation : fit.remarks;
  const colour = f.level === "spills" ? t.spills : f.level === "tight" ? t.tight : t.ok;
  const filled = f.limit > 0 ? Math.min(1, f.chars / f.limit) : 1;
  const added =
    typeof typedChars === "number" && f.chars > typedChars ? f.chars - typedChars : 0;

  return (
    <div style={{ display: "grid", gap: 4, marginTop: 6 }}>
      <div
        style={{
          height: 4,
          borderRadius: 999,
          background: t.track,
          overflow: "hidden",
        }}
        aria-hidden="true"
      >
        <div
          style={{
            width: `${Math.round(filled * 100)}%`,
            height: "100%",
            background: colour,
            borderRadius: 999,
            transition: "width 120ms linear",
          }}
        />
      </div>
      <div
        role="status"
        style={{
          fontSize: 12,
          fontWeight: f.level === "ok" ? 700 : 800,
          color: colour,
          lineHeight: 1.45,
        }}
      >
        {fitMessage(f, fit.photoHeightIn)}
        {added > 0 ? (
          <span style={{ color: t.note, fontWeight: 700 }}>
            {` (${group(added)} of them are the category sentence the report prints above your wording.)`}
          </span>
        ) : null}
      </div>
      {blocked > 0 ? (
        <div
          role="alert"
          style={{ fontSize: 12, fontWeight: 900, color: t.spills, lineHeight: 1.45 }}
        >
          {blocked === 1
            ? "⛔ Full - nothing more is being added, or the photo would print on the next page. Shorten the wording to carry on."
            : `⛔ Full - ${group(blocked)} characters were not added, or the photo would print on the next page. Shorten the wording to carry on.`}
        </div>
      ) : null}
    </div>
  );
}
