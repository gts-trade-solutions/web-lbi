"use client";

import React, { useState } from "react";

/**
 * The spelling checker used by every form that takes a point's wording.
 *
 * It lived inside the project page, which meant the Edit box on the Route
 * map - a different screen, with its own dark styling - had no spell check
 * at all. Moving it here lets both screens run the SAME checker, so a
 * correction made in either place behaves identically and there is only
 * one copy to keep right.
 *
 * Both colour schemes are built in: pass `dark` on a dark background.
 */

export type SpellMiss = { word: string; suggestions: string[]; count: number };

/** One grammar problem, with the exact span it covers in that field's text. */
export type GrammarMiss = {
  rule: string;
  message: string;
  start: number;
  end: number;
  text: string;
  suggestion: string;
};

function authHeaders(): Record<string, string> {
  const token =
    typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
  return token ? { Authorization: `Bearer ${token}` } : {};
}

/**
 * Where a grammar finding's wording actually sits in `src` right now, and
 * `src` with the suggestion put in its place.
 *
 * The position the checker reported is only trusted when the text at that
 * position is still the text the finding claims - the writer may have typed
 * more since the check ran, which moves everything after it. Failing that,
 * the phrase is looked up, but ONLY when the field holds it once, so a fix
 * can never land in the wrong sentence. `at` is -1 when it cannot be placed
 * safely, and then `next` is `src` byte for byte.
 */
export function placeGrammarFix(src: string, issue: GrammarMiss): { at: number; next: string } {
  const unchanged = { at: -1, next: src };
  if (!issue || typeof src !== "string") return unchanged;
  if (!issue.text || issue.suggestion === issue.text) return unchanged;

  let at = -1;
  if (src.slice(issue.start, issue.end) === issue.text) {
    at = issue.start;
  } else {
    const first = src.indexOf(issue.text);
    if (first >= 0 && first === src.lastIndexOf(issue.text)) at = first;
  }
  if (at < 0) return unchanged;

  return {
    at,
    next: src.slice(0, at) + issue.suggestion + src.slice(at + issue.text.length),
  };
}

export type SpellCheckApi = {
  spellBusy: boolean;
  spellRun: boolean;
  spellDesc: SpellMiss[];
  spellRem: SpellMiss[];
  grammarDesc: GrammarMiss[];
  grammarRem: GrammarMiss[];
  runSpellCheck: () => void | Promise<void>;
  applySpellFix: (field: "description" | "remarks", token: string, sug: string) => void;
  applyGrammarFix: (field: "description" | "remarks", issue: GrammarMiss) => void;
  ignoreSpellWord: (token: string) => void;
  /**
   * Clear the findings. A form that stays mounted between points - the
   * Route map's Edit box does - would otherwise still be showing the
   * mistakes found in the PREVIOUS point when the next one is opened.
   */
  resetSpellCheck: () => void;
  /** Why the check could not run, if it could not. */
  spellErr: string;
};

export function useSpellCheck(
  description: string,
  setDescription: React.Dispatch<React.SetStateAction<string>>,
  remarksAction: string,
  setRemarksAction: React.Dispatch<React.SetStateAction<string>>
): SpellCheckApi {
  const [spellBusy, setSpellBusy] = useState(false);
  const [spellRun, setSpellRun] = useState(false);
  const [spellDesc, setSpellDesc] = useState<SpellMiss[]>([]);
  const [spellRem, setSpellRem] = useState<SpellMiss[]>([]);
  const [grammarDesc, setGrammarDesc] = useState<GrammarMiss[]>([]);
  const [grammarRem, setGrammarRem] = useState<GrammarMiss[]>([]);
  // Set when the check could not be RUN - the session timed out, or the
  // server did not answer. Without this a failure looked exactly like a
  // clean result: empty findings and a green "No spelling mistakes found",
  // telling the surveyor their wording was fine when nothing had been read.
  const [spellErr, setSpellErr] = useState("");

  const runSpellCheck = async () => {
    setSpellBusy(true);
    setSpellErr("");
    try {
      let ignore: string[] = [];
      try {
        ignore = JSON.parse(localStorage.getItem("lbi_spell_ignore") || "[]");
      } catch {}
      const res = await fetch("/api/spellcheck", {
        method: "POST",
        credentials: "include",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        body: JSON.stringify({ fields: { description, remarks: remarksAction }, ignore }),
      });
      const data = await res.json().catch(() => ({} as any));
      if (!res.ok || !data?.results) {
        setSpellDesc([]);
        setSpellRem([]);
        setGrammarDesc([]);
        setGrammarRem([]);
        setSpellRun(false);
        setSpellErr(
          res.status === 401
            ? "Could not check your wording - you have been signed out. Sign in again, then try."
            : "Could not check your wording just now. It has not been read, so try again."
        );
        return;
      }
      setSpellDesc(Array.isArray(data.results.description) ? data.results.description : []);
      setSpellRem(Array.isArray(data.results.remarks) ? data.results.remarks : []);
      // A server that only knows about spelling simply sends no grammar.
      const g = data.grammar || {};
      setGrammarDesc(Array.isArray(g.description) ? g.description : []);
      setGrammarRem(Array.isArray(g.remarks) ? g.remarks : []);
      setSpellRun(true);
    } catch {
      setSpellDesc([]);
      setSpellRem([]);
      setGrammarDesc([]);
      setGrammarRem([]);
      setSpellRun(false);
      setSpellErr("Could not check your wording just now. It has not been read, so try again.");
    } finally {
      setSpellBusy(false);
    }
  };

  // Replace every whole-word occurrence of a misspelled token with the
  // chosen fix, matching the capitalisation of each occurrence.
  const applySpellFix = (field: "description" | "remarks", token: string, sug: string) => {
    const esc = token.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    // Case-INSENSITIVE. One finding covers "Widht" and "widht" alike -
    // they are counted together - so a case-sensitive replace fixed only
    // the occurrences that matched the first one seen, quietly left the
    // rest misspelled, and still dropped the row as if it were done.
    const re = new RegExp(`(^|[^A-Za-z'’])(${esc})(?![A-Za-z'’])`, "gi");
    // Each occurrence keeps its own capitalisation, so a field typed in
    // capitals stays in capitals instead of gaining a stray "Height".
    const cased = (hit: string) => {
      if (/[A-Z]/.test(hit) && hit === hit.toUpperCase()) return sug.toUpperCase();
      if (/^[A-Z]/.test(hit)) return sug.charAt(0).toUpperCase() + sug.slice(1);
      return sug;
    };
    const doReplace = (s: string) => s.replace(re, (_m, p1, hit) => `${p1}${cased(hit)}`);
    if (field === "description") {
      setDescription((s) => doReplace(s));
      setSpellDesc((l) => l.filter((x) => x.word !== token));
    } else {
      setRemarksAction((s) => doReplace(s));
      setSpellRem((l) => l.filter((x) => x.word !== token));
    }
  };

  /**
   * Put the suggested wording in place of the span the finding covers, and
   * bring the rest of this field's findings back into step with the text.
   *
   * The replacement itself goes through placeGrammarFix inside a state
   * updater, so it always reads the wording as it stands at that instant -
   * two Fix presses in a row can never undo one another.
   */
  const applyGrammarFix = (field: "description" | "remarks", issue: GrammarMiss) => {
    const src = field === "description" ? description : remarksAction;
    const { at } = placeGrammarFix(src, issue);
    const apply = (cur: string) => placeGrammarFix(cur, issue).next;

    const sameRow = (x: GrammarMiss) =>
      x.rule === issue.rule && x.start === issue.start && x.end === issue.end && x.text === issue.text;

    // The fixed row always goes. When the wording could not be placed at all
    // - the surveyor has rewritten that part since the check ran - that is
    // all that happens: the text is left completely alone.
    const retune = (l: GrammarMiss[]) => {
      const rest = l.filter((x) => !sameRow(x));
      if (at < 0) return rest;
      // The others were measured against the text BEFORE this fix. Anything
      // that overlapped the corrected span no longer describes what is there,
      // and anything after it has moved. Every fix re-checks its own wording
      // before touching the text, so a position that drifts is never unsafe.
      const shift = at - issue.start + (issue.suggestion.length - issue.text.length);
      return rest
        .filter((x) => x.end <= issue.start || x.start >= issue.end)
        .map((x) =>
          x.start >= issue.end && shift !== 0
            ? { ...x, start: x.start + shift, end: x.end + shift }
            : x
        );
    };

    if (field === "description") {
      if (at >= 0) setDescription(apply);
      setGrammarDesc(retune);
    } else {
      if (at >= 0) setRemarksAction(apply);
      setGrammarRem(retune);
    }
  };

  // Teach the checker a word (persist in this browser) so it stops flagging it.
  const ignoreSpellWord = (token: string) => {
    const w = token.replace(/['’]/g, "").toLowerCase();
    try {
      const cur: string[] = JSON.parse(localStorage.getItem("lbi_spell_ignore") || "[]");
      if (!cur.includes(w)) {
        cur.push(w);
        localStorage.setItem("lbi_spell_ignore", JSON.stringify(cur));
      }
    } catch {}
    const strip = (t: string) => t.replace(/['’]/g, "").toLowerCase();
    setSpellDesc((l) => l.filter((x) => strip(x.word) !== w));
    setSpellRem((l) => l.filter((x) => strip(x.word) !== w));
  };

  const resetSpellCheck = () => {
    setSpellDesc([]);
    setSpellRem([]);
    setGrammarDesc([]);
    setGrammarRem([]);
    setSpellRun(false);
    setSpellBusy(false);
    setSpellErr("");
  };

  return {
    spellBusy,
    spellRun,
    spellDesc,
    spellRem,
    grammarDesc,
    grammarRem,
    runSpellCheck,
    applySpellFix,
    applyGrammarFix,
    ignoreSpellWord,
    resetSpellCheck,
    spellErr,
  };
}

type Theme = {
  btnBorder: string;
  btnBg: string;
  btnColor: string;
  okColor: string;
  panelBorder: string;
  panelBg: string;
  headColor: string;
  wordColor: string;
  wavy: string;
  arrow: string;
  sugBorder: string;
  sugBg: string;
  sugColor: string;
  ignoreBorder: string;
  ignoreBg: string;
  ignoreColor: string;
  muted: string;
  // Grammar reads in a second colour, so a wording problem is never
  // mistaken for a misspelled word sitting in the same panel.
  gramColor: string;
  gramBorder: string;
  gramBg: string;
  gramBtnColor: string;
};

const LIGHT: Theme = {
  btnBorder: "#C7D2FE", btnBg: "#EEF2FF", btnColor: "#3730A3", okColor: "#067647",
  panelBorder: "#FECACA", panelBg: "#FFFBFA", headColor: "#6B7280",
  wordColor: "#B42318", wavy: "#F97066", arrow: "#98A2B3",
  sugBorder: "#A6F4C5", sugBg: "#ECFDF3", sugColor: "#067647",
  ignoreBorder: "#E5E7EB", ignoreBg: "#fff", ignoreColor: "#475467", muted: "#98A2B3",
  gramColor: "#B54708", gramBorder: "#FEC84B", gramBg: "#FFFAEB", gramBtnColor: "#B54708",
};

// Tuned against the Route map's modal (#0f172a card, #0b1220 inputs) so the
// findings read as part of that dialog rather than a white panel dropped in.
const DARK: Theme = {
  btnBorder: "#3730A3", btnBg: "#1E1B4B", btnColor: "#C7D2FE", okColor: "#6EE7B7",
  panelBorder: "#7F1D1D", panelBg: "#2A1316", headColor: "#94A3B8",
  wordColor: "#FCA5A5", wavy: "#F87171", arrow: "#64748B",
  sugBorder: "#166534", sugBg: "#0B2E1C", sugColor: "#86EFAC",
  ignoreBorder: "#334155", ignoreBg: "#0B1220", ignoreColor: "#CBD5E1", muted: "#64748B",
  gramColor: "#FCD34D", gramBorder: "#92400E", gramBg: "#2A1F0B", gramBtnColor: "#FDE68A",
};

/** The "Check spelling & grammar" button and its all-clear message. */
export function SpellCheckButton({
  spell,
  dark = false,
}: {
  spell: SpellCheckApi;
  dark?: boolean;
}) {
  const t = dark ? DARK : LIGHT;
  const { spellBusy, spellRun, spellDesc, spellRem, runSpellCheck } = spell;
  // All four lists have to be empty before the all-clear is shown. Counting
  // only the spelling ones would say "nothing found" while wording problems
  // were listed right underneath it.
  const allClear =
    spellDesc.length === 0 &&
    spellRem.length === 0 &&
    spell.grammarDesc.length === 0 &&
    spell.grammarRem.length === 0;
  return (
    <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
      <button
        type="button"
        onClick={runSpellCheck}
        disabled={spellBusy}
        style={{
          padding: "9px 16px",
          borderRadius: 12,
          border: `1px solid ${t.btnBorder}`,
          background: t.btnBg,
          color: t.btnColor,
          fontWeight: 800,
          fontSize: 13,
          cursor: "pointer",
          opacity: spellBusy ? 0.7 : 1,
        }}
        title="Check Observation and Remarks for spelling and grammar mistakes"
      >
        {spellBusy ? "Checking…" : "🔤 Check spelling & grammar"}
      </button>
      {spellRun && !spellBusy && allClear ? (
        <span style={{ fontSize: 13, fontWeight: 800, color: t.okColor }}>
          {"✓ No spelling or grammar mistakes found"}
        </span>
      ) : null}
      {spell.spellErr && !spellBusy ? (
        <span style={{ fontSize: 13, fontWeight: 800, color: t.wordColor, maxWidth: 420 }}>
          {"\u26A0 " + spell.spellErr}
        </span>
      ) : null}
    </div>
  );
}

/** What the Fix button will actually do, in words, for its tooltip. */
function grammarFixHint(g: GrammarMiss): string {
  const was = g.text.replace(/\s+/g, " ");
  const now = g.suggestion.replace(/\s+/g, " ");
  if (g.suggestion === "") return `Remove "${was}"`;
  if (g.suggestion.trim() === "") return "Correct the spacing";
  return `Change "${was}" to "${now}"`;
}

/**
 * The mistakes found in ONE field, rendered directly beneath that field so
 * a correction sits next to the text it belongs to instead of in a single
 * list further down the form.
 */
export function SpellCheckFindings({
  spell,
  field,
  dark = false,
  label,
}: {
  spell: SpellCheckApi;
  field: "description" | "remarks";
  dark?: boolean;
  label?: string;
}) {
  const t = dark ? DARK : LIGHT;
  const { applySpellFix, applyGrammarFix, ignoreSpellWord } = spell;
  const list = field === "description" ? spell.spellDesc : spell.spellRem;
  const gram = field === "description" ? spell.grammarDesc : spell.grammarRem;
  if (!list.length && !gram.length) return null;
  return (
    <div
      style={{
        border: `1px solid ${t.panelBorder}`,
        background: t.panelBg,
        borderRadius: 12,
        padding: 12,
        display: "grid",
        gap: 6,
        marginTop: 8,
      }}
    >
      <div
        style={{
          fontSize: 12,
          fontWeight: 800,
          color: t.headColor,
          textTransform: "uppercase",
          letterSpacing: 0.3,
        }}
      >
        {label || (field === "description" ? "In Description" : "In Remarks / Action")}
      </div>
      {list.map((m) => (
        <div key={m.word} style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
          <span
            style={{
              fontWeight: 800,
              color: t.wordColor,
              textDecoration: `underline wavy ${t.wavy}`,
            }}
          >
            {m.word}
          </span>
          <span style={{ color: t.arrow }}>{"→"}</span>
          {m.suggestions.length ? (
            m.suggestions.map((s) => (
              <button
                key={s}
                type="button"
                onClick={() => applySpellFix(field, m.word, s)}
                style={{
                  padding: "4px 10px",
                  borderRadius: 999,
                  border: `1px solid ${t.sugBorder}`,
                  background: t.sugBg,
                  color: t.sugColor,
                  fontWeight: 800,
                  fontSize: 13,
                  cursor: "pointer",
                }}
              >
                {/^[A-Z]/.test(m.word) ? s.charAt(0).toUpperCase() + s.slice(1) : s}
              </button>
            ))
          ) : (
            <span style={{ fontSize: 12, color: t.muted }}>no suggestion</span>
          )}
          <button
            type="button"
            onClick={() => ignoreSpellWord(m.word)}
            style={{
              padding: "4px 10px",
              borderRadius: 999,
              border: `1px solid ${t.ignoreBorder}`,
              background: t.ignoreBg,
              color: t.ignoreColor,
              fontWeight: 700,
              fontSize: 12,
              cursor: "pointer",
              marginLeft: "auto",
            }}
            title="Not a mistake — stop flagging this word on this computer"
          >
            Ignore
          </button>
        </div>
      ))}
      {gram.map((g, i) => (
        <div
          key={`${g.rule}-${g.start}-${g.end}-${i}`}
          style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}
        >
          <span style={{ fontWeight: 700, color: t.gramColor, fontSize: 13 }}>{g.message}</span>
          <button
            type="button"
            onClick={() => applyGrammarFix(field, g)}
            style={{
              padding: "4px 10px",
              borderRadius: 999,
              border: `1px solid ${t.gramBorder}`,
              background: t.gramBg,
              color: t.gramBtnColor,
              fontWeight: 800,
              fontSize: 12,
              cursor: "pointer",
              marginLeft: "auto",
            }}
            title={grammarFixHint(g)}
          >
            {"Fix"}
          </button>
        </div>
      ))}
    </div>
  );
}
