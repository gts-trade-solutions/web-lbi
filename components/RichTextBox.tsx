"use client";

// The Word-like editing box used for the report's Conclusion and for its
// Route Summary text.
//
// It is one component so both boxes behave the same way, and so the things a
// person expects from Word - a font, a point size, a colour, a table whose
// rows and columns can be added and taken away, and a paste that keeps its
// formatting instead of dragging half a stylesheet in - exist in one place.
//
// Everything the toolbar offers is something the Word and PDF export really
// prints; see conclusionHtmlToOoxml in lib/reenaTemplateExport.ts.

import React, { useCallback, useEffect, useRef, useState } from "react";
import { toast } from "./Toast";
import { confirmDialog } from "./ConfirmDialog";
import { FONT_FAMILIES, FONT_SIZES_PT, cleanPastedHtml, textToHtml } from "../lib/richText";

/* ------------------------------------------------------------------ *
 *  The look of a table made or pasted into the box
 * ------------------------------------------------------------------ */
export const CELL_CSS = "border:1px solid #BFC6CF;padding:6px 8px;vertical-align:top";
export const HEAD_CSS =
  "border:1px solid #BFC6CF;padding:6px 8px;background-color:#F2F4F7;text-align:left";

/** The colours the text-colour button offers, Word's top row. */
const TEXT_COLOURS: Array<{ hex: string; name: string }> = [
  { hex: "#111111", name: "Black" },
  { hex: "#B42318", name: "Red" },
  { hex: "#B54708", name: "Orange" },
  { hex: "#027A48", name: "Green" },
  { hex: "#175CD3", name: "Blue" },
  { hex: "#6941C6", name: "Purple" },
  { hex: "#475467", name: "Grey" },
];

type Simple = {
  cmd: string;
  label: string;
  title: string;
  style?: "b" | "i" | "u" | "s" | "hi";
  value?: string;
  /** Run with styleWithCSS on - the colour commands need it. */
  css?: boolean;
  /** Which queryCommandState tells us the button is on. */
  state?: string;
};

const TOOLS: Array<Simple | { sep: true }> = [
  { cmd: "bold", label: "B", title: "Bold (Ctrl+B)", style: "b", state: "bold" },
  { cmd: "italic", label: "I", title: "Italic (Ctrl+I)", style: "i", state: "italic" },
  { cmd: "underline", label: "U", title: "Underline (Ctrl+U)", style: "u", state: "underline" },
  { cmd: "strikeThrough", label: "S", title: "Strikethrough", style: "s", state: "strikeThrough" },
  { sep: true },
  {
    cmd: "hiliteColor",
    value: "#FFFF00",
    css: true,
    label: "✎",
    title: "Highlight the selected words (yellow)",
    style: "hi",
  },
  { cmd: "hiliteColor", value: "transparent", css: true, label: "✎×", title: "Remove the highlight" },
  { sep: true },
  { cmd: "insertUnorderedList", label: "• List", title: "Bulleted list", state: "insertUnorderedList" },
  { cmd: "insertOrderedList", label: "1. List", title: "Numbered list", state: "insertOrderedList" },
  { sep: true },
  { cmd: "justifyLeft", label: "≡←", title: "Align left", state: "justifyLeft" },
  { cmd: "justifyCenter", label: "≡", title: "Centre", state: "justifyCenter" },
  { cmd: "justifyRight", label: "→≡", title: "Align right", state: "justifyRight" },
  { cmd: "justifyFull", label: "≡≡", title: "Justify", state: "justifyFull" },
  { sep: true },
  { cmd: "removeFormat", label: "✕ Format", title: "Clear the formatting on the selected words" },
  { cmd: "undo", label: "↶", title: "Undo (Ctrl+Z)" },
  { cmd: "redo", label: "↷", title: "Redo (Ctrl+Y)" },
];

export type RichTextBoxProps = {
  /** Starting markup. The box is uncontrolled afterwards, so the caret never jumps. */
  html: string;
  /** The live element, so the page can read its innerHTML when saving. */
  innerRef: React.MutableRefObject<HTMLDivElement | null>;
  /** Called when the box loses focus, with everything in it. */
  onHtml: (html: string) => void;
  /** Called the first time anything is changed. */
  onTouched?: () => void;
  /** Show the table buttons. */
  tables?: boolean;
  minHeight?: number;
  maxHeight?: number;
  /** Anything extra for the end of the toolbar - the Conclusion's picture button. */
  extraTools?: React.ReactNode;
  ariaLabel?: string;
};

const btn = (on?: boolean, danger?: boolean, disabled?: boolean): React.CSSProperties => ({
  minWidth: 32,
  padding: "4px 8px",
  borderRadius: 8,
  border: "1px solid " + (danger ? "#FDA29B" : on ? "#84CAFF" : "#E5E7EB"),
  background: danger ? "#FEF3F2" : on ? "#EFF8FF" : "#fff",
  color: danger ? "#B42318" : "#344054",
  fontSize: 13,
  fontWeight: 700,
  cursor: disabled ? "not-allowed" : "pointer",
  opacity: disabled ? 0.45 : 1,
  lineHeight: 1.4,
  whiteSpace: "nowrap",
});

const pick: React.CSSProperties = {
  padding: "4px 6px",
  borderRadius: 8,
  border: "1px solid #E5E7EB",
  background: "#fff",
  color: "#344054",
  fontSize: 12,
  fontWeight: 700,
  cursor: "pointer",
  outline: "none",
  maxWidth: 140,
};

export default function RichTextBox({
  html,
  innerRef,
  onHtml,
  onTouched,
  tables = false,
  minHeight = 200,
  maxHeight = 360,
  extraTools,
  ariaLabel = "Report text",
}: RichTextBoxProps) {
  // What the toolbar should show as switched on, and what the cursor sits in.
  const [state, setState] = useState<Record<string, boolean>>({});
  const [sizeNow, setSizeNow] = useState<string>("");
  const [fontNow, setFontNow] = useState<string>("");
  const [inTable, setInTable] = useState(false);
  const [colourOpen, setColourOpen] = useState(false);
  // Where the cursor was before the mouse went to a dropdown, which takes
  // the selection away from the box.
  const saved = useRef<Range | null>(null);

  // Told every time, not just the first: the page can put the standard
  // wording back, which un-touches the box, and the next edit has to count
  // again or the standard wording would overwrite it.
  const markTouched = useCallback(() => {
    onTouched?.();
  }, [onTouched]);

  /** Is this node inside our own box? */
  const owns = useCallback(
    (node: Node | null): boolean => {
      const el = innerRef.current;
      return !!(el && node && el.contains(node));
    },
    [innerRef]
  );

  const cellAt = useCallback((): HTMLTableCellElement | null => {
    const el = innerRef.current;
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!el || !sel || sel.rangeCount === 0) return null;
    let node: Node | null = sel.getRangeAt(0).startContainer;
    if (!el.contains(node)) return null;
    while (node && node !== el) {
      const tag = (node as HTMLElement).tagName;
      if (tag === "TD" || tag === "TH") return node as HTMLTableCellElement;
      node = node.parentNode;
    }
    return null;
  }, [innerRef]);

  /* ---------- keep the toolbar in step with the cursor ---------- */
  const refresh = useCallback(() => {
    const el = innerRef.current;
    if (!el || typeof window === "undefined") return;
    const sel = window.getSelection();
    const inside = !!sel && sel.rangeCount > 0 && owns(sel.getRangeAt(0).startContainer);
    if (!inside) return;
    saved.current = sel!.getRangeAt(0).cloneRange();

    const next: Record<string, boolean> = {};
    for (const t of TOOLS) {
      if ("sep" in t || !t.state) continue;
      try {
        next[t.state] = document.queryCommandState(t.state);
      } catch {
        next[t.state] = false;
      }
    }
    setState((prev) => {
      const same = Object.keys(next).every((k) => prev[k] === next[k]);
      return same && Object.keys(prev).length === Object.keys(next).length ? prev : next;
    });

    // The size and the font under the cursor, read off the markup itself so
    // the boxes show what is really set rather than what was last chosen.
    let node: Node | null = sel!.getRangeAt(0).startContainer;
    let size = "";
    let font = "";
    while (node && node !== el) {
      if (node.nodeType === 1) {
        const st = (node as HTMLElement).style;
        if (!size && st?.fontSize) {
          const pt = parseFloat(st.fontSize);
          if (Number.isFinite(pt)) size = String(Math.round(/px$/i.test(st.fontSize) ? pt * 0.75 : pt));
        }
        if (!font && st?.fontFamily) font = st.fontFamily.split(",")[0].replace(/["']/g, "").trim();
        if (!font && (node as HTMLElement).tagName === "FONT") {
          font = ((node as HTMLElement).getAttribute("face") || "").trim();
        }
      }
      node = node.parentNode;
    }
    setSizeNow(size);
    setFontNow(font);
    setInTable(!!cellAt());
  }, [cellAt, innerRef, owns]);

  useEffect(() => {
    const onSel = () => refresh();
    document.addEventListener("selectionchange", onSel);
    return () => document.removeEventListener("selectionchange", onSel);
  }, [refresh]);

  /** Put the cursor back where it was before a dropdown stole it. */
  const restore = useCallback(() => {
    const el = innerRef.current;
    if (!el) return;
    el.focus();
    const r = saved.current;
    if (!r || !owns(r.startContainer)) return;
    const sel = window.getSelection();
    if (!sel) return;
    sel.removeAllRanges();
    sel.addRange(r);
  }, [innerRef, owns]);

  /* ---------- the plain toolbar commands ---------- */
  // document.execCommand is the only API a contentEditable box has for this.
  // It is deprecated and every browser still implements it; it is what a
  // lightweight in-page editor uses.
  const run = useCallback(
    (cmd: string, value?: string, useCss?: boolean) => {
      const el = innerRef.current;
      if (!el) return;
      el.focus();
      try {
        // Normally off, so the browser writes real <b>/<i>/<u> tags rather
        // than styled spans. The colour commands are the exception: they
        // only work with CSS styling on.
        document.execCommand("styleWithCSS", false, useCss ? "true" : "false");
      } catch {
        /* not supported - tags are the default anyway */
      }
      try {
        document.execCommand(cmd, false, value);
      } catch {
        /* a command the browser refuses is a no-op, never a crash */
      }
      if (useCss) {
        try {
          document.execCommand("styleWithCSS", false, "false");
        } catch {
          /* ignore */
        }
      }
      markTouched();
      refresh();
    },
    [innerRef, markTouched, refresh]
  );

  /**
   * With nothing selected there is nothing to re-size or re-colour, so take
   * the word the cursor is sitting in - which is what a person means.
   * Returns false when there is not even a word there.
   */
  const selectWordIfEmpty = useCallback((): boolean => {
    const sel = typeof window !== "undefined" ? window.getSelection() : null;
    if (!sel || sel.rangeCount === 0) return false;
    if (!sel.isCollapsed) return true;
    const r = sel.getRangeAt(0);
    const node = r.startContainer;
    if (node.nodeType !== 3) return false;
    const text = node.nodeValue || "";
    let a = r.startOffset;
    let b = r.startOffset;
    while (a > 0 && !/\s/.test(text.charAt(a - 1))) a -= 1;
    while (b < text.length && !/\s/.test(text.charAt(b))) b += 1;
    if (b <= a) return false;
    const w = document.createRange();
    w.setStart(node, a);
    w.setEnd(node, b);
    sel.removeAllRanges();
    sel.addRange(w);
    return true;
  }, []);

  /* ---------- size and font, which execCommand cannot do in points ---------- */
  const applySize = useCallback(
    (pt: string) => {
      const el = innerRef.current;
      if (!el || !pt) return;
      restore();
      if (!selectWordIfEmpty()) {
        toast("Select the words first, then choose the size.");
        return;
      }
      // execCommand only knows the seven old HTML sizes, so size 7 is used as
      // a marker and every tag it leaves behind is swapped for a real one.
      try {
        document.execCommand("styleWithCSS", false, "false");
        document.execCommand("fontSize", false, "7");
      } catch {
        /* ignore */
      }
      const marked = Array.from(el.querySelectorAll('font[size="7"]'));
      const made: HTMLElement[] = [];
      for (const f of marked) {
        const span = document.createElement("span");
        span.style.fontSize = `${pt}pt`;
        while (f.firstChild) span.appendChild(f.firstChild);
        f.parentNode?.replaceChild(span, f);
        made.push(span);
      }
      // A size inside the new span would win over the one just set.
      for (const span of made) {
        span.querySelectorAll<HTMLElement>("[style*='font-size']").forEach((kid) => {
          kid.style.fontSize = "";
          if (!kid.getAttribute("style")) kid.removeAttribute("style");
        });
        span.querySelectorAll('font[size]').forEach((kid) => kid.removeAttribute("size"));
      }
      if (made.length) {
        const r = document.createRange();
        r.setStartBefore(made[0]);
        r.setEndAfter(made[made.length - 1]);
        const sel = window.getSelection();
        sel?.removeAllRanges();
        sel?.addRange(r);
      }
      el.focus();
      markTouched();
      setSizeNow(String(pt));
      refresh();
    },
    [innerRef, markTouched, refresh, restore, selectWordIfEmpty]
  );

  /** One step up or down the list of sizes, the way Word's A▲ A▼ work. */
  const stepSize = useCallback(
    (dir: 1 | -1) => {
      const now = Number(sizeNow) || 0;
      let next: number;
      if (!now) {
        // Nothing set yet: the report prints these lines at 16pt.
        next = dir > 0 ? 18 : 14;
      } else {
        const i = FONT_SIZES_PT.indexOf(now);
        if (i >= 0) next = FONT_SIZES_PT[Math.min(FONT_SIZES_PT.length - 1, Math.max(0, i + dir))];
        else next = Math.min(48, Math.max(8, now + dir * 2));
      }
      applySize(String(next));
    },
    [applySize, sizeNow]
  );

  const applyFont = useCallback(
    (name: string) => {
      restore();
      if (!selectWordIfEmpty()) {
        toast("Select the words first, then choose the font.");
        return;
      }
      run("fontName", name || "inherit", true);
    },
    [restore, run, selectWordIfEmpty]
  );

  const applyColour = useCallback(
    (hex: string) => {
      setColourOpen(false);
      restore();
      if (!selectWordIfEmpty()) {
        toast("Select the words first, then choose the colour.");
        return;
      }
      run("foreColor", hex, true);
    },
    [restore, run, selectWordIfEmpty]
  );

  /* ---------- tables, which execCommand has no support for at all ---------- */
  const tableAt = useCallback(() => {
    const el = innerRef.current;
    const cell = cellAt();
    if (!el || !cell) {
      // The buttons are greyed out until the cursor is in a table, so this
      // only happens if one is pressed before the cursor has moved there.
      toast("Click inside the table first, then use this button.");
      return null;
    }
    const row = cell.parentElement as HTMLTableRowElement | null;
    const table = cell.closest("table") as HTMLTableElement | null;
    if (!row || !table || !el.contains(table)) return null;
    return { cell, row, table };
  }, [cellAt, innerRef]);

  const afterTableEdit = useCallback(() => {
    innerRef.current?.focus();
    markTouched();
    refresh();
  }, [innerRef, markTouched, refresh]);

  const insertTable = useCallback(() => {
    const el = innerRef.current;
    if (!el) return;
    restore();
    el.focus();
    const cols = 3;
    const head = Array.from({ length: cols }, (_, i) => `<th style="${HEAD_CSS}">Heading ${i + 1}</th>`).join("");
    const blank =
      "<tr>" + Array.from({ length: cols }, () => `<td style="${CELL_CSS}"><br></td>`).join("") + "</tr>";
    const markup =
      `<table border="1" style="border-collapse:collapse;width:100%;margin:8px 0">` +
      `<tbody><tr>${head}</tr>${blank}${blank}</tbody></table>` +
      // Somewhere to carry on typing: a table at the very end of the box
      // leaves nowhere to put the cursor after it.
      "<p><br></p>";
    try {
      document.execCommand("insertHTML", false, markup);
    } catch {
      el.insertAdjacentHTML("beforeend", markup);
    }
    afterTableEdit();
  }, [afterTableEdit, innerRef, restore]);

  const newCell = (head: boolean) => {
    const c = document.createElement(head ? "th" : "td");
    c.setAttribute("style", head ? HEAD_CSS : CELL_CSS);
    c.innerHTML = head ? "Heading" : "<br>";
    return c;
  };

  const addRow = useCallback(
    (where: "above" | "below") => {
      const t = tableAt();
      if (!t) return;
      const tr = document.createElement("tr");
      for (let i = 0; i < t.row.cells.length; i += 1) tr.appendChild(newCell(false));
      t.row.parentNode?.insertBefore(tr, where === "above" ? t.row : t.row.nextSibling);
      afterTableEdit();
    },
    [afterTableEdit, tableAt]
  );

  const addColumn = useCallback(
    (where: "left" | "right") => {
      const t = tableAt();
      if (!t) return;
      const at = t.cell.cellIndex + (where === "right" ? 1 : 0);
      Array.from(t.table.rows).forEach((r) => {
        // A heading row keeps heading cells, so a new column gets a heading
        // at the top and plain cells below it.
        const head = !!r.cells[0] && r.cells[0].tagName === "TH";
        r.insertBefore(newCell(head), r.cells[at] || null);
      });
      afterTableEdit();
    },
    [afterTableEdit, tableAt]
  );

  const deleteRow = useCallback(() => {
    const t = tableAt();
    if (!t) return;
    // Taking the last row away would leave an invisible empty table behind,
    // which is worse than nothing.
    if (t.table.rows.length <= 1) t.table.remove();
    else t.row.remove();
    afterTableEdit();
  }, [afterTableEdit, tableAt]);

  const deleteColumn = useCallback(() => {
    const t = tableAt();
    if (!t) return;
    const at = t.cell.cellIndex;
    if (t.row.cells.length <= 1) t.table.remove();
    else Array.from(t.table.rows).forEach((r) => { if (r.cells[at]) r.deleteCell(at); });
    afterTableEdit();
  }, [afterTableEdit, tableAt]);

  const deleteTable = useCallback(async () => {
    const t = tableAt();
    if (!t) return;
    const ok = await confirmDialog("Remove this table?", { confirmText: "Remove table" });
    if (!ok) return;
    t.table.remove();
    afterTableEdit();
  }, [afterTableEdit, tableAt]);

  const TABLE_TOOLS: Array<{ label: string; title: string; run: () => void; danger?: boolean; always?: boolean }> = [
    { label: "⊞ Table", title: "Put a table here (3 columns, with a heading row)", run: insertTable, always: true },
    { label: "↑ Row", title: "Add a row above the one the cursor is in", run: () => addRow("above") },
    { label: "↓ Row", title: "Add a row below the one the cursor is in", run: () => addRow("below") },
    { label: "← Col", title: "Add a column to the left of the cursor", run: () => addColumn("left") },
    { label: "→ Col", title: "Add a column to the right of the cursor", run: () => addColumn("right") },
    { label: "− Row", title: "Delete the row the cursor is in", run: deleteRow, danger: true },
    { label: "− Col", title: "Delete the column the cursor is in", run: deleteColumn, danger: true },
    { label: "🗑 Table", title: "Remove the whole table the cursor is in", run: deleteTable, danger: true },
  ];

  /* ---------- paste ---------- */
  const onPaste = useCallback(
    (e: React.ClipboardEvent<HTMLDivElement>) => {
      const el = innerRef.current;
      const data = e.clipboardData;
      if (!el || !data) return;
      const asHtml = data.getData("text/html");
      const asText = data.getData("text/plain");
      if (!asHtml && !asText) return;
      e.preventDefault();

      const cleaned = asHtml ? cleanPastedHtml(asHtml) : { html: textToHtml(asText), droppedImages: 0 };
      const markup = cleaned.html || textToHtml(asText);
      if (!markup) return;
      try {
        document.execCommand("insertHTML", false, markup);
      } catch {
        el.insertAdjacentHTML("beforeend", markup);
      }
      if (cleaned.droppedImages > 0) {
        toast(
          cleaned.droppedImages === 1
            ? "The picture in what you pasted was left out — use 🖼 Image to add one."
            : `The ${cleaned.droppedImages} pictures in what you pasted were left out — use 🖼 Image to add one.`
        );
      }
      markTouched();
      refresh();
    },
    [innerRef, markTouched, refresh]
  );

  const sep = (
    <span style={{ width: 1, alignSelf: "stretch", background: "#E5E7EB", margin: "0 5px" }} />
  );

  return (
    <>
      <div
        style={{
          display: "flex",
          flexWrap: "wrap",
          gap: 4,
          alignItems: "center",
          border: "1px solid #D0D5DD",
          borderBottom: "none",
          borderRadius: "16px 16px 0 0",
          // The step is a grid with gap 8; pull the toolbar flush onto the box.
          marginBottom: -8,
          background: "#F9FAFB",
          padding: "7px 10px",
        }}
      >
        {/* Font and size, as Word puts them: first on the row. */}
        <select
          value={fontNow}
          title="Font"
          aria-label="Font"
          style={pick}
          onMouseDown={() => refresh()}
          onChange={(e) => applyFont(e.target.value)}
        >
          <option value="">Report font</option>
          {FONT_FAMILIES.map((f) => (
            <option key={f} value={f} style={{ fontFamily: f }}>
              {f}
            </option>
          ))}
          {fontNow && !FONT_FAMILIES.includes(fontNow) ? <option value={fontNow}>{fontNow}</option> : null}
        </select>
        <select
          value={sizeNow}
          title="Size of the words, in points"
          aria-label="Font size"
          style={{ ...pick, maxWidth: 72 }}
          onMouseDown={() => refresh()}
          onChange={(e) => applySize(e.target.value)}
        >
          <option value="">Size</option>
          {FONT_SIZES_PT.map((s) => (
            <option key={s} value={String(s)}>
              {s}
            </option>
          ))}
          {sizeNow && !FONT_SIZES_PT.includes(Number(sizeNow)) ? (
            <option value={sizeNow}>{sizeNow}</option>
          ) : null}
        </select>
        <button
          type="button"
          title="Make the selected words bigger"
          aria-label="Bigger"
          style={btn()}
          onMouseDown={(e) => { e.preventDefault(); stepSize(1); }}
        >
          A▲
        </button>
        <button
          type="button"
          title="Make the selected words smaller"
          aria-label="Smaller"
          style={btn()}
          onMouseDown={(e) => { e.preventDefault(); stepSize(-1); }}
        >
          A▼
        </button>
        {sep}

        {TOOLS.map((t, i) =>
          "sep" in t ? (
            <span
              key={`sep${i}`}
              style={{ width: 1, alignSelf: "stretch", background: "#E5E7EB", margin: "0 5px" }}
            />
          ) : (
            <button
              key={`${t.cmd}-${t.value || ""}`}
              type="button"
              title={t.title}
              aria-label={t.title}
              aria-pressed={t.state ? !!state[t.state] : undefined}
              // onMouseDown + preventDefault: a plain onClick would move focus
              // to the button first and the browser would drop the selection
              // the command is supposed to act on.
              onMouseDown={(e) => {
                e.preventDefault();
                run(t.cmd, t.value, t.css);
              }}
              style={{
                ...btn(t.state ? !!state[t.state] : false),
                background: t.style === "hi" ? "#FEF08A" : btn(t.state ? !!state[t.state] : false).background,
                fontWeight: t.style === "b" ? 900 : 700,
                fontStyle: t.style === "i" ? "italic" : "normal",
                textDecoration:
                  t.style === "u" ? "underline" : t.style === "s" ? "line-through" : "none",
              }}
            >
              {t.label}
            </button>
          )
        )}

        {/* Text colour. */}
        <span style={{ position: "relative" }}>
          <button
            type="button"
            title="Colour of the selected words"
            aria-label="Text colour"
            style={btn(colourOpen)}
            onMouseDown={(e) => { e.preventDefault(); refresh(); setColourOpen((v) => !v); }}
          >
            A<span style={{ color: "#B42318" }}>■</span>
          </button>
          {colourOpen ? (
            <span
              style={{
                position: "absolute",
                top: "calc(100% + 4px)",
                left: 0,
                zIndex: 30,
                display: "flex",
                gap: 4,
                padding: 6,
                background: "#fff",
                border: "1px solid #E5E7EB",
                borderRadius: 10,
                boxShadow: "0 8px 20px rgba(16,24,40,.12)",
              }}
            >
              {TEXT_COLOURS.map((c) => (
                <button
                  key={c.hex}
                  type="button"
                  title={c.name}
                  aria-label={c.name}
                  onMouseDown={(e) => { e.preventDefault(); applyColour(c.hex); }}
                  style={{
                    width: 20,
                    height: 20,
                    borderRadius: 5,
                    border: "1px solid #D0D5DD",
                    background: c.hex,
                    cursor: "pointer",
                  }}
                />
              ))}
            </span>
          ) : null}
        </span>

        {tables ? (
          <>
            {sep}
            {/* execCommand cannot make a table, so these work on the box's own
                markup. They are greyed out until the cursor is in a table,
                which is the only time they have anything to act on. */}
            {TABLE_TOOLS.map((t) => {
              const off = !t.always && !inTable;
              return (
                <button
                  key={t.label}
                  type="button"
                  disabled={off}
                  title={off ? `${t.title} — click inside a table first` : t.title}
                  aria-label={t.title}
                  onMouseDown={(e) => {
                    e.preventDefault();
                    if (off) return;
                    t.run();
                  }}
                  style={btn(false, t.danger, off)}
                >
                  {t.label}
                </button>
              );
            })}
          </>
        ) : null}

        {extraTools ? (
          <>
            {sep}
            {extraTools}
          </>
        ) : null}
      </div>

      <div
        ref={innerRef}
        contentEditable
        suppressContentEditableWarning
        role="textbox"
        aria-multiline="true"
        aria-label={ariaLabel}
        onInput={markTouched}
        onPaste={onPaste}
        onKeyUp={refresh}
        onMouseUp={refresh}
        onMouseDown={() => setColourOpen(false)}
        onFocus={refresh}
        onBlur={(e) => {
          // Capture into state so the text survives leaving this step (the box
          // unmounts) and is there when saving.
          onHtml((e.currentTarget as HTMLDivElement).innerHTML);
        }}
        style={{
          border: "1px solid #D0D5DD",
          borderRadius: "0 0 16px 16px",
          background: "#fff",
          padding: 16,
          maxHeight,
          minHeight,
          overflow: "auto",
          fontSize: 13,
          lineHeight: 1.5,
          color: "#1F2937",
          outline: "none",
        }}
        dangerouslySetInnerHTML={{ __html: html }}
      />
    </>
  );
}
