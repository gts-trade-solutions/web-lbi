"use client";

// Central list of every project that has an uploaded finalized report, with
// a download for each stored .docx.
import React, { useCallback, useEffect, useMemo, useState } from "react";
import { useRouter } from "next/navigation";
import { toast } from "../../../components/Toast";
import {
  ALL,
  MONTH_NAMES,
  UNDATED,
  dateFilterLabel,
  matchesDateFilter,
  matchesSearch,
  monthTally,
  yearTally,
} from "../../../lib/finishedDates";

type FinalFile = { id: string; fileName: string; size: number; createdAt: string };
type FinalProject = {
  projectId: string;
  projectName: string;
  files: FinalFile[];
  finished?: boolean;
  /** Newest uploaded finalized report, or null when none was uploaded. */
  uploadedAt?: string | null;
  /** When the project itself was created — the only date a finished
   *  project with no uploaded file has. */
  projectCreatedAt?: string | null;
  /** The newest of the two: what the list is ordered by. */
  latest?: string | null;
};

function authHeaders(): Record<string, string> {
  const t = typeof window !== "undefined" ? localStorage.getItem("auth_token") : null;
  return t ? { Authorization: `Bearer ${t}` } : {};
}
function fmtSize(n: number) {
  if (!n) return "";
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(0)} KB`;
  return `${(n / 1024 / 1024).toFixed(1)} MB`;
}
function fmtDate(s: string) {
  try {
    return new Date(s).toLocaleString();
  } catch {
    return s;
  }
}

/** Date + time, short month — the format the rest of the app uses. */
function fmtWhen(s?: string | null) {
  if (!s) return "";
  const d = new Date(s);
  if (Number.isNaN(d.getTime())) return String(s);
  return (
    d.toLocaleDateString(undefined, { day: "2-digit", month: "short", year: "numeric" }) +
    ", " +
    d.toLocaleTimeString(undefined, { hour: "2-digit", minute: "2-digit" })
  );
}

export default function FinishedProjectsPage() {
  const router = useRouter();
  const [projects, setProjects] = useState<FinalProject[]>([]);
  const [loading, setLoading] = useState(true);
  const [movingId, setMovingId] = useState("");
  const [dlId, setDlId] = useState("");
  // Free-text filter over the loaded list — project name or any of its
  // file names. Client-side: the whole list is already here.
  const [q, setQ] = useState("");
  // Date filters. "all" = every date; "none" = the projects that carry no
  // usable date, so they can still be found rather than vanishing.
  const [yearFilter, setYearFilter] = useState<string>(ALL);
  const [monthFilter, setMonthFilter] = useState<string>(ALL);

  // Generate and download the project's Word report on the fly (same as the
  // export on the project page), so a finished project can be downloaded here
  // even when no finalized file was uploaded.
  const downloadReport = async (projectId: string, name: string) => {
    try {
      setDlId(projectId);
      toast("Preparing the Word report… this can take a minute for large projects.");
      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}/export`, {
        headers: authHeaders(),
        credentials: "include",
      });
      if (!res.ok) {
        const d = await res.json().catch(() => ({}));
        throw new Error(d?.error || "Could not generate the report");
      }
      const blob = await res.blob();
      const cd = res.headers.get("content-disposition") || "";
      const m = cd.match(/filename\*?=(?:UTF-8''|")?([^";]+)/i);
      const fileName = m ? decodeURIComponent(m[1].replace(/"/g, "")) : `${name}.docx`;
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = fileName;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 5000);
      toast("Report downloaded.", "success");
    } catch (e: any) {
      toast(e?.message || "Download failed", "error");
    } finally {
      setDlId("");
    }
  };

  const moveBack = async (projectId: string, name: string) => {
    if (!window.confirm(`Move "${name}" back to active projects?`)) return;
    try {
      setMovingId(projectId);
      const res = await fetch(`/api/projects/${encodeURIComponent(projectId)}`, {
        method: "PUT",
        credentials: "include",
        headers: { "Content-Type": "application/json", ...authHeaders() },
        body: JSON.stringify({ status: "active" }),
      });
      if (!res.ok) {
        const d = await res.json().catch(() => ({}));
        throw new Error(d?.error || "Failed to move project back");
      }
      setProjects((prev) => prev.filter((p) => p.projectId !== projectId));
      toast(`Moved "${name}" back to active projects.`, "success");
    } catch (e: any) {
      toast(e?.message || "Failed to move project back", "error");
    } finally {
      setMovingId("");
    }
  };

  const load = useCallback(async () => {
    try {
      const res = await fetch(`/api/projects/finalized`, { headers: authHeaders(), credentials: "include" });
      if (res.status === 401) {
        router.replace("/login");
        return;
      }
      const data = await res.json().catch(() => ({}));
      setProjects(Array.isArray(data?.projects) ? data.projects : []);
    } catch {
      /* ignore */
    } finally {
      setLoading(false);
    }
  }, [router]);

  useEffect(() => {
    load();
  }, [load]);

  const download = async (projectId: string, f: FinalFile) => {
    try {
      const res = await fetch(
        `/api/projects/${encodeURIComponent(projectId)}/finalized/download?fileId=${encodeURIComponent(f.id)}`,
        { headers: authHeaders(), credentials: "include" }
      );
      if (!res.ok) {
        const d = await res.json().catch(() => ({}));
        throw new Error(d?.error || "Could not prepare download");
      }
      const ct = res.headers.get("content-type") || "";
      const a = document.createElement("a");
      if (ct.includes("application/json")) {
        const data = await res.json();
        if (!data?.url) throw new Error("No download URL");
        a.href = data.url;
        a.rel = "noopener";
      } else {
        const blob = await res.blob();
        a.href = URL.createObjectURL(blob);
        a.download = f.fileName;
      }
      document.body.appendChild(a);
      a.click();
      a.remove();
      if (a.href.startsWith("blob:")) setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    } catch (err: any) {
      toast(err?.message || "Download failed", "error");
    }
  };

  const needle = q.trim().toLowerCase();

  // Which years the finished projects fall in, newest first, with a count each
  // so the dropdown says how much is behind every choice.
  const yearOptions = useMemo(() => yearTally(projects), [projects]);

  // The months that actually hold something inside the chosen year, so the
  // month list never offers an empty month.
  const monthOptions = useMemo(() => monthTally(projects, yearFilter), [projects, yearFilter]);

  // A month that the chosen year doesn't have would hide everything, so drop it.
  useEffect(() => {
    if (monthFilter === ALL) return;
    if (!monthOptions.some((m) => String(m.month) === monthFilter)) setMonthFilter(ALL);
  }, [monthOptions, monthFilter]);

  // Years come and go as projects are moved back, so don't hold on to one
  // that no longer exists.
  useEffect(() => {
    if (yearFilter === ALL) return;
    if (yearFilter === UNDATED) {
      if (!yearOptions.undated) setYearFilter(ALL);
      return;
    }
    if (!yearOptions.years.some((y) => String(y.year) === yearFilter)) setYearFilter(ALL);
  }, [yearOptions, yearFilter]);

  // The date filter first, then the typed text — which searches the project's
  // name, its file names and all of its dates, so "16", "Dec", "December 2026"
  // and "16/12/2026" all find the same project.
  const shown = useMemo(
    () =>
      projects.filter(
        (p) => matchesDateFilter(p, yearFilter, monthFilter) && matchesSearch(p, needle)
      ),
    [projects, yearFilter, monthFilter, needle]
  );

  const totalFiles = shown.reduce((n, p) => n + p.files.length, 0);
  const dateFilterOn = yearFilter !== ALL || monthFilter !== ALL;
  const filterLabel = dateFilterLabel(yearFilter, monthFilter);

  return (
    <div style={S.page}>
      <div style={S.bar}>
        <button style={S.back} onClick={() => router.push("/projects")}>
          ← Projects
        </button>
        <div style={S.title}>📎 Finished projects{projects.length ? ` (${projects.length})` : ""}</div>
        <div style={{ width: 110 }} />
      </div>

      <div style={S.wrap}>
        <p style={S.lead}>
          Projects you&apos;ve marked <b>finished</b> (hidden from the main list), plus any with a
          finalized Word report uploaded. Use <b>↩ Move back to active</b> to return one to the main
          list.
        </p>

        {!loading && projects.length > 0 && (
          <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap", margin: "0 0 12px" }}>
            <input
              value={q}
              onChange={(e) => setQ(e.target.value)}
              placeholder="Search by name, file or date — try “Dec”, “16 Dec 2026”, “16/12/2026”…"
              style={{
                flex: 1,
                minWidth: 0,
                padding: "10px 12px",
                borderRadius: 10,
                border: "1px solid #D0D5DD",
                background: "#fff",
                fontSize: 14,
                outline: "none",
              }}
            />
            <select
              value={yearFilter}
              onChange={(e) => setYearFilter(e.target.value)}
              title="Show only the projects from one year"
              style={S.dateSelect}
            >
              <option value={ALL}>All years ({projects.length})</option>
              {yearOptions.years.map((y) => (
                <option key={y.year} value={String(y.year)}>
                  {y.year} ({y.count})
                </option>
              ))}
              {yearOptions.undated > 0 ? (
                <option value={UNDATED}>No date ({yearOptions.undated})</option>
              ) : null}
            </select>
            <select
              value={monthFilter}
              onChange={(e) => setMonthFilter(e.target.value)}
              title="Show only the projects from one month"
              disabled={yearFilter === UNDATED || !monthOptions.length}
              style={{
                ...S.dateSelect,
                opacity: yearFilter === UNDATED || !monthOptions.length ? 0.5 : 1,
                cursor: yearFilter === UNDATED || !monthOptions.length ? "not-allowed" : "pointer",
              }}
            >
              <option value={ALL}>All months</option>
              {monthOptions.map((m) => (
                <option key={m.month} value={String(m.month)}>
                  {MONTH_NAMES[m.month]} ({m.count})
                </option>
              ))}
            </select>
            {q || dateFilterOn ? (
              <button
                onClick={() => {
                  setQ("");
                  setYearFilter(ALL);
                  setMonthFilter(ALL);
                }}
                title="Clear the search and the date filter"
                style={{
                  padding: "10px 14px",
                  borderRadius: 10,
                  border: "1px solid #D0D5DD",
                  background: "#fff",
                  color: "#475467",
                  fontWeight: 800,
                  cursor: "pointer",
                }}
              >
                ✕ Clear
              </button>
            ) : null}
          </div>
        )}

        {loading ? (
          <div style={S.empty}>Loading…</div>
        ) : !projects.length ? (
          <div style={S.emptyCard}>
            No finished projects yet. On the Projects page, click <b>✓ Finished</b> on any project to
            move it here.
          </div>
        ) : (
          <>
            <div style={S.count}>
              {shown.length} project{shown.length === 1 ? "" : "s"} · {totalFiles} file
              {totalFiles === 1 ? "" : "s"}
              {dateFilterOn ? ` · ${filterLabel}` : ""}
              {needle || dateFilterOn ? ` · filtered from ${projects.length}` : ""}
            </div>
            {!shown.length ? (
              <div style={S.emptyCard}>
                {needle && dateFilterOn ? (
                  <>
                    Nothing matches <b>{q}</b> in <b>{filterLabel}</b>. Try <b>All years</b>, or a
                    different spelling.
                  </>
                ) : needle ? (
                  <>
                    Nothing matches <b>{q}</b>. You can search by project name, file name or date —
                    a day (<b>16</b>), a month (<b>Dec</b>), a year (<b>2026</b>) or a full date
                    (<b>16/12/2026</b>).
                  </>
                ) : (
                  <>Nothing finished in <b>{filterLabel}</b>.</>
                )}
              </div>
            ) : null}
            {shown.map((p) => (
              <div key={p.projectId} style={S.card}>
                <div style={S.head}>
                  <div style={{ minWidth: 0 }}>
                    <div style={S.pname}>📁 {p.projectName}</div>
                    <div style={{ ...S.meta, marginTop: 2 }}>
                      {p.uploadedAt
                        ? `⬆ Uploaded ${fmtWhen(p.uploadedAt)}`
                        : p.projectCreatedAt
                          ? `📅 Created ${fmtWhen(p.projectCreatedAt)}`
                          : ""}
                    </div>
                  </div>
                  <div style={{ display: "flex", gap: 8, flexShrink: 0, flexWrap: "wrap", justifyContent: "flex-end" }}>
                    <button
                      style={{ ...S.dl, opacity: dlId === p.projectId ? 0.6 : 1 }}
                      disabled={dlId === p.projectId}
                      onClick={() => downloadReport(p.projectId, p.projectName)}
                      title="Generate and download this project's Word report"
                    >
                      {dlId === p.projectId ? "Preparing…" : "⬇ Download report"}
                    </button>
                    {p.finished && (
                      <button
                        style={{ ...S.open, borderColor: "#B54708", color: "#B54708", opacity: movingId === p.projectId ? 0.6 : 1 }}
                        disabled={movingId === p.projectId}
                        onClick={() => moveBack(p.projectId, p.projectName)}
                        title="Move this project back to the active projects list"
                      >
                        {movingId === p.projectId ? "Moving…" : "↩ Move back to active"}
                      </button>
                    )}
                    <button
                      style={S.open}
                      onClick={() => router.push(`/projects/${encodeURIComponent(p.projectId)}`)}
                      title="Open this project"
                    >
                      Open ▸
                    </button>
                  </div>
                </div>
                {p.files.length ? (
                  <div style={{ display: "flex", flexDirection: "column", gap: 8, marginTop: 10 }}>
                    {p.files.map((f) => (
                      <div key={f.id} style={S.row}>
                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={S.fname}>📄 {f.fileName}</div>
                          <div style={S.meta}>
                            {fmtSize(f.size)} · {fmtDate(f.createdAt)}
                          </div>
                        </div>
                        <button style={S.dl} onClick={() => download(p.projectId, f)}>
                          ⬇ Download
                        </button>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div style={{ ...S.meta, marginTop: 10 }}>
                    Marked finished — no uploaded file. Use <b>⬇ Download report</b> to generate the
                    Word report.
                  </div>
                )}
              </div>
            ))}
          </>
        )}
      </div>
    </div>
  );
}

const S: Record<string, React.CSSProperties> = {
  page: { minHeight: "100vh", background: "#F7F8FA", fontFamily: "system-ui, Segoe UI, Arial" },
  bar: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    padding: "12px 18px",
    background: "#0f172a",
    color: "#fff",
  },
  back: {
    padding: "8px 12px",
    borderRadius: 10,
    border: "1px solid #334155",
    background: "#1e293b",
    color: "#fff",
    fontWeight: 800,
    cursor: "pointer",
  },
  title: { fontSize: 16, fontWeight: 900 },
  wrap: { maxWidth: 820, margin: "0 auto", padding: 20 },
  lead: { fontSize: 13.5, lineHeight: 1.5, color: "#667085", margin: "0 0 14px" },
  count: { fontSize: 12.5, fontWeight: 800, color: "#475467", margin: "0 0 12px" },
  dateSelect: {
    padding: "10px 10px",
    borderRadius: 10,
    border: "1px solid #D0D5DD",
    background: "#fff",
    cursor: "pointer",
    fontWeight: 700,
    fontSize: 13,
    color: "#344054",
    outline: "none",
  },
  empty: { color: "#98A2B3", fontSize: 14, padding: "24px 0", textAlign: "center" },
  emptyCard: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 16,
    padding: 24,
    color: "#667085",
    fontSize: 14,
    lineHeight: 1.6,
    textAlign: "center",
  },
  card: {
    background: "#fff",
    border: "1px solid #EAECF0",
    borderRadius: 16,
    padding: 16,
    boxShadow: "0 1px 2px rgba(16,24,40,0.06)",
    marginBottom: 12,
  },
  head: { display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10 },
  pname: { fontSize: 15, fontWeight: 900, color: "#101828", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
  open: {
    padding: "6px 12px",
    borderRadius: 9,
    border: "1px solid #D0D5DD",
    background: "#fff",
    color: "#344054",
    fontWeight: 800,
    cursor: "pointer",
    fontSize: 12.5,
    whiteSpace: "nowrap",
  },
  row: {
    display: "flex",
    alignItems: "center",
    gap: 10,
    padding: "10px 12px",
    border: "1px solid #EAECF0",
    borderRadius: 12,
    background: "#FCFCFD",
  },
  fname: { fontWeight: 800, color: "#101828", fontSize: 14, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
  meta: { fontSize: 12, color: "#98A2B3", marginTop: 2 },
  dl: {
    padding: "8px 14px",
    borderRadius: 10,
    border: "none",
    background: "#16a34a",
    color: "#fff",
    fontWeight: 800,
    cursor: "pointer",
    whiteSpace: "nowrap",
  },
};
