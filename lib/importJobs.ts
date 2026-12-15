/**
 * Imports that outlive their request.
 *
 * A 1000-page report takes far longer to rebuild than any single HTTP request
 * may last - nginx in front of this app cuts one off after ten minutes, and a
 * browser gives up sooner. So the upload answers at once with a ticket, the
 * work carries on behind it, and the page follows this record until it is done.
 *
 * Kept in memory on purpose: a job only lives for the minutes its import takes,
 * and the alternative - a table - would outlive the work it describes. A deploy
 * restarts the app and loses any job in flight, which is the same as today.
 */
export type ImportJobStatus = "working" | "done" | "failed";

export interface ImportJob {
  id: string;
  fileName: string;
  status: ImportJobStatus;
  /** What is happening right now, in words a surveyor would recognise. */
  stage: string;
  /** Progress within the stage, when it is countable. */
  done: number;
  total: number;
  startedAt: number;
  finishedAt: number | null;
  result: unknown;
  error: string | null;
}

// Finished jobs are kept briefly so a page that polls a moment late still sees
// the outcome, then dropped so this can never grow without bound.
const KEEP_FINISHED_MS = 10 * 60 * 1000;
const KEEP_STALE_MS = 6 * 60 * 60 * 1000;

const jobs = new Map<string, ImportJob>();

function sweep() {
  const now = Date.now();
  for (const [id, j] of jobs) {
    const age = now - (j.finishedAt ?? j.startedAt);
    if (j.finishedAt && age > KEEP_FINISHED_MS) jobs.delete(id);
    else if (!j.finishedAt && age > KEEP_STALE_MS) jobs.delete(id);
  }
}

export function startImportJob(fileName: string): string {
  sweep();
  const id = `imp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
  jobs.set(id, {
    id,
    fileName,
    status: "working",
    stage: "Reading the report",
    done: 0,
    total: 0,
    startedAt: Date.now(),
    finishedAt: null,
    result: null,
    error: null,
  });
  return id;
}

/** Say where the import has got to. Never throws: progress must not break it. */
export function noteImportStage(id: string, stage: string, done = 0, total = 0): void {
  const j = jobs.get(id);
  if (!j || j.status !== "working") return;
  j.stage = stage;
  j.done = done;
  j.total = total;
}

export function finishImportJob(id: string, result: unknown): void {
  const j = jobs.get(id);
  if (!j) return;
  j.status = "done";
  j.stage = "Finished";
  j.result = result;
  j.finishedAt = Date.now();
}

export function failImportJob(id: string, err: unknown): void {
  const j = jobs.get(id);
  if (!j) return;
  j.status = "failed";
  j.stage = "Stopped";
  j.error = (err as { message?: string })?.message || String(err);
  j.finishedAt = Date.now();
}

export function getImportJob(id: string): ImportJob | null {
  return jobs.get(id) || null;
}
