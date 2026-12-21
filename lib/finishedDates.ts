// Date handling for the Finished projects list: the one date a project is
// listed by, every way someone might type that date into the search box, and
// the year/month filter itself.
//
// Kept apart from the page so each rule can be checked on its own.

/** Only the fields the date rules look at, so any project row fits. */
export type DatedFile = { fileName?: string | null; createdAt?: string | null };
export type DatedProject = {
  projectName?: string | null;
  files?: DatedFile[] | null;
  /** Newest uploaded finalized report. */
  uploadedAt?: string | null;
  /** When the project itself was created. */
  projectCreatedAt?: string | null;
  /** The newer of the two — what the list is ordered by. */
  latest?: string | null;
};

export const MONTH_NAMES = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];

/** "all" = every date, "none" = only the projects that carry no usable date. */
export const ALL = "all";
export const UNDATED = "none";

function parseDate(raw?: string | null): Date | null {
  if (!raw) return null;
  const d = new Date(String(raw));
  return Number.isNaN(d.getTime()) ? null : d;
}

/**
 * The date this project is filtered and sorted by — the same one its card
 * shows, so the list never disagrees with what is printed on it.
 */
export function projectDate(p: DatedProject): Date | null {
  return (
    parseDate(p?.uploadedAt) || parseDate(p?.projectCreatedAt) || parseDate(p?.latest) || null
  );
}

/**
 * Every way someone might type one date, gathered into a single searchable
 * string: the day alone, the month by name and by number, the year, and the
 * written-out forms. So "16", "dec", "December 2026" and "16/12/2026" all
 * find the same project.
 */
export function dateSearchText(raw?: string | null): string {
  const d = parseDate(raw);
  if (!d) return "";
  const day = d.getDate();
  const mon = d.getMonth();
  const year = d.getFullYear();
  const dd = String(day).padStart(2, "0");
  const mm = String(mon + 1).padStart(2, "0");
  const name = MONTH_NAMES[mon];
  const short = name.slice(0, 3);
  return [
    String(day),
    dd,
    String(mon + 1),
    mm,
    String(year),
    name,
    short,
    `${dd}/${mm}/${year}`,
    `${dd}-${mm}-${year}`,
    `${dd}.${mm}.${year}`,
    `${year}-${mm}-${dd}`,
    `${dd} ${name} ${year}`,
    `${dd} ${short} ${year}`,
    `${name} ${year}`,
    `${short} ${year}`,
  ]
    .join(" ")
    .toLowerCase();
}

/** Each date this project could be found by: its own, and each of its files'. */
export function allDateText(p: DatedProject): string {
  const files = Array.isArray(p?.files) ? p.files : [];
  return [
    dateSearchText(p?.uploadedAt),
    dateSearchText(p?.projectCreatedAt),
    dateSearchText(p?.latest),
    ...files.map((f) => dateSearchText(f?.createdAt)),
  ].join(" ");
}

/**
 * Does the typed text find this project? Its name, any of its file names, or
 * any of its dates. `needle` must already be trimmed and lower-cased.
 */
export function matchesSearch(p: DatedProject, needle: string): boolean {
  if (!needle) return true;
  if (String(p?.projectName || "").toLowerCase().includes(needle)) return true;
  const files = Array.isArray(p?.files) ? p.files : [];
  if (files.some((f) => String(f?.fileName || "").toLowerCase().includes(needle))) return true;
  return allDateText(p).includes(needle);
}

/** Does this project fall inside the chosen year and month? */
export function matchesDateFilter(p: DatedProject, year: string, month: string): boolean {
  if (year === ALL && month === ALL) return true;
  const d = projectDate(p);
  // "No date" is its own choice, so those projects stay findable rather than
  // disappearing out of every year.
  if (year === UNDATED) return !d;
  if (!d) return false;
  if (year !== ALL && String(d.getFullYear()) !== year) return false;
  if (month !== ALL && String(d.getMonth()) !== month) return false;
  return true;
}

/** The years these projects fall in, newest first, with a count each. */
export function yearTally(projects: DatedProject[]): {
  years: { year: number; count: number }[];
  undated: number;
} {
  const tally = new Map<number, number>();
  let undated = 0;
  for (const p of projects || []) {
    const d = projectDate(p);
    if (!d) {
      undated += 1;
      continue;
    }
    const y = d.getFullYear();
    tally.set(y, (tally.get(y) || 0) + 1);
  }
  const years = Array.from(tally.entries())
    .map(([year, count]) => ({ year, count }))
    .sort((a, b) => b.year - a.year);
  return { years, undated };
}

/**
 * The months that hold something inside the chosen year, in calendar order,
 * so the month list never offers an empty month.
 */
export function monthTally(
  projects: DatedProject[],
  year: string
): { month: number; count: number }[] {
  const tally = new Map<number, number>();
  for (const p of projects || []) {
    const d = projectDate(p);
    if (!d) continue;
    if (year !== ALL && year !== UNDATED && String(d.getFullYear()) !== year) continue;
    const m = d.getMonth();
    tally.set(m, (tally.get(m) || 0) + 1);
  }
  return Array.from(tally.entries())
    .map(([month, count]) => ({ month, count }))
    .sort((a, b) => a.month - b.month);
}

/** How the active filter reads in the count line: "December 2026". */
export function dateFilterLabel(year: string, month: string): string {
  return [
    month !== ALL ? MONTH_NAMES[Number(month)] : "",
    year === UNDATED ? "projects with no date" : year !== ALL ? year : "",
  ]
    .filter(Boolean)
    .join(" ");
}
