// ---------------------------------------------------------------------------
// Which logos a project's report prints.
//
// Two logos can appear in the header of every page: RACE Innovations' own, at
// the top-left, and the client's, at the top-right. Until now the RACE logo
// was mandatory and the client's appeared whenever the project had one, which
// left no way to send a client a report carrying only their own branding, or
// a plain one carrying none at all.
//
// The choice is stored on the project as `logo_mode`. This module is the one
// place that knows the four answers, so the project page, the API that saves
// the choice and the Word export cannot drift apart.
// ---------------------------------------------------------------------------

export type LogoMode = "both" | "race" | "client" | "none";

export const LOGO_MODES: readonly LogoMode[] = ["both", "race", "client", "none"] as const;

/**
 * What a project that has never been asked uses: exactly what the report did
 * before this choice existed - the RACE logo, plus the client's if there is
 * one - so every existing project keeps printing the way it always has.
 */
export const DEFAULT_LOGO_MODE: LogoMode = "both";

/** Read a stored or posted value. Anything unrecognised falls back to the default. */
export function normalizeLogoMode(value: unknown): LogoMode {
  const v = String(value ?? "").trim().toLowerCase();
  return (LOGO_MODES as readonly string[]).includes(v) ? (v as LogoMode) : DEFAULT_LOGO_MODE;
}

/** True when the value is one of the four answers and not a fallback. */
export function isLogoMode(value: unknown): value is LogoMode {
  const v = String(value ?? "").trim().toLowerCase();
  return (LOGO_MODES as readonly string[]).includes(v);
}

/** Does this choice print RACE Innovations' logo at the top-left? */
export function showsRaceLogo(mode: unknown): boolean {
  const m = normalizeLogoMode(mode);
  return m === "both" || m === "race";
}

/** Does this choice print the client's logo at the top-right? */
export function showsClientLogo(mode: unknown): boolean {
  const m = normalizeLogoMode(mode);
  return m === "both" || m === "client";
}

/** Short label for a button or a summary line. */
export function logoModeLabel(mode: unknown): string {
  switch (normalizeLogoMode(mode)) {
    case "race":
      return "RACE only";
    case "client":
      return "Client only";
    case "none":
      return "No logo";
    default:
      return "Both";
  }
}

/** The sentence shown under the choice, in the surveyor's own terms. */
export function logoModeHint(mode: unknown): string {
  switch (normalizeLogoMode(mode)) {
    case "race":
      return "RACE Innovations' logo at the top-left of every page. Nothing on the right.";
    case "client":
      return "The client's logo at the top-right of every page. Nothing on the left.";
    case "none":
      return "No logo on any page - the report title alone.";
    default:
      return "RACE Innovations' logo at the top-left and the client's at the top-right of every page.";
  }
}

/** The choice written out, for a list of options to pick from. */
export function logoModeTitle(mode: unknown): string {
  switch (normalizeLogoMode(mode)) {
    case "race":
      return "Only our RACE Innovations logo";
    case "client":
      return "Only the client's logo";
    case "none":
      return "No logo at all";
    default:
      return "Both logos";
  }
}
