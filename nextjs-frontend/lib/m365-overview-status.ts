// Microsoft 365 only: how the "Writing Microsoft 365 Service Overviews with AI" step presents the backend ai_status.
// Azure progress indicators do not use this mapping.
export type OverviewTone = "success" | "error" | "neutral";

export interface OverviewPresentation {
  tone: OverviewTone;
  description?: string;
}

// The backend keeps the exact status ("partial" when some descriptions fell back) and its sanitized diagnostics.
// On screen, any accepted AI overview is a success: the remaining descriptions use the standard wording silently.
const PRESENTATIONS: Readonly<Record<string, OverviewPresentation>> = {
  completed: { tone: "success" },
  partial: { tone: "success" },
  unavailable: { tone: "error", description: "AI unavailable. Standard descriptions were used." },
  disabled: { tone: "neutral", description: "AI overviews are not configured. Standard descriptions were used." },
};

/** The settled presentation of the overview step, or null while the overviews are still pending or running. */
export function overviewPresentation(aiStatus: unknown): OverviewPresentation | null {
  return typeof aiStatus === "string" && Object.hasOwn(PRESENTATIONS, aiStatus) ? PRESENTATIONS[aiStatus] : null;
}

// Combined Microsoft 365 generation (Stage B, owner-approved 2026-12-16): fixed service names in the document's order
// (D7). Entra ID categories have no service prefix.
const SERVICE_NAMES: Readonly<Record<string, string>> = {
  entra: "Microsoft Entra ID", exchange: "Microsoft Exchange Online", defender: "Microsoft Defender",
  purview: "Microsoft Purview", intune: "Microsoft Intune", sharepoint: "SharePoint & OneDrive", teams: "Microsoft Teams",
};

function serviceOf(key: unknown) {
  if (typeof key !== "string") return null;
  const prefix = key.includes(":") ? key.slice(0, key.indexOf(":")) : "entra";
  const service = prefix === "purview-group" ? "purview" : prefix;
  return Object.hasOwn(SERVICE_NAMES, service) ? service : null;
}

function inOrder(services: Set<string | null>) {
  return Object.keys(SERVICE_NAMES).filter(service => services.has(service)).map(service => SERVICE_NAMES[service]);
}

function listed(names: readonly string[]) {
  return names.length < 2 ? names.join("") : `${names.slice(0, -1).join(", ")} and ${names[names.length - 1]}`;
}

/** The pending screen (D8): the selected services by name, with no simulated per-service progress. */
export function collectingMessage(selected: readonly unknown[]): string {
  const names = inOrder(new Set(selected.map(serviceOf)));
  if (!names.length) return "Collecting the selected Microsoft 365 configurations...";
  return names.length === 1 ? `Collecting ${names[0]}...`
    : `Collecting ${names.length} Microsoft 365 services: ${listed(names)}...`;
}

/**
 * Only actual exclusions affect completion. Detailed coverage stays in the document's collection results.
 * Service names are fixed here. Category names come from the renderer's allowlist.
 */
export function partialGenerationNotice(completeness: unknown, failures: unknown, excludedCategories?: unknown): string | null {
  if (completeness !== "partial") return null;
  const services = Array.isArray(failures) ? failures.filter(item => item && typeof item === "object") : [];
  const sharePointOmitted = services.some(item => item.service === "sharepoint" && item.reason === "authorization_unavailable");
  const teamsDenied = services.some(item => item.service === "teams" && item.reason === "access_denied");
  const intuneUnavailable = services.some(item => item.service === "intune" && item.reason === "authorization_unavailable");
  const names = inOrder(new Set(services
    .filter(item => !(sharePointOmitted && item.service === "sharepoint") && !(teamsDenied && item.service === "teams")
      && !(intuneUnavailable && item.service === "intune"))
    .map(item => typeof item.service === "string" ? serviceOf(item.service + ":") : null)));
  const categories = Array.isArray(excludedCategories) ? excludedCategories.filter(
    (label): label is string => typeof label === "string" && label.length > 0 && label.length <= 100) : [];
  const categorySummary = categories.length ? "No usable result for " + listed(categories) + "." : "";
  const sharePointSummary = sharePointOmitted
    ? "SharePoint & OneDrive could not be collected for this export. Its selected categories are shown as Not available."
    : "";
  const teamsSummary = teamsDenied
    ? "You do not have access to Microsoft Teams for this connection. Its selected categories are shown as Not available."
    : "";
  const intuneSummary = intuneUnavailable
    ? "Microsoft Intune access could not be verified for this connection. Its selected categories are shown as Not available."
    : "";
  const details = [sharePointSummary, teamsSummary, intuneSummary, categorySummary].filter(Boolean).join(" ");
  if (details && !names.length) return details;
  const subject = names.length ? listed(names) : "Some selected services";
  const serviceSummary = `Partially completed. ${subject} could not be collected within the time limit and ${
    names.length === 1 ? "is" : "are"} shown as Not available in the document.`;
  return details ? serviceSummary + " " + details : serviceSummary;
}
