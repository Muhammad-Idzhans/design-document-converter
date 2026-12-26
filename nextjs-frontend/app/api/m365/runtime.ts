const TENANT = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;

/**
 * Where Microsoft 365 collection may run. Every service gate uses this one decision:
 *   local   the validated Windows development server
 *   hosted  the Azure Test frontend (App Service on Linux), opted in with M365_HOSTED_COLLECTION=1. It always needs the
 *           verified Client Tenant Connection (M365_STAGE_C=1) and never runs with sign-in turned off.
 * Null refuses collection. Each service keeps its own server-only switch on top of this. Diagnostics stay local.
 */
export function m365Runtime(): "local" | "hosted" | null {
  const env = process.env;
  if (env.NODE_ENV === "development") {
    return process.platform === "win32" && env.NEXTAUTH_URL === "http://localhost:3000" ? "local" : null;
  }
  return env.M365_HOSTED_COLLECTION === "1" && env.M365_STAGE_C === "1" && env.NODE_ENV === "production"
    && process.platform === "linux" && Boolean(env.WEBSITE_HOSTNAME) && env.NEXTAUTH_URL === "https://" + env.WEBSITE_HOSTNAME
    && env.DISABLE_AUTH !== "true" && env.NEXT_PUBLIC_DISABLE_AUTH !== "true" ? "hosted" : null;
}

/**
 * Which client tenants may be collected: M365_ALLOWED_TENANTS holds tenant ids separated by commas, or * for every tenant
 * whose administrator approved the application. It only limits; access itself always comes from the operator's own verified
 * Microsoft sign-in to that tenant. Without it the hosted site collects nothing, and local development keeps the one tenant
 * of its settings.
 */
export function m365TenantAllowed(tenant: string) {
  const runtime = m365Runtime();
  const setting = process.env.M365_ALLOWED_TENANTS?.trim()
    || (runtime === "local" ? process.env.EXCHANGE_PROBE_TENANT_ID?.trim() : "") || "";
  if (!runtime || !TENANT.test(tenant)) return false;
  return setting === "*" || setting.toLowerCase().split(",").some(item => item.trim() === tenant.toLowerCase());
}

/**
 * The only tenant a request may read: the one of its verified Client Tenant Connection. Local development without a verified
 * connection keeps the tenant of its settings; the hosted site has no such fallback.
 */
export function m365Tenant(verified?: { tenant: string }) {
  if (verified) return m365TenantAllowed(verified.tenant) ? verified.tenant.toLowerCase() : undefined;
  return m365Runtime() === "local" ? process.env.EXCHANGE_PROBE_TENANT_ID?.trim() : undefined;
}

/**
 * Whether a request comes from this application's own pages in an allowed runtime. Behind App Service the server does not see
 * its public address in the request URL, so the hosted check uses the Host header.
 */
export function m365RequestAllowed(request: Request) {
  const runtime = m365Runtime();
  const site = process.env.NEXTAUTH_URL;
  if (!runtime || !site) return false;
  return (runtime === "local" ? new URL(request.url).origin === site : request.headers.get("host") === new URL(site).host)
    && request.headers.get("sec-fetch-site") === "same-origin" && !request.headers.has("authorization")
    && (!request.headers.has("origin") || request.headers.get("origin") === site);
}
