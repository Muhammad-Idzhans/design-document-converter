import type { StageCOperator } from "../entra/stage-c";
/** SharePoint On-Behalf-Of authentication (owner-approved 2026-12-16); also normal SharePoint generation (2026-12-16). */
// The Client Tenant Connection (the existing ARM Login registration, a public single-page client) silently obtains a
// token for one delegated scope that the dedicated "Document Generator Enfrasys SharePoint Login" registration exposes,
// SharePointConfiguration.Collect. That token is this application's own API token, not a SharePoint, Microsoft Graph or
// Azure Resource Manager token. This server validates it cryptographically and by exact claims, then exchanges it with
// Microsoft Entra's On-Behalf-Of grant, authenticating as the dedicated registration with the existing certificate
// assertion (locally signed in the Windows certificate store, which the key never leaves), for the operator's delegated
// AllSites.FullControl token. That token passes the same privileged gate as the validated Stage A and Stage B
// diagnostics (verifySharePointAdminToken) and is released at most once, to the fixed worker only. AllSites.FullControl
// stays privileged and write-capable. offline_access is never requested. Microsoft Entra nevertheless returned a refresh
// token in both live runs (2026-12-16); under the owner-approved discard policy it is dropped at once, never kept, and
// discarding it does not revoke it at Microsoft. Nothing is cached beyond the request, no token is logged or returned,
// and there is no interactive fallback: a failure stops and asks for a reconnect or review.
import { createRemoteJWKSet, decodeJwt, decodeProtectedHeader, jwtVerify } from "jose";
import { m365Runtime, m365Tenant } from "../runtime";
import { ADMIN_APP_ORIGIN, ENTRA_AUTHORITY, hostedCertificateEnabled, hostedSigningCertificate, SHAREPOINT_FULL_CONTROL_SCOPE,
  signClientAssertion, verifySharePointAdminToken } from "./admin-auth";
import type { AdminConfig, AdminIdentity, AssertionSigner } from "./admin-auth";
import { sameGuid, SHAREPOINT_ADMIN_HOST, SHAREPOINT_APP_ID } from "./diagnostic";

// The one scope the dedicated registration exposes for this purpose ("Admins only" consent). Fixed here, never taken
// from configuration or a request.
export const SHAREPOINT_API_SCOPE = "SharePointConfiguration.Collect";
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const UPN = /^[^@\s]{1,128}@[^@\s]{1,253}$/;
const THUMBPRINT = /^[0-9A-F]{40}$/;
const JWT_SHAPE = /^[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+$/;
const UTI = /^[A-Za-z0-9_-]{8,64}$/;
const SCOPE_NAME = /^[A-Za-z0-9._-]{1,100}$/;
const MAX_TOKEN = 16_000;
const CLOCK_SKEW_S = 60;
const MAX_API_TOKEN_AGE = "15m";
const MIN_API_TOKEN_LIFETIME_S = 120;
const HTTP_TIMEOUT_MS = 10_000;
const MAX_RESPONSE = 64 * 1024;
const REPLAY_CAPACITY = 256;
const JWT_BEARER = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer";
const OBO_GRANT = "urn:ietf:params:oauth:grant-type:jwt-bearer";

// Console-only feasibility diagnostic switches: local Windows development only, default off.
export function sharePointOboDiagnosticEnabled() {
  return process.env.SHAREPOINT_OBO_DIAGNOSTIC === "1" && process.env.NODE_ENV === "development"
    && process.platform === "win32" && process.env.NEXTAUTH_URL === ADMIN_APP_ORIGIN;
}

export function sharePointOboReadsEnabled() {
  return sharePointOboDiagnosticEnabled() && process.env.SHAREPOINT_OBO_READS === "1";
}

// Normal SharePoint & OneDrive generation through this path (owner-approved 2026-12-16, after the combined On-Behalf-Of
// reads validation passed): server-only, default off, local Windows development or the hosted Azure Test frontend
// (runtime.ts). A browser NEXT_PUBLIC_ switch only shows the selector and never authorizes collection. Never enabled
// in the same server run as a SharePoint diagnostic.
export function sharePointCollectionEnabled() {
  return process.env.SHAREPOINT_COLLECTION_ENABLED === "1" && m365Runtime() !== null;
}

// connectionClientId: the ARM Login registration, the only client whose API tokens are accepted.
export type OboConfig = AdminConfig & { connectionClientId: string };

// Approved values come only from server-side settings, never from the browser. The AllSites.Read diagnostic and the
// Stage A and Stage B diagnostics are never enabled in the same server run. "diagnostic" (the default) is the console
// diagnostic; "collection" is normal generation, which also refuses to run while the On-Behalf-Of diagnostic is on.
// Collection with a verified Client Tenant Connection takes tenant, operator and UPN only from it. Hosted collection has
// no other source, and stays refused until the owner's certificate switch is on and the hosted key passes every check;
// its thumbprint comes from the certificate itself. SHAREPOINT_PROBE_ADMIN_HOST is the
// admin host of the local settings tenant and is used for no other tenant (sharePointCollectionConfiguration below).
export function sharePointOboConfiguration(purpose: "diagnostic" | "collection" = "diagnostic", verified?: StageCOperator,
  organizationHost = ""): { checks: Record<string, boolean>; config: OboConfig | null } {
  const env = process.env;
  const hosted = m365Runtime() === "hosted";
  const settingsTenant = env.EXCHANGE_PROBE_TENANT_ID?.trim().toLowerCase() ?? "";
  const connection = purpose === "collection" ? verified : undefined;
  const tenant = purpose === "collection" ? m365Tenant(verified)?.toLowerCase() ?? "" : settingsTenant;
  const operator = connection ? connection.operator : hosted ? "" : env.EXCHANGE_PROBE_OPERATOR_ID?.trim().toLowerCase() ?? "";
  const upn = connection ? connection.upn : hosted ? "" : env.EXCHANGE_PROBE_OPERATOR_UPN?.trim() ?? "";
  const adminHost = !hosted && tenant === settingsTenant ? env.SHAREPOINT_PROBE_ADMIN_HOST?.trim().toLowerCase() ?? ""
    : listedAdminHost(tenant) ?? organizationHost;
  const clientId = env.SHAREPOINT_CLIENT_ID?.trim().toLowerCase() ?? "";
  const hostedCertificate = hosted && hostedCertificateEnabled() ? hostedSigningCertificate() : undefined;
  const thumbprint = hosted ? hostedCertificate?.thumbprint ?? ""
    : (env.SHAREPOINT_CLIENT_CERT_THUMBPRINT ?? "").replace(/[\s:]/g, "").toUpperCase();
  const connectionClientId = env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim().toLowerCase() ?? "";
  // The browser builds the API scope from its own copy of the dedicated client ID; a different value would only
  // produce tokens this server refuses, so it is reported as a configuration error instead.
  const browserApiClientId = env.NEXT_PUBLIC_SHAREPOINT_CLIENT_ID?.trim().toLowerCase() ?? "";
  const otherClients = [env.NEXT_PUBLIC_AZURE_CLIENT_ID, env.TEAMS_CLIENT_ID, env.NEXT_PUBLIC_TEAMS_CLIENT_ID,
    env.ENFRASYS_APPLICATION_CLIENT_ID].map(value => value?.trim().toLowerCase()).filter(Boolean);
  const checks = {
    ...(purpose === "collection"
      ? { collectionEnabled: sharePointCollectionEnabled(), oboDiagnosticDisabled: env.SHAREPOINT_OBO_DIAGNOSTIC !== "1" }
      : { oboDiagnosticEnabled: sharePointOboDiagnosticEnabled(), collectionDisabled: env.SHAREPOINT_COLLECTION_ENABLED !== "1" }),
    readDiagnosticDisabled: env.SHAREPOINT_ACCESS_DIAGNOSTIC !== "1",
    adminDiagnosticDisabled: env.SHAREPOINT_ADMIN_DIAGNOSTIC !== "1",
    approvedIdentityConfigured: GUID.test(tenant) && GUID.test(operator) && UPN.test(upn),
    approvedAdminHostConfigured: SHAREPOINT_ADMIN_HOST.test(adminHost),
    dedicatedClientConfigured: GUID.test(clientId),
    dedicatedClientDistinct: GUID.test(clientId) && !otherClients.includes(clientId),
    connectionClientConfigured: GUID.test(connectionClientId),
    browserApiClientMatches: GUID.test(browserApiClientId) && browserApiClientId === clientId,
    ...(hosted ? { verifiedConnectionMatches: verified?.tenant === tenant, hostedCertificateEnabled: hostedCertificateEnabled(),
      ...(hostedCertificate && { hostedCertificateUsable: THUMBPRINT.test(thumbprint) }) }
      : { certificateThumbprintConfigured: THUMBPRINT.test(thumbprint) }),
  };
  return { checks, config: Object.values(checks).every(Boolean)
    ? { tenant, operator, upn, adminHost, clientId, thumbprint, connectionClientId } : null };
}

// SHAREPOINT_ADMIN_HOSTS, server-only: "<tenant id>=<name>-admin.sharepoint.com", separated by commas, for client tenants
// whose admin host cannot be read from their domains. A listed tenant uses exactly its own entry.
function listedAdminHost(tenant: string) {
  const entry = (process.env.SHAREPOINT_ADMIN_HOSTS ?? "").toLowerCase().split(",").map(item => item.split("="))
    .find(([id]) => tenant && id.trim() === tenant);
  return entry && (entry[1]?.trim() ?? "");
}

// SharePoint takes its name from an onmicrosoft.com domain of the tenant, and a renamed SharePoint needs a second one, which
// can never be deleted (https://learn.microsoft.com/sharepoint/change-your-sharepoint-domain-name). So exactly one such
// domain gives the admin host; several do not say which one SharePoint uses, and nothing is guessed. Microsoft Graph
// answers for the token's own tenant, and User.Read already covers verifiedDomains.
async function organizationAdminHost(tenant: string, graphToken: string, signal: AbortSignal) {
  let outcome = "unavailable";
  try {
    const reply = await fetch("https://graph.microsoft.com/v1.0/organization?$select=id,verifiedDomains", {
      headers: { Authorization: `Bearer ${graphToken}` }, cache: "no-store", redirect: "error",
      signal: AbortSignal.any([signal, AbortSignal.timeout(HTTP_TIMEOUT_MS)]) });
    const text = await reply.text();
    const organizations = reply.ok && text.length <= MAX_RESPONSE ? JSON.parse(text)?.value : null;
    if (Array.isArray(organizations) && organizations.length === 1 && sameGuid(organizations[0]?.id, tenant)
        && Array.isArray(organizations[0].verifiedDomains)) {
      const candidates = organizations[0].verifiedDomains.flatMap((domain: { name?: unknown } | null) =>
        /^([a-z0-9-]+)\.onmicrosoft\.com$/.exec(String(domain?.name).toLowerCase())?.[1] ?? []);
      if (candidates.length === 1) return `${candidates[0]}-admin.sharepoint.com`;
      outcome = candidates.length ? "several-domains" : "no-domain";
    }
  } catch { /* unavailable */ }
  console.warn(`[sharepoint-admin-host] ${JSON.stringify({ outcome })}`);
  return "";
}

/**
 * The configuration for one collection request. When only the client tenant's admin host is missing, it is read with the
 * Graph token of the same verified connection; every other problem refuses the request before anything is contacted.
 */
export async function sharePointCollectionConfiguration(verified: StageCOperator | undefined, graphToken: string | null,
  signal: AbortSignal) {
  const result = sharePointOboConfiguration("collection", verified);
  const failed = Object.entries(result.checks).filter(([, passed]) => !passed).map(([name]) => name);
  if (!verified || !graphToken || failed.join() !== "approvedAdminHostConfigured") return result;
  return sharePointOboConfiguration("collection", verified, await organizationAdminHost(verified.tenant, graphToken, signal));
}

// Process-wide state, kept on the global object so that the development server recompiling this module cannot reset
// it: API token identifiers already presented (each accepted once, kept per tenant), one request at a time per tenant,
// and the diagnostic's single reads attempt per server start.
type OboState = { seen: Map<string, number>; inFlight: Set<string>; readsAttempted: boolean };
const OBO_STATE = Symbol.for("document-generator.sharepoint-obo.state");
function oboState(): OboState {
  const processWide = globalThis as unknown as Record<symbol, OboState | undefined>;
  processWide[OBO_STATE] ??= { seen: new Map(), inFlight: new Set(), readsAttempted: false };
  return processWide[OBO_STATE];
}

// Without a tenant (the local diagnostic) the request shares one slot of its own.
export function beginOboRequest(tenant = "") {
  const { inFlight } = oboState();
  if (inFlight.has(tenant)) return false;
  inFlight.add(tenant);
  return true;
}

export function endOboRequest(tenant = "") {
  oboState().inFlight.delete(tenant);
}

export function oboReadsAttemptUsed() {
  return oboState().readsAttempted;
}

export function claimOboReadsAttempt() {
  oboState().readsAttempted = true;
}

// Which resource a presented token was issued for, as a fixed class, decided before anything is fetched or exchanged.
// Only "dedicated-api" proceeds: Microsoft Graph, Azure Resource Manager and SharePoint tokens are never exchanged.
const GRAPH_AUDIENCES = new Set(["00000003-0000-0000-c000-000000000000", "https://graph.microsoft.com",
  "https://graph.microsoft.com/"]);
const ARM_AUDIENCES = new Set(["797f4846-ba00-4fd7-ba43-dac1f8f63013", "https://management.azure.com",
  "https://management.azure.com/", "https://management.core.windows.net", "https://management.core.windows.net/"]);
function audienceForm(aud: unknown, clientId: string) {
  if (typeof aud !== "string") return Array.isArray(aud) ? "multiple" : "absent";
  const value = aud.toLowerCase();
  if (value === clientId) return "dedicated-api";
  // A v1.0 token for this API (the registration does not request v2.0 tokens): refused, reported separately.
  if (value === `api://${clientId}` || value === `api://${clientId}/`) return "dedicated-api-v1";
  if (GRAPH_AUDIENCES.has(value)) return "microsoft-graph";
  if (ARM_AUDIENCES.has(value)) return "azure-resource-manager";
  if (value === SHAREPOINT_APP_ID || /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/?$/.test(value)) return "sharepoint";
  return "other";
}

const names = (scopes: string[]) => scopes.map(scope => SCOPE_NAME.test(scope) ? scope : "malformed").slice(0, 20);
const failedChecks = (checks: Record<string, boolean>) => Object.values(checks).some(value => !value);

// Tenant signing keys, fetched by jose from the tenant's published key set and cached by it (no custom signing keys).
const keySets = new Map<string, ReturnType<typeof createRemoteJWKSet>>();
function tenantKeys(authority: string, tenant: string) {
  const url = `${authority}/${tenant}/discovery/v2.0/keys`;
  let keys = keySets.get(url);
  if (!keys) {
    keys = createRemoteJWKSet(new URL(url), { timeoutDuration: HTTP_TIMEOUT_MS });
    keySets.set(url, keys);
  }
  return keys;
}

// jose's errors carry claim values and messages: only a fixed class is kept.
const CLAIM_NAMES = new Set(["iss", "aud", "exp", "nbf", "iat", "typ", "tid", "oid", "azp", "azpacr", "scp", "uti", "ver"]);
function apiTokenFailure(error: unknown) {
  const e = (error ?? {}) as { code?: unknown; claim?: unknown };
  const claim = typeof e.claim === "string" && CLAIM_NAMES.has(e.claim) ? e.claim : "other";
  switch (e.code) {
    case "ERR_JWT_EXPIRED": return claim === "iat" ? "api-token-too-old" : "api-token-expired";
    case "ERR_JWT_CLAIM_VALIDATION_FAILED": return `api-token-claim-${claim}`;
    case "ERR_JWS_SIGNATURE_VERIFICATION_FAILED": return "api-token-signature";
    case "ERR_JWKS_NO_MATCHING_KEY": case "ERR_JWKS_MULTIPLE_MATCHING_KEYS": return "api-token-signing-key";
    case "ERR_JOSE_ALG_NOT_ALLOWED": return "api-token-algorithm";
    case "ERR_JWKS_TIMEOUT": case "ERR_JWKS_INVALID": case "ERR_JOSE_GENERIC": return "signing-keys-unavailable";
    // Operating-system network errors (ECONNREFUSED, ETIMEDOUT, ENOTFOUND, ...) while fetching the keys.
    default: return typeof e.code === "string" && /^E[A-Z]{3,20}$/.test(e.code) ? "signing-keys-unavailable"
      : "api-token-invalid";
  }
}

const TOO_LATE = new Set(["api-token-expired", "api-token-too-old"]);

export type ApiTokenResult = { checks: Record<string, boolean>; claims: Record<string, string | string[]>;
  failure: string | null; identity: { tenant: string; operator: string } | null };

// The incoming API token, validated before any exchange (Microsoft: a web API must only accept tokens whose aud is its
// own). Shape and audience first, with no network call; then the signature against the approved tenant's published
// keys (RS256 only), the exact v2.0 issuer and audience, lifetime and age; then exact claims. Authorization never uses
// upn or preferred_username. Each token identifier (uti) is accepted once, whatever the outcome after the signature.
export async function verifySharePointApiToken(token: unknown, config: OboConfig,
  selected: { tenant: string | null; operator: string | null },
  deps: { authority?: string; now?: () => number } = {}): Promise<ApiTokenResult> {
  const checks: Record<string, boolean> = {};
  const claims: Record<string, string | string[]> = { tokenClass: "dedicated-api" };
  const result = (failure: string | null, identity: ApiTokenResult["identity"] = null): ApiTokenResult =>
    ({ checks, claims, failure, identity });
  const nowMs = (deps.now ?? Date.now)();
  const ownerChecks = (c: Record<string, unknown>) => ({
    tenantMatches: sameGuid(c.tid, config.tenant) && sameGuid(c.tid, selected.tenant ?? ""),
    operatorMatches: sameGuid(c.oid, config.operator) && sameGuid(c.oid, selected.operator ?? "") });
  let header: Record<string, unknown> | null = null;
  let unverified: Record<string, unknown> | null = null;
  if (typeof token === "string" && token.length <= MAX_TOKEN && JWT_SHAPE.test(token)) {
    try {
      header = decodeProtectedHeader(token) as Record<string, unknown>;
      unverified = decodeJwt(token) as Record<string, unknown>;
    } catch { header = null; unverified = null; }
  }
  checks.apiTokenWellFormed = !!header && !!unverified;
  if (!header || !unverified) return result("api-token-malformed");
  claims.audienceForm = audienceForm(unverified.aud, config.clientId);
  checks.audienceIsDedicatedApi = claims.audienceForm === "dedicated-api";
  if (!checks.audienceIsDedicatedApi) {
    return result(claims.audienceForm === "dedicated-api-v1" ? "api-token-version" : "api-token-audience");
  }
  // Microsoft Graph tokens carry a nonce header and cannot be validated by a third party; never accepted.
  checks.headerExpected = header.alg === "RS256" && header.typ === "JWT" && typeof header.kid === "string"
    && header.nonce === undefined;
  if (!checks.headerExpected) return result("api-token-header");
  let c: Record<string, unknown>;
  try {
    const verified = await jwtVerify(token as string, tenantKeys(deps.authority ?? ENTRA_AUTHORITY, config.tenant), {
      algorithms: ["RS256"], typ: "JWT", issuer: `${ENTRA_AUTHORITY}/${config.tenant}/v2.0`, audience: config.clientId,
      clockTolerance: CLOCK_SKEW_S, maxTokenAge: MAX_API_TOKEN_AGE, currentDate: new Date(nowMs),
      requiredClaims: ["exp", "nbf", "iat", "tid", "oid", "azp", "azpacr", "scp", "uti", "ver"] });
    c = verified.payload as Record<string, unknown>;
  } catch (error) {
    checks.signatureIssuerAudienceLifetimeValid = false;
    const failure = apiTokenFailure(error);
    // jose checks the time last: signature, issuer and audience hold, so the token's owner can still be compared.
    if (TOO_LATE.has(failure)) Object.assign(checks, ownerChecks(unverified));
    return result(failure);
  }
  checks.signatureIssuerAudienceLifetimeValid = true;
  const scopes = typeof c.scp === "string" ? c.scp.split(/\s+/).filter(Boolean) : [];
  Object.assign(claims, { tokenVersion: c.ver === "2.0" || c.ver === "1.0" ? c.ver : "other", scopes: names(scopes),
    clientForm: sameGuid(c.azp, config.connectionClientId) ? "connection-client"
      : sameGuid(c.azp, config.clientId) ? "dedicated-client" : "other",
    clientAuthentication: c.azpacr === "0" ? "public" : c.azpacr === "1" ? "secret" : c.azpacr === "2" ? "certificate"
      : "other" });
  const nowS = nowMs / 1000;
  Object.assign(checks, {
    tokenVersion2: c.ver === "2.0",
    ...ownerChecks(c),
    scopeExact: scopes.length === 1 && scopes[0] === SHAREPOINT_API_SCOPE,
    delegatedUserToken: typeof c.scp === "string" && c.roles === undefined && (c.idtyp === undefined || c.idtyp === "user"),
    connectionClientMatches: sameGuid(c.azp, config.connectionClientId) && c.appid === undefined,
    publicClient: c.azpacr === "0",
    remainingLifetime: typeof c.exp === "number" && c.exp > nowS + MIN_API_TOKEN_LIFETIME_S,
    tokenIdentifierPresent: typeof c.uti === "string" && UTI.test(c.uti),
  });
  if (checks.tokenIdentifierPresent) {
    const state = oboState();
    for (const [key, expiresAt] of state.seen) if (expiresAt <= nowMs) state.seen.delete(key);
    const presented = `${config.tenant}|${c.uti}`;
    checks.notReplayed = !state.seen.has(presented);
    checks.replayCacheAvailable = [...state.seen.keys()].filter(key => key.startsWith(`${config.tenant}|`)).length
      < REPLAY_CAPACITY;
    if (checks.notReplayed && checks.replayCacheAvailable) {
      state.seen.set(presented, ((c.exp as number) + CLOCK_SKEW_S) * 1000);
    }
  }
  if (failedChecks(checks)) return result("api-token-claims");
  return result(null, { tenant: (c.tid as string).toLowerCase(), operator: (c.oid as string).toLowerCase() });
}

const TOKEN_ERRORS = new Set(["invalid_grant", "invalid_client", "invalid_request", "unauthorized_client",
  "invalid_scope", "interaction_required", "consent_required", "temporarily_unavailable", "server_error"]);
// Only the AADSTS code is kept: error descriptions can contain account names and are never stored or logged.
const aadsts = (value: unknown) => typeof value === "string" ? value.match(/\bAADSTS\d{5,7}\b/)?.[0] ?? null : null;

export type OboFailure = { class: string; error: string | null; aadsts: string | null; claimsChallenge: boolean };
type ExchangeResponse = Record<string, string | string[] | boolean>;
type ExchangeResult = { accessToken: string | null; checks: Record<string, boolean>; failure: OboFailure | null;
  response: ExchangeResponse };

// How a token field of the response is shaped, never its value: absent, JSON null, an empty string, a non-empty
// string, or another type. The second live run (2026-12-16) showed a non-empty string: a real refresh token.
const fieldShape = (value: unknown) => value === undefined ? "absent" : value === null ? "null"
  : typeof value === "string" ? value.length === 0 ? "empty" : "string" : "other-type";
const OIDC_SCOPES = new Set(["offline_access", "openid", "profile", "email"]);

// The scopes Microsoft Entra reports as granted, as fixed classes (never the admin host).
function grantedScopeClasses(scope: unknown, requested: string) {
  if (typeof scope !== "string") return [fieldShape(scope)];
  const classes = scope.split(/\s+/).filter(Boolean).map(value => value.toLowerCase() === requested.toLowerCase()
    ? "requested-scope"
    : OIDC_SCOPES.has(value) ? value
      : /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/[A-Za-z0-9._-]+$/i.test(value) ? "other-sharepoint-scope" : "other");
  return [...new Set(classes)].sort().slice(0, 10);
}

// Microsoft Entra's On-Behalf-Of request, from server-fixed values only: the approved tenant's token endpoint, the
// dedicated client with its certificate assertion, the validated API token as the assertion, and exactly the delegated
// AllSites.FullControl scope for the approved admin host. offline_access is never requested; Microsoft's On-Behalf-Of
// documentation says a refresh token "is only provided if the offline_access scope was requested", yet Microsoft Entra
// returned one. Owner-approved discard policy (2026-12-16): a refresh token that is a non-empty string is deleted from
// the parsed response before anything else is checked, and is never stored, cached, sent on, logged, returned or used
// (this application has no refresh-token grant). The diagnostics stay truthful: noRefreshToken is false and
// refreshTokenDiscarded is true. Discarding it does not revoke it at Microsoft. Still refused: a refresh_token that is
// null, empty or another type, any ID token, and any granted scope other than exactly the requested one.
async function exchangeOnBehalfOf(apiToken: string, assertion: string, config: OboConfig, endpoint: string,
  timeoutMs: number): Promise<ExchangeResult> {
  const checks: Record<string, boolean> = {};
  const response: ExchangeResponse = {};
  const fail = (failure: Partial<OboFailure> & { class: string }): ExchangeResult => ({ accessToken: null, checks,
    failure: { error: null, aadsts: null, claimsChallenge: false, ...failure }, response });
  const requestedScope = `https://${config.adminHost}/${SHAREPOINT_FULL_CONTROL_SCOPE}`;
  const body = new URLSearchParams({ grant_type: OBO_GRANT, client_id: config.clientId,
    client_assertion_type: JWT_BEARER, client_assertion: assertion, assertion: apiToken,
    scope: requestedScope, requested_token_use: "on_behalf_of" });
  let reply: Response;
  let text: string;
  try {
    reply = await fetch(endpoint, { method: "POST", body, cache: "no-store", redirect: "error",
      headers: { "Content-Type": "application/x-www-form-urlencoded", Accept: "application/json" },
      signal: AbortSignal.timeout(timeoutMs) });
    text = await reply.text();
  } catch (error) {
    const name = (error as { name?: unknown } | null)?.name;
    return fail({ class: name === "TimeoutError" || name === "AbortError" ? "timeout" : "network" });
  }
  let json: Record<string, unknown> | null = null;
  try {
    const parsed: unknown = text.length <= MAX_RESPONSE ? JSON.parse(text) : null;
    json = parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed as Record<string, unknown> : null;
  } catch { json = null; }
  checks.exchangeResponseValid = !!json;
  if (!json) return fail({ class: "token-endpoint-invalid-response" });
  checks.exchangeSucceeded = reply.ok && json.error === undefined;
  if (!checks.exchangeSucceeded) {
    return fail({ class: "token-endpoint", error: TOKEN_ERRORS.has(String(json.error)) ? String(json.error) : "other",
      aadsts: aadsts(json.error_description), claimsChallenge: typeof json.claims === "string" && json.claims.length > 0 });
  }
  // The shapes only; then any refresh or ID token is dropped from the parsed response before any further check.
  const refreshTokenField = fieldShape(json.refresh_token);
  const idTokenField = fieldShape(json.id_token);
  delete json.refresh_token;
  delete json.id_token;
  const refreshTokenGone = !("refresh_token" in json);
  const grantedScopes = grantedScopeClasses(json.scope, requestedScope);
  Object.assign(response, { refreshTokenField, noRefreshToken: refreshTokenField === "absent",
    refreshTokenDiscarded: refreshTokenField === "string" && refreshTokenGone, idTokenField, grantedScopes });
  Object.assign(checks, { bearerToken: typeof json.token_type === "string" && json.token_type.toLowerCase() === "bearer",
    accessTokenReturned: typeof json.access_token === "string" && json.access_token.length > 0,
    refreshTokenFieldValid: refreshTokenField === "absent" || refreshTokenField === "string",
    refreshTokenNotRetained: refreshTokenGone, noIdToken: idTokenField === "absent",
    grantedScopeExact: grantedScopes.length === 1 && grantedScopes[0] === "requested-scope" });
  if (failedChecks(checks)) return fail({ class: "token-response" });
  return { accessToken: json.access_token as string, checks, failure: null, response };
}

function singleUse(token: string, identity: AdminIdentity) {
  let held: string | null = token;
  return async <T>(task: (token: string, identity: AdminIdentity) => Promise<T>): Promise<T> => {
    const value = held;
    held = null;
    if (!value) throw new Error("The privileged token has already been used.");
    return task(value, identity);
  };
}

// Checks are grouped by step, so the API token's and the SharePoint token's checks are reported separately.
export type OboAuthSummary = { outcome: "verified" | "rejected"; stage: string; flow: "on-behalf-of";
  tokenClass: "privileged-full-control";
  checks: { apiToken: Record<string, boolean>; exchange: Record<string, boolean>;
    sharePointToken: Record<string, boolean> };
  claims: { apiToken: Record<string, string | string[]>; exchangeResponse: ExchangeResponse;
    sharePointToken: Record<string, string | string[]> };
  failure: OboFailure | null; nextStep: "none" | "reconnect-client-tenant-connection" | "review" };

// Whether a refusal concerns SharePoint & OneDrive alone, so that a combined export may continue without it: the
// certificate, a refused or unreachable exchange, or a token that is only too old. Everything else, above all another
// tenant, operator, audience, client or scope, stops the whole request.
export function onlySharePointRefused({ stage, failure, checks }: OboAuthSummary) {
  const failsOnly = (group: Record<string, boolean>, ...allowed: string[]) =>
    Object.entries(group).every(([name, passed]) => passed || allowed.includes(name));
  const reason = failure?.class ?? "";
  if (stage === "api-token") {
    return reason === "signing-keys-unavailable"
      || TOO_LATE.has(reason) && failsOnly(checks.apiToken, "signatureIssuerAudienceLifetimeValid")
      || reason === "api-token-claims" && failsOnly(checks.apiToken, "remainingLifetime", "replayCacheAvailable");
  }
  if (stage === "client-assertion") return true;
  if (stage === "on-behalf-of-exchange") return checks.exchange.grantedScopeExact !== false;
  return stage === "access-token" && failsOnly(checks.sharePointToken, "unexpired", "notBeforeValid");
}

export type OboAuthResult = { auth: OboAuthSummary;
  useToken: (<T>(task: (token: string, identity: AdminIdentity) => Promise<T>) => Promise<T>) | null };

// The whole path: validate the API token, sign the certificate assertion, exchange on behalf of the operator, and pass
// the result through the existing privileged gate. The token is released (once) only when the caller asks for it;
// otherwise it is discarded here. Nothing retries and nothing falls back to interactive authentication.
export async function acquireSharePointTokenOnBehalfOf(apiToken: unknown, config: OboConfig,
  selected: { tenant: string | null; operator: string | null },
  options: { release: boolean },
  deps: { signAssertion?: AssertionSigner; authority?: string; now?: () => number; timeoutMs?: number } = {}):
  Promise<OboAuthResult> {
  const auth: OboAuthSummary = { outcome: "rejected", stage: "api-token", flow: "on-behalf-of",
    tokenClass: "privileged-full-control", checks: { apiToken: {}, exchange: {}, sharePointToken: {} },
    claims: { apiToken: {}, exchangeResponse: {}, sharePointToken: {} }, failure: null,
    nextStep: "review" };
  const done = (): OboAuthResult => ({ auth, useToken: null });
  const now = deps.now ?? Date.now;
  const authority = deps.authority ?? ENTRA_AUTHORITY;
  const api = await verifySharePointApiToken(apiToken, config, selected, { authority, now });
  auth.checks.apiToken = api.checks;
  auth.claims.apiToken = api.claims;
  if (api.failure || !api.identity) {
    auth.failure = { class: api.failure ?? "api-token-invalid", error: null, aadsts: null, claimsChallenge: false };
    // A token for another account or tenant: reconnect the Client Tenant Connection as the approved operator.
    if (api.checks.tenantMatches === false || api.checks.operatorMatches === false) {
      auth.nextStep = "reconnect-client-tenant-connection";
    }
    return done();
  }
  auth.stage = "client-assertion";
  const endpoint = `${authority}/${config.tenant}/oauth2/v2.0/token`;
  const signed = await (deps.signAssertion ?? signClientAssertion)(config, endpoint, Math.floor(now() / 1000));
  auth.checks.exchange.clientAssertionSigned = !!signed.assertion;
  if (!signed.assertion) {
    auth.failure = { class: signed.failure ?? "signer-failed", error: null, aadsts: null, claimsChallenge: false };
    return done();
  }
  auth.stage = "on-behalf-of-exchange";
  const exchange = await exchangeOnBehalfOf(apiToken as string, signed.assertion, config, endpoint,
    deps.timeoutMs ?? HTTP_TIMEOUT_MS);
  Object.assign(auth.checks.exchange, exchange.checks);
  auth.claims.exchangeResponse = exchange.response;
  if (exchange.failure || !exchange.accessToken) {
    auth.failure = exchange.failure ?? { class: "token-response", error: null, aadsts: null, claimsChallenge: false };
    // Conditional Access (or another interaction requirement) at the exchange: no window is opened here; the
    // operator reconnects the Client Tenant Connection instead.
    if (auth.failure.error === "interaction_required" || auth.failure.claimsChallenge) {
      auth.nextStep = "reconnect-client-tenant-connection";
    }
    return done();
  }
  auth.stage = "access-token";
  // The existing privileged gate, with the validated API token's tenant and operator in place of an ID token's.
  const gate = verifySharePointAdminToken(exchange.accessToken, config, { tid: api.identity.tenant,
    oid: api.identity.operator }, now() / 1000);
  auth.checks.sharePointToken = gate.checks;
  auth.claims.sharePointToken = gate.claims;
  if (failedChecks(gate.checks) || failedChecks(auth.checks.apiToken) || failedChecks(auth.checks.exchange)) {
    auth.failure = { class: "access-token", error: null, aadsts: null, claimsChallenge: false };
    return done();
  }
  auth.outcome = "verified";
  auth.stage = "verified";
  auth.nextStep = "none";
  if (!options.release) return done();
  return { auth, useToken: singleUse(exchange.accessToken, { tenant: config.tenant, operator: config.operator,
    upn: config.upn, adminUrl: `https://${config.adminHost}` }) };
}
