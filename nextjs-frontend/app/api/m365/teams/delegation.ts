import type { StageCOperator } from "../entra/stage-c";
import { m365Runtime, m365Tenant } from "../runtime";
// Server-side authentication of the Teams token pair that Connect-MicrosoftTeams -AccessTokens requires.
// verifyTeamsDelegation is a reject-only claim gate: decoded claims are never treated as authenticated identity.
// authenticateTeamsDelegation adds Graph's own validation of the Graph token (/organization, /me), which supplies the
// verified operator. The Teams token is Microsoft-owned and uses a proprietary format (header nonce) that only the
// Teams resource can validate, so its authenticity is established service-side by the collector (Get-CsTenant and at
// least one successful configuration read) before any result is accepted. See FINAL_CONFIG_M365_PLAN.md (2026-12-09).

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const GRAPH_AUDIENCES = new Set(["https://graph.microsoft.com", "https://graph.microsoft.com/",
  "00000003-0000-0000-c000-000000000000"]);
// Skype and Teams Tenant Admin API. The URI form is accepted only as the same resource's v1 audience.
export const TEAMS_ADMIN_RESOURCE = "48ac35b8-9aa8-4d74-927d-1f4a14a0b239";
const TEAMS_AUDIENCES = new Set([TEAMS_ADMIN_RESOURCE, "https://api.interfaces.records.teams.microsoft.com",
  "https://api.interfaces.records.teams.microsoft.com/"]);
// Graph: Organization.Read.All (tenant) and User.Read (GET /me), both already consented for this app.
export const TEAMS_SCOPES = {
  graph: ["https://graph.microsoft.com/Organization.Read.All", "https://graph.microsoft.com/User.Read"],
  teams: `${TEAMS_ADMIN_RESOURCE}/user_impersonation`,
} as const;

// Dedicated Teams app registration (owner-approved 2026-12-14, "Document Generator Enfrasys Teams Login"): delegated
// Graph Organization.Read.All and User.Read plus Teams user_impersonation only, no Exchange.Manage, no secret. The
// server-only TEAMS_CLIENT_ID approves it: when set, both Teams tokens must come from that client and no other, and
// every Graph and Teams scope must be one of its grants. Unset, the main-client token path is unchanged (on hold).
export function teamsDedicatedClientId() {
  return process.env.TEAMS_CLIENT_ID?.trim() || null;
}
const DEDICATED_GRAPH_GRANTS = new Set(["Organization.Read.All", "User.Read", "openid", "profile", "email", "offline_access"]);
// Exactly one Teams authentication mode: the dedicated token path and the interactive fallback never fall back to
// each other, so enabling both is a configuration error.
export function teamsAuthenticationConflict() {
  return teamsInteractiveSignInEnabled() && teamsDedicatedClientId() !== null;
}

// Server-only authorization switch (not NEXT_PUBLIC_, so never inlined into browser bundles). The public
// NEXT_PUBLIC_TEAMS_COLLECTION value only controls whether the selector is shown. It applies to local Windows development
// and to the hosted Azure Test site (../runtime); the exception and interactive sign-in below stay local only.
export function teamsCollectionEnabled() {
  return process.env.TEAMS_COLLECTION_ENABLED === "1" && m365Runtime() !== null;
}
// TEMPORARY development compatibility exception (2026-12-09), default off; not permanent and not for production.
// In this tenant the Teams Graph-audience token carries Exchange.Manage, which the Enterprise Application grants only on
// Office 365 Exchange Online. Why Graph tokens include it is undocumented, so its effect there remains uncertain; a token
// carrying it is NOT strictly read-only. The exact value is tolerated only with this separate server-only switch inside
// the approved local Teams runtime, and only when every Graph scope is on the exact allowlist below.
// ON HOLD (2026-12-09): the application-issued delegated Teams token integration is suspended, so this exception is
// disabled and TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE has no effect. The code below is kept for reference only.
const EXCHANGE_MANAGE_EXCEPTION_ON_HOLD = true;
export function exchangeManageExceptionEnabled() {
  if (EXCHANGE_MANAGE_EXCEPTION_ON_HOLD) return false;
  return teamsCollectionEnabled() && m365Runtime() === "local" && process.env.TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE === "1";
}
const TOLERATED_GRAPH_SCOPE = "Exchange.Manage";
// Read-only configuration needs no write-capable Graph scope; refuse to hand one to the Teams module.
const WRITE_SCOPE = /ReadWrite|\.Delete|Delete\.|FullControl|\.Manage|Write\.All|AccessAsUser/i;
const MAX_TOKEN = 16000;

function part(value: string): Record<string, unknown> | null {
  try {
    const parsed: unknown = JSON.parse(Buffer.from(value, "base64url").toString("utf8"));
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed as Record<string, unknown> : null;
  } catch { return null; }
}

function decode(token: unknown) {
  if (typeof token !== "string" || token.length > MAX_TOKEN) return null;
  const parts = token.split(".");
  if (parts.length !== 3 || parts.some(p => !/^[A-Za-z0-9_-]+$/.test(p))) return null;
  const header = part(parts[0]);
  const claims = part(parts[1]);
  if (!header || !claims || typeof header.alg !== "string" || !header.alg || header.alg.toLowerCase() === "none") return null;
  return claims;
}

function same(value: unknown, expected: string) {
  return typeof value === "string" && GUID.test(value) && value.toLowerCase() === expected.toLowerCase();
}

// Sanitized diagnostics: stage names, Boolean check results, HTTP status codes, token-version enums and the names of
// rejected write-capable Graph permissions only. Never tokens, other claims, identifiers, UPNs, headers or response bodies.
type Diagnostics = { stage: string; checks: Record<string, boolean>; claims: Record<string, string | boolean | string[]>;
  http: Record<string, number> };
// Permission names (public OAuth scope identifiers, never claim values or identifiers) that WRITE_SCOPE rejected.
const SCOPE_NAME = /^[A-Za-z0-9._-]{1,100}$/;
// The Microsoft Graph delegated grants shown for this Enterprise Application (2026-12-09) and the OpenID Connect
// scopes. The log always compares the Graph token against it; it is an acceptance allowlist only while the
// Exchange.Manage exception applies, when every Graph scope must be in it or be exactly Exchange.Manage.
const GRAPH_GRANT_REFERENCE = new Set(["DeviceManagementApps.Read.All", "DeviceManagementConfiguration.Read.All",
  "Domain.Read.All", "Group.ReadBasic.All", "Organization.Read.All", "Policy.Read.All", "Sites.Read.All", "User.Read",
  "User.Read.All", "openid", "profile", "email", "offline_access"]);
const scopeNames = (scopes: string[]) => scopes.map(scope => SCOPE_NAME.test(scope) ? scope : "malformed").slice(0, 20);

function version(c: Record<string, unknown>) {
  return c.ver === undefined ? "absent" : c.ver === "1.0" || c.ver === "2.0" ? c.ver : "other";
}

function boundChecks(prefix: string, c: Record<string, unknown>, tenant: string, operator: string, client: string) {
  return {
    [`${prefix}TenantMatches`]: same(c.tid, tenant),
    [`${prefix}OperatorMatches`]: same(c.oid, operator),
    [`${prefix}ClientMatches`]: same(c.azp === undefined ? c.appid : c.azp, client) && (c.appid === undefined || same(c.appid, client)),
    [`${prefix}Unexpired`]: typeof c.exp === "number" && Number.isSafeInteger(c.exp) && c.exp > Date.now() / 1000,
    [`${prefix}UserToken`]: c.idtyp === undefined || c.idtyp === "user",
    [`${prefix}ScopeClaimPresent`]: typeof c.scp === "string",
    [`${prefix}IssuerValid`]: validIssuer(c, tenant),
  };
}

const failed = (checks: Record<string, boolean>) => Object.values(checks).some(value => !value);

// The synchronous claim gate, stage by stage. The first failing stage is the result; "claims" is the
// accepted state. Earlier stages stop evaluation so that no later value is read from unapproved input.
function claimDiagnostics(graphToken: unknown, teamsToken: unknown, tenant: string,
  selectedTenant: string | null, selectedOperator: string | null, verified?: StageCOperator): Diagnostics {
  const result: Diagnostics = { stage: "server-config", checks: {}, claims: {}, http: {} };
  const hosted = m365Runtime() === "hosted";
  // The tenant of the verified Client Tenant Connection; local development without one keeps the tenant of its settings.
  const approvedTenant = m365Tenant(verified);
  const approvedOperator = verified?.operator ?? (hosted ? undefined : process.env.EXCHANGE_PROBE_OPERATOR_ID?.trim());
  const dedicated = teamsDedicatedClientId();
  const mainClient = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  const client = dedicated ?? mainClient;
  Object.assign(result.checks, { collectionEnabled: teamsCollectionEnabled(),
    approvedIdentityConfigured: [approvedTenant, approvedOperator, client].every(value => !!value && GUID.test(value)) });
  if (hosted) {
    // Hosted: only the server-verified connection's operator and only the dedicated client; never the main client's tokens.
    Object.assign(result.checks, { hostedOperatorVerified: !!verified, hostedDedicatedClient: !!dedicated });
  }
  if (dedicated) {
    // A label only, never the client ID. The dedicated client must differ from the main ARM Login client.
    result.claims.teamsClient = "dedicated";
    result.checks.dedicatedClientDistinct = !!mainClient && dedicated.toLowerCase() !== mainClient.toLowerCase();
  }
  if (failed(result.checks) || !approvedTenant || !approvedOperator || !client) return result;
  result.stage = "request-binding";
  Object.assign(result.checks, { reportTenantApproved: same(tenant, approvedTenant),
    selectedTenantApproved: same(selectedTenant, approvedTenant), selectedOperatorApproved: same(selectedOperator, approvedOperator),
    tokensDistinct: graphToken !== teamsToken });
  if (failed(result.checks)) return result;
  result.stage = "token-format";
  const graph = decode(graphToken);
  const teams = decode(teamsToken);
  Object.assign(result.checks, { graphTokenDecoded: !!graph, teamsTokenDecoded: !!teams });
  if (!graph || !teams) return result;
  const graphScopes = typeof graph.scp === "string" ? graph.scp.split(/\s+/) : [];
  const teamsScopes = typeof teams.scp === "string" ? teams.scp.split(/\s+/) : [];
  // The dedicated client's own grants are its reference; the main client keeps the 2026-12-09 grant reference.
  const reference = dedicated ? DEDICATED_GRAPH_GRANTS : GRAPH_GRANT_REFERENCE;
  Object.assign(result.claims, { graphTokenVersion: version(graph), teamsTokenVersion: version(teams),
    teamsUpnPresent: typeof teams.upn === "string", teamsUniqueNamePresent: typeof teams.unique_name === "string",
    graphUserReadScope: graphScopes.includes("User.Read"),
    graphNonReadOnlyScopes: scopeNames(graphScopes.filter(scope => WRITE_SCOPE.test(scope))),
    graphAudienceForm: graph.aud === "00000003-0000-0000-c000-000000000000" ? "graph-app-id"
      : GRAPH_AUDIENCES.has(String(graph.aud)) ? "graph-uri" : "other",
    graphScopesOutsideGrantReference: scopeNames(graphScopes.filter(scope => scope && !reference.has(scope))),
    graphGrantReferenceMissing: [...reference].filter(scope => !["openid", "profile", "email", "offline_access"]
      .includes(scope) && !graphScopes.includes(scope)) });
  const exception = exchangeManageExceptionEnabled() && graphScopes.includes(TOLERATED_GRAPH_SCOPE);
  Object.assign(result.claims, { exchangeManageExceptionEnabled: exchangeManageExceptionEnabled(),
    exchangeManageExceptionApplied: exception, graphTokenStrictlyReadOnly: !graphScopes.some(scope => WRITE_SCOPE.test(scope)),
    graphToleratedScopes: exception ? [TOLERATED_GRAPH_SCOPE] : [] });
  const graphChecks: Record<string, boolean> = { ...boundChecks("graph", graph, approvedTenant, approvedOperator, client),
    graphAudienceAccepted: GRAPH_AUDIENCES.has(String(graph.aud)),
    graphOrganizationScope: graphScopes.includes("Organization.Read.All"),
    // Without the exception, unchanged. With it, only the exact case-sensitive value is exempt from the write check.
    graphNoWriteScope: !graphScopes.some(scope => WRITE_SCOPE.test(scope) && !(exception && scope === TOLERATED_GRAPH_SCOPE)) };
  if (exception) {
    Object.assign(graphChecks, {
      graphRequiredScopesPresent: graphScopes.includes("Organization.Read.All") && graphScopes.includes("User.Read"),
      graphScopesWithinExceptionAllowlist: graphScopes.length > 0
        && graphScopes.every(scope => scope === TOLERATED_GRAPH_SCOPE || GRAPH_GRANT_REFERENCE.has(scope)),
    });
  }
  const teamsChecks: Record<string, boolean> = { ...boundChecks("teams", teams, approvedTenant, approvedOperator, client),
    teamsAudienceAccepted: TEAMS_AUDIENCES.has(String(teams.aud)),
    teamsImpersonationScope: teamsScopes.includes("user_impersonation") };
  if (dedicated) {
    // Added for the dedicated client only (the existing checks above are unchanged): fail closed on any scope it was
    // not granted, write-capable or not.
    Object.assign(graphChecks, {
      graphRequiredScopesPresent: graphScopes.includes("Organization.Read.All") && graphScopes.includes("User.Read"),
      graphScopesWithinDedicatedGrants: graphScopes.length > 0 && graphScopes.every(scope => DEDICATED_GRAPH_GRANTS.has(scope)),
    });
    teamsChecks.teamsScopesWithinDedicatedGrants = teamsScopes.length > 0
      && teamsScopes.every(scope => scope === "user_impersonation");
  }
  Object.assign(result.checks, graphChecks, teamsChecks);
  result.stage = failed(graphChecks) ? "graph-claims" : failed(teamsChecks) ? "teams-claims" : "claims";
  return result;
}

export function verifyTeamsDelegation(graphToken: unknown, teamsToken: unknown, tenant: string,
  selectedTenant: string | null, selectedOperator: string | null): boolean {
  return claimDiagnostics(graphToken, teamsToken, tenant, selectedTenant, selectedOperator).stage === "claims";
}

function validIssuer(c: Record<string, unknown>, tenant: string) {
  const tid = tenant.toLowerCase();
  const iss = typeof c.iss === "string" ? c.iss.toLowerCase() : "";
  const notBefore = c.nbf === undefined || (typeof c.nbf === "number" && c.nbf <= Date.now() / 1000 + 300);
  return notBefore && (c.ver === "2.0" ? iss === `https://login.microsoftonline.com/${tid}/v2.0`
    : iss === `https://sts.windows.net/${tid}/`);
}

type Fetch = (input: string, init: RequestInit) => Promise<Response>;
const MAX_METADATA = 256 * 1024;

async function boundedJson(fetchImpl: Fetch, url: string, headers: Record<string, string> = {}) {
  const response = await fetchImpl(url, { method: "GET", headers: { Accept: "application/json", ...headers },
    cache: "no-store", redirect: "error", signal: AbortSignal.timeout(15000) });
  if (!response.ok) return { status: response.status, body: null as unknown };
  const text = await response.text();
  if (text.length > MAX_METADATA) return { status: response.status, body: null as unknown };
  try { return { status: response.status, body: JSON.parse(text) as unknown }; }
  catch { return { status: response.status, body: null as unknown }; }
}

// Microsoft Graph tokens use a proprietary format that third parties cannot validate, so their claims are never
// proof of identity. Graph validates its own bearer on two bounded reads: the organization must be the verified
// tenant, and /me returns the user the token actually belongs to.
async function graphIdentity(token: string, tenant: string, fetchImpl: Fetch, d: Diagnostics) {
  const authorization = { Authorization: `Bearer ${token}` };
  d.stage = "graph-organization";
  const organization = await boundedJson(fetchImpl, "https://graph.microsoft.com/v1.0/organization?$select=id", authorization);
  d.http.graphOrganization = organization.status;
  const value = organization.body && typeof organization.body === "object"
    ? (organization.body as { value?: unknown }).value : undefined;
  d.checks.graphSingleOrganization = Array.isArray(value) && value.length === 1;
  d.checks.graphOrganizationMatches = Array.isArray(value) && value.length === 1 && same((value[0] as { id?: unknown })?.id, tenant);
  if (!d.checks.graphOrganizationMatches) return null;
  d.stage = "graph-me";
  const me = await boundedJson(fetchImpl, "https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName", authorization);
  d.http.graphMe = me.status;
  const user = me.body && typeof me.body === "object" ? me.body as { id?: unknown; userPrincipalName?: unknown } : null;
  d.checks.graphMeIdValid = !!user && typeof user.id === "string" && GUID.test(user.id);
  d.checks.graphMeUpnPresent = !!user && typeof user.userPrincipalName === "string";
  return user && d.checks.graphMeIdValid && d.checks.graphMeUpnPresent
    ? { id: (user.id as string).toLowerCase(), upn: user.userPrincipalName as string } : null;
}

export type TeamsIdentity = { tenant: string; operator: string; upn: string };
type Log = (line: string) => void;
const ERROR_NAMES = new Set(["TypeError", "TimeoutError", "AbortError", "SyntaxError"]);

async function authenticate(graphToken: unknown, teamsToken: unknown, tenant: string, selectedTenant: string | null,
  selectedOperator: string | null, fetchImpl: Fetch, d: Diagnostics): Promise<TeamsIdentity | null> {
  if (d.stage !== "claims") return null;
  d.stage = "teams-upn";
  const claims = decode(teamsToken) as Record<string, unknown>;
  const upn = typeof claims.upn === "string" ? claims.upn : typeof claims.unique_name === "string" ? claims.unique_name : "";
  d.checks.teamsUpnValid = /^[^@\s]{1,128}@[^@\s]{1,253}$/.test(upn);
  if (!d.checks.teamsUpnValid) return null;
  const operator = String(claims.oid).toLowerCase();
  // Not verified locally (unsupported for this Microsoft-owned resource); the collector must obtain the Teams
  // service's acceptance before any Teams result is used.
  d.claims.teamsTokenServiceValidation = "pending";
  let graphUser: { id: string; upn: string } | null;
  try {
    // The Graph-validated user must be the approved, selected operator named by the Teams token's claims.
    graphUser = await graphIdentity(graphToken as string, tenant, fetchImpl, d);
    if (!graphUser) return null;
    d.stage = "identity-match";
    Object.assign(d.checks, { graphUserMatchesTeamsOperator: graphUser.id === operator,
      graphUserMatchesSelectedOperator: same(selectedOperator, graphUser.id),
      graphUpnMatchesTeamsUpn: graphUser.upn.toLowerCase() === upn.toLowerCase() });
    if (failed(d.checks)) return null;
  } catch (cause) {
    const name = cause instanceof Error ? cause.name : "";
    d.claims.errorCategory = ERROR_NAMES.has(name) ? name : "other";
    return null;
  }
  d.stage = "verified";
  // The returned operator and UPN are Graph's validated values (equal to the Teams claims, checked above).
  return { tenant: tenant.toLowerCase(), operator: graphUser.id, upn: graphUser.upn };
}

export async function authenticateTeamsDelegation(graphToken: unknown, teamsToken: unknown, tenant: string,
  selectedTenant: string | null, selectedOperator: string | null, fetchImpl: Fetch = fetch,
  log: Log = line => console.warn(line), verified?: StageCOperator): Promise<TeamsIdentity | null> {
  const d = claimDiagnostics(graphToken, teamsToken, tenant, selectedTenant, selectedOperator, verified);
  const identity = await authenticate(graphToken, teamsToken, tenant, selectedTenant, selectedOperator, fetchImpl, d);
  // Teams PowerShell can only start after this function returns an identity.
  log(`[teams-auth] ${JSON.stringify({ outcome: identity ? "verified" : "rejected", stage: d.stage,
    teamsPowerShellReached: false, checks: d.checks, claims: d.claims, http: d.http })}`);
  return identity;
}

// Native interactive Microsoft Teams sign-in (owner-approved 2026-12-14; a Teams-only exception to the single sign-in
// requirement, local Windows development only). Server-only switch, default off, and only inside the existing Teams gate.
// In this mode no Microsoft token is accepted or handled: the token path above and its graphNoWriteScope gate are unchanged
// and unused. See FINAL_CONFIG_M365_PLAN.md (2026-12-14).
export function teamsInteractiveSignInEnabled() {
  return teamsCollectionEnabled() && m365Runtime() === "local" && process.env.TEAMS_INTERACTIVE_SIGNIN === "1";
}
// Server-only, default-off, manually initiated connection check: sign in, verify account and tenant, then stop.
export function teamsConnectionCheckOnly() {
  return process.env.TEAMS_CONNECTION_CHECK_ONLY === "1";
}
const UPN = /^[^@\s]{1,128}@[^@\s]{1,253}$/;

// The expected operator comes from the server-verified Stage C connection or the fixed local configuration.
// The tenant still comes from approved configuration. The
// route has already required the server-verified Document Generator session; here the selected Client Tenant Connection
// (tenant and operator object ID) and the report tenant must equal the approved identity. The worker then requires the
// Teams module's signed-in account to equal the approved UPN, and the module tenant and Get-CsTenant TenantId to equal
// the approved tenant, before any configuration read. Limitation: that account match is UPN equality reported by the
// Microsoft Teams module, not cryptographic object-ID verification of the Teams session.
export function approvedTeamsInteractiveIdentity(tenant: unknown, selectedTenant: string | null,
  selectedOperator: string | null, log: Log = line => console.warn(line), verified?: StageCOperator): TeamsIdentity | null {
  const approvedTenant = process.env.EXCHANGE_PROBE_TENANT_ID?.trim() ?? "";
  const approvedOperator = verified?.operator ?? process.env.EXCHANGE_PROBE_OPERATOR_ID?.trim() ?? "";
  const approvedUpn = verified?.upn ?? process.env.EXCHANGE_PROBE_OPERATOR_UPN?.trim() ?? "";
  const checks: Record<string, boolean> = { interactiveSignInEnabled: teamsInteractiveSignInEnabled(),
    approvedIdentityConfigured: GUID.test(approvedTenant) && GUID.test(approvedOperator) && UPN.test(approvedUpn) };
  if (!failed(checks)) {
    Object.assign(checks, { reportTenantApproved: same(tenant, approvedTenant),
      selectedTenantApproved: same(selectedTenant, approvedTenant),
      selectedOperatorApproved: same(selectedOperator, approvedOperator) });
  }
  const approved = !failed(checks);
  // Sanitized: Boolean checks only; never the tenant, operator, UPN or any header value.
  log(`[teams-auth] ${JSON.stringify({ mode: "interactive", outcome: approved ? "approved" : "rejected",
    stage: approved ? "approved-identity" : "request-binding", teamsPowerShellReached: false, checks })}`);
  return approved ? { tenant: approvedTenant.toLowerCase(), operator: approvedOperator.toLowerCase(), upn: approvedUpn } : null;
}
