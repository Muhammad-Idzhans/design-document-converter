import type { JWT } from "next-auth/jwt";
import { randomUUID } from "node:crypto";
import { createRemoteJWKSet, decodeJwt, jwtVerify } from "jose";
import { m365RequestAllowed, m365TenantAllowed } from "../runtime";

export const STAGE_C_BINDING_HEADER = "X-M365-Verified-Binding";
export const STAGE_C_TOKEN_HEADER = "X-M365-Graph-Token";
const GUID = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const GRAPH = "https://graph.microsoft.com";
const AUDIENCES = new Set([GRAPH, GRAPH + "/", "00000003-0000-0000-c000-000000000000"]);

type Binding = { tenant: string; operator: string };
export type StageCOperator = Readonly<Binding & { upn: string }>;
type Identity = { status: "verified"; binding: Binding; scopes: Set<string>; operator: StageCOperator;
  signal: AbortSignal }
  | { status: "unverified" | "reconnect" };

export function stageCRequested() { return process.env.M365_STAGE_C === "1"; }

export function stageCRequestAllowed(request: Request) {
  return stageCRequested() && m365RequestAllowed(request);
}

const CHALLENGE_TTL = 5 * 60 * 1000;
const CONNECTION_TTL = 8 * 60 * 60 * 1000;
const MAX_SESSIONS = 128;
const UPN = /^[^@\s\p{Cc}]{1,128}@[^@\s\p{Cc}]{1,253}$/u;

type Connection = {
  owner: string;
  expires: number;
  nonce?: string;
  client: string;
  binding?: Binding;
  denials?: Map<string, number>;
  checks?: Map<string, { expires: number; result: Promise<Record<string, string>> }>;
  controller: AbortController;
};
const STATE_KEY = Symbol.for("document-generator.stage-c.connections");
const processState = globalThis as unknown as Record<symbol, Map<string, Connection> | undefined>;
const connections = processState[STATE_KEY] ??= new Map<string, Connection>();

function connectionClient() {
  const client = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim().toLowerCase();
  return client && GUID.test(client) ? client : null;
}

export function stageCSessionIssue(session: JWT | null) {
  if (!session) return "session-missing";
  if (typeof session.sub !== "string" || !session.sub) return "owner-missing";
  if (!sessionKey(session)) return "session-refresh-required";
  return null;
}

function sessionKey(session: JWT) {
  return session.sub && typeof session.clientConnectionSession === "string" && GUID.test(session.clientConnectionSession)
    ? session.clientConnectionSession : null;
}

function discard(key: string) {
  const entry = connections.get(key);
  connections.delete(key);
  entry?.controller.abort();
}

export function revokeStageCConnection(session: JWT) {
  const key = sessionKey(session);
  if (key && connections.get(key)?.owner === session.sub) discard(key);
}

function currentConnection(session: JWT) {
  const key = sessionKey(session);
  const entry = key ? connections.get(key) : undefined;
  if (!key || !entry || entry.owner !== session.sub) return null;
  if (entry.expires <= Date.now()) {
    discard(key);
    return null;
  }
  return entry;
}

export function beginStageCConnection(session: JWT) {
  const key = sessionKey(session);
  const client = connectionClient();
  if (!key || !session.sub || !client) return null;
  for (const [id, entry] of connections) {
    if (entry.expires <= Date.now()) discard(id);
  }
  revokeStageCConnection(session);
  if (connections.size >= MAX_SESSIONS) return null;
  const nonce = randomUUID();
  connections.set(key, { owner: session.sub, expires: Date.now() + CHALLENGE_TTL, nonce, client, controller: new AbortController() });
  return { nonce };
}

const microsoftKeys = new Map<string, ReturnType<typeof createRemoteJWKSet>>();
function tenantKeys(tenant: string) {
  let keys = microsoftKeys.get(tenant);
  if (!keys) {
    if (microsoftKeys.size >= MAX_SESSIONS) microsoftKeys.clear();
    microsoftKeys.set(tenant, keys = createRemoteJWKSet(
      new URL("https://login.microsoftonline.com/" + tenant + "/discovery/v2.0/keys"), { timeoutDuration: 5000 }));
  }
  return keys;
}

// The connection's tenant is the one Microsoft signed into the operator's ID token, never a value the browser names.
export async function finishStageCConnection(request: Request, session: JWT, idToken: string) {
  const entry = currentConnection(session);
  const client = connectionClient();
  const nonce = entry?.nonce;
  if (!entry || !nonce || !client || client !== entry.client) return false;
  // Consume the challenge before doing async work, including on failed verification.
  delete entry.nonce;
  try {
    // Read unverified only to choose the tenant's published keys; the signature and the exact issuer are checked with them.
    const claimed = decodeJwt(idToken).tid;
    if (typeof claimed !== "string" || !m365TenantAllowed(claimed)) return false;
    const tenant = claimed.toLowerCase();
    const { payload } = await jwtVerify(idToken, tenantKeys(tenant), {
      algorithms: ["RS256"], issuer: "https://login.microsoftonline.com/" + tenant + "/v2.0", audience: client,
      requiredClaims: ["iat", "exp", "tid", "oid", "nonce", "sub"], maxTokenAge: "5m", clockTolerance: 5,
    });
    if (payload.nonce !== nonce || !matchesId(payload.tid, tenant)
        || typeof payload.oid !== "string" || !GUID.test(payload.oid)) return false;
    const operator = payload.oid.toLowerCase();
    const token = request.headers.get(STAGE_C_TOKEN_HEADER);
    if (!token) return false;
    const evidence = await verifyGraphIdentity(request, token, { tenant, client, operator }, entry.controller.signal);
    if (evidence.status !== "verified" || currentConnection(session) !== entry || request.signal.aborted) return false;
    entry.binding = { tenant, operator };
    entry.expires = Date.now() + CONNECTION_TTL;
    return true;
  } catch { return false; }
}

function matchesId(value: unknown, id: string) {
  return typeof value === "string" && value.toLowerCase() === id;
}

function graphRead(path: string, token: string, signal: AbortSignal) {
  return fetch(GRAPH + "/v1.0" + path, {
    headers: { Authorization: "Bearer " + token }, cache: "no-store", redirect: "error", signal,
  });
}

export async function readBoundedJson(response: Pick<Response, "body">, limit = 512 * 1024) {
  const reader = response.body?.getReader();
  if (!reader) return null;
  const chunks: Uint8Array[] = [];
  let size = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > limit) { await reader.cancel(); return null; }
      chunks.push(value);
    }
    return JSON.parse(Buffer.concat(chunks).toString("utf8"));
  } finally { reader.releaseLock(); }
}

async function verifyGraphIdentity(request: Request, token: string, approval: Binding & { client: string },
  connectionSignal: AbortSignal): Promise<{ status: "verified"; scopes: Set<string>; upn: string }
  | { status: "unverified" | "reconnect" }> {
  if (token.length > 16000) return { status: "unverified" };
  const { tenant, operator, client } = approval;
  try {
    const claims = decodeJwt(token);
    const issuer = claims.ver === "1.0" ? "https://sts.windows.net/" + tenant + "/"
      : claims.ver === "2.0" ? "https://login.microsoftonline.com/" + tenant + "/v2.0" : null;
    const scopes = typeof claims.scp === "string" ? new Set(claims.scp.split(/\s+/)) : new Set<string>();
    // Reject-only checks. Graph verifies the original bearer; decoded claims alone confer no access.
    if (!issuer || claims.iss !== issuer || !AUDIENCES.has(String(claims.aud))
        || !matchesId(claims.tid, tenant) || !matchesId(claims.oid, operator) || !matchesId(claims.azp ?? claims.appid, client)
        || (claims.appid !== undefined && !matchesId(claims.appid, client))
        || (claims.idtyp !== undefined && claims.idtyp !== "user") || !scopes.has("User.Read")
        || typeof claims.exp !== "number" || !Number.isSafeInteger(claims.exp)
        || (claims.nbf !== undefined && (typeof claims.nbf !== "number" || claims.nbf > Date.now() / 1000))) {
      return { status: "unverified" };
    }
    if (claims.exp <= Date.now() / 1000) return { status: "reconnect" };
    const signal = AbortSignal.any([request.signal, connectionSignal, AbortSignal.timeout(12000)]);
    const [me, org] = await Promise.all([graphRead("/me?$select=id,userPrincipalName", token, signal),
      graphRead("/organization?$select=id", token, signal)]);
    if ([me, org].some(result => result.status === 401 || result.headers.get("www-authenticate")?.includes("insufficient_claims"))) {
      return { status: "reconnect" };
    }
    if (!me.ok || !org.ok) return { status: "unverified" };
    const [user, organization] = await Promise.all([readBoundedJson(me), readBoundedJson(org)]);
    if (!matchesId(user?.id, operator) || typeof user?.userPrincipalName !== "string" || !UPN.test(user.userPrincipalName)
        || !Array.isArray(organization?.value)
        || organization.value.length !== 1 || Object.hasOwn(organization, "@odata.nextLink")
        || !matchesId(organization.value[0]?.id, tenant)) return { status: "unverified" };
    return { status: "verified", scopes, upn: user.userPrincipalName };
  } catch { return { status: "unverified" }; }
}

export async function verifyStageCBinding(request: Request, session: JWT,
  token = request.headers.get(STAGE_C_TOKEN_HEADER)): Promise<Identity> {
  if (!stageCRequestAllowed(request)) return { status: "unverified" };
  const entry = currentConnection(session);
  if (!entry?.binding || !token) return { status: "reconnect" };
  const { tenant, operator } = entry.binding;
  if (connectionClient() !== entry.client || !m365TenantAllowed(tenant)) return { status: "unverified" };
  const evidence = await verifyGraphIdentity(request, token, { tenant, operator, client: entry.client },
    entry.controller.signal);
  if (currentConnection(session) !== entry) return { status: "reconnect" };
  if (evidence.status !== "verified") return evidence;
  return { status: "verified", binding: { tenant, operator },
    operator: { tenant, operator, upn: evidence.upn }, scopes: evidence.scopes, signal: entry.controller.signal };
}

/** The signal of the session's current verified connection: aborted when it ends or another one replaces it. */
export function stageCConnectionSignal(session: JWT) {
  const entry = currentConnection(session);
  return entry?.binding ? entry.controller.signal : null;
}

const CHECK_TTL = 5 * 60 * 1000;
// A confirmed refusal observed in a connection-time check or a collection request. It is only a hint for the selector,
// kept for this verified connection, replaced by the next observation of the same category and discarded with the connection.
const DENIAL_TTL = 15 * 60 * 1000;

// Only a verified collector result or a verified service check populates these short-lived hints, inside the exact
// connected application session. Disconnecting, reconnecting, switching account or expiry discards them.
export function recordAccessDenials(session: JWT, signal: AbortSignal, checked: readonly string[], denied: readonly string[]) {
  const entry = currentConnection(session);
  if (!entry || entry.controller.signal !== signal || signal.aborted) return;
  const denials = entry.denials ??= new Map();
  const expires = Date.now() + DENIAL_TTL;
  for (const category of checked) {
    if (denied.includes(category)) denials.set(category, expires);
    else denials.delete(category);
  }
}

export function recordedDenialStatuses(session: JWT, signal: AbortSignal) {
  const entry = currentConnection(session);
  if (!entry || entry.controller.signal !== signal || !entry.denials || signal.aborted) return {};
  return Object.fromEntries([...entry.denials].filter(([, expires]) => expires > Date.now())
    .map(([category]) => [category, "denied"]));
}

// One check of a kind per connection at a time, reused for five minutes or for the given lifetime (at most the connection's
// own). A check that fails is not reused: a failed check is unknown access, never a denial.
export function sharedAccessCheck(session: JWT, signal: AbortSignal, name: string,
  run: () => Promise<Record<string, string>>, lifetime = CHECK_TTL): Promise<Record<string, string>> {
  const entry = currentConnection(session);
  if (!entry || entry.controller.signal !== signal || signal.aborted) return Promise.resolve({});
  const checks = entry.checks ??= new Map();
  const cached = checks.get(name);
  if (cached && cached.expires > Date.now()) return cached.result;
  const result = run().catch(() => {
    if (checks.get(name)?.result === result) checks.delete(name);
    return {};
  });
  checks.set(name, { expires: Date.now() + lifetime, result });
  return result;
}

// Bounded single-object reads, one per category that Microsoft can refuse for the connected account. Only Microsoft's
// explicit authorization refusal is a denial. A successful read does not prove access to the full category or to its
// supplemental reads, so it stays unknown; Microsoft still enforces access during collection.
type Probe = readonly [category: string, path: string, scope: string];
const ENTRA_PROBES: readonly Probe[] = [
  ["defaults", "/policies/identitySecurityDefaultsEnforcementPolicy?$select=id", "Policy.Read.All"],
  ["methods", "/policies/authenticationMethodsPolicy?$select=id", "Policy.Read.All"],
  ["policies", "/identity/conditionalAccess/policies?$top=1&$select=id", "Policy.Read.All"],
  ["locations", "/identity/conditionalAccess/namedLocations?$top=1&$select=id", "Policy.Read.All"],
  ["users", "/users?$top=1&$select=id", "User.Read.All"],
  ["deleted", "/directory/deletedItems/microsoft.graph.user?$top=1&$select=id", "User.Read.All"],
  ["domains", "/domains?$select=id", "Domain.Read.All"],
];
const ENTRA_DENIALS = new Set(["Authorization_RequestDenied", "AccessDenied"]);
// The Intune collector's roots. Intune reports a refusal as HTTP 403; a category is denied only when every root is.
const INTUNE_PROBES: readonly Probe[] = [
  ["intune:device-configuration", "/deviceManagement/deviceConfigurations?$top=1&$select=id", "DeviceManagementConfiguration.Read.All"],
  ["intune:device-compliance", "/deviceManagement/deviceCompliancePolicies?$top=1&$select=id", "DeviceManagementConfiguration.Read.All"],
  ["intune:app-protection", "/deviceAppManagement/androidManagedAppProtections?$top=1&$select=id", "DeviceManagementApps.Read.All"],
  ["intune:app-protection", "/deviceAppManagement/iosManagedAppProtections?$top=1&$select=id", "DeviceManagementApps.Read.All"],
];

async function probeCategories(token: string, scopes: Set<string>, probes: readonly Probe[], denials: Set<string> | null,
  signal: AbortSignal) {
  const outcomes = await Promise.all(probes.map(async ([category, path, scope]) => {
    // Without the delegated scope in this token the result would say nothing about the account's access.
    if (!scopes.has(scope)) return [category, "unknown"] as const;
    try {
      const response = await graphRead(path, token, signal);
      if (response.status === 403 && !response.headers.get("www-authenticate")?.includes("insufficient_claims")) {
        if (!denials) {
          await response.body?.cancel();
          return [category, "denied"] as const;
        }
        const data = await readBoundedJson(response);
        if (denials.has(data?.error?.code)) return [category, "denied"] as const;
      } else await response.body?.cancel();
    } catch { /* A failed check is not a permission denial. */ }
    return [category, "unknown"] as const;
  }));
  // A category is reported only when every one of its reads gave the same refusal; any other mix is unknown.
  const grouped = new Map<string, string[]>();
  for (const [category, status] of outcomes) grouped.set(category, [...grouped.get(category) ?? [], status]);
  return Object.fromEntries([...grouped].flatMap(([category, states]) =>
    states.every(state => state === states[0]) && states[0] !== "unknown" ? [[category, states[0]]] : []));
}

export async function probeStageCCategories(request: Request, scopes: Set<string>, connectionSignal: AbortSignal) {
  const token = request.headers.get(STAGE_C_TOKEN_HEADER);
  if (!token) return {};
  return probeCategories(token, scopes, ENTRA_PROBES, ENTRA_DENIALS,
    AbortSignal.any([request.signal, connectionSignal, AbortSignal.timeout(8000)]));
}

// The Intune token is verified for the same connection before this runs (verifyStageCBinding).
export async function probeStageCIntune(request: Request, token: string, scopes: Set<string>, connectionSignal: AbortSignal) {
  return probeCategories(token, scopes, INTUNE_PROBES, null,
    AbortSignal.any([request.signal, connectionSignal, AbortSignal.timeout(8000)]));
}
