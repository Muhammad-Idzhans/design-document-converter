/** Dedicated, privileged SharePoint authentication: server-side confidential client (owner-approved 2026-12-15). */
// Registration "Document Generator Enfrasys SharePoint Login" (single tenant), delegated SharePoint AllSites.FullControl.
// AllSites.FullControl is privileged and write-capable and is never classified as read-only. The application limits
// itself to fixed read commands, but the token stays privileged, so it is obtained, checked and used only inside this
// server process and the PowerShell worker. It never reaches browser JavaScript, a response, a log, a cookie, the
// session, the task store, History, a document or a file, and no refresh token is requested or kept.
//
// Authorization code flow with PKCE (S256), prompt=none and response_mode=form_post against the tenant-specific
// Microsoft Entra endpoints. openid-client (already installed with next-auth, which uses it for the app's own sign-in)
// builds the authorization URL, performs the code exchange and validates the ID token: signature against the tenant's
// published keys, issuer, audience, expiry, not-before and nonce. Microsoft requires a PS256 client assertion with an
// x5t#S256 header, which openid-client's own private_key_jwt does not produce, so the assertion is built here and
// signed by Windows with the non-exportable certificate key in the current user's certificate store; locally Node.js never
// holds private key material. Local Windows development only, default-off, no interactive fallback.
// Only signing the assertion for the On-Behalf-Of exchange (obo-auth.ts) can also run on the hosted Azure Test frontend,
// in this process with a separate Test-only certificate from an app setting, behind its own switch
// (hostedCertificateEnabled and hostedSigningKey below).
import { constants, createHash, createPrivateKey, randomBytes, randomUUID, sign, timingSafeEqual, verify as verifySignature,
  X509Certificate, type KeyObject } from "node:crypto";
import { execFile } from "node:child_process";
import { custom, errors, generators, Issuer } from "openid-client";
import type { Client, CustomHttpOptionsProvider } from "openid-client";
import { m365Runtime } from "../runtime";
import { teamsPowerShellPath } from "../teams/collector";
import { decodeTokenClaims, isReadOnlyScope, sameGuid, SHAREPOINT_ADMIN_HOST, SHAREPOINT_APP_ID, validTokenIssuer }
  from "./diagnostic";

export const SHAREPOINT_FULL_CONTROL_SCOPE = "AllSites.FullControl";
export const ADMIN_APP_ORIGIN = "http://localhost:3000";
export const ADMIN_DIAGNOSTIC_PATH = "/api/m365/sharepoint/admin-diagnostic";
// The only redirect URI: fixed, registered as a Web redirect URI, never taken from a request.
export const ADMIN_REDIRECT_URI = `${ADMIN_APP_ORIGIN}${ADMIN_DIAGNOSTIC_PATH}`;
export const ENTRA_AUTHORITY = "https://login.microsoftonline.com";
export const ADMIN_BINDING_COOKIE = "sp-admin-binding";
export const ADMIN_REQUEST_TTL_MS = 120_000;
const MAX_PENDING = 2;
const ASSERTION_LIFETIME_S = 300; // Microsoft: keep exp 5-10 minutes after nbf at most.
const MIN_TOKEN_LIFETIME_S = 300;
const CLOCK_SKEW_S = 60;
const MAX_HOSTED_KEY = 16 * 1024;
const MAX_CERTIFICATE_VALIDITY_MS = 90 * 24 * 60 * 60 * 1000;
const SIGNER_TIMEOUT_MS = 30_000;
const HTTP_TIMEOUT_MS = 10_000;
const JWT_BEARER = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer";
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const UPN = /^[^@\s]{1,128}@[^@\s]{1,253}$/;
const THUMBPRINT = /^[0-9A-F]{40}$/;
const RANDOM = /^[A-Za-z0-9_-]{22,128}$/;
const SCOPE_NAME = /^[A-Za-z0-9._-]{1,100}$/;

export function sharePointAdminDiagnosticEnabled() {
  return process.env.SHAREPOINT_ADMIN_DIAGNOSTIC === "1" && process.env.NODE_ENV === "development"
    && process.platform === "win32" && process.env.NEXTAUTH_URL === ADMIN_APP_ORIGIN;
}

// The Stage B reads switch. On its own it enables nothing: Stage B also needs the popup switch (below), and while it is
// set every Stage A request, frame or popup, is refused.
export function sharePointAdminReadsEnabled() {
  return sharePointAdminDiagnosticEnabled() && process.env.SHAREPOINT_ADMIN_READS === "1";
}

// Temporary Stage A feasibility diagnostic (owner-approved 2026-12-15): the same authorization request, loaded in a
// window the operator opens from the console instead of the hidden frame, because a top-level window's navigation
// back to this local origin is not subject to the browser's Local Network Access checks on frames. Separate switch;
// a Stage A popup request never yields a usable token, and the route refuses it while the reads switch is set.
export function sharePointAdminPopupDiagnosticEnabled() {
  return sharePointAdminDiagnosticEnabled() && process.env.SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC === "1";
}

// Stage B administrative feasibility diagnostic (owner-approved for offline implementation 2026-12-15): the four fixed
// reads, through the popup only, with both the popup and the reads switches. The hidden frame never reaches the reads.
export function sharePointAdminStageBEnabled() {
  return sharePointAdminPopupDiagnosticEnabled() && process.env.SHAREPOINT_ADMIN_READS === "1";
}

// Owner decision, default off: on the hosted Linux frontend the key comes from an app setting of that app only, so it is
// exportable. An App Service certificate is never used: Production shares its web space and could load it. The local rule,
// a non-exportable key in the Windows certificate store, does not change, and neither setting has an effect there.
export function hostedCertificateEnabled() {
  return m365Runtime() === "hosted" && process.env.SHAREPOINT_HOSTED_CERTIFICATE === "1";
}

// How Microsoft Entra's response is delivered: into the hidden frame, or into the operator-opened popup window.
export type AdminRequestMode = "frame" | "popup";
// What the request is for, recorded by the server when it starts and never taken from the browser afterwards:
// "token-check" (Stage A: the token is validated and discarded) or "admin-reads" (Stage B: the fixed reads).
export type AdminRequestPurpose = "token-check" | "admin-reads";

// One Stage B attempt per server start. Kept on the process-wide global object rather than in this module, so that the
// development server recompiling or unloading this route cannot reset it; only a server restart does. It is set when
// the Stage B authorization request is issued, whatever happens afterwards, and nothing retries.
const ADMIN_READS_ATTEMPT = Symbol.for("document-generator.sharepoint-admin-reads.attempted");
const processWide = globalThis as unknown as Record<symbol, boolean | undefined>;
export function sharePointAdminReadsAttemptUsed() {
  return processWide[ADMIN_READS_ATTEMPT] === true;
}

export type AdminConfig = { tenant: string; operator: string; upn: string; adminHost: string; clientId: string;
  thumbprint: string };

// Approved values come only from server-side settings, never from the browser.
export function adminConfiguration(): { checks: Record<string, boolean>; config: AdminConfig | null } {
  const env = process.env;
  const tenant = env.EXCHANGE_PROBE_TENANT_ID?.trim().toLowerCase() ?? "";
  const operator = env.EXCHANGE_PROBE_OPERATOR_ID?.trim().toLowerCase() ?? "";
  const upn = env.EXCHANGE_PROBE_OPERATOR_UPN?.trim() ?? "";
  const adminHost = env.SHAREPOINT_PROBE_ADMIN_HOST?.trim().toLowerCase() ?? "";
  const clientId = env.SHAREPOINT_CLIENT_ID?.trim().toLowerCase() ?? "";
  // The Windows certificate thumbprint (SHA-1), an identifier only; the private key never leaves the certificate store.
  const thumbprint = (env.SHAREPOINT_CLIENT_CERT_THUMBPRINT ?? "").replace(/[\s:]/g, "").toUpperCase();
  const otherClients = [env.NEXT_PUBLIC_AZURE_CLIENT_ID, env.TEAMS_CLIENT_ID, env.NEXT_PUBLIC_TEAMS_CLIENT_ID,
    env.ENFRASYS_APPLICATION_CLIENT_ID].map(value => value?.trim().toLowerCase()).filter(Boolean);
  const checks = {
    diagnosticEnabled: sharePointAdminDiagnosticEnabled(),
    // The AllSites.Read diagnostic and this privileged path are never enabled together.
    readDiagnosticDisabled: env.SHAREPOINT_ACCESS_DIAGNOSTIC !== "1",
    approvedIdentityConfigured: GUID.test(tenant) && GUID.test(operator) && UPN.test(upn),
    approvedAdminHostConfigured: SHAREPOINT_ADMIN_HOST.test(adminHost),
    dedicatedClientConfigured: GUID.test(clientId),
    dedicatedClientDistinct: GUID.test(clientId) && !otherClients.includes(clientId),
    certificateThumbprintConfigured: THUMBPRINT.test(thumbprint),
  };
  return { checks, config: Object.values(checks).every(Boolean)
    ? { tenant, operator, upn, adminHost, clientId, thumbprint } : null };
}

const tokenEndpoint = (authority: string, tenant: string) => `${authority}/${tenant}/oauth2/v2.0/token`;
const clients = new Map<string, Client>();

// Static, tenant-specific Microsoft Entra metadata (no discovery request). Client authentication is the certificate
// assertion added to the token request; "none" here only stops openid-client adding its own, non-compliant one.
function oidcClient(config: AdminConfig, authority: string): Client {
  const key = `${authority}|${config.tenant}|${config.clientId}`;
  const cached = clients.get(key);
  if (cached) return cached;
  const base = `${authority}/${config.tenant}`;
  const issuer = new Issuer({ issuer: `${base}/v2.0`, authorization_endpoint: `${base}/oauth2/v2.0/authorize`,
    token_endpoint: tokenEndpoint(authority, config.tenant), jwks_uri: `${base}/discovery/v2.0/keys` });
  const http: CustomHttpOptionsProvider = (_url, options) => ({ ...options, timeout: HTTP_TIMEOUT_MS });
  issuer[custom.http_options] = http;
  const client = new issuer.Client({ client_id: config.clientId, redirect_uris: [ADMIN_REDIRECT_URI],
    response_types: ["code"], token_endpoint_auth_method: "none", id_token_signed_response_alg: "RS256" });
  client[custom.http_options] = http;
  client[custom.clock_tolerance] = CLOCK_SKEW_S;
  clients.set(key, client);
  return client;
}

type Pending = { requestId: string; state: string; nonce: string; codeVerifier: string; bindingHash: Buffer;
  sessionHash: Buffer; config: AdminConfig; authority: string; expiresAt: number; mode: AdminRequestMode;
  purpose: AdminRequestPurpose; status: "pending" | "received" | "error"; code: string | null;
  authorizationError: { error: string; aadsts: string | null } | null };

// In memory only: single-use authorization requests, at most two at a time, each expiring after two minutes.
const pendingById = new Map<string, Pending>();
const pendingByState = new Map<string, Pending>();
const sha256 = (value: string) => createHash("sha256").update(value, "utf8").digest();
const sameSecret = (value: string | null, expected: Buffer) => typeof value === "string" && value.length > 0
  && timingSafeEqual(sha256(value), expected);

function drop(entry: Pending) {
  entry.code = null;
  pendingById.delete(entry.requestId);
  pendingByState.delete(entry.state);
}

function purge(now: number) {
  for (const entry of [...pendingById.values()]) if (entry.expiresAt <= now) drop(entry);
}

export function pendingAdminRequestCount(now = Date.now()) {
  purge(now);
  return pendingById.size;
}

// Stage 1, same-origin and signed in: a cryptographically random state, nonce and PKCE verifier, bound to the
// initiating application session and to a browser-binding cookie, plus the server-built authorization URL. The
// authorization request is identical in both modes and for both purposes; the mode only fixes how its response must
// arrive, and the purpose, recorded here, decides whether a verified token is discarded or used for the fixed reads.
export function startAdminAuthentication(config: AdminConfig, session: string,
  options: { now?: number; authority?: string; mode?: AdminRequestMode; purpose?: AdminRequestPurpose } = {}) {
  const now = options.now ?? Date.now();
  const authority = options.authority ?? ENTRA_AUTHORITY;
  const mode: AdminRequestMode = options.mode === "popup" ? "popup" : "frame";
  const purpose: AdminRequestPurpose = options.purpose === "admin-reads" ? "admin-reads" : "token-check";
  purge(now);
  if (!session || pendingById.size >= MAX_PENDING) return null;
  // Stage B: popup only, both switches, and only the first attempt since the server started.
  if (purpose === "admin-reads" && (mode !== "popup" || !sharePointAdminStageBEnabled()
    || sharePointAdminReadsAttemptUsed())) return null;
  const binding = randomBytes(32).toString("base64url");
  const entry: Pending = { requestId: randomBytes(16).toString("base64url"), state: generators.state(),
    nonce: generators.nonce(), codeVerifier: generators.codeVerifier(), bindingHash: sha256(binding),
    sessionHash: sha256(session), config, authority, expiresAt: now + ADMIN_REQUEST_TTL_MS, mode, purpose,
    status: "pending", code: null, authorizationError: null };
  if (purpose === "admin-reads") processWide[ADMIN_READS_ATTEMPT] = true;
  pendingById.set(entry.requestId, entry);
  pendingByState.set(entry.state, entry);
  const authorizationUrl = oidcClient(config, authority).authorizationUrl({
    scope: `openid profile https://${config.adminHost}/${SHAREPOINT_FULL_CONTROL_SCOPE}`,
    redirect_uri: ADMIN_REDIRECT_URI, response_type: "code", response_mode: "form_post", prompt: "none",
    login_hint: config.upn, state: entry.state, nonce: entry.nonce,
    code_challenge: generators.codeChallenge(entry.codeVerifier), code_challenge_method: "S256" });
  return { requestId: entry.requestId, authorizationUrl, binding, expiresInSeconds: ADMIN_REQUEST_TTL_MS / 1000 };
}

const AUTHORIZATION_ERRORS = new Set(["login_required", "interaction_required", "consent_required",
  "account_selection_required", "access_denied", "invalid_request", "unauthorized_client", "invalid_client",
  "invalid_scope", "unsupported_response_type", "server_error", "temporarily_unavailable"]);
const TOKEN_ERRORS = new Set(["invalid_grant", "invalid_client", "invalid_request", "unauthorized_client",
  "invalid_scope", "interaction_required", "consent_required", "temporarily_unavailable", "server_error"]);
// Only the AADSTS code is kept: error descriptions can contain account names and are never stored or logged.
const aadsts = (value: unknown) => typeof value === "string" ? value.match(/\bAADSTS\d{5,7}\b/)?.[0] ?? null : null;

export type CallbackOutcome = { status: "received" | "error" | "rejected"; requestId: string | null;
  reason: string | null; error: string | null; aadsts: string | null };

// Stage 2, Microsoft Entra's cross-site form_post into the hidden frame (or, for a popup request, the popup window).
// It carries no session cookie (SameSite) and needs none: it is accepted only for a known, unexpired request that has
// had no response yet, arriving the way its mode requires, and it only records the one-time code against that
// request. Nothing is redeemed here. A second response for the same request (replay), or a response arriving the
// wrong way, invalidates the request.
export function receiveAdminCallback(form: URLSearchParams,
  context: { now?: number; destination?: string | null } = {}): CallbackOutcome {
  const now = context.now ?? Date.now();
  const rejected = (reason: string, requestId: string | null = null): CallbackOutcome =>
    ({ status: "rejected", requestId, reason, error: null, aadsts: null });
  const single = (name: string) => {
    const values = form.getAll(name);
    return values.length === 0 ? null : values.length === 1 ? values[0] : undefined;
  };
  const state = single("state");
  if (typeof state !== "string" || !RANDOM.test(state)) return rejected("invalid-response");
  const entry = pendingByState.get(state);
  if (!entry) return rejected("unknown-request");
  if (entry.expiresAt <= now) { drop(entry); return rejected("expired", entry.requestId); }
  if (entry.status !== "pending") { drop(entry); return rejected("replayed", entry.requestId); }
  // Sec-Fetch-Dest: a frame request's response must load in a frame (an absent header is tolerated, as before); a
  // popup request's response must load as a top-level document, and the header must be present.
  const destination = context.destination ?? null;
  if (entry.mode === "popup" ? destination !== "document" : destination !== null && destination !== "iframe") {
    drop(entry);
    return rejected("mode-mismatch", entry.requestId);
  }
  const code = single("code");
  const error = single("error");
  if (code === undefined || error === undefined || (code === null) === (error === null)) {
    drop(entry);
    return rejected("invalid-response", entry.requestId);
  }
  if (error !== null) {
    entry.status = "error";
    entry.authorizationError = { error: AUTHORIZATION_ERRORS.has(error) ? error : "other",
      aadsts: aadsts(single("error_description")) };
    return { status: "error", requestId: entry.requestId, reason: null, ...entry.authorizationError };
  }
  if (!code || code.length > 8192) { drop(entry); return rejected("invalid-response", entry.requestId); }
  entry.status = "received";
  entry.code = code;
  return { status: "received", requestId: entry.requestId, reason: null, error: null, aadsts: null };
}

export type AdminIdentity = { tenant: string; operator: string; upn: string; adminUrl: string };
export type AdminAuthSummary = { outcome: "verified" | "rejected"; stage: string; tokenClass: "privileged-full-control";
  requestMode: AdminRequestMode | null; purpose: AdminRequestPurpose | null; checks: Record<string, boolean>;
  claims: Record<string, string | string[]>;
  failure: { class: string; error: string | null; aadsts: string | null } | null };
export type AdminAuthResult = { auth: AdminAuthSummary;
  useToken: (<T>(task: (token: string, identity: AdminIdentity) => Promise<T>) => Promise<T>) | null };
export type AssertionSigner = (config: AdminConfig, audience: string, nowSeconds: number) =>
  Promise<{ assertion: string | null; failure: string | null }>;

const failedChecks = (checks: Record<string, boolean>) => Object.values(checks).some(value => !value);
const names = (scopes: string[]) => scopes.map(scope => SCOPE_NAME.test(scope) ? scope : "malformed").slice(0, 20);

// The dedicated privileged gate, separate from the AllSites.Read gate (which is unchanged and still rejects
// AllSites.FullControl). Exactly one scope, AllSites.FullControl, from exactly the dedicated client, for the approved
// tenant, operator and admin host, as a delegated user token. There is no tolerance list. The token came straight from
// Microsoft Entra over TLS to this server; SharePoint's own validation and current-user check (Stage B) remain the
// authoritative acceptance check for the resource token.
export function verifySharePointAdminToken(token: unknown, config: AdminConfig, idToken: { tid: unknown; oid: unknown },
  nowSeconds = Date.now() / 1000) {
  const checks: Record<string, boolean> = {};
  const claims: Record<string, string | string[]> = { tokenClass: "privileged-full-control" };
  const c = decodeTokenClaims(token);
  checks.accessTokenDecoded = !!c;
  if (!c) return { checks, claims };
  const scopes = typeof c.scp === "string" ? c.scp.split(/\s+/).filter(Boolean) : [];
  const audience = String(c.aud);
  const audienceForm = audience === `https://${config.adminHost}` || audience === `https://${config.adminHost}/`
    ? "admin-host" : audience === SHAREPOINT_APP_ID ? "sharepoint-app-id"
      : /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/?$/i.test(audience) ? "other-sharepoint-host" : "other";
  const upn = typeof c.upn === "string" ? c.upn : typeof c.unique_name === "string" ? c.unique_name : "";
  Object.assign(claims, {
    tokenVersion: c.ver === "1.0" || c.ver === "2.0" ? c.ver : c.ver === undefined ? "absent" : "other",
    audienceForm, scopes: names(scopes),
    unapprovedScopes: names(scopes.filter(scope => scope !== SHAREPOINT_FULL_CONTROL_SCOPE)),
    // Reported, never suppressed: AllSites.FullControl is not a read-only permission.
    nonReadOnlyScopes: names(scopes.filter(scope => !isReadOnlyScope(scope))) });
  Object.assign(checks, {
    clientMatches: sameGuid(c.azp === undefined ? c.appid : c.azp, config.clientId)
      && (c.appid === undefined || sameGuid(c.appid, config.clientId)),
    scopeExact: scopes.length === 1 && scopes[0] === SHAREPOINT_FULL_CONTROL_SCOPE,
    delegatedUserToken: typeof c.scp === "string" && c.roles === undefined && (c.idtyp === undefined || c.idtyp === "user"),
    tenantMatches: sameGuid(c.tid, config.tenant) && sameGuid(idToken.tid, config.tenant),
    operatorMatches: sameGuid(c.oid, config.operator) && sameGuid(idToken.oid, config.operator),
    upnMatches: UPN.test(upn) && upn.toLowerCase() === config.upn.toLowerCase(),
    issuerValid: validTokenIssuer(c, config.tenant),
    notBeforeValid: c.nbf === undefined || (typeof c.nbf === "number" && c.nbf <= nowSeconds + CLOCK_SKEW_S),
    unexpired: typeof c.exp === "number" && Number.isSafeInteger(c.exp) && c.exp > nowSeconds + MIN_TOKEN_LIFETIME_S,
    audienceExact: audienceForm === "admin-host" || audienceForm === "sharepoint-app-id",
  });
  return { checks, claims };
}

// openid-client errors carry the ID token, code, state and nonce: only a fixed class (and an AADSTS code) is kept.
function classifyExchangeError(error: unknown) {
  const e = (error ?? {}) as { name?: unknown; message?: unknown; error?: unknown; error_description?: unknown;
    code?: unknown };
  if (error instanceof errors.OPError || e.name === "OPError") {
    return { class: "token-endpoint", error: TOKEN_ERRORS.has(String(e.error)) ? String(e.error) : "other",
      aadsts: aadsts(e.error_description) };
  }
  const message = typeof e.message === "string" ? e.message : "";
  const rules: [RegExp, string][] = [[/^state mismatch/, "state-mismatch"], [/^nonce mismatch/, "id-token-nonce"],
    [/signature/, "id-token-signature"], [/^unexpected iss/, "id-token-issuer"], [/^aud /, "id-token-audience"],
    [/^azp mismatch/, "id-token-authorized-party"], [/^JWT expired/, "id-token-expired"],
    [/^JWT not active yet/, "id-token-not-yet-valid"], [/^unexpected JWT alg/, "id-token-algorithm"],
    [/^missing required JWT property/, "id-token-claims"], [/^id_token not present/, "id-token-missing"],
    [/^failed to decode JWT/, "id-token-malformed"], [/timed out/, "timeout"]];
  const rule = rules.find(([pattern]) => pattern.test(message));
  if (rule) return { class: rule[1], error: null, aadsts: null };
  if (typeof e.code === "string" && /^E[A-Z_]{2,40}$/.test(e.code)) return { class: "network", error: null, aadsts: null };
  return { class: "exchange-failed", error: null, aadsts: null };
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

// Stage 3, same-origin and signed in. The request is consumed atomically first, whatever happens next, so a request,
// a code and a token are each used at most once.
export async function completeAdminAuthentication(requestId: unknown, session: string, binding: string | null,
  deps: { signAssertion?: AssertionSigner; now?: () => number } = {}): Promise<AdminAuthResult> {
  const auth: AdminAuthSummary = { outcome: "rejected", stage: "request", tokenClass: "privileged-full-control",
    requestMode: null, purpose: null, checks: {}, claims: {}, failure: null };
  const done = (): AdminAuthResult => ({ auth, useToken: null });
  const entry = typeof requestId === "string" && RANDOM.test(requestId) ? pendingById.get(requestId) : undefined;
  const code = entry?.code ?? null;
  if (entry) drop(entry);
  const nowMs = (deps.now ?? Date.now)();
  auth.checks.requestKnown = !!entry;
  if (!entry) return done();
  auth.requestMode = entry.mode;
  auth.purpose = entry.purpose;
  Object.assign(auth.checks, { requestUnexpired: entry.expiresAt > nowMs,
    sessionMatches: sameSecret(session, entry.sessionHash), browserBindingMatches: sameSecret(binding, entry.bindingHash),
    callbackReceived: entry.status !== "pending" });
  if (failedChecks(auth.checks)) return done();
  auth.stage = "authorization";
  auth.checks.authorizationGranted = entry.status === "received" && !!code;
  if (entry.authorizationError) auth.failure = { class: "authorization", ...entry.authorizationError };
  if (failedChecks(auth.checks)) return done();
  auth.stage = "client-assertion";
  const audience = tokenEndpoint(entry.authority, entry.config.tenant);
  const signed = await (deps.signAssertion ?? signClientAssertion)(entry.config, audience, Math.floor(nowMs / 1000));
  auth.checks.clientAssertionSigned = !!signed.assertion;
  if (!signed.assertion) {
    auth.failure = { class: signed.failure ?? "signer-failed", error: null, aadsts: null };
    return done();
  }
  auth.stage = "token-exchange";
  let tokenSet;
  try {
    tokenSet = await oidcClient(entry.config, entry.authority).callback(ADMIN_REDIRECT_URI,
      { code: code as string, state: entry.state },
      { state: entry.state, nonce: entry.nonce, code_verifier: entry.codeVerifier, response_type: "code" },
      { exchangeBody: { client_assertion_type: JWT_BEARER, client_assertion: signed.assertion } });
  } catch (error) {
    auth.checks.tokenExchangedAndIdTokenValidated = false;
    auth.failure = classifyExchangeError(error);
    return done();
  }
  // openid-client has validated the ID token signature, issuer, audience, expiry, not-before and nonce.
  auth.checks.tokenExchangedAndIdTokenValidated = true;
  auth.stage = "id-token";
  const id = tokenSet.claims();
  const accessToken = tokenSet.access_token;
  Object.assign(auth.checks, { idTokenTenantMatches: sameGuid(id.tid, entry.config.tenant),
    idTokenOperatorMatches: sameGuid(id.oid, entry.config.operator),
    // offline_access is never requested; a refresh token in the response is refused and discarded.
    noRefreshToken: tokenSet.refresh_token === undefined });
  tokenSet.refresh_token = undefined;
  tokenSet.access_token = undefined;
  tokenSet.id_token = undefined;
  if (failedChecks(auth.checks)) return done();
  auth.stage = "access-token";
  const gate = verifySharePointAdminToken(accessToken, entry.config, { tid: id.tid, oid: id.oid }, nowMs / 1000);
  Object.assign(auth.checks, gate.checks);
  auth.claims = gate.claims;
  if (failedChecks(auth.checks) || typeof accessToken !== "string") return done();
  auth.outcome = "verified";
  auth.stage = "verified";
  // Only a Stage B request (recorded as admin-reads when it started, answered in the popup, with Stage B still
  // enabled) releases the token, once, to the fixed reads. Every Stage A request, frame or popup, ends here and its
  // verified token is discarded unused: the hidden frame no longer reaches the reads.
  if (entry.purpose !== "admin-reads" || entry.mode !== "popup" || !sharePointAdminStageBEnabled()) return done();
  return { auth, useToken: singleUse(accessToken, { tenant: entry.config.tenant, operator: entry.config.operator,
    upn: entry.config.upn, adminUrl: `https://${entry.config.adminHost}` }) };
}

// Signs one client assertion with the certificate in the current user's store, looked up by thumbprint. The
// signing input comes in on stdin and the assertion goes back on stdout to this process only; neither is printed or
// logged. The script reports facts (key exportability, the public certificate); the server decides the policy.
export const SHAREPOINT_ASSERTION_SIGNER_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$out = [ordered]@{ status = 'failed'; failure = 'invalid-request'; keyExportable = $null; certificate = $null; assertion = $null }
function ConvertTo-Base64Url([byte[]]$bytes) { [Convert]::ToBase64String($bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_') }
$key = $null
try {
    $job = [Console]::In.ReadToEnd() | ConvertFrom-Json
    if (-not ($job.thumbprint -is [string]) -or $job.thumbprint -cnotmatch '^[0-9A-F]{40}$' -or
        -not ($job.payload -is [string]) -or $job.payload -cnotmatch '^[A-Za-z0-9_-]{20,4096}$') { throw 'Invalid signing job.' }
    $out.failure = 'signing-failed'
    Import-Module Microsoft.PowerShell.Security -ErrorAction Stop
    $out.failure = 'certificate-not-found'
    $certificate = Get-Item -LiteralPath ('Cert:\CurrentUser\My\' + $job.thumbprint) -ErrorAction Stop
    if ($certificate -isnot [System.Security.Cryptography.X509Certificates.X509Certificate2]) { throw 'Not a certificate.' }
    $now = [DateTime]::Now
    $out.failure = 'certificate-not-yet-valid'
    if ($certificate.NotBefore -gt $now) { throw 'Not yet valid.' }
    $out.failure = 'certificate-expired'
    if ($certificate.NotAfter -le $now) { throw 'Expired.' }
    $out.failure = 'certificate-no-private-key'
    if (-not $certificate.HasPrivateKey) { throw 'No private key.' }
    $out.failure = 'certificate-key-unsupported'
    $key = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($certificate)
    if ($key -isnot [System.Security.Cryptography.RSACng]) { throw 'A CNG RSA key is required.' }
    $out.keyExportable = (([int]$key.Key.ExportPolicy) -band 3) -ne 0
    $out.failure = 'signing-failed'
    $thumbprint256 = ConvertTo-Base64Url ([System.Security.Cryptography.SHA256]::HashData($certificate.RawData))
    $header = '{"alg":"PS256","typ":"JWT","x5t#S256":"' + $thumbprint256 + '"}'
    $signingInput = (ConvertTo-Base64Url ([System.Text.Encoding]::UTF8.GetBytes($header))) + '.' + $job.payload
    $signature = $key.SignData([System.Text.Encoding]::ASCII.GetBytes($signingInput), [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pss)
    $out.assertion = $signingInput + '.' + (ConvertTo-Base64Url $signature)
    $out.certificate = [Convert]::ToBase64String($certificate.RawData)
    $out.status = 'signed'
    $out.failure = $null
} catch {
    $out.status = 'failed'
    $out.assertion = $null
} finally {
    if ($null -ne $key) { $key.Dispose() }
}
$out | ConvertTo-Json -Compress
`;

export function runAssertionSigner(job: { thumbprint: string; payload: string }): Promise<unknown> {
  return new Promise(resolve => {
    const powershell = teamsPowerShellPath();
    if (!powershell) return resolve({ signerError: "runtime-unavailable" });
    const env: NodeJS.ProcessEnv = { NODE_ENV: "development", POWERSHELL_TELEMETRY_OPTOUT: "1",
      POWERSHELL_UPDATECHECK: "Off" };
    for (const key of ["SystemRoot", "SystemDrive", "windir", "PATH", "PSModulePath", "USERPROFILE", "LOCALAPPDATA",
      "APPDATA", "TEMP", "TMP", "ProgramData", "ProgramFiles"]) env[key] = process.env[key];
    const child = execFile(powershell, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned",
      "-EncodedCommand", Buffer.from(SHAREPOINT_ASSERTION_SIGNER_SCRIPT, "utf16le").toString("base64")],
    { env, windowsHide: true, timeout: SIGNER_TIMEOUT_MS, maxBuffer: 64 * 1024 }, (error, stdout) => {
      const failure = error as (Error & { killed?: boolean }) | null;
      try {
        const parsed: unknown = JSON.parse(String(stdout).trim());
        if (!error) return resolve(parsed);
      } catch { /* reported below */ }
      resolve({ signerError: failure?.killed ? "timeout" : "exit" });
    });
    child.stdin?.on("error", () => {});
    child.stdin?.end(JSON.stringify(job), "utf8");
  });
}

const DAY_MS = 86_400_000;
const EXPIRY_WARNING_DAYS = 14;
let expiryLoggedDay = 0;

// The hosted signing key: SHAREPOINT_HOSTED_CERTIFICATE_KEY holds "<base64 DER certificate>.<base64 DER PKCS#8 key>" of a
// Test-only certificate. Read and checked for every use, never cached, logged or passed on, and only ever used in this
// process: no file and no PowerShell. The reasons are fixed names; the underlying errors are dropped.
function hostedSigningKey(nowMs: number): { certificate: X509Certificate; key: KeyObject; failure: null }
  | { failure: string } {
  if (!hostedCertificateEnabled()) return { failure: "hosted-certificate-not-enabled" };
  const setting = process.env.SHAREPOINT_HOSTED_CERTIFICATE_KEY?.trim();
  if (!setting) return { failure: "hosted-key-missing" };
  const parts = setting.length <= MAX_HOSTED_KEY ? setting.split(".") : [];
  const [raw, pkcs8] = parts.map(part => Buffer.from(part, "base64"));
  if (parts.length !== 2 || raw.toString("base64") !== parts[0] || pkcs8.toString("base64") !== parts[1]) {
    return { failure: "hosted-key-malformed" };
  }
  try {
    const certificate = new X509Certificate(raw);
    const key = createPrivateKey({ key: pkcs8, format: "der", type: "pkcs8" });
    if (!certificate.raw.equals(raw)) return { failure: "hosted-key-malformed" };
    const failure = certificateFailure(certificate, nowMs);
    if (failure) return { failure };
    return certificate.checkPrivateKey(key) ? { certificate, key, failure: null } : { failure: "hosted-key-mismatch" };
  } catch { return { failure: "hosted-key-malformed" }; }
}

// For the configuration checks: the certificate's own thumbprint, or why the hosted key cannot be used. Never the key.
// expiresInDays only near the end: the days left, rounded up, so that the owner replaces the certificate in time.
export function hostedSigningCertificate(nowMs = Date.now()):
  { thumbprint: string; failure: string | null; expiresInDays?: number } {
  const hosted = hostedSigningKey(nowMs);
  if (hosted.failure !== null && hostedCertificateEnabled()) {
    console.warn(`[sharepoint-hosted-certificate] ${JSON.stringify({ outcome: "refused", reason: hosted.failure })}`);
  }
  if (hosted.failure !== null) return { thumbprint: "", failure: hosted.failure };
  const days = Math.ceil((Date.parse(hosted.certificate.validTo) - nowMs) / DAY_MS);
  const expiring = days <= EXPIRY_WARNING_DAYS;
  const today = Math.floor(nowMs / DAY_MS);
  if (expiring && expiryLoggedDay !== today) {
    expiryLoggedDay = today;  // One line a day.
    console.warn(`[sharepoint-hosted-certificate] ${JSON.stringify({ outcome: "expires-soon", days })}`);
  }
  return { thumbprint: certificateThumbprint(hosted.certificate), failure: null, ...(expiring && { expiresInDays: days }) };
}

// Hosted: signs in this process, then passes the same gate as the local signer.
const signHostedAssertion: AssertionSigner = async (config, audience, nowSeconds) => {
  const nowMs = nowSeconds * 1000;
  const hosted = hostedSigningKey(nowMs);
  if (hosted.failure !== null) return { assertion: null, failure: hosted.failure };
  const { certificate, key } = hosted;
  const payload = clientAssertionPayload(config.clientId, audience, nowSeconds);
  const header = Buffer.from(JSON.stringify({ alg: "PS256", typ: "JWT",
    "x5t#S256": createHash("sha256").update(certificate.raw).digest("base64url") }), "utf8").toString("base64url");
  const signature = sign("sha256", Buffer.from(`${header}.${payload}`, "ascii"),
    { key, padding: constants.RSA_PKCS1_PSS_PADDING, saltLength: 32 }).toString("base64url");
  return acceptSignedAssertion({ status: "signed", keyExportable: true, certificate: certificate.raw.toString("base64"),
    assertion: `${header}.${payload}.${signature}` }, { thumbprint: config.thumbprint, payload, hostedCertificate: true }, nowMs);
};

const SIGNER_FAILURES = new Set(["invalid-request", "signing-failed", "certificate-not-found",
  "certificate-no-private-key", "certificate-key-unsupported", "certificate-not-yet-valid", "certificate-expired"]);

const certificateThumbprint = (certificate: X509Certificate) =>
  createHash("sha1").update(certificate.raw).digest("hex").toUpperCase();

// The certificate rules both signers share: currently valid, for at most 90 days in total, with an RSA key of 2048 bits.
function certificateFailure(certificate: X509Certificate, nowMs: number) {
  const validFrom = Date.parse(certificate.validFrom);
  const validTo = Date.parse(certificate.validTo);
  if (!(validFrom <= nowMs)) return "certificate-not-yet-valid";
  if (!(nowMs < validTo)) return "certificate-expired";
  if (validTo - validFrom > MAX_CERTIFICATE_VALIDITY_MS) return "certificate-validity-too-long";
  const key = certificate.publicKey;
  return key.asymmetricKeyType !== "rsa" || (key.asymmetricKeyDetails?.modulusLength ?? 0) < 2048
    ? "certificate-key-unsupported" : null;
}

// Microsoft's documented client assertion: header exactly { alg: PS256, typ: JWT, x5t#S256 }, the payload built here,
// an RSA-PSS SHA-256 signature that verifies with the certificate, and a short-lived (at most 90 days), currently
// valid certificate of at least 2048 bits whose non-exportable key matches the configured thumbprint. Only the hosted
// signer sets hostedCertificate, which drops the non-exportable rule and nothing else.
export function acceptSignedAssertion(output: unknown,
  expected: { thumbprint: string; payload: string; hostedCertificate?: boolean }, nowMs: number) {
  const fail = (failure: string) => ({ assertion: null, failure });
  const v = output && typeof output === "object" && !Array.isArray(output) ? output as Record<string, unknown> : null;
  if (!v) return fail("signer-failed");
  if (v.signerError !== undefined) {
    return fail(v.signerError === "timeout" ? "signer-timeout" : v.signerError === "runtime-unavailable"
      ? "signer-unavailable" : "signer-failed");
  }
  if (v.status !== "signed") return fail(typeof v.failure === "string" && SIGNER_FAILURES.has(v.failure) ? v.failure : "signer-failed");
  let certificate: X509Certificate;
  try {
    certificate = new X509Certificate(Buffer.from(typeof v.certificate === "string" ? v.certificate : "", "base64"));
  } catch { return fail("assertion-invalid"); }
  if (certificateThumbprint(certificate) !== expected.thumbprint) return fail("certificate-thumbprint-mismatch");
  const refused = certificateFailure(certificate, nowMs);
  if (refused) return fail(refused);
  const key = certificate.publicKey;
  if (v.keyExportable !== false && !expected.hostedCertificate) return fail("certificate-key-exportable");
  const parts = typeof v.assertion === "string" ? v.assertion.split(".") : [];
  if (parts.length !== 3 || parts[1] !== expected.payload || parts.some(part => !/^[A-Za-z0-9_-]+$/.test(part))) {
    return fail("assertion-invalid");
  }
  let header: Record<string, unknown> | null = null;
  try { header = JSON.parse(Buffer.from(parts[0], "base64url").toString("utf8")); } catch { /* checked below */ }
  if (!header || typeof header !== "object" || Object.keys(header).sort().join(",") !== "alg,typ,x5t#S256"
      || header.alg !== "PS256" || header.typ !== "JWT"
      || header["x5t#S256"] !== createHash("sha256").update(certificate.raw).digest("base64url")) {
    return fail("assertion-invalid");
  }
  const valid = verifySignature("sha256", Buffer.from(`${parts[0]}.${parts[1]}`, "ascii"),
    { key, padding: constants.RSA_PKCS1_PSS_PADDING, saltLength: 32 }, Buffer.from(parts[2], "base64url"));
  return valid ? { assertion: v.assertion as string, failure: null } : fail("assertion-invalid");
}

// Payload per Microsoft's certificate credentials: aud is the token endpoint, iss and sub the client ID, a unique
// jti, nbf and iat now, exp five minutes later.
export function clientAssertionPayload(clientId: string, audience: string, nowSeconds: number) {
  return Buffer.from(JSON.stringify({ aud: audience, iss: clientId, sub: clientId, jti: randomUUID(), nbf: nowSeconds,
    iat: nowSeconds, exp: nowSeconds + ASSERTION_LIFETIME_S }), "utf8").toString("base64url");
}

export const signClientAssertion: AssertionSigner = async (config, audience, nowSeconds) => {
  if (m365Runtime() === "hosted") return signHostedAssertion(config, audience, nowSeconds);
  const payload = clientAssertionPayload(config.clientId, audience, nowSeconds);
  const output = await runAssertionSigner({ thumbprint: config.thumbprint, payload });
  return acceptSignedAssertion(output, { thumbprint: config.thumbprint, payload }, nowSeconds * 1000);
};
