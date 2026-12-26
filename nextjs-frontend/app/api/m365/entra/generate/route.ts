import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { ALERT_POLICIES, alertPolicyCollectionEnabled, collectInitialDefenderConfiguration, collectPurviewConfiguration,
  defenderCollectionEnabled, exchangeCollectionEnabled,
  ExchangeCollectionError, isExchangeCollectionCategory, purviewCollectionEnabled, readExchangeConfiguration,
  requireApprovedPhase3hCategories, requireExchangeFamilyIdentity, deniedExchangeFamilyCategories, requireLocalExchange, type Refusals } from "../../exchange/mail-flow";
import { collectIntune, deniedIntuneCategories, INTUNE_CATEGORIES, IntuneCollectionError } from "../../intune/controlled-generate/collector";
import { verifyIntuneDelegation } from "../../intune/controlled-generate/delegation";
import { checkTeamsInteractiveConnection, collectTeams, collectTeamsInteractive, runTeamsWorker, TEAMS_CATEGORIES,
  TeamsCollectionError } from "../../teams/collector";
import { eligibleDnsDomains, lookupPublicDns, publicDnsLookupEnabled, publicDnsResolvers } from "../public-dns";
import { collectSharePoint, SHAREPOINT_CATEGORIES, SHAREPOINT_SOURCES, SharePointCollectionError } from "../../sharepoint/collector";
import { acquireSharePointTokenOnBehalfOf, beginOboRequest, endOboRequest, onlySharePointRefused,
  sharePointCollectionConfiguration, sharePointCollectionEnabled } from "../../sharepoint/obo-auth";
import { approvedTeamsInteractiveIdentity, authenticateTeamsDelegation, teamsAuthenticationConflict,
  teamsCollectionEnabled, teamsConnectionCheckOnly, teamsDedicatedClientId,
  teamsInteractiveSignInEnabled } from "../../teams/delegation";

const DEFENDER_CATEGORIES = new Set([
  "defender:anti-spam", "defender:connection-filter", "defender:outbound-anti-spam",
  "defender:anti-phishing", "defender:anti-malware", "defender:dkim",
  "defender:safe-attachments", "defender:safe-links", "defender:tenant-allow-block-list",
]);
const PURVIEW_CATEGORIES = new Set([
  "purview:sensitivity-labels", "purview:label-publishing-policies", "purview:dlp-policies", "purview:dlp-rules",
]);
const PURVIEW_SHARED_GROUP_IDS = ["general", "m4d", "demo", "mdv", "copilot-workshop", "data-ai", "other-tagged"];
const INTUNE_CATEGORY_SET = new Set<string>(INTUNE_CATEGORIES);
const TEAMS_CATEGORY_SET = new Set<string>(TEAMS_CATEGORIES);
const SHAREPOINT_CATEGORY_SET = new Set<string>(SHAREPOINT_CATEGORIES);
// Combined generation (Stage B, owner-approved 2026-12-16, D3). When two or more services are selected, a service
// that could not start within the overall collection time budget is forwarded as not available and the other services
// are still generated. A terminated worker has no verifiable final security outcome and stops the whole request,
// as do identity, tenant, operator, token, session, cleanup, limit or configuration failures and cancellations.
// With a verified connection, SharePoint & OneDrive is the exception: a failure of its own leaves out only itself (see
// omitSharePoint), while another tenant, operator or token owner and a cancellation still stop everything.
const COLLECTION_TIME_BUDGET_MS = 20 * 60 * 1000;
const SERVICE_PREFIX = /^(exchange|defender|purview|intune|teams|sharepoint):/;
const SELECTION_HEADERS = ["exchange", "intune", "teams", "sharepoint"];
// Any Microsoft 365 token field, quoted or not: an Entra-only request is forwarded unparsed and may carry none.
const TOKEN_FIELD = /\bname\s*=\s*"?(?:exchangeToken|intuneToken|teamsGraphToken|teamsToken|sharePointToken|stageCAuthorization)\b/i;

const MAX_BODY = 13 * 1024 * 1024;
const NO_CACHE = { "Cache-Control": "no-store" };

function error(status: number, detail: string) {
  return Response.json({ detail }, { status, headers: NO_CACHE });
}

// The Change Record author: the display name in the verified Document Generator session (set at sign-in from the
// identity provider's profile), never a value from the request. A missing or malformed name is left out, and the
// document then shows Not recorded.
function changeRecordAuthor(session: { name?: unknown }) {
  if (typeof session.name !== "string") return null;
  const name = session.name.normalize("NFC").replace(/\s+/g, " ").trim();
  return name && name.length <= 256 && !/[\u0000-\u001f\u007f-\u009f\ud800-\udfff]/u.test(name) ? name : null;
}

// Server-only, default-off, manually initiated Teams token check (2026-12-13). It runs the unchanged Teams token
// authentication and its sanitized [teams-auth] log line for a Teams-only request, then stops: no Teams PowerShell,
// no other collector and no forwarding. It never relaxes any check. See FINAL_CONFIG_M365_PLAN.md.
function teamsTokenCheckOnly() {
  return process.env.TEAMS_TOKEN_CHECK_ONLY === "1";
}

// Hosted site only: the page asks for a background job, because App Service ends long requests.
export async function POST(request: NextRequest) {
  if (request.headers.get("x-m365-background") !== "1") return generate(request);
  const { startGeneration } = await import("../jobs");
  return startGeneration(request, generate);
}

async function generate(request: NextRequest): Promise<Response> {
  const fetchSite = request.headers.get("sec-fetch-site");
  const origin = request.headers.get("origin");
  const appOrigin = new URL(process.env.NEXTAUTH_URL || request.url).origin;
  if (request.headers.has("authorization") || (fetchSite && fetchSite !== "same-origin")
      || (origin && origin !== appOrigin)) {
    return error(403, "Use the signed-in Document Generator to export configurations.");
  }
  const secret = process.env.NEXTAUTH_SECRET;
  const rendererSecret = process.env.ENTRA_RENDER_SECRET;
  if (!secret || !rendererSecret || rendererSecret.length < 32) {
    return error(503, "The Entra export service is not configured.");
  }
  const session = await getToken({ req: request, secret });
  if (!session?.sub) return error(401, "Sign in to Document Generator to export configurations.");
  const stageC = process.env.M365_STAGE_C === "1" ? await import("../stage-c") : null;
  if ((stageC && !stageC.stageCRequestAllowed(request)) || (!stageC && ["x-m365-graph-token",
    "x-m365-intune-configuration-token", "x-m365-intune-apps-token"].some(name => request.headers.has(name)))
      || request.headers.has("x-m365-verified-scope") || request.headers.has("x-m365-verified-binding")) {
    return error(403, "Unable to verify access.");
  }

  const exchangeRequested = request.headers.has("x-exchange-selected-operator")
    || request.headers.has("x-exchange-selected-tenant");
  const intuneRequested = request.headers.has("x-intune-selected-operator")
    || request.headers.has("x-intune-selected-tenant");
  const teamsRequested = request.headers.has("x-teams-selected-operator")
    || request.headers.has("x-teams-selected-tenant");
  const sharePointOmission = request.headers.get("x-m365-sharepoint-omission");
  const sharePointRequested = request.headers.has("x-sharepoint-selected-operator")
    || request.headers.has("x-sharepoint-selected-tenant");

  if (sharePointOmission !== null && (!stageC || sharePointOmission !== "1" || sharePointRequested)) {
    return error(400, "Submit a valid Microsoft 365 export request.");
  }

  const contentType = request.headers.get("content-type") ?? "";
  if (!contentType.startsWith("multipart/form-data;") || !request.body) {
    return error(400, "Submit an Entra configuration snapshot.");
  }
  if (Number(request.headers.get("content-length")) > MAX_BODY) {
    return error(413, "Select a smaller export scope.");
  }
  const reader = request.body.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0;
  let stage: "prepare" | "collection" | "forward" | "response" = "prepare";
  let collectionStep: "runtime" | "multipart" | "selection" | "exchange" | "defender" | "purview" | "intune" | "teams"
    | "sharepoint" | "entra" | "dns" = "runtime";
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > MAX_BODY) {
        await reader.cancel();
        return error(413, "Select a smaller export scope.");
      }
      chunks.push(value);
    }
  } catch {
    return error(400, "The Entra export request was interrupted.");
  } finally {
    reader.releaseLock();
  }

  let collectionSignal = request.signal;
  let connectionSignal: AbortSignal | undefined;
  try {
    const headers: Record<string, string> = {
      Authorization: "Bearer " + rendererSecret, "X-Entra-Owner": encodeURIComponent(session.sub),
    };
    const author = changeRecordAuthor(session);
    if (author) headers["X-Entra-Author"] = encodeURIComponent(author);
    const raw = Buffer.concat(chunks, size);
    let body: BodyInit = raw;

    const identity = stageC ? await stageC.verifyStageCBinding(request, session) : null;
    if (identity && identity.status !== "verified") {
      return error(identity.status === "reconnect" ? 401 : 403,
        identity.status === "reconnect" ? "Reconnect your Client Tenant Connection." : "Unable to verify access.");
    }
    const binding = identity?.status === "verified" ? identity.binding : null;
    const operator = identity?.status === "verified" ? identity.operator : undefined;
    if (identity?.status === "verified") {
      connectionSignal = identity.signal;
      collectionSignal = AbortSignal.any([request.signal, connectionSignal]);
    }
    if (!binding && ((!sharePointRequested && raw.includes('name="sharePointToken"'))
        || (!(exchangeRequested || intuneRequested || teamsRequested || sharePointRequested)
          && TOKEN_FIELD.test(raw.toString("latin1"))))) {
      return error(400, "Submit a valid Microsoft 365 export request.");
    }
    if (binding || exchangeRequested || intuneRequested || teamsRequested || sharePointRequested) {
      stage = "collection";
      if (exchangeRequested) requireLocalExchange(request);
      collectionStep = "multipart";
      const form = await new Response(body, { headers: { "Content-Type": contentType } }).formData().catch(() => null);
      const selected = form?.get("selected");
      const snapshot = form?.get("snapshot");
      const token = form?.get("exchangeToken");
      const intuneToken = form?.get("intuneToken");
      const teamsGraphToken = form?.get("teamsGraphToken");
      const teamsToken = form?.get("teamsToken");
      // The Client Tenant Connection's API token for the dedicated SharePoint registration (SharePointConfiguration.Collect),
      // never a SharePoint token: it is exchanged on behalf of the operator below and then removed from the form.
      const sharePointToken = form?.get("sharePointToken");
      // Server-only Teams mode (default: the unchanged delegated token path). Interactive sign-in accepts no Teams token.
      const teamsInteractive = teamsInteractiveSignInEnabled();
      if (!form || typeof selected !== "string" || (binding ? form.has("snapshot") : typeof snapshot !== "string")
          || (exchangeRequested && typeof token !== "string") || (intuneRequested && typeof intuneToken !== "string")
          || (teamsRequested && !teamsInteractive && (typeof teamsGraphToken !== "string" || typeof teamsToken !== "string"))
          || (teamsInteractive && (form.has("teamsGraphToken") || form.has("teamsToken")))
          || (sharePointRequested !== form.has("sharePointToken"))
          || (sharePointRequested && (typeof sharePointToken !== "string" || !sharePointToken))
          || [...form.keys()].some(key => !["selected", "snapshot", "exchangeToken", "intuneToken", "teamsGraphToken",
            "teamsToken", "sharePointToken", "projectTitle", "clientName", "logo"].includes(key))
          || [...form.keys()].some(key => form.getAll(key).length !== 1)) {
        return error(400, "Submit a valid Microsoft 365 export request.");
      }
      // The dedicated Teams client and the interactive fallback are exclusive; neither falls back to the other.
      if (teamsRequested && teamsAuthenticationConflict()) {
        return error(503, "Microsoft Teams sign-in is misconfigured: enable either the dedicated Teams app registration or "
          + "interactive sign-in, not both.");
      }
      collectionStep = "selection";
      let categories: unknown;
      let tenant: unknown;
      let captured: unknown;
      try {
        categories = JSON.parse(selected);
        if (binding) {
          tenant = binding.tenant;
          captured = new Date().toISOString();
        } else {
          const parsed = JSON.parse(snapshot as string);
          tenant = parsed?.tenant;
          captured = parsed?.captured;
        }
      } catch {
        return error(400, "Submit a valid Microsoft 365 configuration selection.");
      }
      if (!Array.isArray(categories) || typeof tenant !== "string" || typeof captured !== "string"
          || categories.some(key => typeof key !== "string"
            || (key.startsWith("teams:") && (!TEAMS_CATEGORY_SET.has(key) || !teamsCollectionEnabled()))
            // SharePoint only through the server-only collection switch (2026-12-16); otherwise rejected before any read.
            || (key.startsWith("sharepoint:") && (!SHAREPOINT_CATEGORY_SET.has(key) || !sharePointCollectionEnabled()))
            || (key.startsWith("intune:") && !INTUNE_CATEGORY_SET.has(key))
            || (key.startsWith("exchange:") && !isExchangeCollectionCategory(key))
            || (key.startsWith("defender:") && !DEFENDER_CATEGORIES.has(key))
            || (key.startsWith("purview:") && !PURVIEW_CATEGORIES.has(key)))) {
        return error(400, "Select supported Microsoft 365 categories in the connected tenant.");
      }
      let categoryList = categories as string[];
      const entraGraph = binding ? await import("@/lib/entra-graph-collection") : null;
      const groupPrefix = "purview-group:shared:";
      if (categoryList.some(key => key.startsWith("purview-group:") && !key.startsWith(groupPrefix))) {
        return error(400, "Select valid Microsoft Purview report groups.");
      }
      const groupIds = categoryList.filter(key => key.startsWith(groupPrefix)).map(key => key.slice(groupPrefix.length));
      categoryList = categoryList.filter(key => !key.startsWith("purview-group:"));
      if (groupIds.length && (!categoryList.includes("purview:sensitivity-labels")
          || groupIds.length >= PURVIEW_SHARED_GROUP_IDS.length
          || new Set(groupIds).size !== groupIds.length
          || groupIds.some(id => !PURVIEW_SHARED_GROUP_IDS.includes(id)))) {
        return error(400, "Select valid Microsoft Purview report groups.");
      }
      form.set("selected", JSON.stringify(categoryList));
      const entraCategories = entraGraph ? categoryList.filter(category => Object.hasOwn(entraGraph.SECTIONS, category)) : [];
      const exchangeCategories = categoryList.filter(isExchangeCollectionCategory);
      const defenderCategories = categoryList.filter((key): key is string => DEFENDER_CATEGORIES.has(key));
      const purviewCategories = categoryList.filter((key): key is string => PURVIEW_CATEGORIES.has(key));
      const intuneCategories = categoryList.filter((key): key is string => INTUNE_CATEGORY_SET.has(key));
      const teamsCategories = categoryList.filter((key): key is string => TEAMS_CATEGORY_SET.has(key));
      const sharePointCategories = categoryList.filter((key): key is string => SHAREPOINT_CATEGORY_SET.has(key));
      if (binding && (entraCategories.length + exchangeCategories.length + defenderCategories.length
          + purviewCategories.length + intuneCategories.length + teamsCategories.length + sharePointCategories.length !== categoryList.length
          || (Boolean(exchangeCategories.length || defenderCategories.length || purviewCategories.length) !== exchangeRequested)
          || exchangeRequested !== form.has("exchangeToken") || intuneRequested !== form.has("intuneToken")
          || (teamsRequested && !teamsInteractive) !== form.has("teamsGraphToken")
          || (teamsRequested && !teamsInteractive) !== form.has("teamsToken"))) {
        return error(400, "Select supported Microsoft 365 categories and use the connected account.");
      }
      if (sharePointOmission && (!binding || !sharePointCategories.length || sharePointCategories.length === categoryList.length)) {
        return error(400, "SharePoint & OneDrive can be omitted only from a combined export.");
      }
      if (Boolean(sharePointCategories.length) !== (sharePointRequested || Boolean(sharePointOmission))) {
        return error(400, "The SharePoint & OneDrive selection and authorization must be submitted together.");
      }
      if (Boolean(intuneCategories.length) !== intuneRequested) {
        return error(400, "The Intune selection and delegated token must be submitted together.");
      }
      if (Boolean(teamsCategories.length) !== teamsRequested) {
        return error(400, "The Microsoft Teams selection and delegated tokens must be submitted together.");
      }
      // One Client Tenant Connection for every selected service: the snapshot's tenant and a single operator, checked
      // before any service is authenticated or read. Each service still verifies its own token against them below.
      const selectedTenants = SELECTION_HEADERS.map(service => request.headers.get(`x-${service}-selected-tenant`));
      const selectedOperators = new Set(SELECTION_HEADERS.map(service => request.headers.get(`x-${service}-selected-operator`))
        .filter((value): value is string => value !== null).map(value => value.toLowerCase()));
      if (selectedTenants.some(value => value !== null && value.toLowerCase() !== tenant.toLowerCase())
          || selectedOperators.size > 1
          || (binding && [...selectedOperators].some(operator => operator !== binding.operator))) {
        return error(403, "The selected Microsoft 365 services must use the same Client Tenant Connection account and tenant.");
      }
      if (intuneCategories.length && (!intuneRequested || typeof intuneToken !== "string"
          || !verifyIntuneDelegation(intuneToken, tenant,
            request.headers.get("x-intune-selected-tenant"), request.headers.get("x-intune-selected-operator"), operator))) {
        return error(403, "The delegated Intune account, tenant or scopes could not be verified.");
      }
      if (binding && intuneCategories.length) {
        const verified = await stageC!.verifyStageCBinding(request, session, intuneToken as string);
        if (verified.status !== "verified" || verified.signal !== connectionSignal) {
          return error(verified.status === "unverified" ? 403 : 401, "The delegated Intune account could not be verified.");
        }
      }
      // DLP rules supply policy details; retain their internal category ID and
      // independent source result for saved tasks and the internal collection record.
      // They are never collected without their DLP Policies.
      if (purviewCategories.includes("purview:dlp-rules") && !purviewCategories.includes("purview:dlp-policies")) {
        return error(400, "Select DLP Policies to include their DLP Rules.");
      }
      if (purviewCategories.includes("purview:dlp-policies") && !purviewCategories.includes("purview:dlp-rules")) {
        purviewCategories.push("purview:dlp-rules");
        form.set("selected", JSON.stringify([...categoryList, "purview:dlp-rules"]));
      }
      // Server-only switches, checked before any service is authenticated or read. A browser-visible
      // NEXT_PUBLIC_ switch only shows the selector and never authorizes collection.
      if (exchangeCategories.length && !exchangeCollectionEnabled()) {
        return error(503, "Exchange Online collection is not enabled on this server.");
      }
      if (exchangeCategories.includes(ALERT_POLICIES) && !alertPolicyCollectionEnabled()) {
        return error(503, "Alert Policies collection is not enabled on this server.");
      }
      if (defenderCategories.length && !defenderCollectionEnabled()) {
        return error(503, "Microsoft Defender collection is not enabled on this server.");
      }
      if (purviewCategories.length && !purviewCollectionEnabled()) {
        return error(503, "Microsoft Purview collection awaits the approved local generation test.");
      }
      if ((!exchangeCategories.length && !defenderCategories.length && !purviewCategories.length && !intuneCategories.length
          && !teamsCategories.length && !sharePointCategories.length && !entraCategories.length)
          || new Set(categoryList).size !== categoryList.length) {
        return error(400, "Select distinct supported Microsoft 365 categories in the connected tenant.");
      }
      requireApprovedPhase3hCategories(defenderCategories);
      if (teamsTokenCheckOnly() && (!teamsCategories.length || teamsCategories.length !== categoryList.length)) {
        return error(400, "The Microsoft Teams token check accepts a Microsoft Teams-only selection.");
      }
      if (teamsConnectionCheckOnly() && (!teamsInteractive || !teamsCategories.length
          || teamsCategories.length !== categoryList.length)) {
        return error(400, "The Microsoft Teams connection check accepts a Microsoft Teams-only selection with interactive sign-in enabled.");
      }
      // Exchange Online, Defender and Purview share one delegated Exchange token: bound before any service is read.
      if (exchangeCategories.length || defenderCategories.length || purviewCategories.length) {
        requireExchangeFamilyIdentity(request, token as string, tenant, { exchange: exchangeCategories.length > 0,
          defender: defenderCategories.length > 0, purview: purviewCategories.length > 0 }, operator);
      }
      // Combined exports only (see COLLECTION_TIME_BUDGET_MS): services recorded as not available.
      const combined = new Set(categoryList.map(key => SERVICE_PREFIX.exec(key)?.[1] ?? "entra")).size > 1;
      const failures: { service: string; reason: "time_limit" | "authorization_unavailable" | "access_denied";
        categories: string[] }[] = [];
      // Leaves out SharePoint & OneDrive alone and lets the other services continue. False: the caller refuses the request.
      const omitSharePoint = (step: string, reason: "time_limit" | "authorization_unavailable" = "authorization_unavailable") => {
        if (!binding || !combined) return false;
        collectionSignal.throwIfAborted();
        console.warn(`[sharepoint-access] stage=${step} outcome=unavailable`);
        failures.push({ service: "sharepoint", reason, categories: sharePointCategories });
        return true;
      };
      // SharePoint & OneDrive: the approved server configuration, tenant and operator, also before any service is read;
      // the On-Behalf-Of exchange below then validates the token itself.
      let sharePointConfig: Awaited<ReturnType<typeof sharePointCollectionConfiguration>>["config"] = null;
      if (sharePointRequested) {
        const { checks, config } = await sharePointCollectionConfiguration(operator,
          request.headers.get("x-m365-graph-token"), collectionSignal);
        if (!config) {
          console.warn(`[sharepoint-obo-auth] ${JSON.stringify({ outcome: "rejected", stage: "server-config",
            purpose: "collection", checks })}`);
        }
        const identityHolds = checks.approvedIdentityConfigured && checks.verifiedConnectionMatches !== false;
        if (!config && !(identityHolds && omitSharePoint("server-config"))) {
          if (Object.entries(checks).every(([name, passed]) => passed === (name !== "approvedAdminHostConfigured"))) {
            return error(503, "The SharePoint admin address of this client tenant could not be determined. Nothing was read. "
              + "Try again. If the message stays, the tenant probably has several onmicrosoft.com domains, for example after a "
              + "rename: ask the administrator of this site to add its address to SHAREPOINT_ADMIN_HOSTS.");
          }
          return error(503, "SharePoint & OneDrive collection is not configured on this server.");
        }
        if (config && tenant.toLowerCase() !== config.tenant) {
          return error(403, "The selected tenant is not approved for SharePoint & OneDrive collection.");
        }
        if (config && request.headers.get("x-sharepoint-selected-operator")?.toLowerCase() !== config.operator) {
          return error(403, "The selected account is not approved for SharePoint & OneDrive collection.");
        }
        sharePointConfig = config;
      }
      // Every selection is validated above; bind the Teams identity before any service is read. Interactive mode: the
      // approved server-side identity, matched to the selected Client Tenant Connection. Token mode: unchanged.
      const teamsOperator = teamsTokenCheckOnly() || teamsConnectionCheckOnly() ? undefined : operator;
      const teamsIdentity = !teamsCategories.length ? null : teamsInteractive
        ? approvedTeamsInteractiveIdentity(tenant, request.headers.get("x-teams-selected-tenant"),
          request.headers.get("x-teams-selected-operator"), undefined, teamsOperator)
        : await authenticateTeamsDelegation(teamsGraphToken, teamsToken, tenant,
          request.headers.get("x-teams-selected-tenant"), request.headers.get("x-teams-selected-operator"),
          undefined, undefined, teamsOperator);
      if (teamsCategories.length && (!teamsIdentity || (binding &&
        (teamsIdentity.tenant.toLowerCase() !== binding.tenant || teamsIdentity.operator.toLowerCase() !== binding.operator)))) {
        return error(403, teamsInteractive
          ? "The selected Microsoft Teams account or tenant does not match the approved identity."
          : "The delegated Microsoft Teams account, tenant or tokens could not be verified.");
      }
      if (teamsTokenCheckOnly()) {
        return error(409, "Microsoft Teams token check completed. No configuration was collected.");
      }
      if (teamsIdentity && intuneCategories.length
          && teamsIdentity.operator !== request.headers.get("x-intune-selected-operator")?.toLowerCase()) {
        return error(403, "The delegated Microsoft Teams and Intune accounts must be the same operator.");
      }
      form.delete("exchangeToken");
      form.delete("intuneToken");
      form.delete("teamsGraphToken");
      form.delete("teamsToken");
      form.delete("sharePointToken");
      if (sharePointOmission) {
        // The browser can decline a selected service. It cannot assert a denial, provide a result or authorize a read.
        console.warn("[m365-sharepoint-token] stage=client-omission-received");
        failures.push({ service: "sharepoint", reason: "authorization_unavailable", categories: sharePointCategories });
      }
      // Connections Microsoft refuses during this request (end state confirmed) are reused for the rest of it, never stored.
      const refusals: Refusals = {};
      // What Microsoft itself refused in this request is remembered for this verified connection only, so the selector can
      // grey it when the user returns. It is presentation: every request is still authorized by Microsoft, and a category
      // that is read successfully (or fails for any reason other than Microsoft's refusal) is not remembered as denied.
      // The hint is computed only for a verified connection and can never fail or change a collection.
      const remember = (outcome: () => { checked: readonly string[]; denied: readonly string[] }) => {
        if (!binding || !connectionSignal) return;
        try {
          const { checked, denied } = outcome();
          stageC!.recordAccessDenials(session, connectionSignal, checked, denied);
        } catch { console.warn("[stage-c] access hint skipped"); }
      };
      const started = Date.now();
      const outOfTime = (service: string, categories: string[]) => {
        if (!combined || Date.now() - started < COLLECTION_TIME_BUDGET_MS) return false;
        failures.push({ service, reason: "time_limit", categories });
        return true;
      };
      if (entraGraph && binding) {
        connectionSignal?.throwIfAborted();
        collectionStep = "entra";
        let rows;
        try {
          const reader = entraGraph.entraGraphReader(request.headers.get(stageC!.STAGE_C_TOKEN_HEADER)!,
            AbortSignal.any([collectionSignal, AbortSignal.timeout(COLLECTION_TIME_BUDGET_MS)]));
          rows = await entraGraph.collectEntraSnapshot(reader, binding.tenant, captured, entraCategories);
        } catch (cause) {
          if (cause instanceof entraGraph.EntraTokenRejected) return error(401, "Reconnect your Client Tenant Connection.");
          throw cause;
        }
        remember(() => entraGraph.deniedEntraCategories(rows, entraCategories));
        form.set("snapshot", JSON.stringify({ tenant: binding.tenant, captured, rows }));
        headers[stageC!.STAGE_C_BINDING_HEADER] = JSON.stringify(binding);
      }
      // SharePoint & OneDrive: the validated On-Behalf-Of path, then the fixed read-only worker.
      // The privileged token stays on this server: released once to the worker's stdin, never logged or forwarded.
      if (sharePointConfig && (!binding || !outOfTime("sharepoint", sharePointCategories))) {
        connectionSignal?.throwIfAborted();
        collectionStep = "sharepoint";
        const config = sharePointConfig;
        // One request at a time for a tenant; a concurrent request is refused, never queued or retried. In a combined export
        // a colleague's running collection costs only this service, not the whole document.
        if (!beginOboRequest(config.tenant)) {
          if (!omitSharePoint("busy")) {
            return error(429, "A SharePoint & OneDrive collection is already running. Wait, then try again.");
          }
        } else try {
          const result = await acquireSharePointTokenOnBehalfOf(sharePointToken, config,
            { tenant: request.headers.get("x-sharepoint-selected-tenant"),
              operator: request.headers.get("x-sharepoint-selected-operator") }, { release: true });
          console.warn(`[sharepoint-obo-auth] ${JSON.stringify({ ...result.auth, purpose: "collection" })}`);
          if (result.auth.outcome !== "verified" || !result.useToken) {
            throw new SharePointCollectionError(403, result.auth.nextStep === "reconnect-client-tenant-connection"
              ? "SharePoint authorization on behalf of the operator was refused. Reconnect the Client Tenant Connection, "
                + "then generate again. Nothing was read."
              : "SharePoint authorization on behalf of the operator was refused. Nothing was read.",
            !onlySharePointRefused(result.auth));
          }
          connectionSignal?.throwIfAborted();
          const reads = await collectSharePoint(result.useToken, sharePointCategories, captured as string, undefined,
            collectionSignal, undefined, Boolean(binding));
          if (binding && connectionSignal) {
            const deniedCommands = new Set(reads.deniedCommands);
            const checked = SHAREPOINT_CATEGORIES.filter(category => sharePointCategories.includes(category));
            stageC!.recordAccessDenials(session, connectionSignal, checked,
              checked.filter(category => SHAREPOINT_SOURCES[category].every(command => deniedCommands.has(command))));
          }
          form.set("sharePointReads", JSON.stringify({ verifiedTenantId: config.tenant,
            verifiedOperatorId: config.operator, capturedAt: reads.capturedAt, authentication: "on-behalf-of",
            responses: reads.responses }));
          headers["X-M365-Verified-SharePoint"] = "1";
        } catch (cause) {
          if (!(cause instanceof SharePointCollectionError) || cause.stopsAll
              || !omitSharePoint("collection", cause.status === 504 ? "time_limit" : undefined)) throw cause;
        } finally {
          endOboRequest(config.tenant);
        }
      }
      // Teams after SharePoint: every selected identity was bound to one tenant and operator before any read, and the
      // Teams service also validates its token during collection. A rejected Teams token fails closed: the SharePoint
      // reads above are discarded and nothing is forwarded.
      if (teamsIdentity && !outOfTime("teams", teamsCategories)) {
        connectionSignal?.throwIfAborted();
        collectionStep = "teams";
        if (teamsInteractive && teamsConnectionCheckOnly()) {
          // Teams-only (checked above): sign-in, account and tenant verification, then stop. Nothing is read or forwarded.
          await checkTeamsInteractiveConnection(teamsIdentity, teamsCategories, undefined, collectionSignal);
          return error(409, "Microsoft Teams connection check completed: the signed-in account and tenant were verified. "
            + "No configuration was collected.");
        }
        let reads: Awaited<ReturnType<typeof collectTeams>> | null = null;
        try {
          reads = teamsInteractive
            ? await collectTeamsInteractive(teamsIdentity, teamsCategories, captured, runTeamsWorker, collectionSignal, undefined, Boolean(binding))
            : await collectTeams(teamsGraphToken as string, teamsToken as string, teamsIdentity, teamsCategories,
              captured, runTeamsWorker, collectionSignal, undefined, Boolean(binding));
        } catch (cause) {
          // Stage C only: the Teams service refused its tenant check for this verified account, nothing was read and the
          // session was closed. Teams is excluded as a confirmed denial; every other Teams failure still fails closed.
          if (!(binding && connectionSignal && cause instanceof TeamsCollectionError && cause.denied)) throw cause;
          console.warn("[teams-access] stage=service-check outcome=denied");
          stageC!.recordAccessDenials(session, connectionSignal, TEAMS_CATEGORIES, TEAMS_CATEGORIES);
          failures.push({ service: "teams", reason: "access_denied", categories: teamsCategories });
        }
        if (reads) {
          // The marker selects the internal provenance wording: native interactive sign-in, or tokens from the dedicated
          // Teams app registration (authenticateTeamsDelegation accepted them only from TEAMS_CLIENT_ID). The
          // main-client token path sends none.
          const authentication = teamsInteractive ? "interactive" : teamsDedicatedClientId() ? "dedicated" : null;
          form.set("teamsReads", JSON.stringify({ verifiedTenantId: teamsIdentity.tenant,
            verifiedOperatorId: teamsIdentity.operator, capturedAt: reads.capturedAt, responses: reads.responses,
            ...(authentication ? { authentication } : {}) }));
          headers["X-M365-Verified-Teams"] = "1";
        }
      }
      if (exchangeCategories.length && !outOfTime("exchange", exchangeCategories)) {
        connectionSignal?.throwIfAborted();
        collectionStep = "exchange";
        const reads = await readExchangeConfiguration(request, token as string, tenant, exchangeCategories, operator, collectionSignal, refusals);
        remember(() => deniedExchangeFamilyCategories("exchange", reads, exchangeCategories));
        form.set("exchangeReads", JSON.stringify(reads));
        headers["X-M365-Verified-Exchange"] = "1";
      }
      if (defenderCategories.length && !outOfTime("defender", defenderCategories)) {
        connectionSignal?.throwIfAborted();
        collectionStep = "defender";
        const reads = await collectInitialDefenderConfiguration(request, token as string, tenant, defenderCategories, operator, collectionSignal, refusals);
        remember(() => deniedExchangeFamilyCategories("defender", reads, defenderCategories));
        form.set("defenderReads", JSON.stringify(reads));
        headers["X-M365-Verified-Defender"] = "1";
      }
      if (purviewCategories.length && !outOfTime("purview", purviewCategories)) {
        connectionSignal?.throwIfAborted();
        collectionStep = "purview";
        const reads = await collectPurviewConfiguration(request, token as string, tenant, purviewCategories, operator, collectionSignal, refusals);
        remember(() => deniedExchangeFamilyCategories("purview", reads, purviewCategories));
        form.set("purviewReads", JSON.stringify(groupIds.length ? { ...reads, reportGroups: groupIds } : reads));
        headers["X-M365-Verified-Purview"] = "1";
      }
      if (intuneCategories.length && !outOfTime("intune", intuneCategories)) {
        connectionSignal?.throwIfAborted();
        collectionStep = "intune";
        let reads: Awaited<ReturnType<typeof collectIntune>> | null = null;
        try {
          reads = await collectIntune(intuneToken as string, intuneCategories, captured, binding ? collectionSignal : undefined);
        } catch (cause) {
          if (!(cause instanceof IntuneCollectionError)) throw cause;
          if (cause.reason === "pagination") return error(502, "Microsoft Intune returned an unapproved continuation link. No report was created.");
          // Intune answered HTTP 401 to the delegated token. Without a verified connection that stays a closed failure.
          if (!binding || !connectionSignal) {
            return error(502, "Microsoft Intune rejected the delegated token. No report was created.");
          }
          // Stage C: the same token is verified again against the connection. If it no longer verifies (expired, revoked,
          // another account) the whole request stops. If it still verifies, only the Intune service refused it: nothing
          // from Intune is forwarded, it is excluded as unavailable, and the other services continue.
          const again = await stageC!.verifyStageCBinding(request, session, intuneToken as string);
          if (again.status !== "verified") return error(401, "Reconnect your Client Tenant Connection.");
          console.warn("[intune-access] stage=service-check outcome=unavailable");
          failures.push({ service: "intune", reason: "authorization_unavailable", categories: intuneCategories });
        }
        if (reads) {
          remember(() => deniedIntuneCategories(reads.responses, intuneCategories));
          form.set("intuneReads", JSON.stringify({ verifiedTenantId: tenant,
            verifiedOperatorId: binding?.operator ?? request.headers.get("x-intune-selected-operator"),
            capturedAt: reads.capturedAt, responses: reads.responses }));
          headers["X-M365-Verified-Intune"] = "1";
        }
      }
      if (failures.length) {
        const failed = new Set(failures.flatMap(item => item.categories));
        const remaining = (JSON.parse(form.get("selected") as string) as string[]).filter(key => !failed.has(key));
        // Nothing was collected: no document is created.
        if (!remaining.length) {
          return failures.every(item => item.reason === "time_limit")
            ? error(504, "The selected Microsoft 365 services could not be collected within the time limit. "
              + "Nothing was generated.")
            : error(403, "The selected Microsoft 365 configuration is not available for this connection. Nothing was generated.");
        }
        // The renderer shows each failed service as not available and marks the document as partially completed.
        form.set("selected", JSON.stringify(remaining));
        form.set("serviceFailures", JSON.stringify(failures));
        headers["X-M365-Service-Failures"] = "1";
      }
      body = form;
    } else {
      headers["Content-Type"] = contentType;
    }
    // Public DNS observations for the Domain section: server-only switch, off by default, after every other check.
    if (publicDnsLookupEnabled()) {
      stage = "collection";
      collectionStep = "dns";
      // Only the approved public resolvers are queried; a misconfigured setting never falls back to the host's DNS.
      const servers = publicDnsResolvers();
      if (!servers) return error(503, "The public DNS resolver setting is not valid.");
      const form = body instanceof FormData ? body
        : await new Response(body, { headers: { "Content-Type": contentType } }).formData().catch(() => null);
      const selected = form?.get("selected");
      const snapshot = form?.get("snapshot");
      let domains: string[] | null;
      try {
        if (!form || form.has("dnsReads") || typeof selected !== "string" || typeof snapshot !== "string") throw new SyntaxError();
        domains = eligibleDnsDomains(JSON.parse(selected), JSON.parse(snapshot));
      } catch {
        return error(400, "Submit a valid Microsoft 365 export request.");
      }
      if (domains) {
        form.set("dnsReads", JSON.stringify(await lookupPublicDns(domains, servers)));
        headers["X-M365-Public-DNS"] = "1";
        delete headers["Content-Type"];
        body = form;
      }
    }
    const api = process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000";
    connectionSignal?.throwIfAborted();
    stage = "forward";
    const response = await fetch(api + "/api/m365/entra/generate", {
      method: "POST",
      headers, body,
      cache: "no-store",
      redirect: "error",
      signal: AbortSignal.any([collectionSignal, AbortSignal.timeout(90000)]),
    });
    stage = "response";
    if (!response.ok) {
      const body = await response.json().catch(() => null);
      if ([400, 403, 413, 422, 503].includes(response.status)) {
        return error(response.status, typeof body?.detail === "string" ? body.detail : "Invalid Entra export.");
      }
      return error(502, "The Entra renderer could not generate the document.");
    }
    const task = await response.json();
    if (response.status !== 202 || typeof task?.task_id !== "string" || !/^entra-[a-f0-9]{32}$/.test(task.task_id)) {
      return error(502, "The Entra renderer did not return a valid task.");
    }
    return Response.json({ task_id: task.task_id },
      { status: 202, headers: NO_CACHE });
  } catch (cause) {
    if (connectionSignal?.aborted) return error(401, "Reconnect your Client Tenant Connection.");
    if (cause instanceof ExchangeCollectionError || cause instanceof TeamsCollectionError
        || cause instanceof SharePointCollectionError) return error(cause.status, cause.message);
    if (stage === "collection" && cause instanceof Error && cause.name === "EntraLimitError") return error(413, cause.message);
    if (stage === "collection") {
      // Sanitized: the step, the error type and code, and the first .NET/JS function name; never the message or any data.
      const failure = cause as { name?: unknown; code?: unknown; stack?: unknown } | null;
      const frame = typeof failure?.stack === "string" ? /^\s*at (?:async )?([A-Za-z_$][\w$.<>]{0,80}) /m.exec(failure.stack.split("\n").slice(1).join("\n"))?.[1] : null;
      console.warn("[m365-collection] " + JSON.stringify({ step: collectionStep,
        error: typeof failure?.name === "string" && /^[A-Za-z]{1,40}$/.test(failure.name) ? failure.name : null,
        code: typeof failure?.code === "string" && /^[A-Z0-9_]{2,40}$/.test(failure.code) ? failure.code : null,
        origin: frame ?? null }));
    }
    if (stage === "forward") {
      if (cause instanceof Error && cause.name === "TimeoutError") {
        return error(504, "The Entra renderer did not respond before the request timeout.");
      }
      if (request.signal.aborted) return error(502, "The M365 export request was interrupted.");
      return error(502, "The Entra renderer connection failed while forwarding the request.");
    }
    const errorClass = cause && typeof cause === "object" && "constructor" in cause
      ? (cause.constructor as { name?: unknown }).name : undefined;
    const safeClass = errorClass === "ExchangeCollectionError" ? "collector-error" :
      errorClass === "ReferenceError" ? "reference-error" :
      errorClass === "Error" ? "error" :
      errorClass === "DOMException" ? "abort-error" : "other";
    return error(502, stage === "collection"
      ? process.env.NODE_ENV === "development" && process.platform === "win32"
        ? `The M365 collection stopped at ${collectionStep} (${cause instanceof TypeError ? "type" :
            cause instanceof RangeError ? "range" : cause instanceof SyntaxError ? "syntax" : safeClass}).`
        : "The M365 collection could not be prepared for rendering."
      : stage === "response" ? "The Entra renderer returned an invalid response."
      : "The M365 export request could not be prepared.");
  }
}
