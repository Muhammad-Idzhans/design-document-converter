import { getToken } from "next-auth/jwt";
import type { NextRequest } from "next/server";
import type { JWT } from "next-auth/jwt";
import { m365Runtime } from "../../runtime";
import { intuneCollectionEnabled } from "../../intune/controlled-generate/delegation";
import { probeStageCCategories, probeStageCIntune, recordAccessDenials, recordedDenialStatuses, sharedAccessCheck,
  stageCRequestAllowed, stageCSessionIssue, verifyStageCBinding } from "../stage-c";

type Verified = Extract<Awaited<ReturnType<typeof verifyStageCBinding>>, { status: "verified" }>;

// Connection-time Teams check (token mode only; interactive sign-in would open a window): the existing Teams token
// verification, then a connect-only worker run that asks the Teams service to confirm the tenant and disconnects. No
// configuration command runs. Only the service's refusal is a denial; any other outcome leaves Teams unknown.
async function teamsAccess(request: Request, session: JWT, access: Verified) {
  const delegation = await import("../../teams/delegation");
  if (!delegation.teamsCollectionEnabled() || delegation.teamsInteractiveSignInEnabled()) return {};
  const graphToken = request.headers.get("x-m365-teams-graph-token");
  const teamsToken = request.headers.get("x-m365-teams-token");
  if (!graphToken || !teamsToken) return {};
  return sharedAccessCheck(session, access.signal, "teams", async () => {
    const collector = await import("../../teams/collector");
    const { tenant, operator } = access.binding;
    const identity = await delegation.authenticateTeamsDelegation(graphToken, teamsToken, tenant, tenant, operator,
      undefined, undefined, access.operator);
    if (!identity || identity.tenant.toLowerCase() !== tenant || identity.operator.toLowerCase() !== operator) {
      throw new Error("Teams tokens were not verified.");
    }
    const verdict = await collector.checkTeamsAccess(graphToken, teamsToken, identity, collector.runTeamsWorker,
      AbortSignal.any([request.signal, access.signal]));
    console.warn(`[teams-access] stage=connection-check outcome=${verdict}`);
    const categories = collector.TEAMS_CATEGORIES;
    recordAccessDenials(session, access.signal, categories, verdict === "denied" ? categories : []);
    return verdict === "denied" ? Object.fromEntries(categories.map(category => [category, "denied"])) : {};
  });
}

const headers = { "Cache-Control": "no-store" };

async function connected(request: NextRequest): Promise<Response | { session: JWT; access: Verified }> {
  if (!stageCRequestAllowed(request) || !process.env.NEXTAUTH_SECRET) {
    return Response.json({}, { status: 404, headers });
  }
  const session = await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET });
  const issue = stageCSessionIssue(session);
  if (issue || !session) {
    console.warn("[stage-c] access application session:", issue);
    return Response.json({ code: issue }, { status: 401, headers });
  }
  const access = await verifyStageCBinding(request, session);
  if (access.status !== "verified") {
    return Response.json({}, { status: access.status === "reconnect" ? 401 : 403, headers });
  }
  return { session, access };
}

// Exchange Online, Defender and Purview: which commands Microsoft includes in the operator's own sessions, read by one
// background worker per connection. It belongs to the connection, not to this request, so leaving the page neither stops
// it nor starts another; disconnecting or reconnecting stops it and its answer can no longer be read. POST because the
// existing Exchange gates require the browser's Origin header.
export async function POST(request: NextRequest) {
  const connection = await connected(request);
  if (connection instanceof Response) return connection;
  const { session, access } = connection;
  if (new URL(request.url).searchParams.get("workload") !== "exchange-family") return Response.json({}, { status: 404, headers });
  const family = await import("../../exchange/mail-flow");
  const token = request.headers.get("x-m365-exchange-token") ?? "";
  let statuses: Record<string, string>;
  try {
    const identity = family.approvedDiscoveryIdentity(request, token, access.binding.tenant, access.operator);
    statuses = await sharedAccessCheck(session, access.signal, "exchange-family",
      () => family.discoverExchangeFamilyAccess(token, identity, access.signal), Infinity);
  } catch (cause) {
    // Collection switched off here: nothing to check. A token or account that does not belong to this connection fails closed.
    const off = cause instanceof family.ExchangeCollectionError && [404, 503].includes(cause.status);
    console.warn(`[exchange-access] stage=identity outcome=${off ? "unavailable" : "unverified"}`);
    statuses = off ? {} : family.unverifiedExchangeFamilyAccess();
  }
  if (access.signal.aborted) return Response.json({}, { status: 401, headers });
  return Response.json({ statuses }, { headers });
}

export async function GET(request: NextRequest) {
  const connection = await connected(request);
  if (connection instanceof Response) return connection;
  const { session, access } = connection;
  if (new URL(request.url).searchParams.get("workload") === "teams") {
    const statuses = await teamsAccess(request, session, access);
    if (access.signal.aborted) return Response.json({}, { status: 401, headers });
    return Response.json({ statuses }, { headers });
  }
  // Optional Intune token for the same connection: verified like the Graph token before its probes run.
  const intuneToken = request.headers.get("x-m365-intune-token");
  const intune = intuneToken && intuneCollectionEnabled() ? await verifyStageCBinding(request, session, intuneToken) : null;
  const [statuses, intuneStatuses] = await Promise.all([
    probeStageCCategories(request, access.scopes, access.signal),
    intune?.status === "verified" && intuneToken ? probeStageCIntune(request, intuneToken, intune.scopes, access.signal) : {},
  ]);
  if (access.signal.aborted) return Response.json({}, { status: 401, headers });
  const env = process.env;
  // On the hosted site Purview and Alert Policies need a second switch of their own (see mail-flow.ts).
  const hosted = m365Runtime() === "hosted";
  // An unusable hosted certificate, for example an expired one, turns off SharePoint only, not the whole document.
  const certificate = hosted && env.SHAREPOINT_COLLECTION_ENABLED === "1" && env.SHAREPOINT_HOSTED_CERTIFICATE === "1"
    ? (await import("../../sharepoint/admin-auth")).hostedSigningCertificate() : null;
  const sharePointOff = env.SHAREPOINT_COLLECTION_ENABLED !== "1" || hosted && certificate?.failure !== null;
  return Response.json({
    statuses: { ...statuses, ...intuneStatuses, ...recordedDenialStatuses(session, access.signal) },
    unavailable: [
      ...(env.EXCHANGE_COLLECTION_ENABLED !== "1" ? ["exchange"] : []),
      ...(env.DEFENDER_COLLECTION_ENABLED !== "1" ? ["defender"] : []),
      ...(env.PURVIEW_COLLECTION_ENABLED !== "1" || hosted && env.PURVIEW_HOSTED_COLLECTION !== "1" ? ["purview"] : []),
      ...(!intuneCollectionEnabled() ? ["intune"] : []),
      ...(env.TEAMS_COLLECTION_ENABLED !== "1" || hosted && !env.TEAMS_CLIENT_ID?.trim() ? ["teams"] : []),
      ...(sharePointOff ? ["sharepoint"] : []),
      ...(env.ALERT_POLICY_COLLECTION_ENABLED !== "1" || hosted && env.ALERT_POLICY_HOSTED_COLLECTION !== "1"
        ? ["exchange:alert-policies"] : []),
      ...(env.DEFENDER_PHASE3H_COLLECTION !== "1"
        ? ["defender:safe-attachments", "defender:safe-links", "defender:tenant-allow-block-list"] : []),
    ],
    // Only the number of days leaves the server.
    ...(certificate?.expiresInDays && { sharePointCertificateDays: certificate.expiresInDays }),
  }, { headers });
}
