import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";

export const runtime = "nodejs";
const HEADERS = { "Cache-Control": "no-store" };
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const GRAPH_AUDIENCES = new Set(["https://graph.microsoft.com", "https://graph.microsoft.com/", "00000003-0000-0000-c000-000000000000"]);
const REQUIRED = ["DeviceManagementConfiguration.Read.All", "DeviceManagementApps.Read.All"];
const SOURCES = [
  { name: "Device Configuration Policies", path: "/deviceManagement/deviceConfigurations", scope: REQUIRED[0] },
  { name: "Device Compliance Policies", path: "/deviceManagement/deviceCompliancePolicies", scope: REQUIRED[0] },
  { name: "Android App Protection Policies", path: "/deviceAppManagement/androidManagedAppProtections", scope: REQUIRED[1] },
  { name: "iOS App Protection Policies", path: "/deviceAppManagement/iosManagedAppProtections", scope: REQUIRED[1] },
] as const;
const FIELDS = ["@odata.type", "displayName", "description", "createdDateTime", "lastModifiedDateTime",
  "version", "passwordRequired", "passwordMinimumLength", "passcodeRequired", "passcodeMinimumLength",
  "bitLockerEnabled", "secureBootEnabled", "pinRequired", "dataBackupBlocked", "saveAsBlocked"];
const PHASE2_FIELDS = [...new Set([...FIELDS, "id", "passwordRequiredType", "screenCaptureBlocked",
  "storageRequireDeviceEncryption", "airDropBlocked", "cameraBlocked", "passcodeBlockSimple",
  "securityBlockJailbrokenDevices", "storageRequireEncryption", "osMinimumVersion",
  "requireHealthyDeviceReport", "minimumPinLength", "printBlocked", "deviceComplianceRequired"])];
const POLICY_SUBTYPES = new Set([
  "#microsoft.graph.androidGeneralDeviceConfiguration", "#microsoft.graph.iosGeneralDeviceConfiguration",
  "#microsoft.graph.windows10GeneralConfiguration", "#microsoft.graph.windows10CustomConfiguration",
  "#microsoft.graph.androidCompliancePolicy", "#microsoft.graph.iosCompliancePolicy",
  "#microsoft.graph.windows10CompliancePolicy", "#microsoft.graph.androidManagedAppProtection",
  "#microsoft.graph.iosManagedAppProtection",
]);
const SUPPORTED_SUBTYPES = new Set([
  "#microsoft.graph.androidGeneralDeviceConfiguration", "#microsoft.graph.iosGeneralDeviceConfiguration",
  "#microsoft.graph.windows10GeneralConfiguration", "#microsoft.graph.windows10CustomConfiguration",
  "#microsoft.graph.androidCompliancePolicy", "#microsoft.graph.iosCompliancePolicy",
  "#microsoft.graph.windows10CompliancePolicy", "#microsoft.graph.androidManagedAppProtection",
  "#microsoft.graph.iosManagedAppProtection",
]);
const ASSIGNMENT_TYPES = new Set([
  "#microsoft.graph.deviceConfigurationAssignment", "#microsoft.graph.deviceCompliancePolicyAssignment",
  "#microsoft.graph.targetedManagedAppPolicyAssignment",
]);
const TARGET_TYPES = new Set([
  "microsoft.graph.scopeTagGroupAssignmentTarget", "#microsoft.graph.groupAssignmentTarget",
  "#microsoft.graph.exclusionGroupAssignmentTarget", "#microsoft.graph.allDevicesAssignmentTarget",
  "#microsoft.graph.allLicensedUsersAssignmentTarget",
]);

function fail(detail: string, status: number) {
  return Response.json({ detail }, { status, headers: HEADERS });
}

function claims(token: string): Record<string, unknown> | null {
  const parts = token.split(".");
  if (parts.length !== 3 || parts.some(part => !/^[A-Za-z0-9_-]+$/.test(part))) return null;
  try {
    const decoded: unknown = JSON.parse(Buffer.from(parts[1], "base64url").toString("utf8"));
    return decoded && typeof decoded === "object" && !Array.isArray(decoded) ? decoded as Record<string, unknown> : null;
  } catch { return null; }
}

function propertyShape(rows: Record<string, unknown>[], fields: readonly string[] = FIELDS) {
  return Object.fromEntries(fields.map(field => {
    const types = new Set<string>();
    let present = 0, nullCount = 0, missing = 0;
    for (const row of rows) {
      if (!Object.hasOwn(row, field)) { missing++; continue; }
      if (row[field] === null) { nullCount++; continue; }
      present++;
      const value = row[field];
      types.add(Array.isArray(value) ? "array" : typeof value);
    }
    return [field, { present, null: nullCount, missing, types: [...types] }];
  }));
}

function allowedTypes(rows: Record<string, unknown>[], field: string, allowlist: Set<string>) {
  const counts: Record<string, number> = {};
  let missing = 0, nullCount = 0, other = 0;
  for (const row of rows) {
    if (!Object.hasOwn(row, field)) { missing++; continue; }
    const value = row[field];
    if (value === null) { nullCount++; continue; }
    if (typeof value !== "string" || !allowlist.has(value)) { other++; continue; }
    counts[value] = (counts[value] || 0) + 1;
  }
  return { allowlisted: counts, missing, null: nullCount, other };
}

type GraphPage = { status: string; httpStatus?: number; rows?: Record<string, unknown>[]; more?: boolean };
async function graphPage(path: string, token: string): Promise<GraphPage> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 15000);
  try {
    const response = await fetch(`https://graph.microsoft.com/v1.0${path}?$top=10`, {
      method: "GET", headers: { Authorization: `Bearer ${token}`, Accept: "application/json" },
      signal: controller.signal, cache: "no-store", redirect: "error",
    });
    if (!response.ok) return { status: response.status === 403 ? "permission_denied" : response.status === 401
      ? "token_rejected" : "request_failed", httpStatus: response.status };
    if (Number(response.headers.get("content-length") || 0) > 262144) return { status: "response_limit_exceeded" };
    let raw: string;
    if (response.body) {
      const reader = response.body.getReader();
      const chunks: Uint8Array[] = [];
      let size = 0;
      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        size += value.byteLength;
        if (size > 262144) { await reader.cancel(); return { status: "response_limit_exceeded" }; }
        chunks.push(value);
      }
      raw = Buffer.concat(chunks).toString("utf8");
    } else {
      raw = await response.text();
      if (Buffer.byteLength(raw, "utf8") > 262144) return { status: "response_limit_exceeded" };
    }
    const data: unknown = JSON.parse(raw);
    if (!data || typeof data !== "object" || Array.isArray(data)) return { status: "invalid_shape" };
    const envelope = data as Record<string, unknown>;
    const rows = envelope.value;
    if (!Array.isArray(rows) || rows.length > 10 || rows.some(row => !row || typeof row !== "object" || Array.isArray(row))) {
      return { status: "invalid_shape" };
    }
    const more = typeof envelope["@odata.nextLink"] === "string";
    return { status: more || rows.length === 10 ? "sample_limit_reached_total_unknown"
      : rows.length === 0 ? "empty" : "sample_captured",
      rows: rows as Record<string, unknown>[], more };
  } catch {
    return { status: controller.signal.aborted ? "timeout" : "transport_or_shape_failure" };
  } finally { clearTimeout(timer); }
}

// One-shot noncompliance action diagnostic (server flag INTUNE_PILOT_COMPLIANCE_ACTIONS=1 with the existing read
// pilot gate). Graph v1.0 GET only, bounded, and sanitized: statuses, Graph error code and a redacted message, counts,
// identifier formats and property names and types; never tokens, policy names, identifiers or setting values.
const COMPLIANCE_ROOT = "/deviceManagement/deviceCompliancePolicies";
const POLICY_ID = /^(?:[A-Za-z]_)?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const SAFE_ID = /^[A-Za-z0-9_-]{1,128}$/;
const ACTION_TYPES = new Set(["noAction", "notification", "block", "retire", "wipe", "removeResourceAccessProfiles",
  "pushNotification"]);
const DIAGNOSTIC_LIMIT = 262144;
type Row = Record<string, unknown>;
type DiagnosticRead = { result: Row; body?: Row };

function identifierFormat(value: unknown): string {
  if (typeof value !== "string") return value === undefined ? "missing" : "not_a_string";
  return GUID.test(value) ? "guid" : POLICY_ID.test(value) ? "prefixed_guid" : SAFE_ID.test(value) ? "url_safe_other"
    : "outside_url_safe_form";
}

function propertyTypes(rows: Row[]) {
  const types: Record<string, Set<string>> = {};
  let unrecognized = 0;
  for (const row of rows) {
    for (const [key, value] of Object.entries(row)) {
      if (!/^[@#A-Za-z0-9_.-]{1,80}$/.test(key)) { unrecognized++; continue; }
      if (!types[key] && Object.keys(types).length >= 60) { unrecognized++; continue; }
      (types[key] ||= new Set()).add(value === null ? "null" : Array.isArray(value) ? "array" : typeof value);
    }
  }
  return { properties: Object.fromEntries(Object.entries(types).map(([key, set]) => [key, [...set].sort()])),
    ...(unrecognized && { unrecognizedPropertyNames: unrecognized }) };
}

function graphError(raw: string) {
  try {
    const error = (JSON.parse(raw) as { error?: { code?: unknown; message?: unknown } }).error;
    const code = typeof error?.code === "string" && /^[A-Za-z][A-Za-z0-9 ._:-]{0,79}$/.test(error.code)
      ? error.code : "unrecognized";
    const message = typeof error?.message === "string" ? error.message
      .replace(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/gi, "<id>")
      .replace(/[^\s@]+@[^\s@]+/g, "<address>").replace(/[\u0000-\u001F\u007F]/g, " ").slice(0, 300) : "not_returned";
    return { code, message };
  } catch { return { code: "not_json", message: "not_returned" }; }
}

async function diagnosticRead(operation: string, path: string, token: string): Promise<DiagnosticRead> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 15000);
  try {
    let response: Response;
    try {
      response = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
        method: "GET", headers: { Authorization: `Bearer ${token}`, Accept: "application/json" },
        signal: controller.signal, cache: "no-store", redirect: "error",
      });
    } catch { return { result: { operation, stage: controller.signal.aborted ? "timeout" : "request" } }; }
    const chunks: Uint8Array[] = [];
    let size = 0;
    if (response.body) {
      const reader = response.body.getReader();
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        size += value.byteLength;
        if (size > DIAGNOSTIC_LIMIT) {
          await reader.cancel();
          return { result: { operation, httpStatus: response.status, stage: "response_size" } };
        }
        chunks.push(value);
      }
    }
    const raw = Buffer.concat(chunks).toString("utf8");
    if (!response.ok) return { result: { operation, httpStatus: response.status, stage: "http_status", graphError: graphError(raw) } };
    let data: unknown;
    try { data = JSON.parse(raw); } catch { return { result: { operation, httpStatus: response.status, stage: "json_parse" } }; }
    if (!data || typeof data !== "object" || Array.isArray(data)) {
      return { result: { operation, httpStatus: response.status, stage: "response_shape" } };
    }
    return { result: { operation, httpStatus: response.status, stage: "complete" }, body: data as Row };
  } finally { clearTimeout(timer); }
}

function collectionShape(read: DiagnosticRead): Row[] | undefined {
  const value = read.body?.value;
  if (!read.body) return undefined;
  if (!Array.isArray(value) || value.some(row => !row || typeof row !== "object" || Array.isArray(row))) {
    read.result.stage = "response_shape";
    read.result.topLevelProperties = Object.keys(read.body).filter(key => /^[@#A-Za-z0-9_.-]{1,80}$/.test(key)).slice(0, 20);
    return undefined;
  }
  read.result.recordCount = value.length;
  read.result.nextLink = typeof read.body["@odata.nextLink"] === "string";
  return value as Row[];
}

function actionShape(rows: Row[]) {
  const types: Record<string, number> = {};
  let other = 0;
  for (const row of rows) {
    if (typeof row.actionType === "string" && ACTION_TYPES.has(row.actionType)) types[row.actionType] = (types[row.actionType] || 0) + 1;
    else other++;
  }
  return { actionTypes: types, ...(other && { actionTypeOther: other }) };
}

async function complianceActionDiagnostic(token: string) {
  const reads: Row[] = [];
  const list = await diagnosticRead("list_compliance_policies", `${COMPLIANCE_ROOT}?$top=10`, token);
  const policies = collectionShape(list) ?? [];
  reads.push({ ...list.result, identifierFormats: policies.map(row => identifierFormat(row.id)) });
  let index = 0;
  for (const policy of policies.filter(row => typeof row.id === "string" && POLICY_ID.test(row.id)).slice(0, 3)) {
    index++;
    const base = `${COMPLIANCE_ROOT}/${policy.id}`;
    // The collector's documented relationship read, exactly as issued during generation.
    const rules = await diagnosticRead("list_scheduled_actions_for_rule", `${base}/scheduledActionsForRule`, token);
    const ruleRows = collectionShape(rules);
    reads.push({ policy: index, ...rules.result, ...(ruleRows && { identifierFormats: ruleRows.map(row => identifierFormat(row.id)),
      ...propertyTypes(ruleRows) }) });
    for (const rule of (ruleRows ?? []).filter(row => typeof row.id === "string" && SAFE_ID.test(row.id)).slice(0, 5)) {
      const actions = await diagnosticRead("list_scheduled_action_configurations",
        `${base}/scheduledActionsForRule/${rule.id}/scheduledActionConfigurations`, token);
      const actionRows = collectionShape(actions);
      reads.push({ policy: index, ...actions.result, ...(actionRows && { identifierFormats: actionRows.map(row => identifierFormat(row.id)),
        ...propertyTypes(actionRows), ...actionShape(actionRows) }) });
    }
    // Comparison read: the same relationships through $expand on the documented policy GET (v1.0, same scope).
    const expanded = await diagnosticRead("get_policy_expand_scheduled_actions",
      `${base}?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations)`, token);
    const result: Row = { policy: index, ...expanded.result };
    if (expanded.body) {
      const nested = expanded.body.scheduledActionsForRule;
      result.relationshipReturned = Array.isArray(nested);
      if (Array.isArray(nested)) {
        const ruleObjects = nested.filter((row): row is Row => !!row && typeof row === "object" && !Array.isArray(row));
        const configs = ruleObjects.flatMap(row => Array.isArray(row.scheduledActionConfigurations)
          ? row.scheduledActionConfigurations.filter((item): item is Row => !!item && typeof item === "object" && !Array.isArray(item)) : []);
        Object.assign(result, { recordCount: ruleObjects.length, identifierFormats: ruleObjects.map(row => identifierFormat(row.id)),
          ruleProperties: propertyTypes(ruleObjects.map(row => Object.fromEntries(Object.entries(row)
            .filter(([key]) => key !== "scheduledActionConfigurations")))),
          actionConfigurationCount: configs.length, actionProperties: propertyTypes(configs), ...actionShape(configs) });
      }
    }
    reads.push(result);
  }
  const failed = reads.find(read => read.stage !== "complete");
  return { mode: "intune_v1_compliance_actions", tokenValidation: "passed", identity: "selected_token_claims_matched",
    policiesRead: index, failedStage: failed ? { operation: failed.operation, stage: failed.stage } : null, reads,
    // The existing panel summary reads per-command statuses: complete reads are captured, any other stage is an error.
    commands: Object.fromEntries(reads.map((read, position) => [`${position + 1}. ${read.operation}`,
      { status: read.stage === "complete" ? (read.recordCount === 0 ? "empty" : "sample_captured") : "request_failed" }])) };
}

export async function POST(request: NextRequest) {
  const origin = process.env.NEXTAUTH_URL;
  if (process.env.NODE_ENV !== "development" || process.platform !== "win32"
      || process.env.NEXT_PUBLIC_INTUNE_READ_PILOT !== "1" || !origin || !URL.canParse(origin)
      || new URL(origin).hostname !== "localhost" || new URL(origin).port !== "3000") {
    return fail("The local Intune read diagnostic is disabled.", 404);
  }
  if (request.headers.get("host") !== new URL(origin).host || request.headers.get("origin") !== new URL(origin).origin
      || request.headers.get("sec-fetch-site") !== "same-origin" || request.headers.has("authorization")) {
    return fail("Use the signed-in local Document Generator.", 403);
  }
  const secret = process.env.NEXTAUTH_SECRET;
  if (!secret) return fail("Application authentication is unavailable.", 503);
  const session = await getToken({ req: request, secret });
  if (!session?.sub) return fail("Sign in to Document Generator first.", 401);
  if (!request.headers.get("content-type")?.startsWith("application/json")
      || Number(request.headers.get("content-length")) > 16000) return fail("Invalid diagnostic request.", 400);
  const raw = await request.text();
  if (raw.length > 16000) return fail("Invalid diagnostic request.", 400);
  let body: unknown;
  try { body = JSON.parse(raw); } catch { return fail("Invalid diagnostic request.", 400); }
  if (!body || typeof body !== "object" || Array.isArray(body) || Object.keys(body).sort().join(",") !== "tenant,token") {
    return fail("Invalid diagnostic request.", 400);
  }
  const { tenant, token } = body as Record<string, unknown>;
  const approvedTenant = process.env.EXCHANGE_PROBE_TENANT_ID?.trim();
  const approvedOperator = process.env.EXCHANGE_PROBE_OPERATOR_ID?.trim();
  const clientId = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  if (typeof tenant !== "string" || !GUID.test(tenant) || typeof token !== "string" || token.length > 16000
      || !approvedTenant || !GUID.test(approvedTenant) || !approvedOperator || !GUID.test(approvedOperator)
      || !clientId || !GUID.test(clientId)
      || tenant.toLowerCase() !== approvedTenant.toLowerCase()
      || request.headers.get("x-intune-selected-tenant")?.toLowerCase() !== approvedTenant.toLowerCase()
      || request.headers.get("x-intune-selected-operator")?.toLowerCase() !== approvedOperator.toLowerCase()) {
    return fail("The selected Intune account or tenant is not approved.", 403);
  }
  const c = claims(token);
  const scopes = typeof c?.scp === "string" ? c.scp.split(/\s+/) : [];
  if (!c || !GRAPH_AUDIENCES.has(String(c.aud)) || !REQUIRED.every(scope => scopes.includes(scope))
      || c.tid?.toString().toLowerCase() !== approvedTenant.toLowerCase()
      || c.oid?.toString().toLowerCase() !== approvedOperator.toLowerCase()
      || String(c.azp ?? c.appid).toLowerCase() !== clientId.toLowerCase()
      || !Number.isSafeInteger(c.exp) || Number(c.exp) <= Date.now() / 1000
      || (c.idtyp !== undefined && c.idtyp !== "user")) {
    return fail("The delegated Graph token could not be bound to the selected account.", 403);
  }

  if (process.env.INTUNE_PILOT_COMPLIANCE_ACTIONS === "1") {
    return Response.json(await complianceActionDiagnostic(token), { headers: HEADERS });
  }
  const phase2 = process.env.INTUNE_PILOT_PHASE2 === "1";
  const results: Record<string, unknown> = {};
  for (const source of SOURCES) {
    const page = await graphPage(source.path, token);
    if (!page.rows) { results[source.name] = { status: page.status, ...(page.httpStatus && { httpStatus: page.httpStatus }) }; continue; }
    const rows = page.rows;
    const result: Record<string, unknown> = { status: page.status, count: rows.length,
      fields: propertyShape(rows, phase2 ? PHASE2_FIELDS : FIELDS), assignments: "not_read" };
    if (phase2) {
      const subtypes = allowedTypes(rows, "@odata.type", POLICY_SUBTYPES);
      result.subtypes = { ...subtypes, supportedByOfflineCollector: Object.fromEntries(
        Object.keys(subtypes.allowlisted).map(kind => [kind, SUPPORTED_SUBTYPES.has(kind)])) };
      const parent = rows.find(row => typeof row.id === "string" && GUID.test(row.id));
      if (parent) {
        const assignmentPage = await graphPage(`${source.path}/${parent.id}/assignments`, token);
        if (!assignmentPage.rows) {
          result.assignments = { status: assignmentPage.status,
            ...(assignmentPage.httpStatus && { httpStatus: assignmentPage.httpStatus }) };
        } else {
          const assignments = assignmentPage.rows;
          const targets = assignments.map(row => row.target).filter(
            (target): target is Record<string, unknown> => !!target && typeof target === "object" && !Array.isArray(target));
          result.assignments = { status: assignmentPage.status, count: assignments.length,
            records: propertyShape(assignments, ["@odata.type", "id", "target"]),
            assignmentTypes: allowedTypes(assignments, "@odata.type", ASSIGNMENT_TYPES),
            targetCount: targets.length,
            targetFields: propertyShape(targets, ["@odata.type", "targetType", "entraObjectId", "groupId"]),
            targetTypes: allowedTypes(targets, "@odata.type", TARGET_TYPES) };
        }
      } else {
        result.assignments = { status: rows.length ? "no_valid_sample_policy_id" : "not_applicable_empty_source" };
      }
    }
    results[source.name] = result;
  }
  return Response.json({ mode: phase2 ? "intune_v1_subtypes_assignments" : "intune_v1_read_only_sample",
    tokenValidation: "passed", identity: "selected_token_claims_matched",
    effectiveRbac: "not_independently_verified", sourceVisibility: "scope_tag_limited_or_full_unknown",
    commands: results }, { headers: HEADERS });
}
