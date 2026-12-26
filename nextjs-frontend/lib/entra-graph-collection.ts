const GRAPH = "https://graph.microsoft.com/v1.0";
// Group.ReadBasic.All is an existing admin-consented delegated grant of this app (not a new permission); it is
// requested here only to read group display names (GET /groups/{id}?$select=id,displayName), never memberships.
export const ENTRA_GRAPH_SCOPES = ["Organization.Read.All", "Policy.Read.All", "User.Read.All", "Domain.Read.All", "Group.ReadBasic.All"]
  .map((scope) => "https://graph.microsoft.com/" + scope);
// The Users worksheet follows the reference export (id … creationType); identities, companyName, creationType and
// onPremisesSyncEnabled are returned only when selected. Account status and licences stay for the other worksheets.
const USER_FIELDS = "id,displayName,userPrincipalName,userType,onPremisesSyncEnabled,identities,companyName,creationType,"
  + "accountEnabled,assignedLicenses";
const DELETED_USER_FIELDS = "id,displayName,userPrincipalName,userType,accountEnabled,assignedLicenses,deletedDateTime";
const MAX_REFERENCE_USERS = 100;
const MAX_REFERENCE_GROUPS = 100;
const GUID = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const MAX_RECORDS = 2000;
const MAX_SNAPSHOT_BYTES = 7 * 1024 * 1024; // Matches the renderer limit.

type GraphValue = null | boolean | number | string | GraphValue[] | GraphObject;
type GraphObject = { [key: string]: GraphValue };
type Status = "captured" | "empty" | "partial" | "permission_denied" | "unsupported" | "unavailable" | "retrieval_failed";
type Section = { label: string; path: string; fields?: string; collection?: boolean };

export const SECTIONS: Record<string, Section> = {
  overview: { label: "Tenant Overview and Properties", path: "/organization",
    fields: "id,displayName,verifiedDomains,tenantType", collection: true },
  defaults: { label: "Security Defaults", path: "/policies/identitySecurityDefaultsEnforcementPolicy" },
  users: { label: "Users", path: "/users", fields: USER_FIELDS, collection: true },
  deleted: { label: "Deleted Users", path: "/directory/deletedItems/microsoft.graph.user",
    fields: DELETED_USER_FIELDS, collection: true },
  methods: { label: "Authentication Methods", path: "/policies/authenticationMethodsPolicy" },
  sspr: { label: "Password Reset (SSPR)", path: "/policies/authorizationPolicy", fields: "allowedToUseSSPR" },
  policies: { label: "Conditional Access Policies", path: "/identity/conditionalAccess/policies",
    collection: true },
  locations: { label: "Named Locations", path: "/identity/conditionalAccess/namedLocations",
    collection: true },
  domains: { label: "Domains and DNS Requirements", path: "/domains", collection: true },
};

type EntraResult = {
  status: Status;
  message?: string;
  data?: GraphValue;
};

type ReportRow = { category: string; id?: string; result: EntraResult };

export class GraphFailure extends Error {
  constructor(readonly status: Status, message: string) { super(message); }
}

export class EntraAuthorizationError extends Error {
  constructor(readonly requiresInteraction: boolean, message: string) { super(message); }
}

function object(value: unknown): value is GraphObject {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function clean(data: GraphValue): GraphValue {
  if (Array.isArray(data)) return data.map(clean);
  if (!object(data)) return data;
  return Object.fromEntries(Object.entries(data)
    .filter(([key]) => !key.includes("@odata.") || key === "@odata.type")
    .map(([key, value]) => [key, clean(value)]));
}

function errorResult(error: GraphFailure): EntraResult {
  return { status: error.status, message: error.message };
}

export class EntraTokenRejected extends Error {}
// A deterministic export-limit message for the operator (deselect something); not a service or security failure.
export class EntraLimitError extends Error { name = "EntraLimitError"; }

async function readGraphJson(response: Response) {
  const reader = response.body?.getReader();
  if (!reader) return null;
  const decoder = new TextDecoder();
  let bytes = 0;
  const chunks: string[] = [];
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      bytes += value.byteLength;
      if (bytes > MAX_SNAPSHOT_BYTES) { await reader.cancel(); return null; }
      chunks.push(decoder.decode(value, { stream: true }));
    }
    return JSON.parse(chunks.join("") + decoder.decode()) as unknown;
  } finally { reader.releaseLock(); }
}

export function entraGraphReader(initialToken: string, signal?: AbortSignal, refresh?: () => Promise<string>) {
  let token = initialToken;
  let refreshed = false;
  return async (path: string, cursor?: string): Promise<GraphObject> => {
    signal?.throwIfAborted();
    const expected = new URL(GRAPH + path);
    let url;
    try {
      url = cursor ? new URL(cursor) : expected;
    } catch {
      throw new GraphFailure("retrieval_failed", "Graph returned an invalid continuation URL.");
    }
    if (url.origin !== expected.origin || url.pathname !== expected.pathname || url.username || url.password || url.hash) {
      throw new GraphFailure("retrieval_failed", "Graph returned an invalid continuation URL.");
    }
    for (let attempt = 0; ; attempt++) {
      let response;
      try {
        response = await fetch(url, {
          headers: { Authorization: "Bearer " + token }, cache: "no-store",
          redirect: "error", signal: signal ? AbortSignal.any([signal, AbortSignal.timeout(20000)]) : AbortSignal.timeout(20000),
        });
      } catch {
        signal?.throwIfAborted();
        throw new GraphFailure("retrieval_failed", "Microsoft Graph could not be reached.");
      }
      const status = response.status;
      if (status === 401 && refresh && !refreshed) {
        refreshed = true;
        token = await refresh();
        continue;
      }
      if (!refresh && (status === 401 || response.headers.get("www-authenticate")?.includes("insufficient_claims"))) {
        throw new EntraTokenRejected();
      }
      if (status === 401) {
        throw new EntraAuthorizationError(true, "Graph authorization expired or requires further approval. Authorize Microsoft 365 again.");
      }
      if (status === 403) throw new GraphFailure("permission_denied", "Graph denied access. Check consent, operator role, and tenant policy.");
      if (status === 404 || status === 410) throw new GraphFailure("unavailable", "Graph did not return this configuration. It may have changed or been deleted.");
      if (status === 405 || status === 501) throw new GraphFailure("unsupported", "Graph does not support this operation for the requested configuration.");
      if ([429, 502, 503, 504].includes(status) && attempt < 2) {
        const retry = response.headers.get("Retry-After");
        const delay = retry === null ? 1000 : /^\d+$/.test(retry) ? Number(retry) * 1000 : Date.parse(retry) - Date.now();
        if (Number.isFinite(delay) && delay <= 5000) {
          await new Promise((resolve) => setTimeout(resolve, Math.max(0, delay)));
          signal?.throwIfAborted();
          continue;
        }
      }
      if (!response.ok) throw new GraphFailure("retrieval_failed", "Microsoft Graph returned HTTP " + status + ".");
      const data: unknown = await (refresh ? response.json() : readGraphJson(response)).catch(() => null);
      if (!object(data)) throw new GraphFailure("retrieval_failed", "Graph returned an unreadable response.");
      return data;
    }
  };
}

type GraphGet = Awaited<ReturnType<typeof entraGraphReader>>;

function collection(data: GraphObject) {
  const cursor = data["@odata.nextLink"];
  if (!Array.isArray(data.value) || !data.value.every(object) || (cursor != null && typeof cursor !== "string")) {
    throw new GraphFailure("retrieval_failed", "Graph returned an unexpected collection response.");
  }
  return { values: data.value, cursor: cursor || undefined };
}

async function page(get: GraphGet, section: Section, cursor?: string) {
  const data = await get(section.path + (section.fields ? "?$select=" + section.fields : ""), cursor);
  return section.collection ? collection(data) : { values: [data], cursor: undefined };
}

async function sspr(get: GraphGet): Promise<EntraResult> {
  const data: GraphObject = {};
  const gaps: string[] = [];
  try {
    const policy = (await page(get, SECTIONS.sspr)).values[0];
    if (typeof policy.allowedToUseSSPR === "boolean") data["Administrators can use SSPR"] = policy.allowedToUseSSPR;
    else gaps.push("Graph did not return the administrator SSPR property.");
  } catch (error) {
    if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
    gaps.push("Administrator SSPR: " + error.message);
  }
  try {
    data["Authentication methods policy"] = await get(SECTIONS.methods.path);
  } catch (error) {
    if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
    gaps.push("Authentication methods policy: " + error.message);
  }
  // Microsoft Graph has no property for the general-user settings (None, Selected or All), so the report has no row for them.
  return { status: gaps.length ? "partial" : "captured", ...(gaps.length ? { message: gaps.join(" ") } : {}), data: clean(data) };
}

// Additional rows read under the same Organization.Read.All grant: tenant properties for Properties & Security
// Defaults, and subscriptions for the Overview license summary. Neither changes the requested scopes.
const TENANT_PROPERTY_FIELDS = "id,displayName,countryLetterCode,country,state,city,street,postalCode,businessPhones,"
  + "preferredLanguage,defaultUsageLocation,technicalNotificationMails,marketingNotificationEmails,"
  + "securityComplianceNotificationMails,securityComplianceNotificationPhones,privacyProfile,createdDateTime,"
  + "onPremisesSyncEnabled,onPremisesLastSyncDateTime,tenantType";
const LICENSE_FIELDS = ["skuId", "skuPartNumber", "capabilityStatus", "consumedUnits", "prepaidUnits", "appliesTo"];

async function supplementary(get: GraphGet, category: string): Promise<EntraResult | null> {
  const [name, read] = category === "overview" ? ["License summary", async () => {
    const skus = collection(await get("/subscribedSkus")).values
      .map(sku => Object.fromEntries(LICENSE_FIELDS.filter(key => key in sku).map(key => [key, sku[key]])));
    return { "License subscriptions": skus };
  }] as const : category === "defaults" ? ["Tenant properties", async () => {
    const organization = collection(await get("/organization?$select=" + TENANT_PROPERTY_FIELDS)).values[0];
    if (!organization) throw new GraphFailure("empty", "Graph returned no organization.");
    return { "Tenant properties": organization };
  }] as const : [null, null];
  if (!name || !read) return null;
  try {
    return { status: "captured", data: clean(await read()) };
  } catch (error) {
    if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
    return { status: error instanceof GraphFailure ? error.status : "retrieval_failed", message: name + ": " + error.message };
  }
}

// Display names for IDs referenced by Conditional Access policies and authentication method targets, read under the
// requested scopes: named locations (Policy.Read.All, same endpoint as Named Locations), users (User.Read.All) and
// groups (Group.ReadBasic.All: id and displayName only, no membership). Original IDs stay in the snapshot rows;
// unresolvable IDs are simply left out. Group lookups are shared across categories so each group is read once.
type GroupLookups = { names: Map<string, string | null>; stopped?: string };

function groupIds(row: ReportRow) {
  const ids = new Set<string>();
  const addId = (id: unknown) => { if (typeof id === "string" && GUID.test(id)) ids.add(id.toLowerCase()); };
  const addTarget = (target: unknown) => { if (object(target) && target.targetType === "group") addId(target.id); };
  const data = row.result.data;
  if (!object(data)) return ids;
  if (row.category === "policies" && object(data.conditions) && object(data.conditions.users)) {
    for (const key of ["includeGroups", "excludeGroups"]) {
      const values = data.conditions.users[key];
      if (Array.isArray(values)) values.forEach(addId);
    }
  }
  if (row.category === "methods" && Array.isArray(data.authenticationMethodConfigurations)) {
    for (const method of data.authenticationMethodConfigurations) {
      if (!object(method)) continue;
      for (const key of ["includeTargets", "excludeTargets"]) {
        const targets = method[key];
        if (Array.isArray(targets)) targets.forEach(addTarget);
      }
      if (object(method.featureSettings)) {
        for (const feature of Object.values(method.featureSettings)) {
          if (object(feature)) { addTarget(feature.includeTarget); addTarget(feature.excludeTarget); }
        }
      }
    }
  }
  return ids;
}

async function referenceNames(get: GraphGet, rows: ReportRow[], category: "policies" | "methods",
  groups: GroupLookups): Promise<EntraResult> {
  const userIds = new Set<string>();
  const referencedGroups = new Set<string>();
  for (const row of rows) {
    if (row.category !== category) continue;
    groupIds(row).forEach(id => referencedGroups.add(id));
    const users = category === "policies" && object(row.result.data) && object(row.result.data.conditions)
      ? row.result.data.conditions.users : null;
    if (!object(users)) continue;
    for (const key of ["includeUsers", "excludeUsers"]) {
      const ids = users[key];
      if (Array.isArray(ids)) ids.forEach(id => { if (typeof id === "string" && GUID.test(id)) userIds.add(id.toLowerCase()); });
    }
  }
  const names: { users: GraphObject; namedLocations: GraphObject; groups: GraphObject } =
    { users: {}, namedLocations: {}, groups: {} };
  const gaps: string[] = [];
  if (category === "policies") {
    try {
      let cursor: string | undefined;
      for (let index = 0; index < 20; index++) {
        const result = collection(await get(SECTIONS.locations.path + "?$select=id,displayName", cursor));
        for (const item of result.values) {
          if (typeof item.id === "string" && typeof item.displayName === "string") names.namedLocations[item.id] = item.displayName;
        }
        cursor = result.cursor;
        if (!cursor) break;
      }
    } catch (error) {
      if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
      gaps.push("Named location names: " + error.message);
    }
  }
  const lookups = [...userIds].slice(0, MAX_REFERENCE_USERS);
  if (userIds.size > lookups.length) gaps.push(`User names: only the first ${MAX_REFERENCE_USERS} referenced users were resolved.`);
  for (const id of lookups) {
    try {
      const user = await get("/users/" + encodeURIComponent(id) + "?$select=id,displayName,userPrincipalName");
      const label = [user.displayName, user.userPrincipalName].filter(value => typeof value === "string" && value);
      if (label.length) names.users[id] = label.length > 1 ? `${label[0]} (${label[1]})` : String(label[0]);
    } catch (error) {
      if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
      if (!(error instanceof GraphFailure && error.status === "unavailable")) {
        gaps.push("User names: " + error.message);
        break;
      }
    }
  }
  let skippedGroups = false;
  for (const id of referencedGroups) {
    if (!groups.names.has(id)) {
      if (groups.stopped) continue;
      if (groups.names.size >= MAX_REFERENCE_GROUPS) { skippedGroups = true; continue; }
      try {
        const group = await get("/groups/" + encodeURIComponent(id) + "?$select=id,displayName");
        groups.names.set(id, typeof group.displayName === "string" && group.displayName ? group.displayName : null);
      } catch (error) {
        if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
        if (!(error instanceof GraphFailure && error.status === "unavailable")) {
          groups.stopped = error.message;
          continue;
        }
        groups.names.set(id, null);
      }
    }
    const name = groups.names.get(id);
    if (name) names.groups[id] = name;
  }
  if (groups.stopped && [...referencedGroups].some(id => !groups.names.has(id))) gaps.push("Group names: " + groups.stopped);
  if (skippedGroups) gaps.push(`Group names: only the first ${MAX_REFERENCE_GROUPS} referenced groups were resolved.`);
  return { status: gaps.length ? "partial" : "captured", ...(gaps.length ? { message: gaps.join(" ") } : {}),
    data: clean({ "Reference names": names }) };
}

function validId(category: string, id: unknown): id is string {
  const identifier = category === "domains" ? /^[a-z0-9](?:[a-z0-9.-]{0,251}[a-z0-9])?$/i
    : /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
  return typeof id === "string" && identifier.test(id);
}

async function recordDetails(get: GraphGet, category: string, id: string, data: GraphObject): Promise<EntraResult> {
  if (category === "deleted") {
    const section = SECTIONS.deleted;
    data = Object.fromEntries(Object.entries(data).filter(([key]) => section.fields?.split(",").includes(key)));
  }
  if (category !== "domains") return { status: "captured", data: clean(data) };

  const records: GraphObject[] = [];
  const recordPath = SECTIONS.domains.path + "/" + encodeURIComponent(id) + "/serviceConfigurationRecords";
  const message = "These are the service records Microsoft 365 expects, not public DNS observations.";
  try {
    let cursor: string | undefined;
    for (let index = 0; index < 20; index++) {
      const result = collection(await get(recordPath, cursor));
      records.push(...result.values);
      cursor = result.cursor;
      if (!cursor) return { status: "captured", message, data: clean({ ...data, "Expected service DNS records": records }) };
    }
    throw new GraphFailure("retrieval_failed", "DNS collection exceeded the page limit.");
  } catch (error) {
    if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
    return { status: "partial", message: message + " Service records: " + error.message,
      data: clean(records.length ? { ...data, "Expected service DNS records": records } : data) };
  }
}

/**
 * The categories where every collected row is Microsoft's HTTP 403 for this request, for the selector only. Anything else,
 * including a partly readable category, is not a denial. Microsoft authorizes every request.
 */
export function deniedEntraCategories(rows: readonly { category: string; result: { status: string } }[], selected: readonly string[]) {
  const checked = selected.filter(category => Object.hasOwn(SECTIONS, category));
  return { checked, denied: checked.filter(category => {
    const own = rows.filter(row => row.category === category);
    return own.length > 0 && own.every(row => row.result.status === "permission_denied");
  }) };
}

export const ENTRA_CATEGORIES = Object.entries(SECTIONS).map(([id, { label }]) => ({ id, label }));

export async function collectEntraSnapshot(get: GraphGet, tenant: string, captured: string, selected: string[]) {
  const rows: ReportRow[] = [];
  const groupLookups: GroupLookups = { names: new Map() };
  const encoder = new TextEncoder();
  let bytes = encoder.encode(JSON.stringify({ tenant, captured, rows })).length;
  let count = 0;
  function recordLimit(category: string) {
    return new EntraLimitError(`Entra export cannot be completed: ${SECTIONS[category].label} exceeded the 2,000-record export limit.`);
  }
  function add(category: string, result: EntraResult, id?: string) {
    if (rows.length >= MAX_RECORDS) throw recordLimit(category);
    const row = { category, id, result };
    bytes += encoder.encode(JSON.stringify(row)).length + (rows.length ? 1 : 0);
    if (bytes > MAX_SNAPSHOT_BYTES) {
      throw new EntraLimitError(`Entra export cannot be completed: ${SECTIONS[category].label} exceeded the 7 MiB configuration payload limit.`);
    }
    rows.push(row);
  }
  for (const [category, section] of Object.entries(SECTIONS)) {
    if (!selected.includes(category)) continue;
    const firstRow = rows.length;
    let cursor: string | undefined;
    const seen = new Set<string>();
    const seenIds = new Set<string>();
    try {
      if (category === "sspr") {
        add(category, await sspr(get));
        continue;
      }
      do {
        const result = await page(get, section, cursor);
        count += result.values.length;
        if (count > MAX_RECORDS) throw recordLimit(category);
        if (section.collection && category !== "overview") {
          for (const item of result.values) {
            if (!validId(category, item.id)) {
              add(category, { status: "partial", message: "A Graph record had no usable identifier.", data: clean(item) });
            } else if (!seenIds.has(item.id)) {
              seenIds.add(item.id);
              add(category, await recordDetails(get, category, item.id, item), item.id);
            }
          }
        } else if (result.values.length) {
          add(category, { status: "captured", data: clean(section.collection ? result.values : result.values[0]) });
        }
        cursor = result.cursor;
        if (cursor && (seen.has(cursor) || seen.size >= 99)) {
          throw new GraphFailure("retrieval_failed", "Graph paging did not complete within the page limit.");
        }
        if (cursor) seen.add(cursor);
      } while (cursor);
      if (rows.length === firstRow) add(category, { status: "empty", message: "No records were returned." });
    } catch (error) {
      if (!(error instanceof GraphFailure || error instanceof EntraAuthorizationError)) throw error;
      const failure = error instanceof GraphFailure ? errorResult(error)
        : { status: "retrieval_failed" as const, message: error.message };
      add(category, rows.length > firstRow
        ? { status: "partial", message: "Collection incomplete. " + failure.message }
        : failure);
    }
    const extra = await supplementary(get, category);
    if (extra) add(category, extra);
    if ((category === "policies" && rows.some(row => row.category === "policies" && row.id))
        || (category === "methods" && rows.some(row => row.category === "methods" && groupIds(row).size))) {
      add(category, await referenceNames(get, rows, category, groupLookups));
    }
  }
  return rows;
}
