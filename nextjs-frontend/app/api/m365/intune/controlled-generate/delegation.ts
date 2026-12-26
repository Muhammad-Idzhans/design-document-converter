import type { StageCOperator } from "../../entra/stage-c";
import { m365Runtime, m365Tenant } from "../../runtime";
﻿const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const AUDIENCES = new Set(["https://graph.microsoft.com", "https://graph.microsoft.com/",
  "00000003-0000-0000-c000-000000000000"]);
const SCOPES = ["DeviceManagementConfiguration.Read.All", "DeviceManagementApps.Read.All"];
function claims(token: string): Record<string, unknown> | null {
  const parts = token.split(".");
  if (parts.length !== 3 || parts.some(part => !/^[A-Za-z0-9_-]+$/.test(part))) return null;
  try {
    const value: unknown = JSON.parse(Buffer.from(parts[1], "base64url").toString("utf8"));
    return value && typeof value === "object" && !Array.isArray(value) ? value as Record<string, unknown> : null;
  } catch { return null; }
}
// The hosted site needs a server-only switch. Local Windows development never had one and stays as it was.
export function intuneCollectionEnabled() {
  return m365Runtime() !== "hosted" || process.env.INTUNE_COLLECTION_ENABLED === "1";
}
export function verifyIntuneDelegation(token: string, tenant: string, selectedTenant: string | null,
  selectedOperator: string | null, verified?: StageCOperator): boolean {
  const approvedTenant = m365Tenant(verified);
  const runtime = m365Runtime();
  const approvedOperator = verified?.operator ?? (runtime === "local" ? process.env.EXCHANGE_PROBE_OPERATOR_ID?.trim() : undefined);
  const client = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  if (!runtime || !intuneCollectionEnabled() || !approvedTenant || !approvedOperator || !client
      || ![approvedTenant, approvedOperator, client, tenant].every(value => GUID.test(value))
      || tenant.toLowerCase() !== approvedTenant.toLowerCase()
      || selectedTenant?.toLowerCase() !== approvedTenant.toLowerCase()
      || selectedOperator?.toLowerCase() !== approvedOperator.toLowerCase()
      || token.length > 16000) return false;
  const c = claims(token);
  const scopes = typeof c?.scp === "string" ? c.scp.split(/\s+/) : [];
  return !!c && AUDIENCES.has(String(c.aud)) && SCOPES.every(scope => scopes.includes(scope))
    && String(c.tid).toLowerCase() === approvedTenant.toLowerCase()
    && String(c.oid).toLowerCase() === approvedOperator.toLowerCase()
    && String(c.azp ?? c.appid).toLowerCase() === client.toLowerCase()
    && Number.isSafeInteger(c.exp) && Number(c.exp) > Date.now() / 1000
    && (c.idtyp === undefined || c.idtyp === "user");
}
