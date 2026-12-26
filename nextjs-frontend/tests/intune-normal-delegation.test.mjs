import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { runtimeModule } from "./m365-runtime.mjs";
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
function verify(scopes, tid = tenant) {
  const source = ts.transpileModule(fs.readFileSync(new URL("../app/api/m365/intune/controlled-generate/delegation.ts", import.meta.url), "utf8"), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
  }).outputText;
  const context = { exports: {}, Buffer, Date, Set, process: { platform: "win32", env: {
    NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000",
    EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
    NEXT_PUBLIC_AZURE_CLIENT_ID: client,
  } } };
  context.require = () => runtimeModule(context.process);
  vm.runInNewContext(source, context);
  const token = ["eyJhbGciOiJub25lIn0", Buffer.from(JSON.stringify({
    aud: "https://graph.microsoft.com", tid, oid: operator, azp: client, scp: scopes,
    exp: Math.floor(Date.now() / 1000) + 600,
  })).toString("base64url"), "signature"].join(".");
  return context.exports.verifyIntuneDelegation(token, tenant, tenant, operator);
}
test("normal Intune delegation requires both scopes and the selected tenant", () => {
  assert.equal(verify("DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All"), true);
  assert.equal(verify("DeviceManagementConfiguration.Read.All"), false);
  assert.equal(verify("DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All",
    "44444444-4444-4444-4444-444444444444"), false);
});
