import "./offline.mjs";
import { realModules } from "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import dgram from "node:dgram";
import dns from "node:dns/promises";
import { execFile, execFileSync, spawnSync } from "node:child_process";

test("every test loads the offline guard before anything else", () => {
  const files = fs.readdirSync(new URL(".", import.meta.url)).filter(name => name.endsWith(".test.mjs"));
  assert.ok(files.length > 30);
  for (const name of files) {
    const first = fs.readFileSync(new URL(name, import.meta.url), "utf8").match(/^\uFEFF?(?:\s*\/\/.*\r?\n)*\s*(import .*)/)?.[1];
    assert.equal(first, 'import "./offline.mjs";', name);
  }
});

test("tests cannot reach another computer or start another program", async () => {
  for (const url of ["https://login.microsoftonline.com/", "https://graph.microsoft.com/v1.0/me", "http://192.0.2.1/"]) {
    await assert.rejects(fetch(url), error => /Tests are offline/.test(String(error.cause ?? error)));
  }
  assert.throws(() => execFileSync("curl", ["https://example.invalid"]), /Tests are offline/);
  assert.throws(() => execFileSync(process.execPath, ["-e", ""], { shell: true }), /Tests are offline/);
  assert.throws(() => new dns.Resolver().resolveMx("example.invalid"), /Tests are offline/);
  assert.throws(() => dgram.createSocket("udp4").send("x", 53, "192.0.2.1"), /Tests are offline/);
  // A Node.js program that a test starts is behind the same guard.
  const child = spawnSync(process.execPath, ["-e", "fetch('https://graph.microsoft.com/').catch(error => console.log(error.cause.message))"],
    { encoding: "utf8" });
  assert.match(child.stdout, /Tests are offline: a connection|Tests are offline: a DNS request/, child.stderr);
});

test("no real setting, environment file or profile folder reaches a test", () => {
  const guard = new URL("./offline.mjs", import.meta.url).href;
  const names = ["NEXTAUTH_SECRET", "ENTRA_RENDER_SECRET", "COSMOS_DB_KEY", "AZURE_CLIENT_SECRET", "SHAREPOINT_HOSTED_CERTIFICATE_KEY",
    "AZURE_STORAGE_CONNECTION_STRING", "AGENT_OPENAI_KEY", "GITHUB_TOKEN", "NEXT_PUBLIC_AZURE_CLIENT_ID", "SHAREPOINT_CLIENT_CERT_THUMBPRINT"];
  const program = "await import(" + JSON.stringify(guard) + "); console.log(JSON.stringify(" + JSON.stringify(names) + ".filter(name => name in process.env)), process.env.KEPT)";
  const run = spawnSync(process.execPath, ["--input-type=module", "-e", program],
    { env: { ...process.env, ...Object.fromEntries(names.map(name => [name, "synthetic"])), KEPT: "kept" }, encoding: "utf8" });
  assert.equal(run.stdout.trim(), "[] kept", run.stderr);
  const folder = new URL("../", import.meta.url);
  for (const name of [".env", ".env.local", ".env.production", ".env.test.local"]) {
    assert.throws(() => fs.readFileSync(new URL(name, folder)), /Tests are offline/, name);
    assert.throws(() => fs.promises.readFile(new URL(name, folder)), /Tests are offline/, name);
  }
  assert.ok(fs.readFileSync(new URL(".env.example", folder)).length);
});

test("a real module is available only in a container without a network, and only where a test asks for it", () => {
  assert.equal(realModules === null || process.platform === "linux", true);
  const users = fs.readdirSync(new URL(".", import.meta.url)).filter(name => name.endsWith(".test.mjs")
    && fs.readFileSync(new URL(name, import.meta.url), "utf8").includes("realModules"));
  assert.deepEqual(users.sort(), ["offline.test.mjs", "sharepoint-admin-auth.test.mjs", "sharepoint-site-list-validation.test.mjs"]);
  // Asked for on a developer's computer or a build server, it is an error, not a skipped test.
  const run = spawnSync(process.execPath, ["--input-type=module", "-e", "await import(" + JSON.stringify(new URL("./offline.mjs", import.meta.url).href) + ")"],
    { env: { ...process.env, OFFLINE_REAL_MODULES: os.tmpdir() }, encoding: "utf8" });
  if (!realModules) assert.match(run.stderr, /Tests are offline: a real module outside a container/);
  for (const [name, content] of [["Compiled.dll", ""], ["note.txt", ""]]) {
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), "offline-"));
    fs.writeFileSync(path.join(folder, name), content);
    assert.throws(() => spawnSync("pwsh", ["-File", "x.ps1"], { env: { OFFLINE_TEST_MODULES: folder } }), /Tests are offline/, name);
    fs.rmSync(folder, { recursive: true });
  }
  assert.throws(() => spawnSync("pwsh", ["-File", "x.ps1"], { env: { OFFLINE_TEST_MODULES: path.dirname(process.execPath) } }), /Tests are offline/);
});

test("no test names a tenant that could belong to somebody", () => {
  // Contoso and Fabrikam are Microsoft's own documentation names. Every other name has a hyphen: Microsoft documents
  // letters and digits only for these names.
  for (const name of fs.readdirSync(new URL(".", import.meta.url)).filter(name => name.endsWith(".test.mjs"))) {
    const text = fs.readFileSync(new URL(name, import.meta.url), "utf8");
    for (const [host, tenant] of text.matchAll(/(?<![\w.-])(\w[\w.-]*?)(?:-admin|-my)?(?:\.mail)?\.(?:sharepoint|onmicrosoft)\.(?:com|us)\b/gi)) {
      assert.match(tenant, /^(contoso|fabrikam|.*-.*|a\.b)$/i, name + ": " + host);
    }
  }
});

// offline.ps1 checks commands. What it cannot see must not be in a worker script.
test("no worker script loads a module, starts a program or opens a connection around the guard", () => {
  const sources = fs.readdirSync(new URL("../app/api/m365/", import.meta.url), { recursive: true }).filter(name => name.endsWith(".ts"));
  assert.ok(sources.length > 20);
  for (const name of sources) {
    const text = fs.readFileSync(new URL("../app/api/m365/" + name.replaceAll("\\", "/"), import.meta.url), "utf8");
    assert.doesNotMatch(text, new RegExp([String.raw`\[(System\.)?(Reflection\.)?Assembly\]::`, "LoadFrom\\(", String.raw`\[powershell\]::Create`, "RunspaceFactory",
      "Diagnostics\\.Process", "Net\\.Sockets", "HttpClientHandler", "UseProxy", "NoProxy", "CommandLookupAction", "&\\s*\\(Get-Command", "using module",
      "#requires", "X509Store", "Start-Process", "Start-Job"].join("|"), "i"), name);
  }
});

// A harmless module that looks like an installed one, in a folder like the user's own module folder.
const REAL = "function Get-RealModule { 'REAL-USED' }\n[Console]::WriteLine('REAL-LOADED')\n";
const REFUSED = [97, ""], MISSING = [0, "error"], NOTHING = [0, "0"];
const ROUTES = [
  ["Import-Module Offline.Real -ErrorAction Stop", REFUSED],
  ["Import-Module Offline.Real -RequiredVersion '3.5.0' -Cmdlet @('Get-RealModule') -ErrorAction SilentlyContinue", REFUSED],
  ["Microsoft.PowerShell.Core\\Import-Module Offline.Real", REFUSED],
  ["ipmo Offline.Real", REFUSED],
  ["Import-Module (Join-Path $real 'Offline.Real')", REFUSED],
  ["Microsoft.PowerShell.Core\\Import-Module (Join-Path $real 'Offline.Real\\Offline.Real.psm1')", REFUSED],
  ["Set-Location $real; Import-Module .\\Offline.Real\\Offline.Real.psm1", REFUSED],
  ["Get-Module -ListAvailable (Join-Path $real 'Offline.Real') | Import-Module", REFUSED],
  ["Invoke-Expression 'Import-Module Offline.Real'", REFUSED],
  ["$null = New-Module { Import-Module Offline.Real }", REFUSED],
  ["& $program -NoProfile -Command 'Import-Module Offline.Real'", REFUSED],
  ["Start-Process $program", REFUSED],
  ["$null = Start-Job { 1 }", REFUSED],
  ["Get-RealModule", MISSING],
  ["Offline.Real\\Get-RealModule", MISSING],
  ["[string]@(Get-Command Get-RealModule -ErrorAction SilentlyContinue).Count", NOTHING],
  ["[string]@(Get-Module -ListAvailable -Name Offline.Real, ExchangeOnlineManagement, MicrosoftTeams, PnP.PowerShell).Count", NOTHING],
  // What must keep working: the modules of PowerShell itself, a stand-in, one made in memory, and a test's own function.
  ["Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management -ErrorAction Stop; 'shipped'", [0, "shipped"]],
  ["$PSModuleAutoLoadingPreference = 'None'; Import-Module Offline.StandIn -ErrorAction Stop; Get-StandIn", [0, "stand-in"]],
  ["$made = New-Module { function Get-Made { 'made' } }; Microsoft.PowerShell.Core\\Import-Module $made; Get-Made", [0, "made"]],
  ["function Import-Module { 'own' }; Import-Module Offline.Real", [0, "own"]],
  ["$reached = 'reached'; try { $null = Invoke-WebRequest -Uri 'https://login.microsoftonline.com/' -UseBasicParsing -TimeoutSec 10 } catch { $reached = 'closed' }; $reached", [0, "closed"]],
  ["$env:USERPROFILE + $env:HOME -match 'offline-profile-'", [0, "True"]],
];
for (const shell of realModules ? [realModules.pwsh] : ["powershell.exe", "pwsh.exe"]) {
  test(path.basename(shell) + " loads only its own modules and a test's stand-ins, whatever PSModulePath says",
    { skip: process.platform !== "win32" && !realModules }, async context => {
      const folder = fs.mkdtempSync(path.join(os.tmpdir(), "offline-"));
      const real = path.join(folder, "Documents", "PowerShell", "Modules"), standIns = path.join(folder, "stand-ins");
      for (const [file, text] of [[path.join(real, "Offline.Real", "Offline.Real.psm1"), REAL],
        [path.join(standIns, "Offline.StandIn", "Offline.StandIn.psm1"), "function Get-StandIn { 'stand-in' }\n"]]) {
        fs.mkdirSync(path.dirname(file), { recursive: true });
        fs.writeFileSync(file, text);
      }
      const quote = value => "'" + value.replaceAll("'", "''") + "'";
      const run = async (line, index) => {
        const script = "$real = " + quote(real) + "\n$program = " + quote(shell) + "\n"
          + "$env:PSModulePath = $real + [IO.Path]::PathSeparator + $env:PSModulePath\n" // as the workers do
          + "try {\n" + line.replaceAll("\\Offline.Real", path.sep + "Offline.Real") + "\n} catch { 'error' }\n";
        const args = ["-NoProfile", "-NonInteractive", ...(process.platform === "win32" ? ["-ExecutionPolicy", "Bypass"] : [])];
        const file = path.join(folder, index + ".ps1");
        fs.writeFileSync(file, script);
        // Both ways in which the tests and the collectors start a script.
        const start = index % 2 ? ["-File", file] : ["-EncodedCommand", Buffer.from(script, "utf16le").toString("base64")];
        return new Promise(resolve => execFile(shell, [...args, ...start], { timeout: 60_000, windowsHide: true,
          env: { ...process.env, OFFLINE_TEST_MODULES: standIns } }, (error, stdout, stderr) => resolve({ error, stdout: String(stdout).trim(), stderr: String(stderr) })));
      };
      try {
        const queue = [...ROUTES.entries()];
        const failures = [];
        await Promise.all(Array.from({ length: 4 }, async () => {
          for (let next; (next = queue.shift());) {
            const [index, [line, [code, output]]] = next;
            const result = await run(line, index);
            if (result.error?.code === "ENOENT") { queue.length = 0; return context.skip(shell + " is not installed"); }
            const actual = [result.error ? result.error.code : 0, result.stdout];
            if (actual[0] !== code || actual[1] !== output || (code === 97 && !/Tests are offline: /.test(result.stderr))) failures.push([line, actual, result.stderr.slice(0, 300)]);
          }
        }));
        assert.deepEqual(failures, []);
      } finally { fs.rmSync(folder, { recursive: true, force: true }); }
    });
}

test("a script keeps its input and its exit code behind the guard", { skip: process.platform !== "win32" && !realModules }, () => {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), "offline-"));
  const file = path.join(folder, "check.ps1");
  fs.writeFileSync(file, "Write-Output ('input=' + [Console]::In.ReadToEnd())\nexit 3\n");
  try {
    const run = spawnSync(realModules?.pwsh ?? "powershell.exe", ["-NoProfile", "-NonInteractive", "-File", file].toSpliced(2, 0, ...(realModules ? [] : ["-ExecutionPolicy", "Bypass"])),
      { input: "job", encoding: "utf8", timeout: 60000 });
    assert.deepEqual([run.stdout.trim(), run.status], ["input=job", 3], run.stderr);
  } finally { fs.rmSync(folder, { recursive: true, force: true }); }
});
