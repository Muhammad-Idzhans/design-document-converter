// Imported first by every test: tests use synthetic data only and never reach a real tenant. Network connections other than
// to this computer are refused, and the only programs a test can start are Node.js and PowerShell behind offline.ps1.
// Real settings, environment files and the user's profile stay out of reach. This guards against mistakes, not against
// code that means to get around it: there is no firewall rule, so a real Microsoft 365 module runs only in a container.
import child from "node:child_process";
import dgram from "node:dgram";
import dns from "node:dns";
import fs from "node:fs";
import { syncBuiltinESMExports } from "node:module";
import net from "node:net";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const GUARD = fileURLToPath(new URL("./offline.ps1", import.meta.url));
const refuse = what => { throw new Error("Tests are offline: " + what + " was refused."); };
// A Node.js program that a test starts. Its environment is left alone, because tests check what reached it.
const isChild = import.meta.url.endsWith("?child");

const PRIVATE = /SECRET|TOKEN|PASSW|CREDENTIAL|THUMBPRINT|CONNECTION_?STRING|API_?KEY|_KEY(_|$)|^(AZURE|COSMOS|OPENAI|AGENT|ENTRA|INTUNE|EXCHANGE|DEFENDER|PURVIEW|ALERT_POLICY|SHAREPOINT|TEAMS|M365|NEXTAUTH|NEXT_PUBLIC|MSAL|MSI|IDENTITY)_/i;
if (!isChild) for (const name of Object.keys(process.env)) if (PRIVATE.test(name)) delete process.env[name];

const ENV_FILE = /^\.env(\.(?!example$).+)?$/i;
for (const library of [fs, fs.promises]) {
  for (const name of ["readFile", "readFileSync", "open", "openSync", "createReadStream", "copyFile", "copyFileSync"]) {
    const read = library[name];
    if (read) library[name] = (file, ...rest) => ENV_FILE.test(path.basename(file instanceof URL ? fileURLToPath(file) : String(file)))
      ? refuse("reading an environment file") : read.call(library, file, ...rest);
  }
}

const local = host => !host || ["localhost", "127.0.0.1", "::1"].includes(host);
const connect = net.Socket.prototype.connect;
net.Socket.prototype.connect = function (...args) {
  const target = Array.isArray(args[0]) ? args[0][0] : args[0];
  const host = typeof target === "object" ? target.host : typeof args[1] === "string" ? args[1] : undefined;
  if (!local(host)) refuse("a connection to " + host);
  return connect.apply(this, args);
};
dgram.Socket.prototype.send = dgram.Socket.prototype.connect = () => refuse("a UDP message");
for (const library of [dns, dns.promises, dns.Resolver.prototype, dns.promises.Resolver.prototype]) {
  for (const name of Object.getOwnPropertyNames(library)) {
    if (/^(lookup|resolve|reverse)/.test(name)) {
      const request = library[name];
      library[name] = function (host, ...rest) {
        return local(host) ? request.call(this, host, ...rest) : refuse("a DNS request for " + host);
      };
    }
  }
}

/**
 * The pinned Microsoft 365 modules, for the few tests that check a real one. Only in a Linux container without a network
 * (OFFLINE_REAL_MODULES names the unpacked runtime archive); anywhere else those tests are skipped, or refused if asked for.
 */
export const realModules = (() => {
  const folder = process.env.OFFLINE_REAL_MODULES;
  if (!folder) return null;
  if (process.platform !== "linux" || Object.values(os.networkInterfaces()).flat().some(address => !address.internal)) {
    refuse("a real module outside a container without a network");
  }
  return { pwsh: path.join(folder, "pwsh", "pwsh"), modules: path.join(folder, "modules") };
})();

// A test's own stand-in modules: scripts in the temporary folder, never an installed module.
function checkStandIns(folder) {
  if (realModules && folder === realModules.modules) return;
  const relative = path.relative(fs.realpathSync.native(os.tmpdir()), fs.realpathSync.native(folder));
  if (!relative || relative.startsWith("..") || path.isAbsolute(relative)) refuse("a module folder outside the temporary folder");
  if (fs.readdirSync(folder, { recursive: true }).some(name => !/\.ps(m1|d1|1)$/i.test(name) && !fs.statSync(path.join(folder, name)).isDirectory())) {
    refuse("a module folder with anything but scripts");
  }
}

// PowerShell gets an empty profile instead of the user's, so that no token cache or installed module is found there.
let profile;
function guardedEnvironment(given) {
  const env = { ...given ?? process.env };
  const value = name => env[Object.keys(env).find(key => key.toUpperCase() === name)];
  if (value("OFFLINE_TEST_MODULES")) checkStandIns(value("OFFLINE_TEST_MODULES"));
  if (!profile) {
    profile = fs.mkdtempSync(path.join(os.tmpdir(), "offline-profile-"));
    fs.mkdirSync(path.join(profile, "Documents")); // Linux reports no such folder when it does not exist
    process.once("exit", () => { try { fs.rmSync(profile, { recursive: true, force: true }); } catch { /* still in use */ } });
  }
  for (const name of Object.keys(env)) {
    const folder = { USERPROFILE: "", HOME: "", APPDATA: "AppData/Roaming", LOCALAPPDATA: "AppData/Local" }[name.toUpperCase()];
    if (folder === undefined || env[name] !== process.env[name]) continue; // a folder chosen by the test stays
    env[name] = path.join(profile, folder);
    fs.mkdirSync(env[name], { recursive: true });
  }
  // PowerShell's index of the modules it ships with. Shared, because building it takes seconds.
  env.PSModuleAnalysisCachePath = path.join(os.tmpdir(), "offline-module-index");
  return env;
}

function guarded(file, args) {
  if (file === process.execPath) return ["--import", new URL("./offline.mjs?child", import.meta.url).href, ...args];
  if (!/^(powershell|pwsh)(\.exe)?$/i.test(path.win32.basename(String(file)))) refuse("starting " + file);
  const script = args.indexOf("-File");
  if (script >= 0) return [...args.slice(0, script), "-File", GUARD, ...args.slice(script + 1)];
  const load = `. ([ScriptBlock]::Create([IO.File]::ReadAllText('${GUARD.replaceAll("'", "''")}')))\n`;
  const at = args.findIndex(value => value === "-Command" || value === "-EncodedCommand") + 1;
  if (!at) refuse("starting PowerShell without a script or command");
  const command = args[at - 1] === "-Command" ? load + args[at]
    : Buffer.from(load + Buffer.from(args[at], "base64").toString("utf16le"), "utf16le").toString("base64");
  return [...args.slice(0, at), command, ...args.slice(at + 1)];
}
for (const name of ["execFile", "execFileSync", "spawn", "spawnSync"]) {
  const start = child[name];
  child[name] = (file, args, ...rest) => {
    if (!Array.isArray(args)) refuse("starting a program without arguments");
    const command = guarded(file, args);
    if (file !== process.execPath) {
      const options = rest[0] && typeof rest[0] === "object" ? rest.shift() : {};
      if (options.shell) refuse("a shell command");
      rest.unshift({ ...options, env: guardedEnvironment(options.env) });
    } else if (rest[0]?.shell) refuse("a shell command");
    return start(file, command, ...rest);
  };
}
child.exec = child.execSync = child.fork = () => refuse("a shell command");
syncBuiltinESMExports();
