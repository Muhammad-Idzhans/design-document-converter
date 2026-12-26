/**
 * PowerShell for the collectors on the Azure Test frontend (Linux). The deployment package holds PowerShell and the pinned
 * modules in one archive, named after its SHA-256. It is checked and unpacked once to the container's own disk.
 * The plan is shared with Production, so workers run one at a time and do not start when memory is low.
 */
import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { createReadStream } from "node:fs";
import { mkdir, mkdtemp, readdir, rename, rm } from "node:fs/promises";
import { freemem, tmpdir } from "node:os";
import { join } from "node:path";
import { promisify } from "node:util";

const ARCHIVE = /^m365-runtime-([0-9a-f]{64})\.tar\.gz$/;
const MIN_FREE_MEMORY = 400 * 1024 * 1024;

export class HostedWorkerError extends Error {
  constructor(readonly reason: "runtime-unavailable" | "low-memory") {
    super(reason === "low-memory" ? "The server is low on memory. Nothing was collected. Try again later."
      : "The PowerShell runtime is not available on this server. Nothing was collected.");
  }
}

export type HostedShell = {
  executable: string;
  /** The fixed arguments for a script given as base64 UTF-16LE. */
  args: (encodedScript: string) => string[];
  /** Spread into the execFile options: a reduced environment without application settings, a private folder, a hard stop. */
  options: { env: NodeJS.ProcessEnv; cwd: string; killSignal: "SIGKILL" };
};

type State = { last: Promise<unknown>; runtime?: Promise<string> };
const STATE = Symbol.for("document-generator.m365-hosted-worker");
function state(): State {
  const processWide = globalThis as unknown as Record<symbol, State | undefined>;
  return processWide[STATE] ??= { last: Promise.resolve() };
}

async function unpackRuntime() {
  const archive = (await readdir(process.cwd())).map(name => ARCHIVE.exec(name)).filter(match => match !== null);
  if (archive.length !== 1) throw new Error("archive");
  const [name, expected] = archive[0];
  const target = join(tmpdir(), `m365-runtime-${expected.slice(0, 16)}`);
  const ready = async () => (await readdir(target).catch((): string[] => [])).includes("pwsh");
  if (await ready()) return target;
  const hash = createHash("sha256");
  for await (const chunk of createReadStream(name)) hash.update(chunk as Buffer);
  if (hash.digest("hex") !== expected) throw new Error("checksum");
  const partial = await mkdtemp(join(tmpdir(), "m365-unpack-"));
  try {
    // Like the workers, tar gets no application settings.
    await promisify(execFile)("tar", ["-xzf", join(process.cwd(), name), "-C", partial],
      { timeout: 180_000, env: { NODE_ENV: "production", PATH: "/usr/bin:/bin" } });
    await rename(partial, target);
  } finally {
    await rm(partial, { recursive: true, force: true });
  }
  return target;
}

async function runtimeFolder() {
  const shared = state();
  try {
    // Once per start: which archive is in use. The README lists the module versions of each archive.
    return await (shared.runtime ??= unpackRuntime().then(root => {
      console.warn(`[m365-runtime] ${JSON.stringify({ outcome: "ready", archive: root.slice(-16) })}`);
      return root;
    }));
  } catch (cause) {
    shared.runtime = undefined;
    console.warn(`[m365-runtime] ${JSON.stringify({ outcome: "unavailable",
      reason: cause instanceof Error && ["archive", "checksum"].includes(cause.message) ? cause.message : "unpack" })}`);
    throw new HostedWorkerError("runtime-unavailable");
  }
}

/** Waits for its turn, then runs one worker. The worker's private folder is removed afterwards, also after a failure. */
export async function withHostedPowerShell<T>(run: (shell: HostedShell) => Promise<T>, signal?: AbortSignal): Promise<T> {
  const shared = state();
  const turn = shared.last;
  let release = () => {};
  shared.last = new Promise<void>(resolve => { release = resolve; });
  let home: string | undefined;
  try {
    await turn;
    signal?.throwIfAborted();
    const root = await runtimeFolder();
    signal?.throwIfAborted();
    if (freemem() < MIN_FREE_MEMORY) {
      console.warn(`[m365-runtime] ${JSON.stringify({ outcome: "low-memory", freeMb: Math.round(freemem() / 1048576) })}`);
      throw new HostedWorkerError("low-memory");
    }
    home = await mkdtemp(join(tmpdir(), "m365-worker-"));
    // The Teams and SharePoint modules look up the user's Documents folder, which does not exist by default on Linux.
    await mkdir(join(home, "Documents"));
    return await run({
      executable: join(root, "pwsh", "pwsh"),
      args: encodedScript => ["-NoLogo", "-NoProfile", "-NonInteractive", "-EncodedCommand", encodedScript],
      options: { cwd: home, killSignal: "SIGKILL", env: { NODE_ENV: "production", HOME: home, TMPDIR: home,
        PATH: "/usr/bin:/bin", LANG: "C.UTF-8", PSModulePath: join(root, "modules"),
        POWERSHELL_TELEMETRY_OPTOUT: "1", POWERSHELL_UPDATECHECK: "Off",
        PNPPOWERSHELL_UPDATECHECK: "Off", PNPPOWERSHELL_DISABLETELEMETRY: "true" } },
    });
  } finally {
    // The next worker always gets a new folder. One that cannot be removed is reported, not ignored.
    if (home) await rm(home, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }).catch(() => {
      console.warn(`[m365-runtime] ${JSON.stringify({ outcome: "cleanup-failed" })}`);
    });
    release();
  }
}
