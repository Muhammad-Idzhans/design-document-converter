/**
 * Test and Production share one task database. The backend knows which environment it works for and decides on every
 * request; History applies the same rules to its list (python-backend-test/task_manager.py, in_this_environment).
 * tests/document-environment-cases.json keeps both in step.
 */
export type DocumentEnvironment = { name: string; prefix: string; container: string };

const TASK_ID = /^([a-z]{1,8}-)?(?:[0-9a-f]{12}|[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})$/;

/** Asks the backend, so that the frontend needs no setting that could disagree with it. Null when that fails. */
export async function documentEnvironment(signal: AbortSignal): Promise<DocumentEnvironment | null> {
  const secret = process.env.ENTRA_RENDER_SECRET;
  if (!secret || secret.length < 32) return null;
  try {
    const answer = await fetch((process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000") + "/api/environment", {
      headers: { Authorization: "Bearer " + secret }, cache: "no-store", redirect: "error",
      signal: AbortSignal.any([signal, AbortSignal.timeout(60000)]),
    });
    if (!answer.ok) return null;
    const { name, prefix, container } = await answer.json();
    return typeof name === "string" && name && typeof prefix === "string" && typeof container === "string" && container
      ? { name, prefix, container } : null;
  } catch {
    return null;
  }
}

/** The same question for a Microsoft 365 record, by the backend's rule: records from before the environment was written are Test's. */
export function m365RecordHere(here: DocumentEnvironment, record: { environment?: unknown; storage?: unknown }): boolean {
  const environment = record.environment ?? null, storage = record.storage;
  const container = (storage && typeof storage === "object" ? Reflect.get(storage, "container") : null) ?? "";
  return (environment === null ? here.name === "dev" : environment === here.name) && (container === "" || container === here.container);
}

/**
 * "here": the stored facts show that the Design Document or Azure Resources record belongs to this environment.
 * "unproven": its id could belong here, but the facts are missing or contradict each other. Nothing is guessed.
 * "elsewhere": it belongs to another environment.
 */
export function recordEnvironment(here: DocumentEnvironment, id: unknown,
  record: { environment?: unknown; storage?: unknown }): "here" | "unproven" | "elsewhere" {
  const match = typeof id === "string" ? TASK_ID.exec(id) : null;
  const environment = record.environment ?? null;
  if (!match || (match[1] ?? "") !== here.prefix || (typeof environment === "string" && environment !== here.name)) return "elsewhere";
  const storage = record.storage;
  const container = storage && typeof storage === "object" ? Reflect.get(storage, "container") ?? null : null;
  if ((environment !== null && environment !== here.name) || (container !== null && container !== "" && container !== here.container)) return "unproven";
  return here.prefix || environment || container ? "here" : "unproven";
}
