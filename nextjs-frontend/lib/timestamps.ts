/**
 * timestamps.ts — Reads the createdAt values stored with generation records.
 *
 * The document types store the same field in two shapes:
 * - Azure Resources and Design Document: UTC with no zone marker, e.g. 2026-12-22T10:00:00.123456
 * - Microsoft 365: UTC with an explicit offset, e.g. 2026-12-22T10:00:00.123456+00:00
 * A browser reads a value with no zone marker as LOCAL time, so the first shape showed the UTC clock time
 * (8 hours early in Malaysia) and sorted hours away from its real position. A value with no zone marker is
 * therefore read as UTC here, and a value that carries Z or an offset is used exactly as stored.
 *
 * The result is one real instant. Callers convert it to browser-local time exactly once, when they format it
 * (dayjs(instant).format(...)). No offset is hardcoded, so the display follows the viewer's own time zone.
 */

// date, time, optional fraction, optional zone (Z, +HH:MM, +HHMM or +HH). Anything else is not a stored timestamp.
const STORED_TIMESTAMP = /^(\d{4}-\d{2}-\d{2})[T ](\d{2}:\d{2}(?::\d{2})?)(?:\.(\d+))?(?:Z|([+-])(\d{2})(?::?(\d{2}))?)?$/i;
const DATE_ONLY = /^\d{4}-\d{2}-\d{2}$/;

/** The instant a stored createdAt value refers to, or null when it is missing or not a recognisable timestamp. */
export function parseStoredTimestamp(value: unknown): Date | null {
  if (typeof value !== "string") return null;
  const text = value.trim();
  let normalised: string;
  const parts = STORED_TIMESTAMP.exec(text);
  if (parts) {
    const [, date, time, fraction, sign, hours, minutes] = parts;
    // Three fractional digits and a colon in the offset are the forms every browser engine accepts.
    // No zone marker (the Azure and Design shape) means UTC; Z and explicit offsets are kept as stored.
    const millis = fraction ? `.${fraction.padEnd(3, "0").slice(0, 3)}` : "";
    const zone = sign ? `${sign}${hours}:${minutes ?? "00"}` : "Z";
    normalised = `${date}T${time}${millis}${zone}`;
  } else if (DATE_ONLY.test(text)) {
    normalised = text;
  } else {
    return null;
  }
  const instant = new Date(normalised);
  return Number.isNaN(instant.getTime()) ? null : instant;
}

/** Milliseconds since the epoch for sorting. A missing or invalid value is 0, so it sorts last when newest-first. */
export function storedTimestampMs(value: unknown): number {
  return parseStoredTimestamp(value)?.getTime() ?? 0;
}
