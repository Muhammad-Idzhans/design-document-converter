import { Resolver } from "node:dns/promises";
import { BlockList, isIP } from "node:net";

// Read-only public DNS observations for the Entra "Domain" section: MX on each eligible domain and the DMARC TXT
// record at _dmarc.<domain>. Only domain names are sent, and only to public DNS resolvers, never to the host's own
// (possibly internal) DNS servers. No token, credential or other tenant data is involved, and nothing is written.
// Off unless the server enables it.
export const DNS_LIMITS = { domains: 50, records: 20, recordLength: 1000, timeoutMs: 2500, budgetMs: 20000, concurrency: 10 };
// Public resolvers used when ENTRA_DNS_RESOLVERS is not set: Cloudflare and Google public DNS.
export const DEFAULT_DNS_RESOLVERS = ["1.1.1.1", "8.8.8.8"];
const DOMAIN = /^[a-z0-9](?:[a-z0-9.-]{0,251}[a-z0-9])?$/i;
const LABEL = /^(?!-)[a-z0-9-]{1,63}(?<!-)$/;
const TOP_LEVEL = /^(?:[a-z]{2,63}|xn--[a-z0-9-]{1,59})$/;
// Special-use, reserved and private-use names that public DNS does not serve (RFC 2606, 6761, 6762, 7686, 8375,
// 9476 and the ICANN-reserved .internal), plus suffixes commonly used for internal networks.
const PRIVATE_SUFFIXES = ["local", "localhost", "localdomain", "internal", "intranet", "private", "lan", "corp", "home",
  "home.arpa", "arpa", "test", "example", "invalid", "onion", "alt"];
// Addresses that are not public resolvers: private, loopback, link-local, shared, documentation, multicast, reserved
// and IPv4-mapped. One list per family, because an IPv6 ::ffff:0:0/96 entry would also match every IPv4 address.
const NON_PUBLIC = { ipv4: new BlockList(), ipv6: new BlockList() };
for (const [address, prefix] of [["0.0.0.0", 8], ["10.0.0.0", 8], ["100.64.0.0", 10], ["127.0.0.0", 8],
  ["169.254.0.0", 16], ["172.16.0.0", 12], ["192.0.0.0", 24], ["192.0.2.0", 24], ["192.168.0.0", 16],
  ["198.18.0.0", 15], ["198.51.100.0", 24], ["203.0.113.0", 24], ["224.0.0.0", 4], ["240.0.0.0", 4]] as const) {
  NON_PUBLIC.ipv4.addSubnet(address, prefix, "ipv4");
}
for (const [address, prefix] of [["::", 128], ["::1", 128], ["::ffff:0:0", 96], ["64:ff9b::", 96], ["100::", 64],
  ["2001:db8::", 32], ["fc00::", 7], ["fe80::", 10], ["ff00::", 8]] as const) {
  NON_PUBLIC.ipv6.addSubnet(address, prefix, "ipv6");
}
// Resolver error codes. A missing record (ENODATA) and a missing name (ENOTFOUND, NXDOMAIN) are confirmed answers;
// the rest are failures. ECANCELLED only occurs when the overall lookup budget is spent.
const FAILURES: Record<string, string> = { ENODATA: "missing", ENOTFOUND: "nxdomain", ETIMEOUT: "timeout",
  ECANCELLED: "timeout", EREFUSED: "refused", ESERVFAIL: "servfail" };
const DMARC_RECORD = /^[vV]\s*=\s*DMARC1\s*(?:;|$)/;
const DMARC_LIKE = /^\s*v\s*=\s*dmarc/i;

type DnsResolver = Pick<Resolver, "resolveMx" | "resolveTxt" | "cancel">;
type Lookup<T> = { status: string; records: T[] };

export function publicDnsLookupEnabled() {
  return process.env.ENTRA_DNS_LOOKUP_ENABLED === "1";
}

// The approved public resolvers: ENTRA_DNS_RESOLVERS (one or two public IP addresses, comma separated) or the
// defaults. Null when the setting names anything else, so a misconfiguration never falls back to the host resolver.
export function publicDnsResolvers(): string[] | null {
  const raw = process.env.ENTRA_DNS_RESOLVERS;
  if (raw === undefined || !raw.trim()) return [...DEFAULT_DNS_RESOLVERS];
  const servers = raw.split(",").map(server => server.trim());
  const valid = servers.length <= 2 && new Set(servers).size === servers.length && servers.every(server => {
    const family = isIP(server);
    const type = family === 4 ? "ipv4" : "ipv6";
    return family !== 0 && !NON_PUBLIC[type].check(server, type);
  });
  return valid ? servers : null;
}

// The lowercase name when it can exist in public DNS: at least two labels, valid label syntax, an alphabetic or IDN
// top-level label (so no IP address), and no special-use, reserved or internal suffix. Otherwise null.
export function publicDomainName(value: unknown): string | null {
  if (typeof value !== "string" || value.length > 253) return null;
  const name = value.toLowerCase();
  const labels = name.split(".");
  if (labels.length < 2 || !labels.every(label => LABEL.test(label)) || !TOP_LEVEL.test(labels[labels.length - 1])) {
    return null;
  }
  return PRIVATE_SUFFIXES.some(suffix => name === suffix || name.endsWith("." + suffix)) ? null : name;
}

// Verified public domain names (custom and *.onmicrosoft.com) from the collected snapshot, or null when the Domain
// category is not selected. Unverified domains and names that cannot exist in public DNS are never looked up. The
// snapshot comes from the signed-in browser session, so these rules limit what is queried; they do not prove that
// the tenant owns the domain.
export function eligibleDnsDomains(selected: unknown, snapshot: unknown): string[] | null {
  if (!Array.isArray(selected) || !selected.some(key => key === "domains" || (typeof key === "string" && key.startsWith("domains/")))) {
    return null;
  }
  const rows = (snapshot as { rows?: unknown })?.rows;
  if (!Array.isArray(rows)) return [];
  const domains = rows.flatMap(row => {
    const data = row?.category === "domains" && row?.result?.status === "captured" ? row.result.data : null;
    const name = data?.isVerified === true ? publicDomainName(data?.id) : null;
    return name ? [name] : [];
  });
  return [...new Set(domains)].slice(0, DNS_LIMITS.domains);
}

function failure(cause: unknown) {
  const code = (cause as { code?: unknown })?.code;
  return typeof code === "string" && FAILURES[code] || "lookup_failed";
}

// The requested policy (none, quarantine or reject) of a DMARC record, or null when the record has no single valid
// p= tag or a malformed tag. Nothing is inferred for an invalid record.
export function dmarcPolicy(record: string): string | null {
  if (!DMARC_RECORD.test(record)) return null;
  const tags = new Map<string, string>();
  for (const part of record.split(";").map(item => item.trim()).filter(Boolean)) {
    const tag = /^([a-z][a-z0-9_]*)\s*=\s*(.*)$/i.exec(part);
    if (!tag || tags.has(tag[1].toLowerCase())) return null;
    tags.set(tag[1].toLowerCase(), tag[2].trim());
  }
  const policy = tags.get("p")?.toLowerCase();
  return policy === "none" || policy === "quarantine" || policy === "reject" ? policy : null;
}

async function lookupMx(resolver: DnsResolver, domain: string): Promise<Lookup<{ priority: number; exchange: string }>> {
  try {
    const records = (await resolver.resolveMx(domain))
      .filter(record => Number.isInteger(record.priority) && (record.exchange === "" || DOMAIN.test(record.exchange)))
      .sort((a, b) => a.priority - b.priority).slice(0, DNS_LIMITS.records)
      .map(record => ({ priority: record.priority, exchange: record.exchange.toLowerCase() }));
    if (!records.length) return { status: "missing", records: [] };
    // RFC 7505 null MX: a single record with an empty exchange declares that the domain accepts no email.
    return { status: records.length === 1 && records[0].exchange === "" ? "null_mx" : "found", records };
  } catch (cause) {
    return { status: failure(cause), records: [] };
  }
}

async function lookupDmarc(resolver: DnsResolver, domain: string): Promise<Lookup<string>> {
  try {
    // A TXT record may be split into several strings; they form one value, joined without separators (RFC 7489 6.6.3).
    const values = (await resolver.resolveTxt(`_dmarc.${domain}`)).map(chunks => chunks.join(""));
    const records = values.filter(value => DMARC_RECORD.test(value));
    // Records that resemble DMARC but do not start with "v=DMARC1" are kept and reported as invalid.
    const kept = (records.length ? records : values.filter(value => DMARC_LIKE.test(value)))
      .slice(0, DNS_LIMITS.records).map(value => value.slice(0, DNS_LIMITS.recordLength));
    // RFC 7489 6.6.3: receivers apply no DMARC policy when more than one DMARC record is published.
    const status = !kept.length ? "missing" : records.length > 1 ? "multiple"
      : records.length === 1 && dmarcPolicy(records[0]) ? "found" : "invalid";
    return { status, records: kept };
  } catch (cause) {
    // A missing _dmarc name (NXDOMAIN) is the usual answer when no DMARC record is published.
    const status = failure(cause);
    return { status: status === "nxdomain" ? "missing" : status, records: [] };
  }
}

export function publicResolver(servers: string[]): DnsResolver {
  const resolver = new Resolver({ timeout: DNS_LIMITS.timeoutMs, tries: 1 });
  resolver.setServers(servers);
  return resolver;
}

export async function lookupPublicDns(domains: string[], servers: string[], resolver: DnsResolver = publicResolver(servers)) {
  const capturedAt = new Date().toISOString();
  // Pending queries end as timeout (ECANCELLED) once the overall budget is spent.
  let expired = false;
  const budget = setTimeout(() => { expired = true; resolver.cancel(); }, DNS_LIMITS.budgetMs);
  const results: { domain: string; mx: Lookup<{ priority: number; exchange: string }>; dmarc: Lookup<string> }[] = [];
  try {
    const queue = domains.slice(0, DNS_LIMITS.domains);
    for (let start = 0; start < queue.length; start += DNS_LIMITS.concurrency) {
      results.push(...await Promise.all(queue.slice(start, start + DNS_LIMITS.concurrency).map(async domain => {
        if (expired) {
          return { domain, mx: { status: "timeout", records: [] }, dmarc: { status: "timeout", records: [] } };
        }
        const [mx, dmarc] = await Promise.all([lookupMx(resolver, domain), lookupDmarc(resolver, domain)]);
        return { domain, mx, dmarc };
      })));
    }
  } finally {
    clearTimeout(budget);
  }
  return { capturedAt, resolvers: [...servers], domains: results };
}
