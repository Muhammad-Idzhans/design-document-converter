"use client";

import { useEffect, useRef, useState } from "react";
import { Button } from "antd";

type DiagnosticResult = Record<string, unknown>;

export function diagnosticSummary(value: DiagnosticResult | null): "Ready" | "Completed" | "Empty" | "Error" {
  if (!value) return "Ready";
  if (typeof value.detail === "string" || value.tokenValidation !== "passed") return "Error";
  const commands = value.commands;
  if (!commands || typeof commands !== "object" || Array.isArray(commands)) return "Error";
  const outcomes = Object.values(commands as Record<string, unknown>);
  if (!outcomes.length) return "Error";
  const statuses = outcomes.map(item => item && typeof item === "object" && !Array.isArray(item)
    ? (item as Record<string, unknown>).status : undefined);
  if (statuses.some(status => !["empty", "sample_captured", "sample_limit_reached_total_unknown"].includes(String(status)))) return "Error";
  if (outcomes.some(item => {
    const assignment = (item as Record<string, unknown>).assignments;
    if (!assignment || typeof assignment !== "object" || Array.isArray(assignment)) return false;
    return !["empty", "sample_captured", "sample_limit_reached_total_unknown", "not_applicable_empty_source"]
      .includes(String((assignment as Record<string, unknown>).status));
  })) return "Error";
  if (statuses.every(status => status === "empty")) return "Empty";
  return "Completed";
}

// Alert Policies diagnostic outcome: an error unless the verified session, confirmed cleanup and a completed read agree.
export function alertPolicySummary(value: DiagnosticResult | null): "Ready" | "Completed" | "Empty" | "Error" {
  if (!value) return "Ready";
  if (typeof value.detail === "string" || value.connection !== "accepted" || value.sessionIdentity !== "verified"
    || value.cleanup !== "confirmed" || value.limitExceeded === true) return "Error";
  return value.execution === "empty" ? "Empty" : value.execution === "captured" ? "Completed" : "Error";
}

// Groups property diagnostic outcome: Completed only when the verified Exchange session closed cleanly, every command
// completed and the Graph read returned counts.
export function groupPropertySummary(value: DiagnosticResult | null): "Ready" | "Completed" | "Empty" | "Error" {
  if (!value) return "Ready";
  const object = (item: unknown) => item && typeof item === "object" && !Array.isArray(item)
    ? item as Record<string, unknown> : null;
  const exchange = object(value.exchange);
  const graph = object(value.graph);
  if (typeof value.detail === "string" || !exchange || !graph || typeof exchange.detail === "string"
    || typeof graph.detail === "string" || exchange.connection !== "accepted" || exchange.sessionIdentity !== "verified"
    || exchange.cleanup !== "confirmed" || exchange.stage !== "complete") return "Error";
  const executions = Object.values(object(exchange.commands) ?? {}).map(item => object(item)?.execution);
  if (executions.length !== 3 || executions.some(item => item !== "captured" && item !== "empty")) return "Error";
  return executions.every(item => item === "empty") && graph.count === 0 ? "Empty" : "Completed";
}

// Purview Property Diagnostic outcome: Completed only when every one of the four reads ran in the diagnostic mode on a
// verified session with confirmed cleanup and completed; a sanitized failure (detail/diagnostic) is an Error.
export function purviewPropertySummary(value: DiagnosticResult | null): "Ready" | "Completed" | "Empty" | "Error" {
  if (!value) return "Ready";
  const object = (item: unknown) => item && typeof item === "object" && !Array.isArray(item)
    ? item as Record<string, unknown> : null;
  if (typeof value.detail === "string" || value.tokenValidation !== "passed"
    || value.detailMode !== "property_diagnostic") return "Error";
  const outcomes = Object.values(object(value.commands) ?? {}).map(object);
  if (outcomes.length !== 4 || outcomes.some(item => !item || item.connection !== "accepted"
    || item.sessionIdentity !== "verified" || item.cleanup !== "confirmed" || item.stage !== "complete"
    || !["captured", "empty"].includes(String(item.execution)))) return "Error";
  return outcomes.every(item => item?.execution === "empty") ? "Empty" : "Completed";
}

// Reused by the Alert Policies diagnostic; the defaults keep the Intune panel unchanged.
export default function IntuneDiagnosticPanel({ runDiagnostic, title = "Intune Diagnostic",
  description = "Runs the approved bounded read only when clicked. Normal Intune generation remains disabled.",
  summarize = diagnosticSummary }: { runDiagnostic: () => Promise<unknown>; title?: string; description?: string;
  summarize?: (value: DiagnosticResult | null) => string }) {
  const [result, setResult] = useState<DiagnosticResult | null>(null);
  const [running, setRunning] = useState(false);
  const [copied, setCopied] = useState(false);
  const active = useRef(false);
  const mounted = useRef(true);
  useEffect(() => {
    mounted.current = true;
    return () => { mounted.current = false; };
  }, []);

  const run = async () => {
    if (active.current) return;
    active.current = true;
    setRunning(true);
    setResult(null);
    setCopied(false);
    try {
      const response = await runDiagnostic();
      if (mounted.current) setResult(response && typeof response === "object" && !Array.isArray(response)
        ? response as DiagnosticResult : { detail: "The diagnostic returned an invalid response." });
    } catch {
      if (mounted.current) setResult({ detail: "The diagnostic could not complete." });
    } finally {
      active.current = false;
      if (mounted.current) setRunning(false);
    }
  };

  const copy = async () => {
    if (!result) return;
    try {
      await navigator.clipboard.writeText(JSON.stringify(result, null, 2));
      if (mounted.current) setCopied(true);
    } catch { if (mounted.current) setCopied(false); }
  };

  const clear = () => { setResult(null); setCopied(false); };
  const summary = summarize(result);

  return <section className="w-100 mb-4 bg-white border rounded p-3 shadow-sm" style={{ maxWidth: 720 }}
    aria-label={title}>
    <div className="d-flex justify-content-between align-items-center gap-2 flex-wrap">
      <div>
        <h6 className="fw-semibold mb-1">{title} <span className="text-muted fw-normal">(local development)</span></h6>
        <p className="small text-muted mb-0">{description}</p>
      </div>
      <span className="small" role="status">{running ? "Running" : summary}</span>
    </div>
    <div className="d-flex gap-2 mt-3 flex-wrap">
      <Button type="primary" onClick={run} loading={running} disabled={running}>Run Diagnostic</Button>
      <Button onClick={copy} disabled={!result || running}>Copy JSON</Button>
      <Button onClick={clear} disabled={!result || running}>Clear</Button>
      {copied && <span className="small text-success align-self-center">Copied</span>}
    </div>
    {result && <pre className="mt-3 mb-0 p-3 border rounded bg-light" aria-label={`Sanitized ${title} JSON`}
      style={{ maxHeight: 360, overflow: "auto", whiteSpace: "pre-wrap", overflowWrap: "anywhere", fontSize: 12 }}>
      {JSON.stringify(result, null, 2)}
    </pre>}
  </section>;
}
