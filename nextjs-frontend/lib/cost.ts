/**
 * cost.ts — Cost resolution for generated documents (Dashboard, History and Review use the same result).
 *
 * - A cost locked by the backend when the document was generated (cost_summary) is always shown as stored.
 * - Older records without a lock are estimated with the fixed rates below. The current Settings are never used, so
 *   saving new prices or a new exchange rate cannot change the cost of an existing document.
 * - Anything else has no cost, with the reason. A missing cost is never shown as zero or guessed.
 */

export interface CostResult {
  costUsd: number;
  costMyr: number;
  exchangeRate: number;
  isLocked: boolean;
  calculatedAt?: string;
  ratesUsed?: Record<string, number>;
  /** Null when an old locked record did not store it. */
  breakdownUsd: { llm: number; vision: number; contentUnderstanding: number } | null;
  /** Usage the locked cost does not include, because it has no confirmed price. */
  notIncluded: string[];
  usedDefaultRates: boolean;
}

/** The rates that applied to records created before costs were locked (GPT-4.1, GPT-4o). USD per 1M tokens / 1k pages. */
export const LEGACY_RATES = {
  visionInput: 2.50, visionOutput: 10.00, llmInput: 2.00, llmCompletion: 8.00, contentUnderstanding: 5.00, exchangeRate: 4.08,
} as const;
const LEGACY_DEPLOYMENTS = ["gpt-4.1", "gpt-4o"];

const isM365 = (record: any) => typeof record?.taskId === "string" && record.taskId.toLowerCase().startsWith("entra-");
/** True when every recorded request used a deployment the legacy rates were for. */
const usedLegacyModels = (metrics: any) => Object.keys(metrics.llm_usage ?? {})
  .every((key) => LEGACY_DEPLOYMENTS.includes(key.replace(/^vision:/, "").toLowerCase()));

export function resolveCost(record: any): CostResult | null {
  if (!record) return null;

  const summary = record.cost_summary;
  if (summary && typeof summary.total_myr === "number") {
    const parts = summary.breakdown_usd;
    return {
      costUsd: Number(summary.total_usd ?? 0),
      costMyr: Number(summary.total_myr),
      exchangeRate: Number(summary.exchange_rate ?? 4.45),
      isLocked: true,
      calculatedAt: summary.calculated_at,
      ratesUsed: summary.rates_used,
      breakdownUsd: parts ? { llm: Number(parts.llm ?? 0), vision: Number(parts.vision ?? 0),
        contentUnderstanding: Number(parts.content_understanding ?? 0) } : null,
      notIncluded: Array.isArray(summary.not_included) ? summary.not_included.map(String) : [],
      usedDefaultRates: summary.settings_source === "built-in defaults",
    };
  }

  const metrics = record.cost_metrics;
  if (record.cost_lock_skipped || isM365(record) || !metrics || !usedLegacyModels(metrics)) return null;

  const breakdownUsd = {
    llm: ((metrics.llm_tokens_prompt || 0) * LEGACY_RATES.llmInput
      + (metrics.llm_tokens_completion || 0) * LEGACY_RATES.llmCompletion) / 1_000_000,
    vision: ((metrics.vision_tokens_prompt || 0) * LEGACY_RATES.visionInput
      + (metrics.vision_tokens_completion || 0) * LEGACY_RATES.visionOutput) / 1_000_000,
    contentUnderstanding: (metrics.content_understanding_pages || 0) * LEGACY_RATES.contentUnderstanding / 1_000,
  };
  const costUsd = breakdownUsd.llm + breakdownUsd.vision + breakdownUsd.contentUnderstanding;
  return { costUsd, costMyr: costUsd * LEGACY_RATES.exchangeRate, exchangeRate: LEGACY_RATES.exchangeRate, isLocked: false,
    breakdownUsd, notIncluded: [], usedDefaultRates: false };
}

/** One sentence on how the cost was calculated, or why there is none. */
export function costNote(record: any): string {
  const cost = resolveCost(record);
  if (cost) {
    const rate = `1 USD = RM ${cost.exchangeRate.toFixed(2)}`;
    if (!cost.isLocked) return `Estimated for an older document with fixed rates: ${rate}`;
    return [`Rate locked at ${rate}`,
      cost.usedDefaultRates && "The saved Settings could not be read, so the built-in rates were used",
      cost.notIncluded.length > 0 && `Not included: ${cost.notIncluded.join(", ")}`].filter(Boolean).join(". ");
  }
  if (record?.cost_lock_skipped) return `No confirmed price: ${record.cost_lock_skipped}`;
  if (!["completed", "failed"].includes(record?.status)) return "The cost is calculated when generation finishes";
  return record?.cost_metrics ? "The cost was not locked, because its price could not be confirmed" : "No usage was recorded";
}
