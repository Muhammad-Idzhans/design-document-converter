"""Model-specific cost calculation and locking (pricing.py, model_pricing.json, task_manager, entra_api.lock_entra_cost).

Synthetic fixtures and mocked usage only: no network, no database. Legacy configurations (gpt-4.1 / gpt-4o and records
without per-deployment usage) must be calculated exactly as before.
"""
import test_offline  # noqa: F401  (first: keeps tests offline)
import json
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path
from unittest.mock import Mock, patch

ENV = {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
       "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": "", "AGENT_ASSISTANT_ID": "", "ENTRA_RENDER_SECRET": ""}
with patch.dict("os.environ", ENV):
    import chat_request
    import entra_api
    import pricing
    import task_manager

SETTINGS = {"llmInput": 2.0, "llmCompletion": 8.0, "exchangeRate": 4.45, "visionInput": 2.5, "visionOutput": 10.0,
            "contentUnderstanding": 5.0}
ATTESTED = {**SETTINGS, "llmDeployment": "gpt-4.1", "llmBillingMode": "standard-token"}
LEGACY_KEYS = {"total_usd", "total_myr", "exchange_rate", "breakdown_usd", "rates_used", "calculated_at"}
DEC = datetime(2026, 12, 22, 9, 0, tzinfo=timezone.utc)

# The confirmed prices (USD per 1M tokens, Global Standard): input, cached input, cache write, output.
CONFIRMED = {
    "gpt-5.6-luna": {"short": (0.20, 0.02, 0.25, 1.20), "long": (0.40, 0.04, 0.50, 1.80)},
    "gpt-5.6-terra": {"short": (2.00, 0.20, 2.50, 12.00), "long": (4.00, 0.40, 5.00, 18.00)},
}
SOL_PROMOTION = {"short": (4.00, 0.40, 5.00, 20.00), "long": (8.00, 0.80, 10.00, 30.00)}
SOL_LIST = {"short": (5.00, 0.50, 6.25, 30.00)}


def bucket(prompt, completion, cached=0, written=0, reasoning=0, requests=1):
    return {"requests": requests, "prompt_tokens": prompt, "cached_tokens": cached, "cache_write_tokens": written,
            "completion_tokens": completion, "reasoning_tokens": reasoning}


def metrics(prompt, completion, usage=None, **extra):
    result = {"llm_tokens_prompt": prompt, "llm_tokens_completion": completion, **extra}
    if usage is not None:
        result["llm_usage"] = usage
    return result


class Base(unittest.TestCase):
    def setUp(self):
        pricing._model_pricing_cache.clear()
        self.addCleanup(pricing._model_pricing_cache.clear)


class PricingFile(Base):
    def test_the_configured_rates_are_the_confirmed_rates(self):
        loaded = pricing.load_model_pricing()
        self.assertEqual(loaded["global"], {"gpt-4.1", "gpt-4o"})
        field_order = ("input", "cached_input", "cache_write", "output")
        for name, tiers in CONFIRMED.items():
            (window,) = loaded["models"][name]
            self.assertIsNone(window["until"])
            for tier, values in tiers.items():
                self.assertEqual(tuple(window["tiers"][tier][f] for f in field_order), values, (name, tier))
        promotion, listing = loaded["models"]["gpt-5.6-sol"]
        for tier, values in SOL_PROMOTION.items():
            self.assertEqual(tuple(promotion["tiers"][tier][f] for f in field_order), values, tier)
        self.assertEqual(tuple(listing["tiers"]["short"][f] for f in field_order), SOL_LIST["short"])
        self.assertNotIn("long", listing["tiers"])  # no published long-context list price: never guessed
        self.assertEqual(promotion["until"], listing["from"])  # no gap and no overlap
        self.assertEqual(chat_request.LONG_CONTEXT_PROMPT_TOKENS, 272_000)
        # Cache writes are 1.25x the input price and the long tier is 2x input / 1.5x output (published rules).
        for name, tiers in CONFIRMED.items():
            short, long_ = tiers["short"], tiers["long"]
            self.assertAlmostEqual(short[2], short[0] * 1.25)
            self.assertAlmostEqual(long_[0], short[0] * 2)
            self.assertAlmostEqual(long_[3], short[3] * 1.5)

    def test_a_missing_or_invalid_file_prices_no_model_and_never_breaks_the_legacy_path(self):
        with tempfile.TemporaryDirectory() as folder:
            for content in (None, "{not json", json.dumps({"models": {"gpt-5.6-x": [
                    {"valid_from": "nonsense", "short": {"input": 1, "cached_input": 1, "cache_write": 1, "output": 1}},
                    {"valid_from": "2026-01-01T00:00:00Z", "short": {"input": 0, "cached_input": 0, "cache_write": 0, "output": 0}},
                    {"valid_from": "2026-01-01T00:00:00Z", "short": {"input": "1", "cached_input": 1, "cache_write": 1, "output": 1}},
                    {"valid_from": "2026-01-01T00:00:00Z", "valid_until": "never", "short": {"input": 1, "cached_input": 1, "cache_write": 1, "output": 1}}]}})):
                path = Path(folder) / "model_pricing.json"
                path.unlink(missing_ok=True)
                if content is not None:
                    path.write_text(content, encoding="utf-8")
                pricing._model_pricing_cache.clear()
                with patch.object(pricing, "MODEL_PRICING_FILE", path), patch("builtins.print"):
                    loaded = pricing.load_model_pricing()
                    self.assertEqual(loaded["global"], {"gpt-4.1", "gpt-4o"})
                    self.assertTrue(all(not windows for windows in loaded["models"].values()))
                    legacy = pricing.compute_cost_summary(metrics(3000, 1800, {"gpt-4.1": bucket(3000, 1800)}), SETTINGS, DEC)
                    self.assertEqual(legacy["total_usd"], 0.0204)
                    self.assertIsNone(pricing.compute_cost_summary(
                        metrics(100, 50, {"gpt-5.6-x": bucket(100, 50)}), SETTINGS, DEC))


class LegacyConfigurations(Base):
    def test_a_record_without_usage_by_deployment_is_calculated_exactly_as_before(self):
        summary = pricing.compute_cost_summary(metrics(3000, 1800, vision_tokens_prompt=1000, vision_tokens_completion=200,
                                                       content_understanding_pages=3), SETTINGS, DEC)
        self.assertEqual(set(summary), LEGACY_KEYS)
        expected = 1000 * 2.5e-6 + 200 * 10e-6 + 3000 * 2e-6 + 1800 * 8e-6 + 3 * 5e-3
        self.assertEqual(summary["total_usd"], round(expected, 6))
        self.assertEqual(summary["total_myr"], round(expected * 4.45, 2))
        self.assertEqual(summary["breakdown_usd"], {"vision": round(1000 * 2.5e-6 + 200 * 10e-6, 6),
                                                    "llm": round(3000 * 2e-6 + 1800 * 8e-6, 6),
                                                    "content_understanding": 0.015})
        self.assertEqual(summary["rates_used"]["llmInput"], 2.0)
        self.assertEqual(summary["rates_used"]["llmCompletion"], 8.0)

    def test_gpt41_and_gpt4o_usage_by_deployment_gives_the_same_summary_as_the_legacy_record(self):
        plain = pricing.compute_cost_summary(metrics(3000, 1800), SETTINGS, DEC)
        for name in ("gpt-4.1", "GPT-4O", " gpt-4.1 "):
            summary = pricing.compute_cost_summary(metrics(3000, 1800, {name: bucket(3000, 1800, cached=128)}), SETTINGS, DEC)
            self.assertEqual({k: v for k, v in summary.items() if k != "calculated_at"},
                             {k: v for k, v in plain.items() if k != "calculated_at"}, name)
            self.assertNotIn("llm_models", summary)

    def test_the_deployment_attested_in_the_app_settings_keeps_the_app_settings_rates(self):
        attested = {**SETTINGS, "llmDeployment": "company-gpt41", "llmBillingMode": "standard-token"}
        summary = pricing.compute_cost_summary(metrics(1000, 500, {"company-gpt41": bucket(1000, 500)}), attested, DEC)
        self.assertEqual(summary["total_usd"], round(1000 * 2e-6 + 500 * 8e-6, 6))
        self.assertIsNone(pricing.compute_cost_summary(metrics(1000, 500, {"company-gpt41": bucket(1000, 500)}), SETTINGS, DEC))

    def test_no_metrics_gives_no_summary(self):
        for empty in (None, {}):
            self.assertIsNone(pricing.compute_cost_summary(empty, SETTINGS, DEC))
            self.assertIsNone(pricing.unpriced_reason(empty, SETTINGS, DEC))
            self.assertFalse(pricing.uses_app_settings_rates(empty, SETTINGS, DEC))


class Gpt56Costs(Base):
    def cost(self, name, usage, now=DEC, settings=SETTINGS, total=None):
        total = total or (usage["prompt_tokens"], usage["completion_tokens"])
        return pricing.compute_cost_summary(metrics(total[0], total[1], {name: usage}), settings, now)

    def test_fresh_cached_cache_write_and_completion_tokens_are_each_counted_once(self):
        usage = bucket(1000, 500, cached=200, written=100, reasoning=300)
        summary = self.cost("gpt-5.6-luna", usage)
        self.assertAlmostEqual(summary["total_usd"], (700 * 0.20 + 200 * 0.02 + 100 * 0.25 + 500 * 1.20) / 1e6, places=9)
        # Reasoning tokens are inside the completion count: more or fewer of them change nothing.
        self.assertEqual(self.cost("gpt-5.6-luna", bucket(1000, 500, cached=200, written=100, reasoning=0))["total_usd"],
                         summary["total_usd"])
        # Cached and cache-write tokens are inside the prompt count: they are not charged as fresh input as well.
        self.assertLess(summary["total_usd"], (1000 * 0.20 + 500 * 1.20) / 1e6)
        (line,) = summary["llm_models"]
        self.assertEqual((line["fresh_input_tokens"], line["cached_tokens"], line["cache_write_tokens"],
                          line["completion_tokens"], line["reasoning_tokens"]), (700, 200, 100, 500, 300))
        self.assertEqual(line["rates"], {"input": 0.20, "cached_input": 0.02, "cache_write": 0.25, "output": 1.20})
        self.assertEqual((line["deployment"], line["tier"]), ("gpt-5.6-luna", "short"))

    def test_terra_and_the_exchange_rate_are_locked_with_the_summary(self):
        summary = self.cost("gpt-5.6-terra", bucket(4000, 800, cached=1000, written=500))
        self.assertAlmostEqual(summary["total_usd"], (2500 * 2.0 + 1000 * 0.2 + 500 * 2.5 + 800 * 12.0) / 1e6, places=9)
        self.assertEqual((summary["exchange_rate"], summary["total_myr"]), (4.45, round(summary["total_usd"] * 4.45, 2)))
        self.assertEqual(summary["llm_models"][0]["valid_from"], "2026-08-01T00:00:00Z")
        # Frontend-compatible: the existing keys and types, with the model detail added beside them.
        self.assertEqual(LEGACY_KEYS, set(summary) - {"llm_models"})
        self.assertIsInstance(summary["total_myr"], float)
        self.assertEqual(set(summary["breakdown_usd"]), {"vision", "llm", "content_understanding"})
        self.assertEqual(summary["breakdown_usd"]["llm"], round(summary["total_usd"], 6))
        self.assertEqual((summary["rates_used"]["llmInput"], summary["rates_used"]["llmCompletion"]), (2.0, 12.0))
        json.dumps(summary)  # storable in Cosmos DB as it is

    def test_a_request_over_272k_prompt_tokens_is_priced_in_the_long_tier_for_the_whole_request(self):
        result = Mock(prompt_tokens=300_000, completion_tokens=1000, cached_tokens=0, cache_write_tokens=0, reasoning_tokens=0)
        recorded = chat_request.usage_buckets("gpt-5.6-terra", result)
        self.assertEqual(list(recorded), ["gpt-5.6-terra|long"])
        summary = pricing.compute_cost_summary(metrics(300_000, 1000, recorded), SETTINGS, DEC)
        self.assertAlmostEqual(summary["total_usd"], (300_000 * 4.0 + 1000 * 18.0) / 1e6, places=9)
        self.assertEqual(summary["llm_models"][0]["tier"], "long")
        edge = Mock(prompt_tokens=272_000, completion_tokens=10, cached_tokens=0, cache_write_tokens=0, reasoning_tokens=0)
        self.assertEqual(list(chat_request.usage_buckets("gpt-5.6-terra", edge)), ["gpt-5.6-terra"])

    def test_sol_uses_the_promotion_until_it_ends_and_the_list_price_after_it(self):
        usage = bucket(1000, 200)
        at = lambda *when: datetime(*when, tzinfo=timezone.utc)
        self.assertAlmostEqual(self.cost("gpt-5.6-sol", usage, at(2026, 12, 22))["total_usd"], 0.008, places=9)
        self.assertAlmostEqual(self.cost("gpt-5.6-sol", usage, at(2026, 12, 31, 23, 58))["total_usd"], 0.008, places=9)
        self.assertAlmostEqual(self.cost("gpt-5.6-sol", usage, at(2027, 1, 1))["total_usd"], 0.011, places=9)
        self.assertAlmostEqual(self.cost("gpt-5.6-sol", usage, at(2030, 6, 1))["total_usd"], 0.011, places=9)
        with patch("builtins.print"):
            self.assertIsNone(self.cost("gpt-5.6-sol", usage, at(2026, 8, 31)))  # before any price window
            self.assertIsNone(self.cost("gpt-5.6-sol|long", usage, at(2027, 2, 1)))  # long list price not published
        self.assertAlmostEqual(self.cost("gpt-5.6-sol|long", usage, at(2026, 12, 22))["total_usd"],
                               (1000 * 8.0 + 200 * 30.0) / 1e6, places=9)


class UnpricedModels(Base):
    def test_an_unlisted_deployment_is_never_priced_with_the_app_settings_rates(self):
        usage = {"gpt-5.7-future": bucket(1000, 500)}
        with patch("builtins.print") as printed:
            self.assertIsNone(pricing.compute_cost_summary(metrics(1000, 500, usage), SETTINGS, DEC))
        self.assertIn("gpt-5.7-future", " ".join(str(c.args[0]) for c in printed.call_args_list))
        self.assertIn("no confirmed price", pricing.unpriced_reason(metrics(1000, 500, usage), SETTINGS, DEC))
        self.assertIn("no long-context price", pricing.unpriced_reason(
            metrics(1, 1, {"gpt-5.6-sol|long": bucket(1, 1)}), SETTINGS, datetime(2027, 6, 1, tzinfo=timezone.utc)))
        self.assertIn("2026-08-31", pricing.unpriced_reason(
            metrics(1, 1, {"gpt-5.6-sol": bucket(1, 1)}), SETTINGS, datetime(2026, 8, 31, tzinfo=timezone.utc)))

    def test_one_unpriced_deployment_leaves_the_whole_task_unlocked(self):
        usage = {"gpt-4.1": bucket(10_000, 1000), "gpt-5.6-terra": bucket(4000, 800), "gpt-5.7-future": bucket(500, 50)}
        with patch("builtins.print"):
            self.assertIsNone(pricing.compute_cost_summary(metrics(14_500, 1850, usage), SETTINGS, DEC))
        self.assertIsNotNone(pricing.unpriced_reason(metrics(14_500, 1850, usage), SETTINGS, DEC))

    def test_finalize_leaves_the_cost_unlocked_and_records_why(self):
        raw = {"status": "completed", "documentType": "Final Configuration Document",
               "cost_metrics": metrics(1000, 500, {"gpt-5.7-future": bucket(1000, 500)})}
        with patch("pricing.load_pricing_settings", return_value=SETTINGS), patch("builtins.print"):
            record = task_manager.finalize_task_record("t", raw)
        self.assertNotIn("cost_summary", record)
        self.assertIn("gpt-5.7-future", record["cost_lock_skipped"])
        self.assertEqual(record["cost_metrics"], raw["cost_metrics"])  # the token counts are kept


class MixedAndFinalize(Base):
    def test_a_mixed_design_task_prices_each_deployment_with_its_own_rates(self):
        # outline on gpt-4.1, writer and appendix on terra, and 2,000 prompt tokens from the Foundry agent (no record).
        usage = {"gpt-4.1": bucket(10_000, 1000), "gpt-5.6-terra": bucket(4000, 800, cached=1000, written=500, requests=2)}
        summary = pricing.compute_cost_summary(metrics(16_000, 2300, usage, vision_tokens_prompt=1000), SETTINGS, DEC)
        app_part = (12_000 * 2.0 + 1500 * 8.0) / 1e6          # gpt-4.1 and the agent keep the app-settings rates
        terra = (2500 * 2.0 + 1000 * 0.2 + 500 * 2.5 + 800 * 12.0) / 1e6
        vision = 1000 * 2.5e-6
        self.assertAlmostEqual(summary["total_usd"], app_part + terra + vision, places=6)
        self.assertAlmostEqual(summary["breakdown_usd"]["llm"], app_part + terra, places=6)
        self.assertEqual([line["deployment"] for line in summary["llm_models"]], ["gpt-5.6-terra"])
        self.assertEqual((summary["rates_used"]["llmInput"], summary["rates_used"]["llmCompletion"]), (2.0, 8.0))

    def test_finalize_locks_a_gpt56_task_and_never_replaces_an_existing_lock(self):
        raw = {"status": "completed", "documentType": "Final Configuration Document",
               "cost_metrics": metrics(1000, 500, {"gpt-5.6-luna": bucket(1000, 500)})}
        with patch("pricing.load_pricing_settings", return_value=SETTINGS):
            record = task_manager.finalize_task_record("t", raw)
            self.assertAlmostEqual(record["cost_summary"]["total_usd"], (1000 * 0.2 + 500 * 1.2) / 1e6, places=9)
            self.assertNotIn("cost_lock_skipped", record)
            locked = {"total_usd": 9.0, "total_myr": 40.05, "exchange_rate": 4.45}
            again = task_manager.finalize_task_record("t", {**raw, "cost_summary": locked})
            self.assertEqual(again["cost_summary"], locked)  # a historical locked cost is never touched
            legacy = task_manager.finalize_task_record("t", {"status": "completed", "cost_metrics": metrics(3000, 1800)})
            self.assertEqual(legacy["cost_summary"]["total_usd"], 0.0204)
            self.assertNotIn("llm_models", legacy["cost_summary"])
            self.assertNotIn("cost_summary", task_manager.finalize_task_record("t", {"status": "failed"}))

    def test_a_locked_summary_does_not_change_when_the_configuration_or_prices_change_later(self):
        raw = {"status": "completed", "cost_metrics": metrics(1000, 500, {"gpt-5.6-luna": bucket(1000, 500)})}
        with patch("pricing.load_pricing_settings", return_value=SETTINGS):
            first = task_manager.finalize_task_record("t", raw)
        self.assertEqual(first["cost_summary"]["llm_models"][0]["rates"]["input"], 0.20)
        pricing._model_pricing_cache["value"] = {"global": {"gpt-4.1"}, "models": {}}  # the file changes afterwards
        with patch("pricing.load_pricing_settings", return_value={**SETTINGS, "exchangeRate": 5.0, "llmInput": 9.0}):
            second = task_manager.finalize_task_record("t", first)
        self.assertEqual(second["cost_summary"], first["cost_summary"])


class StartupWarning(Base):
    def warnings(self, orchestrator, writer, now=DEC, vision="gpt-4o"):
        with patch.object(pricing, "ORCHESTRATOR_DEPLOYMENT", orchestrator), patch.object(pricing, "WRITER_DEPLOYMENT", writer), \
                patch.object(pricing, "AZURE_OPENAI_DEPLOYMENT_NAME", vision), patch("builtins.print") as printed:
            result = pricing.warn_about_unpriced_deployments(now)
        return result, " ".join(str(call.args[0]) for call in printed.call_args_list)

    def test_a_configured_deployment_without_a_usable_price_is_reported_at_startup(self):
        for pair in (("gpt-4.1", "gpt-4.1"), ("gpt-4.1", "gpt-5.6-luna"), ("GPT-5.6-Terra", "gpt-5.6-sol"), ("", "gpt-4o")):
            self.assertEqual(self.warnings(*pair)[0], [], pair)
        found, printed = self.warnings("gpt-5.7-future", "gpt-5.6-terra")
        self.assertEqual(len(found), 1)
        self.assertIn("ORCHESTRATOR_DEPLOYMENT='gpt-5.7-future'", printed)
        self.assertIn("Unavailable", printed)
        found, _ = self.warnings("gpt-5.6-sol", "gpt-5.6-sol", now=datetime(2026, 8, 1, tzinfo=timezone.utc))
        self.assertEqual(len(found), 2)  # Sol has no price window before its promotion starts

    def test_the_vision_deployment_and_the_agent_model_are_checked_too(self):
        self.assertEqual(self.warnings("gpt-5.6-terra", "gpt-5.6-terra", vision="gpt-5.6-terra")[0], [])
        found, printed = self.warnings("gpt-5.6-terra", "gpt-5.6-terra", vision="gpt-5.7-vision")
        self.assertEqual(len(found), 1)
        self.assertIn("AZURE_OPENAI_DEPLOYMENT_NAME='gpt-5.7-vision'", printed)
        self.assertIsNone(pricing.check_model_price("Foundry agent model", "gpt-5.6-terra", DEC))
        self.assertIsNone(pricing.check_model_price("Foundry agent model", "gpt-4.1", DEC))
        self.assertIn("'unknown'", pricing.check_model_price("Foundry agent model", "unknown", DEC))


class UsageRecording(Base):
    RESULT = chat_request.chat_result({"choices": [{"finish_reason": "stop", "message": {"content": "x"}}], "usage": {
        "prompt_tokens": 100, "completion_tokens": 40, "prompt_tokens_details": {"cached_tokens": 64, "cache_write_tokens": 16},
        "completion_tokens_details": {"reasoning_tokens": 8}}}, "none")

    def test_usage_is_added_by_deployment_and_the_totals_are_left_to_the_callers(self):
        store = {"t": {"cost_metrics": {"llm_tokens_prompt": 100, "llm_tokens_completion": 40}}}
        with patch("task_manager.get_task", side_effect=lambda t: store.get(t)), \
                patch("task_manager.update_task", side_effect=lambda t, f: store[t].update(f)):
            task_manager.record_model_usage("t", "gpt-5.6-luna", self.RESULT)
            task_manager.record_model_usage("t", "gpt-5.6-luna", self.RESULT)
            task_manager.record_model_usage("t", "gpt-4.1", self.RESULT)
            task_manager.record_model_usage("missing", "gpt-4.1", self.RESULT)  # no task: nothing happens
        recorded = store["t"]["cost_metrics"]
        self.assertEqual((recorded["llm_tokens_prompt"], recorded["llm_tokens_completion"]), (100, 40))
        self.assertEqual(recorded["llm_usage"]["gpt-5.6-luna"], bucket(200, 80, cached=128, written=32, reasoning=16, requests=2))
        self.assertEqual(recorded["llm_usage"]["gpt-4.1"]["requests"], 1)

    def test_recording_can_never_lose_a_response_and_ignores_empty_usage(self):
        with patch("task_manager.get_task", side_effect=OSError("disk")), patch("builtins.print") as printed:
            task_manager.record_model_usage("t", "gpt-4.1", self.RESULT)
        self.assertIn("OSError", str(printed.call_args_list))
        empty = chat_request.chat_result({"choices": [{"message": {"content": "x"}}]}, None)
        self.assertEqual(chat_request.usage_buckets("gpt-4.1", empty), {})


class VisionAndAgentCosts(Base):
    """Image analysis ("vision:" usage) and the Foundry agent (usage under the model it reports) on GPT-5.6 Terra."""
    TERRA_VISION = (3000 * 2.0 + 200 * 12.0) / 1e6

    def test_vision_on_terra_is_priced_with_terra_rates_and_counted_under_vision(self):
        usage = {"vision:gpt-5.6-terra": bucket(3000, 200)}
        summary = pricing.compute_cost_summary(
            metrics(0, 0, usage, vision_tokens_prompt=3000, vision_tokens_completion=200), SETTINGS, DEC)
        self.assertAlmostEqual(summary["total_usd"], self.TERRA_VISION, places=6)
        self.assertAlmostEqual(summary["breakdown_usd"]["vision"], self.TERRA_VISION, places=6)
        self.assertEqual(summary["breakdown_usd"]["llm"], 0)
        (line,) = summary["llm_models"]
        self.assertEqual((line["deployment"], line["purpose"], line["tier"]), ("gpt-5.6-terra", "vision", "short"))
        # The rates shown with the cost are Terra's, not the GPT-4o vision rates of the app settings.
        self.assertEqual((summary["rates_used"]["visionInput"], summary["rates_used"]["visionOutput"]), (2.0, 12.0))

    def test_the_whole_application_on_terra_is_priced_per_actual_usage_with_nothing_counted_twice(self):
        usage = chat_request.merge_usage_buckets(
            {"vision:gpt-5.6-terra": bucket(3000, 200)},
            {"gpt-5.6-terra": bucket(5000, 2000)},                        # outline
            {"gpt-5.6-terra": bucket(4233, 27, written=4230)},            # one Foundry agent section (as measured live)
            {"gpt-5.6-terra": bucket(3000, 1000, cached=1000)})           # appendix
        summary = pricing.compute_cost_summary(
            metrics(12_233, 3027, usage, vision_tokens_prompt=3000, vision_tokens_completion=200), SETTINGS, DEC)
        llm = ((12_233 - 4230 - 1000) * 2.0 + 1000 * 0.2 + 4230 * 2.5 + 3027 * 12.0) / 1e6
        self.assertAlmostEqual(summary["total_usd"], self.TERRA_VISION + llm, places=6)
        self.assertAlmostEqual(summary["breakdown_usd"]["vision"], self.TERRA_VISION, places=6)
        self.assertAlmostEqual(summary["breakdown_usd"]["llm"], llm, places=6)
        self.assertEqual(sorted((line["deployment"], line.get("purpose", "llm")) for line in summary["llm_models"]),
                         [("gpt-5.6-terra", "llm"), ("gpt-5.6-terra", "vision")])
        self.assertEqual((summary["rates_used"]["llmInput"], summary["rates_used"]["llmCompletion"]), (2.0, 12.0))
        self.assertEqual((summary["rates_used"]["visionInput"], summary["rates_used"]["visionOutput"]), (2.0, 12.0))
        self.assertEqual(summary["exchange_rate"], 4.45)

    def test_gpt4o_vision_keeps_the_vision_rates_while_the_other_stages_use_terra(self):
        usage = {"vision:gpt-4o": bucket(3000, 200), "gpt-5.6-terra": bucket(4000, 800)}
        summary = pricing.compute_cost_summary(
            metrics(4000, 800, usage, vision_tokens_prompt=3000, vision_tokens_completion=200), SETTINGS, DEC)
        vision = (3000 * 2.5 + 200 * 10.0) / 1e6
        terra = (4000 * 2.0 + 800 * 12.0) / 1e6
        self.assertAlmostEqual(summary["total_usd"], vision + terra, places=6)
        self.assertAlmostEqual(summary["breakdown_usd"]["vision"], vision, places=6)
        self.assertEqual((summary["rates_used"]["visionInput"], summary["rates_used"]["visionOutput"]), (2.5, 10.0))
        self.assertEqual([line["deployment"] for line in summary["llm_models"]], ["gpt-5.6-terra"])

    def test_vision_usage_never_changes_the_part_priced_with_the_app_settings_rates(self):
        # 10,000 / 1,000 tokens from GPT-4.1 (no per-deployment record) next to Terra vision: the GPT-4.1 part is intact.
        usage = {"vision:gpt-5.6-terra": bucket(3000, 200)}
        summary = pricing.compute_cost_summary(
            metrics(10_000, 1000, usage, vision_tokens_prompt=3000, vision_tokens_completion=200), SETTINGS, DEC)
        self.assertAlmostEqual(summary["breakdown_usd"]["llm"], (10_000 * 2.0 + 1000 * 8.0) / 1e6, places=6)
        self.assertAlmostEqual(summary["breakdown_usd"]["vision"], self.TERRA_VISION, places=6)
        # ... and the reverse: LLM usage on Terra never reduces the vision tokens priced with the vision rates.
        usage = {"gpt-5.6-terra": bucket(4000, 800)}
        summary = pricing.compute_cost_summary(
            metrics(4000, 800, usage, vision_tokens_prompt=3000, vision_tokens_completion=200), SETTINGS, DEC)
        self.assertAlmostEqual(summary["breakdown_usd"]["vision"], (3000 * 2.5 + 200 * 10.0) / 1e6, places=6)

    def test_vision_in_the_long_context_tier_and_the_key_formats(self):
        self.assertEqual(pricing._usage_key("gpt-5.6-terra"), ("llm", "gpt-5.6-terra", "short"))
        self.assertEqual(pricing._usage_key("gpt-5.6-terra|long"), ("llm", "gpt-5.6-terra", "long"))
        self.assertEqual(pricing._usage_key("vision:gpt-5.6-terra"), ("vision", "gpt-5.6-terra", "short"))
        self.assertEqual(pricing._usage_key("vision:gpt-5.6-terra|long"), ("vision", "gpt-5.6-terra", "long"))
        self.assertEqual(chat_request.vision_usage_key(" gpt-5.6-terra "), "vision:gpt-5.6-terra")
        summary = pricing.compute_cost_summary(
            metrics(0, 0, {"vision:gpt-5.6-terra|long": bucket(300_000, 100)}, vision_tokens_prompt=300_000,
                    vision_tokens_completion=100), SETTINGS, DEC)
        self.assertAlmostEqual(summary["total_usd"], (300_000 * 4.0 + 100 * 18.0) / 1e6, places=6)
        self.assertEqual(summary["llm_models"][0]["tier"], "long")

    def test_an_unpriced_vision_deployment_or_agent_model_is_never_priced_with_another_models_rates(self):
        for key, expected in (("vision:gpt-5.7-vision", "vision 'gpt-5.7-vision'"),
                              ("unknown-agent-model", "'unknown-agent-model'")):
            usage = {key: bucket(1000, 100)}
            with patch("builtins.print"):
                self.assertIsNone(pricing.compute_cost_summary(
                    metrics(1000, 100, usage, vision_tokens_prompt=1000), SETTINGS, DEC), key)
            self.assertIn(expected, pricing.unpriced_reason(metrics(1000, 100, usage), SETTINGS, DEC))
        raw = {"status": "completed", "documentType": "Design Document",
               "cost_metrics": metrics(1000, 100, {"vision:gpt-5.7-vision": bucket(1000, 100)})}
        with patch("pricing.load_pricing_settings", return_value=SETTINGS), patch("builtins.print"):
            record = task_manager.finalize_task_record("t", raw)
        self.assertNotIn("cost_summary", record)
        self.assertIn("vision 'gpt-5.7-vision'", record["cost_lock_skipped"])

    def test_legacy_gpt41_agent_version_1_and_gpt4o_vision_are_calculated_exactly_as_before(self):
        plain = metrics(5000, 900, vision_tokens_prompt=2000, vision_tokens_completion=300, content_understanding_pages=4)
        recorded = {**plain, "llm_usage": {"gpt-4.1": bucket(5000, 900), "vision:gpt-4o": bucket(2000, 300)}}
        before = pricing.compute_cost_summary(plain, SETTINGS, DEC)
        after = pricing.compute_cost_summary(recorded, SETTINGS, DEC)
        for summary in (before, after):
            summary.pop("calculated_at")
        self.assertEqual(after, before)
        self.assertNotIn("llm_models", after)
        self.assertAlmostEqual(before["total_usd"], (5000 * 2.0 + 900 * 8.0 + 2000 * 2.5 + 300 * 10.0) / 1e6 + 4 * 5.0 / 1000,
                               places=6)

    def test_finalize_locks_a_design_task_that_used_terra_everywhere(self):
        usage = chat_request.merge_usage_buckets({"vision:gpt-5.6-terra": bucket(3000, 200)},
                                                 {"gpt-5.6-terra": bucket(4233, 27, written=4230)})
        raw = {"status": "completed", "documentType": "Design Document",
               "cost_metrics": metrics(4233, 27, usage, vision_tokens_prompt=3000, vision_tokens_completion=200,
                                       content_understanding_pages=2)}
        with patch("pricing.load_pricing_settings", return_value=SETTINGS):
            record = task_manager.finalize_task_record("t", raw)
        expected = self.TERRA_VISION + (3 * 2.0 + 4230 * 2.5 + 27 * 12.0) / 1e6 + 2 * 5.0 / 1000
        self.assertAlmostEqual(record["cost_summary"]["total_usd"], expected, places=6)
        self.assertNotIn("cost_lock_skipped", record)
        self.assertEqual(record["cost_metrics"], raw["cost_metrics"])


class M365Lock(Base):
    """entra_api.lock_entra_cost: the existing attestation for app-settings rates, own rates for model_pricing.json."""

    def lock(self, usage_metrics, standard, settings, deployment, now=DEC):
        real = pricing.compute_cost_summary
        with patch.object(entra_api, "load_pricing_settings", return_value=settings) as load, \
                patch.object(entra_api, "WRITER_DEPLOYMENT", deployment), patch("builtins.print"), \
                patch.object(entra_api, "compute_cost_summary", side_effect=lambda m, s: real(m, s, now)):
            return entra_api.lock_entra_cost(usage_metrics, standard), load

    def test_gpt41_is_locked_exactly_as_before(self):
        plain = metrics(3000, 1800)
        for with_usage in (plain, metrics(3000, 1800, {"gpt-4.1": bucket(3000, 1800)})):
            summary, _ = self.lock(with_usage, True, ATTESTED, "gpt-4.1")
            self.assertEqual((summary["total_usd"], summary["deployment"]), (0.0204, "gpt-4.1"))
            self.assertNotIn("llm_models", summary)
            self.assertIsNone(self.lock(with_usage, False, ATTESTED, "gpt-4.1")[0])               # cached tokens
            self.assertIsNone(self.lock(with_usage, True, SETTINGS, "gpt-4.1")[0])                # not attested
            self.assertIsNone(self.lock(with_usage, True, {**ATTESTED, "llmDeployment": "x"}, "gpt-4.1")[0])
            self.assertIsNone(self.lock(with_usage, True, {**ATTESTED, "llmBillingMode": "other"}, "gpt-4.1")[0])
            self.assertIsNone(self.lock(with_usage, True, {**ATTESTED, "llmInput": 0}, "gpt-4.1")[0])
            self.assertIsNone(self.lock(with_usage, True, None, "gpt-4.1")[0])
        summary, load = self.lock(plain, False, ATTESTED, "gpt-4.1")
        self.assertIsNone(summary)
        load.assert_not_called()  # legacy metrics without the standard-rates flag never reach the settings
        self.assertIsNone(self.lock(None, True, ATTESTED, "gpt-4.1")[0])

    def test_a_gpt56_deployment_is_locked_with_its_own_rates_and_needs_only_the_exchange_rate(self):
        usage = metrics(415, 158, {"gpt-5.6-luna": bucket(415, 158, cached=128, written=64)})
        for settings in (SETTINGS, ATTESTED, {"exchangeRate": 4.45}):  # attested for GPT-4.1, or not attested at all
            for standard in (True, False):
                summary, _ = self.lock(usage, standard, settings, "gpt-5.6-luna")
                self.assertAlmostEqual(summary["total_usd"], (223 * 0.2 + 128 * 0.02 + 64 * 0.25 + 158 * 1.2) / 1e6, places=6)  # total_usd is stored to 6 decimals
                self.assertEqual((summary["deployment"], summary["exchange_rate"]), ("gpt-5.6-luna", 4.45))
        for settings in (None, {}, {"exchangeRate": 0}, {"exchangeRate": True}, {"exchangeRate": "x"}, {"exchangeRate": float("inf")}):
            self.assertIsNone(self.lock(usage, True, settings, "gpt-5.6-luna")[0], settings)

    def test_an_unpriced_deployment_is_never_locked_with_the_gpt41_rates(self):
        usage = metrics(415, 158, {"gpt-5.7-future": bucket(415, 158)})
        for settings in (ATTESTED, SETTINGS):
            self.assertIsNone(self.lock(usage, True, settings, "gpt-5.7-future")[0])
        # Even when the deployment is the one named in the app settings without a billing mode attestation.
        self.assertIsNone(self.lock(usage, True, {**SETTINGS, "llmDeployment": "gpt-5.7-future"}, "gpt-5.7-future")[0])

    def test_the_usage_by_deployment_is_merged_across_requests_for_the_lock(self):
        overviews = entra_api.Overviews({}, {"state": "ok", "reasons": {}, "requested": 0, "accepted": 0, "rejected": 0,
                                             "missing": 0, "unexpected": 0})
        overviews.llm_usage = {"gpt-5.6-luna": bucket(415, 158)}
        merged = entra_api.merge_overview_results([(overviews, metrics(415, 158), True), (overviews, metrics(415, 158), True)])
        self.assertEqual(merged[1], {"llm_tokens_prompt": 830, "llm_tokens_completion": 316})
        self.assertEqual(merged[0].llm_usage["gpt-5.6-luna"], bucket(830, 316, requests=2))


if __name__ == "__main__":
    unittest.main()
