"""Phase 1 cost rules: Content Understanding usage, web searches, model checks, settings lookup, model configuration.

Synthetic data only: no network, no database. (The model prices themselves are covered by test_model_pricing.py.)
"""
import test_offline  # noqa: F401  (first: keeps tests offline)
import asyncio
import json
import unittest
from datetime import datetime, timezone
from unittest.mock import Mock, patch

import httpx

from test_model_pricing import ATTESTED, Base, DEC, SETTINGS, bucket, metrics

import chat_request
import pricing
import task_manager

SECRET = "synthetic-render-secret-0123456789abcdef"


class NotFound(Exception):
    status_code = 404


class ContentUnderstanding(Base):
    USAGE = {"documentPagesStandard": 12, "contextualizationTokens": 12_000,
             "tokens": {"gpt-4.1-mini-input": 30_000, "gpt-4.1-mini-output": 500}}

    def summary(self, usage, **extra):
        return pricing.compute_cost_summary(metrics(0, 0, content_understanding_usage=usage, **extra), SETTINGS, DEC)

    def test_reported_pages_contextualization_and_model_tokens_are_each_priced_once(self):
        # The slide count is ignored when the service reported what it bills.
        summary = self.summary(self.USAGE, content_understanding_pages=99)
        expected = 12 * 5 / 1000 + 12_000 * 1 / 1e6 + 30_000 * 0.40 / 1e6 + 500 * 1.60 / 1e6
        self.assertAlmostEqual(summary["breakdown_usd"]["content_understanding"], expected, places=6)
        self.assertAlmostEqual(summary["total_usd"], expected, places=6)
        self.assertEqual(summary["content_understanding_basis"], "reported usage")
        self.assertNotIn("not_included", summary)

    def test_units_without_a_confirmed_price_are_listed_and_never_guessed(self):
        summary = self.summary({"documentPagesStandard": 1, "tokens": {"gpt-9-input": 1000, "odd key": 5}})
        self.assertAlmostEqual(summary["total_usd"], 0.005, places=6)
        self.assertEqual(summary["not_included"], ["Content Understanding gpt-9-input tokens: 1000",
                                                   "Content Understanding odd key tokens: 5"])

    def test_malformed_usage_cannot_break_or_reduce_the_cost(self):
        for usage in ({}, {"documentPagesStandard": -4, "tokens": []}, {"documentPagesStandard": True, "tokens": {"x-input": "9"}},
                      {"documentPagesStandard": float("nan")}):
            self.assertEqual(self.summary(usage)["total_usd"], 0, usage)

    def test_without_a_report_the_page_count_is_used_as_before(self):
        summary = pricing.compute_cost_summary(metrics(0, 0, content_understanding_pages=4), SETTINGS, DEC)
        self.assertEqual(summary["total_usd"], 0.02)
        self.assertNotIn("content_understanding_basis", summary)


class WebSearch(Base):
    def test_searches_are_counted_and_disclosed_but_not_priced(self):
        items = [{"type": "web_search_call"}, {"type": "message"}, {"type": "web_search_call"}]
        self.assertEqual(chat_request.web_search_calls({"output": items}), 2)
        self.assertEqual(chat_request.web_search_calls(Mock(output=[Mock(type="web_search_call")])), 1)
        for odd in (None, {}, {"output": "x"}, Mock()):
            self.assertEqual(chat_request.web_search_calls(odd), 0)
        base = pricing.compute_cost_summary(metrics(1000, 500), SETTINGS, DEC)
        summary = pricing.compute_cost_summary(metrics(1000, 500, web_search_calls=2), SETTINGS, DEC)
        self.assertEqual(summary["total_usd"], base["total_usd"])
        self.assertEqual(summary["not_included"], ["2 web search calls by the writer agent"])

    def test_service_usage_is_added_to_the_task(self):
        store = {"t": {"cost_metrics": {"llm_tokens_prompt": 1}}}
        with patch("task_manager.get_task", side_effect=store.get), \
                patch("task_manager.update_task", side_effect=lambda t, f: store[t].update(f)) as update:
            task_manager.record_service_usage("t", content_understanding={"usage": {"documentPagesStandard": 3}})
            task_manager.record_service_usage("t", web_searches=2)
            task_manager.record_service_usage("t", web_searches=1)
            for nothing in ({}, {"usage": None}, None):
                task_manager.record_service_usage("t", content_understanding=nothing)
            task_manager.record_service_usage("missing", web_searches=1)
        self.assertEqual(update.call_count, 3)
        self.assertEqual(store["t"]["cost_metrics"], {"llm_tokens_prompt": 1, "web_search_calls": 3,
                                                      "content_understanding_usage": {"documentPagesStandard": 3}})


class DeploymentIsNotTheModel(Base):
    def result(self, model):
        return chat_request.chat_result({"model": model, "choices": [{"message": {"content": "x"}}],
                                         "usage": {"prompt_tokens": 1000, "completion_tokens": 100}})

    def test_the_expected_model_and_its_dated_names_keep_the_price(self):
        for deployment, model in (("gpt-5.6-terra", "gpt-5.6-terra"), ("gpt-5.6-terra", "gpt-5.6-terra-2026-07-09"),
                                  ("vision:gpt-5.6-terra", "gpt-5.6-terra-2026-07-09"), ("gpt-4.1", "gpt-4.1-2025-04-14"),
                                  ("gpt-4.1", None), ("company-gpt", "gpt-4.1-2025-04-14")):
            self.assertEqual(list(chat_request.usage_buckets(deployment, self.result(model))), [deployment])

    def test_another_model_behind_the_deployment_is_never_priced_with_its_rates(self):
        for deployment, model in (("gpt-5.6-terra", "gpt-5.6-sol-2026-07-09"), ("gpt-4.1", "gpt-4.1-mini-2025-04-14"),
                                  ("vision:gpt-5.6-terra", "gpt-4o-2024-11-20")):
            usage = chat_request.usage_buckets(deployment, self.result(model))
            self.assertEqual(list(usage), [f"{deployment} answering as {model}"])
            recorded = metrics(1000, 100, usage, vision_tokens_prompt=1000, vision_tokens_completion=100)
            with patch("builtins.print"):
                self.assertIsNone(pricing.compute_cost_summary(recorded, SETTINGS, DEC))
            self.assertIn(model, pricing.unpriced_reason(recorded, SETTINGS, DEC))


class SettingsLookup(Base):
    def load(self, documents, document_id="env-test", error=NotFound):
        reads = []

        def read_item(item, partition_key):
            reads.append(item)
            self.assertEqual(item, partition_key)
            if item not in documents:
                raise error()
            return documents[item]
        with patch.object(pricing, "cosmos_settings_container", Mock(read_item=read_item)), \
                patch.object(pricing, "SETTINGS_DOCUMENT_ID", document_id), patch("builtins.print"):
            return pricing.load_pricing_settings(), reads

    def test_the_environment_document_wins_and_the_shared_one_is_only_a_fallback(self):
        both = {"env-test": {"exchangeRate": 4.1}, "app-settings": {"exchangeRate": 4.08}}
        self.assertEqual(self.load(both), ({"exchangeRate": 4.1}, ["env-test"]))
        self.assertEqual(self.load({"app-settings": both["app-settings"]}), ({"exchangeRate": 4.08}, ["env-test", "app-settings"]))
        self.assertEqual(self.load(both, "app-settings"), ({"exchangeRate": 4.08}, ["app-settings"]))
        self.assertEqual(self.load({}), (None, ["env-test", "app-settings"]))
        # An outage is not a missing document: the shared rates are not used in its place.
        self.assertEqual(self.load({"app-settings": {}}, error=OSError), (None, ["env-test"]))

    def test_a_cost_locked_with_the_built_in_rates_says_so(self):
        with patch("pricing.load_pricing_settings", return_value=None):
            self.assertEqual(pricing.compute_cost_summary(metrics(1000, 500), None, DEC)["settings_source"], "built-in defaults")
        self.assertNotIn("settings_source", pricing.compute_cost_summary(metrics(1000, 500), SETTINGS, DEC))


class ModelConfiguration(Base):
    def configuration(self, outline="gpt-5.6-terra", writer="gpt-5.6-terra", vision="gpt-5.6-terra", agent="writer:2",
                      reported=None, settings=SETTINGS, now=DEC):
        with patch.multiple(pricing, ORCHESTRATOR_DEPLOYMENT=outline, WRITER_DEPLOYMENT=writer,
                            AZURE_OPENAI_DEPLOYMENT_NAME=vision, AGENT_ASSISTANT_ID=agent), \
                patch.dict(chat_request.REPORTED_MODELS, reported or {}, clear=True), \
                patch("pricing.load_pricing_settings", return_value=settings):
            return pricing.model_configuration(now)

    def test_terra_everywhere_shows_one_model_and_no_effective_settings_rate(self):
        found = self.configuration(reported={"foundry-agent": "gpt-5.6-terra", "gpt-5.6-terra": "gpt-5.6-terra-2026-07-09"})
        (model,) = found["models"]
        self.assertEqual((model["deployment"], model["model"], model["version"], model["deployment_type"], model["price_source"]),
                         ("gpt-5.6-terra", "gpt-5.6-terra", "2026-07-09", "Global Standard", "model"))
        self.assertEqual(model["reported_model"], "gpt-5.6-terra-2026-07-09")
        self.assertEqual(model["rates"]["short"]["output"], 12.0)
        self.assertEqual(model["rates"]["long"]["input"], 4.0)
        self.assertEqual(len(model["used_for"]), 6)
        self.assertEqual(found["settings_rates"], {"llm": False, "vision": False})
        json.dumps(found)

    def test_settings_rates_are_effective_only_for_the_deployments_that_use_them(self):
        self.assertEqual(self.configuration(vision="gpt-4o")["settings_rates"], {"llm": False, "vision": True})
        self.assertEqual(self.configuration(writer="gpt-4.1")["settings_rates"], {"llm": True, "vision": False})
        attested = {**ATTESTED, "llmDeployment": "company-gpt"}
        self.assertEqual(self.configuration(writer="company-gpt", settings=attested)["settings_rates"]["llm"], True)
        self.assertEqual(self.configuration(writer="company-gpt")["settings_rates"]["llm"], False)

    def test_an_unknown_agent_model_or_unpriced_deployment_is_shown_as_such(self):
        found = {tuple(m["used_for"]): m for m in self.configuration(outline="new-model")["models"]}
        agent = found[("Design Document writer (Foundry agent)",)]
        self.assertEqual((agent["deployment"], agent["price_source"], agent["rates"]), (None, "none", None))
        outline = found[("Design Document outline",)]
        self.assertEqual((outline["model"], outline["price_source"]), (None, "none"))
        self.assertFalse(any("Foundry agent" in u for m in self.configuration(agent="")["models"] for u in m["used_for"]))
        sol = self.configuration(outline="gpt-5.6-sol", now=datetime(2026, 12, 24, tzinfo=timezone.utc))["models"][0]
        self.assertEqual(sol["valid_until"], "2027-01-01")

    def test_the_endpoint_needs_the_service_secret(self):
        import app_dev

        async def get(headers=None):  # the startup checks do not run
            async with httpx.AsyncClient(transport=httpx.ASGITransport(app=app_dev.app), base_url="http://test") as client:
                return await client.get("/api/model-configuration", headers=headers)
        with patch.dict("os.environ", {"ENTRA_RENDER_SECRET": SECRET}), patch("pricing.load_pricing_settings", return_value=None):
            self.assertEqual(asyncio.run(get()).status_code, 403)
            response = asyncio.run(get({"Authorization": f"Bearer {SECRET}"}))
        self.assertEqual(response.status_code, 200)
        self.assertFalse(response.json()["settings_found"])


if __name__ == "__main__":
    unittest.main()
