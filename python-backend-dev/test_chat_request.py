"""Tests for the shared Chat Completions request handling (chat_request) and its five call sites.

Unset reasoning-effort settings must leave every request exactly as it has always been (GPT-4.1 and GPT-4o); a
configured effort sends the GPT-5.6 format. No test sends a network request: the provider is replaced throughout.
"""
import test_offline  # noqa: F401  (first: keeps tests offline)
import base64
import json
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import ANY, Mock, patch

ENV = {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
       "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": "", "AGENT_ASSISTANT_ID": ""}
with patch.dict("os.environ", ENV):
    import chat_request
    import design_doc_agents
    import final_config_agents

ORCH_SETTING, WRITER_SETTING = chat_request.ORCHESTRATOR_EFFORT_SETTING, chat_request.WRITER_EFFORT_SETTING
VISION_SETTING = chat_request.VISION_EFFORT_SETTING
LEGACY = {"model", "messages", "temperature", "max_tokens"}
REASONING = {"model", "messages", "max_completion_tokens", "reasoning_effort"}
USAGE = {"prompt_tokens": 100, "completion_tokens": 40, "total_tokens": 140,
         "prompt_tokens_details": {"cached_tokens": 64, "cache_write_tokens": 16},
         "completion_tokens_details": {"reasoning_tokens": 8}}


def reply(content="Text.", finish="stop", usage=None, status=200, error=None):
    response = Mock(status_code=status)
    body = {"choices": [{"finish_reason": finish, "message": {"content": content}}], "usage": usage or USAGE}
    if error:
        body = {"error": {"message": error, "code": "unsupported_parameter", "param": "max_tokens"}}
    response.json.return_value = body
    return response


class Environment(unittest.TestCase):
    def setUp(self):
        patcher = patch.dict("os.environ")
        patcher.start()
        self.addCleanup(patcher.stop)
        for name in (ORCH_SETTING, WRITER_SETTING, VISION_SETTING):
            os.environ.pop(name, None)

    def set(self, **settings):
        for key, name in (("ORCH", ORCH_SETTING), ("WRITER", WRITER_SETTING), ("VISION", VISION_SETTING)):
            if key in settings:
                os.environ[name] = settings[key]


class Helper(Environment):
    MESSAGES = [{"role": "user", "content": "x"}]

    def test_the_existing_format_is_exact_and_the_reasoning_format_has_no_temperature(self):
        legacy = chat_request.chat_body("m", self.MESSAGES, max_tokens=300, temperature=0.2)
        self.assertEqual(legacy, {"model": "m", "messages": self.MESSAGES, "temperature": 0.2, "max_tokens": 300})
        json_mode = chat_request.chat_body("m", self.MESSAGES, max_tokens=300, temperature=0.2,
                                           response_format={"type": "json_object"})
        self.assertEqual(json_mode["response_format"], {"type": "json_object"})
        for effort, headroom in chat_request.REASONING_HEADROOM.items():
            body = chat_request.chat_body("m", self.MESSAGES, max_tokens=300, temperature=0.2, effort=effort)
            self.assertEqual(body, {"model": "m", "messages": self.MESSAGES, "reasoning_effort": effort,
                                    "max_completion_tokens": 300 + headroom})
        self.assertEqual(chat_request.REASONING_HEADROOM["none"], 0)

    def test_settings_are_off_by_default_and_invalid_values_are_errors(self):
        for name in (ORCH_SETTING, WRITER_SETTING):
            self.assertIsNone(chat_request.reasoning_effort(name))
            os.environ[name] = "  "
            self.assertIsNone(chat_request.reasoning_effort(name))
            os.environ[name] = " None "
            self.assertEqual(chat_request.reasoning_effort(name), "none")
            for bad in ("minimal", "max", "0", "gpt-5.6"):
                os.environ[name] = bad
                with self.assertRaises(chat_request.ReasoningSettingError):
                    chat_request.reasoning_effort(name)

    def test_usage_is_read_and_a_truncated_reasoning_response_is_never_usable(self):
        result = chat_request.chat_result(reply().json(), "none")
        self.assertEqual((result.text, result.finish_reason, result.truncated), ("Text.", "stop", False))
        self.assertEqual((result.prompt_tokens, result.completion_tokens, result.cached_tokens,
                          result.cache_write_tokens, result.reasoning_tokens), (100, 40, 64, 16, 8))
        cut = reply("partial", finish="length").json()
        self.assertEqual(chat_request.chat_result(cut, None).text, "partial")  # the existing behaviour is unchanged
        self.assertTrue(chat_request.chat_result(cut, None).truncated)
        self.assertIsNone(chat_request.chat_result(cut, "none").text)
        self.assertIsNone(chat_request.chat_result(reply(None, finish="length").json(), "low").text)
        for bad in (None, [], {}, {"choices": []}, {"choices": [{}]}, {"choices": [{"message": {"content": 5}}]},
                    {"usage": {"prompt_tokens": "9", "completion_tokens": -1, "prompt_tokens_details": []}}):
            result = chat_request.chat_result(bad, "none")
            self.assertIsNone(result.text)
            self.assertEqual((result.prompt_tokens, result.completion_tokens, result.cached_tokens), (0, 0, 0))

    def test_error_summary_logs_only_status_code_and_parameter_name(self):
        secret = "Contoso confidential slide text sk-SECRET-123 https://tenant.example/x"
        text = chat_request.error_summary(reply(status=400, error=secret))
        self.assertEqual(text, "HTTP 400 (code=unsupported_parameter, param=max_tokens)")
        self.assertNotIn("Contoso", text)
        self.assertNotIn("SECRET", text)
        for code, param, expected in (
                ("some_new_provider_code", "messages[1].content", "HTTP 400 (code=unrecognised, param=messages[1].content)"),
                ("content_filter", "Contoso network design\nsecret", "HTTP 400 (code=content_filter)"),
                (429, None, "HTTP 400 (code=429)"),
                (None, "x" * 100, "HTTP 400"),
                ({"nested": "secret"}, ["secret"], "HTTP 400")):
            response = Mock(status_code=400)
            response.json.return_value = {"error": {"message": secret, "code": code, "param": param}}
            self.assertEqual(chat_request.error_summary(response), expected)
        self.assertEqual(chat_request.error_summary(Mock(status_code=502, json=Mock(side_effect=ValueError))), "HTTP 502")
        self.assertEqual(chat_request.error_summary(Mock(status_code="secret", json=Mock(return_value=[]))), "HTTP ?")


class AzureOverview(Environment):
    """_generate_service_overview: one request per service, fallback sentence on any failure (existing behaviour)."""

    def call(self, response):
        with patch.multiple(final_config_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid",
                            AGENT_OPENAI_KEY="fixture-key", WRITER_DEPLOYMENT="fixture-writer"), \
                patch("final_config_agents.requests.post", side_effect=[response]) as post, \
                patch("final_config_agents._add_llm_usage") as usage, \
                patch("final_config_agents.record_model_usage") as mark:
            text = final_config_agents._generate_service_overview("t", "Storage Accounts", "Contoso", [])
        return text, post, usage, mark

    def test_unset_setting_sends_the_existing_request(self):
        text, post, usage, mark = self.call(reply("Storage holds data."))
        body = post.call_args.kwargs["json"]
        self.assertEqual(set(body), LEGACY)
        self.assertEqual((body["model"], body["temperature"], body["max_tokens"]), ("fixture-writer", 0.2, 300))
        self.assertEqual(text, "Storage holds data.")
        usage.assert_called_once_with("t", 100, 40)
        mark.assert_called_once_with("t", "fixture-writer", ANY)

    def test_gpt56_format_counts_tokens_and_records_the_usage_of_its_deployment(self):
        self.set(WRITER="none")
        text, post, usage, mark = self.call(reply("Storage holds data."))
        body = post.call_args.kwargs["json"]
        self.assertEqual((set(body), body["max_completion_tokens"], body["reasoning_effort"]), (REASONING, 300, "none"))
        self.assertEqual(text, "Storage holds data.")
        usage.assert_called_once_with("t", 100, 40)
        mark.assert_called_once_with("t", "fixture-writer", ANY)

    def test_failures_use_the_existing_fallback_and_are_logged_with_their_cause(self):
        fallback = "Storage Accounts is used in Contoso's environment for the resources listed in this section."
        self.set(WRITER="none")
        for response, expected in ((reply(status=400, error="Unsupported parameter: 'max_tokens'"), "HTTP 400"),
                                   (reply(None, finish="length"), "finish_reason=length"),
                                   (reply("cut", finish="length"), "finish_reason=length")):
            with self.subTest(expected=expected), patch("builtins.print") as printed:
                text, post, _, _ = self.call(response)
                self.assertEqual((text, post.call_count), (fallback, 1))
                self.assertIn(expected, " ".join(str(call.args[0]) for call in printed.call_args_list))
        os.environ[WRITER_SETTING] = "banana"
        with patch("builtins.print"):
            text, post, _, _ = self.call(reply())
        self.assertEqual((text, post.call_count), (fallback, 0))


class DesignDocument(Environment):
    TOC = {"client_name": "Contoso", "project_title": "Design", "sections": [
        {"section_number": "2.0", "section_title": "Executive Summary", "generation_instructions": "Write.",
         "mapped_slides": [1]}]}
    PAYLOAD = {"slides": [{"slide_number": 1, "images": []}]}

    def run_stage(self, function, response, *args):
        task = {"cost_metrics": {"llm_tokens_prompt": 0, "llm_tokens_completion": 0}}
        with patch.multiple(design_doc_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid",
                            AGENT_OPENAI_KEY="fixture-key", AGENT_ASSISTANT_ID="", ORCHESTRATOR_DEPLOYMENT="fixture-orch",
                            WRITER_DEPLOYMENT="fixture-writer"), \
                patch("design_doc_agents.requests.post", side_effect=[response]) as post, \
                patch("design_doc_agents.get_task", return_value=task), patch("design_doc_agents.update_task"), \
                patch("design_doc_agents.record_model_usage") as mark:
            result = function("t", *args)
        return result, post, task["cost_metrics"], mark

    def outline(self, response):
        return self.run_stage(design_doc_agents.generate_table_of_contents, response, self.PAYLOAD)

    def test_orchestrator_outline(self):
        result, post, metrics, mark = self.outline(reply('{"sections": []}'))
        body = post.call_args.kwargs["json"]
        self.assertEqual(set(body), LEGACY | {"response_format"})
        self.assertEqual((body["model"], body["temperature"], body["max_tokens"], body["response_format"]),
                         ("fixture-orch", 0.2, 16384, {"type": "json_object"}))
        self.assertEqual((result, metrics), ({"sections": []}, {"llm_tokens_prompt": 100, "llm_tokens_completion": 40}))
        mark.assert_called_once_with("t", "fixture-orch", ANY)
        # The outline uses its own setting; the writer setting does not touch it.
        self.set(WRITER="none")
        self.assertEqual(set(self.outline(reply('{"a": 1}'))[1].call_args.kwargs["json"]), LEGACY | {"response_format"})
        self.set(ORCH="none")
        result, post, metrics, mark = self.outline(reply('{"sections": []}'))
        body = post.call_args.kwargs["json"]
        self.assertEqual((set(body), body["max_completion_tokens"], body["response_format"]),
                         (REASONING | {"response_format"}, 16384, {"type": "json_object"}))
        self.assertEqual((result, metrics), ({"sections": []}, {"llm_tokens_prompt": 100, "llm_tokens_completion": 40}))
        mark.assert_called_once_with("t", "fixture-orch", ANY)

    def test_orchestrator_failures_return_none_and_say_why(self):
        self.set(ORCH="none")
        for response, expected in ((reply(status=400, error="Unsupported parameter: 'temperature'"), "HTTP 400"),
                                   (reply(None, finish="length"), "finish_reason=length"),
                                   (reply('{"sections": [', finish="length"), "finish_reason=length"),
                                   (reply("not json"), "Failed to parse")):
            with self.subTest(expected=expected), patch("builtins.print") as printed:
                result, post, _, _ = self.outline(response)
                self.assertEqual((result, post.call_count), (None, 1))
                self.assertIn(expected, " ".join(str(call.args[0]) for call in printed.call_args_list))

    def writer(self):
        return lambda response: self.run_stage(design_doc_agents.write_document_sections, response, self.TOC, self.PAYLOAD)

    def test_rest_fallback_writer(self):
        run = self.writer()
        text, post, metrics, mark = run(reply("## 2.0 Executive Summary\n\nBody."))
        body = post.call_args.kwargs["json"]
        self.assertEqual(set(body), LEGACY)
        self.assertEqual((body["model"], body["temperature"], body["max_tokens"]), ("fixture-writer", 0.4, 16384))
        self.assertIn("## 2.0 Executive Summary\n\nBody.", text)
        self.assertEqual(metrics, {"llm_tokens_prompt": 100, "llm_tokens_completion": 40})
        mark.assert_called_once_with("t", "fixture-writer", ANY)
        self.set(WRITER="none", ORCH="low")  # only the writer setting applies to the writer
        text, post, metrics, mark = run(reply("## 2.0 Executive Summary\n\nBody."))
        body = post.call_args.kwargs["json"]
        self.assertEqual((set(body), body["max_completion_tokens"], body["reasoning_effort"]), (REASONING, 16384, "none"))
        self.assertIn("Body.", text)
        mark.assert_called_once_with("t", "fixture-writer", ANY)
        for response in (reply(None, finish="length"), reply("cut off", finish="length"), reply(status=400, error="x")):
            with patch("builtins.print"):
                text, post, _, _ = run(response)
            self.assertIn("*(Error generating section)*", text)
            self.assertNotIn("cut off", text)
            self.assertEqual(post.call_count, 1)

    def test_appendix(self):
        run = lambda response: self.run_stage(design_doc_agents.generate_appendix_from_markdown, response, "# Body", 9)
        text, post, metrics, mark = run(reply("# 10.0 Appendix\n\n## Teams"))
        body = post.call_args.kwargs["json"]
        self.assertEqual(set(body), LEGACY)
        self.assertEqual((body["model"], body["temperature"], body["max_tokens"]), ("fixture-writer", 0.3, 4096))
        self.assertEqual((text, metrics), ("# 10.0 Appendix\n\n## Teams", {"llm_tokens_prompt": 100, "llm_tokens_completion": 40}))
        mark.assert_called_once_with("t", "fixture-writer", ANY)
        self.set(WRITER="none")
        text, post, _, mark = run(reply("# 10.0 Appendix\n\n## Teams"))
        body = post.call_args.kwargs["json"]
        self.assertEqual((set(body), body["max_completion_tokens"], body["reasoning_effort"]), (REASONING, 4096, "none"))
        self.assertEqual(text, "# 10.0 Appendix\n\n## Teams")
        mark.assert_called_once_with("t", "fixture-writer", ANY)
        for response in (reply(None, finish="length"), reply("# 10.0 Appendix\n\n## Te", finish="length"),
                         reply(status=400, error="x")):
            with patch("builtins.print"):
                text, post, _, _ = run(response)
            self.assertEqual((text, post.call_count), ("", 1))

    def test_vision_and_the_gpt4o_request_are_unchanged_whatever_the_settings(self):
        self.set(ORCH="none", WRITER="none")
        with tempfile.TemporaryDirectory() as folder:
            image = Path(folder) / "a.png"
            image.write_bytes(base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg=="))
            slides = [{"images": [{"file_path": str(image), "content_type": "image/png", "filename": "a.png"}]}]
            with patch.multiple(design_doc_agents, AZURE_OPENAI_ENDPOINT="https://fixture.invalid",
                                AZURE_OPENAI_KEY="fixture-key", AZURE_OPENAI_DEPLOYMENT_NAME="fixture-vision"), \
                    patch("design_doc_agents.requests.post", return_value=reply("DECORATIVE")) as post, \
                    patch("design_doc_agents.get_task", return_value=None), patch("design_doc_agents.record_model_usage"):
                design_doc_agents.analyze_images_with_vision("t", slides)
        body = post.call_args.kwargs["json"]
        self.assertEqual(set(body), {"model", "messages", "max_tokens", "temperature"})
        self.assertEqual((body["model"], body["max_tokens"], body["temperature"]), ("fixture-vision", 800, 0.0))
        self.assertEqual(slides[0]["images"][0]["ai_description"], "DECORATIVE")


PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==")


class VisionStage(Environment):
    """Image analysis: the existing GPT-4o request unless VISION_REASONING_EFFORT selects the GPT-5.6 format."""

    def invoke(self, response, deployment="fixture-vision"):
        with tempfile.TemporaryDirectory() as folder:
            image = Path(folder) / "customer-diagram.png"
            image.write_bytes(PNG)
            slides = [{"images": [{"file_path": str(image), "content_type": "image/png", "filename": "customer-diagram.png"}]}]
            task = {"cost_metrics": {"vision_tokens_prompt": 0, "vision_tokens_completion": 0}}
            with patch.multiple(design_doc_agents, AZURE_OPENAI_ENDPOINT="https://fixture.invalid",
                                AZURE_OPENAI_KEY="fixture-key", AZURE_OPENAI_DEPLOYMENT_NAME=deployment), \
                    patch("design_doc_agents.requests.post", return_value=response) as post, \
                    patch("design_doc_agents.get_task", return_value=task), patch("design_doc_agents.update_task"), \
                    patch("design_doc_agents.record_model_usage") as mark, patch("builtins.print") as printed:
                design_doc_agents.analyze_images_with_vision("t", slides)
        log = " ".join(str(call.args[0]) for call in printed.call_args_list)
        return slides[0]["images"][0], post, task["cost_metrics"], mark, log

    def test_gpt4o_keeps_the_existing_request_and_usage_is_attributed_to_the_vision_deployment(self):
        image, post, metrics, mark, log = self.invoke(reply("A data flow."))
        body = post.call_args.kwargs["json"]
        self.assertEqual(set(body), LEGACY)
        self.assertEqual((body["model"], body["max_tokens"], body["temperature"]), ("fixture-vision", 800, 0.0))
        self.assertEqual(image["ai_description"], "A data flow.")
        self.assertEqual(metrics, {"vision_tokens_prompt": 100, "vision_tokens_completion": 40})
        mark.assert_called_once_with("t", "vision:fixture-vision", ANY)
        self.assertNotIn("customer-diagram", log)  # counts only: never the file name

    def test_gpt56_format_keeps_the_image_content_and_has_room_for_longer_descriptions(self):
        self.set(VISION="none", ORCH="low", WRITER="low")  # only the vision setting applies to image analysis
        image, post, metrics, mark, log = self.invoke(reply("A data flow."), deployment="gpt-5.6-terra")
        body = post.call_args.kwargs["json"]
        self.assertEqual((set(body), body["model"], body["max_completion_tokens"], body["reasoning_effort"]),
                         (REASONING, "gpt-5.6-terra", 1600, "none"))  # GPT-4o keeps 800 (checked in the legacy tests)
        content = body["messages"][0]["content"]
        self.assertEqual([part["type"] for part in content], ["text", "image_url"])
        self.assertTrue(content[1]["image_url"]["url"].startswith("data:image/png;base64,"))
        self.assertEqual(image["ai_description"], "A data flow.")
        self.assertEqual(metrics, {"vision_tokens_prompt": 100, "vision_tokens_completion": 40})
        mark.assert_called_once_with("t", "vision:gpt-5.6-terra", ANY)
        result = mark.call_args.args[2]
        self.assertEqual((result.prompt_tokens, result.cached_tokens, result.cache_write_tokens, result.completion_tokens),
                         (100, 64, 16, 40))
        self.assertIn("[llm] vision: model=gpt-5.6-terra effort=none", log)

    def test_a_description_cut_off_by_the_limit_is_kept_and_an_empty_reply_leaves_none(self):
        for setting in (None, "none"):
            if setting:
                self.set(VISION=setting)
            deployment = "gpt-5.6-terra" if setting else "fixture-vision"
            image, post, metrics, mark, log = self.invoke(reply("A data flow that was cut off", finish="length"), deployment)
            self.assertEqual(image["ai_description"], "A data flow that was cut off")  # partial context beats losing the image
            self.assertEqual(metrics, {"vision_tokens_prompt": 100, "vision_tokens_completion": 40})
            mark.assert_called_once_with("t", f"vision:{deployment}", ANY)
            self.assertIn("TRUNCATED", log)
        self.set(VISION="none")  # a reply with no text at all (for example all tokens spent reasoning) leaves no description
        image, post, metrics, mark, log = self.invoke(reply(None, finish="length"), "gpt-5.6-terra")
        self.assertNotIn("ai_description", image)
        self.assertEqual(metrics, {"vision_tokens_prompt": 100, "vision_tokens_completion": 40})
        mark.assert_called_once_with("t", "vision:gpt-5.6-terra", ANY)
        self.assertIn("No usable description", log)

    def test_an_invalid_setting_sends_nothing_and_a_failed_request_logs_no_provider_text(self):
        self.set(VISION="maximum")
        image, post, _, mark, log = self.invoke(reply("never used"))
        self.assertEqual((post.call_count, mark.call_count, "ai_description" in image), (0, 0, False))
        self.assertIn(VISION_SETTING, log)
        os.environ.pop(VISION_SETTING)
        for effort in (None, "none"):
            if effort:
                self.set(VISION=effort)
            image, post, metrics, mark, log = self.invoke(reply(status=400, error="Customer text: Contoso topology"))
            self.assertEqual((post.call_count, mark.call_count, "ai_description" in image), (1, 0, False))
            self.assertIn("HTTP 400 (code=unsupported_parameter, param=max_tokens)", log)
            self.assertNotIn("Contoso", log)
            self.assertEqual(metrics, {"vision_tokens_prompt": 0, "vision_tokens_completion": 0})


class FoundryAgent(Environment):
    """The Foundry writer agent: version passing, usage attributed to the model the agent reports, and a log line that
    tells agent execution from the REST fallback."""
    TOC = DesignDocument.TOC
    PAYLOAD = DesignDocument.PAYLOAD
    AGENT = "enfrasys-design-document-writer"

    @staticmethod
    def answer(model="gpt-5.6-terra", text="## 2.0 Executive Summary\n\nBody.", prompt=4233, completion=27, cached=0,
               written=4230, reasoning=0, effort="low"):
        usage = SimpleNamespace(input_tokens=prompt, output_tokens=completion, total_tokens=prompt + completion,
                                input_tokens_details=SimpleNamespace(cached_tokens=cached, cache_write_tokens=written),
                                output_tokens_details=SimpleNamespace(reasoning_tokens=reasoning))
        return SimpleNamespace(output_text=text, usage=usage, model=model, status="completed",
                               reasoning=SimpleNamespace(effort=effort))

    def invoke(self, agent, rest=None, assistant=None, sdk="available"):
        assistant = f"{self.AGENT}:2" if assistant is None else assistant
        create = Mock(side_effect=agent) if isinstance(agent, Exception) else Mock(return_value=agent)
        project = Mock()
        project.get_openai_client.return_value = Mock(responses=Mock(create=create))
        modules = {"azure.identity": Mock(DefaultAzureCredential=Mock()),
                   "azure.ai.projects": Mock(AIProjectClient=Mock(return_value=project)) if sdk == "available" else None}
        task = {"cost_metrics": {"llm_tokens_prompt": 0, "llm_tokens_completion": 0}}
        with patch.dict("sys.modules", modules), \
                patch.multiple(design_doc_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid", AGENT_OPENAI_KEY="fixture-key",
                               AGENT_ASSISTANT_ID=assistant, ORCHESTRATOR_DEPLOYMENT="fixture-orch", WRITER_DEPLOYMENT="fixture-writer"), \
                patch("design_doc_agents.requests.post", side_effect=[rest] if rest else []) as post, \
                patch("design_doc_agents.get_task", return_value=task), patch("design_doc_agents.update_task"), \
                patch("design_doc_agents.record_model_usage") as mark, patch("builtins.print") as printed:
            text = design_doc_agents.write_document_sections("t", self.TOC, self.PAYLOAD)
        return SimpleNamespace(text=text, create=create, post=post, metrics=task["cost_metrics"], mark=mark,
                               log=" ".join(str(call.args[0]) for call in printed.call_args_list))

    def test_version_2_runs_on_terra_and_its_usage_is_attributed_to_terra(self):
        run = self.invoke(self.answer())
        self.assertEqual(run.create.call_args.kwargs["extra_body"],
                         {"agent_reference": {"name": self.AGENT, "version": "2", "type": "agent_reference"}})
        self.assertEqual(run.post.call_count, 0)  # no REST request: the agent answered
        self.assertIn("Body.", run.text)
        self.assertEqual(run.metrics, {"llm_tokens_prompt": 4233, "llm_tokens_completion": 27})
        run.mark.assert_called_once_with("t", "gpt-5.6-terra", ANY)
        usage = run.mark.call_args.args[2]
        self.assertEqual((usage.prompt_tokens, usage.cached_tokens, usage.cache_write_tokens, usage.completion_tokens,
                          usage.reasoning_tokens), (4233, 0, 4230, 27, 0))
        self.assertIn(f"[agent] writer: Foundry agent {self.AGENT} version 2", run.log)
        self.assertIn(f"via Foundry agent {self.AGENT}:2: model=gpt-5.6-terra effort=low prompt=4233", run.log)
        self.assertNotIn("REST writer", run.log)

    def test_version_1_keeps_gpt41_and_the_version_is_taken_from_the_setting(self):
        run = self.invoke(self.answer(model="gpt-4.1", prompt=341, completion=35, written=0, effort=None),
                       assistant=f"{self.AGENT}:1")
        self.assertEqual(run.create.call_args.kwargs["extra_body"]["agent_reference"]["version"], "1")
        run.mark.assert_called_once_with("t", "gpt-4.1", ANY)
        self.assertEqual(self.invoke(self.answer(), assistant=self.AGENT).create.call_args.kwargs["extra_body"]
                         ["agent_reference"]["version"], "1")  # no ":" keeps the existing default

    def test_an_unreported_or_unsafe_model_is_never_priced_as_another_model(self):
        for model in (None, "", "gpt 5.6\nterra", "x" * 200, 123):
            run = self.invoke(self.answer(model=model))
            run.mark.assert_called_once_with("t", "unknown-agent-model", ANY)

    def test_a_failed_agent_falls_back_to_the_rest_writer_and_logs_no_provider_text(self):
        failure = RuntimeError("Customer text: Contoso topology")
        failure.status_code, failure.code = 400, "unsupported_value"
        run = self.invoke(failure, rest=reply("## 2.0 Executive Summary\n\nFallback."))
        self.assertIn("Fallback.", run.text)
        self.assertEqual(run.post.call_count, 1)
        run.mark.assert_called_once_with("t", "fixture-writer", ANY)  # only the REST request used a model
        self.assertIn("Agent section drafting failed", run.log)
        self.assertIn("RuntimeError (HTTP 400, code=unsupported_value)", run.log)
        self.assertIn("the Foundry agent gave no usable text; using the REST writer (fixture-writer)", run.log)
        self.assertNotIn("Contoso", run.log)

    def test_an_agent_reply_without_text_still_records_its_usage_and_then_uses_the_rest_writer(self):
        run = self.invoke(self.answer(text=""), rest=reply("## 2.0 Executive Summary\n\nFallback."))
        self.assertEqual([call.args[1] for call in run.mark.call_args_list], ["gpt-5.6-terra", "fixture-writer"])
        self.assertIn("Fallback.", run.text)

    def test_without_the_agent_or_its_sdk_every_section_uses_the_rest_writer_and_says_so(self):
        for kwargs in ({"assistant": ""}, {"sdk": "missing"}):
            run = self.invoke(self.answer(), rest=reply("## 2.0 Executive Summary\n\nFallback."), **kwargs)
            self.assertEqual((run.create.call_count, run.post.call_count), (0, 1))
            run.mark.assert_called_once_with("t", "fixture-writer", ANY)
            self.assertIn("Foundry agent not in use; every section uses the REST writer (fixture-writer)", run.log)
            self.assertNotIn("via Foundry agent", run.log)


class ResponsesUsage(unittest.TestCase):
    def test_usage_is_read_from_objects_and_from_plain_dictionaries(self):
        as_object = FoundryAgent.answer(prompt=4233, completion=27, cached=10, written=4000, reasoning=5)
        as_dict = {"status": "completed", "usage": {"input_tokens": 4233, "output_tokens": 27,
                   "input_tokens_details": {"cached_tokens": 10, "cache_write_tokens": 4000},
                   "output_tokens_details": {"reasoning_tokens": 5}}}
        for response in (as_object, as_dict):
            result = chat_request.responses_result(response)
            self.assertEqual((result.prompt_tokens, result.completion_tokens, result.cached_tokens,
                              result.cache_write_tokens, result.reasoning_tokens), (4233, 27, 10, 4000, 5))
            self.assertEqual((result.finish_reason, result.truncated), ("completed", False))
        self.assertTrue(chat_request.responses_result({"status": "incomplete"}).truncated)

    def test_missing_or_malformed_usage_counts_as_zero_and_models_are_validated(self):
        for response in (None, {}, Mock(), SimpleNamespace(usage=None), {"usage": {"input_tokens": "9", "output_tokens": -1}}):
            result = chat_request.responses_result(response)
            self.assertEqual((result.prompt_tokens, result.completion_tokens, result.cached_tokens), (0, 0, 0), response)
        self.assertEqual(chat_request.response_model(SimpleNamespace(model=" gpt-5.6-terra ")), "gpt-5.6-terra")
        self.assertIsNone(chat_request.response_model(Mock()))
        self.assertEqual(chat_request.response_effort(SimpleNamespace(reasoning=SimpleNamespace(effort="low"))), "low")
        self.assertIsNone(chat_request.response_effort(SimpleNamespace(reasoning=SimpleNamespace(effort="turbo"))))

    def test_an_sdk_failure_is_summarised_without_its_message(self):
        class Boom(Exception):
            status_code, code = 429, "rate_limit_exceeded"
        self.assertEqual(chat_request.exception_summary(Boom("Customer text: Contoso")),
                         "Boom (HTTP 429, code=rate_limit_exceeded)")
        self.assertEqual(chat_request.exception_summary(ValueError("Customer text")), "ValueError")
        Boom.code = "made up by the provider"
        self.assertEqual(chat_request.exception_summary(Boom("x")), "Boom (HTTP 429, code=unrecognised)")


if __name__ == "__main__":
    unittest.main()
