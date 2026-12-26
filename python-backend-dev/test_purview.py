"""Offline-only Purview source and renderer tests; no IPPS connection."""

import test_offline  # noqa: F401  (first: keeps tests offline)
import io
import json
import re
import shutil
import subprocess
import unittest
import zipfile
import uuid
from pathlib import Path
from unittest.mock import patch

from docx import Document

with patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "",
                            "AZURE_STORAGE_CONNECTION_STRING": "",
                               "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import m365_doc_styles
    import m365_final_config_agents
    import m365_final_config_docx

from purview_config import (CATEGORIES, MAX_PAYLOAD_BYTES, OVERVIEW_COLUMNS, PRESENTATION_GROUP_IDS, PurviewValidationError,
                            build_purview_fixture_section, build_purview_section, classify_publishing_settings,
                            grouped_presentation_records, label_scope, parse_bracket_setting, parse_documented_advanced_rule,
                            parse_label_actions, readable_condition_rows,
                            relationship_counts, select_purview_report_groups,
                            validate_purview_collection, validate_purview_fixture)


WHEN = "2026-12-02T01:00:00Z"
TENANT = uuid.UUID("00000000-0000-0000-0000-000000000001")
OPERATOR = uuid.UUID("00000000-0000-0000-0000-000000000002")


def fixture(statuses):
    return json.dumps({"provenance": "synthetic", "results": [
        {"categoryId": key, "command": CATEGORIES[key][1], "capturedAt": WHEN,
         "status": status, "records": [{"Name": f"Synthetic {key}"}] if status == "captured" else []}
        for key, status in statuses.items()]}, ensure_ascii=False).encode()


def live_fixture(statuses):
    body = json.loads(fixture(statuses))
    body["provenance"] = "live"
    for item in body["results"]:
        item["invalidRecords"] = 0
    return body


class PurviewFixtureTests(unittest.TestCase):
    def test_report_group_filter_preserves_source_counts_and_dlp_join(self):
        keys = tuple(CATEGORIES)
        body = live_fixture({key: "captured" for key in keys})
        body["results"][0]["records"] = [{"Name": "General label"}, {"Name": "[M4D] Label"}]
        body["results"][1]["records"] = [{"Name": "Demo Policy"}]
        body["results"][2]["records"] = [
            {"Name": "General DLP", "Guid": "11111111-1111-1111-1111-111111111111"},
            {"Name": "[M4D] DLP", "Guid": "22222222-2222-2222-2222-222222222222"}]
        body["results"][3]["records"] = [
            {"Name": "General rule", "Policy": "11111111-1111-1111-1111-111111111111"},
            {"Name": "M4D rule", "Policy": "22222222-2222-2222-2222-222222222222"}]
        snapshot = validate_purview_collection(keys, json.dumps(body).encode(),
                                               verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        filtered = select_purview_report_groups(snapshot, {
            keys[0]: ["m4d"], keys[2]: ["m4d"]})
        self.assertEqual([len(result.records) for result in filtered.results], [1, 1, 1, 1])
        self.assertEqual([result.records[0]["Name"] for result in filtered.results],
                         ["[M4D] Label", "Demo Policy", "[M4D] DLP", "M4D rule"])
        self.assertEqual(filtered.source_counts, tuple((key, 2 if key != keys[1] else 1)
                                                       for key in keys))
        self.assertEqual((filtered.verified_tenant_id, filtered.verified_operator_id), (TENANT, OPERATOR))
        self.assertEqual(relationship_counts(filtered, keys[2], keys[3], "Guid", "Policy")["matched"], 1)
        multiple = select_purview_report_groups(snapshot, {keys[0]: ["general", "m4d"]})
        self.assertEqual(len(multiple.results[0].records), 2)
        self.assertEqual(len(multiple.results[2].records), 2)
        section = build_purview_section(filtered)
        label = next(category for category in section.categories if category.key == keys[0])
        self.assertIn("Full source records: 2; selected report records: 1", label.results[0][1]["message"])
        from m365_final_config_docx import build_m365_report
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            docx = build_m365_report("Fixture Project", "Fixture Client", str(TENANT), [section])
        document = Document(io.BytesIO(docx))
        report_text = "\n".join([paragraph.text for paragraph in document.paragraphs]
                                + [cell.text for table in document.tables for row in table.rows for cell in row.cells])
        self.assertIn("[M4D] Label", report_text)
        self.assertIn("M4D rule", report_text)
        self.assertNotIn("General label", report_text)
        self.assertNotIn("General DLP", report_text)
        for bad in ({keys[0]: ["unknown"]}, {keys[0]: []}, {keys[0]: ["m4d", "m4d"]},
                    {keys[0]: ["general", "m4d", "demo", "mdv", "copilot-workshop", "data-ai", "other-tagged"]},
                    {keys[3]: ["m4d"]}):
            with self.assertRaises(PurviewValidationError):
                select_purview_report_groups(snapshot, bad)

    def test_shared_group_filter_crosses_sources_without_inventing_matches(self):
        keys = tuple(CATEGORIES)
        body = live_fixture({key: "captured" for key in keys})
        body["results"][0]["records"] = [
            {"Name": "General label"}, {"Name": "[M4D] Label"}, {"Name": "[Demo] Label"},
            {"Name": "[Unknown] Label"}]
        body["results"][1]["records"] = [
            {"Name": "General policy"}, {"Name": "[M4D] Publishing"},
            {"Name": "[Unknown] Publishing"}]
        body["results"][2]["records"] = [
            {"Name": "General DLP", "Guid": "11111111-1111-1111-1111-111111111111"},
            {"Name": "[M4D] DLP", "Guid": "22222222-2222-2222-2222-222222222222"},
            {"Name": "[Unknown] DLP", "Guid": "33333333-3333-3333-3333-333333333333"}]
        body["results"][3]["records"] = [
            {"Name": "General rule", "Policy": "11111111-1111-1111-1111-111111111111"},
            {"Name": "M4D rule", "Policy": "22222222-2222-2222-2222-222222222222"},
            {"Name": "Other rule", "Policy": "33333333-3333-3333-3333-333333333333"}]
        snapshot = validate_purview_collection(keys, json.dumps(body).encode(),
                                               verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        for selected, expected in ((["m4d"], [1, 1, 1, 1]),
                                   (["general"], [1, 1, 1, 1]),
                                   (["m4d", "other-tagged"], [2, 2, 2, 2]),
                                   (["data-ai"], [0, 0, 0, 0])):
            filtered = select_purview_report_groups(snapshot, {"shared": selected})
            self.assertEqual([len(result.records) for result in filtered.results], expected)
            self.assertEqual(filtered.source_counts, tuple((key, count) for key, count in
                             zip(keys, [4, 3, 3, 3])))
            self.assertEqual(filtered.verified_operator_id, OPERATOR)
            self.assertEqual(filtered.verified_tenant_id, TENANT)
            self.assertEqual(relationship_counts(filtered, keys[2], keys[3], "Guid", "Policy")["matched"],
                             expected[3])
            coverage = build_purview_section(filtered).categories
            label = next(category for category in coverage if category.key == keys[0])
            self.assertIn("Full source records: 4; selected report records:", label.results[0][1]["message"])
            self.assertIn("Group filter applied after validated collection:", label.results[0][1]["message"])
        self.assertEqual([len(result.records) for result in snapshot.results], [4, 3, 3, 3])
        empty_policy = select_purview_report_groups(snapshot, {"shared": ["data-ai"]})
        section = build_purview_section(empty_policy)
        empty_blocks = []
        publishing = next(category for category in section.categories
                          if category.key == "purview:label-publishing-policies")
        section.add_content(empty_blocks, publishing, 4, iter(range(1, 20)))
        self.assertTrue(any("No Label Publishing Policies matched the selected Data AI group" in
                            getattr(block, "value", "") for block in empty_blocks))
        self.assertIn("Excluded by report filter: 3", publishing.results[0][1]["message"])
        general_body = json.loads(json.dumps(body))
        general_body["results"][1]["records"] = [
            {"Name": "[M4D] Publishing"}, {"Name": "[Unknown] Publishing"}]
        general_source = validate_purview_collection(keys, json.dumps(general_body).encode(),
                                                     verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        general = build_purview_section(select_purview_report_groups(general_source,
                                                                      {"shared": ["general"]}))
        general_blocks = []
        general_publishing = next(category for category in general.categories
                                  if category.key == "purview:label-publishing-policies")
        general.add_content(general_blocks, general_publishing, 4, iter(range(1, 20)))
        # Client-facing wording without collection terms (Stage B, 2026-12-16).
        self.assertTrue(any("No Label Publishing Policies matched the selected General group. "
                            "2 records were found in the tenant." in getattr(block, "value", "")
                            for block in general_blocks))
        from m365_final_config_docx import build_m365_report
        m4d = select_purview_report_groups(snapshot, {"shared": ["m4d"]})
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            docx = build_m365_report("Fixture Project", "Fixture Client", str(TENANT),
                                     [build_purview_section(m4d)])
        document = Document(io.BytesIO(docx))
        report_text = "\n".join([paragraph.text for paragraph in document.paragraphs]
                                + [cell.text for table in document.tables for row in table.rows for cell in row.cells])
        self.assertIn("[M4D] Label", report_text)
        self.assertIn("[M4D] Publishing", report_text)
        self.assertIn("[M4D] DLP", report_text)
        self.assertIn("M4D rule", report_text)
        self.assertNotIn("General label", report_text)
        self.assertNotIn("General DLP", report_text)
        for invalid in ({"shared": []}, {"shared": ["m4d", "m4d"]},
                        {"shared": ["unknown"]}, {"shared": list(PRESENTATION_GROUP_IDS[keys[0]])},
                        {"shared": ["m4d"], keys[0]: ["m4d"]}):
            with self.assertRaises(PurviewValidationError):
                select_purview_report_groups(snapshot, invalid)

    def test_name_groups_keep_every_record_and_source_priority(self):
        samples = {
            "purview:sensitivity-labels": [("General Labels", 9, "Label"),
                ("M4D Labels", 5, "[M4D] Label"), ("Demo Labels", 5, "[Demo] Label"),
                ("MDV Labels", 2, "[MDV] Label"),
                ("Copilot Workshop Labels", 2, "[Copilot Workshop] Label")],
            "purview:label-publishing-policies": [("Demo", 1, "Demo Policy"),
                ("MDV", 1, "[MDV] Policy"), ("Data AI", 1, "[Data AI] Policy"),
                ("Copilot Workshop", 1, "[Copilot Workshop] Policy")],
            "purview:dlp-policies": [("General Policies", 6, "General Policy"),
                ("DSPM for AI", 5, "DSPM for AI Policy"), ("M4D", 6, "[M4D] Policy"),
                ("MDV", 3, "[MDV] Policy"), ("Demo", 5, "[dEmO]Policy"),
                ("Data AI", 3, "[Data AI] Policy"),
                ("Copilot Workshop", 1, "[Copilot Workshop] Policy"),
                ("Other Tagged Policies", 3, "[Unknown] Policy")],
        }
        for key, groups in samples.items():
            records = [{"Name": f"{stem} {index}", "Priority": count - index}
                       for _, count, stem in groups for index in range(count)]
            ordered = grouped_presentation_records(key, records)
            self.assertEqual([(name, len(items)) for name, items in ordered],
                             [(name, count) for name, count, _ in groups])
            self.assertEqual({id(item) for _, items in ordered for item in items},
                             {id(item) for item in records})
            self.assertEqual(sum(len(items) for _, items in ordered), len(records))
            for _, items in ordered:
                self.assertEqual([item["Priority"] for item in items],
                                 sorted(item["Priority"] for item in items))
        self.assertEqual(grouped_presentation_records("purview:sensitivity-labels",
                         [{"Name": "[New] Label"}])[0][0], "Other Tagged Labels")

    def test_grouped_label_details_keep_scope_only_in_appendix(self):
        key = "purview:sensitivity-labels"
        body = json.loads(fixture({key: "captured"}))
        body["results"][0]["records"] = [{"Name": "[M4D] Synthetic label", "Comment": "",
            "ContentType": "File", "Settings": ["[contenttype, Email]"], "Priority": 7},
            {"Name": "General synthetic label", "Priority": 2}]
        section = build_purview_fixture_section(validate_purview_fixture((key,), json.dumps(body).encode()))
        category = next(c for c in section.categories if c.key == key)
        blocks = []
        section.add_content(blocks, category, 4, iter(range(1, 30)))
        self.assertEqual([block.value for block in blocks if getattr(block, "level", None) == 4],
                         ["1 General Labels", "2 M4D Labels"])
        self.assertEqual([block.value for block in blocks if getattr(block, "level", None) == 5],
                         ["1.1 General synthetic label", "2.1 [M4D] Synthetic label"])
        self.assertFalse(any(row[0] in {"Comment", "Scope note"} for block in blocks
                             if getattr(block, "rows", None) for row in block.rows))
        self.assertIn("Scope discrepancies: 1", category.results[0][1]["message"])

    def test_client_presentation_uses_action_states_without_losing_coverage(self):
        keys = ("purview:sensitivity-labels", "purview:label-publishing-policies", "purview:dlp-policies")
        body = json.loads(fixture({key: "captured" for key in keys}))
        label = body["results"][0]["records"][0]
        label["LabelActions"] = [json.dumps({"Type": "encrypt", "SubType": None,
            "Settings": [{"Key": "disabled", "Value": "false"}]}),
            json.dumps({"Type": "applycontentmarking", "SubType": "header",
            "Settings": [{"Key": "disabled", "Value": "false"},
                         {"Key": "text", "Value": "Synthetic heading"}]})]
        label["Tooltip"] = {"invalidType": True}
        policy = body["results"][1]["records"][0]
        policy["ExchangeLocation"] = [{"Name": "Synthetic assignment", "Type": 1}]
        dlp = body["results"][2]["records"][0]
        dlp.update(Enabled=False, EndpointDlpLocation=[{"Name": "Synthetic endpoint", "Type": 0}])
        section = build_purview_fixture_section(validate_purview_fixture(keys, json.dumps(body).encode()))
        rendered = {}
        for key in keys:
            blocks = []
            section.add_content(blocks, next(c for c in section.categories if c.key == key),
                                4, iter(range(1, 100)))
            rendered[key] = blocks
        label_rows = [row for block in rendered[keys[0]] if getattr(block, "rows", None)
                      for row in block.rows]
        # The action's explicit Disabled setting establishes the state.
        self.assertIn(("Access control", "Encryption enabled"), label_rows)
        # An action without a status and without the expanded flag does not establish Enabled or Not configured.
        self.assertIn(("Content marking", "Header: Enabled\nFooter: Not available\nWatermark: Not available"),
                      label_rows)
        self.assertIn(("Description for users", "Not available"), label_rows)
        self.assertIn(("Exchange mailboxes and groups", "Synthetic assignment", "Not available"),
                      [row for block in rendered[keys[1]] if getattr(block, "rows", None)
                       for row in block.rows])
        for blocks in rendered.values():
            labels = [block.value for block in blocks if getattr(block, "level", None)]
            labels += [cell for block in blocks if getattr(block, "rows", None)
                       for row in (block.headers, *block.rows) for cell in row[:1]]
            self.assertFalse(any(any(term in value.casefold() for term in
                                     ("source type", "(source", "uninterpreted", "get-label"))
                                 for value in labels))
        label_category = next(c for c in section.categories if c.key == keys[0])
        self.assertIn("Invalid projected fields: 1", label_category.results[0][1]["message"])
        self.assertIn("Tooltip=1", label_category.results[0][1]["message"])
        self.assertIn("Missing optional fields:", label_category.results[0][1]["message"])
        self.assertIn("Assignment Type codes are not interpreted", next(c for c in section.categories
                                                                      if c.key == keys[1]).source.description)

    def test_content_type_scope_keeps_conflicting_settings_separate(self):
        source = {"ContentType": "File, Email, SchematizedData",
                  "Settings": ["[contenttype, File, Email, PurviewAssets]"]}
        self.assertEqual(label_scope(source),
                         ("File, Email, SchematizedData",
                          "Get-Label.ContentType: File, Email, SchematizedData; "
                          "Settings contenttype: File, Email, PurviewAssets"))
        self.assertEqual(label_scope({"ContentType": "Site, UnifiedGroup"}),
                         ("Site, UnifiedGroup", None))
        self.assertEqual(label_scope({"ContentType": {"invalidType": True}}),
                         ("Not available", None))

    def test_observed_label_actions_are_decoded_without_executing_json(self):
        action = json.dumps({"Type": "applycontentmarking", "SubType": "header", "Settings": [
            {"Key": "text", "Value": "Synthetic header"}, {"Key": "fontsize", "Value": "12"},
            {"Key": "disabled", "Value": "false"}]})
        rows, unknown = parse_label_actions([action, '{"Type":"unsupported","SubType":null,"Settings":[]}'])
        self.assertEqual(unknown, 1)
        self.assertIn(("Content marking (header): Text", "Synthetic header"), rows)
        self.assertIn(("Content marking (header): Status", "Enabled"), rows)
        inactive, inactive_unknown = parse_label_actions([json.dumps({
            "Type": "applycontentmarking", "SubType": "header",
            "Settings": [{"Key": "disabled", "Value": "true"}]
        })])
        self.assertEqual(inactive_unknown, 0)
        self.assertIn(("Content marking (header): Status", "Disabled"), inactive)
        self.assertEqual(parse_label_actions(['{"Type":"encrypt","Type":"encrypt"}']), ((), 1))
        encryption = json.dumps({"Type": "encrypt", "SubType": None, "Settings": [
            {"Key": "rightsdefinitions", "Value": json.dumps([
                {"Identity": "synthetic@example.invalid", "Rights": "VIEW"}])}]})
        rights_rows, unknown = parse_label_actions([encryption])
        self.assertEqual(unknown, 0)
        self.assertIn(("Encryption: Rights identity 1", "synthetic@example.invalid"), rights_rows)
        self.assertIn(("Encryption: Rights 1", "VIEW"), rights_rows)

    def test_condition_values_expand_to_readable_source_paths(self):
        parsed = ((0, "AND", ""), (1, "ContentContainsSensitiveInformation",
                                    json.dumps([{"Groups": [{"Name": "Synthetic"}]}])))
        rows = readable_condition_rows(parsed)
        self.assertIn(("  Content contains sensitive information", "/1/Groups/1/Name", "Synthetic"), rows)
        self.assertFalse(any("[{" in cell for row in rows for cell in row))

    def test_purview_overviews_use_existing_ai_request_without_live_call(self):
        from unittest.mock import Mock
        import entra_api
        response = Mock(status_code=200)
        response.json.return_value = {"choices": [{"finish_reason": "stop", "message": {
            "content": json.dumps({"Sensitivity Labels": "Sensitivity labels classify and protect organisational content."})}}],
            "usage": {"prompt_tokens": 12, "completion_tokens": 4}}
        with patch.multiple(m365_final_config_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid/openai",
                            AGENT_OPENAI_KEY="fixture-key"), \
             patch("m365_final_config_agents.requests.post", return_value=response) as send:
            descriptions, metrics, standard = entra_api.generate_entra_overviews(("Sensitivity Labels",))
        self.assertEqual(descriptions, {"Sensitivity Labels": "Sensitivity labels classify and protect organisational content."})
        self.assertEqual(metrics, {"llm_tokens_prompt": 12, "llm_tokens_completion": 4})
        self.assertTrue(standard)
        send.assert_called_once()
    def test_verified_bracket_settings_are_bounded_and_preserve_unknowns(self):
        self.assertEqual(parse_bracket_setting("[mandatory, false]"), ("mandatory", "false"))
        self.assertEqual(parse_bracket_setting("[CustomKey, a,b]"), ("customkey", "a,b"))
        for invalid in ("[missing]", "[bad key, true]", "{mandatory:true}",
                        "[mandatory, true] extra", "[mandatory, " + "x" * 2048 + "]"):
            self.assertIsNone(parse_bracket_setting(invalid))
        settings = ["[mandatory, false]", "[requiredowngradejustification, true]",
                    "[teamworkmandatory, ]", "[powerbimandatory, no]",
                    "[UnknownKey, retained]", "[broken]"]
        states, leftovers = classify_publishing_settings(settings)
        self.assertIs(states["mandatory"], False)
        self.assertIs(states["requiredowngradejustification"], True)
        self.assertEqual(states["teamworkmandatory"], "None")
        self.assertEqual(states["powerbimandatory"], "Unrecognized source value")
        self.assertEqual(leftovers, tuple(settings[3:]))
        duplicated, leftovers = classify_publishing_settings(["[mandatory, true]", "[mandatory, false]"])
        self.assertEqual(duplicated["mandatory"], "Ambiguous duplicate setting")
        self.assertEqual(len(leftovers), 2)

    def test_publishing_switches_render_only_explicit_values(self):
        key = "purview:label-publishing-policies"
        body = json.loads(fixture({key: "captured"}))
        body["results"][0]["records"][0]["Settings"] = [
            "[mandatory, false]", "[requiredowngradejustification, true]",
            "[teamworkmandatory, ]", "[powerbimandatory, true]",
            "[UnknownKey, retained]"]
        snapshot = validate_purview_fixture((key,), json.dumps(body).encode())
        section = build_purview_fixture_section(snapshot)
        blocks = []
        section.add_content(blocks, next(c for c in section.categories if c.key == key),
                            4, iter(range(1, 30)))
        rows = [row for block in blocks if getattr(block, "rows", None) for row in block.rows]
        self.assertIn(("Mandatory labeling for files and email", "Off"), rows)
        self.assertIn(("Require justification when lowering or removing a label", "On"), rows)
        self.assertIn(("Mandatory labeling for meetings and calendar events", "Not available"), rows)
        self.assertIn(("Mandatory labeling for Fabric and Power BI content", "On"), rows)
        # Unmapped settings are listed as returned instead of a generic verification paragraph.
        self.assertIn(("unknownkey", "retained"), rows)
        self.assertFalse(any("require verification" in getattr(block, "value", "") for block in blocks))

    def test_documented_advanced_rule_json_is_bounded_and_keeps_nested_logic(self):
        rule = json.dumps({"Version": "1.0", "Condition": {"Operator": "And", "SubConditions": [
            {"ConditionName": "ContentContainsSensitiveInformation", "Value": [{"groups": [
                {"sensitivetypes": [{"name": "Synthetic type"}]}]}]},
            {"Operator": "Not", "SubConditions": [
                {"ConditionName": "SentTo", "Value": ["synthetic@example.invalid"]}]}]}})
        parsed = parse_documented_advanced_rule(rule)
        self.assertEqual([(depth, name) for depth, name, _ in parsed],
                         [(0, "AND"), (1, "ContentContainsSensitiveInformation"),
                          (1, "NOT"), (2, "SentTo")])
        for invalid in ('{"Version":"1.0","Version":"2.0","Condition":{}}',
                        '{"Version":"1.0","Condition":{"Operator":"X","SubConditions":[]}}',
                        '{"Version":"1.0","Condition":{"ConditionName":"SentTo"}}',
                        '{"Version":"1.0","Condition":{"ConditionName":"SentTo","Value":[]},"extra":1}',
                        "{" + " " * 16384 + "}"):
            self.assertIsNone(parse_documented_advanced_rule(invalid))
        long_rule = json.dumps({"Version": "1.0", "Condition": {
            "ConditionName": "ContentContainsWords", "Value": ["Synthetic " + "x" * 3000]}})
        self.assertEqual(parse_documented_advanced_rule(long_rule)[0][1], "ContentContainsWords")

    def test_live_label_flags_and_rule_size_statuses_remain_distinct(self):
        keys = ("purview:sensitivity-labels", "purview:dlp-rules")
        body = live_fixture({key: "captured" for key in keys})
        label = body["results"][0]["records"][0]
        label.update(EncryptionEnabled=False, ApplyContentMarkingHeaderEnabled=True,
                     ApplyContentMarkingFooterEnabled=None)
        rule = body["results"][1]["records"][0]
        rule["AdvancedRule"] = {"overLimit": True}
        snapshot = validate_purview_collection(keys, json.dumps(body).encode(),
                                               verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        section = build_purview_section(snapshot)
        blocks = []
        section.add_content(blocks, next(c for c in section.categories if c.key == keys[0]),
                            4, iter(range(1, 20)))
        rows = [row for block in blocks if getattr(block, "rows", None) for row in block.rows]
        self.assertIn(("Access control", "Encryption disabled"), rows)
        # Footer null without an interpreted LabelActions list stays Not available, never Not configured.
        self.assertIn(("Content marking", "Header: Enabled\nFooter: Not available\nWatermark: Not available"), rows)
        self.assertFalse(any("Watermark enabled" in str(row) for row in rows))
        self.assertEqual(snapshot.results[1].records[0]["AdvancedRule"], {"overLimit": True})
        bad = json.loads(json.dumps(body))
        bad["results"][0]["records"][0]["EncryptionEnabled"] = "False"
        with self.assertRaises(PurviewValidationError):
            validate_purview_collection(keys, json.dumps(bad).encode(),
                                        verified_tenant_id=TENANT, verified_operator_id=OPERATOR)

    def test_four_fixed_sources_and_independent_statuses(self):
        statuses = dict(zip(CATEGORIES, ("captured", "empty", "permission_denied", "retrieval_failed")))
        snapshot = validate_purview_fixture(tuple(CATEGORIES), fixture(statuses))
        self.assertEqual([item.command for item in snapshot.results], [item[1] for item in CATEGORIES.values()])
        self.assertEqual([item.status for item in snapshot.results], list(statuses.values()))
        section = build_purview_fixture_section(snapshot)
        self.assertEqual([category.label for category in section.categories if not category.structural],
                         [item[0] for key, item in CATEGORIES.items() if key != "purview:dlp-rules"])
        self.assertTrue(all(category.source.name.startswith("Synthetic") for category in section.categories
                            if not category.structural))
        blocks = []
        section.add_content(blocks, next(c for c in section.categories if c.key == list(CATEGORIES)[0]),
                            4, iter(range(1, 10)))
        inventory = next(block for block in blocks if getattr(block, "headers", None) == OVERVIEW_COLUMNS[list(CATEGORIES)[0]])
        self.assertEqual(inventory.rows[0][0], "Synthetic purview:sensitivity-labels")
        self.assertEqual(inventory.headers,
                         ("Name", "Priority", "Scope", "Created by", "Last modified"))
        self.assertEqual(inventory.kind, "inventory")
        denied = []
        section.add_content(denied, next(c for c in section.categories if c.key == list(CATEGORIES)[2]),
                            4, iter(range(1, 10)))
        self.assertFalse(denied)

    def test_synthetic_docx_keeps_statuses_and_shared_format(self):
        from m365_final_config_docx import build_m365_report
        selected = tuple(CATEGORIES)
        snapshot = validate_purview_fixture(selected, fixture({key: "captured" for key in selected}))
        section = build_purview_fixture_section(snapshot)
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client",
                                     "00000000-0000-0000-0000-000000000001", [section])
        doc = Document(io.BytesIO(data))
        text = "\n".join(paragraph.text for paragraph in doc.paragraphs)
        self.assertIn("Microsoft Purview", text)
        self.assertIn("DLP Policies", text)
        self.assertNotIn("3.2.2 DLP Rules", text)
        # Appendix A was removed on 2026-12-16 (owner decision): the provenance stays in the internal collection source.
        self.assertIn("Synthetic Microsoft Purview structural fixture", section.source.name + section.source.description)
        for internal in ("Collection Scope and Limitations", "Collection Coverage", "Appendix",
                         "Synthetic Microsoft Purview structural fixture"):
            self.assertNotIn(internal, text)
        self.assertGreaterEqual(len(doc.tables), 4)
        self.assertTrue(any(p.style.name == "TOC 4" and "General Labels" in p.text
                            for p in doc.paragraphs))
        self.assertFalse(any(p.style.name == "TOC 5" for p in doc.paragraphs))
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            self.assertIn(b'TOC \\o "1-4"', package.read("word/document.xml"))

    def test_selected_dlp_workbook_keeps_nested_conditions_and_rule_links(self):
        from m365_final_config_docx import build_m365_report
        keys = ("purview:dlp-policies", "purview:dlp-rules")
        body = live_fixture({key: "captured" for key in keys})
        general_id = "11111111-1111-1111-1111-111111111111"
        m4d_id = "22222222-2222-2222-2222-222222222222"
        body["results"][0]["records"] = [{"Name": "General policy", "Guid": general_id},
                                        {"Name": "[M4D] Policy", "Guid": m4d_id}]
        condition = {"Version": "1.0", "Condition": {"Operator": "And", "SubConditions": [
            {"ConditionName": "ContentContainsSensitiveInformation",
             "Value": [{f"Field{i}": f"Synthetic value {i}" for i in range(12)}]}]}}
        body["results"][1]["records"] = [
            {"Name": "General rule", "Policy": general_id},
            {"Name": "M4D rule", "Policy": m4d_id, "AdvancedRule": json.dumps(condition),
             "BlockAccess": False, "NotifyUser": [], "GenerateIncidentReport": []},
            {"Name": "M4D opaque rule", "Policy": m4d_id,
             "AdvancedRule": "Synthetic uninterpreted source condition"}]
        snapshot = validate_purview_collection(keys, json.dumps(body).encode(),
                                               verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        filtered = select_purview_report_groups(snapshot, {"shared": ["m4d"]})
        section = build_purview_section(filtered)
        blocks = []
        section.add_content(blocks, next(c for c in section.categories if c.key == keys[0]),
                            4, iter(range(1, 100)))
        self.assertTrue(any("Conditions & Exceptions worksheet" in getattr(block, "value", "")
                            for block in blocks))
        self.assertFalse(any(getattr(block, "headers", ()) == ("Rule", "Setting", "Configuration")
                             and len(block.rows) > 8 for block in blocks))
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client", str(TENANT), [section])
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            self.assertIn("word/embeddings/Purview_DLP.xlsx", package.namelist())
            relationships = package.read("word/_rels/document.xml.rels")
            self.assertIn(b"embeddings/Purview_DLP.xlsx", relationships)
            self.assertNotIn(b'TargetMode="External"', relationships)
            with zipfile.ZipFile(io.BytesIO(package.read("word/embeddings/Purview_DLP.xlsx"))) as workbook:
                names = workbook.namelist()
                self.assertFalse(any("vba" in name.lower() or "externallink" in name.lower()
                                     for name in names))
                meta = workbook.read("xl/workbook.xml")
                for name in (b"DLP Policies", b"DLP Rules", b"Conditions &amp; Exceptions",
                             b"Actions", b"Notifications &amp; Alerts", b"Locations &amp; Scope"):
                    self.assertIn(name, meta)
                strings = workbook.read("xl/sharedStrings.xml")
                self.assertIn(b"M4D rule", strings)
                self.assertIn(b"22222222-2222-2222-2222-222222222222", strings)
                self.assertIn(b"AND", strings)
                self.assertIn(b"Synthetic value 11", strings)
                self.assertIn(b"Synthetic uninterpreted source condition", strings)
                self.assertNotIn(b"General rule", strings)

    def test_labels_only_report_has_no_dlp_workbook(self):
        from m365_final_config_docx import build_m365_report
        key = "purview:sensitivity-labels"
        snapshot = validate_purview_fixture((key,), fixture({key: "captured"}))
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client", str(TENANT),
                                     [build_purview_fixture_section(snapshot)])
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            self.assertFalse(any(name.startswith("word/embeddings/") for name in package.namelist()))

    def test_rejects_live_claim_commands_and_unapproved_properties(self):
        key = "purview:sensitivity-labels"
        base = json.loads(fixture({key: "captured"}))
        for change in (
            lambda body: body.update(provenance="live"),
            lambda body: body["results"][0].update(command="Set-Label"),
            lambda body: body["results"][0]["records"][0].update(Policy="unverified"),
            lambda body: body["results"][0]["records"][0].update(Name="Bearer secret"),
            lambda body: body["results"][0].update(capturedAt="2026-12-02T09:00:00+08:00"),
            lambda body: body["results"][0].update(status="permission_denied"),
        ):
            body = json.loads(json.dumps(base))
            change(body)
            with self.assertRaises(PurviewValidationError):
                validate_purview_fixture((key,), json.dumps(body).encode())
        with self.assertRaises(PurviewValidationError):
            validate_purview_fixture((key,), b'{"provenance":"synthetic","provenance":"live","results":[]}')
        with self.assertRaises(PurviewValidationError):
            validate_purview_fixture((key,), b"x" * (MAX_PAYLOAD_BYTES + 1))

    def test_limits_duplicate_names_and_partial_preservation(self):
        key = "purview:dlp-rules"
        body = json.loads(fixture({key: "captured"}))
        body["results"][0]["records"] = [{"Name": f"Fixture {i}"} for i in range(2001)]
        with self.assertRaises(PurviewValidationError):
            validate_purview_fixture((key,), json.dumps(body).encode())
        body["results"][0]["records"] = [{"Name": "Fixture"}, {"Name": "fixture"}]
        with self.assertRaises(PurviewValidationError):
            validate_purview_fixture((key,), json.dumps(body).encode())
        body["results"][0]["records"] = [{"Name": "Fixture"}]
        body["results"][0]["status"] = "partial"
        snapshot = validate_purview_fixture((key,), json.dumps(body).encode())
        self.assertEqual((snapshot.results[0].status, len(snapshot.results[0].records)), ("partial", 1))

    def test_oversized_fixture_inventory_uses_shared_embedded_excel(self):
        from m365_final_config_docx import build_m365_report
        key = "purview:dlp-policies"
        body = json.loads(fixture({key: "captured"}))
        body["results"][0]["records"] = [{"Name": f"Synthetic policy {i}"} for i in range(80)]
        snapshot = validate_purview_fixture((key,), json.dumps(body).encode())
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client",
                                     "00000000-0000-0000-0000-000000000001",
                                     [build_purview_fixture_section(snapshot)])
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            embedded = [path for path in package.namelist()
                        if path.startswith("word/embeddings/") and path.endswith(".xlsx")]
            self.assertEqual(len(embedded), 1)
            with zipfile.ZipFile(io.BytesIO(package.read(embedded[0]))) as workbook:
                self.assertFalse(any("vba" in path.lower() or "externallink" in path.lower()
                                     for path in workbook.namelist()))
                strings = workbook.read("xl/sharedStrings.xml")
                self.assertIn(b"Synthetic policy 0", strings)
                self.assertIn(b"Synthetic policy 79", strings)

    def test_optional_fields_preserve_null_missing_and_reject_invalid(self):
        key = "purview:sensitivity-labels"
        body = json.loads(fixture({key: "captured"}))
        body["results"][0]["records"] = [
            {"Name": "Synthetic label", "DisplayName": None, "Priority": 0},
            {"Name": "Synthetic label 2", "ContentType": "File"},
        ]
        snapshot = validate_purview_fixture((key,), json.dumps(body).encode())
        blocks = []
        section = build_purview_fixture_section(snapshot)
        section.add_content(blocks, next(c for c in section.categories if c.key == key), 4, iter(range(1, 10)))
        inventory = next(block for block in blocks if getattr(block, "headers", None) == OVERVIEW_COLUMNS[key])
        self.assertEqual(inventory.rows[0], ("Synthetic label", "0", "Not available", "Not available", "Not available"))
        self.assertEqual(inventory.rows[1][:2], ("Synthetic label 2", "Not available"))
        body["results"][0]["records"][0]["Priority"] = False
        with self.assertRaises(PurviewValidationError):
            validate_purview_fixture((key,), json.dumps(body).encode())

    def test_guid_relationships_only_with_complete_sources(self):
        keys = tuple(CATEGORIES)
        body = json.loads(fixture({key: "captured" for key in keys}))
        label_id = "11111111-1111-1111-1111-111111111111"
        policy_id = "22222222-2222-2222-2222-222222222222"
        body["results"][0]["records"][0]["Guid"] = label_id
        body["results"][1]["records"][0]["Labels"] = [label_id]
        body["results"][2]["records"][0]["Guid"] = policy_id
        body["results"][3]["records"][0]["Policy"] = policy_id
        body["results"][3]["records"][0]["AdvancedRule"] = json.dumps({
            "Version": "1.0", "Condition": {"ConditionName": "SentTo", "Value": ["synthetic@example.invalid"]}})
        snapshot = validate_purview_fixture(keys, json.dumps(body).encode())
        self.assertEqual(relationship_counts(snapshot, keys[0], keys[1], "Guid", "Labels"),
                         {"status": "complete", "matched": 1, "unmatched": 0})
        self.assertEqual(relationship_counts(snapshot, keys[2], keys[3], "Guid", "Policy"),
                         {"status": "complete", "matched": 1, "unmatched": 0})
        del body["results"][2]["records"][0]["Guid"]
        snapshot = validate_purview_fixture(keys, json.dumps(body).encode())
        self.assertEqual(relationship_counts(snapshot, keys[2], keys[3], "Guid", "Policy")["status"], "unverified")
        body["results"][2]["records"][0]["Guid"] = "00000000-0000-0000-0000-000000000000"
        snapshot = validate_purview_fixture(keys, json.dumps(body).encode())
        self.assertEqual(relationship_counts(snapshot, keys[2], keys[3], "Guid", "Policy")["status"], "unverified")

    def test_mixed_service_document_keeps_purview_provenance(self):
        from m365_final_config_agents import CollectionSource, ReportCategory, ServiceSection
        from m365_final_config_docx import build_m365_report
        key = "purview:dlp-rules"
        snapshot = validate_purview_fixture((key,), fixture({key: "captured"}))
        other = ServiceSection("entra", "Microsoft Entra ID",
                               (ReportCategory("entra:overview", "Tenant Overview", ()),),
                               CollectionSource("Synthetic Entra fixture", "No tenant read."))
        purview = build_purview_fixture_section(snapshot)
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client",
                                     "00000000-0000-0000-0000-000000000001", [other, purview])
        text = "\n".join(paragraph.text for paragraph in Document(io.BytesIO(data)).paragraphs)
        self.assertIn("Microsoft Entra ID", text)
        self.assertIn("Microsoft Purview", text)
        # Appendix A was removed on 2026-12-16 (owner decision): each service keeps its provenance internally only.
        self.assertIn("Synthetic Microsoft Purview structural fixture", purview.source.name + purview.source.description)
        self.assertNotIn("Synthetic Microsoft Purview structural fixture", text)

    def test_verified_live_types_and_identifier_relationships(self):
        keys = tuple(CATEGORIES)
        body = live_fixture({key: "captured" for key in keys})
        label_id = "11111111-1111-1111-1111-111111111111"
        policy_id = "22222222-2222-2222-2222-222222222222"
        body["results"][0]["records"][0].update(DisplayName="", Priority=0,
                                                   ContentType="File", Guid=label_id)
        body["results"][1]["records"][0]["Labels"] = ["Synthetic display label"]
        body["results"][2]["records"][0].update(Mode="Enable", Priority=1, Guid=policy_id)
        body["results"][3]["records"][0].update(Policy=policy_id, Priority=0)
        snapshot = validate_purview_collection(keys, json.dumps(body).encode(),
                                               verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        self.assertEqual(snapshot.verified_operator_id, OPERATOR)
        self.assertEqual(relationship_counts(snapshot, keys[0], keys[1], "Guid", "Labels")["status"], "unverified")
        self.assertEqual(relationship_counts(snapshot, keys[2], keys[3], "Guid", "Policy")["matched"], 1)
        body["results"][1]["records"][0]["Labels"] = [label_id]
        snapshot = validate_purview_collection(keys, json.dumps(body).encode(),
                                               verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        self.assertEqual(relationship_counts(snapshot, keys[0], keys[1], "Guid", "Labels")["matched"], 1)
        with self.assertRaises(PurviewValidationError):
            validate_purview_fixture(keys, json.dumps(body).encode())

    def test_reference_hierarchy_and_only_verified_dlp_joins(self):
        keys = tuple(CATEGORIES)
        body = json.loads(fixture({key: "captured" for key in keys}))
        policy_id = "22222222-2222-2222-2222-222222222222"
        body["results"][0]["records"] = [
            {"Name": "Label one", "DisplayName": "First label", "ContentType": "File"},
            {"Name": "Label two", "DisplayName": None}]
        body["results"][2]["records"][0]["Guid"] = policy_id
        body["results"][3]["records"][0]["Policy"] = policy_id
        body["results"][3]["records"][0]["AdvancedRule"] = json.dumps({
            "Version": "1.0", "Condition": {"ConditionName": "SentTo", "Value": ["synthetic@example.invalid"]}})
        snapshot = validate_purview_fixture(keys, json.dumps(body).encode())
        section = build_purview_fixture_section(snapshot)
        parents = {category.key: category.parent for category in section.categories}
        self.assertEqual(parents["purview:sensitivity-labels"], "purview:information-protection")
        self.assertEqual(parents["purview:dlp-policies"], "purview:data-loss-prevention")
        labels = []
        section.add_content(labels, next(c for c in section.categories if c.key == keys[0]),
                            4, iter(range(1, 30)))
        self.assertEqual([block.value for block in labels if getattr(block, "level", None) == 4],
                         ["1 General Labels"])
        self.assertEqual([block.value for block in labels if getattr(block, "level", None) == 5],
                         ["1.1 First label", "1.2 Label two"])
        policies = []
        section.add_content(policies, next(c for c in section.categories if c.key == keys[2]),
                            4, iter(range(1, 30)))
        self.assertTrue(any(getattr(block, "value", "") == "Summary of DLP Rules" for block in policies))
        self.assertEqual([block.value for block in policies if getattr(block, "level", None) == 6],
                         ["Policy Overview", "Summary of DLP Rules", "Conditions & Exceptions",
                          "Actions", "User Notifications", "Incident Reports & Alerts", "Policy Mode"])
        body["results"][3]["status"] = "partial"
        partial = validate_purview_fixture(keys, json.dumps(body).encode())
        section = build_purview_fixture_section(partial)
        policies = []
        section.add_content(policies, next(c for c in section.categories if c.key == keys[2]),
                            4, iter(range(1, 30)))
        # The rules that were read are matched by GUID and shown; the list is never presented as complete.
        self.assertTrue(any(getattr(block, "value", "") == "Summary of DLP Rules" for block in policies))
        self.assertTrue(any("this list may be incomplete" in str(getattr(block, "value", "")) for block in policies))

    def test_dlp_mode_and_empty_policy_tip_wording(self):
        policy_key, rule_key = "purview:dlp-policies", "purview:dlp-rules"
        body = json.loads(fixture({policy_key: "captured", rule_key: "captured"}))
        policy_id = "22222222-2222-2222-2222-222222222222"
        body["results"][0]["records"][0].update(Guid=policy_id, Mode="Enable", Enabled=True)
        body["results"][1]["records"][0].update(
            Policy=policy_id, BlockAccess=False, NotifyPolicyTipCustomText="")

        def render():
            section = build_purview_fixture_section(
                validate_purview_fixture((policy_key, rule_key), json.dumps(body).encode()))
            blocks = []
            section.add_content(blocks, next(c for c in section.categories if c.key == policy_key),
                                4, iter(range(1, 30)))
            return blocks

        def rows(blocks):
            return [row for block in blocks for row in getattr(block, "rows", ())]

        blocks = render()
        prose = " ".join(str(getattr(block, "value", "")) for block in blocks)
        self.assertIn(("Policy mode", "On"), rows(blocks))
        self.assertIn(("Enabled", "On"), rows(blocks))
        # Enable and Enabled configure enforcement; without a distribution status deployment is not confirmed.
        self.assertIn(("Enforcement", "Configured to enforce rule actions; deployment not confirmed "
                                      "(distribution status: not available)"), rows(blocks))
        self.assertNotIn("simulation mode", prose)
        self.assertNotIn("User Overrides", prose)
        self.assertIn(("Synthetic purview:dlp-rules", "Policy tip text", "None"), rows(blocks))
        # BlockAccess False alone is not reported as an action or as "no restrictions".
        self.assertIn(("Synthetic purview:dlp-rules", "Configured actions",
                       "Block access: No\nOther action settings: Not available"), rows(blocks))

        body["results"][0]["records"][0]["Enabled"] = False
        self.assertIn(("Enforcement", "Not enforced: the policy is turned off"), rows(render()))
        body["results"][0]["records"][0]["Enabled"] = True
        body["results"][0]["records"][0]["Mode"] = "TestWithoutNotifications"
        mode_rows = rows(render())
        self.assertIn(("Policy mode", "Simulation - no user notifications"), mode_rows)
        self.assertIn(("Enforcement", "Not enforced: simulation mode"), mode_rows)
        self.assertFalse(any("enforced when" in str(row) for row in mode_rows))

    def test_reference_overviews_use_verified_values_and_explicit_gaps(self):
        keys = tuple(CATEGORIES)
        body = json.loads(fixture({key: "captured" for key in keys}))
        policy_id = "22222222-2222-2222-2222-222222222222"
        body["results"][0]["records"][0].update(
            DisplayName="Visible label", Priority=2, ContentType="File", Guid=policy_id)
        body["results"][1]["records"][0]["Labels"] = ["unverified reference"]
        body["results"][2]["records"][0].update(Guid=policy_id, Priority=3, Mode="Enable")
        body["results"][3]["records"][0].update(Policy=policy_id, Priority=4)
        section = build_purview_fixture_section(validate_purview_fixture(keys, json.dumps(body).encode()))
        overviews = {}
        for key in keys[:3]:
            blocks = []
            section.add_content(blocks, next(c for c in section.categories if c.key == key),
                                4, iter(range(1, 30)))
            overviews[key] = next(block for block in blocks if getattr(block, "headers", None) == OVERVIEW_COLUMNS[key])
        labels = overviews[keys[0]]
        self.assertEqual(labels.headers,
                         ("Name", "Priority", "Scope", "Created by", "Last modified"))
        self.assertEqual(labels.rows[0],
                         ("Visible label", "2", "Files", "Not available", "Not available"))
        self.assertEqual(overviews[keys[1]].headers,
                         ("Name", "Priority", "Created by", "Last modified"))
        self.assertEqual(overviews[keys[1]].rows[0][1:],
                         ("Not available", "Not available", "Not available"))
        self.assertEqual(overviews[keys[2]].headers,
                         ("Name", "Priority", "Mode", "Enabled", "Last modified"))
        self.assertEqual(overviews[keys[2]].rows[0][1:],
                         ("3", "On", "Not available", "Not available"))
        self.assertNotIn(keys[3], (category.key for category in section.categories))
        dlp = next(category for category in section.categories if category.key == keys[2])
        self.assertEqual([command for command, _ in dlp.results],
                         ["Get-DlpCompliancePolicy", "Get-DlpComplianceRule"])
        publishing = []
        section.add_content(publishing, next(c for c in section.categories if c.key == keys[1]),
                            4, iter(range(1, 30)))
        self.assertEqual([block.value for block in publishing if getattr(block, "level", None) == 6],
                         ["Policy Overview", "Published Labels", "Administrative Units", "Policy Assignments",
                          "Policy Settings", "Default Settings"])

    def test_dlp_mode_labels_and_rules_only_legacy_selection(self):
        policy_key, rule_key = "purview:dlp-policies", "purview:dlp-rules"
        for raw, expected in (("Enable", "On"), ("Disable", "Off"),
                              ("TestWithNotifications", "Simulation - with user notifications"),
                              ("TestWithoutNotifications", "Simulation - no user notifications"),
                              ("FutureMode", "FutureMode")):
            body = json.loads(fixture({policy_key: "captured"}))
            body["results"][0]["records"][0]["Mode"] = raw
            section = build_purview_fixture_section(validate_purview_fixture((policy_key,), json.dumps(body).encode()))
            blocks = []
            section.add_content(blocks, next(c for c in section.categories if c.key == policy_key),
                                4, iter(range(1, 20)))
            inventory = next(block for block in blocks if getattr(block, "headers", None) == OVERVIEW_COLUMNS[policy_key])
            self.assertEqual(inventory.rows[0][2], expected)
            self.assertTrue(any(getattr(block, "value", "") == "Policy Mode" for block in blocks))
        only_rules = build_purview_fixture_section(
            validate_purview_fixture((rule_key,), fixture({rule_key: "captured"})))
        self.assertIn(rule_key, [category.key for category in only_rules.categories])

    def test_pilot_verified_scalar_dates_lists_and_false_are_preserved(self):
        keys = tuple(CATEGORIES)
        body = json.loads(fixture({key: "captured" for key in keys}))
        body["results"][0]["records"][0].update(
            Tooltip="Synthetic user description", CreatedBy="Synthetic creator",
            WhenChanged="2026-12-02T03:04:05", Settings=["Synthetic setting"],
            LabelActions=[], ParentId=None)
        body["results"][1]["records"][0].update(
            Priority=0, WhenChanged="2026-12-02T03:04:05Z", Settings=[],
            ExchangeLocation=[{"Name": "Synthetic target", "Type": 1}],
            ExchangeLocationException=[])
        body["results"][2]["records"][0].update(
            Enabled=False, DistributionStatus="Synthetic status",
            WhenChanged="2026-12-02T03:04:05+08:00",
            Guid="22222222-2222-2222-2222-222222222222")
        body["results"][2]["records"][0]["EndpointDlpLocation"] = [
            {"Name": "Synthetic endpoint", "Type": 2}]
        body["results"][3]["records"][0].update(
            Policy="22222222-2222-2222-2222-222222222222", BlockAccess=False,
            NotifyUser=[], GenerateAlert=["Synthetic alert"],
            WhenChanged="2026-12-02T03:04:05")
        snapshot = validate_purview_fixture(keys, json.dumps(body).encode())
        self.assertIs(snapshot.results[2].records[0]["Enabled"], False)
        self.assertIs(snapshot.results[3].records[0]["BlockAccess"], False)
        section = build_purview_fixture_section(snapshot)
        label_blocks, policy_blocks = [], []
        section.add_content(label_blocks, next(c for c in section.categories if c.key == keys[0]),
                            4, iter(range(1, 30)))
        section.add_content(policy_blocks, next(c for c in section.categories if c.key == keys[2]),
                            4, iter(range(1, 30)))
        inventory = next(block for block in label_blocks if getattr(block, "headers", None) == OVERVIEW_COLUMNS[keys[0]])
        self.assertEqual(inventory.rows[0][3:],
                         ("Synthetic creator", "02 Dec 2026, 03:04:05 (timezone not provided)"))
        policy_overview = next(block for block in policy_blocks if getattr(block, "rows", None)
                               and ("Last modified", "02 Dec 2026, 03:04:05 UTC+08:00") in block.rows)
        self.assertNotIn("Enabled", [row[0] for row in policy_overview.rows])
        self.assertTrue(any(("Enabled", "Off") in block.rows for block in policy_blocks
                            if getattr(block, "rows", None)))
        self.assertTrue(any(("Description for users", "Synthetic user description") in
                            block.rows for block in label_blocks if getattr(block, "rows", None)))
        # BlockAccess False with RestrictAccess not collected is not summarised as "no action".
        self.assertTrue(any(("Synthetic purview:dlp-rules", "Not available", "Not available",
                             "Block access: No\nOther action settings: Not available",
                             "02 Dec 2026, 03:04:05 (timezone not provided)") in block.rows
                            for block in policy_blocks if getattr(block, "rows", None)))
        self.assertTrue(any(("Synthetic purview:dlp-rules", "Policy tip text", "Not available") in block.rows
                            for block in policy_blocks if getattr(block, "rows", None)))
        self.assertTrue(any(row[:2] == ("Endpoint devices", "Synthetic endpoint")
                            for block in policy_blocks for row in getattr(block, "rows", ())))
        for invalid in ("2026-12-02T03:04:05-25:00", "2026-02-30T03:04:05", "local time"):
            bad = json.loads(json.dumps(body))
            bad["results"][0]["records"][0]["WhenChanged"] = invalid
            with self.assertRaises(PurviewValidationError):
                validate_purview_fixture(keys, json.dumps(bad).encode())
        for bad_entry in ({"Name": "Synthetic target"}, {"Name": "Synthetic target", "Type": "1"},
                          {"Name": "Synthetic target", "Type": 1, "unexpected": True}):
            bad = json.loads(json.dumps(body))
            bad["results"][1]["records"][0]["ExchangeLocation"] = [bad_entry]
            with self.assertRaises(PurviewValidationError):
                validate_purview_fixture(keys, json.dumps(bad).encode())

    def test_live_missing_null_invalid_denied_and_partial(self):
        keys = tuple(CATEGORIES)
        body = live_fixture(dict(zip(keys, ("partial", "empty", "permission_denied", "retrieval_failed"))))
        body["results"][0]["records"] = [{"Name": "Synthetic label", "DisplayName": None,
                                          "ContentType": {"invalidType": True}}]
        body["results"][0]["invalidRecords"] = 1
        snapshot = validate_purview_collection(keys, json.dumps(body).encode(),
                                               verified_tenant_id=TENANT, verified_operator_id=OPERATOR)
        self.assertEqual([item.status for item in snapshot.results],
                         ["partial", "empty", "permission_denied", "retrieval_failed"])
        section = build_purview_section(snapshot)
        blocks = []
        section.add_content(blocks, next(c for c in section.categories if c.key == keys[0]),
                            4, iter(range(1, 10)))
        inventory = next(block for block in blocks if getattr(block, "headers", None) == OVERVIEW_COLUMNS[keys[0]])
        self.assertEqual(inventory.rows[0],
                         ("Synthetic label", "Not available", "Not available",
                          "Not available", "Not available"))
        detail = next(block for block in blocks if getattr(block, "headers", None) ==
                      ("Setting", "Configuration status") and
                      any(row[0] == "Scope" for row in block.rows))
        self.assertIn(("Scope", "Not available"), detail.rows)
        captured_with_invalid_field = json.loads(json.dumps(body))
        captured_with_invalid_field["results"][0]["status"] = "captured"
        captured_with_invalid_field["results"][0]["invalidRecords"] = 0
        category = next(item for item in build_purview_section(validate_purview_collection(
            keys, json.dumps(captured_with_invalid_field).encode(),
            verified_tenant_id=TENANT, verified_operator_id=OPERATOR)).categories
            if item.key == keys[0])
        self.assertEqual(category.results[0][1]["status"], "partial")
        self.assertIn("Invalid projected fields: 1", category.results[0][1]["message"])
        body["results"][0]["status"] = "captured"
        with self.assertRaises(PurviewValidationError):
            validate_purview_collection(keys, json.dumps(body).encode(),
                                        verified_tenant_id=TENANT, verified_operator_id=OPERATOR)

    def test_purview_task_preparation_and_docx_reuse(self):
        from entra_api import prepare_purview_export
        from m365_final_config_docx import build_m365_report
        from m365_final_config_agents import entra_service_section
        key = "purview:sensitivity-labels"
        body = live_fixture({key: "captured"})
        body["results"][0]["records"] = [{"Name": f"Synthetic label {index}"} for index in range(80)]
        collected = json.dumps({"verifiedTenantId": str(TENANT), "verifiedOperatorId": str(OPERATOR),
                                "payload": body})
        selected = json.dumps([key])
        snapshot_wire = json.dumps({"tenant": str(TENANT), "captured": WHEN, "rows": []})
        render_args, exchange, defender, purview = prepare_purview_export(
            "Fixture Project", "Fixture Client", selected, snapshot_wire, None, collected)
        self.assertIsNone(exchange)
        self.assertIsNone(defender)
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            docx = build_m365_report(render_args[0], render_args[1], render_args[2],
                                     [build_purview_section(purview)])
        with zipfile.ZipFile(io.BytesIO(docx)) as package:
            self.assertTrue(any(name.startswith("word/embeddings/") and name.endswith(".xlsx")
                                for name in package.namelist()))
        entra_rows = [{"category": "overview", "result": {"status": "captured", "data": {"id": str(TENANT)}}}]
        mixed_wire = json.dumps({"tenant": str(TENANT), "captured": WHEN, "rows": entra_rows})
        mixed_args, _, _, purview = prepare_purview_export(
            "Fixture Project", "Fixture Client", json.dumps(["overview", key]), mixed_wire, None, collected)
        entra = entra_service_section("Fixture Client", mixed_args[3], mixed_args[4])
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            mixed = build_m365_report(mixed_args[0], mixed_args[1], mixed_args[2],
                                      [entra, build_purview_section(purview)])
        text = "\n".join(paragraph.text for paragraph in Document(io.BytesIO(mixed)).paragraphs)
        self.assertIn("Microsoft Entra ID", text)
        self.assertIn("Microsoft Purview", text)
        for report in (docx, mixed):
            distribution = Document(io.BytesIO(report)).tables[1]
            self.assertEqual([[cell.text for cell in row.cells] for row in distribution.rows],
                             [["Name", "Position / Team"], ["Fixture Client", "IT Team"], ["Enfrasys Solutions Sdn Bhd", "IT Team"]])

    def test_purview_task_rejects_dlp_rules_without_policies(self):
        from entra_api import prepare_purview_export, prepare_mixed_intune_export
        from fastapi import HTTPException
        rules, policies = "purview:dlp-rules", "purview:dlp-policies"
        snapshot = json.dumps({"tenant": str(TENANT), "captured": WHEN, "rows": []})
        def collected(keys):
            return json.dumps({"verifiedTenantId": str(TENANT), "verifiedOperatorId": str(OPERATOR),
                               "payload": live_fixture({key: "captured" for key in keys})})
        for keys in ((rules,), ("purview:sensitivity-labels", rules)):
            with self.subTest(keys=keys), self.assertRaises(HTTPException) as error:
                prepare_purview_export("Fixture Project", "Fixture Client", json.dumps(keys), snapshot, None,
                                       collected(keys))
            self.assertEqual(error.exception.status_code, 400)
        intune = json.dumps({"verifiedTenantId": str(TENANT), "verifiedOperatorId": str(OPERATOR),
                             "capturedAt": "2026-12-02T01:00:00+00:00",
                             "responses": {"/deviceManagement/deviceCompliancePolicies": {"value": []}}})
        mixed = ["intune:device-compliance", policies, rules]
        prepare_mixed_intune_export("Fixture Project", "Fixture Client", json.dumps(mixed), snapshot, None, intune,
                                    purview_collected=collected((policies, rules)))
        with self.assertRaises(HTTPException) as error:
            prepare_mixed_intune_export("Fixture Project", "Fixture Client",
                                        json.dumps(["intune:device-compliance", rules]), snapshot, None, intune,
                                        purview_collected=collected((rules,)))
        self.assertEqual(error.exception.status_code, 400)
        # Policy-attached rules remain valid.
        _, _, _, purview = prepare_purview_export("Fixture Project", "Fixture Client",
                                                  json.dumps([policies, rules]), snapshot, None,
                                                  collected((policies, rules)))
        self.assertEqual([result.category_id for result in purview.results], [policies, rules])

    def test_purview_task_validates_group_scope_after_collection(self):
        from entra_api import prepare_purview_export
        from fastapi import HTTPException
        key = "purview:sensitivity-labels"
        body = live_fixture({key: "captured"})
        body["results"][0]["records"] = [{"Name": "General label"}, {"Name": "[M4D] Label"}]
        collected = json.dumps({"verifiedTenantId": str(TENANT), "verifiedOperatorId": str(OPERATOR),
                                "payload": body})
        snapshot = json.dumps({"tenant": str(TENANT), "captured": WHEN, "rows": []})
        args = ("Fixture Project", "Fixture Client", json.dumps([key]), snapshot, None, collected)
        _, _, _, filtered = prepare_purview_export(*args, purview_groups=json.dumps({key: ["m4d"]}))
        self.assertEqual([record["Name"] for record in filtered.results[0].records], ["[M4D] Label"])
        _, _, _, legacy = prepare_purview_export(*args)
        self.assertEqual(len(legacy.results[0].records), 2)
        compact = json.loads(collected)
        compact["reportGroups"] = ["m4d"]
        _, _, _, shared = prepare_purview_export(*args[:5], json.dumps(compact))
        self.assertEqual([record["Name"] for record in shared.results[0].records], ["[M4D] Label"])
        for bad in ('{"purview:sensitivity-labels":["m4d"],"purview:sensitivity-labels":["demo"]}',
                    json.dumps({key: ["unknown"]}), json.dumps({"purview:dlp-policies": ["m4d"]})):
            with self.assertRaises(HTTPException) as error:
                prepare_purview_export(*args, purview_groups=bad)
            self.assertEqual(error.exception.status_code, 400)

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell 5.1 is required")
    def test_windows_worker_serializes_verified_guid_without_network(self):
        source = (Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts").read_text()
        match = re.search(r"const purviewImportScript = String\.raw`(.*?)`;", source, re.S)
        self.assertIsNotNone(match)
        mock = r'''
$script:connected = $false
function Import-Module { param($Name, $RequiredVersion, $ErrorAction) }
function Get-ConnectionInformation {
    if ($script:connected) { [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$true;
        CertificateAuthentication=$false; TenantID='00000000-0000-0000-0000-000000000001' } }
}
function Connect-IPPSSession { param($AccessToken,$UserPrincipalName,$CommandName,$ShowBanner,$EnableErrorReporting,$ErrorAction)
    $script:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm,$ErrorAction) $script:connected = $false }
function Get-Command { param($Name,[switch]$ListImported,$ErrorAction)
    if ($Name -eq 'Get-DlpCompliancePolicy') {
        return [pscustomobject]@{ Name=$Name; CommandType='Function'; ModuleName='tmp_mock';
            Parameters=@{ IncludeExtendedProperties=[pscustomobject]@{
                ParameterType=[bool]; ParameterSets=@{ '__AllParameterSets'=$true } } } }
    }
    [pscustomobject]@{ Name=$Name }
}
function Get-Label { param([switch]$IncludeDetailedLabelActions,$ErrorAction)
    $settings = [Collections.ArrayList]::new()
    [void]$settings.Add([pscustomobject]@{ Name='Sensitive nested value'; Enabled=$true })
    [void]$settings.Add('[mandatory, true]')
    $actions = [Collections.ArrayList]::new()
    [void]$actions.Add('{"Type":"Sensitivity","Settings":[{"Key":"mandatory","Value":"Sensitive nested value"}]}')
    [pscustomobject]@{ Name='Synthetic A'; DisplayName=$null; Priority=0; ContentType='File';
        Guid=[guid]'11111111-1111-1111-1111-111111111111'; Settings=$settings;
        LabelActions=$actions; Tooltip='Synthetic description'; EncryptionEnabled=$false;
        ApplyContentMarkingHeaderEnabled=$true; ApplyContentMarkingFooterEnabled=$null;
        WhenChanged=[datetime]::SpecifyKind([datetime]'2026-12-02T03:04:05',[DateTimeKind]::Unspecified) }
    [pscustomobject]@{ Name='Synthetic B'; ContentType='Email';
        Guid=[guid]'22222222-2222-2222-2222-222222222222' }
}
function Get-LabelPolicy {
    $labels = [Collections.ArrayList]::new()
    [void]$labels.Add([guid]'11111111-1111-1111-1111-111111111111')
    $targets = [Collections.ArrayList]::new()
    [void]$targets.Add([pscustomobject]@{ Name='Synthetic target'; Type=1 })
    $settings = [Collections.ArrayList]::new()
    [void]$settings.Add('[defaultlabelid, 11111111-1111-1111-1111-111111111111]')
    [pscustomobject]@{ Name='Synthetic publish policy'; Labels=$labels; ExchangeLocation=$targets;
        Settings=$settings }
}
function Get-DlpCompliancePolicy { param([bool]$IncludeExtendedProperties,$ErrorAction)
    [pscustomobject]@{ Name='Synthetic DLP policy'; Mode='Enable'; Priority=1;
        Guid=[guid]'33333333-3333-3333-3333-333333333333' }
}
function Get-DlpComplianceRule {
    [pscustomobject]@{ Name='Synthetic DLP rule'; Priority=0;
        Policy=[guid]'33333333-3333-3333-3333-333333333333'; BlockAccess=$false }
}
'''
        import tempfile
        temporary = Path(tempfile.mkdtemp(prefix="purview-offline-"))
        self.addCleanup(shutil.rmtree, temporary)
        script_path = temporary / "replay.ps1"
        script_path.write_text(mock + match.group(1), encoding="utf-8-sig")
        completed = subprocess.run(["powershell.exe", "-NoLogo", "-NoProfile", "-NonInteractive",
                                    "-ExecutionPolicy", "RemoteSigned",
                                    "-File", str(script_path)],
                                   input=json.dumps({"token": "synthetic", "tenant": str(TENANT),
                                                     "operator": "synthetic@example.invalid",
                                                     "command": "Get-Label", "readOnly": True, "collect": True}),
                                   text=True, capture_output=True, timeout=20, check=False)
        self.assertEqual(completed.returncode, 0, completed.stderr[:800])
        result = json.loads(completed.stdout.strip())
        self.assertEqual((result["connection"], result["sessionIdentity"], result["cleanup"]),
                         ("accepted", "verified", "confirmed"))
        self.assertEqual((result["execution"], result["count"]), ("captured", 2), result)
        self.assertEqual(result["fields"]["Guid"]["types"], ["System.Guid"])
        self.assertIsNone(result["records"][0]["DisplayName"])
        self.assertNotIn("Priority", result["records"][1])
        self.assertEqual(result["records"][0]["Guid"], "11111111-1111-1111-1111-111111111111")
        self.assertEqual(result["records"][0]["WhenChanged"], "2026-12-02T03:04:05.0000000")
        self.assertIs(result["records"][0]["EncryptionEnabled"], False)
        self.assertIs(result["records"][0]["ApplyContentMarkingHeaderEnabled"], True)
        self.assertIsNone(result["records"][0]["ApplyContentMarkingFooterEnabled"])
        self.assertEqual(len(result["records"][0]["LabelActions"]), 1)
        self.assertEqual(result["records"][0]["Settings"], {"invalidType": True})
        structural = subprocess.run(["powershell.exe", "-NoLogo", "-NoProfile", "-NonInteractive",
                                     "-ExecutionPolicy", "RemoteSigned", "-File", str(script_path)],
                                    input=json.dumps({"token": "synthetic", "tenant": str(TENANT),
                                                      "operator": "synthetic@example.invalid",
                                                      "command": "Get-Label", "readOnly": True}),
                                    text=True, capture_output=True, timeout=20, check=False)
        self.assertEqual(structural.returncode, 0, structural.stderr[:800])
        self.assertNotIn("Sensitive nested value", structural.stdout)
        shape = json.loads(structural.stdout.strip())["fields"]["Settings"]
        self.assertEqual((shape["present"], shape["missing"], shape["minElements"], shape["maxElements"]),
                         (1, 1, 2, 2))
        self.assertEqual(shape["members"]["Enabled"], ["System.Boolean"])
        detailed = subprocess.run(["powershell.exe", "-NoLogo", "-NoProfile", "-NonInteractive",
                                   "-ExecutionPolicy", "RemoteSigned", "-File", str(script_path)],
                                  input=json.dumps({"token": "synthetic", "tenant": str(TENANT),
                                                    "operator": "synthetic@example.invalid",
                                                    "command": "Get-Label", "readOnly": True,
                                                    "detailShape": True}),
                                  text=True, capture_output=True, timeout=20, check=False)
        self.assertEqual(detailed.returncode, 0, detailed.stderr[:800])
        self.assertNotIn("Sensitive nested value", detailed.stdout)
        detail_result = json.loads(detailed.stdout.strip())
        self.assertEqual(detail_result["execution"], "captured")
        self.assertEqual(detail_result["detailShapes"]["LabelActions"]["formats"]["json_object"], 1)
        self.assertIn("Settings", detail_result["detailShapes"]["LabelActions"]["keys"])
        for command, expected_format, expected_key in (
                ("Get-Label", "bracket_pair", "mandatory"),
                ("Get-LabelPolicy", "bracket_pair", "defaultlabelid")):
            targeted = subprocess.run(["powershell.exe", "-NoLogo", "-NoProfile", "-NonInteractive",
                                       "-ExecutionPolicy", "RemoteSigned", "-File", str(script_path)],
                                      input=json.dumps({"token": "synthetic", "tenant": str(TENANT),
                                                        "operator": "synthetic@example.invalid",
                                                        "command": command, "readOnly": True, "targeted": True}),
                                      text=True, capture_output=True, timeout=20, check=False)
            self.assertEqual(targeted.returncode, 0, targeted.stderr[:800])
            self.assertNotIn("Sensitive nested value", targeted.stdout)
            target_result = json.loads(targeted.stdout.strip())
            self.assertEqual(target_result["cleanup"], "confirmed")
            self.assertEqual(target_result["count"], 2 if command == "Get-Label" else 1)
            self.assertEqual(target_result["targeted"]["formats"][expected_format], 1)
            self.assertEqual(target_result["targeted"]["knownKeys"][expected_key], 1)
        metadata = subprocess.run(["powershell.exe", "-NoLogo", "-NoProfile", "-NonInteractive",
                                   "-ExecutionPolicy", "RemoteSigned", "-File", str(script_path)],
                                  input=json.dumps({"token": "synthetic", "tenant": str(TENANT),
                                                    "operator": "synthetic@example.invalid",
                                                    "command": "Get-DlpCompliancePolicy", "readOnly": True,
                                                    "targeted": True}),
                                  text=True, capture_output=True, timeout=20, check=False)
        self.assertEqual(metadata.returncode, 0, metadata.stderr[:800])
        metadata_result = json.loads(metadata.stdout.strip())
        self.assertEqual(metadata_result["execution"], "metadata_captured")
        self.assertEqual(metadata_result["count"], 0)
        self.assertEqual(metadata_result["targeted"]["parameterType"], "System.Boolean")
        self.assertEqual(metadata_result["cleanup"], "confirmed")
        for command, field in (("Get-LabelPolicy", "Labels"),
                               ("Get-DlpCompliancePolicy", "Guid"),
                               ("Get-DlpComplianceRule", "Policy")):
            replay = subprocess.run(["powershell.exe", "-NoLogo", "-NoProfile", "-NonInteractive",
                                     "-ExecutionPolicy", "RemoteSigned",
                                     "-File", str(script_path)],
                                    input=json.dumps({"token": "synthetic", "tenant": str(TENANT),
                                                      "operator": "synthetic@example.invalid",
                                                      "command": command, "readOnly": True, "collect": True}),
                                    text=True, capture_output=True, timeout=20, check=False)
            self.assertEqual(replay.returncode, 0, "The offline PowerShell worker failed.")
            observed = json.loads(replay.stdout.strip())
            self.assertEqual((observed["execution"], observed["count"], observed["cleanup"]),
                             ("captured", 1, "confirmed"), command)
            self.assertIn(field, observed["records"][0])
            if field == "Labels":
                self.assertEqual(observed["fields"][field]["types"], ["System.Collections.ArrayList"])
                self.assertEqual(observed["records"][0][field], ["11111111-1111-1111-1111-111111111111"])
                self.assertEqual(observed["records"][0]["ExchangeLocation"],
                                 [{"Name": "Synthetic target", "Type": 1}])
            else:
                self.assertEqual(observed["fields"][field]["types"], ["System.Guid"])
            if command == "Get-DlpComplianceRule":
                self.assertIs(observed["records"][0]["BlockAccess"], False)


if __name__ == "__main__":
    unittest.main()
