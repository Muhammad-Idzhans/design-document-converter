"""Offline Purview refinement tests: label, publishing and DLP presentation without an IPPS connection."""

import test_offline  # noqa: F401  (first: keeps tests offline)
import io
import json
import unittest
import zipfile
from unittest.mock import patch

from docx import Document

from test_purview import fixture, TENANT  # noqa: F401  (also applies the shared environment patch)
from purview_config import (CATEGORIES, PurviewValidationError, access_control_summary,
                            advanced_rule_status, build_purview_fixture_section, content_marking_summary,
                            dlp_action_summary, dlp_alert_rows, dlp_notification_rows, dlp_rule_actions,
                            label_index, parse_bracket_setting, parse_label_actions, publishing_defaults,
                            readable_condition_path, readable_scope, resolve_label, validate_purview_fixture)

LABELS, PUBLISHING, POLICIES, RULES = tuple(CATEGORIES)
LABEL_GUID = "33333333-3333-3333-3333-333333333333"
POLICY_GUID = "22222222-2222-2222-2222-222222222222"


def action(kind, subtype, **settings):
    return json.dumps({"Type": kind, "SubType": subtype,
                       "Settings": [{"Key": key, "Value": value} for key, value in settings.items()]})


def snapshot(records_by_key):
    body = json.loads(fixture({key: "captured" for key in records_by_key}))
    for result in body["results"]:
        result["records"] = records_by_key[result["categoryId"]]
    return validate_purview_fixture(tuple(records_by_key), json.dumps(body).encode())


def render(records_by_key, key):
    section = build_purview_fixture_section(snapshot(records_by_key))
    blocks = []
    section.add_content(blocks, next(c for c in section.categories if c.key == key), 4, iter(range(1, 200)))
    return blocks


def rows(blocks):
    """Table rows; a compact status table carries its | Status | value | pair as the header row."""
    found = []
    for block in blocks:
        if getattr(block, "kind", None) == "status":
            found.append(tuple(block.headers))
        found.extend(getattr(block, "rows", ()) or ())
    return found


def text(blocks):
    return " ".join(str(getattr(block, "value", "")) for block in blocks)


def headings(blocks, level):
    return [block.value for block in blocks if getattr(block, "level", None) == level]


class LabelRefinementTests(unittest.TestCase):
    def test_multiline_tooltip_comment_and_settings_are_accepted_but_other_controls_rejected(self):
        tooltip = "First line\r\nSecond line\twith tab"
        comment = "Admin note\nline two"
        setting = "[tooltipnote, First\nSecond]"
        snap = snapshot({LABELS: [{"Name": "Label", "Tooltip": tooltip, "Comment": comment,
                                   "Settings": [setting]}]})
        record = snap.results[0].records[0]
        self.assertEqual((record["Tooltip"], record["Comment"]), (tooltip, comment))
        self.assertEqual(parse_bracket_setting(setting), ("tooltipnote", "First\nSecond"))
        for field, bad in (("Tooltip", "bell\x07"), ("Comment", "escape\x1b"), ("Settings", ["[a, b\x0c]"]),
                           ("Name", "line\nbreak")):
            with self.assertRaises(PurviewValidationError, msg=field):
                snapshot({LABELS: [{"Name": "Label", field: bad} if field != "Name" else {"Name": bad}]})
        blocks = render({LABELS: [{"Name": "Label", "Tooltip": tooltip, "Comment": ""}]}, LABELS)
        self.assertIn(("Description for users", "First line\nSecond line\twith tab"), rows(blocks))
        # An empty administrative comment is omitted from the metadata table, as before.
        self.assertNotIn("Comment", [row[0] for row in rows(blocks)])

    def test_tooltip_missing_null_and_empty_stay_distinct(self):
        missing = rows(render({LABELS: [{"Name": "Label"}]}, LABELS))
        null = rows(render({LABELS: [{"Name": "Label", "Tooltip": None}]}, LABELS))
        self.assertIn(("Description for users", "Not available"), missing)
        self.assertIn(("Description for users", "None"), null)

    def test_access_control_states_require_evidence(self):
        enabled = parse_label_actions([action("encrypt", None, disabled="false", protectiontype="Template")])[0]
        self.assertEqual(access_control_summary({"EncryptionEnabled": True}, enabled),
                         "Encryption enabled\nAdministrator-defined permissions")
        self.assertEqual(access_control_summary({"EncryptionEnabled": False}, ()), "Encryption disabled")
        complete = {"EncryptionEnabled": None, "LabelActions": []}
        self.assertEqual(access_control_summary(complete, ()), "Not configured")
        # Missing flag, or null flag with uninterpreted actions, never becomes Not configured or None.
        self.assertEqual(access_control_summary({"LabelActions": []}, ()), "Not available")
        uninterpreted = {"EncryptionEnabled": None, "LabelActions": ['{"Type":"unknown","SubType":null,"Settings":[]}']}
        self.assertEqual(access_control_summary(uninterpreted, ()), "Not available")
        rights_only = parse_label_actions([action("encrypt", None, protectiontype="UserDefined")])[0]
        self.assertEqual(access_control_summary({}, rights_only), "Configured; whether it is turned on is not available")

    def test_content_marking_summary_does_not_infer_enabled_from_configuration(self):
        header = parse_label_actions([action("applycontentmarking", "header", text="Header text")])[0]
        record = {"ApplyContentMarkingHeaderEnabled": None, "ApplyContentMarkingFooterEnabled": False,
                  "ApplyWaterMarkingEnabled": True, "LabelActions": []}
        self.assertEqual(content_marking_summary(record, header),
                         "Header: Configured; whether it is turned on is not available\nFooter: Disabled\nWatermark: Enabled")
        none_record = {"ApplyContentMarkingHeaderEnabled": None, "ApplyContentMarkingFooterEnabled": None,
                       "ApplyWaterMarkingEnabled": None, "LabelActions": []}
        self.assertEqual(content_marking_summary(none_record, ()), "Not configured")
        self.assertEqual(content_marking_summary({}, ()),
                         "Header: Not available\nFooter: Not available\nWatermark: Not available")

    def test_scope_translation_keeps_unverified_tokens(self):
        self.assertEqual(readable_scope("File, Email, Site, UnifiedGroup"),
                         "Files, Email, Sites, Microsoft 365 Groups")
        self.assertEqual(readable_scope("Teamwork, SchematizedData, PurviewAssets"),
                         "Teamwork, SchematizedData, PurviewAssets")

    def test_auto_labeling_meetings_and_parent_label_are_explicit(self):
        blocks = render({LABELS: [{"Name": "Parent", "Guid": LABEL_GUID, "ParentId": None},
                                  {"Name": "Child", "ParentId": LABEL_GUID}]}, LABELS)
        found = rows(blocks)
        self.assertIn(("Auto-labeling for files and emails", "Not available"), found)
        self.assertIn(("Meetings settings", "Not available"), found)
        self.assertIn(("Parent label", "None"), found)
        self.assertIn(("Parent label", "Parent"), found)

    def test_unknown_label_action_is_counted_not_dropped(self):
        rows_, unknown = parse_label_actions([action("encrypt", None, disabled="maybe")])
        self.assertEqual(unknown, 1)
        self.assertIn(("Encryption: Status", "Not available"), rows_)


class PublishingRefinementTests(unittest.TestCase):
    def labels(self):
        return [{"Name": "Confidential", "DisplayName": "Confidential (shown)", "Guid": LABEL_GUID},
                {"Name": "Shown", "DisplayName": "Public"}]

    def test_published_labels_resolve_by_name_or_guid_never_display_name(self):
        snap = snapshot({LABELS: self.labels(), PUBLISHING: [{"Name": "Policy"}]})
        index = label_index(snap)
        self.assertEqual(resolve_label(LABEL_GUID, index)["Name"], "Confidential")
        self.assertEqual(resolve_label("confidential", index)["Name"], "Confidential")
        self.assertIsNone(resolve_label("Public", index))  # display name only
        blocks = render({LABELS: self.labels(),
                         PUBLISHING: [{"Name": "Policy", "Labels": ["Confidential", "Public", LABEL_GUID]}]},
                        PUBLISHING)
        table = next(block for block in blocks if getattr(block, "headers", None)
                     == ("No", "Published label", "Label reference", "Label ID"))
        self.assertEqual(tuple(table.rows), (("1", "Confidential (shown)", "Confidential", LABEL_GUID),
                                      ("2", "Public", "Public", "Not available"),
                                      ("3", "Confidential (shown)", LABEL_GUID, LABEL_GUID)))

    def test_publishing_status_tables_and_no_configuration_summary(self):
        blocks = render({PUBLISHING: [{"Name": "Policy", "Labels": [], "ExchangeLocation": [],
                                       "ExchangeLocationException": [{"Name": "Excluded", "Type": 1}]}]},
                        PUBLISHING)
        self.assertNotIn("Configuration Summary", headings(blocks, 6))
        found = rows(blocks)
        self.assertIn(("Status", "None"), found)  # published labels
        self.assertIn(("Status", "Not available"), found)  # administrative units
        self.assertIn(("Exchange mailboxes and groups", "None", "Excluded"), found)
        self.assertNotIn("All users", text(blocks) + str(found))

    def test_default_settings_never_hardcode_none(self):
        index = label_index(snapshot({LABELS: self.labels()}))
        # A key absent from the returned settings is not set (removing an advanced setting removes its key); settings
        # that were not returned are Not available. Neither ever reads None.
        absent = dict(publishing_defaults([], index))
        self.assertEqual(set(absent.values()), {"Not set"})
        self.assertEqual(set(dict(publishing_defaults(None, index)).values()), {"Not available"})
        values = dict(publishing_defaults(["[outlookdefaultlabel, None]",
                                           f"[teamworkdefaultlabelid, {LABEL_GUID}]",
                                           "[powerbidefaultlabelid, unknown-ref]"], index))
        self.assertEqual(values["Default label for emails"], "None")
        self.assertEqual(values["Default label for meetings and calendar events"], "Confidential (shown)")
        self.assertEqual(values["Default label for Fabric and Power BI content"], "unknown-ref")
        self.assertNotIn("Default label for documents", values)  # no documented setting key
        self.assertNotIn("Default label for sites and groups", values)
        self.assertEqual(dict(publishing_defaults(None, index))["Default label for emails"], "Not available")

    def test_unmapped_and_uninterpreted_settings_are_listed(self):
        blocks = render({PUBLISHING: [{"Name": "Policy", "Settings": ["[customkey, value]", "free text"]}]},
                        PUBLISHING)
        self.assertIn("Additional Policy Settings", text(blocks))
        found = rows(blocks)
        self.assertIn(("customkey", "value"), found)
        self.assertTrue(any(row[0] == "Other entry" for row in found))


class DlpRefinementTests(unittest.TestCase):
    def test_block_access_states(self):
        self.assertIn(("Block access to matched content", "Yes"), dlp_rule_actions({"BlockAccess": True}))
        self.assertIn(("Block access to matched content", "No"), dlp_rule_actions({"BlockAccess": False}))
        self.assertIn(("Block access to matched content", "Not available"), dlp_rule_actions({}))
        self.assertIn(("Block access to matched content", "Not available"),
                      dlp_rule_actions({"BlockAccess": {"invalidType": True}}))
        with self.assertRaises(PurviewValidationError):
            snapshot({POLICIES: [{"Name": "P"}], RULES: [{"Name": "R", "BlockAccess": "true"}]})

    def test_restrict_access_validation_and_summary(self):
        restrict = [{"Setting": "UploadText", "Value": "Block"}, {"Setting": "ExcludeContentProcessing",
                                                                  "Value": "Audit"}]
        snap = snapshot({POLICIES: [{"Name": "P"}], RULES: [{"Name": "R", "RestrictAccess": restrict}]})
        rule = snap.results[1].records[0]
        # The earlier two-key projection is still accepted and read through the same entry model.
        self.assertIn(("Restrict access: Upload text", "Block"), dlp_rule_actions(rule))
        self.assertIn(("Restrict access: Copilot content processing", "Audit"), dlp_rule_actions(rule))
        self.assertEqual(dlp_action_summary({"BlockAccess": True, "RestrictAccess": restrict}),
                         "Block access\nRestrict access: 2 (Audit 1, Block 1)")
        self.assertEqual(dlp_action_summary({"BlockAccess": False, "RestrictAccess": []}),
                         "Block access: No\nRestrict access: None\nOther action settings: Not available")
        self.assertEqual(dlp_action_summary({"BlockAccess": False}),
                         "Block access: No\nOther action settings: Not available")
        self.assertEqual(dlp_action_summary({}), "Not available")
        for bad in ([{"Setting": "A"}], [{"Setting": "", "Value": "Block"}], [{"Setting": "A", "Value": 1}],
                    [{"Setting": "A", "Value": "B", "Extra": "C"}]):
            with self.assertRaises(PurviewValidationError):
                snapshot({POLICIES: [{"Name": "P"}], RULES: [{"Name": "R", "RestrictAccess": bad}]})

    def test_notifications_and_alerts_keep_flags_and_recipients_separate(self):
        notify = dict(dlp_notification_rows({"NotifyUser": ["LastModifier", "SiteAdmin", "a@example.invalid"],
                                             "NotifyPolicyTipCustomText": "Line 1\nLine 2"}))
        self.assertEqual(notify["Notify users"], "Last modifier\nSite administrator\na@example.invalid")
        self.assertEqual(notify["Policy tip text"], "Line 1\nLine 2")
        crlf = dict(dlp_notification_rows({"NotifyPolicyTipCustomText": "A\r\nB\rC"}))
        self.assertEqual(crlf["Policy tip text"], "A\nB\nC")
        self.assertEqual(dict(dlp_notification_rows({}))["Notify users"], "Not available")
        self.assertEqual(dict(dlp_notification_rows({"NotifyUser": []}))["Notify users"], "None")
        alerts = dict(dlp_alert_rows({"GenerateAlert": ["true", "SiteAdmin"], "GenerateIncidentReport": []}))
        self.assertEqual(alerts, {"Incident report recipients": "None", "Generate alert": "True",
                                  "Alert recipients": "Site administrator"})
        recipients_only = dict(dlp_alert_rows({"GenerateAlert": ["a@example.invalid"]}))
        self.assertNotIn("Generate alert", recipients_only)  # recipients do not establish the Boolean
        self.assertEqual(dict(dlp_alert_rows({"GenerateAlert": []}))["Generate alert"], "None")
        self.assertEqual(dict(dlp_alert_rows({}))["Generate alert"], "Not available")

    def records(self, **rule):
        return {POLICIES: [{"Name": "Policy", "Guid": POLICY_GUID, "Mode": "TestWithNotifications",
                            "Enabled": True, "DistributionStatus": "Pending",
                            "ExchangeLocation": [{"Name": "All", "Type": 1}],
                            "SharePointLocation": [], "SharePointLocationException": []}],
                RULES: [{"Name": "Rule", "Policy": POLICY_GUID, "BlockAccess": True, **rule}]}

    def test_simulation_pending_and_locations(self):
        blocks = render(self.records(), POLICIES)
        found = rows(blocks)
        self.assertIn(("Distribution status", "Pending"), found)
        self.assertIn(("Enforcement", "Not enforced: simulation mode"), found)
        # The Exchange exclusion list was not returned: shown as such, never as None.
        self.assertIn(("Exchange", "All", "Not available"), found)
        self.assertIn(("SharePoint", "Not included", "Not applicable"), found)
        self.assertIn(("OneDrive", "Not available", "Not available"), found)
        self.assertNotIn("enforced when", str(found))

    def test_rule_tables_render_for_single_rule_and_condition_paths_are_readable(self):
        condition = {"Version": "1.0", "Condition": {"Operator": "And", "SubConditions": [
            {"ConditionName": "ContentContainsSensitiveInformation",
             "Value": [{"Groups": [{"Labels": [{"Name": "Confidential"}]}]}]}]}}
        blocks = render(self.records(AdvancedRule=json.dumps(condition)), POLICIES)
        self.assertEqual(headings(blocks, 6), ["Policy Overview", "Location & Scope", "Summary of DLP Rules",
                                               "Conditions & Exceptions", "Actions", "User Notifications",
                                               "Incident Reports & Alerts", "Policy Mode"])
        summary = next(block for block in blocks if getattr(block, "headers", None)
                       == ("Rule", "Priority", "Rule mode", "Configured actions", "Last modified"))
        self.assertEqual(summary.rows[0][3], "Block access")
        condition_table = next(block for block in blocks if getattr(block, "headers", None)
                               == ("Rule", "Condition", "Setting", "Configuration"))
        self.assertFalse(any(cell.startswith("/") for row in condition_table.rows for cell in row))
        self.assertEqual(readable_condition_path("/1/Groups/1/Labels/1/Name"), "Group 1 › Label 1 › Name")
        self.assertEqual(readable_condition_path("/MinCount"), "Minimum count")

    def test_advanced_rule_size_statuses(self):
        self.assertEqual(advanced_rule_status({}), "Not available")
        self.assertEqual(advanced_rule_status({"AdvancedRule": None}), "None")
        self.assertEqual(advanced_rule_status({"AdvancedRule": {"overLimit": True}}),
                         "Over the collection size limit")
        large = json.dumps({"Version": "1.0", "Condition": {"ConditionName": "SentTo",
                                                             "Value": ["x" * 20_000]}})
        snap = snapshot({POLICIES: [{"Name": "P", "Guid": POLICY_GUID}],
                         RULES: [{"Name": "R", "Policy": POLICY_GUID, "AdvancedRule": large}]})
        self.assertEqual(snap.results[1].records[0]["AdvancedRule"], large)
        with self.assertRaises(PurviewValidationError):
            snapshot({POLICIES: [{"Name": "P"}], RULES: [{"Name": "R", "AdvancedRule": "x" * 65_537}]})

    def test_rules_absent_uses_compact_status(self):
        blocks = render({POLICIES: [{"Name": "Policy", "Guid": POLICY_GUID}],
                         RULES: [{"Name": "Other", "Policy": "44444444-4444-4444-4444-444444444444"}]}, POLICIES)
        self.assertIn(("Status", "No DLP rules found for this policy"), rows(blocks))


class DlpCompletenessTests(unittest.TestCase):
    """The DLP workbook and text are called complete only when both sources were read completely."""
    COMPLETE = ("The embedded Purview_DLP.xlsx workbook contains the complete DLP policy and rule inventory, with "
                "worksheets for conditions and exceptions, actions, notifications and alerts, and locations.")
    RULE_SHEETS = ["DLP Rules", "Conditions & Exceptions", "Actions", "Notifications & Alerts"]

    def document(self, policies, rules, *, records=None, entra=False):
        """Text, table cells and DLP worksheets of a single or combined document for two source statuses."""
        from test_entra import embedded_sheets
        from m365_final_config_agents import CollectionSource, ReportCategory, ServiceSection
        from m365_final_config_docx import build_m365_report
        kept = records or {POLICIES: [{"Name": "Kept policy", "Guid": POLICY_GUID, "Mode": "Enable", "Enabled": True}],
                           RULES: [{"Name": "Kept rule", "Policy": POLICY_GUID, "Priority": 0, "BlockAccess": True}]}
        body = json.loads(fixture({POLICIES: policies, RULES: rules}))
        for result, status in zip(body["results"], (policies, rules)):
            result["records"] = kept[result["categoryId"]] if status in ("captured", "partial") else []
        section = build_purview_fixture_section(validate_purview_fixture((POLICIES, RULES), json.dumps(body).encode()))
        services = [section]
        if entra:
            services.insert(0, ServiceSection("entra", "Microsoft Entra ID", (ReportCategory(
                "entra:overview", "Tenant Overview", (), structural=True),), CollectionSource("Synthetic", "None")))
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client", str(TENANT), services)
        doc = Document(io.BytesIO(data))
        shown = "\n".join([paragraph.text for paragraph in doc.paragraphs]
                          + [cell.text for table in doc.tables for row in table.rows for cell in row.cells])
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            name = "word/embeddings/Purview_DLP.xlsx"
            embedded = name in package.namelist()
        sheets = {title: found[1:] for title, found in embedded_sheets(data, "Purview_DLP.xlsx").items()} if embedded else {}
        return shown, sheets

    def test_both_sources_read(self):
        for entra in (False, True):
            shown, sheets = self.document("captured", "captured", entra=entra)
            self.assertIn(self.COMPLETE, shown)
            self.assertEqual(list(sheets), ["DLP Policies", *self.RULE_SHEETS, "Locations & Scope"])
            self.assertEqual(sheets["DLP Rules"][0][1], "Kept rule")
            self.assertNotIn("not available, so", shown)

    def test_policies_read_but_rules_not(self):
        for status in ("retrieval_failed", "permission_denied", "unavailable"):
            for entra in (False, True):
                with self.subTest(status=status, combined=entra):
                    shown, sheets = self.document("captured", status, entra=entra)
                    self.assertNotIn("complete DLP", shown)
                    self.assertIn("contains the DLP policy inventory", shown)
                    self.assertIn("DLP rule information is not available, so the rules of these policies", shown)
                    self.assertIn("DLP rule information is not available", shown.split("\n"))
                    self.assertNotIn("No DLP rules", shown)
                    self.assertIn("Kept policy", shown)
                    # No empty rule worksheet that would read as zero rules; the policies and their locations stay.
                    self.assertEqual(list(sheets), ["DLP Policies", "Locations & Scope", "Availability"])
                    self.assertEqual(sheets["DLP Policies"][0][1], "Kept policy")
                    self.assertEqual(sheets["Availability"], [("DLP policies", "Available"),
                                                              ("DLP rules", "Not available")])

    def test_partial_rules_keep_what_was_read(self):
        shown, sheets = self.document("captured", "partial")
        self.assertNotIn("complete DLP", shown)
        self.assertIn("Some DLP rule information is not available, so the inventory may be incomplete.", shown)
        self.assertIn("this list may be incomplete", shown)
        self.assertIn("Kept rule", shown)
        self.assertEqual(sheets["DLP Rules"][0][1], "Kept rule")
        self.assertEqual(sheets["Availability"][1], ("DLP rules", "Incomplete"))
        # A policy without a rule among those that were read is never said to have none.
        records = {POLICIES: [{"Name": "Kept policy", "Guid": POLICY_GUID}], RULES: [
            {"Name": "Elsewhere", "Policy": "44444444-4444-4444-4444-444444444444"}]}
        shown, _ = self.document("captured", "partial", records=records)
        self.assertNotIn("No DLP rules", shown)
        self.assertIn("DLP rule information is not available", shown.split("\n"))

    def test_partial_policies_keep_their_rules(self):
        shown, sheets = self.document("partial", "captured")
        self.assertNotIn("complete DLP", shown)
        self.assertIn("Some DLP policy information is not available, so the inventory may be incomplete.", shown)
        self.assertIn("Kept rule", shown)
        self.assertEqual(sheets["Availability"], [("DLP policies", "Incomplete"), ("DLP rules", "Available")])

    def test_neither_source_read(self):
        for status in ("retrieval_failed", "permission_denied"):
            shown, sheets = self.document(status, status)
            self.assertEqual(sheets, {})
            self.assertIn("Not available", shown)
            self.assertNotIn("workbook", shown)
            self.assertNotIn("No records", shown)
            # Nothing was read, so no location (Power BI included) is reported as not included or without exclusions.
            for word in ("Power BI", "Not included", "Not applicable", "None"):
                self.assertNotIn(word, shown)

    def test_rules_without_readable_policies_are_not_lost(self):
        shown, sheets = self.document("permission_denied", "captured")
        self.assertEqual(sheets, {})
        self.assertIn("Kept rule", shown)
        self.assertIn("Not available", shown)

    def test_empty_tenant(self):
        shown, sheets = self.document("empty", "empty")
        self.assertEqual(sheets, {})
        self.assertIn("No records", shown)
        self.assertNotIn("Not available", shown)
        # Policies without any rule: a verified zero, so the complete inventory has empty rule worksheets.
        shown, sheets = self.document("captured", "empty")
        self.assertIn(self.COMPLETE, shown)
        self.assertIn("No DLP rules found for this policy", shown)
        self.assertEqual(sheets["DLP Rules"], [])

    def test_overview_step_receives_fixed_labels_only(self):
        import m365_final_config_agents as agents
        labels = ("Microsoft Purview", "DLP Policies")
        body = agents.overview_request_body(None, labels)
        self.assertEqual(json.loads(body["messages"][1]["content"]), list(labels))
        self.assertIn("do not mention coverage", " ".join(body["messages"][0]["content"].split()))


class DocumentRefinementTests(unittest.TestCase):
    def test_a_policy_with_many_rules_does_not_fail_the_document(self):
        """Each rule takes several rows, so 600 rules in one policy need a table of more than 2,000 rows."""
        records = {POLICIES: [{"Name": "Large policy", "Guid": POLICY_GUID, "Mode": "Enable", "Enabled": True}],
                   RULES: [{"Name": f"Rule {number}", "Policy": POLICY_GUID, "Priority": number, "GenerateAlert": ["true"],
                            "ReportSeverityLevel": "High", "GenerateIncidentReport": ["SiteAdmin"],
                            "AlertProperties": [{"Setting": "Threshold", "Value": "5"}]}
                           for number in range(600)]}
        shown, sheets = DlpCompletenessTests.document(self, "captured", "captured", records=records)
        self.assertIn(DlpCompletenessTests.COMPLETE, shown)
        self.assertEqual([row[1] for row in sheets["DLP Rules"]], [f"Rule {number}" for number in range(600)])

    def test_docx_and_workbook_structure(self):
        from m365_final_config_docx import build_m365_report
        records = DlpRefinementTests.records(None, NotifyUser=["Owner"], GenerateAlert=["true"],
                                              RestrictAccess=[{"Setting": "UploadText", "Value": "Block"}])
        records = {LABELS: [{"Name": "Label", "Guid": LABEL_GUID}],
                   PUBLISHING: [{"Name": "Policy", "Labels": [LABEL_GUID]}], **records}
        section = build_purview_fixture_section(snapshot(records))
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client", str(TENANT), [section])
        doc = Document(io.BytesIO(data))
        body = "\n".join(paragraph.text for paragraph in doc.paragraphs)
        self.assertNotIn("double-click", body)
        self.assertNotIn("Worksheet Object", body)
        self.assertIn("Detailed DLP Inventory", body)
        self.assertNotIn("Configuration Summary", body)
        self.assertNotIn("..", body.replace("...", ""))
        self.assertTrue(any(p.style.name.startswith("Caption") or p.text.startswith("Table ")
                            for p in doc.paragraphs))
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            self.assertIn(b'TOC \\o "1-4"', package.read("word/document.xml"))
            with zipfile.ZipFile(io.BytesIO(package.read("word/embeddings/Purview_DLP.xlsx"))) as workbook:
                meta = workbook.read("xl/workbook.xml")
                self.assertEqual(meta.count(b"<sheet "), 6)
                strings = workbook.read("xl/sharedStrings.xml")
                for header in (b"Configured actions", b"Block access", b"Restrict access",
                               b"Upload text", b"UploadText", b"Generate alert", b"Owner"):
                    self.assertIn(header, strings)
                for name in workbook.namelist():
                    if name.startswith("xl/worksheets/sheet"):
                        self.assertNotIn(b"<f>", workbook.read(name))


if __name__ == "__main__":
    unittest.main()
