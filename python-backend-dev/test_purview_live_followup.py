"""Offline tests for the Purview live-diagnostic follow-up: new projected properties, mappings and presentation.

All values are synthetic; no IPPS connection or tenant request is made.
"""

import test_offline  # noqa: F401  (first: keeps tests offline)
import io
import json
import re
import shutil
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from docx import Document

from test_purview import TENANT
from test_purview_refinement import LABEL_GUID, POLICY_GUID, headings, render, rows, snapshot, text
from purview_config import (CATEGORIES, CELL_PART, PurviewValidationError, access_control_summary,
                            administrative_units, build_purview_detail_workbook, build_purview_fixture_section,
                            content_marking_summary, dlp_action_items, dlp_action_summary, dlp_alert_rows,
                            dlp_configured_actions, dlp_notification_rows, dlp_returned_property_rows, label_conditions, label_detail_rows,
                            meeting_settings, parse_documented_advanced_rule, parse_label_actions,
                            policy_enforcement, readable_condition_rows, structured_locations)

LABELS, PUBLISHING, POLICIES, RULES = tuple(CATEGORIES)
OTHER_GUID = "44444444-4444-4444-4444-444444444444"
TEAMS = ("TeamsProtectionEnabled", "TeamsLobbyRestrictionEnforced", "TeamsLobbyBypassScope",
         "TeamsPresentersRestrictionEnforced", "TeamsAllowedPresenters", "TeamsWhoCanRecord",
         "TeamsRecordAutomatically", "TeamsAllowMeetingChat", "TeamsCopyRestrictionEnforced",
         "TeamsEndToEndEncryptionEnabled", "TeamsVideoWatermark")


def entries(*items):
    """Worker entry projection: each item is a list of (key, value) pairs; value UNSUPPORTED marks another shape."""
    return [{"Entries": [{"Key": key, "Unsupported": True} if value == "UNSUPPORTED" else {"Key": key, "Value": value}
                         for key, value in pairs]} for pairs in items]


def action(kind, subtype, **settings):
    return json.dumps({"Type": kind, "SubType": subtype,
                       "Settings": [{"Key": key, "Value": value} for key, value in settings.items()]})


def table(blocks, title_headers):
    return next(block for block in blocks if getattr(block, "headers", None) == title_headers)


ENDPOINT = entries([("setting", "CopyPaste"), ("value", "Block")],
                   [("setting", "RemovableMedia"), ("value", "Audit"), ("defaultmessage", "Line 1\nLine 2")],
                   [("setting", "UnallowedApps"), ("value", "Audit"), ("appgroup", "Synthetic app group")],
                   [("setting", "ScreenCapture"), ("value", "None")],
                   [("setting", "CloudEgress"), ("value", "Block"), ("cloudEgressGroup", "UNSUPPORTED"),
                    ("IsMonitoringSiteGroups", True), ("MonitoredSiteGroups", ["Group A", "Group B"])])
RESTRICT = entries([("setting", "ExcludeContentProcessing"), ("value", "Block")],
                   [("setting", "UploadText"), ("value", "Audit")],
                   [("value", "Block"), ("Location", "Synthetic")])


def dlp_records(policy=None, **rule):
    return {POLICIES: [{"Name": "Policy", "Guid": POLICY_GUID, "Mode": "Enable", "Enabled": True,
                        "DistributionStatus": "Pending", "IsSimulationPolicy": False, **(policy or {})}],
            RULES: [{"Name": "Rule", "Policy": POLICY_GUID, "Mode": "Enforce", "Disabled": False,
                     "BlockAccess": False, **rule}]}


class DlpActionTests(unittest.TestCase):
    def test_endpoint_restrictions_keep_actions_activities_and_additional_keys(self):
        snap = snapshot(dlp_records(EndpointDlpRestrictions=ENDPOINT))
        rule = snap.results[1].records[0]
        items = {item[1]: item for item in dlp_action_items(rule) if item[0] == "Endpoint restriction"}
        self.assertEqual(items["Copy to clipboard"][2:4], ("CopyPaste", "Block"))
        self.assertEqual(items["Copy to USB removable device"][3:5], ("Audit", "defaultmessage: Line 1\nLine 2"))
        self.assertEqual(items["Access by restricted apps"][4], "appgroup: Synthetic app group")
        # No documented activity name: the token is shown as returned, with the actual action value.
        self.assertEqual(items["ScreenCapture"][2:4], ("ScreenCapture", "None"))
        self.assertEqual(items["Upload to a restricted cloud service domain or access from an unallowed browser"][4],
                         "cloudEgressGroup: Not available; IsMonitoringSiteGroups: True; "
                         "MonitoredSiteGroups: Group A, Group B")
        self.assertEqual(dlp_action_summary(rule), "Endpoint restrictions: 5 (Audit 2, Block 2, None 1)")
        self.assertIn(("Copy to clipboard", "Block"), dlp_configured_actions(rule))
        self.assertNotIn("Block access to matched content", [activity for activity, _ in
                                                             dlp_configured_actions(rule)])

    def test_restrict_access_entries_without_setting_are_kept_not_named(self):
        snap = snapshot(dlp_records(RestrictAccess=RESTRICT))
        rule = snap.results[1].records[0]
        configured = dlp_configured_actions(rule)
        self.assertIn(("Copilot content processing", "Block"), configured)
        self.assertIn(("Upload text", "Audit"), configured)
        self.assertIn(("Entry without a setting", "Block"), configured)
        orphan = next(item for item in dlp_action_items(rule) if item[1] == "Entry without a setting")
        self.assertEqual((orphan[2], orphan[4]), ("Not available", "Location: Synthetic"))
        section = build_purview_fixture_section(snap)
        message = next(c for c in section.categories if c.key == POLICIES).results[1][1]["message"]
        self.assertIn("Action entries without a setting key (kept as returned): 1.", message)

    def test_restrict_access_and_endpoint_restrictions_are_separate_action_types(self):
        rule = snapshot(dlp_records(RestrictAccess=RESTRICT[:1], EndpointDlpRestrictions=ENDPOINT[:1])).results[1].records[0]
        kinds = {item[0]: item[1] for item in dlp_action_items(rule) if item[5]}
        self.assertEqual(kinds, {"Restrict access": "Copilot content processing",
                                 "Endpoint restriction": "Copy to clipboard"})

    def test_other_action_properties_are_not_conflated(self):
        rule = snapshot(dlp_records(BlockAccess=True, BlockAccessScope="PerAnonymousUser", RestrictWebGrounding=True,
                                    EnforcePortalAccess=False, EncryptRMSTemplate=None)).results[1].records[0]
        items = {item[0]: item for item in dlp_action_items(rule)}
        self.assertEqual(items["Block access"][3:5], ("Yes", 'Scope: People using an "Anyone with the link" link'))
        self.assertEqual(items["Web grounding"][3], "Blocked")
        portal = items["Related setting (not an action)"]
        self.assertEqual(portal[1:4], ("Encrypted message portal", "EnforcePortalAccess",
                                       "False"))
        self.assertFalse(portal[5])
        self.assertEqual(items["Encryption"][3], "None")
        self.assertEqual(dlp_action_summary(rule),
                         'Block access (People using an "Anyone with the link" link)\nWeb grounding blocked')

    def test_block_access_false_is_never_no_restriction(self):
        rule = snapshot(dlp_records(EndpointDlpRestrictions=ENDPOINT[:1], RestrictAccess=[],
                                    RestrictWebGrounding=False, EnforcePortalAccess=False,
                                    EncryptRMSTemplate=None)).results[1].records[0]
        self.assertEqual(dlp_action_summary(rule), "Endpoint restrictions: 1 (Block 1)")
        nothing = dict(rule, EndpointDlpRestrictions=None)
        self.assertEqual(dlp_action_summary(nothing), "None of the reported actions is configured")
        invalid = dict(rule, EndpointDlpRestrictions={"invalidType": True})
        self.assertEqual(dlp_action_summary(invalid), "Not available")

    def test_entry_validation_rejects_unprojected_shapes(self):
        for bad in ([{"Entries": [{"Key": "setting"}]}],
                    [{"Entries": [{"Key": "bad key", "Value": "x"}]}],
                    [{"Entries": [{"Key": "value", "Value": {"nested": "x"}}]}],
                    [{"Entries": [{"Key": "value", "Value": [1]}]}],
                    [{"Entries": [{"Key": "value", "Value": "a"}, {"Key": "VALUE", "Value": "b"}]}],
                    [{"Entries": [{"Key": "value", "Unsupported": False}]}],
                    [{"Entries": []}] * 129,
                    [{"Entries": [{"Key": "value", "Value": "Bearer abc.def"}]}]):
            with self.assertRaises(PurviewValidationError):
                snapshot(dlp_records(EndpointDlpRestrictions=bad))

    def test_word_actions_table_and_large_collections_use_workbook(self):
        blocks = render(dlp_records(EndpointDlpRestrictions=ENDPOINT, RestrictAccess=RESTRICT[:1]), POLICIES)
        summary = table(blocks, ("Rule", "Priority", "Rule mode", "Configured actions", "Last modified"))
        self.assertEqual(summary.rows[0][2:4], ("Enforce\nRule enabled",
                                                "Restrict access: 1 (Block 1)\n"
                                                "Endpoint restrictions: 5 (Audit 2, Block 2, None 1)"))
        actions = table(blocks, ("Rule", "Activity", "Configured action"))
        self.assertIn(("Rule", "Copy to clipboard", "Block"), actions.rows)
        self.assertIn(("Rule", "Copilot content processing", "Block"), actions.rows)
        self.assertIn("Configured actions take effect only when the policy enforces them", text(blocks))
        many = entries(*[[("setting", f"Setting{number}"), ("value", "Audit")] for number in range(30)])
        large = render(dlp_records(EndpointDlpRestrictions=many), POLICIES)
        self.assertIn("30 configured actions across 1 rules are summarized", text(large))
        self.assertFalse(any(getattr(block, "headers", None) == ("Rule", "Activity", "Configured action")
                             for block in large))


class EnforcePortalAccessTests(unittest.TestCase):
    """EnforcePortalAccess is documented only with ApplyBrandingTemplate (not collected): returned, never an action."""
    ENDPOINT_POLICY = {"EnforcementPlanes": ["Application"]}

    def test_true_is_a_returned_property_not_a_configured_action(self):
        rule = snapshot(dlp_records(self.ENDPOINT_POLICY, EnforcePortalAccess=True, RestrictWebGrounding=False,
                                    RestrictAccess=[], EndpointDlpRestrictions=ENDPOINT[:1],
                                    EncryptRMSTemplate=None)).results[1].records[0]
        self.assertNotIn("Encrypted message portal", dlp_action_summary(rule))
        self.assertEqual(dlp_action_summary(rule), "Endpoint restrictions: 1 (Block 1)")
        self.assertNotIn("Encrypted message portal",
                         [activity for activity, _ in dlp_configured_actions(rule)])
        alone = dict(rule, EndpointDlpRestrictions=None)
        self.assertEqual(dlp_action_summary(alone), "None of the reported actions is configured")
        self.assertEqual(dlp_returned_property_rows(rule),
                         (("Encrypted message portal", "True"),))

    def test_raw_states_are_kept(self):
        for source, shown in ((True, "True"), (False, "False"),
                              (None, "None")):
            rule = snapshot(dlp_records(EnforcePortalAccess=source)).results[1].records[0]
            self.assertEqual(dlp_returned_property_rows(rule)[0][1], shown)
        self.assertEqual(dlp_returned_property_rows({"Name": "Rule"}), ())
        self.assertEqual(dlp_returned_property_rows({"EnforcePortalAccess": {"invalidType": True}})[0][1],
                         "Not available")

    def test_word_and_workbook_present_it_consistently(self):
        records = dlp_records(self.ENDPOINT_POLICY, EnforcePortalAccess=True, EndpointDlpRestrictions=ENDPOINT[:1])
        blocks = render(records, POLICIES)
        self.assertNotIn("Encrypted message portal required", text(blocks))
        actions = table(blocks, ("Rule", "Activity", "Configured action"))
        self.assertEqual(actions.rows, [("Rule", "Copy to clipboard", "Block")])
        self.assertIn("Additional Rule Properties", [getattr(b, "value", None) for b in blocks])
        returned = table(blocks, ("Rule", "Property", "Value"))
        self.assertEqual(returned.rows, [("Rule", "Encrypted message portal",
                                          "True")])
        self.assertIn("It is not a configured action.", text(blocks))
        self.assertIn("custom branding template", text(blocks))
        self.assertNotIn("ApplyBrandingTemplate", text(blocks))
        sheets = read_workbook(build_purview_detail_workbook(snapshot(records)))
        portal = [row for row in sheets["Actions"] if "EnforcePortalAccess" in row]
        self.assertEqual(len(portal), 1)
        self.assertEqual(portal[0][2:6], ("Related setting (not an action)",
                                          "Encrypted message portal", "EnforcePortalAccess",
                                          "True"))
        self.assertIn("custom branding template", portal[0][6])
        self.assertFalse(any("Encrypted message portal required" in cell
                             for rows_ in sheets.values() for row in rows_ for cell in row))
        no_value = render(dlp_records(EndpointDlpRestrictions=ENDPOINT[:1]), POLICIES)
        self.assertNotIn("Additional Rule Properties", [getattr(b, "value", None) for b in no_value])


class NotificationTests(unittest.TestCase):
    def test_notification_and_alert_mappings(self):
        rule = snapshot(dlp_records(
            NotifyUser=["Owner"], NotifyUserType="Email,PolicyTip", NotifyPolicyTipDisplayOption="Dialog",
            NotifyAllowOverride=["WithJustification", "FalsePositive"], NotifyOverrideRequirements="SyntheticValue",
            GenerateIncidentReport=[], ReportSeverityLevel="High", GenerateAlert=["true", "a@example.invalid"],
            AlertProperties=entries([("AggregationType", "SimpleAggregation"), ("Threshold", 15),
                                     ("TimeWindow", 60), ("AlertBy", "UNSUPPORTED")]))).results[1].records[0]
        notify = dict(dlp_notification_rows(rule))
        self.assertEqual(notify["Notification type"], "Email and policy tip")
        self.assertEqual(notify["Policy tip display"], "Policy tip and pop-up dialog (Exchange)")
        self.assertEqual(notify["User overrides"], "Override with business justification\nReport a false positive")
        self.assertEqual(notify["Override requirements"], "SyntheticValue")
        alerts = dict(dlp_alert_rows(rule))
        # Severity is kept separate from the (empty) incident report; recipients never establish the Boolean.
        self.assertEqual((alerts["Incident report recipients"], alerts["Severity level"]), ("None", "High"))
        self.assertEqual((alerts["Generate alert"], alerts["Alert recipients"]), ("True", "a@example.invalid"))
        self.assertEqual(alerts["Alert property: Aggregation type"], "SimpleAggregation")
        self.assertEqual((alerts["Alert property: Threshold"], alerts["Alert property: Time window"]), ("15", "60"))
        self.assertEqual(alerts["Alert property: Alert by"], "Not available")
        self.assertNotIn("Generate alert", dict(dlp_alert_rows({"GenerateAlert": ["a@example.invalid"]})))
        unknown = dict(dlp_notification_rows({"NotifyUserType": "FutureType", "NotifyAllowOverride": None}))
        self.assertEqual((unknown["Notification type"], unknown["User overrides"]), ("FutureType", "None"))


class ConditionTests(unittest.TestCase):
    def deep(self, depth):
        node = {"ConditionName": "ContentIsNotLabeled", "Value": True}
        for _ in range(depth):
            node = {"Operator": "And", "SubConditions": [node]}
        return json.dumps({"Version": "1.0", "Condition": node})

    def test_deep_nesting_within_limits_is_interpreted_in_order(self):
        parsed = parse_documented_advanced_rule(self.deep(20))
        self.assertIsNotNone(parsed)
        self.assertEqual([name for _, name, _ in parsed][:2], ["AND", "AND"])
        self.assertEqual(parsed[-1][1], "ContentIsNotLabeled")
        readable = readable_condition_rows(parsed)
        self.assertEqual(readable[-1][0].strip(), "Content is not labeled")
        self.assertTrue(readable[-1][0].startswith("  " * 20))

    def test_structure_over_limit_is_marked_incomplete_and_kept(self):
        raw = self.deep(40)
        self.assertIsNone(parse_documented_advanced_rule(raw))
        records = dlp_records(AdvancedRule=raw)
        blocks = render(records, POLICIES)
        self.assertIn(("Rule", "Advanced condition", "",
                       "Not interpreted: too complex; the complete text is in "
                       "Purview_DLP.xlsx"), rows(blocks))
        sheets = self.workbook(records)
        conditions = sheets["Conditions & Exceptions"]
        self.assertEqual("".join(row[5] for row in conditions), raw)
        self.assertTrue(conditions[0][3].startswith("Condition text (not interpreted: too complex"))

    def test_large_condition_values_are_split_into_ordered_parts(self):
        value = "".join(chr(65 + number % 26) for number in range(20_000))
        raw = json.dumps({"Version": "1.0", "Condition": {"ConditionName": "ContentPropertyContainsWords",
                                                           "Value": [value]}})
        sheets = self.workbook(dlp_records(AdvancedRule=raw))
        parts = [row for row in sheets["Conditions & Exceptions"] if "(part " in row[4]]
        self.assertEqual(len(parts), 3)
        self.assertEqual([row[4] for row in parts], ["/1 (part 1 of 3)", "/1 (part 2 of 3)", "/1 (part 3 of 3)"])
        self.assertEqual("".join(row[5] for row in parts), value)
        self.assertTrue(all(len(row[5]) <= CELL_PART for row in parts))
        word = readable_condition_rows(parse_documented_advanced_rule(raw))
        self.assertEqual(word[0][2], "Over display limit (20000 characters)")

    def test_condition_names_and_insider_risk_levels(self):
        raw = json.dumps({"Version": "1.0", "Condition": {"Operator": "Or", "SubConditions": [
            {"ConditionName": "SharedByIRMUserRisk", "Value": ["FCB9FA93-6269-4ACF-A756-832E79B36A2A"]},
            {"ConditionName": "AccessScope", "Value": "NotInOrganization"},
            {"ConditionName": "RestrictBrowserAccess", "Value": True}]}})
        readable = readable_condition_rows(parse_documented_advanced_rule(raw))
        self.assertEqual([row[0].strip() for row in readable],
                         ["OR", "Shared by a user with an insider risk level", "Access scope",
                          "Restrict browser access"])
        self.assertEqual(readable[1][2], "Elevated risk level (FCB9FA93-6269-4ACF-A756-832E79B36A2A)")
        self.assertEqual(readable[2][2], "Outside the organization")
        other = json.dumps({"Version": "1.0", "Condition": {"ConditionName": "AccessScope", "Value": "FutureScope"}})
        self.assertEqual(readable_condition_rows(parse_documented_advanced_rule(other))[0][2], "FutureScope")

    @staticmethod
    def workbook(records):
        data = build_purview_detail_workbook(snapshot(records))
        return read_workbook(data)


def read_workbook(data):
    """Sheet name -> data rows (header removed), using the shared-strings table."""
    with zipfile.ZipFile(io.BytesIO(data)) as package:
        strings = [re.sub(r"<[^>]+>", "", item) for item in
                   re.findall(r"<si>(.*?)</si>", package.read("xl/sharedStrings.xml").decode(), re.S)]
        strings = [item.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
                   for item in strings]
        names = re.findall(r'<sheet name="([^"]+)"', package.read("xl/workbook.xml").decode())
        sheets = {}
        for number, name in enumerate(names, 1):
            xml = package.read(f"xl/worksheets/sheet{number}.xml").decode()
            self_rows = []
            for row in re.findall(r"<row [^>]*>(.*?)</row>", xml, re.S):
                cells = re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:t="s")?[^>]*><v>(\d+)</v></c>', row)
                self_rows.append(tuple(strings[int(index)] for index in cells))
            sheets[name.replace("&amp;", "&")] = self_rows[1:]
        return sheets


class PolicyModeTests(unittest.TestCase):
    def test_rule_enforce_under_simulation_or_disabled_policy_is_not_enforced(self):
        for mode, expected in (("TestWithNotifications", "Not enforced: simulation mode"),
                               ("Disable", "Not enforced: the policy mode is Off")):
            found = rows(render(dlp_records({"Mode": mode}), POLICIES))
            self.assertIn(("Enforcement", expected), found)
            self.assertIn(("Rules", "1 rule; rule mode: Enforce (1)\nRule actions are not enforced while the policy "
                                    "is not enforcing, whatever the rule mode"), found)

    def test_enable_with_pending_distribution_is_not_confirmed(self):
        found = rows(render(dlp_records(), POLICIES))
        self.assertIn(("Enforcement", "Configured to enforce rule actions; deployment not confirmed "
                                      "(distribution status: Pending)"), found)
        self.assertIn(("Simulation policy", "No"), found)
        self.assertIn(("Rules", "1 rule; rule mode: Enforce (1)\nRule actions apply when conditions match, subject "
                                "to the distribution status above"), found)
        self.assertEqual(policy_enforcement({"Mode": "Enable", "Enabled": True, "DistributionStatus": "Success"}),
                         ("Configured to enforce rule actions; distribution status: Success", True))
        self.assertEqual(policy_enforcement({"Mode": "Enable", "Enabled": True, "IsSimulationPolicy": True})[0],
                         "Not confirmed: the policy is turned on but is marked as a simulation policy")
        disabled_rule = rows(render(dlp_records(Disabled=True), POLICIES))
        self.assertIn(("Rules", "1 rule; rule mode: Enforce (1); 1 disabled\nRule actions apply when conditions "
                                "match, subject to the distribution status above"), disabled_rule)


class LocationAndScopeTests(unittest.TestCase):
    LOCATIONS = json.dumps([{"Workload": "Applications", "Location": "470f2276-e011-4e9d-a6ec-20768be3a4b0",
                             "Inclusions": [{"Type": "Tenant", "Identity": "All"}]},
                            {"Workload": "PowerBI", "Inclusions": [{"Type": "Group", "Identity": "Synthetic"}],
                             "Exclusions": []}])

    def test_admin_units_enforcement_planes_power_bi_and_structured_locations(self):
        records = dlp_records({"PolicyRBACScopes": [], "EnforcementPlanes": ["Network", "CopilotExperiences"],
                               "PowerBIDlpLocation": ["All"], "Locations": self.LOCATIONS,
                               "ExchangeLocation": [{"Name": "All", "Type": 1}]})
        found = rows(render(records, POLICIES))
        self.assertIn(("Administrative units", "No administrative units assigned"), found)
        self.assertIn(("Enforcement planes", "Network, Microsoft 365 Copilot and Copilot Chat"), found)
        self.assertEqual([row[8] for row in ConditionTests.workbook(records)["DLP Policies"]],
                         ["Network, Microsoft 365 Copilot and Copilot Chat"])
        # A confirmed empty list has no details to point to.
        empty = rows(render(dlp_records({"Locations": "[]", "PowerBIDlpLocation": []}), POLICIES))
        self.assertIn(("Location details", "None"), empty)
        self.assertIn(("Power BI", "All", "Not available"), found)
        for included, excluded, shown in (
                (["All"], ["workspace-1", "workspace-2"], ("All", "workspace-1\nworkspace-2")),
                (["All"], [], ("All", "None")), (["All"], None, ("All", "Not set")),
                (["workspace-3"], None, ("workspace-3", "Not applicable")), ([], None, ("Not included", "Not applicable")),
                (["workspace-3"], ["workspace-1"], ("workspace-3", "workspace-1"))):
            with self.subTest(included=included, excluded=excluded):
                policy = {"PowerBIDlpLocation": included, "PowerBIDlpLocationException": excluded}
                self.assertIn(("Power BI", *shown), rows(render(dlp_records(policy), POLICIES)))
        # Not sent by the collector unless all workspaces are included, or by an earlier frontend.
        self.assertIn(("Power BI", "Not included", "Not applicable"),
                      rows(render(dlp_records({"PowerBIDlpLocation": []}), POLICIES)))
        self.assertIn(("Exchange", "All", "Not available"), found)
        self.assertIn(("Location details", "2 entries (workloads: Applications, PowerBI); "
                       "details are in the Locations & Scope worksheet of Purview_DLP.xlsx"), found)
        sheet = ConditionTests.workbook(records)["Locations & Scope"]
        details = [row[5] for row in sheet if row[2] == "Location details"]
        self.assertIn("Entry 1 › Inclusions 1 › Type: Tenant", details)
        self.assertIn("Entry 2 › Exclusions: None", details)
        summary, _ = structured_locations({"Locations": "not json"})
        self.assertEqual(summary, "Not interpreted")
        self.assertEqual(structured_locations({"Locations": {"overLimit": True}})[0], "Over the collection size limit")

    def test_exchange_and_onedrive_exclusions_distinguish_every_state(self):
        """New-DlpCompliancePolicy: Exchange and OneDrive exclusions are group and account lists of their own."""
        everything = [{"Name": "All", "Type": 1}]
        group, other = "finance@example.invalid", "hr@example.invalid"
        invalid = {"invalidType": True}
        cases = (
            # Not targeted, confirmed none, actual values, returned without a value, unreadable, not returned.
            ("Exchange", {"ExchangeLocation": []}, ("Not included", "Not applicable")),
            ("Exchange", {"ExchangeLocation": everything, "ExchangeSenderMemberOfException": []}, ("All", "None")),
            ("Exchange", {"ExchangeLocation": everything, "ExchangeSenderMemberOfException": [group, other]},
             ("All", f"Members of: {group}, {other}")),
            ("Exchange", {"ExchangeLocation": everything, "ExchangeSenderMemberOfException": None}, ("All", "Not set")),
            ("Exchange", {"ExchangeLocation": everything, "ExchangeSenderMemberOfException": invalid},
             ("All", "Not available")),
            ("Exchange", {"ExchangeLocation": everything}, ("All", "Not available")),
            ("Exchange", {}, ("Not available", "Not available")),
            # A limited location is not All.
            ("Exchange", {"ExchangeLocation": everything, "ExchangeSenderMemberOf": [group],
                          "ExchangeSenderMemberOfException": []}, (f"Only members of: {group}", "None")),
            ("Exchange", {"ExchangeLocation": everything, "ExchangeSenderMemberOf": invalid,
                          "ExchangeSenderMemberOfException": []}, ("All\nOnly members of: Not available", "None")),
            ("Exchange", {"ExchangeLocation": [], "ExchangeAdaptiveScopes": ["Scope A"],
                          "ExchangeAdaptiveScopesException": ["Scope B"]},
             ("Adaptive scopes: Scope A", "Not available\nAdaptive scopes: Scope B")),
            ("SharePoint", {"SharePointLocation": [], "SharePointLocationException": [],
                            "SharePointAdaptiveScopes": ["Scope A"], "SharePointAdaptiveScopesException": []},
             ("Adaptive scopes: Scope A", "None")),
            ("SharePoint", {"SharePointLocation": [], "SharePointLocationException": [], "SharePointAdaptiveScopes": ["Scope A"]},
             ("Adaptive scopes: Scope A", "Adaptive scopes: Not available")),
            ("SharePoint", {"SharePointLocation": [], "SharePointLocationException": [],
                            "SharePointAdaptiveScopes": ["Scope A"], "SharePointAdaptiveScopesException": None},
             ("Adaptive scopes: Scope A", "Adaptive scopes: Not set")),
            # OneDriveLocationException is not used by Microsoft, so an empty one never confirms None.
            ("OneDrive", {"OneDriveLocation": everything, "OneDriveLocationException": []}, ("All", "Not available")),
            ("OneDrive", {"OneDriveLocation": everything, "OneDriveLocationException": [],
                          "ExceptIfOneDriveSharedBy": [], "ExceptIfOneDriveSharedByMemberOf": []}, ("All", "None")),
            ("OneDrive", {"OneDriveLocation": everything, "OneDriveSharedBy": [other],
                          "ExceptIfOneDriveSharedBy": [group]},
             (f"Only accounts: {other}", f"Accounts: {group}\nOther exclusions: Not available")),
            ("OneDrive", {"OneDriveLocation": [], "OneDriveLocationException": []}, ("Not included", "Not applicable")),
            ("SharePoint", {"SharePointLocation": everything, "SharePointLocationException": []}, ("All", "None")),
            ("SharePoint", {"SharePointLocation": everything, "SharePointLocationException": [],
                            "SharePointAdaptiveScopesException": ["Scope B"]}, ("All", "Adaptive scopes: Scope B")),
            ("Teams", {"TeamsLocation": everything}, ("All", "Not available")))
        for location, policy, shown in cases:
            with self.subTest(location=location, policy=policy):
                records = dlp_records({"ExchangeLocation": [], **policy} if policy else {"TeamsLocation": []})
                self.assertIn((location, *shown), rows(render(records, POLICIES)))
                sheet = ConditionTests.workbook(records)["Locations & Scope"]
                self.assertIn(shown, [tuple(row[3:5]) for row in sheet if row[2] == location])

    def test_power_bi_with_a_missing_or_unreadable_property(self):
        for policy, shown in (({"PowerBIDlpLocation": ["All"]}, ("All", "Not available")),
                              ({"PowerBIDlpLocation": ["All"], "PowerBIDlpLocationException": {"invalidType": True}},
                               ("All", "Not available")),
                              ({"PowerBIDlpLocation": {"invalidType": True}}, ("Not available", "Not available"))):
            with self.subTest(policy=policy):
                self.assertIn(("Power BI", *shown), rows(render(dlp_records(policy), POLICIES)))

    def test_administrative_unit_statuses(self):
        self.assertEqual(administrative_units({}), ("Not available", ()))
        self.assertEqual(administrative_units({"PolicyRBACScopes": None}), ("Not set", ()))
        self.assertEqual(administrative_units({"PolicyRBACScopes": {"invalidType": True}}),
                         ("Not available", ()))
        self.assertEqual(administrative_units({"PolicyRBACScopes": [OTHER_GUID]}),
                         ("1 administrative unit assigned", (OTHER_GUID,)))
        empty = rows(render({PUBLISHING: [{"Name": "Policy", "PolicyRBACScopes": []}]}, PUBLISHING))
        self.assertIn(("Status", "No administrative units assigned"), empty)
        assigned = render({PUBLISHING: [{"Name": "Policy", "PolicyRBACScopes": [OTHER_GUID]}]}, PUBLISHING)
        self.assertIn(("1", OTHER_GUID), table(assigned, ("No", "Administrative unit ID")).rows)
        with self.assertRaises(PurviewValidationError):
            snapshot({PUBLISHING: [{"Name": "Policy", "PolicyRBACScopes": [""]}]})


class LabelFollowUpTests(unittest.TestCase):
    def test_flag_states_with_action_disabled_setting_and_conflicts(self):
        enabled_action = parse_label_actions([action("encrypt", None, disabled="false")])[0]
        self.assertEqual(access_control_summary({"EncryptionEnabled": None}, enabled_action),
                         "Encryption enabled")
        disabled_action = parse_label_actions([action("encrypt", None, disabled="true")])[0]
        self.assertEqual(access_control_summary({"EncryptionEnabled": True}, disabled_action),
                         "Encryption enabled; the label action has a different value: Disabled")
        header = parse_label_actions([action("applycontentmarking", "Header", text="T")])[0]
        # A configuration action without Disabled never establishes Enabled; SubType case is not significant.
        self.assertEqual(content_marking_summary({"ApplyContentMarkingHeaderEnabled": None}, header).split("\n")[0],
                         "Header: Configured; whether it is turned on is not available")
        record = {"Name": "Label", "EncryptionEnabled": True,
                  "LabelActions": [action("encrypt", None, disabled="true")]}
        section = build_purview_fixture_section(snapshot({LABELS: [record]}))
        message = next(c for c in section.categories if c.key == LABELS).results[0][1]["message"]
        self.assertIn("Label state conflicts (expanded flag versus label action): 1.", message)

    def test_flattened_detail_properties_merge_with_actions(self):
        record = {"Name": "Label", "EncryptionEnabled": True, "EncryptionProtectionType": "Template",
                  "EncryptionOfflineAccessDays": 7, "EncryptionDoNotForward": False,
                  "EncryptionContentExpiredOnDateInDaysOrNever": "Never",
                  "ApplyContentMarkingFooterEnabled": None, "ApplyContentMarkingFooterText": "Footer\nline",
                  "LabelActions": [action("encrypt", None, disabled="false", protectiontype="UserDefined",
                                          offlineaccessdays="7", rightsdefinitions="[]"),
                                   action("applycontentmarking", "footer", disabled="false", fontsize="10")]}
        record = snapshot({LABELS: [record]}).results[0].records[0]
        actions = parse_label_actions(record["LabelActions"])[0]
        encryption = dict(label_detail_rows(record, "Encryption", actions))
        self.assertEqual(encryption["Status"], "Enabled")
        self.assertEqual(encryption["Protection type"], "Administrator-defined permissions\nThe label action has a "
                                                        "different value: User-defined permissions")
        self.assertEqual(encryption["Offline access days"], "7")
        self.assertEqual(encryption["Do not forward"], "No")
        self.assertEqual(encryption["Content expiry"], "Never")
        self.assertEqual(encryption["Rights definitions"], "None")
        footer = dict(label_detail_rows(record, "Footer", actions))
        self.assertEqual(footer["Status"], "Enabled")
        self.assertEqual((footer["Text"], footer["Font size"]), ("Footer\nline", "10"))
        self.assertEqual(label_detail_rows(record, "Watermark", actions), ())

    def test_additional_actions_render_in_their_own_tables(self):
        record = {"Name": "Label", "LabelActions": [
            action("protectsite", None, disabled="false", allowfullaccess="false", allowlimitedaccess="true",
                   blockaccess="false", externalsharingcontroltype="ExternalUserSharingOnly"),
            action("protectgroup", None, disabled="false", privacy="Private", allowemailfromguestusers="false",
                   allowaccesstoguestusers="true"),
            action("protectteamschannel", None, disabled="false", ischannelsharedwithexternaltenants="false"),
            action("applydynamicwatermarking", None, disabled="false",
                   dynamicwatermarkdisplay="${Consumer.PrincipalName}"),
            action("futureaction", "Sub", mode="x"),
            action("encrypt", None, disabled="false", futurekey="kept")]}
        blocks = render({LABELS: [record]}, LABELS)
        self.assertEqual(headings(blocks, 6), ["Encryption and Access Control", "Dynamic Watermarking",
                                               "Group and Site Protection", "Teams Channel Protection",
                                               "Other Label Actions", "Administrative Metadata"])
        found = rows(blocks)
        for row in (("Site: Allow limited access", "Yes"), ("Site: External sharing control type",
                                                            "New and existing guests"),
                    ("Group: Privacy", "Private"), ("Group: Allow access to guest users", "Yes"),
                    ("Channel shared with external tenants", "No"),
                    ("Dynamic watermark text", "${Consumer.PrincipalName}"), ("(futureaction, sub): mode", "x"),
                    ("Additional setting futurekey", "kept")):
            self.assertIn(row, found)
        self.assertEqual(parse_label_actions(record["LabelActions"])[1], 2)
        self.assertNotIn("Content Marking", headings(blocks, 6))  # no empty detailed table

    def test_auto_labeling_conditions_keep_structure_without_claiming_mode(self):
        condition = json.dumps({"And": [{"Or": [{"Key": "CCSI", "Value": "Synthetic type", "Properties": None,
                                                 "Settings": [{"Key": "mincount", "Value": "1"},
                                                              {"Key": "confidencelevel", "Value": "High"}]}]}]})
        summary, found = label_conditions({"Conditions": [condition]})
        self.assertEqual(summary, "See Auto-labeling Conditions")
        self.assertEqual(found, (("And 1 › Or 1 › CCSI", "Synthetic type"),
                                 ("And 1 › Or 1 › CCSI › Settings › mincount", "1"),
                                 ("And 1 › Or 1 › CCSI › Settings › confidencelevel", "High")))
        self.assertEqual(label_conditions({"Conditions": []}), ("None", ()))
        self.assertEqual(label_conditions({}), ("Not available", ()))
        self.assertEqual(label_conditions({"Conditions": None}), ("Not set", ()))
        raw_summary, raw = label_conditions({"Conditions": ["x" * 2500]})
        self.assertIn("shown as stored", raw_summary)
        self.assertEqual("".join(value for _, value in raw), "x" * 2500)
        blocks = render({LABELS: [{"Name": "Label", "Conditions": [condition]}]}, LABELS)
        self.assertIn("Auto-labeling Conditions", headings(blocks, 6))
        self.assertNotIn("automatic", text(blocks).casefold())

    def test_meeting_settings_null_is_not_off(self):
        nulls = {field: None for field in TEAMS}
        self.assertEqual(meeting_settings(nulls),
                         ("Not set", ()))
        self.assertEqual(meeting_settings({}), ("Not available", ()))
        values = dict(nulls, TeamsLobbyBypassScope="Organization", TeamsRecordAutomatically=False)
        summary, found = meeting_settings(values)
        self.assertEqual(summary, "See Meetings Settings")
        self.assertIn(("Who can bypass the lobby", "Organization"), found)
        self.assertIn(("Record meetings automatically", "False"), found)
        self.assertIn(("Teams meeting protection", "Not set"), found)
        blocks = render({LABELS: [dict({"Name": "Label"}, **nulls)]}, LABELS)
        self.assertIn(("Meetings settings", "Not set"),
                      rows(blocks))
        self.assertNotIn("Meetings Settings", headings(blocks, 6))

    def test_name_display_name_ids_and_label_settings_stay_distinct(self):
        labels = [{"Name": "Internal", "DisplayName": "Shown", "Guid": LABEL_GUID, "ImmutableId": OTHER_GUID,
                   "IsParent": False, "ParentId": None,
                   "Settings": ["[color, #40e0d0]", f"[defaultcontentlabel, {LABEL_GUID}]", "[isparent, False]"]}]
        found = rows(render({LABELS: labels}, LABELS))
        for row in (("Name", "Internal"), ("Display name", "Shown"), ("Label ID", LABEL_GUID),
                    ("Immutable ID", OTHER_GUID), ("Has sublabels", "No"), ("Parent label", "None"),
                    ("Label color", "#40e0d0"),
                    ("Default label for meetings in labeled Teams channels", f"Shown ({LABEL_GUID})")):
            self.assertIn(row, found)
        self.assertNotIn(("Default label for emails", f"Shown ({LABEL_GUID})"), found)

    def test_new_label_fields_reject_invalid_values(self):
        for field, bad in (("IsParent", "False"), ("TeamsLobbyBypassScope", {"a": 1}),
                           ("EncryptionOfflineAccessDays", 2 ** 40), ("Conditions", "not a list"),
                           ("Conditions", ["x\x07"]), ("ApplyContentMarkingHeaderText", "bell\x07")):
            with self.assertRaises(PurviewValidationError, msg=field):
                snapshot({LABELS: [{"Name": "Label", field: bad}]})
        accepted = snapshot({LABELS: [{"Name": "Label", "TeamsProtectionEnabled": {"invalidType": True},
                                       "EncryptionRightsDefinitions": ["a", "b"]}]})
        section = build_purview_fixture_section(accepted)
        message = next(c for c in section.categories if c.key == LABELS).results[0][1]
        self.assertEqual(message["status"], "partial")
        self.assertIn("TeamsProtectionEnabled=1", message["message"])


class DocumentFollowUpTests(unittest.TestCase):
    def records(self):
        return {LABELS: [{"Name": "Label", "DisplayName": "Label", "Guid": LABEL_GUID, "EncryptionEnabled": True,
                          "LabelActions": [action("encrypt", None, disabled="false")], "Conditions": [],
                          **{field: None for field in TEAMS}}],
                PUBLISHING: [{"Name": "Publish", "Labels": [LABEL_GUID], "PolicyRBACScopes": [],
                              "Settings": ["[mandatory, true]", "[inheritlabelfromcontent, true]"]}],
                **dlp_records({"PolicyRBACScopes": [], "EnforcementPlanes": ["Browser"], "Locations": "[]"},
                              EndpointDlpRestrictions=ENDPOINT, RestrictAccess=RESTRICT, RestrictWebGrounding=False,
                              EnforcePortalAccess=False, EncryptRMSTemplate=None, NotifyUser=["Owner"],
                              ReportSeverityLevel="Medium", GenerateIncidentReport=[], GenerateAlert=["true"],
                              AlertProperties=entries([("AggregationType", "None")]),
                              AdvancedRule=json.dumps({"Version": "1.0", "Condition": {
                                  "ConditionName": "ContentIsNotLabeled", "Value": True}}))}

    def test_purview_and_mixed_documents_keep_toc_tables_and_six_sheets(self):
        from m365_final_config_docx import build_m365_report
        section = build_purview_fixture_section(snapshot(self.records()))
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            data = build_m365_report("Fixture Project", "Fixture Client", str(TENANT), [section])
        doc = Document(io.BytesIO(data))
        body = "\n".join(paragraph.text for paragraph in doc.paragraphs)
        for heading in ("Encryption and Access Control", "Administrative Units", "Policy Mode", "Actions"):
            self.assertIn(heading, body)
        cells = {cell.text for word_table in doc.tables for row in word_table.rows for cell in row.cells}
        self.assertIn("No administrative units assigned", cells)
        self.assertIn("inheritlabelfromcontent", cells)
        self.assertIn("Copy to clipboard", cells)
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            self.assertIn(b'TOC \\o "1-4"', package.read("word/document.xml"))
            workbook = package.read("word/embeddings/Purview_DLP.xlsx")
        sheets = read_workbook(workbook)
        self.assertEqual(list(sheets), ["DLP Policies", "DLP Rules", "Conditions & Exceptions", "Actions",
                                        "Notifications & Alerts", "Locations & Scope"])
        actions = sheets["Actions"]
        self.assertIn(("22222222-2222-2222-2222-222222222222", "Rule", "Endpoint restriction", "Copy to clipboard",
                       "CopyPaste", "Block"), [row[:6] for row in actions])
        self.assertTrue(any(row[3] == "Entry without a setting" and row[6] == "Location: Synthetic"
                            for row in actions))
        notifications = {row[2]: row[3] for row in sheets["Notifications & Alerts"]}
        self.assertEqual(notifications["Severity level"], "Medium")
        self.assertEqual(notifications["Alert property: Aggregation type"], "None")
        self.assertEqual(sheets["DLP Policies"][0][9], "No administrative units assigned")
        with zipfile.ZipFile(io.BytesIO(workbook)) as book:
            for name in book.namelist():
                if name.startswith("xl/worksheets/sheet"):
                    self.assertNotIn(b"<f>", book.read(name))
        import uuid
        from defender_config import build_defender_section, validate_initial_defender_collection
        from test_defender import INITIAL_COMMANDS, STAMP
        selected = ("defender:safe-attachments",)
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP, "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]]}
        defender = build_defender_section(validate_initial_defender_collection(
            selected, json.dumps(body).encode(), verified_tenant_id=TENANT, verified_operator_id=uuid.UUID(int=2)))
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            mixed = build_m365_report("Fixture Project", "Fixture Client", str(TENANT), [defender, section])
        mixed_body = "\n".join(paragraph.text for paragraph in Document(io.BytesIO(mixed)).paragraphs)
        self.assertIn("Microsoft Defender", mixed_body)
        self.assertIn("Microsoft Purview", mixed_body)


class WindowsWorkerProjectionTests(unittest.TestCase):
    """Runs the real Purview worker in Windows PowerShell with stub cmdlets; no network or tenant."""

    MOCK = r'''
$script:connected = $false
function Import-Module { param($Name, $RequiredVersion, $ErrorAction) }
function Get-ConnectionInformation {
    if ($script:connected) { [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$true;
        CertificateAuthentication=$false; TenantID='00000000-0000-0000-0000-000000000001' } }
}
function Connect-IPPSSession { param($AccessToken,$UserPrincipalName,$CommandName,$ShowBanner,$EnableErrorReporting,$ErrorAction)
    $script:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm,$ErrorAction) $script:connected = $false }
function Get-Command { param($Name,[switch]$ListImported,$ErrorAction) [pscustomobject]@{ Name=$Name; Parameters=@{} } }
function Get-Label { param([switch]$IncludeDetailedLabelActions,$ErrorAction)
    $conditions = [Collections.ArrayList]::new()
    [void]$conditions.Add('{"And":[{"Key":"CCSI","Value":"x"}]}')
    foreach ($number in 1..4) {
        $settings = [Collections.ArrayList]::new()
        foreach ($entry in 1..$number) { [void]$settings.Add("[key$entry, value]") }
        [pscustomobject]@{ Name="Synthetic $number"; ImmutableId=[guid]'55555555-5555-5555-5555-555555555555';
            IsParent=$false; Conditions=$(if ($number -eq 1) { ,$conditions } else { ,([Collections.ArrayList]::new()) });
            Settings=$settings; EncryptionProtectionType=[DayOfWeek]::Monday; EncryptionOfflineAccessDays=7;
            EncryptionDoNotForward=$false; ApplyContentMarkingHeaderText="Line 1`r`nLine 2";
            TeamsProtectionEnabled=$null; TeamsWhoCanRecord=$null }
    }
}
function Get-LabelPolicy {
    [pscustomobject]@{ Name='Synthetic publish policy'; PolicyRBACScopes=[Collections.ArrayList]::new() }
}
function Get-DlpCompliancePolicy {
    $planes = [Collections.ArrayList]::new(); [void]$planes.Add('Network')
    $units = [Collections.ArrayList]::new(); [void]$units.Add([guid]'66666666-6666-6666-6666-666666666666')
    [pscustomobject]@{ Name='Synthetic DLP policy'; Mode='Enable'; IsSimulationPolicy=$true; EnforcementPlanes=$planes;
        PolicyRBACScopes=$units; Locations='[{"Workload":"Applications"}]' }
}
function Get-DlpComplianceRule {
    $endpoint = [Collections.ArrayList]::new()
    [void]$endpoint.Add(@{ setting='CopyPaste'; value='Block'; defaultmessage="Line`nTwo" })
    [void]$endpoint.Add(@{ setting='UnallowedApps'; value='Audit'; appgroup=@('Group A', 'Group B'); IsMonitoringSiteGroups=$true;
        MonitoredSiteGroups=[pscustomobject]@{ Name=[pscustomobject]@{ Deeper='object' } } })
    [void]$endpoint.Add(@{ setting='Print'; value='Audit'; cloudEgressGroup=[pscustomobject]@{ Name='Group C'; Count=2 };
        networkLocation=@([ordered]@{ location='VPN'; action='Block'; Networks=@('A', 'B') }, [ordered]@{ location='Office'; action=$null }) })
    $restrict = [Collections.ArrayList]::new()
    [void]$restrict.Add(@{ value='Block'; location='Synthetic' })
    $override = [Collections.ArrayList]::new(); [void]$override.Add('WithJustification')
    [pscustomobject]@{ Name='Synthetic DLP rule'; Mode=[DayOfWeek]::Friday; Disabled=$false; BlockAccess=$false;
        BlockAccessScope='All'; EndpointDlpRestrictions=$endpoint; RestrictAccess=$restrict; RestrictWebGrounding=$true;
        EnforcePortalAccess=$false; EncryptRMSTemplate=$null; NotifyAllowOverride=$override;
        ReportSeverityLevel='Low'; AlertProperties=@{ AggregationType='SimpleAggregation'; Threshold=15 } }
}
'''

    def run_worker(self, command, **flags):
        source = (Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts").read_text()
        script = re.search(r"const purviewImportScript = String\.raw`(.*?)`;", source, re.S).group(1)
        folder = Path(tempfile.mkdtemp(prefix="purview-followup-"))
        self.addCleanup(shutil.rmtree, folder)
        path = folder / "replay.ps1"
        path.write_text(self.MOCK + script, encoding="utf-8-sig")
        completed = subprocess.run(["powershell.exe", "-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy",
                                    "RemoteSigned", "-File", str(path)],
                                   input=json.dumps({"token": "synthetic", "tenant": str(TENANT),
                                                     "operator": "synthetic@example.invalid", "command": command,
                                                     "readOnly": True, **flags}),
                                   text=True, capture_output=True, timeout=30, check=False)
        self.assertEqual(completed.returncode, 0, completed.stderr[:800])
        return json.loads(completed.stdout.strip())

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is required")
    def test_collection_projects_new_properties_and_backend_accepts_them(self):
        results = {}
        for key, (_, command) in CATEGORIES.items():
            result = self.run_worker(command, collect=True)
            self.assertEqual((result["execution"], result["cleanup"]), ("captured", "confirmed"), command)
            results[key] = result
        label = results[LABELS]["records"][0]
        self.assertEqual((label["ImmutableId"], label["IsParent"], label["EncryptionProtectionType"]),
                         ("55555555-5555-5555-5555-555555555555", False, "Monday"))
        self.assertEqual((label["EncryptionOfflineAccessDays"], label["ApplyContentMarkingHeaderText"]),
                         (7, "Line 1\r\nLine 2"))
        self.assertEqual(label["Conditions"], ['{"And":[{"Key":"CCSI","Value":"x"}]}'])
        self.assertEqual(results[LABELS]["records"][1]["Conditions"], [])
        self.assertIsNone(label["TeamsProtectionEnabled"])
        self.assertEqual(results[PUBLISHING]["records"][0]["PolicyRBACScopes"], [])
        policy = results[POLICIES]["records"][0]
        self.assertEqual((policy["EnforcementPlanes"], policy["PolicyRBACScopes"], policy["IsSimulationPolicy"]),
                         (["Network"], ["66666666-6666-6666-6666-666666666666"], True))
        rule = results[RULES]["records"][0]
        self.assertEqual((rule["Mode"], rule["Disabled"], rule["RestrictWebGrounding"]), ("Friday", False, True))
        self.assertEqual(rule["NotifyAllowOverride"], ["WithJustification"])
        endpoint = {pair["Key"]: pair for pair in rule["EndpointDlpRestrictions"][1]["Entries"]}
        self.assertEqual(endpoint["appgroup"]["Value"], ["Group A", "Group B"])
        self.assertIs(endpoint["IsMonitoringSiteGroups"]["Value"], True)
        self.assertEqual(endpoint["MonitoredSiteGroups"], {"Key": "MonitoredSiteGroups", "Unsupported": True})
        # A nested group of settings, or a list of them, is kept as text with the returned keys and values.
        nested = {pair["Key"]: pair for pair in rule["EndpointDlpRestrictions"][2]["Entries"]}
        self.assertEqual(nested["cloudEgressGroup"]["Value"], "Name: Group C; Count: 2")
        self.assertEqual(nested["networkLocation"]["Value"],
                         "location: VPN; action: Block; Networks: A, B\nlocation: Office; action: Not set")
        self.assertEqual(len(rule["AlertProperties"]), 1)
        self.assertEqual({pair["Key"] for pair in rule["RestrictAccess"][0]["Entries"]}, {"value", "location"})
        # The backend validator accepts the real worker projection unchanged.
        from purview_config import validate_purview_collection
        import uuid
        payload = {"provenance": "live", "results": [
            {"categoryId": key, "command": CATEGORIES[key][1], "capturedAt": "2026-12-11T00:00:00Z",
             "status": result["execution"], "records": result["records"], "invalidRecords": result["invalidRecords"]}
            for key, result in results.items()]}
        snap = validate_purview_collection(tuple(CATEGORIES), json.dumps(payload).encode(),
                                           verified_tenant_id=TENANT, verified_operator_id=uuid.UUID(int=2))
        self.assertEqual(len(snap.results[3].records), 1)
        configured = dlp_configured_actions(snap.results[3].records[0])
        self.assertIn(("Copy to clipboard", "Block"), configured)
        self.assertIn(("Entry without a setting", "Block"), configured)

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is required")
    def test_diagnostic_counts_every_record_and_classifies_key_value_settings(self):
        result = self.run_worker("Get-Label", detailShape=True)
        settings = result["fields"]["Settings"]
        # Four records with 1-4 entries: element counts cover all of them, not only the first three.
        self.assertEqual((settings["minElements"], settings["maxElements"]), (1, 4))
        self.assertEqual(result["detailShapes"]["Settings"]["formats"], {"key_value_pair": 10})
        self.assertNotIn("malformed_json", json.dumps(result["detailShapes"]))


if __name__ == "__main__":
    unittest.main()
