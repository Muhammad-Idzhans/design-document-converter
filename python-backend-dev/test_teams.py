"""Offline Teams policy fixtures; no Teams connection or tenant commands."""

import test_offline  # noqa: F401  (first: keeps tests offline)
import unittest
from datetime import datetime, timezone
from io import BytesIO
from zipfile import ZipFile

from docx import Document

from unittest.mock import patch as _offline_patch

# Load shared configuration with cloud storage and the AI provider disabled, even when .env is present.
with _offline_patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
                                         "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import config  # noqa: F401

from m365_final_config_docx import build_m365_report
from teams_config import (CATEGORIES, SOURCES, TeamsValidationError,
                          build_teams_section, collect_mocked_teams)


STAMP = datetime(2026, 12, 4, tzinfo=timezone.utc)


def fixture():
    return {
        "teams:guest-access:Get-CsTeamsGuestMessagingConfiguration": {
            "status": "captured", "records": [{"AllowUserChat": True, "AllowGiphy": None}]},
        "teams:guest-access:Get-CsTeamsGuestMeetingConfiguration": {
            "status": "captured", "records": [{"AllowIPVideo": False, "ScreenSharingMode": "Disabled"}]},
        "teams:guest-access:Get-CsTeamsGuestCallingConfiguration": {
            "status": "captured", "records": [{"AllowPrivateCalling": False}]},
        "teams:external-access:Get-CsTenantFederationConfiguration": {
            "status": "captured", "records": [{"AllowFederatedUsers": True}]},
        "teams:external-access:Get-CsExternalAccessPolicy": {
            "status": "captured", "records": [
                {"Identity": "Global", "EnableFederationAccess": True},
                {"Identity": "Synthetic Partner Policy", "EnableFederationAccess": False}]},
        "teams:messaging-policies:Get-CsTeamsMessagingPolicy": {
            "status": "captured", "records": [
                {"Identity": "Global", "AllowUserChat": True},
                {"Identity": "Synthetic Chat Policy", "AllowUserChat": False}]},
        "teams:messaging-settings:Get-CsTeamsMessagingConfiguration": {
            "status": "captured", "records": [{"CustomEmojis": True, "FileTypeCheck": "Enabled"}]},
        "teams:meeting-policies:Get-CsTeamsMeetingPolicy": {
            "status": "captured", "records": [
                {"Identity": "Global", "AllowMeetNow": True, "AllowCloudRecording": None},
                {"Identity": "Synthetic Open Meetings", "AllowAnonymousUsersToJoinMeeting": True,
                 "MeetingChatEnabledType": "EnabledExceptAnonymous", "AllowMeetingReactions": True,
                 "AllowWatermarkForCameraVideo": False, "AutoAdmittedUsers": "EveryoneInCompanyExcludingGuests",
                 "ScreenSharingMode": "EntireScreen"},
                {"Identity": "Synthetic Restricted Meetings", "AllowAnonymousUsersToJoinMeeting": False}]},
    }


def main_text(document):
    """Client-facing body text: paragraphs before the Appendix A heading, without the table of contents."""
    lines = []
    for paragraph in document.paragraphs:
        if paragraph.style.name.lower().startswith("toc"):
            continue
        if paragraph.text.startswith("Appendix A"):
            break
        lines.append(paragraph.text)
    return "\n".join(lines)


class TeamsOfflineTests(unittest.TestCase):
    def test_reference_scope_dynamic_policies_docx_and_toc(self):
        selected = tuple(CATEGORIES)
        sources = collect_mocked_teams(selected, fixture(), captured_at=STAMP)
        self.assertEqual(len(sources), 8)
        self.assertTrue(all(row.status == "captured" for row in sources))
        self.assertEqual([len(row.records) for row in sources], [1, 1, 1, 1, 2, 2, 1, 3])
        output = build_m365_report("Synthetic Teams Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_teams_section(sources)])
        with ZipFile(BytesIO(output)) as archive:
            self.assertIsNone(archive.testzip())
            self.assertFalse(any("vbaProject" in name for name in archive.namelist()))
        document = Document(BytesIO(output))
        headings = "\n".join(p.text for p in document.paragraphs)
        cells = "\n".join(c.text for t in document.tables for row in t.rows for c in row.cells)
        for heading in ("Guest Access", "External Access", "Organization Settings", "Policies",
                        "Messaging Policies", "Messaging Settings", "Meeting Policies",
                        "Meeting Engagement", "Content Protection",
                        "Synthetic Partner Policy", "Synthetic Chat Policy", "Synthetic Restricted Meetings"):
            self.assertIn(heading, headings)
        self.assertNotIn("AllOn", headings)
        self.assertIn("Not set", cells)
        self.assertIn("Not available", cells)
        self.assertNotIn("Not returned", cells)
        self.assertTrue(any(p.style.name == "Caption" for p in document.paragraphs))
        self.assertTrue(any(p._p.xpath('.//w:hyperlink') for p in document.paragraphs
                            if p.style.name.lower().startswith('toc')))

    def test_empty_denied_partial_missing_and_null_are_distinct(self):
        selected = ("teams:messaging-policies", "teams:messaging-settings", "teams:meeting-policies")
        responses = {
            "teams:messaging-policies:Get-CsTeamsMessagingPolicy": {"status": "empty", "records": []},
            "teams:messaging-settings:Get-CsTeamsMessagingConfiguration": {
                "status": "permission_denied", "records": []},
            "teams:meeting-policies:Get-CsTeamsMeetingPolicy": {
                "status": "captured", "records": [{"Identity": "Global", "AllowCloudRecording": None}],
                "truncated": True},
        }
        sources = collect_mocked_teams(selected, responses, captured_at=STAMP)
        self.assertEqual([s.status for s in sources], ["empty", "permission_denied", "partial"])
        self.assertIsNone(sources[2].records[0]["AllowCloudRecording"])
        self.assertNotIn("AllowMeetNow", sources[2].records[0])
        self.assertIn("incomplete", sources[2].limitation)

    def test_invalid_status_identity_property_and_limits_fail_closed(self):
        key = "teams:meeting-policies:Get-CsTeamsMeetingPolicy"
        for response in (
            {"status": "captured", "records": []},
            {"status": "empty", "records": [{"Identity": "Global"}]},
            {"status": "permission_denied", "records": [{"Identity": "Global"}]},
            {"status": "captured", "records": [{"Identity": ""}]},
            {"status": "captured", "records": [{"Identity": "Global", "AllowMeetNow": "yes"}]},
            {"status": "captured", "records": [{"Identity": "Global"}, {"Identity": "global"}]},
            {"status": "captured", "records": [{"Identity": str(i)} for i in range(201)]},
        ):
            with self.subTest(response=response.get("status")), self.assertRaises(TeamsValidationError):
                collect_mocked_teams(("teams:meeting-policies",), {key: response}, captured_at=STAMP)
        with self.assertRaises(TeamsValidationError):
            collect_mocked_teams(("teams:meeting-policies",), {key: {"status": "empty", "records": []}},
                                 captured_at=datetime(2026, 12, 4))
        with self.assertRaises(TeamsValidationError):
            collect_mocked_teams(("teams:meeting-policies",), {
                key: {"status": "captured", "records": [{"Identity": "Global"}],
                      "padding": "x" * (7 * 1024 * 1024)}}, captured_at=STAMP)
        with self.assertRaises(TeamsValidationError):
            collect_mocked_teams(("teams:unsupported",), {}, captured_at=STAMP)

    def test_unexpected_type_of_an_added_meeting_property_loses_only_that_property(self):
        key = "teams:meeting-policies:Get-CsTeamsMeetingPolicy"
        sources = collect_mocked_teams(("teams:meeting-policies",), {key: {"status": "captured", "records": [
            {"Identity": "Global", "AllowMeetNow": True, "QnAEngagementMode": 1, "AllowMeetingReactions": "yes",
             "MeetingChatEnabledType": "Disabled"}]}}, captured_at=STAMP)
        self.assertEqual(sources[0].records[0], {"Identity": "Global", "AllowMeetNow": True,
                                                 "MeetingChatEnabledType": "Disabled"})

    def test_incomplete_sources_cannot_be_reported_as_complete(self):
        sources = collect_mocked_teams(("teams:guest-access",), {}, captured_at=STAMP)
        self.assertTrue(all(source.status == "retrieval_failed" for source in sources))
        with self.assertRaises(TeamsValidationError):
            build_teams_section(sources[:1])
        key = "teams:meeting-policies:Get-CsTeamsMeetingPolicy"
        many = collect_mocked_teams(("teams:meeting-policies",), {
            key: {"status": "captured", "records": [{"Identity": f"Synthetic-{i}"} for i in range(101)]}
        }, captured_at=STAMP)
        with self.assertRaises(TeamsValidationError):
            build_teams_section(many)

    def test_policy_inventories_list_global_and_custom_before_details(self):
        sources = collect_mocked_teams(tuple(CATEGORIES), fixture(), captured_at=STAMP)
        output = build_m365_report("Synthetic Teams Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_teams_section(sources)])
        document = Document(BytesIO(output))
        tables = {}
        for table in document.tables:
            header = tuple(cell.text for cell in table.rows[0].cells)
            if header[:2] == ("Policy name", "Scope"):
                tables[header[2]] = [tuple(cell.text for cell in row.cells) for row in table.rows[1:]]
        self.assertEqual(tables["Enable federation access"],
                         [("Global", "Organization default", "True", "Not available"),
                          ("Synthetic Partner Policy", "Custom", "False", "Not available")])
        self.assertEqual([row[:3] for row in tables["Allow chat"]],
                         [("Global", "Organization default", "True"), ("Synthetic Chat Policy", "Custom", "False")])
        meeting = tables["Allow anonymous users to join"]
        self.assertEqual([row[0] for row in meeting],
                         ["Global", "Synthetic Open Meetings", "Synthetic Restricted Meetings"])
        self.assertEqual(meeting[0][4], "Not set")
        captions = [p.text for p in document.paragraphs if p.style.name == "Caption"]
        for title in ("External access policy inventory", "Messaging policy inventory", "Meeting policy inventory"):
            self.assertTrue(any(title in caption for caption in captions))
        text = [p.text for p in document.paragraphs]
        inventory = next(i for i, value in enumerate(captions) if "Meeting policy inventory" in value)
        detail = next(i for i, value in enumerate(captions[inventory:]) if "Meeting Scheduling settings" in value)
        self.assertGreater(detail, 0)
        self.assertIn("Synthetic Restricted Meetings", text)
        cells = "\n".join(c.text for t in document.tables for row in t.rows for c in row.cells)
        self.assertNotIn("[Client/Entity/Company Name]", cells)

    def test_policy_names_have_no_scope_prefix_and_captions_mode_is_readable(self):
        responses = fixture()
        for key in ("teams:external-access:Get-CsExternalAccessPolicy", "teams:messaging-policies:Get-CsTeamsMessagingPolicy",
                    "teams:meeting-policies:Get-CsTeamsMeetingPolicy"):
            responses[key]["records"][1]["Identity"] = "Tag:Synthetic Tagged"
        responses["teams:guest-access:Get-CsTeamsGuestMeetingConfiguration"]["records"][0][
            "LiveCaptionsEnabledType"] = "DisabledUserOverride"
        document = Document(BytesIO(build_m365_report("Synthetic Teams Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001",
            [build_teams_section(collect_mocked_teams(tuple(CATEGORIES), responses, captured_at=STAMP))])))
        paragraphs = [p.text for p in document.paragraphs]
        self.assertFalse([value for value in paragraphs if "Tag:" in value])
        self.assertEqual(sum(value.endswith("the configuration of Synthetic Tagged.") for value in paragraphs), 3)
        rows = [tuple(c.text for c in row.cells) for t in document.tables for row in t.rows]
        self.assertEqual([row[1] for row in rows if row[0] == "Synthetic Tagged"], ["Custom"] * 3)
        # The setting itself keeps the identity as Teams returned it.
        self.assertIn(("Policy identity", "Tag:Synthetic Tagged"), rows)
        self.assertIn(("Live captions mode", "Off, users can turn it on"), rows)

    def test_empty_or_denied_policy_sources_render_no_inventory(self):
        selected = ("teams:external-access", "teams:messaging-policies", "teams:meeting-policies")
        responses = {
            "teams:external-access:Get-CsTenantFederationConfiguration": {"status": "unsupported", "records": []},
            "teams:external-access:Get-CsExternalAccessPolicy": {"status": "permission_denied", "records": []},
            "teams:messaging-policies:Get-CsTeamsMessagingPolicy": {"status": "empty", "records": []},
            "teams:meeting-policies:Get-CsTeamsMeetingPolicy": {"status": "retrieval_failed", "records": []},
        }
        sources = collect_mocked_teams(selected, responses, captured_at=STAMP)
        document = Document(BytesIO(build_m365_report("Synthetic Teams Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_teams_section(sources)])))
        self.assertFalse(any(t.rows[0].cells[0].text == "Policy name" for t in document.tables))
        text = "\n".join(p.text for p in document.paragraphs)
        self.assertIn("No policies are defined.", text)
        self.assertIn("Configuration details are not available in this report.", text)
        self.assertNotIn("Get-Cs", main_text(document))

    def test_allowed_and_blocked_domains(self):
        from unittest.mock import patch

        def shown(**values):
            sources = collect_mocked_teams(("teams:external-access",), {
                "teams:external-access:Get-CsTenantFederationConfiguration": {
                    "status": "captured", "records": [{"AllowFederatedUsers": True, **values}]},
                "teams:external-access:Get-CsExternalAccessPolicy": {
                    "status": "captured", "records": [{"Identity": "Global"}]}}, captured_at=STAMP)
            with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
                document = Document(BytesIO(build_m365_report("Synthetic Teams Review", "Synthetic Client",
                    "00000000-0000-0000-0000-000000000001", [build_teams_section(sources)])))
            rows = {row.cells[0].text: row.cells[1].text for table in document.tables for row in table.rows
                    if len(row.cells) == 2}
            return (rows["Allowed external domains"], rows["Blocked external domains"]), document

        ignored = "The blocked domains have no effect while only specific domains are allowed."
        for allowed, blocked, expected in (
                ("AllowAllKnownDomains", [], ("All external domains", "None")),
                ("AllowAllKnownDomains", ["b.example"], ("All external domains except the blocked domains", "b.example")),
                (["a.example", "c.example"], [], ("a.example\nc.example", "None")),
                (["a.example"], ["b.example"], ("a.example", "b.example")),
                ([], None, ("None", "Not set")), ([""], [], ("None", "None")),
                ("Something else", {"Domain": "b.example"}, ("Not available", "Not available")),
                ([1], ["bad\nname"], ("Not available", "Not available"))):
            with self.subTest(allowed=allowed, blocked=blocked):
                found, document = shown(AllowedDomains=allowed, BlockedDomains=blocked)
                self.assertEqual(found, expected)
                self.assertEqual(ignored in main_text(document), allowed == ["a.example"])
        self.assertEqual(shown()[0], ("Not available", "Not available"))  # an earlier frontend does not send them
        names = [f"partner-{number}.example" for number in range(25)]
        found, document = shown(AllowedDomains=names, BlockedDomains=[])
        self.assertEqual(found, ("25 domains, listed below", "None"))
        self.assertIn(["Domain", *names], [[row.cells[0].text for row in table.rows] for table in document.tables])

    def test_external_org_communication_enum_names_only(self):
        key = "teams:external-access:Get-CsExternalAccessPolicy"
        base = {"teams:external-access:Get-CsTenantFederationConfiguration": {
            "status": "captured", "records": [{"AllowFederatedUsers": True}]}}

        def policy(value):
            return {**base, key: {"status": "captured", "records": [
                {"Identity": "Global", "CommunicationWithExternalOrgs": value}]}}

        # Integer enum serialization, unknown names, case variants and objects fail closed.
        for value in (4, "4", "blockallexternaldomains", "BlockAll", {"Value": "OrganizationDefault"}, True):
            with self.subTest(value=value), self.assertRaises(TeamsValidationError):
                collect_mocked_teams(("teams:external-access",), policy(value), captured_at=STAMP)
        sources = collect_mocked_teams(("teams:external-access",), policy("BlockAllExternalDomains"), captured_at=STAMP)
        self.assertEqual(sources[1].records[0]["CommunicationWithExternalOrgs"], "BlockAllExternalDomains")
        nulled = collect_mocked_teams(("teams:external-access",), policy(None), captured_at=STAMP)
        self.assertIsNone(nulled[1].records[0]["CommunicationWithExternalOrgs"])
        document = Document(BytesIO(build_m365_report("Synthetic Teams Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_teams_section(sources)])))
        rows = {row.cells[0].text: row.cells[1].text for table in document.tables for row in table.rows
                if len(row.cells) == 2}
        self.assertEqual(rows["External organization communication mode"], "Block all external domains")

    def test_entra_snapshot_path_rejects_teams_categories(self):
        from fastapi import HTTPException
        from entra_api import parse_snapshot
        snapshot = '{"tenant": "00000000-0000-0000-0000-000000000001", "captured": "2026-12-07T00:00:00Z", "rows": []}'
        for selected in ('["teams:guest-access"]', '["teams:meeting-policies", "overview"]'):
            with self.subTest(selected=selected), self.assertRaises(HTTPException) as caught:
                parse_snapshot(selected, snapshot)
            self.assertEqual(caught.exception.status_code, 400)

    def test_verified_live_collection_teams_only_and_provenance_failures(self):
        import json
        from fastapi import HTTPException
        from entra_api import prepare_mixed_teams_export
        tenant = "00000000-0000-0000-0000-000000000001"
        operator = "00000000-0000-0000-0000-000000000002"
        selected = list(CATEGORIES)
        payload = {"verifiedTenantId": tenant, "verifiedOperatorId": operator,
                   "capturedAt": STAMP.isoformat(), "responses": fixture()}
        snapshot = json.dumps({"tenant": tenant, "captured": STAMP.isoformat(), "rows": []})
        args, exchange, defender, purview, intune, teams = prepare_mixed_teams_export(
            "Synthetic Teams", "Synthetic Client", json.dumps(selected), snapshot, None, json.dumps(payload))
        self.assertEqual((exchange, defender, purview, intune), (None, None, None, None))
        self.assertEqual(len(teams.sources), 8)
        section = build_teams_section(teams.sources, verified_snapshot=teams)
        document = Document(BytesIO(build_m365_report(*args[:3], [section])))
        text = "\n".join([p.text for p in document.paragraphs] +
                         [c.text for t in document.tables for row in t.rows for c in row.cells])
        # Appendix A was removed on 2026-12-16 (owner decision): the delegated sign-in provenance and the technical
        # limitations stay in the internal collection source and are not printed in the document.
        self.assertIn("Delegated Microsoft Teams PowerShell", section.source.name)
        self.assertIn("application-issued delegated tokens", section.source.description)
        for internal in ("Delegated Microsoft Teams PowerShell", "application-issued delegated tokens", "Appendix",
                         "Collection source for Microsoft Teams", "property mapping"):
            self.assertNotIn(internal, text)
        self.assertNotIn("Interactive Microsoft Teams PowerShell", text)
        self.assertNotIn("ynthetic Microsoft Teams", text)
        self.assertIn("Synthetic Restricted Meetings", text)
        # Client-facing body: no collection terms or Appendix A references.
        body = main_text(document)
        for term in ("Appendix A", "Get-Cs", "selected operator", "Not collected", "returned for", "Not returned",
                     "validated property mapping"):
            self.assertNotIn(term, body)
        self.assertIn("Below are the Microsoft Teams configurations for Synthetic Client.", body)
        # Meeting engagement and content protection: returned values under their admin center names; two policies did not
        # return any of them (an earlier frontend).
        self.assertEqual(body.count("Configuration details are not available in this report."), 2 * 2)
        rows = [tuple(c.text for c in row.cells) for t in document.tables for row in t.rows]
        for row in (("Meeting chat", "On for everyone but anonymous users"), ("Reactions", "True"),
                    ("Watermark videos", "False"), ("Watermark shared content", "Not available"),
                    ("Q&A", "Not available"), ("Lobby bypass setting", "People in my org"),
                    ("Screen sharing mode", "Entire screen")):
            self.assertIn(row, rows)
        with self.assertRaises(TeamsValidationError):
            build_teams_section(teams.sources[:1], verified_snapshot=teams)
        other = "00000000-0000-0000-0000-000000000009"
        responses = fixture()
        bad_payloads = {
            "tenant mismatch": dict(payload, verifiedTenantId=other),
            "zero operator": dict(payload, verifiedOperatorId="00000000-0000-0000-0000-000000000000"),
            "capture mismatch": dict(payload, capturedAt="2026-12-05T00:00:00+00:00"),
            "extra source": dict(payload, responses={**responses, "teams:guest-access:Get-CsTenant": {
                "status": "captured", "records": [{}]}}),
            "missing source": dict(payload, responses={k: v for k, v in responses.items()
                                                       if not k.endswith("Get-CsTeamsMeetingPolicy")}),
            "extra key": dict(payload, token="x"),
            "unknown authentication marker": dict(payload, authentication="Interactive"),
            "integer enum": dict(payload, responses={**responses, "teams:external-access:Get-CsExternalAccessPolicy": {
                "status": "captured", "records": [{"Identity": "Global", "CommunicationWithExternalOrgs": 4}]}}),
        }
        for name, bad in bad_payloads.items():
            with self.subTest(name=name), self.assertRaises(HTTPException) as caught:
                prepare_mixed_teams_export("Synthetic Teams", "Synthetic Client", json.dumps(selected), snapshot,
                                           None, json.dumps(bad))
            self.assertEqual(caught.exception.status_code, 400)
        for bad_selected in (["teams:unsupported"], ["teams:guest-access", "teams:guest-access"], ["domains"]):
            with self.subTest(selected=bad_selected), self.assertRaises(HTTPException):
                prepare_mixed_teams_export("Synthetic Teams", "Synthetic Client", json.dumps(bad_selected), snapshot,
                                           None, json.dumps(payload))

    def test_authentication_marker_selects_appendix_wording_and_fails_closed(self):
        import uuid
        from teams_config import validate_live_teams_collection
        tenant = uuid.UUID("00000000-0000-0000-0000-000000000001")
        payload = {"verifiedTenantId": str(tenant), "verifiedOperatorId": "00000000-0000-0000-0000-000000000002",
                   "capturedAt": STAMP.isoformat(), "responses": {
                       "teams:messaging-settings:Get-CsTeamsMessagingConfiguration": {"status": "empty", "records": []}}}
        selected = ["teams:messaging-settings"]
        sources = {}
        for name, marked in (("tokens", payload), ("interactive", dict(payload, authentication="interactive")),
                             ("dedicated", dict(payload, authentication="dedicated"))):
            snapshot = validate_live_teams_collection(selected, marked, tenant_id=tenant)
            self.assertEqual(snapshot.authentication, "application" if name == "tokens" else name)
            sources[name] = build_teams_section(snapshot.sources, verified_snapshot=snapshot).source
        interactive, tokens, dedicated = sources["interactive"], sources["tokens"], sources["dedicated"]
        self.assertEqual(interactive.name, "Interactive Microsoft Teams PowerShell sign-in (read-only Get-Cs* commands)")
        self.assertIn("signed in to interactively; no application-issued token was used", interactive.description)
        self.assertNotIn("delegated", interactive.name + interactive.description)
        self.assertEqual(tokens.name, "Delegated Microsoft Teams PowerShell (read-only Get-Cs* commands)")
        self.assertIn("application-issued delegated tokens", tokens.description)
        self.assertNotIn("interactive", (tokens.name + tokens.description).lower())
        # Dedicated Teams app registration: delegated tokens, no additional sign-in, Graph-verified identity.
        self.assertEqual(dedicated.name, "Delegated Microsoft Teams PowerShell, dedicated Teams app registration "
                                         "(read-only Get-Cs* commands)")
        self.assertIn("delegated tokens issued to a dedicated Microsoft Teams app registration", dedicated.description)
        self.assertIn("without an additional sign-in", dedicated.description)
        self.assertIn("Microsoft Graph confirmed the tenant and the operator", dedicated.description)
        self.assertNotIn("interactive", (dedicated.name + dedicated.description).lower())
        self.assertNotIn("application-issued", dedicated.description)
        for source in (interactive, tokens, dedicated):
            self.assertIn("Policy assignments and effective policy resolution are not collected", source.description)
        for bad in ("Interactive", "Dedicated", "delegated", "application", "", None, True, ["interactive"],
                    ["dedicated"], {"mode": "interactive"}):
            with self.subTest(authentication=bad), self.assertRaises(TeamsValidationError):
                validate_live_teams_collection(selected, dict(payload, authentication=bad), tenant_id=tenant)

    def test_verified_teams_combines_with_entra_and_intune(self):
        import json
        from entra_api import prepare_mixed_teams_export
        tenant = "00000000-0000-0000-0000-000000000001"
        operator = "00000000-0000-0000-0000-000000000002"
        teams_payload = json.dumps({"verifiedTenantId": tenant, "verifiedOperatorId": operator,
            "capturedAt": STAMP.isoformat(), "responses": {
                "teams:messaging-settings:Get-CsTeamsMessagingConfiguration": {"status": "empty", "records": []}}})
        snapshot = json.dumps({"tenant": tenant, "captured": STAMP.isoformat(), "rows": [
            {"category": "domains", "result": {"status": "empty", "message": "No domains returned."}}]})
        args, *_, intune, teams = prepare_mixed_teams_export(
            "Synthetic Mixed", "Synthetic Client", json.dumps(["domains", "teams:messaging-settings"]), snapshot,
            None, teams_payload)
        self.assertEqual(len(args[4]), 1)
        self.assertIsNone(intune)
        self.assertEqual(teams.sources[0].status, "empty")
        intune_payload = json.dumps({"verifiedTenantId": tenant, "verifiedOperatorId": operator,
            "capturedAt": STAMP.isoformat(), "responses": {"/deviceManagement/deviceCompliancePolicies": {"value": []}}})
        args, *_, intune, teams = prepare_mixed_teams_export(
            "Synthetic Mixed", "Synthetic Client", json.dumps(["intune:device-compliance", "teams:messaging-settings"]),
            json.dumps({"tenant": tenant, "captured": STAMP.isoformat(), "rows": []}), None, teams_payload, intune_payload)
        self.assertEqual(intune.sources[0].status, "empty")
        self.assertEqual(teams.verified_operator_id, intune.verified_operator_id)
        mismatched = intune_payload.replace(operator, "00000000-0000-0000-0000-000000000003")
        from fastapi import HTTPException
        with self.assertRaises(HTTPException):
            prepare_mixed_teams_export("Synthetic Mixed", "Synthetic Client",
                json.dumps(["intune:device-compliance", "teams:messaging-settings"]),
                json.dumps({"tenant": tenant, "captured": STAMP.isoformat(), "rows": []}), None, teams_payload, mismatched)

    def test_teams_labels_reach_overview_provider_with_teams_scope(self):
        import json
        from unittest.mock import Mock, patch
        import entra_api
        import m365_final_config_agents
        labels = tuple(CATEGORIES.values())
        completion = Mock(status_code=200, json=lambda: {"choices": [{"finish_reason": "stop", "message": {
            "content": json.dumps({label: f"General description of the {label} area." for label in labels})}}],
            "usage": {"prompt_tokens": 20, "completion_tokens": 10}})
        with patch.object(m365_final_config_agents, "AGENT_OPENAI_ENDPOINT", "https://example.invalid"), \
                patch.object(m365_final_config_agents, "AGENT_OPENAI_KEY", "synthetic"), \
                patch.object(m365_final_config_agents.requests, "post", return_value=completion) as post:
            descriptions, _, _ = entra_api.generate_entra_overviews(labels)
        self.assertEqual(set(descriptions), set(labels))
        self.assertEqual(json.loads(post.call_args.kwargs["json"]["messages"][1]["content"]),
                         ["Executive Summary", "Document Objective", "Microsoft Teams", *labels])


if __name__ == "__main__":
    unittest.main()
