"""Synthetic SharePoint/OneDrive checks; no PowerShell or tenant access."""

import test_offline  # noqa: F401  (first: keeps tests offline)
import re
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
from sharepoint_config import (SharePointValidationError, build_sharepoint_section,
                               collect_mocked_sharepoint)


STAMP = datetime(2026, 12, 4, tzinfo=timezone.utc)
ACTIVE = "sharepoint:active-sites:Get-SPOSite"
DELETED = "sharepoint:deleted-sites:Get-SPODeletedSite"
SHARING_TENANT = "sharepoint:sharing:Get-SPOTenant"
SHARING_SITES = "sharepoint:sharing:Get-SPOSite"
ACCESS_TENANT = "sharepoint:access-control:Get-SPOTenant"
IDLE = "sharepoint:access-control:Get-SPOBrowserIdleSignOut"


def site(n):
    return {"Url": f"https://synthetic.sharepoint.com/sites/{n}", "Title": f"Synthetic {n}",
            "Template": "STS#3", "SharingCapability": "Disabled"}


class SharePointOfflineTests(unittest.TestCase):
    def test_reference_categories_document_and_toc(self):
        responses = {
            ACTIVE: {"status": "captured", "records": [site("one"), site("two")], "identityDetailed": True},
            DELETED: {"status": "captured", "records": [dict(site("old"), DeletionTime="2026-12-01T00:00:00Z")]},
            SHARING_TENANT: {"status": "captured", "records": [{"SharingCapability": "Disabled",
                              "OneDriveSharingCapability": "ExistingExternalUserSharing"}]},
            SHARING_SITES: {"status": "captured", "records": [site("one")], "identityDetailed": True},
            ACCESS_TENANT: {"status": "captured", "records": [{"IPAddressEnforcement": False,
                            "LegacyAuthProtocolsEnabled": False, "ConditionalAccessPolicy": None}]},
            IDLE: {"status": "captured", "records": [{"Enabled": True,
                   "WarnAfter": "00:45:00", "SignOutAfter": "01:00:00"}]},
        }
        selected = ("sharepoint:active-sites", "sharepoint:deleted-sites",
                    "sharepoint:sharing", "sharepoint:access-control")
        sources = collect_mocked_sharepoint(selected, responses, captured_at=STAMP)
        self.assertEqual([row.status for row in sources], ["captured"] * 6)
        self.assertEqual([len(row.records) for row in sources], [2, 1, 1, 1, 1, 1])
        section = build_sharepoint_section(sources)
        self.assertEqual(len(section.categories), 4)
        output = build_m365_report("Synthetic SharePoint Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [section])
        with ZipFile(BytesIO(output)) as archive:
            self.assertIsNone(archive.testzip())
            self.assertFalse(any("vbaProject" in name for name in archive.namelist()))
        document = Document(BytesIO(output))
        text = "\n".join(paragraph.text for paragraph in document.paragraphs)
        cells = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        for heading in ("Active Sites", "Deleted Sites", "Sharing Policies", "Access Control Settings",
                        "Unmanaged Device", "Idle Session Timeout", "Network Location",
                        "Apps That Don't Use Modern Authentication", "OneDrive Access Restriction"):
            self.assertIn(heading, text)
        self.assertIn("Synthetic SharePoint/OneDrive fixture", text)
        self.assertIn("Not returned", cells)
        self.assertIn("Null", cells)
        self.assertNotIn("[Client/Entity/Company Name]", cells)
        self.assertTrue(any(p._p.xpath('.//w:hyperlink') for p in document.paragraphs
                            if p.style.name.lower().startswith('toc')))
        self.assertTrue(any(p.style.name == 'Caption' for p in document.paragraphs))

    def test_limited_site_query_does_not_claim_sharing_override(self):
        rows = collect_mocked_sharepoint(("sharepoint:sharing",), {
            SHARING_TENANT: {"status": "captured", "records": [{"SharingCapability": "Disabled"}]},
            SHARING_SITES: {"status": "captured", "records": [site("one")]},
        }, captured_at=STAMP)
        self.assertNotIn("SharingCapability", rows[1].records[0])
        self.assertIn("filtered or limited", rows[1].limitation)

    def test_active_site_reference_properties_and_detailed_guard(self):
        fixture = dict(site("reference"), Owner="Synthetic Owner", StorageQuota=2048,
                       StorageUsageCurrent=1024, InformationBarriersMode="Open",
                       SensitivityLabel="synthetic-label")
        limited = collect_mocked_sharepoint(("sharepoint:active-sites",), {
            ACTIVE: {"status": "captured", "records": [fixture]}
        }, captured_at=STAMP)[0]
        self.assertEqual(limited.records[0]["Owner"], "Synthetic Owner")
        self.assertEqual(limited.records[0]["StorageQuota"], 2048)
        self.assertNotIn("SensitivityLabel", limited.records[0])
        detailed = collect_mocked_sharepoint(("sharepoint:active-sites",), {
            ACTIVE: {"status": "captured", "records": [fixture], "identityDetailed": True}
        }, captured_at=STAMP)[0]
        self.assertEqual(detailed.records[0]["SensitivityLabel"], "synthetic-label")
        output = build_m365_report("Synthetic Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_sharepoint_section((detailed,))])
        document = Document(BytesIO(output))
        cells = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        for label in ("Primary Owner (source value)", "Storage Quota (source units)",
                      "Information Barriers Mode", "Sensitivity Label (source value)", "synthetic-label"):
            self.assertIn(label, cells)
        captions = [p.text for p in document.paragraphs if p.style.name == "Caption"]
        self.assertTrue(any(c.endswith(". Active site inventory") for c in captions))
        self.assertTrue(any("identity-specific reads" in c for c in captions))

    def test_empty_denied_partial_and_null_are_distinct(self):
        rows = collect_mocked_sharepoint(("sharepoint:active-sites", "sharepoint:deleted-sites"), {
            ACTIVE: {"status": "empty", "records": []},
            DELETED: {"status": "permission_denied", "records": []},
        }, captured_at=STAMP)
        self.assertEqual((rows[0].status, rows[1].status), ("empty", "permission_denied"))
        rows = collect_mocked_sharepoint(("sharepoint:active-sites",), {
            ACTIVE: {"status": "captured", "records": [dict(site("one"), Title=None)],
                     "truncated": True},
        }, captured_at=STAMP)
        self.assertEqual(rows[0].status, "partial")
        self.assertIsNone(rows[0].records[0]["Title"])

    def test_invalid_response_and_bounds_fail_closed(self):
        for response in ({"status": "captured", "records": [dict(site("one"), StorageUsageCurrent="bad")]},
                         {"status": "captured", "records": [dict(site("one"), StorageQuota="bad")]},
                         {"status": "captured", "records": [dict(site("one"), Owner="x" * 2049)]},
                         {"status": "captured", "records": [dict(site("one"), Url="http://bad.test")]},
                         {"status": "captured", "records": []},
                         {"status": "empty", "records": [site("one")]},
                         {"status": "captured", "records": [site(str(i)) for i in range(2001)]}):
            with self.subTest(response=response.get("status")), self.assertRaises(SharePointValidationError):
                collect_mocked_sharepoint(("sharepoint:active-sites",), {ACTIVE: response}, captured_at=STAMP)

    def test_verified_dotnet_shapes_preserve_values_and_absence(self):
        enum = lambda name, value: {"type": "Microsoft.Online.SharePoint.TenantManagement." + name,
                                    "value": value}
        rows = collect_mocked_sharepoint(("sharepoint:sharing", "sharepoint:access-control",
                                          "sharepoint:deleted-sites"), {
            SHARING_TENANT: {"status": "captured", "records": [{
                "SharingCapability": enum("SharingCapabilities", "Disabled"),
                "DefaultSharingLinkType": enum("SharingLinkType", "Direct"),
                "DefaultLinkPermission": None}]},
            SHARING_SITES: {"status": "captured", "records": [dict(site("one"),
                SharingCapability=enum("SharingCapabilities", "Disabled"))]},
            ACCESS_TENANT: {"status": "captured", "records": [{
                "IPAddressEnforcement": {"type": "System.Boolean", "value": False},
                "LegacyAuthProtocolsEnabled": {"type": "System.Boolean", "value": True}}]},
            IDLE: {"status": "captured", "records": [{
                "Enabled": {"type": "System.Boolean", "value": False},
                "WarnAfter": {"type": "System.TimeSpan", "value": "00:45:00"},
                "SignOutAfter": {"type": "System.TimeSpan", "value": "1.02:00:00"}}]},
            DELETED: {"status": "captured", "records": [{
                "Url": "https://synthetic.sharepoint.com/sites/old",
                "DeletionTime": {"type": "System.DateTime", "value": "2026-12-04T01:00:00Z"}}]},
        }, captured_at=STAMP)
        self.assertEqual(rows[0].records[0]["SharingCapability"], "Disabled")
        self.assertIsNone(rows[0].records[0]["DefaultLinkPermission"])
        self.assertNotIn("SharingCapability", rows[1].records[0])
        self.assertIs(rows[2].records[0]["IPAddressEnforcement"], False)
        self.assertIs(rows[2].records[0]["LegacyAuthProtocolsEnabled"], True)
        self.assertIs(rows[3].records[0]["Enabled"], False)
        self.assertEqual(rows[3].records[0]["SignOutAfter"], "1.02:00:00")
        self.assertEqual(rows[4].records[0]["DeletionTime"], "2026-12-04T01:00:00Z")
        self.assertNotIn("Title", rows[4].records[0])

    def test_typed_values_fail_closed_on_wrong_type_or_format(self):
        for bad in ({"type": "System.Boolean", "value": "False"},
                    {"type": "System.TimeSpan", "value": "garbage"}):
            key = "Enabled" if bad["type"] == "System.Boolean" else "WarnAfter"
            with self.subTest(key=key), self.assertRaises(SharePointValidationError):
                collect_mocked_sharepoint(("sharepoint:access-control",), {
                    ACCESS_TENANT: {"status": "captured", "records": [{}]},
                    IDLE: {"status": "captured", "records": [{key: bad}]},
                }, captured_at=STAMP)

    def test_report_describes_settings_without_losing_empty_or_disabled_state(self):
        responses = {
            SHARING_TENANT: {"status": "captured", "records": [{
                "SharingCapability": "ExistingExternalUserSharingOnly",
                "DefaultSharingLinkType": "Internal", "DefaultLinkPermission": "View"}]},
            SHARING_SITES: {"status": "captured", "records": [dict(site("alpha"),
                SharingCapability="ExternalUserSharingOnly")], "identityDetailed": True},
            ACCESS_TENANT: {"status": "captured", "records": [{
                "ConditionalAccessPolicy": "BlockAccess", "IPAddressEnforcement": False,
                "IPAddressAllowList": "", "LegacyAuthProtocolsEnabled": False}]},
            IDLE: {"status": "captured", "records": [{"Enabled": False,
                "WarnAfter": "00:10:00", "SignOutAfter": "00:20:00"}]},
        }
        rows = collect_mocked_sharepoint(("sharepoint:sharing", "sharepoint:access-control"),
                                         responses, captured_at=STAMP)
        self.assertIn("queried site", rows[1].limitation)
        output = build_m365_report("Synthetic Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_sharepoint_section(rows)])
        doc = Document(BytesIO(output))
        cells = "\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
        for expected in ("Existing guests only", "People in the organization link", "View permission",
                         "New and existing guests; anonymous links disabled", "Access blocked",
                         "Off (False)", "Blocked (False)", "Empty string",
                         "00:10:00 (configured duration; idle sign-out is off)"):
            self.assertIn(expected, cells)

    def test_site_inventories_limited_query_deleted_sites_and_multi_page(self):
        sites = [dict(site(f"s{index:03d}"), Owner="Synthetic Owner", StorageUsageCurrent=index,
                      StorageQuota=1024) for index in range(120)]
        rows = collect_mocked_sharepoint(("sharepoint:active-sites", "sharepoint:deleted-sites"), {
            ACTIVE: {"status": "captured", "records": sites},
            DELETED: {"status": "captured", "records": [{
                "Url": "https://synthetic.sharepoint.com/sites/old",
                "DeletionTime": {"type": "System.DateTime", "value": "2026-12-04T01:00:00Z"}}]},
        }, captured_at=STAMP)
        output = build_m365_report("Synthetic Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_sharepoint_section(rows)])
        document = Document(BytesIO(output))
        text = "\n".join(p.text for p in document.paragraphs)
        # 120 sites use the accepted embedded-workbook path; the one-row deleted inventory stays native.
        self.assertIn("120 records are available in the embedded workbook.", text)
        with ZipFile(BytesIO(output)) as archive:
            self.assertEqual(len([n for n in archive.namelist() if n.startswith("word/embeddings/")
                                  and n.endswith(".xlsx")]), 1)
        self.assertFalse(any("identity-specific reads" in p.text for p in document.paragraphs
                             if p.style.name == "Caption"))
        self.assertIn("identity-specific reads are required", text)
        self.assertNotIn("External sharing disabled", "\n".join(c.text for t in document.tables
                                                              for r in t.rows for c in r.cells))
        deleted = [t for t in document.tables if t.rows[0].cells[-1].text == "Deleted At"]
        self.assertEqual(len(deleted), 1)
        self.assertEqual([c.text for c in deleted[0].rows[1].cells][:2],
                         ["Not returned", "https://synthetic.sharepoint.com/sites/old"])
        self.assertEqual(deleted[0].rows[1].cells[3].text, "2026-12-04 01:00 UTC")
        self.assertTrue(all(r._tr.xpath("./w:trPr/w:cantSplit") for r in deleted[0].rows))
        self.assertTrue(deleted[0].rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
        captions = [p.text for p in document.paragraphs if p.style.name == "Caption"]
        self.assertEqual([int(c.split(".")[0].removeprefix("Table ")) for c in captions],
                         list(range(1, len(captions) + 1)))

    def test_mixed_sharepoint_and_intune_document_keeps_both_sections(self):
        from intune_config import build_intune_section, collect_mocked_intune
        intune = build_intune_section(collect_mocked_intune(("intune:device-compliance",), {
            "/deviceManagement/deviceCompliancePolicies": {"value": []}}, captured_at=STAMP))
        sharepoint = build_sharepoint_section(collect_mocked_sharepoint(("sharepoint:access-control",), {
            ACCESS_TENANT: {"status": "permission_denied", "records": []},
            IDLE: {"status": "captured", "records": [{"Enabled": False, "WarnAfter": "00:00:00",
                                                      "SignOutAfter": "00:00:00"}]}}, captured_at=STAMP))
        document = Document(BytesIO(build_m365_report("Synthetic Review", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [intune, sharepoint])))
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        self.assertIn("3 Microsoft Intune", headings)
        self.assertIn("4 SharePoint & OneDrive", headings)
        text = "\n".join([p.text for p in document.paragraphs] +
                         [c.text for t in document.tables for r in t.rows for c in r.cells])
        # Appendix A was removed on 2026-12-16 (owner decision): no collection status is printed in the document.
        self.assertNotIn("permission denied", text)
        self.assertNotIn("Appendix", text)
        self.assertIn("00:00:00 (configured duration; idle sign-out is off)", text)
        self.assertIn("OneDrive security-group restriction", text)



LIVE_TENANT = "00000000-0000-0000-0000-000000000001"
LIVE_OPERATOR = "00000000-0000-0000-0000-000000000002"
ENUM = "Microsoft.Online.SharePoint.TenantManagement."
SHARING = "Microsoft.SharePoint.Client.Sharing."
EMPTY_ID = "00000000-0000-0000-0000-000000000000"


def site_id(n):
    import uuid
    return str(uuid.uuid5(uuid.NAMESPACE_URL, f"https://synthetic.sharepoint.com/sites/{n}"))


def live_site(n, **extra):
    record = {"Url": f"https://synthetic.sharepoint.com/sites/{n}", "Title": f"Synthetic {n}", "Template": "STS#3",
              "Owner": "", "OwnerName": "", "OwnerEmail": "", "StorageUsageCurrent": 10, "StorageQuota": 1024,
              "InformationBarrierMode": "Open", "IsTeamsConnected": False, "IsTeamsChannelConnected": False,
              "GroupId": EMPTY_ID, "RelatedGroupId": EMPTY_ID, "HubSiteId": EMPTY_ID, "SiteId": site_id(n),
              "SharingCapability": {"type": ENUM + "SharingCapabilities", "value": "Disabled"},
              "ConditionalAccessPolicy": {"type": ENUM + "SPOConditionalAccessPolicyType", "value": "AllowFullAccess"},
              "SensitivityLabel": None, "LastContentModifiedDate": {"type": "System.DateTime", "value": "2026-11-30T08:15:00"}}
    record.update(extra)
    return record


def live_responses(**overrides):
    """PnP.PowerShell worker output in the shape the collector hands over; synthetic values only."""
    responses = {
        "Get-PnPTenantSite": {"status": "captured", "records": [live_site("one"), live_site("two")], "truncated": False,
                              "unexpected": [], "detailed": True},
        "Get-PnPTenantDeletedSite": {"status": "captured", "truncated": False, "unexpected": [], "records": [
            {"Url": "https://synthetic.sharepoint.com/sites/old",
             "DeletionTime": {"type": "System.DateTime", "value": "2026-12-04T01:00:00Z"}},
            {"Url": "https://synthetic.sharepoint.com/sites/older",
             "DeletionTime": {"type": "System.DateTime", "value": "2026-12-03T10:00:00"}}]},
        "Get-PnPTenant": {"status": "captured", "truncated": False, "unexpected": [], "records": [{
            "SharingCapability": {"type": ENUM + "SharingCapabilities", "value": "ExternalUserAndGuestSharing"},
            "CoreSharingCapability": {"type": ENUM + "SharingCapabilities", "value": "ExternalUserSharingOnly"},
            "OneDriveSharingCapability": {"type": ENUM + "SharingCapabilities", "value": "Disabled"},
            "DefaultSharingLinkType": {"type": ENUM + "SharingLinkType", "value": "Direct"},
            "DefaultLinkPermission": {"type": ENUM + "SharingPermissionType", "value": "Edit"},
            "CoreDefaultShareLinkScope": {"type": SHARING + "SharingScope", "value": "Organization"},
            "CoreDefaultShareLinkRole": {"type": SHARING + "Role", "value": "View"},
            "OneDriveDefaultShareLinkScope": {"type": SHARING + "SharingScope", "value": "Organization"},
            "OneDriveDefaultShareLinkRole": {"type": SHARING + "Role", "value": "View"},
            "SharingDomainRestrictionMode": {"type": ENUM + "SharingDomainRestrictionModes", "value": "None"},
            "SharingAllowedDomainList": "", "SharingBlockedDomainList": "",
            "WhoCanShareAnonymousAllowList": 0, "WhoCanShareAuthenticatedGuestAllowList": 0,
            "PreventExternalUsersFromResharing": True, "ExternalUserExpirationRequired": False,
            "ExternalUserExpireInDays": 60, "EmailAttestationRequired": True, "EmailAttestationReAuthDays": 30,
            "DisplayNamesOfFileViewers": True, "DisplayNamesOfFileViewersInSpo": False,
            "ConditionalAccessPolicy": {"type": ENUM + "SPOConditionalAccessPolicyType", "value": "AllowFullAccess"},
            "IPAddressEnforcement": False, "IPAddressAllowList": "", "LegacyAuthProtocolsEnabled": True,
            "AllowSelectSGsInODBListInTenant": None}]},
        "Get-PnPBrowserIdleSignout": {"status": "captured", "truncated": False, "unexpected": [], "records": [{
            "Enabled": False, "WarnAfter": {"type": "System.TimeSpan", "value": "00:00:00"},
            "SignOutAfter": {"type": "System.TimeSpan", "value": "00:00:00"}}]},
    }
    responses.update(overrides)
    return responses


def live_payload(responses=None, **overrides):
    payload = {"verifiedTenantId": LIVE_TENANT, "verifiedOperatorId": LIVE_OPERATOR, "capturedAt": STAMP.isoformat(),
               "authentication": "on-behalf-of", "responses": live_responses() if responses is None else responses}
    payload.update(overrides)
    return payload


def toc_entries(document):
    """(TOC level, entry text without its page number) for each Table of Contents entry."""
    return [(int(p.style.name.split()[-1]), p.text.split("\t")[0].strip()) for p in document.paragraphs
            if p.style.name.lower().startswith("toc ")]


def numbered_headings(document):
    """(level, text) of the headings in the Word heading styles (Table of Contents candidates), in body order."""
    return [(int(p.style.name.split()[-1]), p.text.strip()) for p in document.paragraphs
            if p.style.name.startswith("Heading ") and p.text.strip()]


def embedded_sheet(output, filename):
    """Header and typed cells ((kind, value, number format)) of an embedded workbook's first worksheet."""
    from xml.etree import ElementTree
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(BytesIO(output)) as package:
        data = package.read(f"word/embeddings/{filename}")
    with ZipFile(BytesIO(data)) as book:
        names = book.namelist()
        types = book.read("[Content_Types].xml").decode()
        shared = [("".join(t.text or "" for t in item.iter(f"{{{ns['m']}}}t")))
                  for item in ElementTree.fromstring(book.read("xl/sharedStrings.xml")).findall("m:si", ns)]
        styles = ElementTree.fromstring(book.read("xl/styles.xml"))
        sheet = ElementTree.fromstring(book.read("xl/worksheets/sheet1.xml"))
    formats = {fmt.get("numFmtId"): fmt.get("formatCode") for fmt in styles.iter(f"{{{ns['m']}}}numFmt")}
    formats.update({"0": None, "1": "0", "2": "0.00"})
    xfs = [xf.get("numFmtId") for xf in styles.find("m:cellXfs", ns)]
    rows = []
    for row in sheet.find("m:sheetData", ns).findall("m:row", ns):
        cells = []
        for cell in row.findall("m:c", ns):
            if cell.find("m:v", ns) is None:
                cells.append(("blank", "", None))
                continue
            value, kind = cell.find("m:v", ns).text, cell.get("t")
            number_format = formats.get(xfs[int(cell.get("s", 0))])
            cells.append(("text", shared[int(value)], None) if kind == "s" else
                         ("bool", value == "1", None) if kind == "b" else ("number", float(value), number_format))
        rows.append(cells)
    return {"names": names, "types": types, "frozen": sheet.find("m:sheetViews/m:sheetView/m:pane", ns) is not None,
            "filter": sheet.find("m:autoFilter", ns) is not None,
            "widths": [float(col.get("width")) for col in sheet.find("m:cols", ns)  # adjacent equal widths share a range
                       for _ in range(int(col.get("min")), int(col.get("max")) + 1)],
            "header": [value for _, value, _ in rows[0]], "rows": rows[1:]}


def body_text(document):
    """Client-facing paragraphs before Appendix A (without the table of contents), plus every table cell."""
    lines = []
    for paragraph in document.paragraphs:
        if paragraph.style.name.lower().startswith("toc"):
            continue
        if paragraph.text.startswith("Appendix A"):
            break
        lines.append(paragraph.text)
    return "\n".join(lines + [c.text for t in document.tables for r in t.rows for c in r.cells])


INVENTORY_HEADERS = ["Site name", "URL", "Teams", "Channel sites", "IBMode", "Storage used (GB)", "Primary admin", "Hub",
                     "Template", "Storage limit (GB)", "Storage used (%)", "Microsoft 365 group", "Sensitivity",
                     "External sharing", "Last content modified"]


class SharePointPresentationTests(unittest.TestCase):
    """Admin center terms and derived values, from returned values only (2026-12-16 document-quality revision)."""

    def test_sharing_tables_use_admin_center_terms_and_conditional_rows(self):
        from sharepoint_config import _sharing_tables
        tenant = live_responses()["Get-PnPTenant"]["records"][0]
        plain = {key: value["value"] if isinstance(value, dict) else value for key, value in tenant.items()}
        tables = dict(_sharing_tables(plain))
        self.assertEqual(list(tables), ["External sharing settings", "More external sharing settings",
                                        "File and folder link settings", "Other sharing settings"])
        # SharePoint uses the SharePoint-only level, not the organization-wide one; OneDrive its own.
        self.assertEqual(tables["External sharing settings"], [("SharePoint", "New and existing guests"),
                                                               ("OneDrive", "Only people in your organization")])
        changed = dict(plain, CoreSharingCapability=None, SharingDomainRestrictionMode="AllowList",
                       SharingAllowedDomainList="contoso.example  fabrikam.example,", PreventExternalUsersFromResharing=False,
                       ExternalUserExpirationRequired=True, ExternalUserExpireInDays=0, EmailAttestationRequired=False,
                       WhoCanShareAnonymousAllowList=0, WhoCanShareAuthenticatedGuestAllowList=2)
        tables = dict(_sharing_tables(changed))
        self.assertEqual(tables["External sharing settings"][0], ("SharePoint", "Anyone"))  # organization fallback
        self.assertEqual(tables["More external sharing settings"], [
            ("Limit external sharing by domain", "On"), ("Allowed domains", "contoso.example, fabrikam.example"),
            ("Allow only users in specific security groups to share externally", "On"),
            ("Allow guests to share items they don't own", "On"),
            ("Guest access to a site or OneDrive will expire automatically", "On"),
            ("Guest access expires after (days)", "0"),
            ("People who use a verification code must reauthenticate", "Off")])
        blocked = dict(_sharing_tables(dict(plain, SharingDomainRestrictionMode="BlockList", SharingBlockedDomainList="")))
        self.assertIn(("Blocked domains", "None"), blocked["More external sharing settings"])
        # Nothing returned: every setting Not available (never assumed Off), and no conditional rows.
        empty = dict(_sharing_tables({}))
        self.assertEqual({value for rows in empty.values() for _, value in rows}, {"Not available"})
        self.assertEqual(len(empty["More external sharing settings"]), 5)
        self.assertEqual(dict(_sharing_tables({"WhoCanShareAnonymousAllowList": 0}))["More external sharing settings"][1],
                         ("Allow only users in specific security groups to share externally", "Not available"))

    def test_default_links_fall_back_to_organization_defaults_and_split_when_different(self):
        from sharepoint_config import _default_links
        legacy = {"DefaultSharingLinkType": "Direct", "DefaultLinkPermission": "Edit",
                  "CoreDefaultShareLinkScope": "Uninitialized", "OneDriveDefaultShareLinkScope": "Uninitialized",
                  "CoreDefaultShareLinkRole": "None", "OneDriveDefaultShareLinkRole": "None"}
        self.assertEqual(_default_links(legacy), [("Default sharing link type", "Specific people"),
                                                  ("Default permission", "Edit")])
        split = dict(legacy, CoreDefaultShareLinkScope="Organization", OneDriveDefaultShareLinkScope="Anyone",
                     CoreDefaultShareLinkRole="View", OneDriveDefaultShareLinkRole="View")
        self.assertEqual(_default_links(split), [
            ("Default sharing link type (SharePoint)", "Only people in your organization"),
            ("Default sharing link type (OneDrive)", "Anyone with the link"), ("Default permission", "View")])
        self.assertEqual(_default_links({}), [("Default sharing link type", "Not available"),
                                              ("Default permission", "Not available")])

    def test_access_sections_report_verified_values_only(self):
        from sharepoint_config import _access_sections
        headings = ["Unmanaged Device", "Idle Session Timeout", "Network Location",
                    "Apps That Don't Use Modern Authentication", "OneDrive Access Restriction"]
        self.assertEqual(_access_sections(None, None), tuple((heading, None) for heading in headings))
        sections = dict(_access_sections({"ConditionalAccessPolicy": "AllowLimitedAccess", "IPAddressEnforcement": True,
                                          "IPAddressAllowList": "10.0.0.0/8,192.0.2.0/24",
                                          "LegacyAuthProtocolsEnabled": False, "AllowSelectSGsInODBListInTenant": 0},
                                         {"Enabled": True, "WarnAfter": "00:05:00", "SignOutAfter": "01:00:00"}))
        self.assertEqual(list(sections), headings)
        self.assertEqual(sections["Unmanaged Device"], [("Access from unmanaged devices", "Allow limited, web-only access")])
        self.assertEqual(sections["Idle Session Timeout"], [("Sign out inactive users automatically", "On"),
                                                            ("Warn users after", "5 minutes"),
                                                            ("Sign out users after", "1 hour")])
        self.assertEqual(sections["Network Location"], [("Allow access only from specific IP address ranges", "On"),
                                                        ("Allowed IP address ranges", "10.0.0.0/8, 192.0.2.0/24")])
        self.assertEqual(sections["Apps That Don't Use Modern Authentication"],
                         [("Access from apps that don't use modern authentication", "Block access")])
        self.assertEqual(sections["OneDrive Access Restriction"],
                         [("Restrict OneDrive access to only users in specified security groups", "Off")])
        sections = dict(_access_sections({"ConditionalAccessPolicy": "BlockAccess", "AllowSelectSGsInODBListInTenant": 3},
                                         {}))
        self.assertEqual(sections["Unmanaged Device"][0][1], "Block access")
        self.assertEqual(sections["OneDrive Access Restriction"][0][1], "On")
        # Values that were not returned are Not available, never Off or Block.
        self.assertEqual(sections["Idle Session Timeout"][0][1], "Not available")
        self.assertEqual(sections["Network Location"], [("Allow access only from specific IP address ranges", "Not available")])
        self.assertEqual(sections["Apps That Don't Use Modern Authentication"][0][1], "Not available")
        self.assertEqual(dict(_access_sections({"AllowSelectSGsInODBListInTenant": None}, None))[
            "OneDrive Access Restriction"][0][1], "Not available")

    def test_site_inventory_derives_values_without_substitution(self):
        from sharepoint_config import _site_inventory
        group, hub = "11111111-1111-1111-1111-111111111111", site_id("hub")
        records = [
            live_site("team", Template="group#0", IsTeamsConnected=True, GroupId=group, StorageUsageCurrent=0,
                      StorageQuota=0, Owner="c:0o.c|federateddirectoryclaimprovider|" + group, HubSiteId=hub,
                      InformationBarrierMode="OwnerModerated", SensitivityLabel=EMPTY_ID,
                      SharingCapability={"type": ENUM + "SharingCapabilities", "value": "ExternalUserAndGuestSharing"}),
            live_site("team-ch1", Template="TEAMCHANNEL#1", IsTeamsChannelConnected=True, RelatedGroupId=group),
            live_site("team-ch2", Template="TEAMCHANNEL#1", IsTeamsChannelConnected=True, RelatedGroupId=group),
            live_site("hub", Template="SITEPAGEPUBLISHING#0", OwnerName="Synthetic Admin", OwnerEmail="admin@example.test",
                      StorageUsageCurrent=1536, StorageQuota=3072, SensitivityLabel="22222222-2222-2222-2222-222222222222"),
            live_site("quiet", Template="CUSTOM#5", IsTeamsConnected=True, GroupId="33333333-3333-3333-3333-333333333333",
                      HubSiteId="44444444-4444-4444-4444-444444444444", OwnerEmail="owner@example.test",
                      InformationBarrierMode=None),
        ]
        plain = [{key: value["value"] if isinstance(value, dict) else value for key, value in record.items()}
                 for record in records]
        rows = {row[0]: row for row in _site_inventory(plain, complete=True)}
        team, hub_row, quiet = rows["Synthetic team"], rows["Synthetic hub"], rows["Synthetic quiet"]
        self.assertTrue(all(len(row) == 15 for row in rows.values()))
        self.assertEqual(team[2:9], (True, 2, "Owner Moderated", 0.0, "Not available", "Synthetic hub", "Team site"))
        self.assertEqual(team[9:12], (0.0, "Not available", True))  # zero limit: no percentage
        self.assertEqual(team[12:], ("None", "Anyone", "2026-11-30 08:15"))
        self.assertEqual(quiet[2:9], (True, 0, "None", 10 / 1024, "owner@example.test", "Not available", "CUSTOM#5"))
        self.assertEqual(hub_row[2:9], (False, "Not applicable", "Open", 1.5, "Synthetic Admin", "None",
                                        "Communication site"))
        self.assertEqual(hub_row[9:12], (3.0, 50.0, False))
        self.assertEqual(hub_row[12], "22222222-2222-2222-2222-222222222222")  # label names are not resolved
        self.assertEqual(rows["Synthetic team-ch1"][8], "Teams channel site")
        # The owners claim of the site's own group; another group's claim or the members claim names nobody.
        for claim, shown in ((group + "_o", "Group owners"), (group, "Not available"), (site_id("x") + "_o", "Not available")):
            owner = dict(plain[0], Owner="c:0o.c|federateddirectoryclaimprovider|" + claim)
            self.assertEqual(_site_inventory([owner], complete=True)[0][6], shown)
        # Primary admin: a user claim is shown as its account; a blank owner of a group-connected site means its group's
        # owners. A site without a group, an owner that was not returned, or another claim stays Not available.
        blank = dict(plain[0], Owner="", OwnerName=None, OwnerEmail="", OwnerLoginName="")
        claim = "c:0o.c|federateddirectoryclaimprovider|"
        for change, shown in (
                ({}, "Group owners"),
                ({"Owner": None, "OwnerLoginName": None}, "Group owners"),
                ({"OwnerLoginName": claim + group + "_o"}, "Group owners"),
                ({"Owner": group + "_o"}, "Group owners"),
                ({"Owner": "i:0#.f|membership|admin@example.test"}, "admin@example.test"),
                ({"OwnerLoginName": "i:0#.f|membership|admin@example.test"}, "admin@example.test"),
                ({"OwnerName": "Synthetic Admin"}, "Synthetic Admin"),
                ({"OwnerLoginName": claim + group}, "Not available"),
                ({"OwnerLoginName": claim + site_id("x") + "_o"}, "Not available"),
                ({"Owner": site_id("x") + "_o"}, "Not available"),
                ({"Owner": "c:0t.c|tenant|" + site_id("x")}, "Not available"),
                ({"GroupId": EMPTY_ID}, "Not available"),
                ({"GroupId": None}, "Not available")):
            with self.subTest(change=change):
                self.assertEqual(_site_inventory([dict(blank, **change)], complete=True)[0][6], shown)
        for name in ("Owner", "OwnerName", "OwnerEmail"):
            unread = {key: value for key, value in blank.items() if key != name}
            self.assertEqual(_site_inventory([unread], complete=True)[0][6], "Not available")
        # The last content modification: UTC only when the source says so; an unset date is not a date of the site.
        for value, shown in (("2026-11-30T08:15:00Z", "2026-11-30 08:15 UTC"), ("0001-01-01T00:00:00", "Not available"),
                             (None, "Not available")):
            self.assertEqual(_site_inventory([dict(plain[0], LastContentModifiedDate=value)], complete=True)[0][14], shown)
        # An incomplete listing, or a channel site without its group, never yields a channel-site count.
        incomplete = {row[0]: row for row in _site_inventory(plain, complete=False)}
        self.assertEqual((incomplete["Synthetic team"][3], incomplete["Synthetic hub"][3]), ("Not available", "Not applicable"))
        orphan = plain[:1] + [dict(plain[1], RelatedGroupId=EMPTY_ID)]
        self.assertEqual(_site_inventory(orphan, complete=True)[0][3], "Not available")
        # Not returned (limited listing): Not available, not False or zero.
        bare = _site_inventory([{"Url": "https://synthetic.sharepoint.com/sites/b", "Title": "B", "StorageQuota": -1}],
                               complete=True)[0]
        self.assertEqual([bare[i] for i in (2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14)], ["Not available"] * 13)

    def test_active_sites_introduction_matches_where_the_lists_are(self):
        import uuid
        from sharepoint_config import validate_live_sharepoint_collection
        one, many = [live_site("one")], [live_site(str(number)) for number in range(80)]
        for records, detailed, shown in (
                (many, True, "The active SharePoint sites are listed in the embedded workbooks."),
                (one, True, "The active SharePoint sites are listed in the embedded workbook and in the table after it."),
                (one, False, "The active SharePoint sites are listed in the embedded workbook."),
                ([], True, "The following tables list the active SharePoint sites.")):
            with self.subTest(records=len(records), detailed=detailed):
                listing = dict(live_responses()["Get-PnPTenantSite"], records=records, detailed=detailed,
                               status="captured" if records else "empty")
                snapshot = validate_live_sharepoint_collection(
                    ("sharepoint:active-sites",), live_payload({"Get-PnPTenantSite": listing}),
                    tenant_id=uuid.UUID(LIVE_TENANT))
                section = build_sharepoint_section(snapshot.sources, verified_snapshot=snapshot)
                self.assertEqual(section.categories[0].introduction, shown)

    def test_combined_document_numbers_access_subsections_in_contents(self):
        """SharePoint after Purview (contents depth 4): the access subsections keep their numbers, and workbook
        titles and table captions stay out of the contents."""
        import json
        import uuid
        from purview_config import CATEGORIES, build_purview_section, validate_purview_collection
        from sharepoint_config import validate_live_sharepoint_collection
        key = "purview:sensitivity-labels"
        body = {"provenance": "live", "results": [{
            "categoryId": key, "command": CATEGORIES[key][1], "capturedAt": "2026-12-02T01:00:00Z", "status": "captured",
            "invalidRecords": 0, "records": [{"Name": f"Synthetic label {index}"} for index in range(40)]}]}
        purview = build_purview_section(validate_purview_collection(
            (key,), json.dumps(body).encode(), verified_tenant_id=uuid.UUID(LIVE_TENANT),
            verified_operator_id=uuid.UUID(LIVE_OPERATOR)))
        snapshot = validate_live_sharepoint_collection(SharePointLiveTests.ALL, live_payload(),
                                                       tenant_id=uuid.UUID(LIVE_TENANT))
        sharepoint = build_sharepoint_section(snapshot.sources, verified_snapshot=snapshot)
        with _offline_patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime")):
            output = build_m365_report("Synthetic Review", "Synthetic Client", LIVE_TENANT, [purview, sharepoint],
                                       author="Synthetic Operator")
        document = Document(BytesIO(output))
        entries = toc_entries(document)
        self.assertEqual(entries, [entry for entry in numbered_headings(document) if entry[0] <= 4])
        number = next(text.split()[0] for level, text in entries if text.endswith(" SharePoint & OneDrive"))
        self.assertNotEqual(number, "3")  # SharePoint follows Purview here
        self.assertEqual([entry for entry in entries if entry[1].startswith(number + ".")], [
            (2, f"{number}.1 Active Sites"), (2, f"{number}.2 Deleted Sites"), (2, f"{number}.3 Sharing Policies"),
            (2, f"{number}.4 Access Control Settings"), (3, f"{number}.4.1 Unmanaged Device"),
            (3, f"{number}.4.2 Idle Session Timeout"), (3, f"{number}.4.3 Network Location"),
            (3, f"{number}.4.4 Apps That Don't Use Modern Authentication"),
            (3, f"{number}.4.5 OneDrive Access Restriction")])
        captions = {p.text for p in document.paragraphs if p.style.name == "Caption"}
        titles = {text for _, text in entries}
        self.assertFalse(captions & titles)
        self.assertFalse({text for text in titles if "Inventory" in text or text.startswith("Table ")})
        self.assertIn("Microsoft Purview", " ".join(titles))
        # Change Record: the verified operator name and the initial version.
        self.assertEqual([c.text for c in document.tables[0].rows[1].cells][1:],
                         ["Synthetic Operator", "1.0", "Initial generation of this file"])


class SharePointLiveTests(unittest.TestCase):
    """Server-verified live collection (2026-12-16): validation and client-facing rendering, in memory only."""

    ALL = ("sharepoint:active-sites", "sharepoint:deleted-sites", "sharepoint:sharing", "sharepoint:access-control")

    def test_live_document_is_client_facing_without_appendix(self):
        import json
        from entra_api import prepare_sharepoint_export
        snapshot = json.dumps({"tenant": LIVE_TENANT, "captured": STAMP.isoformat(), "rows": []})
        args, sharepoint = prepare_sharepoint_export("Synthetic SharePoint", "Synthetic Client", json.dumps(self.ALL),
                                                     snapshot, None, json.dumps(live_payload()))
        self.assertEqual([row.command for row in sharepoint.sources], ["Get-PnPTenantSite", "Get-PnPTenantDeletedSite",
            "Get-PnPTenant", "Get-PnPTenantSite", "Get-PnPTenant", "Get-PnPBrowserIdleSignout"])
        output = build_m365_report(*args[:3], [build_sharepoint_section(sharepoint.sources,
                                                                        verified_snapshot=sharepoint)])
        document = Document(BytesIO(output))
        body = body_text(document)
        everything = "\n".join([p.text for p in document.paragraphs] + [body])
        for heading in ("Active Sites", "Deleted Sites", "Sharing Policies", "Access Control Settings",
                        "Unmanaged Device", "Idle Session Timeout", "Network Location",
                        "Apps That Don't Use Modern Authentication", "OneDrive Access Restriction"):
            self.assertIn(heading, body)
        self.assertIn("Below are the SharePoint and OneDrive configurations for Synthetic Client.", body)
        # Client-facing body: SharePoint admin center terms only; no PowerShell enum or property names, collection
        # terms, permissions, fixture wording or Appendix A references.
        for term in ("Appendix A", "Get-PnP", "PnP", "AllSites", "Synthetic SharePoint/OneDrive fixture",
                     "Use short links",
                     "Not returned", "Empty string", "source units", "source value", "Null", "-Detailed",
                     "Not collected", "On-Behalf-Of", "token", "(True)", "(False)", "ExternalUser", "AllowFullAccess",
                     "Disabled", "Direct", "Internal", "Not set", "Download the DOCX", "Warn after", "Sign out after",
                     "configured duration", "Tenant sharing settings", "Lock State", "Unlock"):
            self.assertNotIn(term, body)
        for expected in ("Only people in your organization", "Allow full access from desktop apps, mobile apps, and the web",
                         "New and existing guests", "Allow access", "Sign out inactive users automatically",
                         "Allow access only from specific IP address ranges", "2026-12-04 01:00 UTC", "2026-12-03 10:00",
                         "Restrict OneDrive access to only users in specified security groups"):
            self.assertIn(expected, body)
        # An embedded workbook has no opening instruction and leaves no empty paragraph; each site list is counted once.
        paragraphs = [p.text for p in document.paragraphs]
        self.assertFalse([text for text in paragraphs if re.search(r"double-click|right-click|worksheet object", text, re.I)])
        label = next(i for i, text in enumerate(paragraphs) if text.strip() == "Report_Active_site_inventory_1.xlsx")
        self.assertTrue(paragraphs[label + 1].strip())
        self.assertEqual(sum("records are available" in text for text in paragraphs), 1)
        deleted = [t for t in document.tables if t.rows[0].cells[-1].text == "Deleted At"]
        self.assertEqual([c.text for c in deleted[0].rows[0].cells], ["Site URL", "Deleted At"])
        configuration = [t for t in document.tables if t.rows[0].cells[-1].text == "Sensitivity"]
        self.assertEqual([c.text for c in configuration[0].rows[0].cells],
                         ["Site name", "URL", "External sharing", "Unmanaged devices", "Sensitivity"])
        self.assertEqual([c.text for c in configuration[0].rows[1].cells][2:],
                         ["Only people in your organization", "Allow full access from desktop apps, mobile apps, and the web",
                          "None"])
        settings = {tuple(c.text for c in row.cells) for t in document.tables
                    if [c.text for c in t.rows[0].cells] == ["Description", "Configuration Status"] for row in t.rows[1:]}
        for row in (("SharePoint", "New and existing guests"), ("OneDrive", "Only people in your organization"),
                    ("Limit external sharing by domain", "Off"),
                    ("Allow only users in specific security groups to share externally", "Off"),
                    ("Allow guests to share items they don't own", "Off"),
                    ("Guest access to a site or OneDrive will expire automatically", "Off"),
                    ("People who use a verification code must reauthenticate", "On"),
                    ("Reauthenticate after (days)", "30"),
                    ("Default sharing link type", "Only people in your organization"), ("Default permission", "View"),
                    ("Show owners the names of people who viewed their files in OneDrive", "On"),
                    ("Let site owners choose to display the names of people who viewed files or pages in SharePoint", "Off"),
                    ("Access from unmanaged devices", "Allow full access from desktop apps, mobile apps, and the web"),
                    ("Sign out inactive users automatically", "Off"),
                    ("Allow access only from specific IP address ranges", "Off"),
                    ("Access from apps that don't use modern authentication", "Allow access"),
                    ("Restrict OneDrive access to only users in specified security groups", "Not available")):
            self.assertIn(row, settings)
        # Conditional rows appear only when their setting is on.
        self.assertFalse({"Guest access expires after (days)", "Allowed IP address ranges", "Allowed domains"}
                         & {label for label, _ in settings})
        # Dynamic numbering: the access subsections are numbered under their category, and the contents match the body
        # headings down to the contents depth (3 without Purview). Appendix A was removed on 2026-12-16.
        self.assertEqual(toc_entries(document), [entry for entry in numbered_headings(document) if entry[0] <= 3])
        self.assertEqual(toc_entries(document), [
            (1, "1 Executive Summary"), (1, "2 Document Objective"), (1, "3 SharePoint & OneDrive"),
            (2, "3.1 Active Sites"), (2, "3.2 Deleted Sites"), (2, "3.3 Sharing Policies"),
            (2, "3.4 Access Control Settings"), (3, "3.4.1 Unmanaged Device"), (3, "3.4.2 Idle Session Timeout"),
            (3, "3.4.3 Network Location"), (3, "3.4.4 Apps That Don't Use Modern Authentication"),
            (3, "3.4.5 OneDrive Access Restriction")])
        self.assertIn("Detailed Active site Inventory", paragraphs)
        # The inventory: reference column order, typed cells, Not available never replaced by another value.
        sheet = embedded_sheet(output, "Report_Active_site_inventory_1.xlsx")
        self.assertEqual(sheet["header"], INVENTORY_HEADERS)
        self.assertEqual(len(sheet["rows"]), 2)
        na = ("text", "Not available", None)
        self.assertEqual(sheet["rows"][0], [
            ("text", "Synthetic one", None), ("text", "https://synthetic.sharepoint.com/sites/one", None),
            ("bool", False, None), ("text", "Not applicable", None), ("text", "Open", None),
            ("number", 10 / 1024, "0.00"), na, ("text", "None", None),
            ("text", "Team site (no Microsoft 365 group)", None), ("number", 1.0, "0.00"),
            ("number", 10 / 1024 * 100, "0.00"), ("bool", False, None), ("text", "None", None),
            ("text", "Only people in your organization", None), ("text", "2026-11-30 08:15", None)])
        self.assertTrue(sheet["frozen"])
        self.assertTrue(sheet["filter"])
        self.assertEqual([int(width) for width in sheet["widths"]],
                         [32, 52, 9, 15, 12, 19, 30, 24, 32, 20, 18, 21, 18, 32, 24])
        self.assertFalse([name for name in sheet["names"] if "vba" in name.lower()])
        self.assertNotIn("macroEnabled", sheet["types"])
        # Change Record: the initial version; no verified author was supplied here.
        self.assertEqual([c.text for c in document.tables[0].rows[1].cells][1:],
                         ["Not recorded", "1.0", "Initial generation of this file"])
        # Appendix A was removed on 2026-12-16 (owner decision): permissions, commands and collection limitations stay
        # internal and appear nowhere in the document, including the table of contents.
        for internal in ("Appendix", "Collection source for SharePoint & OneDrive", "AllSites.FullControl",
                         "read-only", "command allowlist", "Get-PnPTenantSite -Detailed", "CoreSharingCapability",
                         "are not returned by these commands", "group identifiers are not collected",
                         "left out of the table", "without unit conversion", "Not set means"):
            self.assertNotIn(internal, everything)
        captions = [p.text for p in document.paragraphs if p.style.name == "Caption"]
        self.assertEqual([int(c.split(".")[0].removeprefix("Table ")) for c in captions],
                         list(range(1, len(captions) + 1)))

    def test_partial_failed_and_limited_sources_are_never_shown_as_complete(self):
        import uuid
        from sharepoint_config import validate_live_sharepoint_collection
        sites = [live_site("one"), live_site("two", SharingCapability={"type": ENUM + "SharingCapabilities",
                                                                       "value": "ExternalUserAndGuestSharing"})]
        responses = live_responses(**{
            "Get-PnPTenantSite": {"status": "captured", "records": sites, "truncated": True, "unexpected": [],
                                  "detailed": False},
            "Get-PnPTenant": {"status": "permission_denied", "records": [], "truncated": False, "unexpected": []},
            "Get-PnPBrowserIdleSignout": {"status": "captured", "truncated": False, "unexpected": ["WarnAfter"],
                                          "records": [{"Enabled": True}]},
        })
        snapshot = validate_live_sharepoint_collection(self.ALL, live_payload(responses),
                                                       tenant_id=uuid.UUID(LIVE_TENANT))
        site_rows = [row for row in snapshot.sources if row.command == "Get-PnPTenantSite"]
        self.assertEqual({row.status for row in site_rows}, {"partial"})
        self.assertNotIn("SharingCapability", site_rows[0].records[1])  # limited listing: possible defaults dropped
        output = build_m365_report("Synthetic Review", "Synthetic Client", LIVE_TENANT,
                                   [build_sharepoint_section(snapshot.sources, verified_snapshot=snapshot)])
        document = Document(BytesIO(output))
        body = body_text(document)
        everything = "\n".join([p.text for p in document.paragraphs] + [body])
        self.assertEqual(body.count("This list may be incomplete."), 1)
        self.assertIn("Per-site sharing, unmanaged-device access and sensitivity label settings are not included", body)
        self.assertIn("Site-level sharing settings are not included in this report.", body)
        self.assertNotIn("External users and anonymous guest links allowed", body)
        self.assertNotIn("Tenant sharing settings", "\n".join(p.text for p in document.paragraphs))
        # The denied tenant source: Sharing (1), and Unmanaged Device, Network Location, Apps and OneDrive Access
        # Restriction (4); never tables of Not available rows.
        self.assertEqual(body.count("Configuration details are not available in this report."), 5)
        self.assertNotIn("Unmanaged Device settings", "\n".join(p.text for p in document.paragraphs))
        self.assertIn("Sign out inactive users automatically\nOn", body)
        # A limited, cut-off listing: the detail-only columns are Not available, never a default; storage still shown.
        inventory = embedded_sheet(output, "Report_Active_site_inventory_1.xlsx")
        self.assertEqual(inventory["header"], INVENTORY_HEADERS)
        for row in inventory["rows"]:
            self.assertEqual([row[i][1] for i in (2, 3, 4, 7, 11, 12, 13)], ["Not available"] * 7)
            self.assertEqual(row[5], ("number", 10 / 1024, "0.00"))
        # Appendix A was removed on 2026-12-16 (owner decision): the incomplete and unavailable results stay visible in
        # the body only (asserted above); the internal collection statuses are not printed.
        for internal in ("Appendix", "Collection status", "only the first 2,000 are included", "-Detailed",
                         "Returned in an unexpected form"):
            self.assertNotIn(internal, everything)

    def test_live_collection_fails_closed(self):
        import uuid
        from sharepoint_config import SharePointSnapshot, validate_live_sharepoint_collection
        tenant = uuid.UUID(LIVE_TENANT)
        site = live_responses()["Get-PnPTenantSite"]
        bad = {
            "missing marker": {k: v for k, v in live_payload().items() if k != "authentication"},
            "other marker": live_payload(authentication="interactive"),
            "extra key": live_payload(token="x"),
            "tenant mismatch": live_payload(verifiedTenantId="00000000-0000-0000-0000-000000000009"),
            "zero operator": live_payload(verifiedOperatorId="00000000-0000-0000-0000-000000000000"),
            "unzoned capture": live_payload(capturedAt="2026-12-04T00:00:00"),
            "extra command": live_payload(live_responses(**{"Get-PnPWeb": dict(site)})),
            "missing command": live_payload({k: v for k, v in live_responses().items() if k != "Get-PnPTenant"}),
            "worker partial": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, status="partial")})),
            "worker partial without records": live_payload(live_responses(**{"Get-PnPTenantSite": dict(
                site, status="partial", records=[])})),
            "truncated empty": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, status="empty",
                                                                                         records=[], truncated=True)})),
            "truncated tenant": live_payload(live_responses(**{"Get-PnPTenant": dict(
                live_responses()["Get-PnPTenant"], truncated=True)})),
            "missing detailed": live_payload(live_responses(**{"Get-PnPTenantSite": {
                k: v for k, v in site.items() if k != "detailed"}})),
            "extra response key": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, more=True)})),
            "captured without records": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, records=[])})),
            "denied with records": live_payload(live_responses(**{"Get-PnPTenantSite": dict(
                site, status="permission_denied")})),
            "unknown unexpected field": live_payload(live_responses(**{"Get-PnPTenantSite": dict(
                site, unexpected=["LockState"])})),
            "non-canonical guid": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, records=[live_site(
                "x", GroupId="{33333333-3333-3333-3333-333333333333}")])})),
            "guid as number": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, records=[live_site(
                "x", HubSiteId=7)])})),
            "negative group count": live_payload(live_responses(**{"Get-PnPTenant": dict(
                live_responses()["Get-PnPTenant"], records=[{"AllowSelectSGsInODBListInTenant": -1}])})),
            "group list instead of count": live_payload(live_responses(**{"Get-PnPTenant": dict(
                live_responses()["Get-PnPTenant"], records=[{"WhoCanShareAnonymousAllowList": [EMPTY_ID]}])})),
            "link scope in the wrong namespace": live_payload(live_responses(**{"Get-PnPTenant": dict(
                live_responses()["Get-PnPTenant"], records=[{"CoreDefaultShareLinkScope": {
                    "type": ENUM + "SharingScope", "value": "Anyone"}}])})),
            "count as Boolean": live_payload(live_responses(**{"Get-PnPTenant": dict(
                live_responses()["Get-PnPTenant"], records=[{"WhoCanShareAuthenticatedGuestAllowList": True}])})),
            "reported and unexpected": live_payload(live_responses(**{"Get-PnPTenantSite": dict(
                site, unexpected=["Title"])})),
            "too many sites": live_payload(live_responses(**{"Get-PnPTenantSite": dict(
                site, records=[live_site(str(i)) for i in range(2001)])})),
            "wrong enum namespace": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, records=[live_site(
                "x", SharingCapability={"type": "Other.SharingCapabilities", "value": "Disabled"})])})),
            "integer enum": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, records=[live_site(
                "x", SharingCapability={"type": ENUM + "SharingCapabilities", "value": "2"})])})),
            "non-SharePoint URL": live_payload(live_responses(**{"Get-PnPTenantSite": dict(site, records=[live_site(
                "x", Url="https://example.test/sites/x")])})),
            "two tenant records": live_payload(live_responses(**{"Get-PnPTenant": dict(
                live_responses()["Get-PnPTenant"], records=[{}, {}])})),
        }
        for name, payload in bad.items():
            with self.subTest(name=name), self.assertRaises(SharePointValidationError):
                validate_live_sharepoint_collection(self.ALL, payload, tenant_id=tenant)
        for selected in ((), ("sharepoint:unknown",), ("sharepoint:sharing", "sharepoint:sharing"), ("teams:guest-access",)):
            with self.subTest(selected=selected), self.assertRaises(SharePointValidationError):
                validate_live_sharepoint_collection(selected, live_payload(), tenant_id=tenant)
        snapshot = validate_live_sharepoint_collection(self.ALL, live_payload(), tenant_id=tenant)
        with self.assertRaises(SharePointValidationError):
            build_sharepoint_section(snapshot.sources[:1], verified_snapshot=snapshot)
        with self.assertRaises(SharePointValidationError):
            build_sharepoint_section(snapshot.sources, verified_snapshot=SharePointSnapshot(
                snapshot.verified_tenant_id, snapshot.verified_operator_id, snapshot.sources[:1]))
        # Only the selected categories' commands: Deleted Sites alone needs exactly Get-PnPTenantDeletedSite.
        only = validate_live_sharepoint_collection(("sharepoint:deleted-sites",), live_payload(
            {"Get-PnPTenantDeletedSite": live_responses()["Get-PnPTenantDeletedSite"]}), tenant_id=tenant)
        self.assertEqual([row.command for row in only.sources], ["Get-PnPTenantDeletedSite"])

    def test_export_is_sharepoint_only_bounded_and_overview_labels_are_approved(self):
        import json
        from fastapi import HTTPException
        from entra_api import overview_labels, prepare_sharepoint_export
        snapshot = json.dumps({"tenant": LIVE_TENANT, "captured": STAMP.isoformat(), "rows": []})
        payload = json.dumps(live_payload())
        for selected in (["sharepoint:active-sites", "overview"], ["sharepoint:active-sites", "teams:guest-access"],
                         ["sharepoint:active-sites", "intune:device-compliance"], []):
            with self.subTest(selected=selected), self.assertRaises(HTTPException) as caught:
                prepare_sharepoint_export("Synthetic", "Synthetic Client", json.dumps(selected), snapshot, None, payload)
            self.assertEqual(caught.exception.status_code, 400)
        with self.assertRaises(HTTPException) as caught:  # captured time must equal the snapshot's
            prepare_sharepoint_export("Synthetic", "Synthetic Client", json.dumps(list(self.ALL)), json.dumps(
                {"tenant": LIVE_TENANT, "captured": "2026-12-05T00:00:00+00:00", "rows": []}), None, payload)
        self.assertEqual(caught.exception.status_code, 400)
        many = live_responses(**{
            "Get-PnPTenantSite": {"status": "captured", "records": [live_site(f"s{i}") for i in range(1500)],
                                  "truncated": False, "unexpected": [], "detailed": True},
            "Get-PnPTenantDeletedSite": {"status": "captured", "truncated": False, "unexpected": [], "records": [
                {"Url": f"https://synthetic.sharepoint.com/sites/d{i}"} for i in range(501)]}})
        with self.assertRaises(HTTPException) as caught:
            prepare_sharepoint_export("Synthetic", "Synthetic Client", json.dumps(list(self.ALL)), snapshot, None,
                                      json.dumps(live_payload(many)))
        self.assertEqual(caught.exception.status_code, 413)
        labels = overview_labels(("Active Sites", "Deleted Sites", "Sharing Policies", "Access Control Settings"))
        self.assertIn("SharePoint & OneDrive", labels)
        self.assertNotIn("Microsoft Teams", labels)


if __name__ == "__main__":
    unittest.main()
