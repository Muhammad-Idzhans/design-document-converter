"""Offline-only Intune Graph fixtures and report adapter. No network or authentication code."""

import re
import json
from dataclasses import dataclass
from datetime import datetime, timezone
from urllib.parse import parse_qsl, urlsplit
from uuid import UUID

from m365_final_config_agents import CollectionSource, ReportCategory, ReportParagraph, ReportTable, ServiceSection


MAX_RECORDS = 2000
MAX_PAGES = 20
MAX_RESPONSE_BYTES = 7 * 1024 * 1024
MAX_OMA_SETTINGS = 1000  # Documented maximum of windows10CustomConfiguration.omaSettings.
MAX_RULES = 5
MAX_APPS = 500
SAFE_VALUE_LENGTH = 1024
BASE = "https://graph.microsoft.com/v1.0"
CATEGORIES = {
    "intune:device-configuration": "Device Configuration Policy",
    "intune:device-compliance": "Device Compliance Policy",
    "intune:app-protection": "App Protection Policies",
}
CONFIGURATION_ROOT = "/deviceManagement/deviceConfigurations"
COMPLIANCE_ROOT = "/deviceManagement/deviceCompliancePolicies"
ANDROID_ROOT = "/deviceAppManagement/androidManagedAppProtections"
IOS_ROOT = "/deviceAppManagement/iosManagedAppProtections"
SOURCES = {
    "intune:device-configuration": (CONFIGURATION_ROOT,),
    "intune:device-compliance": (COMPLIANCE_ROOT,),
    "intune:app-protection": (ANDROID_ROOT, IOS_ROOT),
}
SOURCE_SCOPE = {
    "intune:device-configuration": "DeviceManagementConfiguration.Read.All",
    "intune:device-compliance": "DeviceManagementConfiguration.Read.All",
    "intune:app-protection": "DeviceManagementApps.Read.All",
}
TYPES = {
    "#microsoft.graph.androidGeneralDeviceConfiguration": ("intune:device-configuration", "Android General Configuration Profile"),
    "#microsoft.graph.iosGeneralDeviceConfiguration": ("intune:device-configuration", "iOS General Configuration Profile"),
    "#microsoft.graph.windows10CustomConfiguration": ("intune:device-configuration", "Windows Custom Configuration Profile"),
    "#microsoft.graph.windows10GeneralConfiguration": ("intune:device-configuration", "Windows General Configuration Profile"),
    "#microsoft.graph.macOSCustomConfiguration": ("intune:device-configuration", "macOS Custom Configuration Profile"),
    "#microsoft.graph.androidCompliancePolicy": ("intune:device-compliance", "Android Compliance Policy"),
    "#microsoft.graph.iosCompliancePolicy": ("intune:device-compliance", "iOS Compliance Policy"),
    "#microsoft.graph.windows10CompliancePolicy": ("intune:device-compliance", "Windows Compliance Policy"),
    "#microsoft.graph.androidManagedAppProtection": ("intune:app-protection", "Android App Protection Policy"),
    "#microsoft.graph.iosManagedAppProtection": ("intune:app-protection", "iOS App Protection Policy"),
}
# Documented Graph v1.0 targetedManagedAppProtection properties. Duration values are ISO 8601 strings.
MAM_COMMON = {
    "periodOfflineBeforeAccessCheck": str, "periodOnlineBeforeAccessCheck": str,
    "allowedInboundDataTransferSources": str, "allowedOutboundDataTransferDestinations": str,
    "organizationalCredentialsRequired": bool, "allowedOutboundClipboardSharingLevel": str,
    "dataBackupBlocked": bool, "deviceComplianceRequired": bool, "managedBrowserToOpenLinksRequired": bool,
    "saveAsBlocked": bool, "periodOfflineBeforeWipeIsEnforced": str, "pinRequired": bool,
    "maximumPinRetries": int, "simplePinBlocked": bool, "minimumPinLength": int, "pinCharacterSet": str,
    "periodBeforePinReset": str, "allowedDataStorageLocations": list, "contactSyncBlocked": bool,
    "printBlocked": bool, "fingerprintBlocked": bool, "disableAppPinIfDevicePinIsSet": bool,
    "minimumRequiredOsVersion": str, "minimumWarningOsVersion": str, "minimumRequiredAppVersion": str,
    "minimumWarningAppVersion": str, "managedBrowser": str, "isAssigned": bool, "deployedAppCount": int,
}
COMMON = {"displayName": str, "description": str, "createdDateTime": str,
          "lastModifiedDateTime": str, "version": (str, int)}
# Documented Graph v1.0 windows10GeneralConfiguration properties (Microsoft Learn, checked 2026-12-13). Object-typed
# properties (networkProxyServer, defenderDetectedMalwareActions, edgeSearchEngine) and the Binary start-menu layout
# payloads are deliberately excluded. Settings documented only in beta, such as the preferred Microsoft Entra tenant
# domain for sign-in, are not part of v1.0 and are not collected. Keep this list identical to collector.ts.
WINDOWS_GENERAL_BOOLEAN = (
    "networkProxyApplySettingsDeviceWide", "networkProxyDisableAutoDetect", "bluetoothBlockAdvertising",
    "bluetoothBlockDiscoverableMode", "bluetoothBlockPrePairing", "edgeBlockAutofill", "edgeBlocked",
    "edgeBlockDeveloperTools", "edgeBlockSendingDoNotTrackHeader", "edgeBlockExtensions",
    "edgeBlockInPrivateBrowsing", "edgeBlockJavaScript", "edgeBlockPasswordManager", "edgeBlockAddressBarDropdown",
    "edgeBlockCompatibilityList", "edgeClearBrowsingDataOnExit", "edgeAllowStartPagesModification",
    "edgeDisableFirstRunPage", "edgeBlockLiveTileDataCollection", "edgeSyncFavoritesWithInternetExplorer",
    "cellularBlockDataWhenRoaming", "cellularBlockVpn", "cellularBlockVpnWhenRoaming",
    "defenderRequireRealTimeMonitoring", "defenderRequireBehaviorMonitoring", "defenderRequireNetworkInspectionSystem",
    "defenderScanDownloads", "defenderScanScriptsLoadedInInternetExplorer", "defenderBlockEndUserAccess",
    "defenderScanArchiveFiles", "defenderScanIncomingMail", "defenderScanRemovableDrivesDuringFullScan",
    "defenderScanMappedNetworkDrivesDuringFullScan", "defenderScanNetworkFiles", "defenderRequireCloudProtection",
    "lockScreenAllowTimeoutConfiguration", "lockScreenBlockActionCenterNotifications", "lockScreenBlockCortana",
    "lockScreenBlockToastNotifications", "passwordBlockSimple", "passwordRequired",
    "passwordRequireWhenResumeFromIdleState", "privacyAutoAcceptPairingAndConsentPrompts",
    "privacyBlockInputPersonalization", "searchBlockDiacritics", "searchDisableAutoLanguageDetection",
    "searchDisableIndexingEncryptedItems", "searchEnableRemoteQueries", "searchDisableIndexerBackoff",
    "searchDisableIndexingRemovableDrive", "searchEnableAutomaticIndexSizeManangement", "settingsBlockSettingsApp",
    "settingsBlockSystemPage", "settingsBlockDevicesPage", "settingsBlockNetworkInternetPage",
    "settingsBlockPersonalizationPage", "settingsBlockAccountsPage", "settingsBlockTimeLanguagePage",
    "settingsBlockEaseOfAccessPage", "settingsBlockPrivacyPage", "settingsBlockUpdateSecurityPage",
    "settingsBlockAppsPage", "settingsBlockGamingPage", "smartScreenEnableAppInstallControl",
    "startBlockUnpinningAppsFromTaskbar", "startMenuHideChangeAccountSettings", "startMenuHideFrequentlyUsedApps",
    "startMenuHideHibernate", "startMenuHideLock", "startMenuHidePowerButton", "startMenuHideRecentJumpLists",
    "startMenuHideRecentlyAddedApps", "startMenuHideRestartOptions", "startMenuHideShutDown", "startMenuHideSignOut",
    "startMenuHideSleep", "startMenuHideSwitchAccount", "startMenuHideUserTile", "oneDriveDisableFileSync",
    "windowsSpotlightBlockConsumerSpecificFeatures", "windowsSpotlightBlocked", "windowsSpotlightBlockOnActionCenter",
    "windowsSpotlightBlockTailoredExperiences", "windowsSpotlightBlockThirdPartyNotifications",
    "windowsSpotlightBlockWelcomeExperience", "windowsSpotlightBlockWindowsTips",
    "accountsBlockAddingNonMicrosoftAccountEmail", "antiTheftModeBlocked", "bluetoothBlocked", "cameraBlocked",
    "connectedDevicesServiceBlocked", "certificatesBlockManualRootCertificateInstallation", "copyPasteBlocked",
    "cortanaBlocked", "deviceManagementBlockFactoryResetOnMobile", "deviceManagementBlockManualUnenroll",
    "edgeBlockPopups", "edgeBlockSearchSuggestions", "edgeBlockSendingIntranetTrafficToInternetExplorer",
    "edgeSendIntranetTrafficToInternetExplorer", "edgeRequireSmartScreen", "edgeBlockAccessToAboutFlags",
    "smartScreenBlockPromptOverride", "smartScreenBlockPromptOverrideForFiles", "webRtcBlockLocalhostIpAddress",
    "internetSharingBlocked", "settingsBlockAddProvisioningPackage", "settingsBlockRemoveProvisioningPackage",
    "settingsBlockChangeSystemTime", "settingsBlockEditDeviceName", "settingsBlockChangeRegion",
    "settingsBlockChangeLanguage", "settingsBlockChangePowerSleep", "locationServicesBlocked",
    "microsoftAccountBlocked", "microsoftAccountBlockSettingsSync", "nfcBlocked", "resetProtectionModeBlocked",
    "screenCaptureBlocked", "storageBlockRemovableStorage", "storageRequireMobileDeviceEncryption", "usbBlocked",
    "voiceRecordingBlocked", "wiFiBlockAutomaticConnectHotspots", "wiFiBlocked", "wiFiBlockManualConfiguration",
    "wirelessDisplayBlockProjectionToThisDevice", "wirelessDisplayBlockUserInputFromReceiver",
    "wirelessDisplayRequirePinForPairing", "windowsStoreBlocked", "windowsStoreBlockAutoUpdate",
    "sharedUserAppDataAllowed", "appsBlockWindowsStoreOriginatedApps", "windowsStoreEnablePrivateStoreOnly",
    "storageRestrictAppDataToSystemVolume", "storageRestrictAppInstallToSystemVolume", "gameDvrBlocked",
    "experienceBlockDeviceDiscovery", "experienceBlockErrorDialogWhenNoSIM", "experienceBlockTaskSwitcher",
    "logonBlockFastUserSwitching", "tenantLockdownRequireNetworkDuringOutOfBoxExperience",
)
WINDOWS_GENERAL_INTEGER = (
    "defenderSignatureUpdateIntervalInHours", "defenderDaysBeforeDeletingQuarantinedMalware", "defenderScanMaxCpu",
    "enterpriseCloudPrintDiscoveryMaxLimit", "lockScreenTimeoutInSeconds", "passwordExpirationDays",
    "passwordMinimumLength", "passwordMinutesOfInactivityBeforeScreenTimeout", "passwordMinimumCharacterSetCount",
    "passwordPreviousPasswordBlockCount", "passwordSignInFailureCountBeforeFactoryReset", "wiFiScanInterval",
)
WINDOWS_GENERAL_TEXT = (
    "networkProxyAutomaticConfigurationUrl", "personalizationDesktopImageUrl", "personalizationLockScreenImageUrl",
    "enterpriseCloudPrintDiscoveryEndPoint", "enterpriseCloudPrintOAuthAuthority",
    "enterpriseCloudPrintOAuthClientIdentifier", "enterpriseCloudPrintResourceIdentifier",
    "enterpriseCloudPrintMopriaDiscoveryResourceIdentifier", "edgeEnterpriseModeSiteListLocation", "edgeFirstRunUrl",
    "defenderScheduledQuickScanTime", "defenderScheduledScanTime",
)
WINDOWS_GENERAL_TEXT_LIST = (
    "bluetoothAllowedServices", "defenderFileExtensionsToExclude", "defenderFilesAndFoldersToExclude",
    "defenderProcessesToExclude", "edgeHomepageUrls",
)
WINDOWS_GENERAL_ENUM = (
    "edgeCookiePolicy", "defenderMonitorFileActivity", "defenderCloudBlockLevel", "defenderPromptForSampleSubmission",
    "defenderScanType", "defenderSystemScanSchedule", "passwordRequiredType", "privacyAdvertisingId",
    "appsAllowTrustedAppsSideloading", "developerUnlockSetting", "diagnosticsDataSubmissionMode",
    "windowsSpotlightConfigureOnLockScreen", "startMenuAppListVisibility", "startMenuMode",
    "startMenuPinnedFolderDocuments", "startMenuPinnedFolderDownloads", "startMenuPinnedFolderFileExplorer",
    "startMenuPinnedFolderHomeGroup", "startMenuPinnedFolderMusic", "startMenuPinnedFolderNetwork",
    "startMenuPinnedFolderPersonalFolder", "startMenuPinnedFolderPictures", "startMenuPinnedFolderSettings",
    "startMenuPinnedFolderVideos", "safeSearchFilter",
)
WINDOWS_GENERAL = ({key: bool for key in WINDOWS_GENERAL_BOOLEAN} | {key: int for key in WINDOWS_GENERAL_INTEGER}
                   | {key: "text" for key in WINDOWS_GENERAL_TEXT} | {key: "textlist" for key in WINDOWS_GENERAL_TEXT_LIST}
                   | {key: str for key in WINDOWS_GENERAL_ENUM})
# Values the v1.0 resource returns for a setting left at its default; an explicit default cannot be distinguished.
DEFAULT_ENUM_VALUES = {"notConfigured", "userDefined", "deviceDefault"}
# Settings shown for every Windows general profile (the settings mapped before the 2026-12-13 expansion).
WINDOWS_GENERAL_CORE = ("passwordRequired", "passwordMinimumLength", "passwordRequiredType", "screenCaptureBlocked",
                        "cameraBlocked")
GENERAL_CHUNK = 12
FIELDS = {
    "#microsoft.graph.androidGeneralDeviceConfiguration": {"passwordRequired": bool, "passwordMinimumLength": int,
                                                          "passwordRequiredType": str, "screenCaptureBlocked": bool,
                                                          "storageRequireDeviceEncryption": bool},
    "#microsoft.graph.iosGeneralDeviceConfiguration": {"airDropBlocked": bool, "cameraBlocked": bool,
                                                      "passcodeRequired": bool, "passcodeBlockSimple": bool,
                                                      "passcodeMinimumLength": int},
    "#microsoft.graph.windows10CustomConfiguration": {"omaSettings": "oma"},
    "#microsoft.graph.windows10GeneralConfiguration": WINDOWS_GENERAL,
    "#microsoft.graph.macOSCustomConfiguration": {"payloadName": "text", "payloadFileName": "text"},
    "#microsoft.graph.androidCompliancePolicy": {"passwordRequired": bool, "passwordMinimumLength": int,
                                                  "securityBlockJailbrokenDevices": bool,
                                                  "storageRequireEncryption": bool, "osMinimumVersion": str},
    "#microsoft.graph.iosCompliancePolicy": {"passcodeRequired": bool, "passcodeMinimumLength": int,
                                              "securityBlockJailbrokenDevices": bool,
                                              "passcodeBlockSimple": bool, "osMinimumVersion": str},
    "#microsoft.graph.windows10CompliancePolicy": {"bitLockerEnabled": bool, "secureBootEnabled": bool,
                                                    "passwordRequired": bool, "passwordMinimumLength": int,
                                                    "osMinimumVersion": str,
                                                    "passwordRequiredType": str,
                                                    "storageRequireEncryption": bool,
                                                    "requireHealthyDeviceReport": bool},
    "#microsoft.graph.androidManagedAppProtection": MAM_COMMON | {
        "screenCaptureBlocked": bool, "disableAppEncryptionIfDeviceEncryptionIsEnabled": bool,
        "encryptAppData": bool, "minimumRequiredPatchVersion": str, "minimumWarningPatchVersion": str,
        "customBrowserPackageId": str, "customBrowserDisplayName": str},
    "#microsoft.graph.iosManagedAppProtection": MAM_COMMON | {
        "appDataEncryptionType": str, "minimumRequiredSdkVersion": str, "faceIdBlocked": bool,
        "customBrowserProtocol": str},
}
FIELD_LABELS = {
    "displayName": "Policy name", "description": "Description", "createdDateTime": "Created (UTC)",
    "lastModifiedDateTime": "Last modified (UTC)", "version": "Version",
    "passwordRequired": "Require device password", "passwordMinimumLength": "Minimum password length",
    "passwordRequiredType": "Required password type", "screenCaptureBlocked": "Block screen capture",
    "storageRequireDeviceEncryption": "Require device encryption", "airDropBlocked": "Block AirDrop",
    "cameraBlocked": "Block camera", "passcodeRequired": "Require passcode",
    "passcodeBlockSimple": "Block simple passcodes", "passcodeMinimumLength": "Minimum passcode length",
    "securityBlockJailbrokenDevices": "Block rooted or jailbroken devices",
    "storageRequireEncryption": "Require storage encryption", "osMinimumVersion": "Minimum OS version",
    "bitLockerEnabled": "Require BitLocker health", "secureBootEnabled": "Require Secure Boot health",
    "requireHealthyDeviceReport": "Require healthy device report", "pinRequired": "Require app PIN",
    "dataBackupBlocked": "Block app data backup", "saveAsBlocked": "Block Save As",
    "minimumPinLength": "Minimum app PIN length", "printBlocked": "Block printing",
    "deviceComplianceRequired": "Require compliant device",
    "periodOfflineBeforeAccessCheck": "Recheck access requirements when offline after",
    "periodOnlineBeforeAccessCheck": "Recheck access requirements when online after",
    "allowedInboundDataTransferSources": "Receive data from other apps",
    "allowedOutboundDataTransferDestinations": "Send organization data to other apps",
    "organizationalCredentialsRequired": "Require work or school account credentials for access",
    "allowedOutboundClipboardSharingLevel": "Restrict cut, copy and paste between apps",
    "managedBrowserToOpenLinksRequired": "Require a managed browser to open web links",
    "periodOfflineBeforeWipeIsEnforced": "Wipe app data when offline for",
    "maximumPinRetries": "Maximum PIN attempts", "simplePinBlocked": "Block simple PIN",
    "pinCharacterSet": "PIN character set", "periodBeforePinReset": "PIN reset period",
    "allowedDataStorageLocations": "Allowed data storage locations", "contactSyncBlocked": "Block contact sync",
    "fingerprintBlocked": "Block fingerprint instead of PIN", "faceIdBlocked": "Block Face ID instead of PIN",
    "disableAppPinIfDevicePinIsSet": "Disable app PIN when device PIN is set",
    "minimumRequiredOsVersion": "Minimum required OS version", "minimumWarningOsVersion": "Minimum OS version (warning)",
    "minimumRequiredAppVersion": "Minimum required app version",
    "minimumWarningAppVersion": "Minimum app version (warning)",
    "minimumRequiredPatchVersion": "Minimum required patch version",
    "minimumWarningPatchVersion": "Minimum patch version (warning)",
    "minimumRequiredSdkVersion": "Minimum required SDK version", "managedBrowser": "Managed browser",
    "isAssigned": "Assigned", "deployedAppCount": "Deployed app count",
    "disableAppEncryptionIfDeviceEncryptionIsEnabled": "Disable app encryption when device encryption is enabled",
    "encryptAppData": "Encrypt app data", "appDataEncryptionType": "App data encryption",
    "customBrowserPackageId": "Custom browser package ID", "customBrowserDisplayName": "Custom browser name",
    "customBrowserProtocol": "Custom browser protocol",
    "payloadName": "Payload name", "payloadFileName": "Payload file name",
    # Windows general labels that read poorly when derived from the property name.
    "edgeBlocked": "Block Microsoft Edge", "windowsStoreBlocked": "Block Microsoft Store",
    "windowsSpotlightBlocked": "Block Windows Spotlight", "bluetoothBlocked": "Block Bluetooth",
    "wiFiBlocked": "Block Wi-Fi", "passwordBlockSimple": "Block simple passwords",
    "searchEnableAutomaticIndexSizeManangement": "Search: Enable automatic index size management",
    "tenantLockdownRequireNetworkDuringOutOfBoxExperience": "Require network connection during out-of-box experience",
}
# Readable labels for documented enum members; unrecognized source text is shown unchanged.
_TRANSFER = {"allApps": "All apps", "managedApps": "Managed apps", "none": "No apps"}
ENUM_LABELS = {
    "allowedInboundDataTransferSources": _TRANSFER, "allowedOutboundDataTransferDestinations": _TRANSFER,
    "allowedOutboundClipboardSharingLevel": {"allApps": "All apps", "managedAppsWithPasteIn": "Managed apps with paste in",
                                             "managedApps": "Managed apps", "blocked": "Blocked"},
    "pinCharacterSet": {"numeric": "Numeric", "alphanumericAndSymbol": "Alphanumeric and symbols"},
    "appDataEncryptionType": {"useDeviceSettings": "Use device settings", "afterDeviceRestart": "After device restart",
                              "whenDeviceLockedExceptOpenFiles": "When device is locked, except open files",
                              "whenDeviceLocked": "When device is locked"},
    "allowedDataStorageLocations": {"oneDriveForBusiness": "OneDrive for Business", "sharePoint": "SharePoint",
                                    "box": "Box", "localStorage": "Local storage"},
    "managedBrowser": {"notConfigured": "Not configured", "microsoftEdge": "Microsoft Edge"},
    "passwordRequiredType": {"deviceDefault": "Device default", "alphabetic": "Alphabetic",
                             "alphanumeric": "Alphanumeric", "alphanumericWithSymbols": "Alphanumeric with symbols",
                             "lowSecurityBiometric": "Low security biometric", "numeric": "Numeric",
                             "numericComplex": "Numeric complex", "any": "Any"},
}
DURATION_FIELDS = {"periodOfflineBeforeAccessCheck", "periodOnlineBeforeAccessCheck",
                   "periodOfflineBeforeWipeIsEnforced", "periodBeforePinReset"}
DURATION = re.compile(r"^P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$")
ENUM_MEMBER = re.compile(r"^[A-Za-z]{1,64}$")
STATUS = {"captured", "empty", "partial", "permission_denied", "unsupported", "retrieval_failed"}
GROUP_STATUS = {"permission_denied", "retrieval_failed", "not_authorized"}
# Graph documents these IDs only as String keys. Plain GUIDs and a single-letter prefix form (for example the
# targeted app protection form T_<GUID>) are accepted; nothing else is used to build a child path.
SAFE_ID = re.compile(r"^[A-Za-z0-9_-]{1,128}$")
POLICY_ID = r"(?:[A-Za-z]_)?[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}"
GUID = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")
ODATA_TYPE = re.compile(r"^#microsoft\.graph\.[A-Za-z0-9]{1,100}$")
CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

# OMA-URI values (documented v1.0 omaSetting subtypes). Base64 and XML payloads are never displayed; string values
# are displayed only when bounded and not identified as protected or potentially sensitive. The documented
# getOmaSettingPlainTextValue function is never called. Keep these rules identical to collector.ts.
OMA_TYPES = {
    "#microsoft.graph.omaSettingString": "String", "#microsoft.graph.omaSettingInteger": "Integer",
    "#microsoft.graph.omaSettingBoolean": "Boolean", "#microsoft.graph.omaSettingFloatingPoint": "Floating point",
    "#microsoft.graph.omaSettingDateTime": "Date and time", "#microsoft.graph.omaSettingStringXml": "XML",
    "#microsoft.graph.omaSettingBase64": "Base64",
}
OMA_PAYLOAD_TYPES = {"#microsoft.graph.omaSettingStringXml", "#microsoft.graph.omaSettingBase64"}
OMA_STATUS = {"returned", "protected", "sensitive", "long", "payload", "null", "not_returned",
              "unsupported_type", "invalid"}
SENSITIVE_NAME = re.compile(
    r"pass(?:word|wd|phrase)|\bpwd\b|secret|credential|private ?key|pre-?shared|\bpsk\b|token|certificate|"
    r"\bcert\b|thumbprint|api ?key|shared ?key|connection ?string|\bsas\b|wi-?fi/profile|wlan|profilexml|\beap\b",
    re.I)
SENSITIVE_VALUE = re.compile(
    r"-----BEGIN|pass(?:word|wd)\s*[=:]|\bpwd\s*[=:]|secret\s*[=:]|accountkey\s*=|sharedaccesssignature|"
    r"[?&]sig=|\beyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}|[A-Za-z0-9+/]{200,}={0,2}", re.I)
MASKED = re.compile(r"^\*+$")
ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,7})?)?(?:Z|[+-]\d{2}:\d{2})$")
REDACTION = {"protected", "sensitive", "long", "invalid"}


class IntuneValidationError(ValueError):
    """Fixed text only: never include response content in exceptions."""


@dataclass(frozen=True)
class IntuneSource:
    category: str
    path: str
    status: str
    captured_at: datetime
    records: tuple[dict, ...]
    limitation: str = ""
    unsupported_records: tuple[dict, ...] = ()


@dataclass(frozen=True)
class IntuneSnapshot:
    verified_tenant_id: UUID
    verified_operator_id: UUID
    sources: tuple[IntuneSource, ...]


def text_safety(value, context=""):
    """'returned' when a string value may be displayed; otherwise the reason it is withheld."""
    if not isinstance(value, str):
        return "invalid"
    if CONTROL.search(value):
        return "invalid"
    if value and MASKED.fullmatch(value):
        return "protected"
    if len(value) > SAFE_VALUE_LENGTH:
        return "long"
    if SENSITIVE_NAME.search(context) or SENSITIVE_VALUE.search(value) or SENSITIVE_NAME.search(value):
        return "sensitive"
    return "returned"


def _bounded_text(value, limit=2048):
    return isinstance(value, str) and len(value) <= limit and not CONTROL.search(value)


def _base_path(path):
    return path.split("?", 1)[0]


def validate_live_intune_collection(selected, payload, *, tenant_id: UUID):
    """Validate the authenticated proxy's bounded response pages; perform no network I/O."""
    if (not isinstance(payload, dict) or set(payload) !=
            {"verifiedTenantId", "verifiedOperatorId", "capturedAt", "responses"}
            or len(json.dumps(payload, ensure_ascii=False).encode("utf-8")) > MAX_RESPONSE_BYTES):
        raise IntuneValidationError("Invalid delegated Intune collection.")
    try:
        tenant = UUID(payload["verifiedTenantId"])
        operator = UUID(payload["verifiedOperatorId"])
        captured = datetime.fromisoformat(payload["capturedAt"].replace("Z", "+00:00"))
    except (ValueError, TypeError, AttributeError):
        raise IntuneValidationError("Invalid Intune collection provenance.") from None
    if tenant != tenant_id or not tenant.int or not operator.int or captured.tzinfo is None:
        raise IntuneValidationError("Intune collection identity mismatch.")
    responses = payload["responses"]
    if not isinstance(responses, dict) or len(responses) > 4000:
        raise IntuneValidationError("Invalid Intune response paths.")
    for path in responses:
        if (not isinstance(path, str) or len(path) > 2048 or "#" in path
                or any(key not in {"$top", "$skiptoken"} for key, _ in parse_qsl(
                    urlsplit(path).query, keep_blank_values=True))):
            raise IntuneValidationError("Unapproved Intune response path.")
    roots = [root for category in selected for root in SOURCES.get(category, ())]
    allowed = {root.lower() for root in roots}

    def values_at(base):
        for path, response in responses.items():
            if _base_path(path).lower() == base and isinstance(response, dict) and isinstance(response.get("value"), list):
                yield from (row for row in response["value"] if isinstance(row, dict))

    groups = set()
    for root in roots:
        for row in values_at(root.lower()):
            if not (isinstance(row.get("id"), str) and re.fullmatch(POLICY_ID, row["id"])):
                continue
            policy = f"{root}/{row['id']}".lower()
            allowed.add(policy + "/assignments")
            for assignment in values_at(policy + "/assignments"):
                target = assignment.get("target")
                if (isinstance(target, dict) and isinstance(target.get("groupId"), str)
                        and GUID.fullmatch(target["groupId"])):
                    groups.add(f"/groups/{target['groupId']}".lower())
            if root == COMPLIANCE_ROOT:
                rules = policy + "/scheduledactionsforrule"
                allowed.add(rules)
                for rule in values_at(rules):
                    if isinstance(rule.get("id"), str) and SAFE_ID.fullmatch(rule["id"]):
                        allowed.add(f"{rules}/{rule['id']}/scheduledactionconfigurations".lower())
            if root in (ANDROID_ROOT, IOS_ROOT):
                allowed.add(policy + "/apps")
    allowed |= groups
    if any(_base_path(path).lower() not in allowed for path in responses):
        raise IntuneValidationError("Unapproved Intune response path.")
    sources = collect_mocked_intune(selected, responses, captured_at=captured)
    return IntuneSnapshot(tenant, operator, sources)


def _path(url, root):
    if url.startswith("/"):
        if "#" in url:
            raise IntuneValidationError("Invalid Graph pagination fragment.")
        path = url
    else:
        parsed = urlsplit(url)
        if parsed.scheme != "https" or parsed.netloc != "graph.microsoft.com" or parsed.fragment:
            raise IntuneValidationError("Invalid Graph pagination origin.")
        path = parsed.path.removeprefix("/v1.0")
        if parsed.query:
            path += "?" + parsed.query
    if path.split("?", 1)[0] != root or len(path) > 2048:
        raise IntuneValidationError("Graph pagination left the approved source.")
    return path


def _redacted(item):
    return isinstance(item, dict) and set(item) == {"redacted"} and item["redacted"] in REDACTION


def _oma_settings(item):
    """Validated OMA-URI rows; values are kept only when the shared safety rules allow them."""
    if item is None:
        return None
    if isinstance(item, dict) and item == {"invalid": True}:
        return {"invalid": True}
    if not isinstance(item, list) or len(item) > MAX_OMA_SETTINGS:
        raise IntuneValidationError("Invalid Intune OMA settings.")
    rows = []
    for setting in item:
        if not isinstance(setting, dict):
            raise IntuneValidationError("Invalid Intune OMA setting.")
        row = {}
        kind = setting.get("@odata.type")
        row["type"] = kind if kind in OMA_TYPES else "unverified"
        for key in ("displayName", "description", "omaUri"):
            value = setting.get(key)
            if value is not None and not _bounded_text(value):
                raise IntuneValidationError("Invalid Intune OMA setting text.")
            if value is not None:
                row[key] = value
        context = " ".join(row.get(key, "") for key in ("displayName", "description", "omaUri"))
        status = setting.get("valueStatus", "not_returned" if "value" not in setting else "returned")
        if status not in OMA_STATUS:
            raise IntuneValidationError("Invalid Intune OMA value status.")
        if "value" in setting:
            value = setting["value"]
            if row["type"] == "unverified":
                status = "unsupported_type"
            elif kind in OMA_PAYLOAD_TYPES:
                status = "payload"
            elif value is None:
                status = "null"
            elif kind == "#microsoft.graph.omaSettingBoolean":
                status = "returned" if isinstance(value, bool) else "invalid"
            elif kind == "#microsoft.graph.omaSettingInteger":
                status = "returned" if type(value) is int and -2**31 <= value < 2**31 else "invalid"
            elif kind == "#microsoft.graph.omaSettingFloatingPoint":
                status = "returned" if type(value) in (int, float) and value == value and abs(value) != float("inf") \
                    else "invalid"
            elif kind == "#microsoft.graph.omaSettingDateTime":
                status = "returned" if isinstance(value, str) and ISO_DATE.fullmatch(value) else "invalid"
            else:
                status = text_safety(value, context)
            if status == "returned":
                row["value"] = value
        elif status == "returned":
            status = "not_returned"
        row["status"] = status
        rows.append(row)
    return rows


def _valid_field(item, expected):
    if expected == "oma":
        return _oma_settings(item)
    if expected == "text":
        if _redacted(item):
            return dict(item)
        if not isinstance(item, str) or len(item) > 2048:
            raise IntuneValidationError("Invalid Intune policy property.")
        return item
    if expected == "textlist":
        if _redacted(item):
            return dict(item)
        if (not isinstance(item, list) or len(item) > 200
                or any(not _bounded_text(entry, SAFE_VALUE_LENGTH) for entry in item)):
            raise IntuneValidationError("Invalid Intune policy property.")
        return list(item)
    if expected is list:
        if (not isinstance(item, list) or len(item) > 20
                or any(not isinstance(entry, str) or not ENUM_MEMBER.fullmatch(entry) for entry in item)):
            raise IntuneValidationError("Invalid Intune policy property.")
        return list(item)
    if (type(item) in (expected if isinstance(expected, tuple) else (expected,))
            and (not isinstance(item, str) or len(item) <= 2048)):
        return item
    raise IntuneValidationError("Invalid Intune policy property.")


def _record(value, category):
    if not isinstance(value, dict) or not isinstance(value.get("id"), str) or not SAFE_ID.fullmatch(value["id"]):
        raise IntuneValidationError("Invalid Intune policy identity.")
    kind = value.get("@odata.type")
    if isinstance(kind, str) and kind in TYPES and TYPES[kind][0] == category:
        mapped = True
    elif (category != "intune:app-protection" and isinstance(kind, str) and ODATA_TYPE.fullmatch(kind)
          and kind not in TYPES):
        mapped = False  # Another documented deviceConfiguration/deviceCompliancePolicy subtype: metadata only.
    else:
        return None
    result = {"id": value["id"], "@odata.type": kind, "mapped": mapped}
    detail_status = value.get("__detailStatus")
    if detail_status is not None:
        if detail_status not in {"captured", "permission_denied", "retrieval_failed"}:
            raise IntuneValidationError("Invalid Intune detail status.")
        result["detailStatus"] = detail_status
    for key, expected in (COMMON | (FIELDS[kind] if mapped else {})).items():
        if key not in value:
            continue
        item = value[key]
        result[key] = None if item is None else _valid_field(item, expected)
    return result


def _collection(path, responses, limit=MAX_RECORDS):
    """(status, values) for a same-root, paged child collection; missing pages keep incomplete coverage."""
    if path not in responses:
        return "not_collected", []
    cursor, seen, values = path, set(), []
    for _ in range(MAX_PAGES):
        cursor = _path(cursor, path)
        if cursor in seen:
            raise IntuneValidationError("Repeated child collection pagination link.")
        seen.add(cursor)
        response = responses.get(cursor)
        if not isinstance(response, dict):
            return ("partial" if values else "retrieval_failed"), values
        if response.get("status") in STATUS - {"captured", "empty"}:
            return ("partial" if values else response["status"]), values
        page = response.get("value")
        if (not isinstance(page, list) or len(values) + len(page) > limit
                or response.get("incomplete", True) is not True):
            raise IntuneValidationError("Invalid child collection response.")
        values.extend(page)
        if "incomplete" in response:
            # The collector marks a truncated, continued or malformed nested collection; it is never captured.
            return "partial", values
        cursor = response.get("@odata.nextLink")
        if cursor is None:
            return ("captured" if values else "empty"), values
        if not isinstance(cursor, str):
            raise IntuneValidationError("Invalid child collection pagination link.")
    return "partial", values


def _group_name(group, responses):
    response = responses.get(f"/groups/{group.lower()}", responses.get(f"/groups/{group}"))
    if response is None:
        return None, "not_collected"
    if not isinstance(response, dict):
        raise IntuneValidationError("Invalid group name response.")
    if "status" in response:
        if response["status"] not in GROUP_STATUS or set(response) != {"status"}:
            raise IntuneValidationError("Invalid group name status.")
        return None, response["status"]
    name = response.get("displayName")
    if (set(response) - {"id", "displayName"} or not isinstance(response.get("id"), str)
            or response["id"].lower() != group.lower()):
        raise IntuneValidationError("Invalid group name response.")
    if not isinstance(name, str) or not name.strip() or not _bounded_text(name, 256):
        return None, "retrieval_failed"
    return name, "resolved"


def _assignments(record, category, root, responses):
    assignment_root = f"{root}/{record['id']}/assignments"
    if assignment_root not in responses:
        return {"status": "not_collected", "targets": []}
    targets = []
    incomplete = False
    assignment_types = {"#microsoft.graph.deviceConfigurationAssignment",
                        "#microsoft.graph.deviceCompliancePolicyAssignment",
                        "#microsoft.graph.targetedManagedAppPolicyAssignment"}
    target_types = {"#microsoft.graph.groupAssignmentTarget",
                    "#microsoft.graph.exclusionGroupAssignmentTarget",
                    "#microsoft.graph.allDevicesAssignmentTarget",
                    "#microsoft.graph.allLicensedUsersAssignmentTarget",
                    "microsoft.graph.scopeTagGroupAssignmentTarget"}
    cursor, seen = assignment_root, set()
    for _ in range(MAX_PAGES):
        cursor = _path(cursor, assignment_root)
        if cursor in seen:
            raise IntuneValidationError("Repeated assignment pagination link.")
        seen.add(cursor)
        response = responses.get(cursor)
        if not isinstance(response, dict):
            return {"status": "partial" if targets else "retrieval_failed", "targets": targets}
        if len(str(response).encode("utf-8")) > MAX_RESPONSE_BYTES:
            raise IntuneValidationError("Assignment response exceeded the limit.")
        if response.get("status") in STATUS - {"captured", "empty"}:
            return {"status": "partial" if targets else response["status"], "targets": targets}
        values = response.get("value")
        if not isinstance(values, list):
            raise IntuneValidationError("Invalid assignment response.")
        for value in values:
            if len(targets) >= MAX_RECORDS:
                raise IntuneValidationError("Assignment count exceeded the limit.")
            if not isinstance(value, dict):
                raise IntuneValidationError("Invalid assignment record.")
            assignment_type = value.get("@odata.type")
            if "@odata.type" not in value:
                # Graph can omit this discriminator while returning a typed target.
                assignment_label = "Not returned"
            elif assignment_type is None:
                assignment_label = "Null"
                incomplete = True
            elif isinstance(assignment_type, str) and assignment_type in assignment_types:
                assignment_label = assignment_type.removeprefix("#microsoft.graph.")
            else:
                assignment_label = "Unverified"
                incomplete = True
            item = {"assignmentType": assignment_label}
            target = value.get("target")
            if not isinstance(target, dict):
                item["type"] = "Target not returned" if "target" not in value else "Target null or invalid"
                incomplete = True
                targets.append(item)
                continue
            kind = target.get("@odata.type")
            item["type"] = kind.removeprefix("#microsoft.graph.").removeprefix("microsoft.graph.") \
                if isinstance(kind, str) and kind in target_types else "Unverified target type"
            if item["type"] == "Unverified target type":
                incomplete = True
            target_type = target.get("targetType")
            if isinstance(target_type, str) and target_type in {"user", "device"}:
                item["targetType"] = target_type
            elif "targetType" in target and target_type is not None:
                incomplete = True
            elif kind == "microsoft.graph.scopeTagGroupAssignmentTarget":
                incomplete = True
            group = target.get("groupId")
            if group is not None:
                if not isinstance(group, str) or not SAFE_ID.fullmatch(group):
                    raise IntuneValidationError("Invalid assignment group ID.")
                item["groupId"] = group
                name, name_status = _group_name(group, responses)
                item["groupNameStatus"] = name_status
                if name is not None:
                    item["groupName"] = name
            directory_id = target.get("entraObjectId")
            if directory_id is not None:
                if not isinstance(directory_id, str) or not SAFE_ID.fullmatch(directory_id):
                    raise IntuneValidationError("Invalid assignment directory object ID.")
                item["directoryObjectIdStatus"] = "present; identity not resolved"
            elif kind == "microsoft.graph.scopeTagGroupAssignmentTarget":
                incomplete = True
            if isinstance(kind, str) and kind in {"#microsoft.graph.groupAssignmentTarget",
                                                  "#microsoft.graph.exclusionGroupAssignmentTarget"} and "groupId" not in item:
                incomplete = True
            targets.append(item)
        cursor = response.get("@odata.nextLink")
        if cursor is None:
            return {"status": "partial" if incomplete else "captured" if targets else "empty", "targets": targets}
        if not isinstance(cursor, str):
            raise IntuneValidationError("Invalid assignment pagination link.")
    return {"status": "partial", "targets": targets}


def _compliance_actions(record, root, responses):
    """Documented v1.0 scheduledActionsForRule and scheduledActionConfigurations, read only."""
    rules_path = f"{root}/{record['id']}/scheduledActionsForRule"
    status, rules = _collection(rules_path, responses, MAX_RULES)
    if status not in {"captured", "partial"}:
        return {"status": status, "actions": []}
    actions, incomplete = [], status == "partial"
    for rule in rules:
        if not isinstance(rule, dict):
            raise IntuneValidationError("Invalid compliance action rule.")
        if not isinstance(rule.get("id"), str) or not SAFE_ID.fullmatch(rule["id"]):
            incomplete = True  # The collector does not read actions for an identifier outside the URL-safe form.
            continue
        rule_name = rule.get("ruleName")
        if rule_name is not None and not _bounded_text(rule_name, 256):
            raise IntuneValidationError("Invalid compliance action rule name.")
        item_status, items = _collection(f"{rules_path}/{rule['id']}/scheduledActionConfigurations", responses, 50)
        if item_status not in {"captured", "empty"}:
            incomplete = True
        seen = set()
        for item in items:
            if not isinstance(item, dict):
                raise IntuneValidationError("Invalid compliance action.")
            if isinstance(item.get("id"), str):
                if item["id"].lower() in seen:
                    continue  # The same action configuration returned twice is listed once.
                seen.add(item["id"].lower())
            action = {"ruleName": rule_name}
            for key, check in (("actionType", lambda v: isinstance(v, str) and ENUM_MEMBER.fullmatch(v)),
                               ("gracePeriodHours", lambda v: type(v) is int and 0 <= v <= 1_000_000),
                               ("notificationTemplateId", lambda v: isinstance(v, str) and (v == "" or SAFE_ID.fullmatch(v))),
                               ("notificationMessageCCList", lambda v: isinstance(v, list) and len(v) <= 100 and all(
                                   isinstance(entry, str) and SAFE_ID.fullmatch(entry) for entry in v))):
                if key not in item:
                    continue
                if item[key] is not None and not check(item[key]):
                    raise IntuneValidationError("Invalid compliance action property.")
                action[key] = item[key]
            actions.append(action)
    return {"status": "partial" if incomplete else "captured" if actions else "empty", "actions": actions}


APP_IDENTIFIERS = {"#microsoft.graph.androidMobileAppIdentifier": ("packageId", "Package ID"),
                   "#microsoft.graph.iosMobileAppIdentifier": ("bundleId", "Bundle ID")}
APP_ID = re.compile(r"^[A-Za-z0-9._-]{1,256}$")


def _apps(record, root, responses):
    """Documented v1.0 managedMobileApp list (the apps relationship) for one app protection policy."""
    status, values = _collection(f"{root}/{record['id']}/apps", responses, MAX_APPS)
    apps = []
    for value in values:
        if not isinstance(value, dict):
            raise IntuneValidationError("Invalid targeted app record.")
        identifier = value.get("mobileAppIdentifier")
        kind = identifier.get("@odata.type") if isinstance(identifier, dict) else None
        if kind in APP_IDENTIFIERS:
            key, label = APP_IDENTIFIERS[kind]
            app_id = identifier.get(key)
            if not isinstance(app_id, str) or not APP_ID.fullmatch(app_id):
                raise IntuneValidationError("Invalid targeted app identifier.")
            apps.append({"identifier": app_id, "identifierType": label})
        else:
            apps.append({"identifier": None, "identifierType": "Unverified identifier"})
    return {"status": status, "apps": apps}


# Per-policy sub-collections; a failed or incomplete one makes the policy source partial, never captured.
CHILD_SOURCES = (("assignments", "Assignments"), ("complianceActions", "Noncompliance actions"),
                 ("apps", "Targeted app lists"))
CHILD_FAILURES = {"partial", "permission_denied", "retrieval_failed"}
# Source limitations that mean the policy list itself is incomplete (a missing page, a denied or incomplete page, or
# the page limit), as opposed to a complete list with an incomplete per-policy sub-collection.
PAGE_UNAVAILABLE = "Mocked source page unavailable."
PAGE_INCOMPLETE = "Source returned incomplete or denied coverage."
PAGE_LIMIT = "Graph page limit reached."
LIST_GAPS = (PAGE_UNAVAILABLE, PAGE_INCOMPLETE, PAGE_LIMIT)


def collect_mocked_intune(selected, responses, *, captured_at=None):
    """Replay approved GET responses supplied by tests; never performs I/O."""
    if not selected or len(set(selected)) != len(selected) or any(key not in CATEGORIES for key in selected):
        raise IntuneValidationError("Invalid Intune category selection.")
    if not isinstance(responses, dict):
        raise IntuneValidationError("Invalid mocked Graph responses.")
    stamp = captured_at or datetime.now(timezone.utc)
    if stamp.tzinfo is None:
        raise IntuneValidationError("Collection timestamp needs a timezone.")
    output = []
    for category in selected:
        for root in SOURCES[category]:
            records, seen = [], set()
            record_ids = set()
            skipped_subtypes = 0
            unsupported_records = []
            failed_details = 0
            child_failures = {}
            withheld_values = 0
            cursor, status, limitation = root, "captured", ""
            for _ in range(MAX_PAGES):
                cursor = _path(cursor, root)
                if cursor in seen:
                    raise IntuneValidationError("Repeated Graph pagination link.")
                seen.add(cursor)
                response = responses.get(cursor)
                if not isinstance(response, dict):
                    status, limitation = ("partial" if records else "retrieval_failed"), PAGE_UNAVAILABLE
                    break
                if len(str(response).encode("utf-8")) > MAX_RESPONSE_BYTES:
                    raise IntuneValidationError("Intune source response exceeded the limit.")
                if response.get("status") in STATUS - {"captured", "empty"}:
                    status = "partial" if records else response["status"]
                    limitation = PAGE_INCOMPLETE
                    break
                page = response.get("value")
                if not isinstance(page, list):
                    raise IntuneValidationError("Invalid Graph collection page.")
                for entry in page:
                    record = _record(entry, category)
                    name = entry.get("displayName") if isinstance(entry, dict) else None
                    kind = entry.get("@odata.type") if isinstance(entry, dict) else None
                    if record is None or not record["mapped"]:
                        skipped_subtypes += 1
                        if skipped_subtypes > MAX_RECORDS:
                            raise IntuneValidationError("Unsupported Intune policy count exceeded the limit.")
                        unsupported_records.append({
                            "name": name if isinstance(name, str) and len(name) <= 2048 and name.strip()
                            else "Not returned",
                            "type": kind if isinstance(kind, str) and ODATA_TYPE.fullmatch(kind)
                            else "Unverified subtype",
                            "listed": record is not None,
                        })
                        if record is None:
                            continue
                    if record["id"].lower() in record_ids:
                        raise IntuneValidationError("Repeated Intune policy identity.")
                    record_ids.add(record["id"].lower())
                    if record.get("detailStatus") not in (None, "captured"):
                        failed_details += 1
                    withheld_values += sum(row["status"] not in {"returned", "null", "not_returned"}
                                           for row in (record.get("omaSettings") or ())
                                           if isinstance(row, dict) and "status" in row)
                    record["assignments"] = _assignments(record, category, root, responses)
                    if category == "intune:device-compliance":
                        record["complianceActions"] = _compliance_actions(record, root, responses)
                    if category == "intune:app-protection":
                        record["apps"] = _apps(record, root, responses)
                    for key, label in CHILD_SOURCES:
                        if key in record and record[key]["status"] in CHILD_FAILURES:
                            child_failures[label] = child_failures.get(label, 0) + 1
                    records.append(record)
                    if len(records) > MAX_RECORDS:
                        raise IntuneValidationError("Intune policy count exceeded the limit.")
                cursor = response.get("@odata.nextLink")
                if cursor is None:
                    status = (("partial" if records else "unsupported") if skipped_subtypes else
                              "partial" if failed_details or child_failures else "captured" if records else "empty")
                    break
                if not isinstance(cursor, str):
                    raise IntuneValidationError("Invalid Graph pagination link.")
            else:
                status, limitation = "partial", PAGE_LIMIT
            if skipped_subtypes:
                limitation = (limitation + f" Other policy subtypes: {skipped_subtypes} record(s) are listed with "
                              "their returned metadata; their settings are not mapped into this report.").strip()
            if failed_details:
                limitation = (limitation + f" {failed_details} detailed policy read(s) were unavailable.").strip()
            for label, count in child_failures.items():
                limitation = (limitation + f" {label} were unavailable or incomplete for {count} "
                              f"{'policy' if count == 1 else 'policies'}.").strip()
            if withheld_values:
                limitation = (limitation + f" {withheld_values} OMA-URI value(s) are not displayed (protected, "
                              "potentially sensitive, payload, over the length limit or invalid).").strip()
            output.append(IntuneSource(category, root, status, stamp, tuple(records), limitation,
                                       tuple(unsupported_records)))
    return tuple(output)


# Client-facing wording: collection and source terms stay in the internal collection record.
CATEGORY_INTRODUCTIONS = {
    "intune:device-configuration": ("The following table lists the device configuration policies. Each policy is then "
                                    "described with its information, configured settings and assignments."),
    "intune:device-compliance": ("The following table lists the device compliance policies. Each policy is then "
                                 "described with its information, compliance settings, actions for noncompliance and "
                                 "assignments."),
    "intune:app-protection": ("The following table lists the Android and iOS app protection policies. Each policy is "
                              "then described with its basics, apps, data protection, access requirements, conditional "
                              "launch settings and assignments."),
}
SERVICE_FALLBACK_INTRODUCTION = "Below are the Microsoft Intune configurations for {client}."
SYNTHETIC_INTRODUCTION = "Synthetic Intune policy fixture; live tenant collection is not enabled."
NOT_COLLECTED_DESCRIPTION = (
    "Effective Intune RBAC is unverified. Scope tags are not collected: the Graph v1.0 policy resources used "
    "(deviceConfiguration, deviceCompliancePolicy, androidManagedAppProtection and iosManagedAppProtection) do not "
    "document a scope-tag property, and roleScopeTagIds and the role scope tag list are documented only in beta. "
    "Assignment filters are documented only in beta and are not collected. Windows general settings documented only "
    "in beta (for example the preferred Microsoft Entra tenant domain for sign-in), object-typed and Binary settings, "
    "macOS custom payload content, Settings Catalog details, app protection device targeting, management type and "
    "most conditional launch actions are not available from the approved v1.0 sources.")


def build_intune_section(sources, *, verified_snapshot: IntuneSnapshot | None = None):
    """Render validated sources; live provenance requires a verified snapshot."""
    if not sources or any(not isinstance(item, IntuneSource) for item in sources):
        raise IntuneValidationError("Invalid Intune fixture sources.")
    live = verified_snapshot is not None
    if live and (verified_snapshot.sources != tuple(sources) or not verified_snapshot.verified_tenant_id.int
                 or not verified_snapshot.verified_operator_id.int):
        raise IntuneValidationError("Intune report provenance mismatch.")
    categories = []
    for category in dict.fromkeys(item.category for item in sources):
        matching = [item for item in sources if item.category == category]
        for source in matching:
            if source.path not in SOURCES[category]:
                raise IntuneValidationError("Unapproved Intune fixture source.")
        results = []
        for source in matching:
            notes = []
            for label, key in (("Assignment coverage", "assignments"), ("Noncompliance action coverage",
                                                                         "complianceActions"),
                               ("Targeted app list coverage", "apps")):
                statuses = {}
                for record in source.records:
                    if key in record:
                        state = record[key]["status"]
                        statuses[state] = statuses.get(state, 0) + 1
                if statuses:
                    notes.append(f" {label}: " + ", ".join(f"{state.replace('_', ' ')} ({count})"
                                                         for state, count in statuses.items()) + ".")
            results.append((source.path.rsplit("/", 1)[-1], {
                "status": source.status, "count": len(source.records),
                "captured": source.captured_at.isoformat(), "limitation": source.limitation,
                "message": (f"{len(source.records)} {'validated records; collected' if live else 'synthetic records; fixture timestamp'} "
                            f"{source.captured_at.astimezone(timezone.utc):%Y-%m-%d %H:%M:%S} UTC. "
                            f"{source.limitation}{''.join(notes)}"),
                "data": [dict(record) for record in source.records] if source.records else [],
                "unsupported": [dict(record) for record in source.unsupported_records],
            }))
        categories.append(ReportCategory(category, CATEGORIES[category], tuple(results),
                                          introduction=CATEGORY_INTRODUCTIONS[category] if live
                                          else SYNTHETIC_INTRODUCTION))
    # The live service section has no fixed introduction: the AI overview (or the shared fallback) describes the
    # service, and collection notes stay in the internal collection record.
    return ServiceSection("intune", "Microsoft Intune", tuple(categories),
                          CollectionSource("Delegated Microsoft Graph v1.0" if live else "Synthetic Microsoft Graph v1.0 fixture",
                                           ("The selected operator's visible policy scope was collected. "
                                            if live else "Offline policy data only; no tenant API request was made. ")
                                           + NOT_COLLECTED_DESCRIPTION),
                          add_content=_intune_content, add_appendix=_intune_appendix,
                          introduction=None if live else "Synthetic policy configuration for offline development only.",
                          fallback_introduction=SERVICE_FALLBACK_INTRODUCTION, category_availability=False)


PLATFORM = {
    "#microsoft.graph.androidGeneralDeviceConfiguration": "Android",
    "#microsoft.graph.iosGeneralDeviceConfiguration": "iOS",
    "#microsoft.graph.windows10CustomConfiguration": "Windows",
    "#microsoft.graph.windows10GeneralConfiguration": "Windows",
    "#microsoft.graph.macOSCustomConfiguration": "macOS",
    "#microsoft.graph.androidCompliancePolicy": "Android",
    "#microsoft.graph.iosCompliancePolicy": "iOS",
    "#microsoft.graph.windows10CompliancePolicy": "Windows",
    "#microsoft.graph.androidManagedAppProtection": "Android",
    "#microsoft.graph.iosManagedAppProtection": "iOS",
}
POLICY_TYPE = {
    "#microsoft.graph.androidGeneralDeviceConfiguration": "Android device configuration",
    "#microsoft.graph.iosGeneralDeviceConfiguration": "iOS device configuration",
    "#microsoft.graph.windows10CustomConfiguration": "Windows custom configuration",
    "#microsoft.graph.windows10GeneralConfiguration": "Windows general configuration",
    "#microsoft.graph.macOSCustomConfiguration": "macOS custom configuration",
    "#microsoft.graph.androidCompliancePolicy": "Android compliance policy",
    "#microsoft.graph.iosCompliancePolicy": "iOS compliance policy",
    "#microsoft.graph.windows10CompliancePolicy": "Windows compliance policy",
    "#microsoft.graph.androidManagedAppProtection": "Android app protection",
    "#microsoft.graph.iosManagedAppProtection": "iOS app protection",
}
# Human reference ordering for app protection detail tables; only fields documented for the subtype render.
MAM_GROUPS = (
    ("Data Protection", ("dataBackupBlocked", "allowedOutboundDataTransferDestinations",
                         "allowedInboundDataTransferSources", "saveAsBlocked", "allowedDataStorageLocations",
                         "allowedOutboundClipboardSharingLevel", "screenCaptureBlocked", "contactSyncBlocked",
                         "printBlocked", "managedBrowserToOpenLinksRequired", "managedBrowser",
                         "customBrowserDisplayName", "customBrowserPackageId", "customBrowserProtocol",
                         "encryptAppData", "disableAppEncryptionIfDeviceEncryptionIsEnabled",
                         "appDataEncryptionType")),
    ("Access Requirements", ("pinRequired", "pinCharacterSet", "simplePinBlocked", "minimumPinLength",
                             "fingerprintBlocked", "faceIdBlocked", "disableAppPinIfDevicePinIsSet",
                             "periodBeforePinReset", "organizationalCredentialsRequired",
                             "periodOnlineBeforeAccessCheck", "periodOfflineBeforeAccessCheck")),
)
# Conditional launch: the action is stated only where the v1.0 property description documents it. For PIN attempts it
# documents both actions; the selected one, and the action for noncompliant devices, are only in beta.
CONDITIONAL_LAUNCH = (
    ("maximumPinRetries", "Block access or wipe data"),
    ("periodOfflineBeforeWipeIsEnforced", "Wipe data"),
    ("minimumRequiredOsVersion", "Block access"),
    ("minimumWarningOsVersion", "Warn"),
    ("minimumRequiredAppVersion", "Block access"),
    ("minimumWarningAppVersion", "Warn"),
    ("minimumRequiredPatchVersion", "Block access"),
    ("minimumWarningPatchVersion", "Warn"),
    ("minimumRequiredSdkVersion", "Block access"),
    ("deviceComplianceRequired", None),
)
TARGET_LABELS = {"groupAssignmentTarget": "Included group", "exclusionGroupAssignmentTarget": "Excluded group",
                 "allDevicesAssignmentTarget": "All devices", "allLicensedUsersAssignmentTarget": "All licensed users",
                 "scopeTagGroupAssignmentTarget": "Scope tag group"}
# Documented Graph v1.0 deviceComplianceActionType meanings (Microsoft Learn, checked 2026-12-13). Microsoft Learn does
# not map "block" to the admin center's built-in "Mark device noncompliant" action, so the documented meaning is kept,
# with the returned grace period; access enforcement depends on Conditional Access.
COMPLIANCE_ACTIONS = {"noAction": "No action", "notification": "Send notification",
                      "block": "Block the device in Microsoft Entra ID", "retire": "Retire the device",
                      "wipe": "Wipe the device",
                      "removeResourceAccessProfiles": "Remove resource access profiles from the device",
                      "pushNotification": "Send push notification to device"}
# Client-facing value wording; which values are withheld is unchanged (see text_safety and _oma_settings).
OMA_VALUE_STATUS = {
    "protected": "Protected value",
    "sensitive": "Not displayed: potentially sensitive value",
    "long": f"Not displayed: value exceeds {SAFE_VALUE_LENGTH:,} characters",
    "payload": "File content not shown",
    "null": "Not set", "not_returned": "Not available",
    "unsupported_type": "Not displayed: unsupported value type",
    "invalid": "Not displayed: unrecognized value",
}
NOT_AVAILABLE = "Not available"
NOT_SET = "Not set"
NIL_ID = re.compile(r"^0{8}-0{4}-0{4}-0{4}-0{12}$")
NAME_PREFIXES = (
    ("enterpriseCloudPrint", "Enterprise cloud print"), ("windowsSpotlight", "Windows Spotlight"),
    ("windowsStore", "Microsoft Store"), ("wirelessDisplay", "Wireless display"), ("networkProxy", "Network proxy"),
    ("personalization", "Personalization"), ("smartScreen", "SmartScreen"), ("lockScreen", "Lock screen"),
    ("startMenu", "Start menu"), ("bluetooth", "Bluetooth"), ("cellular", "Cellular"),
    ("defender", "Microsoft Defender"), ("password", "Password"), ("privacy", "Privacy"), ("search", "Search"),
    ("settings", "Settings app"), ("storage", "Storage"), ("edge", "Microsoft Edge"), ("wiFi", "Wi-Fi"),
    ("experience", "Experience"), ("start", "Start menu"),
)
WORDS = {"cpu": "CPU", "usb": "USB", "nfc": "NFC", "dvr": "DVR", "vpn": "VPN", "ip": "IP", "url": "URL",
         "urls": "URLs", "pin": "PIN", "sim": "SIM", "oauth": "OAuth", "javascript": "JavaScript", "rtc": "RTC",
         "onedrive": "OneDrive", "smartscreen": "SmartScreen", "cortana": "Cortana", "microsoft": "Microsoft",
         "windows": "Windows", "internet": "Internet", "explorer": "Explorer", "mopria": "Mopria", "pac": "PAC",
         "inprivate": "InPrivate", "xml": "XML", "id": "ID", "edge": "Edge", "bluetooth": "Bluetooth",
         "aad": "Microsoft Entra ID"}


def _words(name):
    for old, new in (("OAuth", "Oauth"), ("JavaScript", "Javascript"), ("OneDrive", "Onedrive"),
                     ("oneDrive", "onedrive"), ("SmartScreen", "Smartscreen"), ("InPrivate", "Inprivate"),
                     ("WebRtc", "WebRtc")):
        name = name.replace(old, new)
    return [word.lower() for word in re.findall(r"[A-Z]?[a-z]+|[A-Z]+(?![a-z])|\d+", name)]


def _sentence(words):
    shown = [WORDS.get(word, word) for word in words]
    if shown:
        shown[0] = shown[0][:1].upper() + shown[0][1:]
    return " ".join(shown)


def setting_label(key):
    """Readable label for a documented property name; explicit labels take precedence."""
    if key in FIELD_LABELS:
        return FIELD_LABELS[key]
    prefix, rest = "", key
    for start, label in NAME_PREFIXES:
        if key.startswith(start) and len(key) > len(start) and key[len(start)].isupper():
            prefix, rest = label, key[len(start):]
            break
    words = _words(rest)
    if words and words[-1] == "blocked" and len(words) > 1:
        words = ["block"] + words[:-1]
    body = _sentence(words)
    return f"{prefix}: {body}" if prefix else body


def enum_text(value):
    return _sentence(_words(value)) if isinstance(value, str) and ENUM_MEMBER.fullmatch(value) else value


def _readable_date(value):
    from m365_final_config_agents import observed_value
    if value is None or not isinstance(value, str):
        return observed_value(value)
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return value  # Retain the source text without inventing a date.
    return parsed.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M UTC") if parsed.tzinfo else value


def _readable_duration(value):
    match = DURATION.fullmatch(value)
    if not match or not any(match.groups()):
        return value  # Retain unrecognized source text.
    parts = [f"{int(amount)} {unit}{'' if int(amount) == 1 else 's'}"
             for amount, unit in zip(match.groups(), ("day", "hour", "minute", "second")) if amount is not None]
    return ", ".join(parts)


def _redaction_text(item):
    return {"protected": "Protected value",
            "sensitive": "Not displayed: potentially sensitive value",
            "long": "Not displayed: value exceeds the display limit",
            "invalid": "Not displayed: unrecognized value"}[item["redacted"]]


def _field(record, key, *, date=False):
    """Client-facing value: missing is Not available, null is Not set, an explicit empty value is None."""
    from m365_final_config_agents import observed_value
    if key not in record:
        return NOT_AVAILABLE
    value = record[key]
    if _redacted(value):
        return _redaction_text(value)
    if value is None:
        return NOT_SET
    if value == "" or value == []:
        return "None"
    if date:
        return _readable_date(value)
    if isinstance(value, str) and key in DURATION_FIELDS:
        return _readable_duration(value)
    if isinstance(value, str) and key in ENUM_LABELS:
        return ENUM_LABELS[key].get(value, value)
    if isinstance(value, str) and key in WINDOWS_GENERAL_TEXT:
        status = text_safety(value, key)
        return observed_value(value) if status == "returned" else _redaction_text({"redacted": status})
    if isinstance(value, str) and key in WINDOWS_GENERAL_ENUM:
        return enum_text(value)
    if isinstance(value, list):
        if key in WINDOWS_GENERAL_TEXT_LIST:
            if any(text_safety(item, key) != "returned" for item in value):
                return _redaction_text({"redacted": "sensitive"})
            return "\n".join(value)
        return ", ".join(ENUM_LABELS.get(key, {}).get(item, item) for item in value)
    return observed_value(value)


def _description(record):
    """Description fields only: missing is Not available; null, empty and whitespace are No Description."""
    if "description" not in record:
        return "Not available"
    value = record["description"]
    if value is None or (isinstance(value, str) and not value.strip()):
        return "No Description"
    return _field(record, "description")


def _setting_field(record, key):
    if key not in record and record.get("detailStatus") in {"permission_denied", "retrieval_failed"}:
        return NOT_AVAILABLE  # The detailed read status stays in the internal collection record.
    return _field(record, key)


def _status(value):
    return value.replace("_", " ").capitalize()


def _platform(record):
    return PLATFORM.get(record["@odata.type"], NOT_AVAILABLE)


def _policy_type(record):
    return POLICY_TYPE.get(record["@odata.type"], "Other policy type")


def _target_label(target):
    kind = target["type"]
    label = TARGET_LABELS.get(kind, kind if kind in {"Target not returned", "Target null or invalid"}
                              else "Unverified target type")
    if "targetType" in target:
        label += " (" + {"user": "users", "device": "devices"}[target["targetType"]] + ")"
    return label


def _assignment_rows(assignment):
    """(Assignment Target, Group) rows. "No assignments" only for a successful empty result; the collection status,
    the assignment-record discriminator and group IDs stay in the internal collection record. Rows list policy targets, not deployment."""
    status = assignment["status"]
    if not assignment["targets"]:
        return [("No assignments", "Not applicable") if status == "empty"
                else ("Assignment information unavailable", NOT_AVAILABLE)]
    rows = []
    for target in assignment["targets"]:
        kind = target["type"]
        if "groupId" in target:
            group = target.get("groupName") or "Group name unavailable"
        elif kind in {"allDevicesAssignmentTarget", "allLicensedUsersAssignmentTarget"}:
            group = "Not applicable"
        else:
            group = NOT_AVAILABLE
        label = ("Target not available" if kind in {"Target not returned", "Target null or invalid",
                                                    "Unverified target type"} else _target_label(target))
        rows.append((label, group))
    if status != "captured":
        rows.append(("Assignment information unavailable", "This list may be incomplete"))
    return rows


def _oma_rows(record):
    from m365_final_config_agents import observed_value
    if "omaSettings" not in record or isinstance(record["omaSettings"], dict):
        return [("OMA-URI settings", NOT_AVAILABLE, "", "")]
    settings = record["omaSettings"]
    if settings is None:
        return [("OMA-URI settings", NOT_SET, "", "")]
    if not settings:
        return [("OMA-URI settings", "None", "", "")]
    rows = []
    for setting in settings:
        name = setting.get("displayName") or NOT_AVAILABLE
        description = setting.get("description")
        if description and description.strip() and text_safety(description) == "returned":
            name += "\n" + description.strip()
        kind = OMA_TYPES.get(setting["type"], NOT_AVAILABLE)
        if setting["status"] == "returned":
            value = setting["value"]
            shown = (_readable_date(value) if setting["type"] == "#microsoft.graph.omaSettingDateTime"
                     else observed_value(value))
        else:
            shown = OMA_VALUE_STATUS[setting["status"]]
        rows.append((name, setting.get("omaUri") or NOT_AVAILABLE, kind, shown))
    return rows


def _general_settings(record):
    """(main rows, other settings by returned value) for a Windows general configuration.

    The core settings are always shown with their returned value. Other settings are listed in the main table when
    the returned value differs from what an unconfigured profile returns (True, a non-zero number, text, a list or an
    enum member other than the documented not-configured members). False, 0, empty values and not-configured members
    cannot be told apart from an explicit selection in Graph v1.0, so they are grouped by returned value for the internal record,
    with Null and Not returned kept distinct."""
    from m365_final_config_agents import observed_value
    rows = [(setting_label(key), _setting_field(record, key)) for key in WINDOWS_GENERAL_CORE]
    groups = {}
    for key, expected in WINDOWS_GENERAL.items():
        if key in WINDOWS_GENERAL_CORE:
            continue
        if key not in record:
            group = "Not returned"
        elif record[key] is None:
            group = "Null"
        elif (record[key] is False or (type(record[key]) is int and record[key] == 0) or record[key] in ("", [])
              or (expected is str and record[key] in DEFAULT_ENUM_VALUES)):
            # The internal record keeps the technical returned value (False, 0, Empty string, Empty list or the enum member).
            value = record[key]
            group = enum_text(value) if key in WINDOWS_GENERAL_ENUM and value else observed_value(value)
        else:
            rows.append((setting_label(key), _field(record, key)))
            continue
        groups.setdefault(group, []).append(setting_label(key))
    if record.get("detailStatus") in {"permission_denied", "retrieval_failed"}:
        groups = {}  # Settings were not read; the core rows state why.
    order = {"False": 0, "0": 1, "Null": 8, "Not returned": 9}
    return rows, dict(sorted(groups.items(), key=lambda item: (order.get(item[0], 5), item[0])))


def _hours(value):
    if type(value) is not int:
        return NOT_SET if value is None else str(value)
    shown = f"{value} hour{'' if value == 1 else 's'}"
    return shown + (f" ({value // 24} day{'' if value // 24 == 1 else 's'})" if value and value % 24 == 0 else "")


def _compliance_action_state_rows(state):
    """No action listed: None only for a successful empty result; no default action is assumed."""
    return [("Actions for noncompliance", "None" if state["status"] == "empty" else NOT_AVAILABLE)]


def _compliance_action_rows(state):
    """Client-facing rows: the documented meaning of each action type, without the raw type or identifiers."""
    rows = []
    for action in state["actions"]:
        kind = action.get("actionType")
        if isinstance(kind, str):
            label = COMPLIANCE_ACTIONS.get(kind, enum_text(kind))
        else:
            label = NOT_SET if "actionType" in action else NOT_AVAILABLE
        grace = _hours(action["gracePeriodHours"]) if "gracePeriodHours" in action else NOT_AVAILABLE
        template = action.get("notificationTemplateId")
        if "notificationTemplateId" not in action:
            template_text = NOT_AVAILABLE
        elif template is None:
            template_text = NOT_SET
        elif template == "" or NIL_ID.fullmatch(template):
            template_text = "None"
        else:
            template_text = "Configured"
        cc = action.get("notificationMessageCCList")
        if "notificationMessageCCList" not in action:
            cc_text = NOT_AVAILABLE
        elif cc is None:
            cc_text = NOT_SET
        else:
            cc_text = f"{len(cc)} group{'' if len(cc) == 1 else 's'}" if cc else "None"
        rows.append((label, grace, template_text, cc_text))
    return rows


def _action_appendix_row(name, action):
    """Technical action evidence for the internal collection record: source action type and identifiers, null and missing kept apart."""
    def raw(key, show):
        if key not in action:
            return "Not returned"
        return "Null" if action[key] is None else show(action[key])
    template = raw("notificationTemplateId", lambda value: "Empty string" if value == "" else
                   value + " (nil identifier: no template)" if NIL_ID.fullmatch(value) else value)
    return (name, raw("actionType", str), raw("gracePeriodHours", str), template,
            raw("notificationMessageCCList", lambda value: "\n".join(value) or "Empty list"))


def _table(blocks, rows, headers, widths, caption, table_numbers, *, kind="configuration"):
    from m365_final_config_agents import add_table
    add_table(blocks, ReportTable(rows, headers=headers, widths=widths, kind=kind, keep_rows_whole=True),
              caption, table_numbers)


APP_PLATFORMS = {ANDROID_ROOT: "Android", IOS_ROOT: "iOS/iPadOS"}
EMPTY_CATEGORY = {"intune:device-configuration": "No device configuration policies were found.",
                  "intune:device-compliance": "No device compliance policies were found."}
UNAVAILABLE_CATEGORY = {"intune:device-configuration": "Device configuration policy information is not available.",
                        "intune:device-compliance": "Device compliance policy information is not available."}
INCOMPLETE_LIST = "This list may be incomplete."


def _list_complete(source):
    return not source.get("limitation", "").startswith(LIST_GAPS)


def _policy_count(source):
    """Number of Policies: 0 only for a successful empty result; never a count for a failed source."""
    status = source["status"]
    if status == "empty":
        return "0"
    if status in {"captured", "partial"} and source["count"]:
        return str(source["count"]) if _list_complete(source) else f"At least {source['count']}"
    return NOT_AVAILABLE


def _intune_content(blocks, category, depth, table_numbers):
    from m365_final_config_agents import add_heading, add_record_introduction

    live = category.introduction != SYNTHETIC_INTRODUCTION
    records = [record for _, source in category.results for record in source.get("data", ())]
    prefix = next((match.group(1) for block in reversed(blocks)
                   if isinstance(block, ReportParagraph) and block.level == 2
                   if (match := re.match(r"^(\d+\.\d+)\s", block.value))), None)
    if not prefix:
        raise IntuneValidationError("Numbered Intune category heading is unavailable.")
    sources = [source for _, source in category.results]
    incomplete = (any(not _list_complete(source) for source in sources)
                  or any(not item.get("listed") for source in sources for item in source.get("unsupported", ())))
    app_summary = ([(APP_PLATFORMS.get(SOURCES[category.key][index], CATEGORIES[category.key]), _policy_count(source))
                    for index, source in enumerate(sources)] if category.key == "intune:app-protection" else [])

    if not records:
        from m365_final_config_agents import text
        if (live and blocks and isinstance(blocks[-1], ReportParagraph)
                and blocks[-1].value == text(category.introduction)):
            blocks.pop()  # The "following table lists" introduction does not apply to an empty result.
        if app_summary:
            _table(blocks, app_summary, ("Platform", "Number of Policies"), (50, 50), "App protection policy summary",
                   table_numbers, kind="summary")
        else:
            statuses = {source["status"] for source in sources}
            blocks.append(ReportParagraph(EMPTY_CATEGORY[category.key] if statuses == {"empty"}
                                          else UNAVAILABLE_CATEGORY[category.key]))
        return

    if category.key == "intune:app-protection":
        _table(blocks, [(_field(r, "displayName"), _setting_field(r, "isAssigned"),
                         _field(r, "lastModifiedDateTime", date=True), _platform(r),
                         _setting_field(r, "deployedAppCount")) for r in records],
               ("Policy Name", "Assigned", "Last Modified", "Platform", "Apps"),
               (38, 13, 21, 13, 15), "App protection policy inventory", table_numbers, kind="summary")
        if incomplete:
            blocks.append(ReportParagraph(INCOMPLETE_LIST))
        _table(blocks, app_summary, ("Platform", "Number of Policies"), (50, 50), "App protection policy summary",
               table_numbers, kind="summary")
    else:
        _table(blocks, [(_field(r, "displayName"), _platform(r), _policy_type(r),
                         _field(r, "lastModifiedDateTime", date=True)) for r in records],
               ("Policy Name", "Platform / OS" if category.key == "intune:device-compliance" else "Platform",
                "Policy Type", "Last Modified"),
               (38, 14, 26, 22), ("Device compliance" if category.key == "intune:device-compliance"
                                  else "Device configuration") + " policy inventory",
               table_numbers, kind="summary")
        if incomplete:
            blocks.append(ReportParagraph(INCOMPLETE_LIST))

    setting_headers, setting_widths = ("Setting Name", "Configuration Value"), (55, 45)
    for number, record in enumerate(records, 1):
        kind = record["@odata.type"]
        name = _field(record, "displayName")
        add_heading(blocks, f"{prefix}.{number} {name}", 3)
        start = len(blocks)
        app = category.key == "intune:app-protection"
        add_heading(blocks, "Basics" if app else "Policy Information", 4)
        info = [("Policy name", name), ("Description", _description(record)),
                ("Platform", _platform(record)), ("Policy type", _policy_type(record)),
                ("Created date", _field(record, "createdDateTime", date=True)),
                ("Last modified", _field(record, "lastModifiedDateTime", date=True)),
                ("Version", _field(record, "version"))]
        _table(blocks, info, ("Configuration", "Value"), (35, 65),
               f"{'Basics' if app else 'Policy information'} - {name}", table_numbers)
        if app:
            add_heading(blocks, "Apps", 4)
            apps = record.get("apps", {"status": "not_collected", "apps": []})
            listed = len(apps["apps"])
            app_list = ("None" if apps["status"] == "empty" else NOT_AVAILABLE if not listed else
                        f"{listed} app{'' if listed == 1 else 's'} listed below"
                        + ("" if apps["status"] == "captured" else "; this list may be incomplete"))
            _table(blocks, [("Number of targeted apps", _setting_field(record, "deployedAppCount")),
                            ("Targeted apps", app_list)],
                   ("Configuration", "Value"), (45, 55), f"Apps - {name}", table_numbers)
            if apps["apps"]:
                _table(blocks, [(app_item["identifier"] or NOT_AVAILABLE,
                                 NOT_AVAILABLE if app_item["identifier"] is None else app_item["identifierType"])
                                for app_item in apps["apps"]],
                       ("App Identifier", "Identifier Type"), (70, 30), f"Targeted apps - {name}", table_numbers)
            for title, keys in MAM_GROUPS:
                rows = [(FIELD_LABELS[key], _setting_field(record, key)) for key in keys if key in FIELDS[kind]]
                add_heading(blocks, title, 4)
                _table(blocks, rows, setting_headers, setting_widths, f"{title} - {name}", table_numbers)
            add_heading(blocks, "Conditional Launch", 4)
            launch = []
            for key, action in CONDITIONAL_LAUNCH:
                if key not in FIELDS[kind]:
                    continue
                value = _setting_field(record, key)
                launch.append((FIELD_LABELS[key], value,
                               "Not applicable" if record.get(key) in (None, False) else action or NOT_AVAILABLE))
            _table(blocks, launch, ("Setting", "Value", "Action"), (40, 25, 35), f"Conditional launch - {name}",
                   table_numbers)
        elif kind == "#microsoft.graph.windows10CustomConfiguration":
            add_heading(blocks, "OMA-URI Settings", 4)
            _table(blocks, _oma_rows(record), ("Setting Name", "OMA-URI", "Data Type", "Configured Value"),
                   (24, 38, 13, 25), f"OMA-URI settings - {name}", table_numbers)
        elif kind == "#microsoft.graph.windows10GeneralConfiguration":
            add_heading(blocks, "Configuration Settings", 4)
            _table(blocks, _general_settings(record)[0], setting_headers, setting_widths,
                   f"Configuration settings - {name}", table_numbers)
        elif kind == "#microsoft.graph.macOSCustomConfiguration":
            add_heading(blocks, "Configuration Settings", 4)
            _table(blocks, [(FIELD_LABELS["payloadName"], _setting_field(record, "payloadName")),
                            (FIELD_LABELS["payloadFileName"], _setting_field(record, "payloadFileName")),
                            ("Payload content", OMA_VALUE_STATUS["payload"])],
                   setting_headers, setting_widths, f"Configuration settings - {name}", table_numbers)
        elif record["mapped"]:
            title = "Compliance Settings" if category.key == "intune:device-compliance" else "Configuration Settings"
            add_heading(blocks, title, 4)
            _table(blocks, [(FIELD_LABELS[key], _setting_field(record, key)) for key in FIELDS[kind]],
                   setting_headers, setting_widths, f"{title} - {name}", table_numbers)
        else:
            title = "Compliance Settings" if category.key == "intune:device-compliance" else "Configuration Settings"
            add_heading(blocks, title, 4)
            _table(blocks, [("Settings", "Not available for this policy type")], setting_headers, setting_widths,
                   f"{title} - {name}", table_numbers)
        if "complianceActions" in record:
            add_heading(blocks, "Actions for Noncompliance", 4)
            state = record["complianceActions"]
            if state["actions"]:
                _table(blocks, _compliance_action_rows(state),
                       ("Action", "Grace Period", "Notification Template", "Additional Recipients"), (34, 18, 26, 22),
                       f"Actions for noncompliance - {name}", table_numbers)
                if state["status"] != "captured":
                    blocks.append(ReportParagraph(INCOMPLETE_LIST))
            else:
                _table(blocks, _compliance_action_state_rows(state), ("Configuration", "Value"), (35, 65),
                       f"Actions for noncompliance - {name}", table_numbers)
        add_heading(blocks, "Assignments", 4)
        _table(blocks, _assignment_rows(record["assignments"]), ("Assignment Target", "Group"),
               (40, 60), f"Assignments - {name}", table_numbers)
        # The policy name is bold in its lead-in, as named entities are in the Azure document.
        add_record_introduction(blocks, start, name)


GROUP_RESOLUTION = {"resolved": "Resolved", "not_collected": "Not collected", "permission_denied": "Permission denied",
                    "retrieval_failed": "Retrieval failed", "not_authorized": "Group read scope not in token"}


def _intune_appendix(blocks, service, level, table_numbers):
    """Technical source details kept out of the client-facing policy sections."""
    from m365_final_config_agents import add_heading
    keys = {category.key for category in service.categories}
    unsupported, identifiers, actions, general, details = [], [], [], [], []
    for category in service.categories:
        for _, source in category.results:
            unsupported += [(category.label, item["name"], item["type"].removeprefix("#microsoft.graph."),
                             "Metadata listed; settings not mapped" if item.get("listed")
                             else "Unsupported subtype; not listed") for item in source.get("unsupported", ())]
            for record in source.get("data", ()):
                name = _field(record, "displayName")
                if record["@odata.type"] == "#microsoft.graph.windows10GeneralConfiguration":
                    for value, labels in _general_settings(record)[1].items():
                        general += [(name, value, "; ".join(labels[start:start + GENERAL_CHUNK]))
                                    for start in range(0, len(labels), GENERAL_CHUNK)]
                children = "; ".join(f"{label}: {_status(record[key]['status'])}" for key, label in CHILD_SOURCES
                                     if key in record)
                details.append((name, record["@odata.type"].removeprefix("#microsoft.graph."),
                                _status(record["detailStatus"]) if "detailStatus" in record else "Not applicable",
                                children))
                identifiers += [(name, _target_label(target), target["groupId"],
                                 GROUP_RESOLUTION.get(target.get("groupNameStatus", "not_collected"), "Not collected"))
                                for target in record["assignments"]["targets"] if "groupId" in target]
                actions += [_action_appendix_row(name, action)
                            for action in record.get("complianceActions", {}).get("actions", ())]
    notes = []
    if "intune:device-configuration" in keys:
        notes.append("Device Configuration: Windows custom OMA-URI values are shown only for documented value types "
                     "when bounded and not identified as protected or potentially sensitive; Base64 and XML payloads "
                     "are never displayed, the plain-text value function is not used and protected values are not "
                     "returned in plain text by the source. Windows general configuration always "
                     "shows the password, screen capture and camera settings; other documented v1.0 settings appear in "
                     "the policy section when the returned value differs from an unconfigured profile. The remaining "
                     "returned values (False, 0, empty values and not-configured options, which Graph v1.0 does not "
                     "distinguish from an explicit selection), Null values and settings that were not returned are "
                     "listed below by returned value and are not repeated in the policy section. Object-typed and "
                     "Binary properties and settings documented only "
                     "in beta (for example the preferred Microsoft Entra tenant domain for sign-in) are not collected "
                     "and are not inferred from policy names. macOS custom "
                     "configuration shows the payload name and file name only. Microsoft Edge Settings Catalog "
                     "policies are not collected through the approved Graph v1.0 policy source.")
    if "intune:device-compliance" in keys:
        notes.append("Device Compliance: actions for noncompliance come from the scheduledActionsForRule and "
                     "scheduledActionConfigurations relationships, read through a nested expansion of the documented "
                     "v1.0 compliance policy read, because the direct relationship read returned a routing error in "
                     "the validated tenant. Truncated or continued nested collections are reported as partial, and no "
                     "default action is assumed. The policy section shows the documented Graph meaning of each "
                     "action type; the source action type, grace period in hours, notification template identifier "
                     "(an all-zero nil identifier means no template) and additional recipient group identifiers are "
                     "listed below, without resolving template or group names. Microsoft Learn does not map the "
                     "block action type to the admin center's built-in Mark device noncompliant action, and access "
                     "enforcement depends on Conditional Access.")
    if "intune:app-protection" in keys:
        notes.append("App Protection: Assigned shows the source isAssigned property (deployed to any inclusion "
                     "group), which is not a device or user deployment status, and Apps shows deployedAppCount. "
                     "The targeted app list shows the documented package or bundle identifiers; public and custom "
                     "apps are not distinguished by the source. Device targeting (app management level), management "
                     "type and most conditional launch actions are not documented in Graph v1.0; a conditional "
                     "launch action is shown only where the v1.0 property description documents it. The app "
                     "protection policy summary shows 0 only for a successful empty source and Not available for a "
                     "source that could not be read.")
    notes.append("Assignment group names are read only for group IDs referenced by the captured assignments, with "
                 "one lookup per group, under the delegated Group.ReadBasic.All permission when present in the "
                 "operator's token. Assignment filters and scope tags are documented only in beta and are not "
                 "collected." + (" Group object IDs returned by the assignment source are listed below."
                                 if identifiers else ""))
    add_heading(blocks, "Microsoft Intune Source Details", level)
    blocks.append(ReportParagraph(" ".join(notes), style="Body Text"))
    if details:
        _table(blocks, details, ("Policy Name", "Source Policy Type", "Detailed Policy Read", "Policy Sub-collections"),
               (26, 26, 16, 32), "Intune policy source details", table_numbers, kind="summary")
    if unsupported:
        _table(blocks, unsupported, ("Category", "Returned Policy Name", "Source Policy Type", "Mapping Status"),
               (20, 30, 30, 20), "Unsupported Intune policy records", table_numbers, kind="summary")
    if identifiers:
        _table(blocks, identifiers, ("Policy Name", "Assignment Target", "Group Object ID", "Name Resolution"),
               (30, 16, 34, 20), "Intune assignment group identifiers", table_numbers, kind="summary")
    if general:
        _table(blocks, general, ("Policy Name", "Returned Value", "Settings"), (24, 16, 60),
               "Windows general settings by returned value", table_numbers, kind="summary")
    if actions:
        _table(blocks, actions, ("Policy Name", "Source Action Type", "Grace Period Hours", "Notification Template ID",
                                 "Additional Recipient Groups"),
               (22, 16, 12, 26, 24), "Intune noncompliance action source values", table_numbers, kind="summary")
