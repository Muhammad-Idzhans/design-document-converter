/** Fixed, bounded Graph v1.0 reads for Intune. Every forwarded value is projected to a documented allowlist here. */
export const INTUNE_SOURCES = [
  ["intune:device-configuration", "/deviceManagement/deviceConfigurations"],
  ["intune:device-compliance", "/deviceManagement/deviceCompliancePolicies"],
  ["intune:app-protection", "/deviceAppManagement/androidManagedAppProtections"],
  ["intune:app-protection", "/deviceAppManagement/iosManagedAppProtections"],
] as const;
export const INTUNE_CATEGORIES = ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"] as const;
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
// Graph documents policy IDs only as String keys: plain GUIDs and a single-letter prefix form (for example T_<GUID>)
// are accepted. Nothing else is used to build a child path.
const POLICY_ID = /^(?:[A-Za-z]_)?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const SAFE_ID = /^[A-Za-z0-9_-]{1,128}$/;
const ODATA_TYPE = /^#microsoft\.graph\.[A-Za-z0-9]{1,100}$/;
const CONTROL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/;
const MAX_PAGES = 10;
const MAX_POLICIES = 200;
const MAX_ASSIGNMENT_PAGES = 3;
const MAX_RULES = 5;
const MAX_ACTIONS = 50;
// Noncompliance actions come from the nested expansion of the documented compliance policy GET. The documented direct
// navigation read (/{id}/scheduledActionsForRule) returned HTTP 400 "No method match route template" in the approved
// tenant (2026-12-13 diagnostic), while this v1.0 expansion returned the rules and their action configurations.
const ACTION_EXPAND = "?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations)";
const MAX_GROUPS = 100;
const MAX_OMA_SETTINGS = 1000;
const SAFE_VALUE_LENGTH = 1024;
const MAX_RESPONSE = 1024 * 1024;
const MAX_TOTAL = 7 * 1024 * 1024;
const BASE = "https://graph.microsoft.com/v1.0";
const COMPLIANCE_ROOT = "/deviceManagement/deviceCompliancePolicies";
const APP_PROTECTION_ROOTS = new Set(["/deviceAppManagement/androidManagedAppProtections",
  "/deviceAppManagement/iosManagedAppProtections"]);
const DETAIL_TYPES = new Set([
  "#microsoft.graph.androidGeneralDeviceConfiguration", "#microsoft.graph.iosGeneralDeviceConfiguration",
  "#microsoft.graph.windows10CustomConfiguration", "#microsoft.graph.windows10GeneralConfiguration",
  "#microsoft.graph.macOSCustomConfiguration",
  "#microsoft.graph.androidCompliancePolicy", "#microsoft.graph.iosCompliancePolicy",
  "#microsoft.graph.windows10CompliancePolicy", "#microsoft.graph.androidManagedAppProtection",
  "#microsoft.graph.iosManagedAppProtection",
]);
const APP_PROTECTION_TYPES = new Set(["#microsoft.graph.androidManagedAppProtection",
  "#microsoft.graph.iosManagedAppProtection"]);
// Documented Graph v1.0 windows10GeneralConfiguration properties; keep identical to intune_config.py. Object-typed
// and Binary properties are excluded. Settings documented only in beta are not part of v1.0 and are never read.
export const WINDOWS_GENERAL_FIELDS = [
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
  "defenderSignatureUpdateIntervalInHours", "defenderDaysBeforeDeletingQuarantinedMalware", "defenderScanMaxCpu",
  "enterpriseCloudPrintDiscoveryMaxLimit", "lockScreenTimeoutInSeconds", "passwordExpirationDays",
  "passwordMinimumLength", "passwordMinutesOfInactivityBeforeScreenTimeout", "passwordMinimumCharacterSetCount",
  "passwordPreviousPasswordBlockCount", "passwordSignInFailureCountBeforeFactoryReset", "wiFiScanInterval",
  "networkProxyAutomaticConfigurationUrl", "personalizationDesktopImageUrl", "personalizationLockScreenImageUrl",
  "enterpriseCloudPrintDiscoveryEndPoint", "enterpriseCloudPrintOAuthAuthority",
  "enterpriseCloudPrintOAuthClientIdentifier", "enterpriseCloudPrintResourceIdentifier",
  "enterpriseCloudPrintMopriaDiscoveryResourceIdentifier", "edgeEnterpriseModeSiteListLocation", "edgeFirstRunUrl",
  "defenderScheduledQuickScanTime", "defenderScheduledScanTime",
  "bluetoothAllowedServices", "defenderFileExtensionsToExclude", "defenderFilesAndFoldersToExclude",
  "defenderProcessesToExclude", "edgeHomepageUrls",
  "edgeCookiePolicy", "defenderMonitorFileActivity", "defenderCloudBlockLevel", "defenderPromptForSampleSubmission",
  "defenderScanType", "defenderSystemScanSchedule", "passwordRequiredType", "privacyAdvertisingId",
  "appsAllowTrustedAppsSideloading", "developerUnlockSetting", "diagnosticsDataSubmissionMode",
  "windowsSpotlightConfigureOnLockScreen", "startMenuAppListVisibility", "startMenuMode",
  "startMenuPinnedFolderDocuments", "startMenuPinnedFolderDownloads", "startMenuPinnedFolderFileExplorer",
  "startMenuPinnedFolderHomeGroup", "startMenuPinnedFolderMusic", "startMenuPinnedFolderNetwork",
  "startMenuPinnedFolderPersonalFolder", "startMenuPinnedFolderPictures", "startMenuPinnedFolderSettings",
  "startMenuPinnedFolderVideos", "safeSearchFilter",
] as const;
// Free-text properties whose values pass the shared safety rules before they leave this process.
const TEXT_FIELDS = new Set(["networkProxyAutomaticConfigurationUrl", "personalizationDesktopImageUrl",
  "personalizationLockScreenImageUrl", "enterpriseCloudPrintDiscoveryEndPoint", "enterpriseCloudPrintOAuthAuthority",
  "enterpriseCloudPrintOAuthClientIdentifier", "enterpriseCloudPrintResourceIdentifier",
  "enterpriseCloudPrintMopriaDiscoveryResourceIdentifier", "edgeEnterpriseModeSiteListLocation", "edgeFirstRunUrl",
  "defenderScheduledQuickScanTime", "defenderScheduledScanTime", "payloadName", "payloadFileName"]);
const TEXT_LIST_FIELDS = new Set(["bluetoothAllowedServices", "defenderFileExtensionsToExclude",
  "defenderFilesAndFoldersToExclude", "defenderProcessesToExclude", "edgeHomepageUrls"]);
const DOCUMENTED_FIELDS = new Set<string>([
  "id", "@odata.type", "displayName", "description", "createdDateTime", "lastModifiedDateTime", "version",
  "passwordRequired", "passwordMinimumLength", "passwordRequiredType", "screenCaptureBlocked",
  "storageRequireDeviceEncryption", "airDropBlocked", "cameraBlocked", "passcodeRequired",
  "passcodeBlockSimple", "passcodeMinimumLength", "securityBlockJailbrokenDevices",
  "storageRequireEncryption", "osMinimumVersion", "bitLockerEnabled", "secureBootEnabled",
  "requireHealthyDeviceReport", "pinRequired", "dataBackupBlocked", "saveAsBlocked",
  "minimumPinLength", "printBlocked", "deviceComplianceRequired",
  // Documented v1.0 targetedManagedAppProtection, Android and iOS app protection properties.
  "periodOfflineBeforeAccessCheck", "periodOnlineBeforeAccessCheck", "allowedInboundDataTransferSources",
  "allowedOutboundDataTransferDestinations", "organizationalCredentialsRequired",
  "allowedOutboundClipboardSharingLevel", "managedBrowserToOpenLinksRequired", "periodOfflineBeforeWipeIsEnforced",
  "maximumPinRetries", "simplePinBlocked", "pinCharacterSet", "periodBeforePinReset", "allowedDataStorageLocations",
  "contactSyncBlocked", "fingerprintBlocked", "disableAppPinIfDevicePinIsSet", "minimumRequiredOsVersion",
  "minimumWarningOsVersion", "minimumRequiredAppVersion", "minimumWarningAppVersion", "managedBrowser",
  "isAssigned", "deployedAppCount", "disableAppEncryptionIfDeviceEncryptionIsEnabled", "encryptAppData",
  "minimumRequiredPatchVersion", "minimumWarningPatchVersion", "customBrowserPackageId",
  "customBrowserDisplayName", "appDataEncryptionType", "minimumRequiredSdkVersion", "faceIdBlocked",
  "customBrowserProtocol",
  // Documented v1.0 macOSCustomConfiguration metadata; the Binary payload itself is never forwarded.
  "payloadName", "payloadFileName",
  ...WINDOWS_GENERAL_FIELDS,
]);
// Documented v1.0 omaSetting subtypes. Base64 and XML payloads are never forwarded.
const OMA_TYPES = new Set(["#microsoft.graph.omaSettingString", "#microsoft.graph.omaSettingInteger",
  "#microsoft.graph.omaSettingBoolean", "#microsoft.graph.omaSettingFloatingPoint",
  "#microsoft.graph.omaSettingDateTime", "#microsoft.graph.omaSettingStringXml", "#microsoft.graph.omaSettingBase64"]);
const SENSITIVE_NAME = new RegExp("pass(?:word|wd|phrase)|\\bpwd\\b|secret|credential|private ?key|pre-?shared|\\bpsk\\b|"
  + "token|certificate|\\bcert\\b|thumbprint|api ?key|shared ?key|connection ?string|\\bsas\\b|wi-?fi/profile|wlan|"
  + "profilexml|\\beap\\b", "i");
const SENSITIVE_VALUE = new RegExp("-----BEGIN|pass(?:word|wd)\\s*[=:]|\\bpwd\\s*[=:]|secret\\s*[=:]|accountkey\\s*=|"
  + "sharedaccesssignature|[?&]sig=|\\beyJ[A-Za-z0-9_-]{10,}\\.[A-Za-z0-9_-]{10,}|[A-Za-z0-9+/]{200,}={0,2}", "i");
const ISO_DATE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,7})?)?(?:Z|[+-]\d{2}:\d{2})$/;

type Row = Record<string, unknown>;
type Page = { value: Row[]; "@odata.nextLink"?: string };
export type CollectedIntune = { responses: Record<string, Record<string, unknown>>; capturedAt: string };

/** "returned" when a string may be forwarded; otherwise the reason it is withheld (same rules as Python). */
export function textSafety(value: unknown, context = ""): string {
  if (typeof value !== "string" || CONTROL.test(value)) return "invalid";
  if (value && /^\*+$/.test(value)) return "protected";
  if (value.length > SAFE_VALUE_LENGTH) return "long";
  if (SENSITIVE_NAME.test(context) || SENSITIVE_VALUE.test(value) || SENSITIVE_NAME.test(value)) return "sensitive";
  return "returned";
}

function boundedText(value: unknown, limit = 2048): value is string {
  return typeof value === "string" && value.length <= limit && !CONTROL.test(value);
}

function projectOma(settings: unknown): unknown {
  if (settings === null) return null;
  if (!Array.isArray(settings) || settings.length > MAX_OMA_SETTINGS) return { invalid: true };
  return settings.map(raw => {
    const setting = raw && typeof raw === "object" && !Array.isArray(raw) ? raw as Row : {};
    const type = typeof setting["@odata.type"] === "string" && OMA_TYPES.has(setting["@odata.type"])
      ? setting["@odata.type"] : "unverified";
    const row: Row = { "@odata.type": type };
    for (const key of ["displayName", "description", "omaUri"]) {
      if (boundedText(setting[key])) row[key] = setting[key];
    }
    const context = ["displayName", "description", "omaUri"].map(key => String(row[key] ?? "")).join(" ");
    if (!("value" in setting)) { row.valueStatus = "not_returned"; return row; }
    const value = setting.value;
    let status: string;
    if (type === "unverified") status = "unsupported_type";
    else if (type === "#microsoft.graph.omaSettingStringXml" || type === "#microsoft.graph.omaSettingBase64") status = "payload";
    else if (value === null) status = "null";
    else if (type === "#microsoft.graph.omaSettingBoolean") status = typeof value === "boolean" ? "returned" : "invalid";
    else if (type === "#microsoft.graph.omaSettingInteger") {
      status = Number.isInteger(value) && Number(value) >= -(2 ** 31) && Number(value) < 2 ** 31 ? "returned" : "invalid";
    } else if (type === "#microsoft.graph.omaSettingFloatingPoint") {
      status = typeof value === "number" && Number.isFinite(value) ? "returned" : "invalid";
    } else if (type === "#microsoft.graph.omaSettingDateTime") {
      status = typeof value === "string" && ISO_DATE.test(value) ? "returned" : "invalid";
    } else status = textSafety(value, context);
    if (status === "returned") row.value = value; else row.valueStatus = status;
    return row;
  });
}

function projectPolicy(raw: Row): Row {
  const row: Row = {};
  for (const [field, value] of Object.entries(raw)) {
    if (!DOCUMENTED_FIELDS.has(field)) continue;
    if (TEXT_FIELDS.has(field) && typeof value === "string") {
      const status = textSafety(value, field);
      row[field] = status === "returned" ? value : { redacted: status };
    } else if (TEXT_LIST_FIELDS.has(field) && Array.isArray(value)) {
      row[field] = value.length > 200 ? { redacted: "long" }
        : value.some(item => textSafety(item, field) !== "returned") ? { redacted: "sensitive" } : value;
    } else row[field] = value;
  }
  if (raw["@odata.type"] === "#microsoft.graph.windows10CustomConfiguration" && "omaSettings" in raw) {
    row.omaSettings = projectOma(raw.omaSettings);
  }
  return row;
}

// Keeps only the named keys that are present, so a missing property stays distinguishable from null.
const pick = (row: Row, keys: string[]): Row => Object.fromEntries(Object.entries(row).filter(([key]) => keys.includes(key)));
const isObject = (value: unknown): value is Row => !!value && typeof value === "object" && !Array.isArray(value);
const CHILD_PROJECTIONS: Record<string, (row: Row) => Row> = {
  assignments: row => {
    const kept = pick(row, ["id", "@odata.type"]);
    if ("target" in row) {
      kept.target = isObject(row.target) ? pick(row.target, ["@odata.type", "groupId", "targetType", "entraObjectId"])
        : row.target;
    }
    return kept;
  },
  scheduledActionsForRule: row => pick(row, ["id", "ruleName"]),
  scheduledActionConfigurations: row => pick(row,
    ["id", "actionType", "gracePeriodHours", "notificationTemplateId", "notificationMessageCCList"]),
  apps: row => {
    const kept = pick(row, ["id"]);
    if ("mobileAppIdentifier" in row) {
      kept.mobileAppIdentifier = isObject(row.mobileAppIdentifier)
        ? pick(row.mobileAppIdentifier, ["@odata.type", "packageId", "bundleId"]) : row.mobileAppIdentifier;
    }
    return kept;
  },
};

/** Stores the expanded rules and action configurations at the relationship keys the Python adapter validates.
 * Truncated, continued (nested nextLink) or malformed nested collections are marked incomplete, never captured. */
function storeExpandedActions(policyPath: string, record: Row, responses: Record<string, Record<string, unknown>>) {
  const rulesPath = `${policyPath}/scheduledActionsForRule`;
  const rules = record.scheduledActionsForRule;
  if (!Array.isArray(rules)) { responses[rulesPath] = { status: "retrieval_failed" }; return; }
  let incomplete = typeof record["scheduledActionsForRule@odata.nextLink"] === "string" || rules.length > MAX_RULES;
  const kept: Row[] = [];
  const seenRules = new Set<string>();
  for (const rule of rules.slice(0, MAX_RULES)) {
    if (!isObject(rule)) { incomplete = true; continue; }
    if (typeof rule.id === "string") {
      if (seenRules.has(rule.id.toLowerCase())) continue;
      seenRules.add(rule.id.toLowerCase());
    }
    kept.push(CHILD_PROJECTIONS.scheduledActionsForRule(rule));
    // An identifier outside the URL-safe form is not used as a key; the adapter reports that rule as incomplete.
    if (typeof rule.id !== "string" || !SAFE_ID.test(rule.id)) continue;
    const configs = rule.scheduledActionConfigurations;
    // A missing action collection is left unstored (Not collected, so the rule is incomplete); a malformed one failed.
    if (configs === undefined) continue;
    const configsPath = `${rulesPath}/${rule.id}/scheduledActionConfigurations`;
    if (!Array.isArray(configs)) { responses[configsPath] = { status: "retrieval_failed" }; continue; }
    let partial = typeof rule["scheduledActionConfigurations@odata.nextLink"] === "string" || configs.length > MAX_ACTIONS;
    const actions: Row[] = [];
    const seenActions = new Set<string>();
    for (const config of configs.slice(0, MAX_ACTIONS)) {
      if (!isObject(config)) { partial = true; continue; }
      if (typeof config.id === "string") {
        if (seenActions.has(config.id.toLowerCase())) continue;
        seenActions.add(config.id.toLowerCase());
      }
      actions.push(CHILD_PROJECTIONS.scheduledActionConfigurations(config));
    }
    responses[configsPath] = { value: actions, ...(partial && { incomplete: true }) };
  }
  responses[rulesPath] = { value: kept, ...(incomplete && { incomplete: true }) };
}

function nextPath(raw: string, root: string): string {
  const url = new URL(raw, BASE);
  if (url.origin !== "https://graph.microsoft.com" || !url.pathname.startsWith("/v1.0/")
      || url.pathname.slice(5) !== root || url.hash || url.username || url.password
      || url.href.length > 2048 || [...url.searchParams.keys()].some(key => !["$top", "$skiptoken"].includes(key))) {
    throw new Error("Intune pagination left the approved source.");
  }
  return url.pathname.slice(5) + url.search;
}

/** The delegated token was refused by the Intune service itself (HTTP 401). Only fixed fields; never a response body. */
export class IntuneCollectionError extends Error {
  constructor(readonly reason: "token_rejected" | "pagination", readonly httpStatus: number | null) {
    super(reason === "token_rejected" ? "The delegated Intune token was rejected." : "Intune pagination left the approved source.");
  }
}

// Sanitized diagnostics: the fixed category and source, the kind of operation, the HTTP status and a fixed outcome name.
// Never a token, identifier, response body or tenant data.
function logRead(path: string, outcome: string, httpStatus: number | null, facts: Record<string, unknown> = {}) {
  const clean = path.split("?", 1)[0];
  const source = INTUNE_SOURCES.find(([, root]) => clean === root || clean.startsWith(root + "/"));
  const rest = source ? clean.slice(source[1].length) : "";
  const operation = clean.startsWith("/groups/") ? "group" : !source ? "other" : rest === "" ? "list"
    : /\/assignments$/.test(rest) ? "assignments" : /\/apps$/.test(rest) ? "apps" : "detail";
  globalThis.console?.warn?.(`[intune-collect] ${JSON.stringify({ category: source?.[0] ?? (operation === "group" ? "intune:groups" : null),
    source: source ? source[1].split("/").pop() : null, operation, httpStatus, outcome, ...facts })}`);
}

// Facts about a request Microsoft refused, for the log only: Graph's own error code (a short identifier), the challenge
// keyword of the response and, for an HTTP 401, what the token itself carries (audience class, the two Intune scopes and
// its remaining lifetime). Never the token, a message or any identifier. It separates a token problem from a service
// refusal of a token that is valid.
const GRAPH_AUDIENCES = new Set(["https://graph.microsoft.com", "https://graph.microsoft.com/", "00000003-0000-0000-c000-000000000000"]);
async function refusalFacts(response: Response, token?: string): Promise<Record<string, unknown>> {
  const facts: Record<string, unknown> = {};
  try {
    const challenge = response.headers.get("www-authenticate") ?? "";
    const keyword = /\berror="([a-z_]{1,32})"/.exec(challenge)?.[1];
    if (keyword) facts.challenge = keyword;
    if (/\bclaims="/.test(challenge)) facts.claimsChallenge = true;
    const code = (JSON.parse((await response.text()).slice(0, 8192)) as { error?: { code?: unknown } })?.error?.code;
    if (typeof code === "string" && /^[A-Za-z][A-Za-z0-9_.]{0,63}$/.test(code)) facts.errorCode = code;
  } catch { /* The diagnostic never changes the outcome. */ }
  if (token) {
    try {
      const claims = JSON.parse(Buffer.from(token.split(".")[1], "base64url").toString("utf8")) as Row;
      const scopes = tokenScopes(token);
      facts.token = { audience: GRAPH_AUDIENCES.has(String(claims.aud)) ? "graph" : "other",
        configurationScope: scopes.has("DeviceManagementConfiguration.Read.All"),
        appsScope: scopes.has("DeviceManagementApps.Read.All"),
        expiresInSeconds: typeof claims.exp === "number" ? Math.round(claims.exp - Date.now() / 1000) : null };
    } catch { facts.token = "unreadable"; }
  }
  return facts;
}

type ReadBudget = { bytes: number; deadline: number; signal?: AbortSignal };

async function readPage(path: string, token: string, budget: ReadBudget, detail = false):
  Promise<{ page?: Page; record?: Row; status?: string }> {
  for (let attempt = 0; attempt < 2; attempt++) {
    if (budget.signal?.aborted || Date.now() >= budget.deadline) {
      logRead(path, budget.signal?.aborted ? "aborted" : "time_budget", null);
      return { status: "retrieval_failed" };
    }
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), Math.min(15000, budget.deadline - Date.now()));
    try {
      const response = await fetch(BASE + path, { method: "GET", cache: "no-store", redirect: "error",
        headers: { Authorization: `Bearer ${token}`, Accept: "application/json" },
        signal: budget.signal ? AbortSignal.any([budget.signal, controller.signal]) : controller.signal });
      if ((response.status === 429 || response.status >= 500) && attempt === 0) {
        await new Promise(resolve => setTimeout(resolve, 500));
        continue;
      }
      if (response.status === 401) {
        logRead(path, "token_rejected", 401, await refusalFacts(response, token));
        throw new IntuneCollectionError("token_rejected", 401);
      }
      if (response.status === 403) { logRead(path, "permission_denied", 403, await refusalFacts(response)); return { status: "permission_denied" }; }
      if (!response.ok) { logRead(path, "http_error", response.status, await refusalFacts(response)); return { status: "retrieval_failed" }; }
      if (Number(response.headers.get("content-length") || 0) > MAX_RESPONSE) { logRead(path, "too_large", response.status); return { status: "retrieval_failed" }; }
      const reader = response.body?.getReader();
      if (!reader) return { status: "retrieval_failed" };
      const chunks: Uint8Array[] = [];
      let size = 0;
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        size += value.byteLength;
        if (size > MAX_RESPONSE || budget.bytes + size > MAX_TOTAL) {
          await reader.cancel();
          return { status: "retrieval_failed" };
        }
        chunks.push(value);
      }
      budget.bytes += size;
      const data: unknown = JSON.parse(Buffer.concat(chunks).toString("utf8"));
      if (!data || typeof data !== "object" || Array.isArray(data)) return { status: "retrieval_failed" };
      if (detail) {
        const object = data as Row;
        const record = object.value && typeof object.value === "object" && !Array.isArray(object.value)
          ? object.value as Row : object;
        return { record };
      }
      const page = data as Page;
      if (!Array.isArray(page.value) || page.value.length > 100
          || page.value.some(row => !row || typeof row !== "object" || Array.isArray(row))) {
        return { status: "retrieval_failed" };
      }
      if (page["@odata.nextLink"] !== undefined && typeof page["@odata.nextLink"] !== "string") {
        return { status: "retrieval_failed" };
      }
      return { page };
    } catch (error) {
      if (error instanceof IntuneCollectionError) throw error;
      logRead(path, error instanceof SyntaxError ? "unreadable" : error instanceof Error && ["AbortError", "TimeoutError"].includes(error.name)
        ? "timeout" : "network", null);
      return { status: "retrieval_failed" };
    } finally { clearTimeout(timer); }
  }
  return { status: "retrieval_failed" };
}

async function collectPages(root: string, token: string, budget: ReadBudget,
                            responses: Record<string, Record<string, unknown>>, maxPages: number, maxRows: number,
                            projectRow: (row: Row) => Row, top = true) {
  let path = top ? root + "?$top=100" : root;
  const seen = new Set<string>();
  let count = 0;
  for (let index = 0; index < maxPages; index++) {
    // A repeated or foreign continuation is a response-integrity failure: fail closed, with a sanitized diagnostic.
    if (seen.has(path)) { logRead(path, "pagination", null); throw new IntuneCollectionError("pagination", null); }
    seen.add(path);
    const read = await readPage(path, token, budget);
    const key = index === 0 ? root : path;
    if (!read.page) { responses[key] = { status: read.status || "retrieval_failed" }; return; }
    const projected: Page = { value: read.page.value.map(projectRow) };
    if (read.page["@odata.nextLink"]) projected["@odata.nextLink"] = read.page["@odata.nextLink"];
    responses[key] = projected;
    count += read.page.value.length;
    if (count > maxRows) { responses[key] = { status: "partial" }; return; }
    if (!read.page["@odata.nextLink"]) return;
    try {
      path = nextPath(read.page["@odata.nextLink"], root);
    } catch {
      // A continuation outside the approved source is never followed: fail closed.
      logRead(path, "pagination", null);
      throw new IntuneCollectionError("pagination", null);
    }
  }
  // The final stored nextLink remains unresolved; Python marks coverage partial.
}

function rows(responses: Record<string, Record<string, unknown>>, base: string): Row[] {
  return Object.entries(responses).filter(([path, page]) => path.split("?", 1)[0] === base
    && Array.isArray(page.value)).flatMap(([, page]) => page.value as Row[]);
}

/** Delegated scopes in the already-verified token; used only to decide whether group names may be read. */
function tokenScopes(token: string): Set<string> {
  const parts = token.split(".");
  if (parts.length !== 3) return new Set();
  try {
    const claims: unknown = JSON.parse(Buffer.from(parts[1], "base64url").toString("utf8"));
    const scp = claims && typeof claims === "object" ? (claims as Row).scp : undefined;
    return new Set(typeof scp === "string" ? scp.split(/\s+/) : []);
  } catch { return new Set(); }
}

/**
 * The categories whose every root list Microsoft answered with HTTP 403 in this request, for the selector only. A category
 * with any other result (including a 401, which is a token matter) is not a denial. Microsoft authorizes every request.
 */
export function deniedIntuneCategories(responses: Record<string, Record<string, unknown>>, selected: readonly string[]) {
  const checked = INTUNE_CATEGORIES.filter(category => selected.includes(category));
  return { checked, denied: checked.filter(category => INTUNE_SOURCES.filter(([id]) => id === category)
    .every(([, root]) => responses[root]?.status === "permission_denied")) };
}

export async function collectIntune(token: string, selected: readonly string[], capturedAt = new Date().toISOString(),
  signal?: AbortSignal): Promise<CollectedIntune> {
  if (!selected.length || new Set(selected).size !== selected.length
      || selected.some(category => !INTUNE_CATEGORIES.includes(category as typeof INTUNE_CATEGORIES[number]))) {
    throw new Error("Invalid Intune selection.");
  }
  const responses: Record<string, Record<string, unknown>> = {};
  const budget = { bytes: 0, deadline: Date.now() + 120000, signal };
  let childReads = 0;
  for (const [category, root] of INTUNE_SOURCES) {
    if (!selected.includes(category)) continue;
    await collectPages(root, token, budget, responses, MAX_PAGES, MAX_POLICIES, projectPolicy);
    const ids = new Map<string, { id: string; row: Row }>();
    for (const row of rows(responses, root)) {
      if (typeof row.id !== "string" || !POLICY_ID.test(row.id) || typeof row["@odata.type"] !== "string"
          || !ODATA_TYPE.test(row["@odata.type"])) continue;
      if (APP_PROTECTION_ROOTS.has(root) && !APP_PROTECTION_TYPES.has(row["@odata.type"])) continue;
      ids.set(row.id.toLowerCase(), { id: row.id, row });
    }
    for (const { id, row } of ids.values()) {
      if (++childReads > MAX_POLICIES * INTUNE_SOURCES.length) break;
      const mapped = DETAIL_TYPES.has(String(row["@odata.type"]));
      const compliance = root === COMPLIANCE_ROOT;
      // Compliance policies (every subtype) are read once with the nested action expansion.
      let detail: { record?: Row; status?: string } = {};
      if (mapped || compliance) detail = await readPage(`${root}/${id}${compliance ? ACTION_EXPAND : ""}`, token, budget, true);
      if (compliance) {
        if (detail.record && detail.record.id === id && detail.record["@odata.type"] === row["@odata.type"]) {
          storeExpandedActions(`${root}/${id}`, detail.record, responses);
        } else {
          responses[`${root}/${id}/scheduledActionsForRule`] = {
            status: detail.status === "permission_denied" ? "permission_denied" : "retrieval_failed" };
          // Only the expansion may have failed: the settings come from the plain documented read, as before.
          if (mapped && detail.status !== "permission_denied") detail = await readPage(`${root}/${id}`, token, budget, true);
        }
      }
      if (mapped) {
        if (detail.record && detail.record.id === id && detail.record["@odata.type"] === row["@odata.type"]) {
          Object.assign(row, projectPolicy(detail.record));
          row.__detailStatus = "captured";
        } else {
          row.__detailStatus = detail.status || "retrieval_failed";
        }
      }
      // Assignments are a documented relationship of every deviceConfiguration and deviceCompliancePolicy subtype.
      await collectPages(`${root}/${id}/assignments`, token, budget, responses, MAX_ASSIGNMENT_PAGES, MAX_POLICIES,
        CHILD_PROJECTIONS.assignments);
      if (APP_PROTECTION_ROOTS.has(root)) {
        await collectPages(`${root}/${id}/apps`, token, budget, responses, MAX_ASSIGNMENT_PAGES, MAX_POLICIES,
          CHILD_PROJECTIONS.apps, false);
      }
    }
  }
  // Group display names only for group IDs referenced by captured assignments; one read per unique group.
  const groups = new Set<string>();
  for (const [path, page] of Object.entries(responses)) {
    if (!/\/assignments$/.test(path.split("?", 1)[0]) || !Array.isArray(page.value)) continue;
    for (const assignment of page.value as Row[]) {
      const target = assignment.target as Row | undefined;
      if (target && typeof target.groupId === "string" && GUID.test(target.groupId)) groups.add(target.groupId.toLowerCase());
    }
  }
  const canReadGroups = tokenScopes(token).has("Group.ReadBasic.All");
  for (const group of [...groups].slice(0, MAX_GROUPS)) {
    if (!canReadGroups) { responses[`/groups/${group}`] = { status: "not_authorized" }; continue; }
    const read = await readPage(`/groups/${group}?$select=id,displayName`, token, budget, true);
    responses[`/groups/${group}`] = read.record && typeof read.record.id === "string"
      && read.record.id.toLowerCase() === group
      ? { id: read.record.id, ...(typeof read.record.displayName === "string" ? { displayName: read.record.displayName } : {}) }
      : { status: read.status === "permission_denied" ? "permission_denied" : "retrieval_failed" };
  }
  return { responses, capturedAt };
}
