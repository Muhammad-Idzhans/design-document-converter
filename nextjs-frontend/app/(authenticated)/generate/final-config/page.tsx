"use client";
import { beginStageCConnection, finishStageCConnection, revokeStageCConnection,
  stageCEnabled, startStageCGeneration } from "@/lib/m365-stage-c";
import { EventType, type AccountInfo } from "@azure/msal-browser";
import React, { useState, useEffect, useMemo, useRef, useSyncExternalStore } from "react";
import { Tree, Upload, Button, Input, Tag, Empty, Spin, Alert, Modal, Segmented } from "antd";
import {
  PictureOutlined,
  CloudServerOutlined,
  FolderOutlined,
  AppstoreOutlined,
  SearchOutlined,
  CheckCircleFilled,
  LoginOutlined,
  LogoutOutlined,
  SafetyCertificateOutlined,
  ExclamationCircleOutlined,
  FileTextOutlined,
  BankOutlined,
  WindowsOutlined,
} from "@ant-design/icons";
import type { TreeDataNode } from "antd";
import { useSession } from "next-auth/react";
import EntraExplorer from "@/components/tasks/EntraExplorer";
import ProcessingView from "@/components/tasks/ProcessingView";
import IntuneDiagnosticPanel, { alertPolicySummary, groupPropertySummary, purviewPropertySummary } from "@/components/tasks/IntuneDiagnosticPanel";
import { isDefenderCategory, isExchangeCategory, isPurviewCategory, localAlertPolicyDiagnosticEnabled, localDefenderEnabled,
  localGroupPropertyDiagnosticEnabled, runGroupPropertyDiagnostic, localPurviewPropertyDiagnosticEnabled,
  runPurviewPropertyDiagnostic,
  localExchangeEnabled, localPurviewCollectionEnabled, runAlertPolicyDiagnostic, startEntraGeneration,
  ALERT_POLICIES_CATEGORY, localAlertPolicyCollectionEnabled, localSharePointDiagnosticEnabled,
  runSharePointAccessDiagnostic, localSharePointAdminDiagnosticEnabled, runSharePointAdminDiagnostic,
  localSharePointAdminPopupDiagnosticEnabled, runSharePointAdminPopupDiagnostic, localSharePointAdminPopupReadsEnabled,
  runSharePointAdminPopupReads, localSharePointOboDiagnosticEnabled, localSharePointOboReadsEnabled,
  runSharePointOboDiagnostic, localSharePointSiteListValidationEnabled } from "@/lib/entra-final-config";
import { useRouter } from "next/navigation";
import { msalInstance, ARM_SCOPES, ensureMsalInitialized } from "@/lib/msal";

const subscribeCollectionAvailability = () => () => {};
const accountKey = (account: AccountInfo | null) => account
  ? JSON.stringify([account.homeAccountId, account.idTokenClaims?.tid?.toLowerCase(),
    account.idTokenClaims?.oid?.toLowerCase()]) : null;

// Helper to update a specific node in the tree with new children
function updateTreeData(list: TreeDataNode[], key: React.Key, children: TreeDataNode[]): TreeDataNode[] {
  return list.map((node) => {
    if (node.key === key) {
      return { ...node, children };
    }
    if (node.children) {
      return { ...node, children: updateTreeData(node.children, key, children) };
    }
    return node;
  });
}

// Helper to find a specific node in the tree by its key
function findNode(nodes: TreeDataNode[], key: React.Key): TreeDataNode | null {
  for (const node of nodes) {
    if (node.key === key) return node;
    if (node.children) {
      const found = findNode(node.children, key);
      if (found) return found;
    }
  }
  return null;
}

// ─── Helper: count all leaf nodes under a tree ───────────────────────────────
function countLeaves(nodes: TreeDataNode[]): number {
  let count = 0;
  for (const node of nodes) {
    if (node.isLeaf) count++;
    else if (node.children) count += countLeaves(node.children);
  }
  return count;
}

// ─── Helper: filter tree nodes by search query ───────────────────────────────
function filterTree(nodes: TreeDataNode[], query: string): TreeDataNode[] {
  if (!query) return nodes;
  const lower = query.toLowerCase();
  return nodes
    .map((node) => {
      const titleStr = String(node.title).toLowerCase();
      const childMatches = node.children ? filterTree(node.children, query) : [];
      if (titleStr.includes(lower) || childMatches.length > 0) {
        return { ...node, children: childMatches.length > 0 ? childMatches : node.children };
      }
      return null;
    })
    .filter(Boolean) as TreeDataNode[];
}

// ─── Helper: collect all keys for expanding ──────────────────────────────────
function collectAllKeys(nodes: TreeDataNode[]): React.Key[] {
  const keys: React.Key[] = [];
  for (const node of nodes) {
    keys.push(node.key);
    if (node.children) keys.push(...collectAllKeys(node.children));
  }
  return keys;
}

export default function FinalConfigPage() {
  const { data: session, status } = useSession();

  // ─── Azure (client-tenant) connection state via MSAL ───────────────────────
  const [armToken, setArmToken] = useState<string | null>(null);
  const [connectedTenant, setConnectedTenant] = useState<{
    tenantId: string;
    username: string;
  } | null>(null);
  const [connecting, setConnecting] = useState(false);
  const [msalReady, setMsalReady] = useState(false);
  // Guest access: optional client tenant (domain or tenant ID) + the authority used for the current connection
  const [tenantInput, setTenantInput] = useState("");
  const [authority, setAuthority] = useState<string | undefined>(undefined);

  const [treeData, setTreeData] = useState<TreeDataNode[]>([]);
  const [loadingInitial, setLoadingInitial] = useState(false);
  const [loadingTree, setLoadingTree] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const [checkedKeys, setCheckedKeys] = useState<React.Key[]>([]);
  const [expandedKeys, setExpandedKeys] = useState<React.Key[]>([]);
  const [searchQuery, setSearchQuery] = useState("");

  // ─── Active Source: Azure vs Microsoft 365 ────────────────────────────────
  const [activeSource, setActiveSource] = useState<"azure" | "m365">("azure");

  const [checkedM365Keys, setCheckedM365Keys] = useState<React.Key[]>([]);
  const entraExport = useRef<AbortController | null>(null);
  const stageCAccount = useRef<string | null>(null);
  const [stageCConnectionWarning, setStageCConnectionWarning] = useState<string | null>(null);

  const [selectedLogo, setSelectedLogo] = useState<File | null>(null);
  const [logoPreviewUrl, setLogoPreviewUrl] = useState<string | null>(null);
  const [projectTitle, setProjectTitle] = useState("");
  const [clientName, setClientName] = useState("");
  const [isGenerating, setIsGenerating] = useState(false);
  const [m365Collecting, setM365Collecting] = useState(false);

  const subsFetchedRef = useRef(false);
  // Guard: prevents double-fire (React StrictMode / rapid clicks) that causes
  // the "interaction_in_progress" MSAL error.
  const connectingRef = useRef(false);

  const router = useRouter();

  // Switch pill handler: keeps tenant connected, but clears selections from both tabs
  const handleSourceChange = (newSource: "azure" | "m365") => {
    if (newSource === activeSource) return;
    if (entraExport.current) {
      entraExport.current.abort();
      setError(null);
    }
    setCheckedKeys([]);
    setCheckedM365Keys([]);
    setActiveSource(newSource);
  };

  const handleGenerate = async () => {
    if (activeSource === "m365") {
      if (!connectedTenant || !checkedM365Keys.length || !projectTitle || !clientName || entraExport.current) return;
      const controller = new AbortController();
      entraExport.current = controller;
      setIsGenerating(true);
      setError(null);
      setM365Collecting(true);
      try {
        const form = new FormData();
        form.append("projectTitle", projectTitle);
        form.append("clientName", clientName);
        form.append("selected", JSON.stringify(checkedM365Keys));
        if (selectedLogo) form.append("logo", selectedLogo);
        const taskId = await (stageCEnabled() ? startStageCGeneration : startEntraGeneration)(
          connectedTenant.tenantId, form, controller.signal);
        if (!controller.signal.aborted) {
          router.push(`/generate/final-config/tasks/${taskId}/processing`);
        }
      } catch (cause) {
        if (!controller.signal.aborted) {
          setError(cause instanceof Error ? cause.message : "Could not generate the Entra document.");
        }
      } finally {
        entraExport.current = null;
        setIsGenerating(false);
      }
      return;
    }
    const selectedLeaves = checkedKeys.filter((k) => String(k).toLowerCase().startsWith("/subscriptions"));
    if (!armToken || selectedLeaves.length === 0 || !projectTitle || !clientName) return;

    setIsGenerating(true);
    setError(null);
    try {
      // 6.1: get a fresh ARM token (MSAL returns the cached one or refreshes it silently)
      let freshToken = armToken;
      try {
        const account = msalInstance.getActiveAccount();
        if (account) {
          const result = await msalInstance.acquireTokenSilent({
            scopes: ARM_SCOPES,
            account,
            ...(authority ? { authority } : {}),
          });
          freshToken = result.accessToken;
          setArmToken(freshToken);
        }
      } catch {
        throw new Error("Your Azure session has expired. Please disconnect and connect to the client tenant again.");
      }

      const formData = new FormData();
      formData.append("projectTitle", projectTitle);
      formData.append("clientName", clientName);
      formData.append("tenantId", connectedTenant?.tenantId || "");
      formData.append("armToken", freshToken || "");

      formData.append("checkedKeys", JSON.stringify(selectedLeaves));

      if (selectedLogo) {
        formData.append("logo", selectedLogo);
      }

      const res = await fetch(`/api/backend/final-config/generate`, {
        method: "POST",
        body: formData,
      });

      if (!res.ok) {
        const errData = await res.json().catch(() => null);
        const detail = typeof errData?.detail === "string" ? errData.detail : null;
        throw new Error(detail || `Failed to start generation (HTTP ${res.status}).`);
      }

      const data = await res.json();
      if (data.task_id) {
        router.push(`/generate/final-config/tasks/${data.task_id}/processing`);
      }
    } catch (err: any) {
      setError(err.message || "An error occurred starting the generation.");
      setIsGenerating(false);
    }
  };

  const totalResources = useMemo(() => countLeaves(treeData), [treeData]);
  const allKeys = useMemo(() => collectAllKeys(treeData), [treeData]);
  const filteredTreeData = useMemo(() => filterTree(treeData, searchQuery), [treeData, searchQuery]);

  useEffect(() => {
    let mounted = true;
    (async () => {
      try {
        await ensureMsalInitialized();
        // CRITICAL: resolves/clears any leftover interaction flag from a
        // previous interrupted popup (the real cause of interaction_in_progress).
        await msalInstance.handleRedirectPromise();

        // Restore an existing session if the user already connected earlier.
        const accounts = msalInstance.getAllAccounts();
        if (accounts.length > 0 && !stageCEnabled()) {
          msalInstance.setActiveAccount(accounts[0]);
        }
      } catch (e) {
        // handleRedirectPromise can throw if nothing to handle — safe to ignore.
        console.debug("[MSAL init]", e);
      } finally {
        if (mounted) setMsalReady(true);
      }
    })();
    return () => {
      mounted = false;
    };
  }, []);

  useEffect(() => {
    type PilotWindow = Window & { runIntuneReadPilot?: () => Promise<unknown> };
    const pilotWindow = window as PilotWindow;
    if (process.env.NEXT_PUBLIC_INTUNE_READ_PILOT !== "1" || window.location.origin !== "http://localhost:3000" || !connectedTenant) return;
    pilotWindow.runIntuneReadPilot = async () => {
      await ensureMsalInitialized();
      const account = msalInstance.getActiveAccount();
      const selectedOid = account?.idTokenClaims?.oid;
      const selectedTid = account?.idTokenClaims?.tid;
      if (!account || !selectedOid || !selectedTid || selectedTid.toLowerCase() !== connectedTenant.tenantId.toLowerCase()
          || account.username !== connectedTenant.username) {
        return { detail: "The selected Intune account or tenant could not be verified." };
      }
      try {
        const tokenResult = await msalInstance.acquireTokenSilent({
          account,
          authority: `https://login.microsoftonline.com/${connectedTenant.tenantId}`,
          scopes: ["https://graph.microsoft.com/DeviceManagementConfiguration.Read.All",
            "https://graph.microsoft.com/DeviceManagementApps.Read.All"],
          forceRefresh: true,
          storeInCache: { accessToken: false, idToken: false, refreshToken: false },
        });
        if (tokenResult.account?.homeAccountId !== account.homeAccountId
            || tokenResult.tenantId?.toLowerCase() !== connectedTenant.tenantId.toLowerCase()) {
          return { detail: "The delegated Intune token account did not match the selection." };
        }
        const response = await fetch("/api/m365/intune/read-pilot", {
          method: "POST",
          headers: { "Content-Type": "application/json", "X-Intune-Selected-Tenant": connectedTenant.tenantId,
            "X-Intune-Selected-Operator": selectedOid },
          body: JSON.stringify({ tenant: connectedTenant.tenantId, token: tokenResult.accessToken }),
          cache: "no-store",
        });
        return await response.json();
      } catch {
        return { detail: "The selected account could not silently acquire the approved delegated Graph scopes." };
      }
    };
    return () => { delete pilotWindow.runIntuneReadPilot; };
  }, [connectedTenant]);

  // One-shot SharePoint AllSites.Read feasibility diagnostic (2026-12-14): console only, no button, default off.
  useEffect(() => {
    type DiagnosticWindow = Window & { runSharePointAccessDiagnostic?: (adminHost: string) => Promise<unknown> };
    const diagnosticWindow = window as DiagnosticWindow;
    if (!localSharePointDiagnosticEnabled() || !connectedTenant) return;
    diagnosticWindow.runSharePointAccessDiagnostic = async (adminHost: string) => {
      await ensureMsalInitialized();
      return runSharePointAccessDiagnostic(connectedTenant.tenantId, connectedTenant.username, adminHost);
    };
    return () => { delete diagnosticWindow.runSharePointAccessDiagnostic; };
  }, [connectedTenant]);

  // Dedicated privileged SharePoint diagnostic (2026-12-15): console only, no button, default off. The browser never
  // receives the AllSites.FullControl token; Stage B reads need a separate server-only switch.
  useEffect(() => {
    type AdminDiagnosticWindow = Window & { runSharePointAdminDiagnostic?: (adminHost: string) => Promise<unknown> };
    const adminWindow = window as AdminDiagnosticWindow;
    if (!localSharePointAdminDiagnosticEnabled() || !connectedTenant) return;
    adminWindow.runSharePointAdminDiagnostic = async (adminHost: string) => {
      await ensureMsalInitialized();
      return runSharePointAdminDiagnostic(connectedTenant.tenantId, connectedTenant.username, adminHost);
    };
    return () => { delete adminWindow.runSharePointAdminDiagnostic; };
  }, [connectedTenant]);

  // Temporary Stage A popup feasibility diagnostic (2026-12-15): console only, no button, separately enabled, default
  // off, never used by Generate. Called directly (MSAL readiness is awaited inside, after the window has opened), so
  // the window opens within the console command's user activation.
  useEffect(() => {
    type PopupDiagnosticWindow = Window & { runSharePointAdminPopupDiagnostic?: (adminHost: string) => Promise<unknown> };
    const popupDiagnosticWindow = window as PopupDiagnosticWindow;
    if (!localSharePointAdminPopupDiagnosticEnabled() || !connectedTenant) return;
    popupDiagnosticWindow.runSharePointAdminPopupDiagnostic = (adminHost: string) => runSharePointAdminPopupDiagnostic(
      connectedTenant.tenantId, connectedTenant.username, adminHost, ensureMsalInitialized);
    return () => { delete popupDiagnosticWindow.runSharePointAdminPopupDiagnostic; };
  }, [connectedTenant]);

  // Stage B administrative feasibility diagnostic (2026-12-15): console only, no button, default off, never used by
  // Generate. The server enforces its own switches and allows one attempt per server start.
  useEffect(() => {
    type PopupReadsWindow = Window & { runSharePointAdminPopupReads?: (adminHost: string) => Promise<unknown> };
    const popupReadsWindow = window as PopupReadsWindow;
    if (!localSharePointAdminPopupReadsEnabled() || !connectedTenant) return;
    popupReadsWindow.runSharePointAdminPopupReads = (adminHost: string) => runSharePointAdminPopupReads(
      connectedTenant.tenantId, connectedTenant.username, adminHost, ensureMsalInitialized);
    return () => { delete popupReadsWindow.runSharePointAdminPopupReads; };
  }, [connectedTenant]);

  // SharePoint On-Behalf-Of diagnostic (2026-12-16): console only, no button, default off, never used by Generate.
  // The server enforces its own switches; the privileged SharePoint token never reaches the browser.
  useEffect(() => {
    type OboWindow = Window & { runSharePointOboTokenCheck?: (adminHost: string) => Promise<unknown>;
      runSharePointOboReads?: (adminHost: string) => Promise<unknown>;
      runSharePointSiteListValidation?: (adminHost: string) => Promise<unknown> };
    const oboWindow = window as OboWindow;
    if (!localSharePointOboDiagnosticEnabled() || !connectedTenant) return;
    oboWindow.runSharePointOboTokenCheck = async (adminHost: string) => {
      await ensureMsalInitialized();
      return runSharePointOboDiagnostic(connectedTenant.tenantId, connectedTenant.username, adminHost, "token-check");
    };
    if (localSharePointOboReadsEnabled()) {
      oboWindow.runSharePointOboReads = async (adminHost: string) => {
        await ensureMsalInitialized();
        return runSharePointOboDiagnostic(connectedTenant.tenantId, connectedTenant.username, adminHost, "admin-reads");
      };
    }
    // The one-shot hidden site list validation (2026-12-16): console only, its own switches, never used by Generate.
    if (localSharePointSiteListValidationEnabled()) {
      oboWindow.runSharePointSiteListValidation = async (adminHost: string) => {
        await ensureMsalInitialized();
        return runSharePointOboDiagnostic(connectedTenant.tenantId, connectedTenant.username, adminHost,
          "site-list-validation");
      };
    }
    return () => { delete oboWindow.runSharePointOboTokenCheck; delete oboWindow.runSharePointOboReads;
      delete oboWindow.runSharePointSiteListValidation; };
  }, [connectedTenant]);

  // ─── Connect to Client Tenant (MSAL popup, /organizations authority) ───────
  const connectToClientTenant = async () => {
    // Hard guard against concurrent interactions
    if (connectingRef.current) return;
    connectingRef.current = true;

    setError(null);
    setStageCConnectionWarning(null);
    setConnecting(true);
    try {
      await ensureMsalInitialized();

      // Guest access (Scenario 2): sign in to the client's tenant instead of the home tenant.
      // Empty field = same behaviour as before (/organizations -> home tenant).
      const tenant = tenantInput.trim();
      const loginAuthority = tenant ? `https://login.microsoftonline.com/${tenant}` : undefined;
      const authorityOpt = loginAuthority ? { authority: loginAuthority } : {};

      const challenge = stageCEnabled() ? await beginStageCConnection().catch(() => null) : null;
      const nonceOpt = challenge ? { nonce: challenge.nonce } : {};

      // Helper that runs the popup; retries once if MSAL reports a stuck interaction.
      const doLoginPopup = async () => {
        try {
          return await msalInstance.loginPopup({
            scopes: ARM_SCOPES,
            prompt: "select_account",
            ...authorityOpt,
            ...nonceOpt,
          });
        } catch (cause) {
          const e = cause as { errorCode?: string; message?: string } | null;
          const m = String(e?.errorCode || e?.message || cause);
          if (m.includes("interaction_in_progress")) {
            // Clear the stuck state and try one more time.
            await msalInstance.clearCache();
            await new Promise((r) => setTimeout(r, 300));
            return await msalInstance.loginPopup({
              scopes: ARM_SCOPES,
              prompt: "select_account",
              ...authorityOpt,
              ...nonceOpt,
            });
          }
          throw cause;
        }
      };

      const loginResult = await doLoginPopup();

      if (!loginResult.account) {
        throw new Error("No account returned from login.");
      }
      if (!stageCEnabled()) msalInstance.setActiveAccount(loginResult.account);

      // Acquire the ARM token silently for the chosen account/tenant
      const tokenResult = await msalInstance.acquireTokenSilent({
        scopes: ARM_SCOPES,
        account: loginResult.account,
        ...authorityOpt,
      });

      if (stageCEnabled()) {
        // The tenant the user really signed in to. The server checks it against Microsoft's signature and its own list.
        const signedIn = loginResult.tenantId.toLowerCase();
        const verified = challenge && tokenResult.tenantId.toLowerCase() === signedIn
          && tokenResult.account?.homeAccountId === loginResult.account.homeAccountId
          && await finishStageCConnection(loginResult.account, signedIn, loginResult.idToken).catch(() => false);
        if (!verified) {
          setStageCConnectionWarning("Microsoft 365 could not verify this connection. The client tenant may not be enabled here, or its administrator has not approved this application yet. Azure Resources is not affected.");
        }
        stageCAccount.current = accountKey(loginResult.account);
        msalInstance.setActiveAccount(loginResult.account);
      }
      setArmToken(tokenResult.accessToken);
      setAuthority(loginAuthority);
      setConnectedTenant({
        // The token's tenant = the tenant we are really connected to (the client's tenant for guests)
        tenantId: tokenResult.tenantId || loginResult.account.tenantId,
        username: loginResult.account.username,
      });

      // Reset the tree so we freshly load the newly-connected tenant
      subsFetchedRef.current = false;
      setTreeData([]);
      setCheckedKeys([]);
      setExpandedKeys([]);
      setCheckedM365Keys([]);
    } catch (cause) {
      const err = cause as { errorCode?: string; message?: string } | null;
      const msg = String(err?.errorCode || err?.message || cause);
      if (
        msg.includes("AADSTS65001") || // consent required
        msg.includes("AADSTS90094") || // admin consent required
        msg.toLowerCase().includes("admin_consent") ||
        msg.toLowerCase().includes("consent_required")
      ) {
        setError(
          "This client tenant requires an administrator to approve access. " +
          "Please ask the client's Azure administrator to grant admin consent for this application, then try again."
        );
      } else if (
        msg.toLowerCase().includes("user_cancelled") ||
        msg.toLowerCase().includes("popup_window_error")
      ) {
        setError("Sign-in was cancelled or the popup was blocked. Please allow popups and try again.");
      } else if (msg.includes("interaction_in_progress")) {
        setError("A previous sign-in is still finishing. Please refresh the page and try again.");
      } else {
        setError(`Failed to connect to client tenant: ${msg}`);
      }
    } finally {
      setConnecting(false);
      connectingRef.current = false;
    }
  };

  // ─── Disconnect (clear the client-tenant session) ──────────────────────────
  const disconnectClientTenant = async () => {
    entraExport.current?.abort();
    let revoked = true;
    if (stageCEnabled()) {
      stageCAccount.current = null;
      msalInstance.setActiveAccount(null);
      revoked = await revokeStageCConnection().catch(() => false);
    }
    try {
      await msalInstance.clearCache();
    } catch {
      /* non-critical */
    }
    setArmToken(null);
    setConnectedTenant(null);
    setAuthority(undefined);
    setTreeData([]);
    setCheckedKeys([]);
    setExpandedKeys([]);
    setCheckedM365Keys([]);
    subsFetchedRef.current = false;
    setStageCConnectionWarning(null);
    setError(revoked ? null : "The server could not confirm the disconnect. Sign out of Document Generator.");
  };

  useEffect(() => {
    if (!msalReady || !stageCEnabled()) return;
    const callback = msalInstance.addEventCallback(event => {
      if (event.eventType !== EventType.ACTIVE_ACCOUNT_CHANGED || !stageCAccount.current
          || stageCAccount.current === accountKey(msalInstance.getActiveAccount())) return;
      stageCAccount.current = null;
      entraExport.current?.abort();
      setArmToken(null);
      setConnectedTenant(null);
      setAuthority(undefined);
      setTreeData([]);
      setCheckedKeys([]);
      setExpandedKeys([]);
      setCheckedM365Keys([]);
      subsFetchedRef.current = false;
      setStageCConnectionWarning(null);
      setError("The selected account or tenant changed. Reconnect your Client Tenant Connection.");
      void revokeStageCConnection().catch(() => {});
    });
    return () => { if (callback) msalInstance.removeEventCallback(callback); };
  }, [msalReady]);

  // Ask before disconnecting, since it clears the tree and all selections.
  const confirmDisconnect = () => {
    Modal.confirm({
      title: "Disconnect from this tenant?",
      icon: <ExclamationCircleOutlined />,
      content: "Your selected resources will be cleared. You will need to connect again to continue.",
      okText: "Disconnect",
      okType: "danger",
      cancelText: "Cancel",
      onOk: disconnectClientTenant,
    });
  };

  // ─── Fetch subscriptions once we have an ARM token ─────────────────────────
  useEffect(() => {
    if (!armToken) return;
    if (subsFetchedRef.current) return;
    subsFetchedRef.current = true;

    async function fetchSubscriptions() {
      setLoadingInitial(true);
      try {
        const res = await fetch(`/api/backend/azure/subscriptions`, {
          headers: { "X-Azure-Authorization": `Bearer ${armToken}` },
        });
        if (!res.ok) throw new Error(`Failed to fetch subscriptions: ${res.statusText}`);
        const data = await res.json();

        const nodes: TreeDataNode[] = data.map((sub: any) => ({
          title: `${sub.displayName} (${sub.subscriptionId})`,
          key: sub.subscriptionId,
          icon: <CloudServerOutlined style={{ color: "#1677ff" }} />,
          isLeaf: false,
          children: undefined, // forces lazy load on expand
        }));

        setTreeData(nodes);
      } catch (err: any) {
        setError(err.message || "Failed to load subscriptions");
      } finally {
        setLoadingInitial(false);
      }
    }

    fetchSubscriptions();
  }, [armToken]);

  // ─── Lazy Load: Resource Groups & Resources on expand ──────────────────────
  const onLoadData = async (node: any): Promise<React.Key[]> => {
    if (node.children) return []; // already loaded

    const keyParts = String(node.key).split("|");
    const isSubscription = keyParts.length === 1;

    try {
      if (isSubscription) {
        const subId = keyParts[0];
        const res = await fetch(`/api/backend/azure/subscriptions/${subId}/resourcegroups`, {
          headers: { "X-Azure-Authorization": `Bearer ${armToken}` },
        });
        if (!res.ok) throw new Error("Failed to load resource groups");
        const data = await res.json();

        const rgNodes: TreeDataNode[] = data.map((rg: any) => ({
          title: rg.name,
          key: `${subId}|${rg.name}`,
          icon: <FolderOutlined style={{ color: "#722ed1" }} />,
          isLeaf: false,
        }));

        setTreeData((origin) => updateTreeData(origin, node.key, rgNodes.length ? rgNodes : []));
        return rgNodes.map(n => n.key);
      } else if (keyParts.length === 2) {
        const subId = keyParts[0];
        const rgName = keyParts[1];

        const res = await fetch(
          `/api/backend/azure/subscriptions/${subId}/resourcegroups/${encodeURIComponent(rgName)}/resources`,
          { headers: { "X-Azure-Authorization": `Bearer ${armToken}` } }
        );
        if (!res.ok) throw new Error("Failed to load resources");
        const data = await res.json();

        const resourceNodes: TreeDataNode[] = data.map((r: any) => ({
          title: `${r.name} (${r.type.split("/").pop()})`,
          key: r.id, // Full Azure resource ID
          icon: <AppstoreOutlined style={{ color: "#52c41a" }} />,
          isLeaf: true,
        }));

        setTreeData((origin) => updateTreeData(origin, node.key, resourceNodes.length ? resourceNodes : []));
        return resourceNodes.map(n => n.key);
      }
    } catch (err: any) {
      console.error(err);
      setTreeData((origin) => updateTreeData(origin, node.key, []));
    }
    return [];
  };

  // Auto-expand all when searching
  useEffect(() => {
    if (searchQuery) setExpandedKeys(allKeys);
  }, [searchQuery, allKeys]);

  // Logo preview URL lifecycle
  useEffect(() => {
    if (selectedLogo) {
      const objectUrl = URL.createObjectURL(selectedLogo);
      setLogoPreviewUrl(objectUrl);
      return () => URL.revokeObjectURL(objectUrl);
    } else {
      setLogoPreviewUrl(null);
    }
  }, [selectedLogo]);

  const checkedLeafCount = checkedKeys.filter((k) => String(k).toLowerCase().startsWith("/subscriptions")).length;
  // Project details are mandatory before generating
  const projectDetailsFilled = projectTitle.trim() !== "" && clientName.trim() !== "";
  const activeCheckedCount = activeSource === "azure" ? checkedLeafCount
    : checkedM365Keys.filter(key => !String(key).startsWith("purview-group:")).length;
  const exchangeCollectionEnabled = useSyncExternalStore(subscribeCollectionAvailability, localExchangeEnabled, () => false);
  const defenderCollectionEnabled = useSyncExternalStore(subscribeCollectionAvailability, localDefenderEnabled, () => false);
  const purviewCollectionEnabled = useSyncExternalStore(subscribeCollectionAvailability, localPurviewCollectionEnabled, () => false);
  const intunePilotVisible = useSyncExternalStore(subscribeCollectionAvailability,
    () => process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_INTUNE_READ_PILOT === "1"
      && window.location.origin === "http://localhost:3000", () => false);
  const alertPolicyDiagnosticVisible = useSyncExternalStore(subscribeCollectionAvailability,
    localAlertPolicyDiagnosticEnabled, () => false);
  const groupPropertyDiagnosticVisible = useSyncExternalStore(subscribeCollectionAvailability,
    localGroupPropertyDiagnosticEnabled, () => false);
  const purviewPropertyDiagnosticVisible = useSyncExternalStore(subscribeCollectionAvailability,
    localPurviewPropertyDiagnosticEnabled, () => false);
  const alertPolicyCollectionEnabled = useSyncExternalStore(subscribeCollectionAvailability,
    localAlertPolicyCollectionEnabled, () => false);
  const collectionRestriction = activeSource !== "m365" ? null
    : checkedM365Keys.some(isExchangeCategory) && !exchangeCollectionEnabled
      ? "Exchange Online collection requires the approved local Windows development runtime."
    : checkedM365Keys.includes(ALERT_POLICIES_CATEGORY) && !alertPolicyCollectionEnabled
      ? "Alert Policies collection requires the approved local Windows development runtime and collection setting."
    : checkedM365Keys.some(isDefenderCategory) && !defenderCollectionEnabled
      ? "Microsoft Defender collection requires the approved local Windows development runtime and collection setting."
    : checkedM365Keys.some(isPurviewCategory) && !purviewCollectionEnabled
      ? "Microsoft Purview collection requires the approved local Windows development runtime and collection setting."
    : null;
  const canGenerate = activeCheckedCount > 0 && projectDetailsFilled && !collectionRestriction;
  // Show the form sections when the connected tenant has subscriptions for the active source
  const hasSubscriptions = treeData.length > 0;
  const hasActiveSubscriptions = activeSource === "m365" || treeData.length > 0;

  // ─── Recursive Check/Uncheck handler for Subscriptions, RGs & Resources ───
  const handleCheck = async (keys: any, e: any) => {
    const isChecked = e.checked;
    const nodeKey = String(e.node.key);
    const isSubscription = !nodeKey.includes("|") && !nodeKey.toLowerCase().startsWith("/subscriptions");
    const isResourceGroup = nodeKey.includes("|") && !nodeKey.toLowerCase().startsWith("/subscriptions");
    const isResource = nodeKey.toLowerCase().startsWith("/subscriptions");

    // ─── UNCHECK LOGIC ────────────────────────────────────────────────────────
    if (!isChecked) {
      if (isSubscription) {
        const subIdLower = nodeKey.toLowerCase();
        setCheckedKeys((prev) =>
          prev.filter((k) => {
            const kStr = String(k).toLowerCase();
            if (kStr === subIdLower) return false;
            if (kStr.startsWith(`${subIdLower}|`)) return false;
            if (kStr.startsWith(`/subscriptions/${subIdLower}/`)) return false;
            return true;
          })
        );
        return;
      }

      if (isResourceGroup) {
        const [subId, rgName] = nodeKey.split("|");
        const subIdLower = subId.toLowerCase();
        const rgKeyLower = nodeKey.toLowerCase();
        const rgPrefix = `/subscriptions/${subIdLower}/resourcegroups/${rgName.toLowerCase()}/`;
        setCheckedKeys((prev) =>
          prev.filter((k) => {
            const kStr = String(k).toLowerCase();
            if (kStr === subIdLower) return false; // uncheck parent subscription
            if (kStr === rgKeyLower) return false;
            if (kStr.startsWith(rgPrefix)) return false;
            return true;
          })
        );
        return;
      }

      if (isResource) {
        const match = nodeKey.match(/\/subscriptions\/([^/]+)\/resourcegroups\/([^/]+)/i);
        if (match) {
          const subIdLower = match[1].toLowerCase();
          const rgKeyLower = `${match[1]}|${match[2]}`.toLowerCase();
          setCheckedKeys((prev) =>
            prev.filter((k) => {
              const kStr = String(k).toLowerCase();
              if (kStr === nodeKey.toLowerCase()) return false;
              if (kStr === subIdLower) return false;
              if (kStr === rgKeyLower) return false;
              return true;
            })
          );
        } else {
          setCheckedKeys((prev) => prev.filter((k) => String(k).toLowerCase() !== nodeKey.toLowerCase()));
        }
        return;
      }
    }

    // ─── CHECK LOGIC ──────────────────────────────────────────────────────────
    if (isChecked) {
      // 1. Ticking a Subscription
      if (isSubscription) {
        setLoadingTree(true);
        try {
          const subId = nodeKey;
          let currentSubNode = findNode(treeData, subId);
          let rgNodes: TreeDataNode[] = [];

          // 1a. Ensure RGs exist for this subscription
          if (currentSubNode && currentSubNode.children && currentSubNode.children.length > 0) {
            rgNodes = currentSubNode.children;
          } else {
            const res = await fetch(`/api/backend/azure/subscriptions/${subId}/resourcegroups`, {
              headers: { "X-Azure-Authorization": `Bearer ${armToken}` },
            });
            if (res.ok) {
              const data = await res.json();
              rgNodes = data.map((rg: any) => ({
                title: rg.name,
                key: `${subId}|${rg.name}`,
                icon: <FolderOutlined style={{ color: "#722ed1" }} />,
                isLeaf: false,
                children: undefined,
              }));
            }
          }

          // 1b. For every RG, load its resources if not already loaded
          const allRgKeys: React.Key[] = rgNodes.map((rg) => rg.key);
          const allResourceKeys: React.Key[] = [];

          const updatedRgNodes = await Promise.all(
            rgNodes.map(async (rgNode) => {
              if (rgNode.children && rgNode.children.length > 0) {
                rgNode.children.forEach((c) => allResourceKeys.push(c.key));
                return rgNode;
              }

              const [sId, rgName] = String(rgNode.key).split("|");
              try {
                const res = await fetch(
                  `/api/backend/azure/subscriptions/${sId}/resourcegroups/${encodeURIComponent(rgName)}/resources`,
                  { headers: { "X-Azure-Authorization": `Bearer ${armToken}` } }
                );
                if (res.ok) {
                  const data = await res.json();
                  const resourceNodes: TreeDataNode[] = data.map((r: any) => ({
                    title: `${r.name} (${r.type.split("/").pop()})`,
                    key: r.id,
                    icon: <AppstoreOutlined style={{ color: "#52c41a" }} />,
                    isLeaf: true,
                  }));
                  resourceNodes.forEach((r) => allResourceKeys.push(r.key));
                  return { ...rgNode, children: resourceNodes };
                }
              } catch (err) {
                console.error(`Failed to load resources for ${rgName}:`, err);
              }
              return { ...rgNode, children: [] };
            })
          );

          // 1c. Update treeData with the complete hierarchy
          setTreeData((origin) => updateTreeData(origin, subId, updatedRgNodes));

          // 1d. Expand subscription AND all RGs down to the resource level
          setExpandedKeys((prev) => Array.from(new Set([...prev, subId, ...allRgKeys])));

          // 1e. Check subscription, all RGs, and all Resources
          setCheckedKeys((prev) => Array.from(new Set([...prev, subId, ...allRgKeys, ...allResourceKeys])));
        } catch (err) {
          console.error("Error loading subscription resources:", err);
        } finally {
          setLoadingTree(false);
        }
        return;
      }

      // 2. Ticking a Resource Group
      if (isResourceGroup) {
        setLoadingTree(true);
        try {
          const [subId, rgName] = nodeKey.split("|");
          let currentRgNode = findNode(treeData, nodeKey);
          const resourceKeys: React.Key[] = [];

          if (currentRgNode && currentRgNode.children && currentRgNode.children.length > 0) {
            currentRgNode.children.forEach((c) => resourceKeys.push(c.key));
          } else {
            const res = await fetch(
              `/api/backend/azure/subscriptions/${subId}/resourcegroups/${encodeURIComponent(rgName)}/resources`,
              { headers: { "X-Azure-Authorization": `Bearer ${armToken}` } }
            );
            if (res.ok) {
              const data = await res.json();
              const resourceNodes: TreeDataNode[] = data.map((r: any) => ({
                title: `${r.name} (${r.type.split("/").pop()})`,
                key: r.id,
                icon: <AppstoreOutlined style={{ color: "#52c41a" }} />,
                isLeaf: true,
              }));
              resourceNodes.forEach((r) => resourceKeys.push(r.key));
              setTreeData((origin) => updateTreeData(origin, nodeKey, resourceNodes));
            }
          }

          // Expand this RG
          setExpandedKeys((prev) => Array.from(new Set([...prev, nodeKey])));

          // Check this RG and its resources
          setCheckedKeys((prev) => Array.from(new Set([...prev, nodeKey, ...resourceKeys])));
        } catch (err) {
          console.error("Error loading RG resources:", err);
        } finally {
          setLoadingTree(false);
        }
        return;
      }

      // 3. Ticking an individual Resource
      if (isResource) {
        setCheckedKeys((prev) => Array.from(new Set([...prev, nodeKey])));
        return;
      }
    }
  };

  // ─── Gate: must be logged into the app (Enfrasys) first ────────────────────
  const isAuthDisabled = process.env.NEXT_PUBLIC_DISABLE_AUTH === "true";
  const appLoggedIn = isAuthDisabled || (status === "authenticated" && !!session);

  if (activeSource === "m365" && m365Collecting) {
    return <ProcessingView generatorType="final-config" pendingCollection pendingSelection={checkedM365Keys}
      pendingError={error ?? undefined}
      onPendingBack={() => { setM365Collecting(false); setError(null); }} />;
  }

  return (
    <div className="container-fluid bg-light d-flex flex-column flex-grow-1 align-items-center py-4 pb-5">
      {/* ── Title Section ── */}
      <div className="text-center mt-4 mb-4">
        <h2 className="fw-bold mb-2">Generate Final Configuration Document</h2>
        <p className="text-muted mb-0">
          Connect to a client tenant, then select resources to generate the final configuration document.
        </p>
      </div>

      {(error || (activeSource === "m365" && stageCConnectionWarning)) && (
        <Alert
          title="Notice"
          description={error || stageCConnectionWarning}
          type={error ? "error" : "warning"}
          showIcon
          closable
          onClose={() => { if (error) setError(null); else setStageCConnectionWarning(null); }}
          className="mb-4 w-100"
          style={{ maxWidth: "720px" }}
        />
      )}

      {/* ── Client Tenant Connection Section ── */}
      <div className="w-100 mb-4" style={{ maxWidth: "720px" }}>
        <div className="bg-white border rounded p-4 shadow-sm">
          <div className="d-flex align-items-center justify-content-between">
            <div className="d-flex align-items-center">
              <div
                className="rounded d-flex align-items-center justify-content-center me-3"
                style={{
                  width: "48px",
                  height: "48px",
                  fontSize: "22px",
                  color: "#fff",
                  background: connectedTenant
                    ? "linear-gradient(135deg, #52c41a 0%, #73d13d 100%)"
                    : "linear-gradient(135deg, #1677ff 0%, #4096ff 100%)",
                }}
              >
                <SafetyCertificateOutlined />
              </div>
              <div>
                <h6 className="fw-semibold mb-1">Client Tenant Connection</h6>
                {connectedTenant ? (
                  <p className="text-muted small mb-0">
                    Connected as <span className="fw-medium">{connectedTenant.username}</span>
                    <br />
                    Tenant ID: <code style={{ fontSize: "11px" }}>{connectedTenant.tenantId}</code>
                  </p>
                ) : (
                  <p className="text-muted small mb-0">
                    Sign in to the client&apos;s Azure tenant to browse their resources.
                  </p>
                )}
              </div>
            </div>

            {connectedTenant ? (
              <Button icon={<LogoutOutlined />} onClick={confirmDisconnect} danger>
                Disconnect
              </Button>
            ) : (
              <Button
                type="primary"
                icon={<LoginOutlined />}
                loading={connecting}
                disabled={!appLoggedIn || !msalReady}
                onClick={connectToClientTenant}
              >
                Connect to Client Tenant
              </Button>
            )}
          </div>

          {!connectedTenant && (
            <div className="mt-3">
              <label className="form-label text-muted small fw-semibold mb-1">
                Client Tenant <span className="fw-normal">(optional, required for guest access)</span>
              </label>
              <Input
                placeholder="e.g. contoso.com or 00000000-0000-0000-0000-000000000000"
                value={tenantInput}
                onChange={(e) => setTenantInput(e.target.value)}
                allowClear
              />
              <p className="text-muted mt-1 mb-0" style={{ fontSize: "12px" }}>
                Leave empty to use your account&apos;s own tenant. Enter the client&apos;s domain or tenant ID if you were invited as a guest.
              </p>
            </div>
          )}

          {!appLoggedIn && (
            <Alert
              className="mt-3"
              type="warning"
              showIcon
              title="You must be signed in to the application first before connecting to a client tenant."
            />
          )}
        </div>
      </div>

      {/* ── Source Selector Pill UI (only after connected) ── */}
      {connectedTenant && (
        <div className="w-100 d-flex justify-content-center mb-4" style={{ maxWidth: "720px" }}>
          <Segmented
            size="large"
            value={activeSource}
            onChange={(val) => handleSourceChange(val as "azure" | "m365")}
            options={[
              {
                label: <span className="fw-medium px-3">Azure Resources</span>,
                value: "azure",
                icon: <CloudServerOutlined style={{ color: activeSource === "azure" ? "#1677ff" : undefined }} />,
              },
              {
                label: <span className="fw-medium px-3">Microsoft 365</span>,
                value: "m365",
                icon: <WindowsOutlined style={{ color: activeSource === "m365" ? "#0078d4" : undefined }} />,
              },
            ]}
            style={{
              padding: "4px",
              borderRadius: "24px",
              background: "#fff",
              boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
              border: "1px solid #e8e8e8",
            }}
          />
        </div>
      )}

      {/* ── Azure Resource Tree Section (only after connected & activeSource === 'azure') ── */}
      {connectedTenant && activeSource === "azure" && (
        <div className="w-100" style={{ maxWidth: "720px" }}>
          <div className="bg-white border rounded shadow-sm" style={{ overflow: "hidden" }}>
            {/* Tree Header Bar */}
            <div
              className="d-flex align-items-center justify-content-between px-4 py-3"
              style={{
                borderBottom: "1px solid #f0f0f0",
                background: "linear-gradient(135deg, #fafbff 0%, #f5f7ff 100%)",
              }}
            >
              <div className="d-flex align-items-center gap-2">
                <div
                  className="d-flex align-items-center justify-content-center rounded"
                  style={{
                    width: "36px",
                    height: "36px",
                    background: "linear-gradient(135deg, #1677ff 0%, #4096ff 100%)",
                    fontSize: "18px",
                    color: "#fff",
                  }}
                >
                  <CloudServerOutlined />
                </div>
                <div>
                  <span className="fw-semibold" style={{ fontSize: "14px" }}>
                    Azure Resources
                  </span>
                  <div className="d-flex align-items-center gap-2 mt-1">
                    <Tag color="blue" style={{ margin: 0, fontSize: "11px" }}>
                      {treeData.length} Subscriptions
                    </Tag>
                    {checkedLeafCount > 0 && (
                      <Tag color="green" icon={<CheckCircleFilled />} style={{ margin: 0, fontSize: "11px" }}>
                        {checkedLeafCount} {totalResources > 0 ? `/ ${totalResources}` : ""} selected
                      </Tag>
                    )}
                  </div>
                </div>
              </div>

              <div className="d-flex gap-2">
                <Button
                  size="small"
                  type="text"
                  style={{ fontSize: "12px", color: "#1677ff" }}
                  onClick={() => setExpandedKeys(allKeys)}
                >
                  Expand All
                </Button>
                <Button
                  size="small"
                  type="text"
                  style={{ fontSize: "12px", color: "#8c8c8c" }}
                  onClick={() => setExpandedKeys([])}
                >
                  Collapse All
                </Button>
              </div>
            </div>

            {/* Search Bar */}
            <div className="px-4 pt-3 pb-2">
              <Input
                placeholder="Search subscriptions, resource groups, or resources..."
                prefix={<SearchOutlined style={{ color: "#bfbfbf" }} />}
                allowClear
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                style={{ borderRadius: "8px" }}
              />
            </div>

            {/* Tree Component */}
            <div className="px-4 pt-2 pb-4" style={{ maxHeight: "420px", overflowY: "auto" }}>
              {loadingInitial ? (
                <div className="d-flex justify-content-center py-5">
                  <Spin tip="Loading Subscriptions..." size="large" />
                </div>
              ) : filteredTreeData.length > 0 ? (
                <Spin spinning={loadingTree} tip="Loading Azure resources...">
                  <Tree
                    checkable
                    showIcon
                    selectable={false}
                    loadData={onLoadData}
                    treeData={filteredTreeData}
                    checkedKeys={checkedKeys}
                    expandedKeys={expandedKeys}
                    onExpand={(keys) => setExpandedKeys(keys)}
                    onCheck={handleCheck}
                    style={{ fontSize: "13.5px" }}
                  />
                </Spin>
              ) : (
                <Empty
                  image={Empty.PRESENTED_IMAGE_SIMPLE}
                  description={
                    <span className="text-muted" style={{ fontSize: "13px" }}>
                      {searchQuery ? (
                        `No resources match "${searchQuery}"`
                      ) : (
                        <>
                          No subscriptions are available to this account in this tenant.
                          <br />
                          Ask the client to assign the <strong>Reader</strong> role on the subscription or resource groups to be documented, then disconnect and connect again.
                        </>
                      )}
                    </span>
                  }
                  style={{ padding: "40px 0" }}
                />
              )}
            </div>
          </div>
        </div>
      )}

      {connectedTenant && activeSource === "m365" && (
        <EntraExplorer key={`${connectedTenant.tenantId}:${connectedTenant.username}`} tenant={connectedTenant.tenantId}
          selected={checkedM365Keys} onSelect={setCheckedM365Keys} />
      )}
      {connectedTenant && activeSource === "m365" && appLoggedIn && intunePilotVisible &&
        <IntuneDiagnosticPanel key={`${connectedTenant.tenantId}:${connectedTenant.username}`}
          runDiagnostic={() => {
            const pilot = (window as Window & { runIntuneReadPilot?: () => Promise<unknown> }).runIntuneReadPilot;
            return pilot ? pilot() : Promise.resolve({ detail: "The local Intune diagnostic is unavailable." });
          }} />}
      {connectedTenant && activeSource === "m365" && appLoggedIn && alertPolicyDiagnosticVisible &&
        <IntuneDiagnosticPanel key={`alert:${connectedTenant.tenantId}:${connectedTenant.username}`}
          title="Alert Policies Diagnostic" summarize={alertPolicySummary}
          description="Runs the sanitized Get-ProtectionAlert metadata read only when clicked. It does not affect Generate."
          runDiagnostic={() => runAlertPolicyDiagnostic(connectedTenant.tenantId)
            .catch(error => ({ detail: error instanceof Error ? error.message : "The Alert Policies diagnostic failed." }))} />}
      {connectedTenant && activeSource === "m365" && appLoggedIn && groupPropertyDiagnosticVisible &&
        <IntuneDiagnosticPanel key={`groups:${connectedTenant.tenantId}:${connectedTenant.username}`}
          title="Groups Property Diagnostic" summarize={groupPropertySummary}
          description="Runs a sanitized read of group property shapes (at most 200 groups per Exchange command and 25 Graph groups) only when clicked. It returns counts and type names only and does not affect Generate."
          runDiagnostic={() => runGroupPropertyDiagnostic(connectedTenant.tenantId)
            .catch(error => ({ detail: error instanceof Error ? error.message : "The Groups property diagnostic failed." }))} />}
      {connectedTenant && activeSource === "m365" && appLoggedIn && purviewPropertyDiagnosticVisible &&
        <IntuneDiagnosticPanel key={`purview:${connectedTenant.tenantId}:${connectedTenant.username}`}
          title="Purview Property Diagnostic" summarize={purviewPropertySummary}
          description="Runs the sanitized, read-only Purview property read (four Get- commands, at most 2,000 records each) only when clicked. It returns counts, type names and Microsoft schema tokens only and does not affect Generate."
          runDiagnostic={() => runPurviewPropertyDiagnostic(connectedTenant.tenantId)} />}
      {connectedTenant && collectionRestriction && <Alert type="warning" showIcon className="mt-3"
        title="Collection is not available for this selection" description={collectionRestriction}
        style={{ maxWidth: 720 }} />}

      {/* ── Project Details Section (only after connected, with subscriptions) ── */}
      {connectedTenant && hasActiveSubscriptions && (
        <div className="bg-white border rounded p-4 mt-4 shadow-sm w-100" style={{ maxWidth: "720px" }}>
          <div className="d-flex align-items-center mb-3">
            <div
              className="bg-light border rounded d-flex align-items-center justify-content-center me-3"
              style={{ width: "48px", height: "48px", fontSize: "22px" }}
            >
              <FileTextOutlined className="text-secondary" />
            </div>
            <div>
              <h6 className="fw-semibold mb-1">Project Details</h6>
              <p className="text-muted small mb-0">Required &bull; Used in the generated document title page and headers</p>
            </div>
          </div>

          <div className="row g-3 mt-1">
            <div className="col-12 col-md-6">
              <label className="form-label text-muted small fw-semibold mb-1">
                Project Title <span className="text-danger">*</span>
              </label>
              <Input
                size="large"
                placeholder="e.g. Cloud Migration Phase 2"
                value={projectTitle}
                onChange={(e) => setProjectTitle(e.target.value)}
                status={activeCheckedCount > 0 && !projectTitle.trim() ? "error" : undefined}
                prefix={<FileTextOutlined className="text-muted" style={{ marginRight: 4 }} />}
              />
            </div>
            <div className="col-12 col-md-6">
              <label className="form-label text-muted small fw-semibold mb-1">
                Client Company Name <span className="text-danger">*</span>
              </label>
              <Input
                size="large"
                placeholder="e.g. Contoso Ltd"
                value={clientName}
                onChange={(e) => setClientName(e.target.value)}
                status={activeCheckedCount > 0 && !clientName.trim() ? "error" : undefined}
                prefix={<BankOutlined className="text-muted" style={{ marginRight: 4 }} />}
              />
            </div>
          </div>

          <p className="text-muted mt-3 mb-0" style={{ fontSize: "12px" }}>
            These values will appear on the document cover page and headers.
          </p>
        </div>
      )}

      {/* ── Upload Client Logo Section (only after connected, with subscriptions) ── */}
      {connectedTenant && hasActiveSubscriptions && (
        <div className="bg-white border rounded p-4 mt-4 shadow-sm w-100" style={{ maxWidth: "720px" }}>
          <div className="d-flex align-items-center justify-content-between">
            <div className="d-flex align-items-center">
              <div
                className="bg-light border rounded d-flex align-items-center justify-content-center me-3"
                style={{ width: "48px", height: "48px", fontSize: "22px" }}
              >
                <PictureOutlined className="text-secondary" />
              </div>
              <div>
                <h6 className="fw-semibold mb-1">Upload Client Logo</h6>
                <p className="text-muted small mb-0">Optional &bull; png, jpeg, jpg</p>
              </div>
            </div>

            <Upload
              name="logo"
              accept="image/png, image/jpeg, image/jpg"
              showUploadList={false}
              beforeUpload={(file: any) => {
                setSelectedLogo(file);
                return false;
              }}
            >
              <Button size="middle">{selectedLogo ? "Select another logo" : "Select"}</Button>
            </Upload>
          </div>

          {logoPreviewUrl && selectedLogo && (
            <div
              className="mt-4 pt-4 border-top d-flex flex-column align-items-center"
              style={{ animation: "fadeIn 0.3s ease-in-out" }}
            >
              <p
                className="text-muted small mb-3 fw-semibold text-uppercase"
                style={{ letterSpacing: "0.5px" }}
              >
                Logo Preview
              </p>
              <img
                src={logoPreviewUrl}
                alt="Client Logo Preview"
                style={{ maxHeight: "140px", maxWidth: "100%", objectFit: "contain" }}
                className="border rounded p-3 bg-light mb-3 shadow-sm"
              />
              <span className="text-secondary small fw-medium">{selectedLogo.name}</span>
            </div>
          )}
        </div>
      )}

      {/* ── Generate Button (only after connected, with subscriptions) ── */}
      {connectedTenant && hasActiveSubscriptions && (
        <div className="w-100 mt-4 d-flex justify-content-center" style={{ maxWidth: "720px" }}>
          <Button
            type="primary"
            size="large"
            loading={isGenerating}
            disabled={!canGenerate || isGenerating}
            onClick={handleGenerate}
            style={{
              minWidth: "240px",
              height: "48px",
              borderRadius: "8px",
              fontWeight: 600,
              fontSize: "15px",
            }}
          >
            {activeSource === "m365" && isGenerating
              ? checkedM365Keys.some(isExchangeCategory) ? "Collecting Microsoft 365 configurations..."
                : "Collecting Microsoft Entra ID configurations..."
              : activeCheckedCount === 0
              ? (activeSource === "azure" ? "Select resources to generate" : "Select configurations to generate")
              : !projectDetailsFilled
                ? "Fill in project details to generate"
                : `Generate Configuration (${activeCheckedCount} ${activeSource === "azure" ? "resource" : "selection"}${activeCheckedCount > 1 ? "s" : ""})`}
          </Button>
        </div>
      )}
    </div>
  );
}

