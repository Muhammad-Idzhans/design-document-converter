"use client";

import { useCallback, useEffect, useState, useSyncExternalStore, type Key } from "react";
import { Alert, Button, Empty, Input, Spin, Tag, Tooltip, Tree, type TreeDataNode } from "antd";
import { fetchM365Task, stageCEnabled } from "@/lib/m365-stage-c";
import { CheckCircleFilled, FolderOutlined, SearchOutlined, WindowsOutlined } from "@ant-design/icons";
import { ALERT_POLICIES_CATEGORY, DEFENDER_CATEGORIES, ENTRA_CATEGORIES, EntraAuthorizationError, EXCHANGE_CATEGORIES,
  localAlertPolicyCollectionEnabled, PURVIEW_CATEGORIES, PURVIEW_GROUPS,
  PURVIEW_SHARED_GROUP_IDS, purviewSharedGroupKey, getEntraCategories,
  localDefenderEnabled, localDefenderPilotEnabled, localExchangeEnabled, localPurviewPilotEnabled,
  localPurviewReadPilotEnabled, localPurviewTargetedPilotEnabled, localPurviewCollectionEnabled, localTeamsEnabled,
  localPurviewPropertyDiagnosticEnabled, localSharePointEnabled,
  runDefenderAuthorizationPilot, runPurviewImportPilot, stageCExchangeAccess, stageCIntuneAccessToken,
  stageCSharePointAccess, stageCTeamsAccess } from "@/lib/entra-final-config";

const subscribeLocalExchange = () => () => {};
type CategoryAccess = "checking" | "authorized" | "denied" | "unknown" | "unverified" | "unavailable" | "reconnect";
type Preflight = { status: "authorized" | "unverified" | "reconnect"; statuses: Record<string, unknown>; unavailable: string[];
  sharePointCertificateDays?: number };
const entraNode: TreeDataNode = {
  key: "entra", title: "Microsoft Entra ID", icon: <WindowsOutlined style={{ color: "#1677ff" }} />,
  children: ENTRA_CATEGORIES.map(({ id, label }) => ({ key: id, title: label, isLeaf: true,
    checkable: true, icon: <FolderOutlined style={{ color: "#faad14" }} /> })),
};
const exchangeLeaves: TreeDataNode[] = Object.entries(EXCHANGE_CATEGORIES).map(([key, title]) => ({ key, title,
  isLeaf: true, checkable: true, icon: <FolderOutlined style={{ color: "#faad14" }} /> }));
// Alert Policies appears only where its default-off collection switch is on.
const exchangeNode: TreeDataNode = {
  key: "exchange", title: "Microsoft Exchange Online", icon: <WindowsOutlined style={{ color: "#1677ff" }} />,
  children: exchangeLeaves.filter(leaf => leaf.key !== ALERT_POLICIES_CATEGORY),
};
const exchangeAlertNode: TreeDataNode = { ...exchangeNode, children: exchangeLeaves };
const defenderNode: TreeDataNode = {
  key: "defender", title: "Microsoft Defender", icon: <WindowsOutlined style={{ color: "#1677ff" }} />,
  children: Object.entries(DEFENDER_CATEGORIES).map(([key, title]) => ({ key, title, isLeaf: true, checkable: true,
    icon: <FolderOutlined style={{ color: "#faad14" }} /> })),
};
const purviewNode: TreeDataNode = {
  key: "purview", title: "Microsoft Purview", icon: <WindowsOutlined style={{ color: "#1677ff" }} />,
  children: Object.entries(PURVIEW_CATEGORIES).filter(([key]) => key !== "purview:dlp-rules")
    .map(([key, title]) => ({ key, title,
      icon: <FolderOutlined style={{ color: "#faad14" }} />,
      children: (key === "purview:sensitivity-labels" ? PURVIEW_GROUPS[key] : []).map(group => ({
        key: purviewSharedGroupKey(group.id), title: group.title, isLeaf: true,
        icon: <FolderOutlined style={{ color: "#faad14" }} />,
      })),
    })),
};
const intuneNode: TreeDataNode = {
  key: "intune", title: "Microsoft Intune",
  icon: <WindowsOutlined style={{ color: "#1677ff" }} />,
  children: [
    ["intune:device-configuration", "Device Configuration Policy"],
    ["intune:device-compliance", "Device Compliance Policy"],
    ["intune:app-protection", "App Protection Policies"],
  ].map(([key, title]) => ({ key, title, isLeaf: true, checkable: true,
    icon: <FolderOutlined style={{ color: "#faad14" }} /> })),
};
const SHAREPOINT_LEAVES = [
  ["sharepoint:active-sites", "Active Sites"],
  ["sharepoint:deleted-sites", "Deleted Sites"],
  ["sharepoint:sharing", "Sharing Policies"],
  ["sharepoint:access-control", "Access Control Settings"],
];
const sharePointNode: TreeDataNode = {
  key: "sharepoint", title: "SharePoint & OneDrive — Not yet available for live generation",
  icon: <WindowsOutlined style={{ color: "#8c8c8c" }} />, disableCheckbox: true,
  children: SHAREPOINT_LEAVES.map(([key, title]) => ({ key, title: `${title} — Not yet available`, isLeaf: true,
    disableCheckbox: true, icon: <FolderOutlined style={{ color: "#bfbfbf" }} /> })),
};
// Shown only when the default-off local SharePoint collection switch is enabled (2026-12-16); it combines with the other
// services (Stage B, owner-approved 2026-12-16).
const sharePointLiveNode: TreeDataNode = {
  key: "sharepoint", title: "SharePoint & OneDrive",
  icon: <WindowsOutlined style={{ color: "#1677ff" }} />,
  children: SHAREPOINT_LEAVES.map(([key, title]) => ({ key, title, isLeaf: true, checkable: true,
    icon: <FolderOutlined style={{ color: "#faad14" }} /> })),
};
const TEAMS_LEAVES = [
  ["teams:guest-access", "Guest Access"],
  ["teams:external-access", "External Access"],
  ["teams:messaging-policies", "Messaging Policies"],
  ["teams:messaging-settings", "Messaging Settings"],
  ["teams:meeting-policies", "Meeting Policies"],
];
const teamsNode: TreeDataNode = {
  key: "teams", title: "Microsoft Teams — Not yet available for live generation",
  icon: <WindowsOutlined style={{ color: "#8c8c8c" }} />, disableCheckbox: true,
  children: TEAMS_LEAVES.map(([key, title]) => ({ key, title: `${title} — Not yet available`, isLeaf: true,
    disableCheckbox: true, icon: <FolderOutlined style={{ color: "#bfbfbf" }} /> })),
};
// Shown only when the default-off local Teams collection switch is enabled for the controlled token test.
const teamsLiveNode: TreeDataNode = {
  key: "teams", title: "Microsoft Teams",
  icon: <WindowsOutlined style={{ color: "#1677ff" }} />,
  children: TEAMS_LEAVES.map(([key, title]) => ({ key, title, isLeaf: true, checkable: true,
    icon: <FolderOutlined style={{ color: "#faad14" }} /> })),
};

export default function EntraExplorer({ tenant, selected, onSelect }: {
  tenant: string;
  selected: Key[];
  onSelect: (keys: Key[]) => void;
}) {
  const exchangeEnabled = useSyncExternalStore(subscribeLocalExchange, localExchangeEnabled, () => false);
  const defenderEnabled = useSyncExternalStore(subscribeLocalExchange, localDefenderEnabled, () => false);
  const defenderPilotEnabled = useSyncExternalStore(subscribeLocalExchange, localDefenderPilotEnabled, () => false);
  const purviewPilotEnabled = useSyncExternalStore(subscribeLocalExchange, localPurviewPilotEnabled, () => false);
  const purviewReadPilotEnabled = useSyncExternalStore(subscribeLocalExchange, localPurviewReadPilotEnabled, () => false);
  const purviewTargetedPilotEnabled = useSyncExternalStore(subscribeLocalExchange, localPurviewTargetedPilotEnabled, () => false);
  // The structural read pilot is now the shared-panel Purview Property Diagnostic; the old button stays for the other pilots.
  const purviewPropertyDiagnostic = useSyncExternalStore(subscribeLocalExchange, localPurviewPropertyDiagnosticEnabled, () => false);
  const purviewCollectionEnabled = useSyncExternalStore(subscribeLocalExchange, localPurviewCollectionEnabled, () => false);
  const teamsEnabled = useSyncExternalStore(subscribeLocalExchange, localTeamsEnabled, () => false);
  const sharePointEnabled = useSyncExternalStore(subscribeLocalExchange, localSharePointEnabled, () => false);
  const alertPoliciesEnabled = useSyncExternalStore(subscribeLocalExchange, localAlertPolicyCollectionEnabled, () => false);
  const [pilotBusy, setPilotBusy] = useState(false);
  const [pilotResult, setPilotResult] = useState<unknown>(null);
  const [pilotError, setPilotError] = useState("");
  const stageC = stageCEnabled();
  const [access, setAccess] = useState<Preflight | null>(null);
  // Connection-time checks that finish after the main access check: SharePoint & OneDrive, Microsoft Teams and the
  // command-list check of Exchange Online, Defender and Purview.
  const [workloadStatuses, setWorkloadStatuses] = useState<Record<string, unknown>>({});
  const [pending, setPending] = useState<string[]>([]);
  const availability = (key: Key): CategoryAccess => {
    if (!tenant) return "reconnect";
    if (!access) return "checking";
    if (access.status !== "authorized") return access.status;
    const id = String(key);
    const service = id.split(":")[0];
    if (access.unavailable.includes(id) || access.unavailable.includes(service)) return "unavailable";
    if (pending.includes(service)) return "checking";
    const status = workloadStatuses[id] ?? access.statuses[id];
    return status === "authorized" || status === "denied" || status === "unverified" ? status : "unknown";
  };
  const canSelect = (key: Key) => ["authorized", "unknown"].includes(availability(key));
  // The hosted site lists Alert Policies only when its server offers the category.
  const alertPoliciesOffered = alertPoliciesEnabled && (process.env.NODE_ENV === "development"
    || access?.status === "authorized" && !access.unavailable.includes(ALERT_POLICIES_CATEGORY));
  const serviceNodes = [entraNode, alertPoliciesOffered ? exchangeAlertNode : exchangeNode, defenderNode, purviewNode, intuneNode,
    stageC || sharePointEnabled ? sharePointLiveNode : sharePointNode, stageC || teamsEnabled ? teamsLiveNode : teamsNode];
  const nodes = stageC ? serviceNodes.map(service => {
    const children = service.children?.map(category => {
      const disabled = !canSelect(category.key);
      const icon = disabled ? <FolderOutlined style={{ color: "#bfbfbf" }} /> : category.icon;
      return { ...category, icon, disableCheckbox: disabled,
        children: category.children?.map(group => ({ ...group, icon, disableCheckbox: disabled })) };
    });
    const disabled = !children?.some(category => !category.disableCheckbox);
    return { ...service, children, disableCheckbox: disabled,
      icon: disabled ? <WindowsOutlined style={{ color: "#8c8c8c" }} /> : service.icon };
  }) : serviceNodes;
  // Start with all service groups collapsed; checked category state is independent.
  const [expanded, setExpanded] = useState<Key[]>([]);
  const [query, setQuery] = useState("");
  const [error, setError] = useState<{ message: string; requiresInteraction: boolean } | null>(null);
  const [busy, setBusy] = useState(true);

  const connect = useCallback(async (interactive: boolean, signal?: AbortSignal) => {
    try {
      await getEntraCategories(tenant, interactive);
      if (signal?.aborted) return;
      setError(null);
    } catch (cause) {
      if (!signal?.aborted) setError({
        message: cause instanceof Error ? cause.message : "Microsoft 365 authorization failed.",
        requiresInteraction: cause instanceof EntraAuthorizationError && cause.requiresInteraction,
      });
    } finally {
      if (!signal?.aborted) setBusy(false);
    }
  }, [tenant]);

  useEffect(() => {
    const controller = new AbortController();
    if (stageC) {
      if (tenant) {
        const { signal } = controller;
        const denied = (node: TreeDataNode) => Object.fromEntries((node.children ?? []).map(({ key }) => [String(key), "denied"]));
        const settle = (services: string[], statuses: Record<string, unknown>) => {
          if (signal.aborted) return;
          setWorkloadStatuses(current => ({ ...current, ...statuses }));
          setPending(current => current.filter(item => !services.includes(item)));
        };
        setWorkloadStatuses({});
        setPending(["sharepoint", "teams", "exchange", "defender", "purview"]);
        // Silent token checks in this browser. Only Entra's application assignment refusal (AADSTS50105) or the Teams
        // service's own refusal is a denial; anything else leaves the workload to the controlled attempt at Generate.
        void stageCSharePointAccess(tenant).catch(() => "unknown")
          .then(status => settle(["sharepoint"], status === "denied" ? denied(sharePointLiveNode) : {}));
        void stageCTeamsAccess(tenant).then(async result => {
          if (result === "denied") return denied(teamsLiveNode);
          if (!result || signal.aborted) return {};
          const response = await fetchM365Task("/api/m365/entra/access?workload=teams", { signal,
            headers: { "X-M365-Teams-Graph-Token": result.graphToken, "X-M365-Teams-Token": result.teamsToken } });
          const data = response.ok ? await response.json() : null;
          return data?.statuses && typeof data.statuses === "object" ? data.statuses as Record<string, unknown> : {};
        }).catch(() => ({})).then(statuses => settle(["teams"], statuses));
        // The server's answer decides: a missing answer after the check started is a failed verification, never access.
        const unverified = () => Object.fromEntries([exchangeAlertNode, defenderNode, purviewNode]
          .flatMap(node => (node.children ?? []).map(({ key }) => [String(key), "unverified"])));
        void stageCExchangeAccess(tenant).then(async result => {
          if (!result || signal.aborted) return {};
          if (result === "unverified") return unverified();
          const response = await fetchM365Task("/api/m365/entra/access?workload=exchange-family", { method: "POST", signal,
            headers: { ...result.headers, "X-M365-Exchange-Token": result.token } });
          const data = response.ok ? await response.json() : null;
          return data?.statuses && typeof data.statuses === "object" ? data.statuses as Record<string, unknown> : unverified();
        }).catch(unverified).then(statuses => settle(["exchange", "defender", "purview"], statuses));
        void stageCIntuneAccessToken(tenant).catch(() => null).then(intune => fetchM365Task("/api/m365/entra/access",
          { signal, ...(intune ? { headers: { "X-M365-Intune-Token": intune } } : {}) }))
          .then(async response => {
            if (response.status === 401) return { status: "reconnect" as const, statuses: {}, unavailable: [] };
            if (!response.ok) throw new Error("Unable to verify access.");
            const result = await response.json();
            if (!result?.statuses || !Array.isArray(result.unavailable)) throw new Error("Unable to verify access.");
            return { status: "authorized" as const, statuses: result.statuses, unavailable: result.unavailable,
              ...(Number.isSafeInteger(result.sharePointCertificateDays) && { sharePointCertificateDays: result.sharePointCertificateDays }) };
          }).catch(() => ({ status: "unverified" as const, statuses: {}, unavailable: [] })).then(result => {
            if (!controller.signal.aborted) {
              setAccess(result);
              onSelect([]);
            }
          });
      }
      return () => controller.abort();
    }
    void connect(false, controller.signal);
    return () => controller.abort();
  }, [connect, onSelect, stageC, tenant]);

  const term = query.trim().toLowerCase();
  const expandableKeys = nodes.flatMap(service => [String(service.key),
    ...(service.children ?? []).filter(category => category.children?.length).map(category => String(category.key))]);
  const categoryKeys = new Set(nodes.flatMap(({ children = [] }) => children.filter((child) => !child.disableCheckbox).map(({ key }) => key)));
  const categoryCount = serviceNodes.reduce((total, service) =>
    total + (service.children?.filter(category => !category.disableCheckbox).length ?? 0), 0);
  const selectedCategories = new Set(selected.filter((key) => categoryKeys.has(key)));
  const checked: Key[] = [];
  const halfChecked: Key[] = [];
  const selectedShared = PURVIEW_SHARED_GROUP_IDS.filter(id => selected.includes(purviewSharedGroupKey(id)));
  for (const category of categoryKeys) {
    if (!selectedCategories.has(category)) continue;
    if (category !== "purview:sensitivity-labels") { checked.push(category); continue; }
    if (!selectedShared.length || selectedShared.length === PURVIEW_SHARED_GROUP_IDS.length) {
      checked.push(category, ...PURVIEW_SHARED_GROUP_IDS.map(purviewSharedGroupKey));
    } else {
      checked.push(...selectedShared.map(purviewSharedGroupKey));
      halfChecked.push(category);
    }
  }
  // Derive service state from every category, including those hidden by search.
  for (const { key, children = [] } of nodes) {
    const count = children.filter((category) => checked.includes(category.key)).length;
    if (!children.some(category => selectedCategories.has(category.key))) continue;
    if (count === children.filter(category => !category.disableCheckbox).length) checked.push(key);
    else halfChecked.push(key);
  }
  const filterNode = (node: TreeDataNode): TreeDataNode | null => {
    if (!term || String(node.title).toLowerCase().includes(term)) return node;
    const children = (node.children ?? []).map(filterNode).filter((child): child is TreeDataNode => child !== null);
    return children.length ? { ...node, children } : null;
  };
  const visible = nodes.map(filterNode).filter((node): node is TreeDataNode => node !== null);

  return (
    <div className="w-100" style={{ maxWidth: 720 }}>
      <div className="bg-white border rounded shadow-sm overflow-hidden">
        <div className="d-flex flex-wrap align-items-center justify-content-between gap-2 px-4 py-3"
          style={{ borderBottom: "1px solid #f0f0f0", background: "linear-gradient(135deg, #fafbff 0%, #f5f7ff 100%)" }}>
          <div className="d-flex align-items-center gap-2">
            <div className="d-flex align-items-center justify-content-center rounded"
              style={{ width: 36, height: 36, fontSize: 18, color: "#fff",
                background: "linear-gradient(135deg, #1677ff 0%, #4096ff 100%)" }}>
              <WindowsOutlined />
            </div>
            <div>
              <span className="fw-semibold" style={{ fontSize: 14 }}>Microsoft 365 Configurations</span>
              <div className="d-flex align-items-center gap-2 mt-1">
                <Tag color="blue" style={{ margin: 0, fontSize: 11 }}>{categoryCount} Categories</Tag>
                {selectedCategories.size > 0 && <Tag color="green" icon={<CheckCircleFilled />}
                  style={{ margin: 0, fontSize: 11 }}>{selectedCategories.size} selected</Tag>}
              </div>
            </div>
          </div>
          <div className="d-flex gap-2">
            <Button size="small" type="text" style={{ fontSize: 12, color: nodes.length ? "#1677ff" : undefined }}
              disabled={!nodes.length} onClick={() => setExpanded(expandableKeys)}>Expand All</Button>
            <Button size="small" type="text" style={{ fontSize: 12, color: nodes.length ? "#8c8c8c" : undefined }}
              disabled={!nodes.length} onClick={() => setExpanded([])}>Collapse All</Button>
          </div>
        </div>
        <div className="px-4 pt-3 pb-2">
          <Input allowClear prefix={<SearchOutlined style={{ color: "#bfbfbf" }} />}
            disabled={!nodes.length} value={query} style={{ borderRadius: 8 }} placeholder="Search configuration categories..."
            onChange={(event) => {
              const value = event.target.value;
              setQuery(value);
              if (value.trim()) setExpanded(expandableKeys);
            }} />
        </div>
        <div className="px-4 pt-2 pb-4" style={{ maxHeight: 420, overflowY: "auto" }}>
          <div className="text-muted small mb-2">
            Groups under Sensitivity Labels filter all selected Purview categories. Choose a category without a group filter for its full inventory; counts appear after collection.
          </div>
          {(!stageC && busy || stageC && Boolean(tenant) && (availability("defaults") === "checking" || pending.length > 0))
            && <Spin size="small" className="mb-2" />}
          {error && (
            <Alert className="mb-3" type={error.requiresInteraction ? "warning" : "error"} showIcon
              title={error.requiresInteraction ? "Microsoft 365 authorization required" : "Microsoft 365 access failed"}
              description={error.message}
              action={(
                <Button size="small" loading={busy} onClick={() => {
                  setBusy(true);
                  void connect(error.requiresInteraction);
                }}>{error.requiresInteraction ? "Authorize Microsoft 365" : "Retry"}</Button>
              )} />
          )}
          {access?.sharePointCertificateDays && <Alert className="mb-2" type="warning" showIcon
            title={`The SharePoint sign-in certificate of this site expires within ${access.sharePointCertificateDays} day${
              access.sharePointCertificateDays === 1 ? "" : "s"}. Ask the administrator of this site to replace it.`} />}
          {!exchangeEnabled && selected.some(key => String(key).startsWith("exchange:")) &&
            <Alert className="mb-2" type="warning" showIcon title="Exchange Online collection is unavailable here. Use the approved local Windows development runtime." />}
          {!defenderEnabled && selected.some(key => String(key).startsWith("defender:")) &&
            <Alert className="mb-2" type="warning" showIcon title="Microsoft Defender collection is unavailable here. Use the approved local Windows development runtime and collection setting." />}
          {!purviewCollectionEnabled && selected.some(key => String(key).startsWith("purview:")) &&
            <Alert className="mb-2" type="warning" showIcon title="Microsoft Purview collection is unavailable here. Use the approved local Windows development runtime and collection setting." />}
          {visible.length > 0 ? (
            <Tree checkable checkStrictly showIcon selectable={false}
              treeData={visible} expandedKeys={expanded}
              titleRender={node => {
                if (!stageC || !node.disableCheckbox) return node.title as string;
                // Search can hide siblings, so use the complete service to determine denial.
                const service = nodes.find(({ key }) => key === node.key);
                const status = String(node.key).startsWith("purview-group:") ? availability("purview:sensitivity-labels")
                  : availability(node.key);
                const allDenied = service?.children?.length && service.children.every(category => availability(category.key) === "denied");
                const tip = allDenied ? "You do not have access to this service."
                  : !service && status === "denied" ? "You do not have access to this category."
                  : status === "reconnect" ? "Reconnect your Client Tenant Connection."
                  : status === "unavailable" ? "Collection is unavailable for this connection or runtime."
                  : status === "checking" ? "Checking access..." : "Unable to verify access.";
                return <Tooltip title={tip} trigger={["hover", "focus"]}>
                  <span tabIndex={0} aria-label={node.title + ". " + tip} className="text-muted">{node.title as string}</span>
                </Tooltip>;
              }}
              onExpand={setExpanded} checkedKeys={{ checked, halfChecked }}
              onCheck={(_, { node, checked: isChecked }) => {
                const nodeKey = node.key;
                if (typeof nodeKey !== "string") return;
                const service = nodes.find(({ key }) => key === nodeKey);
                if (stageC && node.disableCheckbox) return;
                const next = new Set(selected);
                const sharedKeys = PURVIEW_SHARED_GROUP_IDS.map(purviewSharedGroupKey);
                const sharedGroup = sharedKeys.includes(nodeKey);
                if (service) {
                  for (const category of service.children ?? []) {
                    if (stageC && category.disableCheckbox) continue;
                    if (isChecked) next.add(category.key);
                    else next.delete(category.key);
                  }
                  if (nodeKey === "purview") for (const key of sharedKeys) next.delete(key);
                } else if (nodeKey === "purview:sensitivity-labels") {
                  if (isChecked) next.add(nodeKey);
                  else next.delete(nodeKey);
                  for (const key of sharedKeys) next.delete(key);
                } else if (sharedGroup) {
                  const explicit = sharedKeys.filter(key => next.has(key));
                  const current = new Set(next.has("purview:sensitivity-labels") && !explicit.length
                    ? sharedKeys : explicit);
                  if (isChecked) current.add(nodeKey);
                  else current.delete(nodeKey);
                  for (const key of sharedKeys) next.delete(key);
                  if (current.size) {
                    next.add("purview:sensitivity-labels");
                    if (current.size < sharedKeys.length) for (const key of current) next.add(key);
                  } else next.delete("purview:sensitivity-labels");
                } else {
                  if (isChecked) next.add(nodeKey);
                  else next.delete(nodeKey);
                }
                onSelect([...next]);
              }}
              style={{ fontSize: 13.5 }}
            />
          ) : nodes.length > 0 && <Empty image={Empty.PRESENTED_IMAGE_SIMPLE} style={{ padding: "40px 0" }}
            description={<span className="text-muted" style={{ fontSize: 13 }}>No configuration categories match</span>} />}
        </div>
        {!stageC && (purviewPilotEnabled ? !purviewPropertyDiagnostic : defenderPilotEnabled) && <div className="px-4 pb-4">
          <Button size="small" loading={pilotBusy} onClick={() => {
            setPilotBusy(true);
            setPilotError("");
            setPilotResult(null);
            void (purviewPilotEnabled ? runPurviewImportPilot(tenant) : runDefenderAuthorizationPilot(tenant))
              .then(setPilotResult).catch((cause: unknown) => {
              setPilotError(cause instanceof Error ? cause.message : "The local authorization pilot failed.");
            }).finally(() => setPilotBusy(false));
          }}>{purviewTargetedPilotEnabled ? "Run Purview targeted validation (local dev)"
            : purviewReadPilotEnabled ? "Run Purview structural read pilot (local dev)"
            : purviewPilotEnabled ? "Run Purview import-only pilot (local dev)" : "Run Defender structural read pilot (local dev)"}</Button>
          {pilotError && <Alert className="mt-2" type="error" showIcon title={pilotError} />}
          {pilotResult !== null && <pre className="mt-2 mb-0 small" style={{ whiteSpace: "pre-wrap" }}>
            {JSON.stringify(pilotResult, null, 2)}
          </pre>}
        </div>}
      </div>
    </div>
  );
}
