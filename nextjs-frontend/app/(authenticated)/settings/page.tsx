"use client";

import React, { useState, useEffect, useRef } from 'react';
import { Card, Input, Button, Divider, Form, message, Row, Col, Typography, Space } from 'antd';
import {
    DollarOutlined,
    SyncOutlined,
    RobotOutlined,
    EyeOutlined,
    CloudServerOutlined,
    SaveOutlined,
    ExportOutlined,
    LockOutlined
} from '@ant-design/icons';

const { Title, Text } = Typography;

const CurrencyInput = ({ value, onChange, prefix, addonBefore }: { value?: any, onChange?: (val: number) => void, prefix?: React.ReactNode, addonBefore?: React.ReactNode }) => {
    const displayValue = value !== undefined && value !== null ? Number(value).toFixed(2) : "";

    const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const digitsOnly = e.target.value.replace(/\D/g, '');
        if (digitsOnly === "") {
            onChange?.(0);
            return;
        }
        const numericValue = parseInt(digitsOnly, 10) / 100;
        onChange?.(numericValue);
    };

    return (
        <Input
            size="large"
            addonBefore={addonBefore}
            prefix={prefix}
            value={displayValue}
            onChange={handleChange}
            inputMode="numeric"
            style={{ borderRadius: "8px" }}
        />
    );
};

type Rates = { input: number; cached_input: number; cache_write: number; output: number };
type ConfiguredModel = {
    deployment: string | null; model: string | null; version: string | null; deployment_type: string | null;
    region: string | null; reported_model: string | null; used_for: string[]; price_source: 'settings' | 'model' | 'none';
    rates: { short: Rates; long?: Rates } | null; valid_until: string | null;
};
type ModelConfiguration = {
    models: ConfiguredModel[]; settings_found: boolean; settings_rates: { llm: boolean; vision: boolean };
    prices_verified: string | null; long_context_prompt_tokens: number; not_priced: string[];
    content_understanding: { contextualization_per_1m_tokens: number | null; models: Record<string, Partial<Rates>> };
};

const DEFAULT_VALUES = { exchangeRate: 4.45, visionInput: 2.50, visionOutput: 10.00, llmInput: 2.00, llmCompletion: 8.00,
    contentUnderstanding: 5.00 };
const PER_MILLION = "(per 1M tokens)";

/** A price the backend owns, in the same box as the editable ones. It has no form name, so it is never saved. */
const PriceBox = ({ label, value }: { label: string; value?: number | null }) => (
    <Col xs={24} sm={12}>
        <Form.Item label={<span className="text-muted">{label}</span>}>
            <Input
                size="large"
                aria-label={label}
                prefix={<span className="text-muted">$</span>}
                suffix={<LockOutlined className="text-muted d-none d-sm-inline-flex" title="Set in the backend" />}
                value={typeof value === 'number'
                    ? value.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 6 }) : "-"}
                readOnly
                disabled={false}
                style={{ borderRadius: "8px", backgroundColor: "#f5f5f5", cursor: "default" }}
            />
        </Form.Item>
    </Col>
);

/** What does not fit the two main price boxes. Closed by default to keep the page simple. */
const ModelDetails = ({ item, longTokens }: { item: ConfiguredModel; longTokens: number }) => {
    const rates = item.price_source === 'model' ? item.rates : null;
    return (
        <details className="mb-3">
            <summary className="text-muted small">
                {rates ? 'Cached input, cache write and long-context prices' : 'Model details'}
            </summary>
            <div className="text-muted small my-3">
                {[item.deployment && `Deployment: ${item.deployment}`, item.version && `Version: ${item.version}`, item.deployment_type,
                    item.reported_model && `Last reported by Azure: ${item.reported_model}`, `Used for: ${item.used_for.join(', ')}`]
                    .filter(Boolean).join(' • ')}
            </div>
            {rates && (
                <Row gutter={24}>
                    <PriceBox label={`Cached Input Price ${PER_MILLION}`} value={rates.short.cached_input} />
                    <PriceBox label={`Cache Write Price ${PER_MILLION}`} value={rates.short.cache_write} />
                </Row>
            )}
            {rates && (
                <div className="text-muted small mb-3">
                    {rates.long
                        ? `For a request with more than ${longTokens.toLocaleString('en-US')} input tokens:`
                        : 'No price is confirmed for very long requests.'}
                </div>
            )}
            {rates?.long && (
                <Row gutter={24}>
                    <PriceBox label={`Long Input Price ${PER_MILLION}`} value={rates.long.input} />
                    <PriceBox label={`Long Output Price ${PER_MILLION}`} value={rates.long.output} />
                    <PriceBox label={`Long Cached Input Price ${PER_MILLION}`} value={rates.long.cached_input} />
                    <PriceBox label={`Long Cache Write Price ${PER_MILLION}`} value={rates.long.cache_write} />
                </Row>
            )}
        </details>
    );
};

type Kind = 'vision' | 'llm';
const KINDS = {
    vision: { title: 'Vision Model', icon: <EyeOutlined className="me-2 text-info" />, input: 'visionInput', output: 'visionOutput', outputLabel: 'Output' },
    llm: { title: 'LLM Model', icon: <RobotOutlined className="me-2 text-warning" />, input: 'llmInput', output: 'llmCompletion', outputLabel: 'Completion' },
};
// The backend names the steps that use a model. Image analysis is the only one that needs a vision model.
const modelsFor = (configuration: ModelConfiguration, kind: Kind) => configuration.models.filter(item =>
    item.used_for.some(use => /image analysis/i.test(use) === (kind === 'vision')));

/** The sections of one kind: one for each model, and one for all models that the editable rates apply to. */
const ModelSections = ({ configuration, kind }: { configuration: ModelConfiguration; kind: Kind }) => {
    const { title, icon, input, output, outputLabel } = KINDS[kind];
    const models = modelsFor(configuration, kind);
    const sections = [
        ...(configuration.settings_rates[kind] ? [{ editable: true, items: models.filter(item => item.price_source === 'settings') }] : []),
        ...models.filter(item => item.price_source !== 'settings').map(item => ({ editable: false, items: [item] })),
    ];
    return sections.map(({ editable, items }, index) => (
        <div key={items[0]?.deployment ?? 'unknown'}>
            {(index > 0 || kind === 'llm') && <Divider dashed style={{ margin: '8px 0 24px 0' }} />}
            <Text strong className="d-flex align-items-center mb-3" style={{ fontSize: "15px", color: "#2c3e50" }}>
                {icon} {title}{items.length > 0 && ` (${items.map(item => item.model ?? item.deployment ?? 'not reported yet').join(', ')})`}
            </Text>
            {editable && (
                <Row gutter={24}>
                    <Col xs={24} sm={12}>
                        <Form.Item label={<span className="text-muted">Input Price {PER_MILLION}</span>} name={input}>
                            <CurrencyInput prefix={<span className="text-muted">$</span>} />
                        </Form.Item>
                    </Col>
                    <Col xs={24} sm={12}>
                        <Form.Item label={<span className="text-muted">{outputLabel} Price {PER_MILLION}</span>} name={output}>
                            <CurrencyInput prefix={<span className="text-muted">$</span>} />
                        </Form.Item>
                    </Col>
                </Row>
            )}
            {items.map(item => (
                <React.Fragment key={item.deployment ?? 'unknown'}>
                    {item.price_source === 'model' && item.rates && (
                        <Row gutter={24}>
                            <PriceBox label={`Input Price ${PER_MILLION}`} value={item.rates.short.input} />
                            <PriceBox label={`${outputLabel} Price ${PER_MILLION}`} value={item.rates.short.output} />
                        </Row>
                    )}
                    {item.price_source === 'none' && (
                        <div className="text-danger small mb-3">
                            No confirmed price. The cost of documents that use this model is shown as unavailable.
                        </div>
                    )}
                    {item.valid_until && <div className="text-muted small mb-3">This price ends on {item.valid_until}.</div>}
                    {/* Once for a model that has both sections */}
                    {(kind === 'llm' || !modelsFor(configuration, 'llm').includes(item)) && (
                        <ModelDetails item={item} longTokens={configuration.long_context_prompt_tokens} />
                    )}
                </React.Fragment>
            ))}
        </div>
    ));
};

export default function SettingsPage() {
    const [loadingRates, setLoadingRates] = useState(false);
    const [saving, setSaving] = useState(false);
    const [isDirty, setIsDirty] = useState(false);
    const [lastUpdated, setLastUpdated] = useState<string>("");
    const [source, setSource] = useState<string>("");
    const [loadFailed, setLoadFailed] = useState(false);
    const [readOnly, setReadOnly] = useState(false);
    const [signedOut, setSignedOut] = useState(false);
    const [configuration, setConfiguration] = useState<ModelConfiguration | null>(null);
    const [configurationFailed, setConfigurationFailed] = useState(false);
    const savedValues = useRef<Record<string, unknown>>(DEFAULT_VALUES);
    const [form] = Form.useForm();

    // The values "Discard Changes" returns to: always the last ones loaded or saved.
    const applySaved = (data: Record<string, any>) => {
        savedValues.current = Object.fromEntries(Object.keys(DEFAULT_VALUES).map(field =>
            [field, data[field] ?? DEFAULT_VALUES[field as keyof typeof DEFAULT_VALUES]]));
        form.setFieldsValue(savedValues.current);
        setIsDirty(false);
        setLastUpdated(data.lastUpdated || "");
    };

    useEffect(() => {
        fetch('/api/settings/models')
            .then(async res => res.ok ? setConfiguration(await res.json()) : setConfigurationFailed(true))
            .catch(() => setConfigurationFailed(true));

        // Fetch settings on mount
        fetch('/api/settings')
            .then(res => res.json())
            .then(data => {
                if (data.error) throw new Error(data.error);
                applySaved(data);
                setSource(data.source || "");
                setReadOnly(data.canSave === false || data.signedIn === false);
                setSignedOut(data.canSave !== false && data.signedIn === false);
            })
            .catch(err => {
                // Saving now could replace the stored values with defaults, so it stays disabled.
                console.error("Failed to load settings", err);
                setLoadFailed(true);
            });
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [form]);

    const handleFetchRates = async () => {
        setLoadingRates(true);
        try {
            const response = await fetch('https://open.er-api.com/v6/latest/USD');
            if (!response.ok) throw new Error('Failed to fetch');
            const data = await response.json();
            
            if (data?.result === 'success' && Number(data.rates?.MYR) > 0) {
                // Two decimals, as the field shows, so that the saved rate is the one on the page.
                const liveRate = Math.round(data.rates.MYR * 100) / 100;
                form.setFieldsValue({ exchangeRate: liveRate });
                setIsDirty(true);
                message.success(`Live exchange rate fetched: 1 USD = RM ${liveRate.toFixed(2)}`);
            } else {
                throw new Error('MYR rate not found');
            }
        } catch (error) {
            console.error("Fetch rate error:", error);
            message.error("Failed to fetch live exchange rate.");
        } finally {
            setLoadingRates(false);
        }
    };

    const handleSave = async (values: any) => {
        setSaving(true);
        try {
            const res = await fetch('/api/settings', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(values)
            });
            const data = await res.json();
            if (data.success) {
                message.success("Settings saved successfully!");
                applySaved(data.settings);
                setSource("saved");
            } else {
                message.error(data.error || "Failed to save settings.");
            }
        } catch (error) {
            console.error("Save error:", error);
            message.error("An error occurred while saving.");
        } finally {
            setSaving(false);
        }
    };

    const [visionModels, llmModels] = configuration ? [modelsFor(configuration, 'vision'), modelsFor(configuration, 'llm')] : [[], []];
    const sameModel = visionModels.length === 1 && llmModels.length === 1 && visionModels[0] === llmModels[0];
    const service = configuration?.content_understanding;
    const serviceModels = Object.entries(service?.models ?? {});

    const notice = loadFailed ? "The saved settings could not be loaded. Reload the page before making changes."
        : signedOut ? "Sign in to change these settings."
        : readOnly ? "These settings are shared with Production, so they are read-only here."
        : source === "shared" ? "These are the shared settings. Saving creates separate settings for this environment."
        : source === "defaults" ? "No settings are saved yet. These are the default values."
        : configuration && !configuration.settings_found ? "The backend cannot read the saved settings and is using its built-in rates."
        : "";

    return (
        <div className="container-fluid bg-light d-flex flex-column flex-grow-1 py-4 pb-5">
            <div className="container animate__animated animate__fadeIn w-100" style={{ maxWidth: '1200px' }}>
                <div className="mt-3 mb-4 d-flex justify-content-between align-items-end flex-wrap gap-2">
                    <div>
                        <h2 className="fw-bold mb-2">Settings & Configurations</h2>
                        <p className="text-muted mb-0">
                            Manage application parameters, AI model pricing, and conversion rates.
                        </p>
                    </div>
                    {lastUpdated && (
                        <div className="text-muted small">
                            Last updated: <span className="fw-medium">{lastUpdated}</span>
                        </div>
                    )}
                </div>

                <Form
                    form={form}
                    layout="vertical"
                    disabled={readOnly}
                    onFinish={handleSave}
                    onValuesChange={() => setIsDirty(true)}
                    initialValues={DEFAULT_VALUES}
                >
                    {notice && <p className="text-muted small">{notice}</p>}
                    {/* Currency Conversion Section */}
                    <Card
                        className="mb-4 shadow-sm border-0 settings-card"
                        title={
                            <span className="fw-semibold d-flex align-items-center" style={{ fontSize: "16px" }}>
                                <div className="bg-primary bg-opacity-10 text-primary p-2 rounded me-3 d-flex">
                                    <DollarOutlined />
                                </div>
                                Currency Conversion
                            </span>
                        }
                        styles={{ header: { borderBottom: '1px solid #f0f0f0', padding: "16px 24px" }, body: { padding: "24px" } }}
                    >
                        <Row align="bottom" gutter={16}>
                            <Col xs={24} sm={16}>
                                <Form.Item
                                    label={<span className="fw-medium">USD to MYR Exchange Rate</span>}
                                    name="exchangeRate"
                                    tooltip="Used for documents generated from now on. The cost of existing documents does not change."
                                    className="mb-0"
                                >
                                    <CurrencyInput
                                        addonBefore={<span className="fw-medium px-2" style={{ color: "#555", whiteSpace: "nowrap" }}>1 US Dollar =</span>}
                                        prefix={<span className="text-muted fw-medium me-1">RM</span>}
                                    />
                                </Form.Item>
                            </Col>
                            <Col xs={24} sm={8}>
                                <Button
                                    type="dashed"
                                    size="large"
                                    icon={<SyncOutlined spin={loadingRates} />}
                                    onClick={handleFetchRates}
                                    block
                                    className="mt-3 mt-sm-0"
                                    style={{ borderRadius: "8px", borderColor: "#1677ff", color: "#1677ff" }}
                                >
                                    Auto Fetch Live Rate
                                </Button>
                            </Col>
                        </Row>
                        <div className="text-muted small mt-2">
                            Live rates by <a href="https://www.exchangerate-api.com" target="_blank" rel="noopener noreferrer">Exchange Rate API</a>
                        </div>
                    </Card>

                    {/* AI Model Pricing Section */}
                    <Card
                        className="mb-4 shadow-sm border-0 settings-card"
                        title={
                            <span className="fw-semibold d-flex align-items-center" style={{ fontSize: "16px" }}>
                                <div className="bg-success bg-opacity-10 text-success p-2 rounded me-3 d-flex">
                                    <RobotOutlined />
                                </div>
                                AI Model Pricing (USD)
                            </span>
                        }
                        extra={
                            <a
                                href="https://azure.microsoft.com/en-us/pricing/details/azure-openai/"
                                target="_blank"
                                rel="noopener noreferrer"
                                className="text-decoration-none d-flex align-items-center small"
                            >
                                <span className="me-1">Official Pricing</span> <ExportOutlined />
                            </a>
                        }
                        styles={{ header: { borderBottom: '1px solid #f0f0f0', padding: "16px 24px" }, body: { padding: "24px" } }}
                    >
                        {!configuration && (
                            <Text type="secondary">
                                {configurationFailed ? "The models and prices could not be read from the backend." : "Loading the configured models..."}
                            </Text>
                        )}
                        {configuration && (
                            <>
                                <ModelSections configuration={configuration} kind="vision" />
                                <ModelSections configuration={configuration} kind="llm" />
                                <div className="text-muted small">
                                    {sameModel && 'Vision and LLM use the same model. '}
                                    Models are set in the backend.
                                    {configuration.prices_verified && ` Prices checked on ${configuration.prices_verified}.`}
                                    {configuration.not_priced.length > 0 && ` Not included in costs: ${configuration.not_priced.join(', ')}.`}
                                </div>
                            </>
                        )}
                    </Card>

                    {/* Azure Service Pricing Section */}
                    <Card
                        className="mb-4 shadow-sm border-0 settings-card"
                        title={
                            <span className="fw-semibold d-flex align-items-center" style={{ fontSize: "16px" }}>
                                <div className="bg-info bg-opacity-10 text-info p-2 rounded me-3 d-flex">
                                    <CloudServerOutlined />
                                </div>
                                Azure Service Pricing (USD)
                            </span>
                        }
                        extra={
                            <a
                                href="https://azure.microsoft.com/en-us/pricing/details/content-understanding/?msockid=1b3ed87184dd64901c70ce4f854965a6"
                                target="_blank"
                                rel="noopener noreferrer"
                                className="text-decoration-none d-flex align-items-center small"
                            >
                                <span className="me-1">Official Pricing</span> <ExportOutlined />
                            </a>
                        }
                        styles={{ header: { borderBottom: '1px solid #f0f0f0', padding: "16px 24px" }, body: { padding: "24px" } }}
                    >
                        <Row gutter={16}>
                            <Col xs={24} md={12}>
                                <Form.Item
                                    label={<span className="fw-medium">Content Understanding (per 1k pages)</span>}
                                    name="contentUnderstanding"
                                    className="mb-0"
                                >
                                    <CurrencyInput prefix={<span className="text-muted fw-medium me-1">$</span>} />
                                </Form.Item>
                            </Col>
                            <Col xs={24} md={12} className="d-flex align-items-center">
                                <Text type="secondary" className="mt-3 mt-md-0 ms-0 ms-md-2" style={{ fontSize: '13px', lineHeight: "1.5" }}>
                                    Base extraction cost applied by the Azure AI Content Understanding service per 1,000 pages processed.
                                </Text>
                            </Col>
                        </Row>
                        {service && (serviceModels.length > 0 || typeof service.contextualization_per_1m_tokens === 'number') && (
                            <details className="mt-3">
                                <summary className="text-muted small">
                                    Also billed by this service: {[...serviceModels.map(([name]) => name), 'contextualization'].join(', ')}
                                </summary>
                                <div className="text-muted small my-3">Included in costs when Azure reports them.</div>
                                <Row gutter={24}>
                                    {serviceModels.map(([name, rates]) => (
                                        <React.Fragment key={name}>
                                            <PriceBox label={`${name} Input Price ${PER_MILLION}`} value={rates.input} />
                                            <PriceBox label={`${name} Output Price ${PER_MILLION}`} value={rates.output} />
                                            <PriceBox label={`${name} Cached Input Price ${PER_MILLION}`} value={rates.cached_input} />
                                        </React.Fragment>
                                    ))}
                                    <PriceBox label={`Contextualization Price ${PER_MILLION}`} value={service.contextualization_per_1m_tokens} />
                                </Row>
                            </details>
                        )}
                    </Card>

                    {/* Submit Actions */}
                    <div className="d-flex justify-content-end mb-5 mt-4">
                        <Button
                            type="primary"
                            danger
                            size="large"
                            className="me-3 border-0 shadow-sm"
                            style={{ borderRadius: "8px" }}
                            disabled={!isDirty}
                            onClick={() => {
                                form.setFieldsValue(savedValues.current);
                                setIsDirty(false);
                            }}
                        >
                            Discard Changes
                        </Button>
                        <Button
                            type="primary"
                            size="large"
                            htmlType="submit"
                            icon={<SaveOutlined />}
                            loading={saving}
                            disabled={!isDirty || loadFailed || readOnly}
                            style={{ borderRadius: "8px", padding: "0 32px" }}
                        >
                            Save Settings
                        </Button>
                    </div>
                </Form>
            </div>
        </div>
    );
}
