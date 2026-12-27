"use client";
import { fetchM365Task } from "@/lib/m365-stage-c";

import React, { useState, useEffect, useMemo } from 'react';
import { Table, Tag, Typography, Dropdown, MenuProps, message, Spin, Modal, Tooltip } from 'antd';
import { EyeOutlined, DownloadOutlined, EllipsisOutlined, DeleteOutlined, ExclamationCircleOutlined } from '@ant-design/icons';
import { useRouter } from 'next/navigation';
import dayjs from 'dayjs';
import { costNote, resolveCost } from '@/lib/cost';
import { parseStoredTimestamp, storedTimestampMs } from '@/lib/timestamps';
import { partialGenerationNotice } from '@/lib/m365-overview-status';
import { mergeHistory } from '@/lib/merge-history';

const { Title, Text } = Typography;

export default function HistoryPage() {
    const router = useRouter();
    const [tasks, setTasks] = useState<any[]>([]);
    const [loading, setLoading] = useState(true);
    const [hidden, setHidden] = useState(0);

    useEffect(() => {
        const fetchData = async () => {
            try {
                const [history, entraHistory] = await Promise.allSettled([
                    fetch('/api/history?active_only=true').then(res => res.json()),
                    fetchM365Task('/api/m365/entra/tasks').then(res => res.ok ? res.json() : null),
                ]);

                const historyData = history.status === "fulfilled" ? history.value : null;
                const entraData = entraHistory.status === "fulfilled" ? entraHistory.value : null;
                const azureTasks = Array.isArray(historyData?.data) ? historyData.data : [];
                const entraTasks = Array.isArray(entraData?.data) ? entraData.data : [];
                setTasks(mergeHistory(azureTasks, entraTasks).filter(t => !t.isDeleted)
                    .sort((a, b) => storedTimestampMs(b.createdAt) - storedTimestampMs(a.createdAt)));
                setHidden(historyData?.hidden || 0);
                if (!historyData?.data) message.error("Failed to load existing document history.");
                if (!entraData?.data && historyData?.signedIn !== false) message.warning("Your own Microsoft 365 documents could not be loaded.");
            } catch (error) {
                console.error("Failed to fetch data:", error);
                message.error("Failed to load history.");
            } finally {
                setLoading(false);
            }
        };

        fetchData();
    }, []);

    const handleDelete = (taskId: string, name?: string) => {
        const isEntra = taskId.startsWith("entra-");
        Modal.confirm({
            title: 'Are you sure you want to delete this document?',
            icon: <ExclamationCircleOutlined />,
            content: <>
                {name && <p className="fw-medium" style={{ overflowWrap: 'anywhere' }}>{name}</p>}
                {isEntra
                    ? 'This removes the document and its generation record from Generation History for everyone. Storage backups may retain a copy under the retention policy.'
                    : 'This will permanently delete the document from cloud storage and remove it from Generation History for everyone. Historical cost and generation metrics will be retained on the dashboard.'}
            </>,
            okText: 'Yes, delete it',
            okType: 'danger',
            cancelText: 'Cancel',
            onOk: async () => {
                try {
                    const id = encodeURIComponent(taskId);
                    const endpoint = isEntra ? `/api/m365/entra/tasks/${id}` : `/api/tasks/${id}`;
                    const response = await (isEntra ? fetchM365Task(endpoint, { method: 'DELETE' })
                        : fetch(endpoint, { method: 'DELETE' }));

                    if (!response.ok) {
                        const body = await response.json().catch(() => null);
                        if (isEntra && body?.detail === "Deletion is pending. Retry from Document History.") {
                            setTasks(prev => prev.map(t => t.taskId === taskId ? { ...t, status: "deleting" } : t));
                        }
                        throw new Error(body?.detail || body?.details?.detail || "Failed to delete document");
                    }

                    setTasks(prev => prev.filter(t => t.taskId !== taskId));
                    message.success('Document deleted successfully');
                } catch (error) {
                    console.error("Delete error:", error);
                    message.error(error instanceof Error ? error.message : 'Failed to delete document');
                }
            }
        });
    };

    // Column definitions for the Ant Design Table
    const columns = [
        {
            title: <span style={{ whiteSpace: 'nowrap' }}>Task ID</span>,
            dataIndex: 'taskId',
            key: 'taskId',
            width: 120,
            render: (text: string) => {
                if (!text) return '-';
                const shortId = text.length > 8 ? `${text.substring(0, 8)}...` : text;
                return (
                    <Tooltip title={text} placement="topLeft">
                        <Text
                            type="secondary"
                            style={{
                                fontSize: '13px',
                                fontFamily: 'SFMono-Regular, Menlo, Monaco, Consolas, monospace',
                                whiteSpace: 'nowrap',
                                cursor: 'default',
                            }}
                        >
                            {shortId}
                        </Text>
                    </Tooltip>
                );
            },
        },
        {
            title: 'Document',
            key: 'document',
            render: (_: any, record: any) => {
                const formattedName = record.generated_filename || "Generated_Design_Document";
                const originalName = record.filename || (record.taskId?.startsWith("entra-") ? formattedName : "Generated_Design_Document");

                return (
                    <div style={{ minWidth: 0, maxWidth: '300px' }}>
                        <Tooltip title={formattedName} placement="topLeft">
                            <div
                                className="fw-medium text-dark"
                                style={{
                                    overflow: 'hidden',
                                    textOverflow: 'ellipsis',
                                    whiteSpace: 'nowrap',
                                    cursor: 'default',
                                }}
                            >
                                {formattedName}
                            </div>
                        </Tooltip>
                        <Tooltip title={originalName} placement="topLeft">
                            <Text
                                type="secondary"
                                style={{
                                    fontSize: '12px',
                                    display: 'block',
                                    overflow: 'hidden',
                                    textOverflow: 'ellipsis',
                                    whiteSpace: 'nowrap',
                                    cursor: 'default',
                                }}
                            >
                                {originalName}
                            </Text>
                        </Tooltip>
                    </div>
                );
            },
        },
        {
            title: <span style={{ whiteSpace: 'nowrap' }}>Type</span>,
            dataIndex: 'documentType',
            key: 'documentType',
            width: 170,
            render: (text: string) => {
                const isFinalConfig = text?.toLowerCase().includes('final');
                const label = isFinalConfig ? 'Final Configuration' : (text || 'Design Document');
                return (
                    <Tag
                        color={isFinalConfig ? 'purple' : 'blue'}
                        style={{
                            borderRadius: '4px',
                            border: 'none',
                            padding: '2px 8px',
                            fontSize: '12px',
                            fontWeight: 500,
                            whiteSpace: 'nowrap',
                        }}
                    >
                        {label}
                    </Tag>
                );
            },
        },
        {
            title: <span style={{ whiteSpace: 'nowrap' }}>Date</span>,
            dataIndex: 'createdAt',
            key: 'date',
            width: 130,
            render: (text: string) => {
                const created = parseStoredTimestamp(text);
                if (!created) return '-';
                return (
                    <div style={{ whiteSpace: 'nowrap' }}>
                        <div className="fw-medium text-dark">{dayjs(created).format('D MMM YYYY')}</div>
                        <Text type="secondary" style={{ fontSize: '12px' }}>{dayjs(created).format('h:mm A')}</Text>
                    </div>
                );
            },
        },
        {
            title: <span style={{ whiteSpace: 'nowrap' }}>Status</span>,
            dataIndex: 'status',
            key: 'status',
            width: 110,
            render: (status: string, record: { taskId?: string; completeness?: unknown; service_failures?: unknown; excluded_categories?: unknown }) => {
                let color = 'default';
                let text = status;
                // Microsoft 365: a document generated without a selected service is never shown as Completed.
                const partial = record.taskId?.startsWith('entra-') && status === 'completed'
                    ? partialGenerationNotice(record.completeness, record.service_failures, record.excluded_categories) : null;
                if (partial) {
                    color = 'warning';
                    text = 'Partially completed';
                } else if (status === 'completed') {
                    color = 'success';
                    text = 'Completed';
                } else if (status === 'failed') {
                    color = 'error';
                    text = 'Failed';
                } else if (status === 'saving' || status === 'deleting') {
                    color = 'warning';
                    text = status === 'saving' ? 'Save pending' : 'Deletion pending';
                } else if (status === 'processing_upload') {
                    color = 'processing';
                    text = 'In review';
                }
                const tag = (
                    <Tag
                        color={color}
                        style={{
                            borderRadius: '4px',
                            border: 'none',
                            padding: '2px 8px',
                            whiteSpace: 'nowrap',
                            fontWeight: 500,
                        }}
                    >
                        {text}
                    </Tag>
                );
                return partial ? <Tooltip title={partial}>{tag}</Tooltip> : tag;
            },
        },
        {
            title: <span style={{ whiteSpace: 'nowrap' }}>Cost</span>,
            key: 'cost',
            width: 140,
            align: 'right' as const,
            render: (_: any, record: any) => {
                const cost = resolveCost(record);
                if (!cost) return <Tooltip title={costNote(record)}><span>{['completed', 'failed'].includes(record.status) ? 'Unavailable' : '-'}</span></Tooltip>;

                return (
                    <Tooltip
                        title={costNote(record)}
                    >
                        <div style={{ whiteSpace: 'nowrap', cursor: 'help' }}>
                            <Text className="fw-medium">
                                RM{cost.costMyr.toFixed(2)}{' '}
                                <Text type="secondary" style={{ fontSize: '13px' }}>
                                    (${cost.costUsd.toFixed(2)})
                                </Text>
                            </Text>
                        </div>
                    </Tooltip>
                );
            },
        },
        {
            title: '',
            key: 'action',
            render: (_: any, record: any) => {
                const isEntra = record.taskId?.startsWith("entra-");
                // The user's own Microsoft 365 documents do not have these fields.
                const closed = record.can_open === false;
                if (isEntra && record.status === "deleting") {
                    return <button type="button" className="btn btn-link" onClick={() => handleDelete(record.taskId, record.generated_filename)}>
                        Retry deletion
                    </button>;
                }
                const items: MenuProps['items'] = [
                    {
                        key: 'view',
                        label: isEntra && record.status === 'saving' ? 'Recover Save' : 'View Document',
                        disabled: closed,
                        title: closed ? 'There is no finished document to open.' : undefined,
                        icon: <EyeOutlined />,
                        onClick: () => router.push(`/history/${record.taskId}`)
                    },
                    {
                        key: 'download',
                        label: 'Download Document',
                        disabled: closed || (isEntra && record.status !== 'completed'),
                        icon: <DownloadOutlined />,
                        onClick: async () => {
                            try {
                                const docName = record.generated_filename || "Generated_Design_Document";
                                const filename = encodeURIComponent(docName);
                                const response = await (isEntra
                                    ? fetchM365Task(`/api/m365/entra/tasks/${encodeURIComponent(record.taskId)}?document=true&filename=${filename}`)
                                    : fetch(`/api/backend/download/${record.taskId}?filename=${filename}`));

                                if (!response.ok) throw new Error("Download failed");

                                const blob = await response.blob();
                                const url = window.URL.createObjectURL(blob);
                                const a = document.createElement("a");
                                a.href = url;
                                a.download = `${docName}.docx`;
                                document.body.appendChild(a);
                                a.click();
                                a.remove();
                                window.URL.revokeObjectURL(url);
                            } catch (error) {
                                console.error("Download Error:", error);
                                message.error("Failed to download document.");
                            }
                        }
                    },
                    {
                        type: 'divider'
                    },
                    {
                        key: 'delete',
                        label: 'Delete Document',
                        disabled: record.can_delete === false || (isEntra && record.status !== 'completed'),
                        title: record.can_delete === false ? 'This entry has no recorded environment, so it cannot be deleted.' : undefined,
                        icon: <DeleteOutlined />,
                        danger: true,
                        onClick: () => handleDelete(record.taskId || record.id, record.generated_filename || record.filename)
                    }
                ];

                return (
                    <Dropdown menu={{ items }} trigger={['click']} placement="bottomRight">
                        <div style={{ cursor: 'pointer', padding: '4px 8px' }}>
                            <EllipsisOutlined style={{ fontSize: '18px', color: '#555' }} />
                        </div>
                    </Dropdown>
                );
            },
            width: 50,
            align: 'center' as const,
        }
    ];

    return (
        <div className="container-fluid bg-light d-flex flex-column flex-grow-1 py-4 pb-5">
            <div className="container animate__animated animate__fadeIn w-100" style={{ maxWidth: '1200px' }}>
                <div className="mt-3 mb-4">
                    <h2 className="fw-bold mb-2">Generation History</h2>
                    <p className="text-muted mb-0">
                        View all past generated documents and their associated AI pricing.
                    </p>
                    {hidden > 0 && <p className="text-muted small mb-0">
                        {hidden} older {hidden === 1 ? "document is" : "documents are"} kept but not shown, because the environment is not recorded clearly.
                    </p>}
                </div>

                <div className="bg-white rounded shadow-sm border p-4">
                    {loading ? (
                        <div className="d-flex justify-content-center py-5">
                            <Spin size="large" />
                        </div>
                    ) : (
                        <Table
                            columns={columns}
                            dataSource={tasks}
                            rowKey="taskId"
                            pagination={{ pageSize: 10, showSizeChanger: false }}
                            className="custom-table"
                            rowClassName={() => 'align-middle'}
                            scroll={{ x: 'max-content' }}
                        />
                    )}
                </div>
            </div>
        </div>
    );
}
