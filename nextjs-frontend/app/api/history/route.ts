import { NextResponse } from 'next/server';
import type { NextRequest } from 'next/server';
import { CosmosClient } from '@azure/cosmos';
import { pageRefusal, requestOwner } from '@/lib/api-auth';
import { documentEnvironment, m365RecordHere, recordEnvironment } from '@/lib/document-environment';

// Initialize Cosmos DB Client
const endpoint = process.env.COSMOS_DB_URI || "";
const key = process.env.COSMOS_DB_KEY || "";
const databaseId = process.env.COSMOS_DB_DATABASE || "design-doc-generator";
const containerId = process.env.COSMOS_DB_TASKS_CONTAINER || "tasks";

let client: CosmosClient | null = null;
if (endpoint && key) {
    client = new CosmosClient({ endpoint, key });
}

export const dynamic = 'force-dynamic';

const M365_TYPE = "Microsoft 365 Final Configuration";

export async function GET(request: NextRequest) {
    const refusal = pageRefusal(request);
    if (refusal) return refusal;

    if (!client) {
        return NextResponse.json({ error: "Cosmos DB is not configured." }, { status: 500 });
    }

    try {
        const { searchParams } = new URL(request.url);
        const activeOnly = searchParams.get('active_only') === 'true';

        const database = client.database(databaseId);
        const container = database.container(containerId);

        let query = "SELECT c.id, c.taskId, c.filename, c.generated_filename, c.documentType, c.createdAt, c.status, c.cost_metrics, c.cost_summary, c.cost_lock_skipped, c.blobPath, c.storage, c.isDeleted, c.deletedAt, c.owner, c.environment, c.state, c.serviceFailures FROM c";
        // Microsoft 365 records: the saved ones and those whose deletion was interrupted, so it can be finished. Everything else that carries their mark is left out.
        query += " WHERE ((c.documentType = @entraType AND c.state IN ('saved', 'deleting')) OR (NOT IS_DEFINED(c.documentType) OR c.documentType != @entraType)"
            + " AND NOT STARTSWITH(c.id, @entraPrefix, true)"
            + " AND (NOT IS_STRING(c.taskId) OR NOT STARTSWITH(c.taskId, @entraPrefix, true))"
            + " AND (NOT IS_STRING(c.blobPath) OR NOT STARTSWITH(c.blobPath, @entraBlobPrefix)))";
        if (activeOnly) {
            query += " AND (NOT IS_DEFINED(c.isDeleted) OR c.isDeleted = false)";
        }
        query += " ORDER BY c.createdAt DESC";

        const [here, { resources: items }] = await Promise.all([documentEnvironment(request.signal), container.items.query({
            query,
            parameters: [
                { name: "@entraType", value: M365_TYPE },
                { name: "@entraPrefix", value: "entra-" },
                { name: "@entraBlobPrefix", value: "entra-history/" },
            ],
        }).fetchAll()]);
        if (!here) {
            // Without it, documents of the other environment could be listed.
            return NextResponse.json({ error: "The document list could not be confirmed with the backend." }, { status: 503 });
        }

        // Everyone sees every finished or failed document of this environment, with or without a recorded creator, and may open
        // the finished ones and delete each of them. The backend decides again on every request; these fields only tell the page which actions to offer.
        // The creator's identifier stays on the server, in the form the backend stores it.
        const { owner: requester, signedIn } = await requestOwner(request);
        const user = encodeURIComponent(requester);
        // Records whose stored facts about the environment are missing or contradict each other. They are counted, not named.
        let hidden = 0;
        const data = items.flatMap(({ owner, environment, state, serviceFailures, ...item }) => {
            if (item.documentType === M365_TYPE) {
                // Everyone sees, opens and deletes the saved Microsoft 365 documents. One that still has to be saved is listed
                // only for its creator, by /api/m365/entra/tasks. The client's tenant and the collected scope stay on the server.
                return (state === "saved" || state === "deleting") && m365RecordHere(here, { environment, storage: item.storage }) ? [{
                    id: item.id, taskId: item.taskId, documentType: item.documentType, createdAt: item.createdAt,
                    status: state === "saved" ? "completed" : "deleting",
                    ...(Array.isArray(serviceFailures) && serviceFailures.length && { completeness: "partial" }),
                    filename: item.filename, generated_filename: item.generated_filename,
                    cost_metrics: item.cost_metrics, cost_summary: item.cost_summary, can_open: state === "saved", can_delete: true }] : [];
            }
            const place = recordEnvironment(here, item.taskId ?? item.id, { environment, storage: item.storage });
            if (place === "elsewhere") return [];
            // A generation that failed before the environment was recorded has no file and says nowhere where it ran. It is
            // listed; the backend still opens nothing.
            const failedUnrecorded = item.status === "failed" && (environment ?? null) === null && (item.storage ?? null) === null;
            if (place === "unproven" && !failedUnrecorded) {
                hidden += 1;
                return [];
            }
            const own = owner === user;
            const readable = owner === undefined || owner === null || typeof owner === "string";
            const ended = item.status === "completed" || item.status === "failed";
            return [{ ...item, can_delete: place === "here" && (own || ended), can_open: place === "here"
                && (own || (item.status === "completed" && readable && (Boolean(owner) || !item.isDeleted))) }];
        });
        return NextResponse.json({ signedIn, hidden, data });
    } catch (error) {
        console.error("Cosmos DB Fetch Error (History):", error);
        return NextResponse.json({ error: "Failed to fetch history." }, { status: 500 });
    }
}
