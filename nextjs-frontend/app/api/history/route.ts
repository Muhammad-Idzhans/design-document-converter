import { NextResponse } from 'next/server';
import type { NextRequest } from 'next/server';
import { CosmosClient } from '@azure/cosmos';
import { sessionIsMember, sessionOwner, sessionReadsLegacyDocuments, sessionRefusal } from '@/lib/api-auth';
import { documentEnvironment, recordEnvironment } from '@/lib/document-environment';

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

export async function GET(request: NextRequest) {
    const refusal = await sessionRefusal(request);
    if (refusal) return refusal;

    if (!client) {
        return NextResponse.json({ error: "Cosmos DB is not configured." }, { status: 500 });
    }

    try {
        const { searchParams } = new URL(request.url);
        const activeOnly = searchParams.get('active_only') === 'true';

        const database = client.database(databaseId);
        const container = database.container(containerId);

        let query = "SELECT c.id, c.taskId, c.filename, c.generated_filename, c.documentType, c.createdAt, c.status, c.cost_metrics, c.cost_summary, c.cost_lock_skipped, c.blobPath, c.storage, c.isDeleted, c.deletedAt, c.owner, c.environment FROM c";
        query += " WHERE (NOT IS_DEFINED(c.documentType) OR c.documentType != @entraType)"
            + " AND NOT STARTSWITH(c.id, @entraPrefix, true)"
            + " AND (NOT IS_STRING(c.taskId) OR NOT STARTSWITH(c.taskId, @entraPrefix, true))"
            + " AND (NOT IS_STRING(c.blobPath) OR NOT STARTSWITH(c.blobPath, @entraBlobPrefix))";
        if (activeOnly) {
            query += " AND (NOT IS_DEFINED(c.isDeleted) OR c.isDeleted = false)";
        }
        query += " ORDER BY c.createdAt DESC";

        const [here, { resources: items }] = await Promise.all([documentEnvironment(request.signal), container.items.query({
            query,
            parameters: [
                { name: "@entraType", value: "Microsoft 365 Final Configuration" },
                { name: "@entraPrefix", value: "entra-" },
                { name: "@entraBlobPrefix", value: "entra-history/" },
            ],
        }).fetchAll()]);
        if (!here) {
            // Without it, documents of the other environment could be listed.
            return NextResponse.json({ error: "The document list could not be confirmed with the backend." }, { status: 503 });
        }

        // History is shared between members of the Enfrasys directory; a guest sees only their own documents.
        // The backend decides again on every request; these fields only tell the page which actions to offer.
        // The creator's identifier stays on the server, in the form the backend stores it.
        const user = encodeURIComponent(await sessionOwner(request) ?? "");
        const shared = await sessionIsMember(request);
        const legacyReader = await sessionReadsLegacyDocuments(request);
        // Documents a member does not see because the creator or the environment is not recorded. They are counted, not named.
        let hidden = 0;
        const data = items.flatMap(({ owner, environment, ...item }) => {
            const place = recordEnvironment(here, item.taskId ?? item.id, { environment, storage: item.storage });
            const own = Boolean(user) && owner === user;
            if (place === "elsewhere" || (!own && !shared)) return [];
            const legacy = owner === undefined || owner === null || owner === "";
            if (place === "unproven" || (legacy && !legacyReader)) {
                hidden += 1;
                return [];
            }
            return [{ ...item, can_delete: own, can_open: own
                || (item.status === "completed" && (legacy ? !item.isDeleted : typeof owner === "string")) }];
        });
        return NextResponse.json({ shared, hidden, data });
    } catch (error) {
        console.error("Cosmos DB Fetch Error (History):", error);
        return NextResponse.json({ error: "Failed to fetch history." }, { status: 500 });
    }
}
