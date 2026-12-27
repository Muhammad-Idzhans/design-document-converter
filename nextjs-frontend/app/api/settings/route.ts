import { NextResponse } from 'next/server';
import type { NextRequest } from 'next/server';
import { CosmosClient } from '@azure/cosmos';
import { pageRefusal, requestOwner, signInRefusal } from '@/lib/api-auth';

// Initialize Cosmos DB Client
const endpoint = process.env.COSMOS_DB_URI || "";
const key = process.env.COSMOS_DB_KEY || "";
const databaseId = process.env.COSMOS_DB_DATABASE || "design-doc-generator";
const containerId = process.env.COSMOS_DB_SETTINGS_CONTAINER || "settings";

// Production's settings are in the same container. This application only ever reads them: saving needs a settings document
// of its own, whatever the configuration says. Until that one is saved for the first time, Production's values are shown.
// The backend must have the same value.
const SHARED_ID = "app-settings";
const documentId = process.env.COSMOS_DB_SETTINGS_DOCUMENT_ID?.trim() || SHARED_ID;
const canSave = documentId !== SHARED_ID;

const DEFAULTS = { exchangeRate: 4.45, visionInput: 2.50, visionOutput: 10.00, llmInput: 2.00, llmCompletion: 8.00,
    contentUnderstanding: 5.00 };
type Settings = Record<string, unknown> & { _etag?: string };

let client: CosmosClient | null = null;
if (endpoint && key) {
    client = new CosmosClient({ endpoint, key });
}

/** The stored document, or undefined when it does not exist. */
async function readSettings(id: string): Promise<Settings | undefined> {
    try {
        return (await client!.database(databaseId).container(containerId).item(id, id).read()).resource;
    } catch (error) {
        if ((error as { code?: number }).code !== 404) throw error;
    }
}

export async function GET(request: NextRequest) {
    const refusal = pageRefusal(request);
    if (refusal) return refusal;

    try {
        if (!client) {
            return NextResponse.json({ error: "Cosmos DB not configured" }, { status: 500 });
        }

        const own = await readSettings(documentId);
        const settings = own ?? (documentId === SHARED_ID ? undefined : await readSettings(SHARED_ID));
        // "source", "canSave" and "signedIn" tell the page which values these are and who can change them; none is stored.
        return NextResponse.json({ ...DEFAULTS, ...settings, source: own ? "saved" : settings ? "shared" : "defaults",
            canSave, signedIn: (await requestOwner(request)).signedIn });
    } catch (error) {
        console.error("Failed to read settings from Cosmos DB:", (error as { code?: number }).code ?? "unknown error");
        return NextResponse.json({ error: "Failed to read settings" }, { status: 500 });
    }
}

const verificationFields = ["llmDeployment", "llmBillingMode"] as const;
const priceFields = ["exchangeRate", "visionInput", "visionOutput", "llmInput", "llmCompletion", "contentUnderstanding"] as const;
const rateFields = ["llmInput", "llmCompletion", "exchangeRate"] as const;

function comparableRate(value: unknown) {
    if (typeof value !== "number" && (typeof value !== "string" || !value.trim())) return null;
    const rate = Number(value);
    return Number.isFinite(rate) && rate > 0 ? rate : null;
}

export async function POST(request: NextRequest) {
    // Any signed-in user may save, as before: the application has no administrator role.
    const refusal = await signInRefusal(request);
    if (refusal) return refusal;
    if (!canSave) {
        return NextResponse.json({ error: "Settings are read-only here, because they are shared with Production." }, { status: 403 });
    }

    try {
        if (!client) {
            return NextResponse.json({ error: "Cosmos DB not configured" }, { status: 500 });
        }
        
        const submitted = await request.json();
        if (!submitted || typeof submitted !== "object" || Array.isArray(submitted)) {
            return NextResponse.json({ error: "Invalid pricing settings." }, { status: 400 });
        }
        // Only the price fields can be changed here, and each must be a usable number.
        const changes: Record<string, number> = {};
        for (const field of priceFields) {
            if (!Object.hasOwn(submitted, field)) continue;
            const value = comparableRate(submitted[field]);
            if (value === null) {
                return NextResponse.json({ error: "Enter a number above zero for every price and the exchange rate." }, { status: 400 });
            }
            changes[field] = value;
        }
        if (!Object.keys(changes).length) {
            return NextResponse.json({ error: "Invalid pricing settings." }, { status: 400 });
        }

        const existing = await readSettings(documentId);
        // Fields the page does not show keep their saved values.
        const saved = existing ?? (documentId === SHARED_ID ? undefined : await readSettings(SHARED_ID));
        const body: Settings = { ...DEFAULTS, ...saved, ...changes };
        for (const field of [...verificationFields, "_etag", "_rid", "_self", "_attachments", "_ts"]) delete body[field];
        
        // Generate Malaysian time
        const now = new Date();
        const formatter = new Intl.DateTimeFormat('en-GB', {
            timeZone: 'Asia/Kuala_Lumpur',
            year: 'numeric',
            month: '2-digit',
            day: '2-digit',
            hour: '2-digit',
            minute: '2-digit',
            second: '2-digit',
            hour12: true
        });
        
        // Format to e.g., "08/07/2026 04:30:00 pm"
        const formattedDate = formatter.format(now).replace(',', '');
        body.lastUpdated = `${formattedDate} (MYT)`;
        
        // Required for Cosmos DB
        body.id = documentId;

        const database = client.database(databaseId);
        const container = database.container(containerId);
        
        const item = container.item(documentId, documentId);
        const ratesUnchanged = saved && rateFields.every((field) => {
            const previous = comparableRate(saved[field]);
            return previous !== null && previous === comparableRate(body[field]);
        });
        const verificationUnchanged = saved && verificationFields.every((field) =>
            !Object.hasOwn(submitted, field) || submitted[field] === saved[field]);
        if (saved && ratesUnchanged && verificationUnchanged && verificationFields.every((field) =>
            typeof saved?.[field] === "string" && String(saved?.[field]).trim())) {
            for (const field of verificationFields) body[field] = saved[field];
        }

        if (existing && !existing._etag) {
            return NextResponse.json({ error: "Pricing settings could not be verified for update. Try again." }, { status: 409 });
        }
        const { resource: updatedSettings } = existing
            ? await item.replace(body, { accessCondition: { type: "IfMatch", condition: existing._etag! } })
            : await container.items.create(body);

        return NextResponse.json({ 
            success: true, 
            message: "Settings saved to Cosmos DB successfully",
            settings: updatedSettings 
        });
    } catch (error) {
        if ([409, 412].includes((error as { code?: number }).code ?? 0)) {
            return NextResponse.json({ error: "Pricing settings changed. Reload the Settings page and try again." }, { status: 409 });
        }
        console.error("Failed to save settings to Cosmos DB.");
        return NextResponse.json({ error: "Failed to save settings" }, { status: 500 });
    }
}
