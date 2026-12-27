import { NextResponse } from 'next/server';
import type { NextRequest } from 'next/server';
import { pageRefusal, requestOwner } from '@/lib/api-auth';

export const dynamic = 'force-dynamic';

export async function DELETE(
    request: NextRequest,
    context: { params: Promise<{ taskId: string }> }
) {
    const refusal = pageRefusal(request);
    if (refusal) return refusal;

    const { taskId } = await context.params;
    // History is shared: everyone may delete a finished or failed document in it. The backend checks the environment and gives
    // an unfinished one only to its owner. Microsoft 365 documents have their own route. A plain identifier cannot redirect this
    // call to another backend path.
    if (!/^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/.test(taskId) || taskId.toLowerCase().startsWith("entra-")) {
        return NextResponse.json({ error: "Task not found" }, { status: 404 });
    }
    const { owner } = await requestOwner(request);
    const secret = process.env.ENTRA_RENDER_SECRET;
    if (!secret || secret.length < 32) {
        return NextResponse.json({ error: "Deleting documents is not configured." }, { status: 503 });
    }
    const API_BASE_URL = process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000";

    try {
        const response = await fetch(`${API_BASE_URL}/api/tasks/${taskId}`, {
            method: 'DELETE',
            headers: { Authorization: "Bearer " + secret, "X-Entra-Owner": encodeURIComponent(owner), "X-Shared-History": "1" },
        });

        if (!response.ok) {
            const errorData = await response.json();
            return NextResponse.json(
                { error: "Failed to delete task", details: errorData },
                { status: response.status }
            );
        }

        const data = await response.json();
        return NextResponse.json(data);
    } catch (error) {
        console.error("Delete Task Error:", error);
        return NextResponse.json(
            { error: "Failed to delete task" },
            { status: 500 }
        );
    }
}
