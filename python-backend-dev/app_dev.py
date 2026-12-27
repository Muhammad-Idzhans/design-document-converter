"""
app_dev.py — FastAPI application entry point.

This is the slim entry point that defines all HTTP endpoints and middleware.
All business logic has been moved to dedicated modules:
- config.py          → Environment variables, paths, constants
- task_manager.py    → Task CRUD, Cosmos DB sync, Blob storage
- doc_styles.py      → Shared DOCX formatting pipeline
- design_doc_agents.py → Design Document AI agents and processing
- final_config_agents.py → (Placeholder) Final Config Document agents

The original monolithic file is preserved as app_dev_original.py for reference.
"""

import os
import uuid
import json
import shutil
import datetime
from pathlib import Path
from typing import Optional
from io import BytesIO

from fastapi import FastAPI, UploadFile, File, Form, BackgroundTasks, HTTPException, Header, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from starlette.datastructures import Headers

from config import (
    AGENT_OPENAI_ENDPOINT, AGENT_ASSISTANT_ID,
    UPLOAD_DIR, ENV_PREFIX,
    _get_soffice, safe_filename, _parse_cors_origins,
    ProcessRequest, cosmos_tasks_container, BlobServiceClient, TASKS_LOCK
)
from entra_api import router as entra_router, require_owner, require_renderer_caller
from task_manager import (
    TASK_ID_PATTERN, document_environment, get_task, in_this_environment, is_entra_task, update_task
)
from design_doc_agents import process_initial_upload, background_processing
from chat_request import REPORTED_MODELS, response_effort, response_model
from pricing import check_model_price, model_configuration
from final_config_agents import get_azure_subscriptions, get_azure_resource_groups, get_azure_resources, background_final_config_processing


# ──────────────────────────────────────────────────────
# FastAPI App & Middleware
# ──────────────────────────────────────────────────────
PUBLIC_PATHS = {"/", "/api/health"}


class TrustedCallerOnly:
    """Every request except the health checks needs the secret shared with the frontend, which verifies the signed-in user.

    This is checked before a request body is read and covers every route, also one added later. CORS is not a protection:
    it only tells browsers which pages may read a response."""

    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope["type"] == "http" and scope["path"] not in PUBLIC_PATHS:
            try:
                require_renderer_caller(Headers(scope=scope).get("authorization", ""))
            except HTTPException as refused:
                return await JSONResponse({"detail": refused.detail}, refused.status_code)(scope, receive, send)
        await self.app(scope, receive, send)


# The API description pages would list every internal route to anyone.
app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
app.include_router(entra_router)
app.add_middleware(TrustedCallerOnly)

app.add_middleware(
    CORSMiddleware,
    allow_origins=_parse_cors_origins(),
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# ──────────────────────────────────────────────────────
# Startup Diagnostics
# ──────────────────────────────────────────────────────
@app.on_event("startup")
async def test_agent_connection():
    print(f"\n{'='*60}")
    print(f"  DESIGN DOCUMENT CONVERTER - STARTUP DIAGNOSTICS")
    print(f"{'='*60}")

    # Verify LibreOffice
    try:
        soffice = _get_soffice()
        print(f"  [OK] LibreOffice found at: {soffice}")
    except RuntimeError as e:
        print(f"  [WARN] LibreOffice NOT found: {e}")
        print(f"         PDF conversion and TOC update will fail.")

    # Test Agent connection
    if AGENT_ASSISTANT_ID:
        try:
            from azure.identity import DefaultAzureCredential
            from azure.ai.projects import AIProjectClient
            project_client = AIProjectClient(
                endpoint=AGENT_OPENAI_ENDPOINT,
                credential=DefaultAzureCredential()
            )
            client = project_client.get_openai_client()

            agent_parts = AGENT_ASSISTANT_ID.split(":")
            agent_name = agent_parts[0]
            agent_version = agent_parts[1] if len(agent_parts) > 1 else "1"

            test_response = client.responses.create(
                input=[{"type": "message", "role": "user", "content": "Say 'Agent is online' in one sentence."}],
                extra_body={"agent_reference": {"name": agent_name, "version": agent_version, "type": "agent_reference"}}
            )
            print(f"  [OK] Agent Connection Successful!")
            print(f"       Agent Response: {test_response.output_text}")
            # The model the agent version really runs (set in Foundry), and whether its usage can be priced.
            agent_model = response_model(test_response)
            if agent_model:
                REPORTED_MODELS["foundry-agent"] = agent_model
            print(f"       Agent {agent_name} version {agent_version}: model={agent_model or 'unknown'} "
                  f"reasoning effort={response_effort(test_response) or 'n/a'}")
            price_warning = check_model_price("Foundry agent model", agent_model or "unknown")
            if price_warning:
                print(f"  [WARN] {price_warning}; the cost of a Design Document written by the agent will not be locked.")
        except Exception as e:
            print(f"  [WARN] Agent Connection Test Failed: {e}")
            print(f"         The system will fall back to direct LLM calls.")
    else:
        print(f"  [INFO] AGENT_ASSISTANT_ID not set. Agent features disabled, using direct LLM fallback.")

    print(f"{'='*60}\n")


# ──────────────────────────────────────────────────────
# Health Check
# ──────────────────────────────────────────────────────
@app.get("/")
async def health_check():
    return {"status": "ok", "message": "Design Document Converter API is running."}

@app.get("/api/health")
async def health():
    # The version is set when the image is built, so a deployment can be checked against the intended image.
    return {"status": "ok", "version": os.getenv("APP_VERSION", "local")}

@app.get("/api/model-configuration", dependencies=[Depends(require_renderer_caller)])
def get_model_configuration():
    """The configured models and prices, for the Settings page. Read-only: they are set in the backend's configuration."""
    return model_configuration()


@app.get("/api/environment", dependencies=[Depends(require_renderer_caller)])
def get_document_environment():
    """Which documents belong here, for the frontend's History list. The frontend needs no setting of its own for it."""
    return document_environment()


# ──────────────────────────────────────────────────────
# Task access
# ──────────────────────────────────────────────────────
def task_dir_for(task_id: str) -> Path:
    """The folder of one task. Anything that is not a task id, or a folder that leads elsewhere, is not found."""
    if (not isinstance(task_id, str) or len(task_id) > 64 or not TASK_ID_PATTERN.fullmatch(task_id)
            or is_entra_task(task_id)):
        raise HTTPException(status_code=404, detail="Task not found")
    task_dir = (UPLOAD_DIR / task_id).resolve()
    if task_dir != UPLOAD_DIR.resolve() / task_id:
        raise HTTPException(status_code=404, detail="Task not found")
    return task_dir


def shared_history(x_shared_history: str = Header("")) -> bool:
    """Whether the frontend makes this request for the shared Generation History."""
    return x_shared_history == "1"


def legacy_reader(x_legacy_documents: str = Header("")) -> bool:
    """Whether the frontend found this member in LEGACY_DOCUMENT_READERS: the people who may open documents without a creator."""
    return x_legacy_documents == "1"


def generation_ended(task: dict) -> bool:
    """Whether History lists the task: it is finished or failed. One that is still being made is only for its creator."""
    return task.get("status") in ("completed", "failed")


def accessible_task(task_id: str, owner: str, shared: bool = False, change: bool = False, legacy: bool = False) -> dict:
    """The task, when this signed-in user may use it in this way.

    A document of another environment, or one whose environment is not proven, is not found: Test and Production share the
    task database. History is shared: with shared=True a completed document opens for everyone, and a deletion
    (change=True) of a finished or failed one needs no creator. Everything else is for the person who created the task.

    Documents from before creators were recorded open only with legacy=True and only when finished. No creator is ever
    assumed or written."""
    task_dir_for(task_id)
    task = get_task(task_id)
    if not task or not in_this_environment(task_id, task):
        raise HTTPException(status_code=404, detail="Task not found")
    if change and shared and generation_ended(task):
        return task
    creator = task.get("owner")
    if creator is None or creator == "":
        if change:
            raise HTTPException(status_code=403, detail="This document has no recorded creator, so it cannot be changed or deleted.")
        if not (legacy and shared and task.get("status") == "completed" and not task.get("isDeleted")):
            raise HTTPException(status_code=403, detail="This document has no recorded creator. Only people named by an administrator can open it.")
        return task
    if not isinstance(creator, str):
        raise HTTPException(status_code=403, detail="The creator of this document cannot be read.")
    if creator != owner and not (shared and task.get("status") == "completed"):
        raise HTTPException(status_code=403, detail="Only the person who created this document can do this.")
    return task


# ──────────────────────────────────────────────────────
# Design Document Endpoints
# ──────────────────────────────────────────────────────

@app.post("/api/upload")
async def upload_file(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    logo: Optional[UploadFile] = File(None),
    owner: str = Depends(require_owner)
):
    task_id = f"{ENV_PREFIX}{uuid.uuid4().hex[:12]}"
    task_dir = UPLOAD_DIR / task_id
    task_dir.mkdir(parents=True, exist_ok=True)

    src_name = safe_filename(file.filename or "source.pptx")
    file_path = str(task_dir / f"source_{src_name}")
    with open(file_path, "wb") as f:
        contents = await file.read()
        f.write(contents)

    # Save optional client logo
    logo_path = None
    if logo and logo.filename:
        logo_ext = Path(safe_filename(logo.filename, "logo.png")).suffix or ".png"
        logo_dest = task_dir / f"client_logo{logo_ext}"
        with open(logo_dest, "wb") as f:
            logo_bytes = await logo.read()
            f.write(logo_bytes)
        logo_path = str(logo_dest)

    update_task(task_id, {
        "owner": owner,
        "environment": document_environment()["name"],
        "status": "processing_upload",
        "step_name": "Uploading file...",
        "filename": src_name,
        "file_path": file_path,
        "logo_path": logo_path,
        "createdAt": datetime.datetime.utcnow().isoformat(),
        "documentType": "Design Document",
        "cost_metrics": {
            "vision_tokens_prompt": 0,
            "vision_tokens_completion": 0,
            "llm_tokens_prompt": 0,
            "llm_tokens_completion": 0,
            "content_understanding_pages": 0
        }
    })

    background_tasks.add_task(process_initial_upload, task_id, file_path, logo_path, src_name, task_dir)
    return {"task_id": task_id}


@app.get("/api/thumbnails/{task_id}/{filename}")
async def get_thumbnail(task_id: str, filename: str, owner: str = Depends(require_owner)):
    accessible_task(task_id, owner)
    file_path = task_dir_for(task_id) / safe_filename(filename, "slide.jpg")
    if file_path.suffix != ".jpg" or not file_path.is_file():
        raise HTTPException(status_code=404, detail="Thumbnail not found")
    return FileResponse(str(file_path), media_type="image/jpeg")


@app.post("/api/process/{task_id}")
async def start_processing(
    task_id: str,
    background_tasks: BackgroundTasks,
    body: Optional[ProcessRequest] = None,
    owner: str = Depends(require_owner)
):
    with TASKS_LOCK:
        task = accessible_task(task_id, owner, change=True)
        # A second request must not start the same generation again, or overwrite a finished document.
        if task.get("status") != "upload_complete":
            raise HTTPException(status_code=409, detail="This document is already being generated or is finished.")

        # Save any user-modified notes
        if body and body.updated_notes:
            with open(task_dir_for(task_id) / "user_notes.json", "w", encoding="utf-8") as f:
                json.dump(body.updated_notes, f)
        update_task(task_id, {"status": "processing"})

    background_tasks.add_task(background_processing, task_id)
    return {"status": "processing"}


@app.get("/api/status/{task_id}")
async def get_status(task_id: str, owner: str = Depends(require_owner), shared: bool = Depends(shared_history),
                     legacy: bool = Depends(legacy_reader)):
    # Server paths, the error trace and the owner stay on the server.
    return {key: value for key, value in accessible_task(task_id, owner, shared=shared, legacy=legacy).items()
            if key not in ("owner", "file_path", "logo_path", "result_docx", "error_trace") and not key.startswith("_")}

# Which DOCX to serve, based on the task's documentType (stored in Cosmos DB)
DOCX_FILENAMES = {
    "Final Configuration Document": "Final_Configuration_Document.docx",
}
DEFAULT_DOCX_FILENAME = "Solution_Design_Document.docx"

@app.get("/api/download/{task_id}")
async def download_doc(task_id: str, filename: str = "preview", owner: str = Depends(require_owner),
                       shared: bool = Depends(shared_history), legacy: bool = Depends(legacy_reader)):
    task = accessible_task(task_id, owner, shared=shared, legacy=legacy)
    filename = safe_filename(filename, "preview")

    # 1. Resolve exact blob name from task metadata (or fall back to convention)
    blob_name = task.get("blobPath") or (task.get("storage") or {}).get("files", {}).get("docx")
    if not blob_name:
        docx_name = DOCX_FILENAMES.get(task.get("documentType"), DEFAULT_DOCX_FILENAME)
        blob_name = f"{task_id}/{docx_name}"
    else:
        docx_name = Path(blob_name).name

    # A record can only lead to its own files.
    if blob_name != f"{task_id}/{docx_name}" or not docx_name.endswith(".docx"):
        raise HTTPException(status_code=404, detail="Task not found")

    # 2. Try local file first (if task was run in current server instance before cleanup)
    local_path = task_dir_for(task_id) / docx_name
    if local_path.exists():
        return FileResponse(
            str(local_path),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            filename=f"{filename}.docx"
        )

    # 3. Fallback: stream from Azure Blob Storage, only from the container of this environment
    conn_str = os.getenv("AZURE_STORAGE_CONNECTION_STRING")
    if conn_str and BlobServiceClient is not None:
        c_name = document_environment()["container"]
        try:
            blob_client = BlobServiceClient.from_connection_string(conn_str).get_blob_client(c_name, blob_name)
            if blob_client.exists():
                blob_data = blob_client.download_blob().readall()
                return StreamingResponse(
                    BytesIO(blob_data),
                    media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    headers={"Content-Disposition": f'attachment; filename="{filename}.docx"'}
                )
        except Exception as e:
            print(f"[download_doc] Blob search error in {c_name} for {blob_name}: {e}")

    raise HTTPException(status_code=404, detail="Document file not found (not local, not in blob)")


@app.delete("/api/tasks/{task_id}")
async def delete_task_endpoint(task_id: str, owner: str = Depends(require_owner), shared: bool = Depends(shared_history)):
    task_dir = task_dir_for(task_id)
    results = {"cosmos_soft_deleted": False, "blob_deleted_count": 0, "local_deleted": False}
    now_iso = datetime.datetime.now(datetime.timezone.utc).isoformat()

    def not_deleted(step: str, error: Exception) -> HTTPException:
        print(f"[delete_task] {step} failed for {task_id}: {type(error).__name__}")
        return HTTPException(status_code=503, detail="The document could not be deleted completely. Try again.")

    # 1. The stored record decides too. It is marked last, so a deletion that fails halfway can be repeated from History.
    # It is read before the access check, which answers "not found" when the database cannot be read.
    item = None
    if cosmos_tasks_container is not None:
        try:
            item = cosmos_tasks_container.read_item(item=task_id, partition_key=task_id)
        except Exception as e:
            if getattr(e, "status_code", None) != 404:  # an unfinished task has no record yet
                raise not_deleted("Reading the record", e) from None
    accessible_task(task_id, owner, shared=shared, change=True)
    if item is not None and (is_entra_task(task_id, item) or not in_this_environment(task_id, item)
                             or (item.get("owner") != owner and not (shared and generation_ended(item)))):
        raise HTTPException(status_code=404, detail="Task not found")

    # 2. Delete from Azure Blob Storage: only this task's files, in the container of this environment (checked above)
    conn_str = os.getenv("AZURE_STORAGE_CONNECTION_STRING")
    if conn_str and BlobServiceClient is not None:
        container = document_environment()["container"]
        try:
            container_client = BlobServiceClient.from_connection_string(conn_str).get_container_client(container)
            for blob in list(container_client.list_blobs(name_starts_with=f"{task_id}/")):
                container_client.delete_blob(blob.name)
                results["blob_deleted_count"] += 1
            print(f"[delete_task] Deleted {results['blob_deleted_count']} blobs for task {task_id}.")
        except Exception as e:
            raise not_deleted("Blob delete", e) from None

    # 3. Soft-delete in Cosmos DB: preserve financial and token analytics, set isDeleted = True
    if item is not None:
        item["isDeleted"] = True
        item["deletedAt"] = now_iso
        item["blobPath"] = None
        try:
            cosmos_tasks_container.upsert_item(item)
        except Exception as e:
            raise not_deleted("Cosmos DB soft delete", e) from None
        results["cosmos_soft_deleted"] = True
        print(f"[delete_task] Soft-deleted task {task_id} in Cosmos DB (isDeleted=True).")

    # 4. Clean up local files
    if task_dir.exists():
        shutil.rmtree(task_dir, ignore_errors=True)
        results["local_deleted"] = True

    return {"status": "deleted", "task_id": task_id, "details": results}

# ──────────────────────────────────────────────────────
# Azure Resource Proxy Endpoints (Final Config)
# ──────────────────────────────────────────────────────

def _get_token_from_header(x_azure_authorization: Optional[str] = Header(None)) -> str:
    # The user's own Azure token. The Authorization header carries the secret shared with the frontend.
    if not x_azure_authorization:
        raise HTTPException(status_code=401, detail="Azure authorization header missing")
    return x_azure_authorization

def _handle_azure_error(e: Exception):
    # Upstream exception text can contain response bodies or request details. Log only the error class.
    print(f"[Azure Proxy] Request failed ({type(e).__name__}).")
    if isinstance(e, ValueError) and "Authentication Error" in str(e):
        raise HTTPException(status_code=401, detail="Your Azure session has expired. Please sign out and sign back in.")
    raise HTTPException(status_code=500, detail="The Azure resource request failed.")

@app.get("/api/azure/subscriptions")
async def api_list_subscriptions(x_azure_authorization: Optional[str] = Header(None)):
    token = _get_token_from_header(x_azure_authorization)
    try:
        result = get_azure_subscriptions(token)
        print(f"[Azure Proxy] Successfully fetched {len(result)} subscriptions")
        return result
    except Exception as e:
        _handle_azure_error(e)

@app.get("/api/azure/subscriptions/{subscription_id}/resourcegroups")
async def api_list_resource_groups(subscription_id: str, x_azure_authorization: Optional[str] = Header(None)):
    token = _get_token_from_header(x_azure_authorization)
    try:
        return get_azure_resource_groups(token, subscription_id)
    except Exception as e:
        _handle_azure_error(e)

@app.get("/api/azure/subscriptions/{subscription_id}/resourcegroups/{rg_name}/resources")
async def api_list_resources(subscription_id: str, rg_name: str, x_azure_authorization: Optional[str] = Header(None)):
    token = _get_token_from_header(x_azure_authorization)
    try:
        return get_azure_resources(token, subscription_id, rg_name)
    except Exception as e:
        _handle_azure_error(e)


@app.post("/api/final-config/generate")
async def generate_final_config(
    background_tasks: BackgroundTasks,
    projectTitle: str = Form(...),
    clientName: str = Form(...),
    tenantId: str = Form(...),
    armToken: str = Form(...),
    checkedKeys: str = Form(...),
    logo: Optional[UploadFile] = File(None),
    owner: str = Depends(require_owner)
):
    task_id = f"{ENV_PREFIX}{uuid.uuid4().hex[:12]}"
    task_dir = UPLOAD_DIR / task_id
    task_dir.mkdir(parents=True, exist_ok=True)

    # Save optional client logo
    logo_path = None
    if logo and logo.filename:
        logo_ext = Path(safe_filename(logo.filename, "logo.png")).suffix or ".png"
        logo_dest = task_dir / f"client_logo{logo_ext}"
        with open(logo_dest, "wb") as f:
            logo_bytes = await logo.read()
            f.write(logo_bytes)
        logo_path = str(logo_dest)

    try:
        keys_list = json.loads(checkedKeys)
    except Exception:
        keys_list = []

    update_task(task_id, {
        "owner": owner,
        "environment": document_environment()["name"],
        "status": "processing",
        "step_name": "Initializing generation...",
        "createdAt": datetime.datetime.utcnow().isoformat(),
        "documentType": "Final Configuration Document",
        "projectTitle": projectTitle,
        "clientName": clientName,
        "tenantId": tenantId,
        "logo_path": logo_path,
        "filename": "Azure Configurations",
        "cost_metrics": {
            "llm_tokens_prompt": 0,
            "llm_tokens_completion": 0,
            "resources_fetched": 0
        }
    })

    background_tasks.add_task(background_final_config_processing, task_id, armToken, keys_list)
    return {"task_id": task_id}


# ──────────────────────────────────────────────────────
# Entry point
# ──────────────────────────────────────────────────────
if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app_dev:app", host="0.0.0.0", port=8000, reload=True)
