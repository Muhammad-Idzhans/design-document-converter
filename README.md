# 📄 Enfrasys Document Generator

An enterprise-ready, AI-orchestrated document generation platform designed to streamline and automate technical documentation for cloud and architecture projects. Powered by **Microsoft Foundry (Agentic AI)**, **Azure OpenAI (GPT-4o Vision & GPT-4.1)**, **Azure AI Content Understanding**, **Azure Resource Manager (ARM)**, **Azure Cosmos DB**, and **Azure Blob Storage**.

The platform provides two primary document generation capabilities:
1. **Design Document Generator:** Transforms PowerPoint presentation decks (`.pptx`) into formal, publication-ready Microsoft Word Solution Design Documents (`.docx`).
2. **Final Configuration Generator:** Connects directly to client Azure tenants via Microsoft Entra ID, extracts live resource configuration blades across subscriptions and resource groups, and produces comprehensive Final Configuration Documents (`.docx`) complete with AI-generated service overviews.

---

## 📖 Overview

In modern cloud consulting and infrastructure projects at Enfrasys, project documentation follows two essential stages:
- **Solution Design:** Architects present initial architectural designs and blueprints to customers using PowerPoint decks (`.pptx`). Converting these visual presentations into exhaustive, formal Microsoft Word (`.docx`) design documents is typically labor-intensive and time-consuming.
- **Final Configuration (As-Built):** Following deployment, engineers must document the exact, live configuration of all deployed cloud resources as an "as-built" record. Manually auditing and transcribing Azure resource properties into formal documents is tedious and prone to human error.

The **Enfrasys Document Generator** unifies and accelerates both workflows through a modern **Next.js** web interface and high-performance **FastAPI** microservice backends, integrating cutting-edge Azure AI models, Agentic workflows, and cloud-native storage.

---

## ✨ Key Features

### 🏛️ 1. Solution Design Document Generator
- **Presentation-to-Document Transformation:** Automatically converts uploaded `.pptx` slides into fully structured `.docx` Solution Design Documents.
- **Advanced Content Extraction:** Deeply parses slide text, speaker notes, and tabular data using `python-pptx` and **Azure AI Content Understanding**.
- **Vision AI Diagram Analysis:** Automatically isolates architecture diagrams and visual elements, sending them to **Azure OpenAI GPT-4o Vision** to produce detailed technical descriptions.
- **Agentic AI Orchestration:** Employs Microsoft Foundry Agentic Architecture (**Orchestrator** and **Writer** agents powered by GPT-4.1) to construct a bespoke Table of Contents and author rigorous technical narrative sections aligned with the slides.
- **Interactive Slide Preview & Context Enrichment:** Allows engineers to review extracted slides and inject custom AI presenter notes to steer document generation before synthesis.
- **Client Logo Embedding:** Upload customer logos alongside presentations to embed branded imagery into the document cover page and headers.

### ⚙️ 2. Final Configuration Document Generator
- **Live Azure Tenant Auditing:** Connects interactively to client Azure tenants using Microsoft Entra ID (MSAL with `https://management.azure.com/user_impersonation` scope) or guest tenant delegation.
- **Interactive ARM Resource Explorer:** Hierarchical tree navigator displaying Subscriptions, Resource Groups, and Resources with real-time leaf counting, search query filtering, and recursive node selection.
- **Deep Blade Configuration Extraction:** Automatically inspects and formats live resource configurations (App Service Plans, Web/Function Apps, Storage Accounts, Cosmos DB, Azure AI Services, Foundry Projects, Virtual Networks, Key Vaults, and more).
- **Security-First Data Sanitization:** Automatically masks sensitive attributes, credentials, and connection secrets during extraction.
- **AI-Powered Service Overviews:** Microsoft Foundry Writer Agent authors bespoke, executive-level summaries for each Azure service type present in the deployment.
- **Corporate Styling & Front Matter:** Generates formal Word documents based on corporate templates (`enfrasys_template.docx`), including executive overviews, document control tables, and revision history.

### 📊 3. Executive Analytics Dashboard
- **Financial & Operational KPIs:** Live tracking of total documents generated, total AI expenditure in dual currency (**MYR** and **USD**), and total tokens consumed.
- **Interactive Trend Charts:** Monthly historical trend area charts powered by **Recharts**, with instant toggles between Financial Spending, Document Count, and Token Volume.
- **Document Type & AI Model Breakdown:** Visual breakdown of Design Documents vs. Final Configuration documents, along with token distribution across Vision AI, LLM / Agents, and Content Understanding.
- **Annual Filtering & Dynamic Recalculation:** Historical reporting filtered by calendar year.
- **Recent Generation Feed:** Real-time summary table of recent generation tasks with status tags, dual-currency cost indicators, and one-click access to document review.

### 🔐 4. Enterprise Authentication & Security
- **Microsoft Entra ID (SSO):** Enterprise authentication powered by `next-auth` and `@azure/msal-browser`.
- **User Session & Profile Management:** Displays authenticated user identity, email, and avatar in the navigation header with a secure logout confirmation modal.
- **Configurable Auth Bypass:** Set `NEXT_PUBLIC_DISABLE_AUTH=true` for local offline development, testing, or demonstrations without requiring active Entra ID tenant registration.

### 💰 5. Dynamic Pricing & Cost Snapshot Locking
- **Configurable Pricing Settings:** Live configuration page (`/settings`) to adjust token pricing rates for GPT-4o Vision, GPT-4.1 Agents, Content Understanding pages, and USD-to-MYR foreign exchange rates.
- **Locked Generation Snapshots:** Calculates and permanently locks a `cost_summary` snapshot at document completion/failure time to ensure historical billing integrity even if future pricing rates change.
- **Backward-Compatible Cost Resolver:** Fallback resolution utility (`lib/cost.ts`) dynamically recalculates legacy tasks that lack locked snapshots.

### 🗄️ 6. Cloud Persistence & Data Lifecycle Management
- **Azure Blob Storage & Cosmos DB:** Generated documents (`.docx`, `.md`, thumbnails) are persisted to Azure Blob Storage, while comprehensive task metadata and audit logs are recorded in Azure Cosmos DB NoSQL containers.
- **Soft-Delete Architecture:** Deleting a document from the History view marks the Cosmos DB record as `isDeleted: true` and cleans up cloud blob storage to eliminate unnecessary hosting costs, while preserving financial analytics on the Executive Dashboard.
- **Automated Disk Cleanup:** Cleans up local scratch files and temporary LibreOffice profiles after upload to prevent App Service disk exhaustion.

---

## 🏗️ System Architecture

```
┌──────────────────────────────────────────────────────────────────────────────────┐
│                               NEXT.JS FRONTEND                                   │
│  - App Router: Dashboard (/dashboard), Generator (/generate/*), History, Settings│
│  - Ant Design UI, Recharts Analytics, MSAL Tenant Connector, docx-preview        │
└───────────────────────┬──────────────────────────────────┬───────────────────────┘
                        │ HTTP / REST                      │ Entra ID Token (ARM)
                        ▼                                  ▼
┌──────────────────────────────────────────────┐   ┌───────────────────────────────┐
│              FASTAPI BACKEND                 │   │     AZURE RESOURCE MANAGER    │
│  - python-backend-dev / test / prod          │   │  - Subscriptions              │
│  - Content Extraction & LibreOffice / Pandoc │   │  - Resource Groups            │
│  - Agent Pipeline & Docx Synthesizer         │   │  - Live Resource Blades       │
└───────┬──────────────────────────────┬───────┘   └───────────────────────────────┘
        │                              │
        ▼                              ▼
┌──────────────────────────────┐   ┌───────────────────────────────────────────────┐
│     AZURE AI ECOSYSTEM       │   │           PERSISTENCE & STORAGE               │
│  - Microsoft Foundry Agents  │   │  - Azure Cosmos DB (tasks, settings)          │
│  - Azure OpenAI (GPT-4o)     │   │  - Azure Blob Storage (docx, md, thumbnails)  │
│  - AI Content Understanding  │   └───────────────────────────────────────────────┘
└──────────────────────────────┘
```

1. **Frontend (Next.js 16 App Router):** Manages user interfaces, file uploads, Azure Entra ID authentication, live task progress polling, in-browser document previews, the analytics dashboard, and settings.
2. **Backend (FastAPI):** Exposes asynchronous REST endpoints managing task lifecycles, orchestrating multi-modal Azure AI services, processing documents with LibreOffice and Pandoc, querying ARM REST APIs, and uploading artifacts.
3. **Azure Cosmos DB (NoSQL API):** Holds two containers:
   - `tasks`: Records task execution states, slide metadata, raw cost metrics, locked `cost_summary` snapshots, and soft-delete indicators (`isDeleted`).
   - `settings`: Stores global pricing rates, per-model costs, and USD/MYR currency exchange rates.
4. **Azure Blob Storage:** Stores generated documents (`.docx`), markdown source files (`.md`), slide thumbnails, and client logos with SAS-backed download capabilities.
5. **Microsoft Foundry & Azure AI Services:** Orchestrator and Writer agents construct document outlines and write comprehensive technical content, supplemented by Vision AI analysis and Content Understanding parsing.

---

## 💻 Tech Stack

| Layer | Technologies |
|---|---|
| **Frontend** | [Next.js](https://nextjs.org/) 16 (React 19), [Ant Design](https://ant.design/), Bootstrap 5, [Recharts](https://recharts.org/), `docx-preview`, NextAuth.js, MSAL Browser (`@azure/msal-browser`) |
| **Backend API** | [FastAPI](https://fastapi.tiangolo.com/), Uvicorn, Python 3.11 |
| **Document Processing** | `python-pptx`, `python-docx`, PyMuPDF (`fitz`), Pandoc (`pypandoc`), LibreOffice (soffice headless) |
| **AI Orchestration** | Microsoft Foundry (Agentic AI Architecture), Azure AI Projects SDK |
| **Vision & Extraction** | Azure OpenAI (GPT-4o Vision), Azure AI Content Understanding |
| **Database & Cloud Storage** | [Azure Cosmos DB](https://learn.microsoft.com/en-us/azure/cosmos-db/) (`@azure/cosmos`, `azure-cosmos`), [Azure Blob Storage](https://learn.microsoft.com/en-us/azure/storage/blobs/) (`azure-storage-blob`) |
| **Cloud Hosting & Deployment**| Docker, Azure Web App for Containers (Linux), Vercel |

---

## 📋 Prerequisites

Ensure the following tools and services are available before running the application:

1. **Local Development Environment:**
   - **Node.js:** v18.0.0 or higher (v20+ recommended)
   - **Python:** v3.10 or v3.11
   - **LibreOffice:** Required for converting `.pptx` slides into high-resolution PDF thumbnails (`soffice` must be accessible on PATH or in standard install locations).
   - **Pandoc:** Required for markdown-to-docx compilation.

2. **Azure Cloud Resources:**
   - **Microsoft Foundry / Azure OpenAI:** Endpoints with deployments for GPT-4o (Vision) and GPT-4.1 (Orchestrator and Writer agents).
   - **Azure AI Content Understanding:** Provisioned resource endpoint and API key.
   - **Azure Cosmos DB:** NoSQL account with a database named `design-doc-generator` and containers:
     - `tasks` (Partition key: `/taskId` or `/id`)
     - `settings` (Partition key: `/id`)
   - **Azure Blob Storage:** Storage account with container (e.g., `dev-enfrasysdocgen-storage` / `prod-enfrasysdocgen-storage`).
   - **Microsoft Entra ID App Registrations:**
     - Primary App Registration for User Authentication (NextAuth).
     - Delegated App Registration with `https://management.azure.com/user_impersonation` scope for customer tenant ARM resource inspection (MSAL).

---

## ⚙️ Environment Variables

### 1. Backend (`python-backend-dev/.env`)

Create a `.env` file inside `python-backend-dev/`:

```env
# ─── Azure AI Content Understanding ───
CONTENT_UNDERSTANDING_ENDPOINT="https://<your-cu-resource>.cognitiveservices.azure.com"
CONTENT_UNDERSTANDING_KEY="<your-cu-key>"

# ─── Azure OpenAI Vision Model ───
AZURE_OPENAI_ENDPOINT="https://<your-vision-resource>.openai.azure.com"
AZURE_OPENAI_KEY="<your-vision-key>"
AZURE_OPENAI_DEPLOYMENT_NAME="gpt-4o"

# ─── Microsoft Foundry Agentic Architecture ───
AGENT_OPENAI_ENDPOINT="https://<your-foundry-resource>.services.ai.azure.com/api/projects/<project-name>"
AGENT_OPENAI_KEY="<your-foundry-key>"
ORCHESTRATOR_DEPLOYMENT="gpt-4.1"
WRITER_DEPLOYMENT="gpt-4.1"
AGENT_ASSISTANT_ID="<your-orchestrator-agent-id>"
FINAL_CONFIG_AGENT_ID="enfrasys-final-config-writer:2"

# ─── Azure Blob Storage ───
AZURE_STORAGE_CONNECTION_STRING="DefaultEndpointsProtocol=https;AccountName=...;AccountKey=...;EndpointSuffix=core.windows.net"
AZURE_BLOB_CONTAINER_NAME="dev-enfrasysdocgen-storage"

# ─── Azure Cosmos DB (Task Persistence & Settings) ───
COSMOS_DB_URI="https://<your-cosmos-account>.documents.azure.com:443/"
COSMOS_DB_KEY="<your-cosmos-key>"
COSMOS_DB_DATABASE="design-doc-generator"
COSMOS_DB_TASKS_CONTAINER="tasks"
COSMOS_DB_SETTINGS_CONTAINER="settings"
# This environment's own price settings, the same name as in the frontend
COSMOS_DB_SETTINGS_DOCUMENT_ID="<settings-document-id>"

# ─── Shared secret between frontend and backend (32 or more characters, the same in both) ───
ENTRA_RENDER_SECRET="<generate-random-secret-key>"

# ─── Environment Prefix & Directory Config ───
ENV_PREFIX="dev-"
OUTPUT_DIR="outputs"
CORS_ORIGINS="http://localhost:3000"
```

### 2. Frontend (`nextjs-frontend/.env.local`)

Create a `.env.local` file inside `nextjs-frontend/`:

```env
# ─── Backend API URL ───
NEXT_PUBLIC_API_URL=http://localhost:8000

# ─── Azure Cosmos DB (Direct Client for Dashboard, History & Settings) ───
COSMOS_DB_URI="https://<your-cosmos-account>.documents.azure.com:443/"
COSMOS_DB_KEY="<your-cosmos-key>"
COSMOS_DB_DATABASE="design-doc-generator"
COSMOS_DB_SETTINGS_CONTAINER="settings"
COSMOS_DB_TASKS_CONTAINER="tasks"
COSMOS_DB_SETTINGS_DOCUMENT_ID="<settings-document-id>"

# ─── Shared secret between frontend and backend ───
ENTRA_RENDER_SECRET="<same-value-as-the-backend>"

# ─── Application Authentication (Microsoft Entra ID / NextAuth) ───
ENFRASYS_APPLICATION_CLIENT_ID="<your-app-client-id>"
ENFRASYS_DIRECTORY_TENANT_ID="<your-directory-tenant-id>"
ENFRASYS_CLIENT_SECRET_VALUE="<your-client-secret-value>"
NEXTAUTH_URL="http://localhost:3000"
NEXTAUTH_SECRET="<generate-random-secret-key>"

# ─── Client Tenant ARM Connection (MSAL) ───
NEXT_PUBLIC_AZURE_CLIENT_ID="<your-msal-client-id>"

# ─── Authentication Bypass Toggle ───
# Set to "true" to bypass Entra ID login during local development.
# Set to "false" in production to enforce Microsoft SSO.
NEXT_PUBLIC_DISABLE_AUTH=true
```

All names, including the optional ones for Microsoft 365, are explained in `nextjs-frontend/.env.example`. Never put real values in a file that Git tracks.

---

## 🚀 Local Setup

#### **1. Clone the repository:**
```bash
git clone https://github.com/Muhammad-Idzhans/design-document-converter.git
cd design-document-converter
```

#### **2. Start the Backend (FastAPI):**
```bash
cd python-backend-dev
pip install -r ../python-backend-prod/requirements.txt
python app_dev.py
```
> The FastAPI server starts locally at `http://localhost:8000`. You can verify health via `http://localhost:8000/api/health`.

#### **3. Start the Frontend (Next.js):**
In a new terminal:
```bash
cd nextjs-frontend
npm install
npm run dev
```
> The application will be accessible at [http://localhost:3000](http://localhost:3000).

---

## ☁️ Deployment Guide

The platform separates backend workloads into three environments:
- **`python-backend-dev`**: Local development workspace.
- **`python-backend-test`**: Containerized testing environment deployed to Azure Web App.
- **`python-backend-prod`**: Containerized production environment deployed to Azure Web App.

**Test and Production are separate.** A document belongs to the environment that created it, also when a database is shared: `ENV_PREFIX` marks the documents of Development and Test and stays unset in Production, and each environment has its own storage container. Set `AZURE_BLOB_CONTAINER_NAME` in every environment. Each environment also has its own sign-in session secret, shared backend secret, settings document and certificate.

**Generation History is shared.** Everyone who can reach the site sees the same list and can open, download and delete the finished documents in it, without signing in. Failed generations are listed too and can be deleted. Creators and client tenants are never sent to the browser. A record without a creator stays that way; none is made up. The application does not limit who can reach the site: use the access restrictions of the Web App (Networking).

An old failed generation that records neither its environment nor its storage is listed only; it cannot be opened or deleted. A record whose facts contradict each other is counted, not shown.

### 1. Docker Images

- Images are built, tested and published only from the Test project, never from this repository.
- Docker Hub has two tags: `test` for Azure Test and `latest` for Production.
- `latest` is given to the exact image that was validated on Azure Test, by its digest and only after written release approval. The image is not built again. `/api/health` shows the version that runs.
- Nobody builds an image from `python-backend-prod`. The folder is the source copy of the validated image, and the deployment workflow compares it with `release-source.txt`.
- Nobody builds an image for `latest`: that would replace the released image with an untested one. Azure may load `latest` at any restart, so it is moved only inside the release window.
- Every published image is archived with its version, digest and commit in the Test project. The archive is the way back.

Give the validated image to Production. The second command must print the same digest:

```powershell
docker buildx imagetools create --prefer-index=false -t idzhans01/enfrasys-doc-gen:latest idzhans01/enfrasys-doc-gen@sha256:<digest>
docker buildx imagetools inspect idzhans01/enfrasys-doc-gen:latest --format "{{.Manifest.Digest}}"
```

### 2. Azure Web App Configuration (Linux Container)

Create or configure an **Azure App Service (Linux Web App)** with the following settings:
- **Publish:** Container
- **Operating System:** Linux
- **Plan:** P0v3 or higher (Recommended for memory-intensive Pandoc and LibreOffice operations)
- **Container Registry:** Docker Hub (`idzhans01/enfrasys-doc-gen:latest` in Production, `test` in Test)
- **Port:** `8000`

#### **Required Azure App Service Application Settings:**

| Variable | Value | Purpose |
|---|---|---|
| `WEBSITES_PORT` | `8000` | Routes external HTTP traffic to FastAPI |
| `WEBSITES_ENABLE_APP_SERVICE_STORAGE` | `false` | Work files stay inside the container; finished files are in Blob Storage |
| `AZURE_STORAGE_CONNECTION_STRING` | `<your-connection-string>` | Connects to Azure Blob Storage |
| `AZURE_BLOB_CONTAINER_NAME` | `prod-enfrasysdocgen-storage` | Specifies active storage container |
| `COSMOS_DB_URI` | `<your-cosmos-uri>` | Connects to Azure Cosmos DB |
| `COSMOS_DB_KEY` | `<your-cosmos-key>` | Cosmos DB primary key |
| `COSMOS_DB_DATABASE` | `design-doc-generator` | Cosmos DB database name |
| `COSMOS_DB_TASKS_CONTAINER` | `tasks` | Container storing task records |
| `COSMOS_DB_SETTINGS_CONTAINER` | `settings` | Container storing pricing configurations |
| `COSMOS_DB_SETTINGS_DOCUMENT_ID` | `<settings-document-id>` | This environment's own price settings; same value in the frontend |
| `ENTRA_RENDER_SECRET` | `<random-secret>` | Shared secret with the frontend, own value per environment. Without it every request is refused |
| `ENV_PREFIX` | unset in Production | Marks the documents of Development and Test |
| `PPTX_CONVERSION_TIMEOUT` | `<seconds>` | Time limit for reading a presentation |
| `ORCHESTRATOR_REASONING_EFFORT`, `WRITER_REASONING_EFFORT`, `VISION_REASONING_EFFORT` | `<effort>` | Only for models that need it; set together with the model names |
| `ENTRA_ALLOW_LINUX_RENDERING` | `<switch>` | Only with Microsoft 365 documents |
| `CONTENT_UNDERSTANDING_ENDPOINT` | `<cu-endpoint>` | Azure Content Understanding endpoint |
| `CONTENT_UNDERSTANDING_KEY` | `<cu-key>` | Azure Content Understanding key |
| `AZURE_OPENAI_ENDPOINT` | `<vision-endpoint>` | Azure OpenAI Vision endpoint |
| `AZURE_OPENAI_KEY` | `<vision-key>` | Azure OpenAI Vision key |
| `AZURE_OPENAI_DEPLOYMENT_NAME` | `gpt-4o` | Vision deployment name |
| `AGENT_OPENAI_ENDPOINT` | `<agent-endpoint>` | Microsoft Foundry project endpoint |
| `AGENT_OPENAI_KEY` | `<agent-key>` | Microsoft Foundry project API key |
| `ORCHESTRATOR_DEPLOYMENT` | `gpt-4.1` | Orchestrator model deployment |
| `WRITER_DEPLOYMENT` | `gpt-4.1` | Writer model deployment |
| `AGENT_ASSISTANT_ID` | `<agent-id>` | Design doc orchestrator ID |
| `FINAL_CONFIG_AGENT_ID` | `enfrasys-final-config-writer:2` | Final config writer agent ID |
| `CORS_ORIGINS` | optional | Not needed: pages reach the backend through the frontend's server |

> [!TIP]
> Make sure **Always On** is enabled under **Settings -> Configuration -> General settings** to eliminate container cold-start latency.

### 3. Frontend Deployment (Azure Web App)
**A push or merge to `main` deploys the Production frontend automatically**, through the GitHub workflow **Deploy frontend to Azure Production** (`.github/workflows/main_design-document-converter.yml`). Before anything reaches Azure it checks that:

- the source is the one validated on Azure Test (`release-source.txt`), and its backend version is released in the workflow's own list;
- the tests, the type check and the build pass, and the built site requires sign-in for Azure Resources, Microsoft 365 and saving Settings;
- the publish profile and the App Service settings belong to Production;
- the Production backend already runs the released version and accepts only requests from the frontend.

If a check fails, the running site is not changed. The workflow can also be started by hand; without **deploy** ticked it only checks.

Runtime settings are in the App Service. Values starting with `NEXT_PUBLIC_` are part of the build and come from the workflow and its repository variables. `NEXT_PUBLIC_DISABLE_AUTH` must be `false` on every hosted site.

### 4. Release and Rollback

1. Validate the version on Azure Test and get the written release approval.
2. In a pull request, add the backend version to `APPROVED_VERSIONS` in the workflow. The repository owner reviews it. Do not merge yet.
3. Give `latest` the validated digest, save the backend settings and check the version at `/api/health`.
4. Save the frontend settings, then merge. The workflow deploys the frontend.
5. If only a backend check failed, correct the backend and use **Re-run failed jobs**.

**Rollback, frontend:** revert the commit that caused the problem; the push deploys the state before it. Never revert the commit that introduced the present workflow.

**Rollback, backend:** give `latest` the image of the last released version again, from its archive, and restart the backend. Frontend and backend must fit together: the workflow refuses a frontend whose backend version is not running.

---

## 🖱️ User & Feature Guide

### 1. Authentication & Navigation
- Access the platform via your browser. The Dashboard, Generation History, Settings (reading) and the Design Document need no sign-in.
- Sign in with Microsoft to generate an Azure Resources or Microsoft 365 document and to save Settings.
- Use the collapsible left navigation sidebar to access:
  - **Dashboard:** Overall operational metrics, financial spending, and analytics.
  - **Generate -> Design Document:** Slide deck to Word document converter.
  - **Generate -> Final Configuration:** Azure live tenant audit to Word document converter.
  - **History:** Searchable ledger of all past generated documents.
  - **Settings:** Configurable AI model pricing and currency exchange rates.

### 2. Design Document Generator Workflow
1. **Upload Presentation:** Navigate to `/generate/design-document`. Drag and drop your `.pptx` architecture deck and optionally upload a client logo.
2. **Slide Previews & AI Context:** Review extracted slides, speaker notes, and detected diagrams. Click on individual slides to provide additional presenter context or instructions for the AI writer.
3. **Trigger Generation:** Click **"Start AI Processing"**. The multi-agent pipeline extracts content, analyzes visual diagrams with GPT-4o Vision, structures the Table of Contents, writes sections, compiles the markdown, and generates the final styled `.docx`.
4. **Document Review & Download:** View the document rendered in-browser via `docx-preview`. Inspect the dual-currency cost breakdown, optionally rename the document, and download the `.docx` file.

### 3. Final Configuration Document Generator Workflow
1. **Connect Client Tenant:** Navigate to `/generate/final-config`. Click **"Connect to Azure"** to authenticate to the customer tenant via MSAL (guest domain or tenant ID supported).
2. **Browse & Select Resources:** Explore the interactive ARM tree. Expand subscriptions and resource groups to select the specific deployed resources to document.
3. **Configure Project Information:** Enter the Project Title, Client Name, and upload an optional client logo.
4. **Generate & Audit:** Click **"Start Generation"**. The backend queries live ARM endpoints, extracts resource configuration blades, invokes Foundry AI agents to write executive service overviews, and builds the formal Word configuration document.

### 4. Executive Dashboard
- Review overall document production volume, total expenditure in MYR/USD, and total tokens consumed.
- Analyze monthly spending trends, volume fluctuations, and token spikes via the interactive Recharts visualization.
- Filter historical data by year and inspect generation counts by document category.

### 5. Document History & Soft-Delete Management
- Access `/history` to view all completed and in-progress documents.
- Review document names, document types, creation timestamps, and locked cost breakdowns.
- Use the row action menu (⋯) to:
  - **View Document:** Open the interactive review page for past documents.
  - **Download Document:** Directly download the `.docx` artifact from Azure Blob Storage.
  - **Delete Document:** Asks for confirmation, then removes this one document for everyone. A Design Document or Azure Resources document loses its files and keeps its record (`isDeleted: true`) for the Dashboard; a Microsoft 365 document loses its file and its record. The application cannot undo it and does not record who did it.

### 6. Pricing & Currency Settings
- Access `/settings` to adjust per-token pricing for Vision models, Foundry LLM agents, Content Understanding page rates, and the USD-to-MYR currency conversion rate.
- Changes are saved immediately to Cosmos DB and govern subsequent generation tasks. Saving needs a Microsoft sign-in.

---

## 📁 Project Structure

```
design-document-converter/
├── nextjs-frontend/                         # Next.js 16 Web Application (Frontend)
│   ├── app/
│   │   ├── (authenticated)/                 # Authenticated application layout & routes
│   │   │   ├── dashboard/page.tsx           # Executive analytics & spending dashboard
│   │   │   ├── generate/
│   │   │   │   ├── design-document/         # Design doc upload & task workflow
│   │   │   │   └── final-config/            # Final config ARM explorer & workflow
│   │   │   ├── history/                     # History table & [taskId] review routes
│   │   │   └── settings/                    # Pricing & currency settings page
│   │   ├── api/                             # Next.js Server-side API routes
│   │   │   ├── auth/[...nextauth]/          # Microsoft Entra ID authentication endpoint
│   │   │   ├── history/                     # History retrieval API (Cosmos DB)
│   │   │   ├── settings/                    # Pricing settings API (Cosmos DB)
│   │   │   └── tasks/[taskId]/              # Task deletion & proxy API
│   │   ├── layout.tsx                       # Root layout & providers
│   │   └── page.tsx                         # Landing / Entra ID login page
│   ├── components/                          # Reusable UI components
│   │   ├── auth/NextAuthProvider.tsx        # NextAuth session context provider
│   │   ├── layout/                          # Global Header & collapsible Sidebar
│   │   └── tasks/                           # SetupView, ProcessingView, ReviewView
│   ├── lib/
│   │   ├── cost.ts                          # Dual-currency cost resolution & formatting
│   │   └── msal.ts                          # Azure MSAL client authentication setup
│   ├── middleware.ts                        # Route protection & auth bypass middleware
│   └── package.json
│
├── python-backend-dev/                      # Local Development Backend (FastAPI)
│   ├── app_dev.py                           # Development FastAPI application entry point
│   ├── config.py                            # Shared configuration, paths & clients
│   ├── design_doc_agents.py                 # Design Doc AI extraction & Foundry agents
│   ├── final_config_agents.py               # Final Config ARM extraction & blade formatters
│   ├── final_config_docx.py                 # Word docx builder for Final Config
│   ├── doc_styles.py                        # Enfrasys Word styling & XML formats
│   ├── pricing.py                           # Cost snapshot calculations & DB loaders
│   ├── task_manager.py                      # Task state manager & Blob upload handler
│   └── migrate_is_deleted.py                # Cosmos DB soft-delete backfill script
│
├── python-backend-test/                     # Staging / Test Backend (Docker)
│   ├── app_test.py                          # Test FastAPI entry point
│   ├── Dockerfile                           # Docker configuration for test container
│   └── requirements.txt
│
├── python-backend-prod/                     # Production Backend (Docker)
│   ├── app.py                               # Production FastAPI entry point
│   ├── Dockerfile                           # Production Docker container definition
│   └── requirements.txt
│
├── scripts/                                 # Database & Maintenance Scripts
│   └── migrate_cosmos_tasks.py              # Safe Cosmos DB cleanup & backfill tool
│
├── Documentation/                           # User Documentation & Reference
│   ├── [Tutorial] Design Document Generator v1.docx
│   └── [Tutorial] Design Document Generator v2.docx
│
├── media/                                   # Application screenshots & UI diagrams
├── sample-testing-document/                 # Test PowerPoint presentations
└── deployment-command.txt                   # Rules for Docker images
```

---

## 🛠️ Database & Maintenance Scripts

### Soft-Delete & Task Migration
To ensure that existing tasks in Azure Cosmos DB properly support soft-deletion filtering on the History page while preserving metric reporting on the Dashboard:

```bash
# Dry run: previews tasks to update and creates a backup
python scripts/migrate_cosmos_tasks.py

# Execute: applies isDeleted=False backfill to existing tasks in Cosmos DB
python scripts/migrate_cosmos_tasks.py --execute
```

---

<div align="center">
  <em>Developed for <strong>Enfrasys Consulting Sdn Bhd</strong> by <strong>Muhammad Idzhans Khairi</strong></em>
</div>
