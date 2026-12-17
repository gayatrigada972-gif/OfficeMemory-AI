# OfficeMemory AI — Intelligent Microsoft Office Agent

> **"Your Work Remembers. Your AI Learns."**

OfficeMemory AI is a full-stack workplace productivity agent that connects Microsoft Office workflows (Word, Excel, PowerPoint, Outlook, and Teams) with persistent per-user AI memory powered by **Vectorize Hindsight** and **Groq LLM inference**.

---

## Core Architecture

- **Frontend:** React 19, TypeScript, Vite, Tailwind CSS v4, Lucide Icons, Recharts
- **Backend:** Node.js + Express (`server.ts`), REST API, Multer file upload validation
- **Persistent AI Memory:** `@vectorize-io/hindsight-client` (`retain`, `recall`, `reflect`, `listMemories`, `getAgentStats`, `updateMemory`) with isolated per-user memory banks (`officememory_<userId>`)
- **LLM Inference:** `groq-sdk` (`openai/gpt-oss-120b` with fallback to `qwen/qwen3-32b`) + structured tool calling
- **Database:** MongoDB (`users`, `documents`, `tasks`, `meetings`, `conversations`, `integrations`) with automatic persisted local store fallback when `MONGODB_URI` is unset
- **Office File Engines:**
  - **Word:** `mammoth` (DOCX text extraction) & `docx` (downloadable `.docx` generation)
  - **Excel:** `xlsx` (XLSX/CSV statistical parsing, anomaly detection, downloadable `.xlsx` multi-sheet reports)
  - **PowerPoint:** `pptxgenjs` (downloadable `.pptx` executive slide decks)
- **Microsoft Integration:** Microsoft Entra ID OAuth 2.0 (Authorization Code + PKCE) + Microsoft Graph API (`Mail.Read`, `Mail.Send`, `Files.Read`) with explicit separation between live Microsoft data and Demo Sample data

---

## Environment Variables

Configure these in AI Studio (**Settings > Secrets**) or `.env`:

| Variable | Description |
| --- | --- |
| `GROQ_API_KEY` | Groq API key for LLM inference |
| `GROQ_MODEL` | Optional model override (default: `openai/gpt-oss-120b`) |
| `HINDSIGHT_API_KEY` | Vectorize Hindsight API key (`hsk_...`) |
| `HINDSIGHT_BASE_URL` | Hindsight API URL (default: `https://api.hindsight.vectorize.io`) |
| `MONGODB_URI` | MongoDB connection string (Atlas or self-hosted) |
| `MONGODB_DB_NAME` | MongoDB database name (default: `officememory_ai`) |
| `MICROSOFT_CLIENT_ID` | Microsoft Entra ID App Client ID |
| `MICROSOFT_CLIENT_SECRET` | Microsoft Entra ID App Client Secret |
| `MICROSOFT_TENANT_ID` | Entra ID Tenant (`common` or specific tenant ID) |
| `APP_URL` | Public URL of the app (injected automatically by AI Studio) |

---

## Installation & Running Locally

```bash
npm install
npm run dev
```

Build for production:

```bash
npm run build
npm start
```

---

## API Documentation

### Authentication
- `POST /api/auth/register` — Create an isolated user account (`scrypt` password hash + Bearer token)
- `POST /api/auth/login` — Authenticate and receive session Bearer token
- `POST /api/auth/demo` — Launch pre-seeded demo workspace (`Alex Morgan`)
- `GET /api/auth/me` — Verify active session

### Hindsight Memory
- `POST /api/memory/retain` — Store durable preference, decision, or work context into user's Hindsight bank
- `POST /api/memory/recall` — Retrieve relevant historical facts with multi-strategy search
- `POST /api/memory/reflect` — Synthesize insights across the user's memory bank
- `GET /api/memory/list` — List stored memory units (filterable by category/query)
- `GET /api/memory/stats` — Bank statistics and memory activity timeline
- `DELETE /api/memory/:id` — Soft-invalidate / remove a stored memory

### AI Workspace & Memory Evolution Lab
- `POST /api/ai/chat` — 10-step agent workflow (classify -> recall -> query DB -> Groq tool-calling -> retain -> return memory trace)
- `POST /api/ai/summarize` — Memory-aware summarization
- `POST /api/ai/generate-report` — Personalized report generation
- `GET /api/lab/runs` / `POST /api/lab/run-step` / `POST /api/lab/reset` — Side-by-side Stateless vs Hindsight comparison

### Office Modules & Integrations
- `POST /api/documents/upload` & `POST /api/word/generate-docx` — DOCX upload & downloadable `.docx` generation
- `POST /api/excel/analyze` & `POST /api/excel/generate-report` — XLSX/CSV analytics & downloadable `.xlsx` report
- `POST /api/powerpoint/generate-outline` & `POST /api/powerpoint/generate` — Slide deck generation & downloadable `.pptx`
- `GET /api/outlook/messages`, `POST /api/outlook/draft-reply`, `POST /api/outlook/send` — Outlook triage & confirmation-gated sending
- `POST /api/meetings/upload-transcript`, `POST /api/meetings/summarize`, `GET /api/meetings/history` — Teams meeting intelligence
- `GET /api/tasks`, `POST /api/tasks`, `PATCH /api/tasks/:id`, `DELETE /api/tasks/:id` — Smart Task Manager
- `GET /api/integrations/microsoft/connect`, `GET /auth/callback` — Microsoft Entra ID OAuth 2.0 flow

---

## Hackathon Demo Flow (3–5 Minutes)

1. Sign in via **Enter Demo Workspace** or register a fresh isolated account.
2. Open **Memory Evolution Lab** and click **Run Step 1** (`"I prefer short reports with bullet points."`) to store the formatting rule in Hindsight.
3. Click **Run Step 2** (`"Prepare a project progress report."`) and compare the generic stateless output with OfficeMemory AI's concise bulleted output.
4. Click **Run Step 3** (`"For financial reports, always include a comparison table."`) and **Run Step 4** (`"Prepare my financial report."`) to observe multi-preference composition.
5. Open **Teams Intelligence**, load the sample transcript, click **Analyze & Retain in Hindsight**, and query `"What did we decide about the marketing project?"`.
6. Export real deliverables from **Word Assistant** (`.docx`), **Excel Assistant** (`.xlsx`), and **PowerPoint Assistant** (`.pptx`).
