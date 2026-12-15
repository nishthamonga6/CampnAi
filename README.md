# CampnAi

CampnAi's employee workspace: a shared team sign-in and a CSV upload/search dashboard.

## Run locally

Requirements: Node.js 20.9 or later.

```bash
npm install
cp .env.example .env.local
```

Set `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, `CAMPNAI_SESSION_SECRET`, and `MONGODB_URI` in `.env.local`. Set `MONGODB_DB=campnai` unless you want to use another database, then start the app:

```bash
npm run dev
```

Open [http://localhost:3000](http://localhost:3000). The dashboard is available after signing in.

## Sheets workspace

Upload CSV or Excel (`.xlsx`) files up to 10 MB; each becomes a sheet in a workbook. The grid supports editing, formulas (SUM, SUMIF(S), COUNTIF(S), AVERAGEIF(S), MINIFS/MAXIFS, IF/IFS, VLOOKUP/XLOOKUP/INDEX/MATCH, text and date functions), fonts, colors, borders, alignment, number/date/currency formats, merges, frozen panes, column resizing, alternating rows, conditional formatting, dropdowns and other data validation, filters, multiple sheets, undo/redo, and copy/paste. Export the workbook as `.xlsx` (keeps formatting, formulas, rules and dropdowns) or a sheet as CSV (raw values only).

The shared team workbook is stored in MongoDB and is available across devices using the team sign-in. Imported CSV/Excel sheet data and subsequent workbook edits are saved together. Original uploaded file contents are stored in compressed chunks in the `csv_file_chunks` collection; uploaded file names are listed under **All CSV Files** and select their associated sheet when opened. AI conversation history is also saved in the shared MongoDB workspace. A local IndexedDB backup is kept for workbook and history migration. If MongoDB has no workbook yet, an existing workbook in the first browser to connect is copied to MongoDB; after that, MongoDB is authoritative. When MongoDB is temporarily unavailable, the dashboard opens the browser backup in local-only mode and displays synchronization errors instead of hiding the assistant or editor.

## AI assistant

Anthropic Claude is the default provider, using the `claude-opus-5-5` model through the official `@anthropic-ai/sdk`. Set `AI_PROVIDER=anthropic` and `ANTHROPIC_API_KEY` on the server (create the key at platform.claude.com; a claude.ai Pro/Max subscription does not include API access). API keys are used only by server routes and are never exposed to the browser. AI requests may incur provider charges.

With Claude, the assistant (`/api/ai/assistant`) answers general questions and works on the workbook through tools: formatting, conditional formatting, resizing, merging, sheets, rows/columns, sorting, filtering, cleaning, formulas, summary tables, data validation, templates, export and undo. Attach a reference Excel/CSV file or a screenshot to copy its format; formats can be saved as templates and set as the default for future imports. Tools run on the server against a copy of the workbook, and the browser replays only the confirmed operations; structural changes are shown as a preview to apply or discard. When asked, the workbook, recent chat and attachments are sent to Claude. Charts are not supported yet.

With `AI_PROVIDER=gemini` or `openai`, the assistant falls back to question answering over a summary of the active sheet (`/api/ai/chat`), without editing tools. Optional model overrides are `GEMINI_MODEL`, `OPENAI_MODEL`, and `ANTHROPIC_MODEL`.

Run the workbook engine tests with `node --test src/lib/workbook/*.test.mjs`.

## Temporary shared access

The configured credentials are shared by all employees and do not provide individual user accounts or an audit trail. Use this only for a temporary internal prototype. Before deployment, rotate the credentials and use an organization-ready identity provider or individual employee accounts.

## Run in production

Deploy on a Node.js host with Node.js 20.9 or later. Set `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, `CAMPNAI_SESSION_SECRET`, `MONGODB_URI`, `MONGODB_DB=campnai`, `AI_PROVIDER=anthropic`, and `ANTHROPIC_API_KEY` in the host's environment. Keep secrets in the host's environment settings; `.env.local` is for local development and should not be committed.

Build and start the production server with:

```bash
npm ci
npm run build
npm start
```

### Vercel

Use the Next.js framework preset and add `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, `CAMPNAI_SESSION_SECRET`, `MONGODB_URI`, `MONGODB_DB=campnai`, `AI_PROVIDER=anthropic`, and `ANTHROPIC_API_KEY` under the project's Environment Variables for Production (and Preview if needed). Save the variables and redeploy; environment changes do not affect existing deployments. Never use a `NEXT_PUBLIC_` prefix for database or API credentials.