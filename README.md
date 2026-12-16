# CampnAi

CampnAi's CSV and Excel workspace for verified `@campnai.com` accounts.

## Run locally

Requirements: Node.js 20.9 or later.

```bash
npm install
cp .env.example .env.local
```

Set `CAMPNAI_SESSION_SECRET`, `MONGODB_URI`, `RESEND_API_KEY`, `CAMPNAI_EMAIL_FROM`, and `CAMPNAI_APP_URL` in `.env.local`. The Resend sender address must be verified by Resend. Set `MONGODB_DB=campnai` unless you want to use another database, then start the app:

```bash
npm run dev
```

Open [http://localhost:3000](http://localhost:3000). The dashboard is available after signing in.

## Sheets workspace

Upload CSV or Excel (`.xlsx`) files up to 10 MB; each becomes a sheet in a workbook. The grid supports editing, formulas (SUM, SUMIF(S), COUNTIF(S), AVERAGEIF(S), MINIFS/MAXIFS, IF/IFS, VLOOKUP/XLOOKUP/INDEX/MATCH, text and date functions), fonts, colors, borders, alignment, number/date/currency formats, merges, frozen panes, column resizing, alternating rows, conditional formatting, dropdowns and other data validation, filters, multiple sheets, undo/redo, and copy/paste. Export the workbook as `.xlsx` (keeps formatting, formulas, rules and dropdowns) or a sheet as CSV (raw values only).

Accounts are restricted to `@campnai.com` and require email verification. Passwords are stored as salted scrypt hashes in MongoDB; verification tokens are stored as hashes and expire after 30 minutes. Signup emails are sent with Resend. Configure `RESEND_API_KEY`, a verified `CAMPNAI_EMAIL_FROM`, and the public `CAMPNAI_APP_URL` before enabling signup.

The dashboard has two workspaces. **Main shared** is one live workbook and file list visible to all verified CampnAi accounts; edits are visible to everyone. **My workspace** keeps new uploads private, but also shows files from Main shared. Editing a Main shared file from My workspace syncs that sheet back to Main shared. Concurrent edits to the same workbook are detected; users are asked before overwriting a newer version. AI chat history remains private per account. On first access, the app copies the legacy `CAMPNAI_TEAM_EMAIL` workbook, file records, and original file chunks into Main shared if no shared workspace exists; the legacy personal data is preserved.

Workbooks and CSV file records are stored in MongoDB under per-workspace keys, while browser IndexedDB keeps separate scoped backups. When MongoDB is temporarily unavailable, the dashboard opens its matching browser backup in local-only mode and displays synchronization errors instead of hiding the assistant or editor.

## AI assistant

Google Gemini is the default provider. Set `AI_PROVIDER=gemini` and `GEMINI_API_KEY` on the server, with `GEMINI_MODEL` set to a model available to your Google AI Studio project. API keys are used only by server routes and are never exposed to the browser. AI requests may incur provider charges.

The assistant (`/api/ai/assistant`) answers general questions and works on the workbook through tools: formatting, conditional formatting, resizing, merging, sheets, rows/columns, sorting, filtering, cleaning, formulas, summary tables, data validation, templates, export and undo. Attach a reference Excel/CSV file or a screenshot to copy its format; formats can be saved as templates and set as the default for future imports. Tools run on the server against a copy of the workbook, and the browser replays only the confirmed operations; structural changes are shown as a preview to apply or discard. When asked, the workbook, recent chat and attachments are sent to Google Gemini. Charts are not supported yet.

`AI_PROVIDER=anthropic` is also supported with `ANTHROPIC_API_KEY`; `AI_PROVIDER=openai` supports workbook editing tools. Optional model overrides are `GEMINI_MODEL`, `OPENAI_MODEL`, and `ANTHROPIC_MODEL`.

Run the workbook engine tests with `node --test src/lib/workbook/*.test.mjs`.

## Run in production

Deploy on a Node.js host with Node.js 20.9 or later. Set `CAMPNAI_SESSION_SECRET`, `CAMPNAI_APP_URL`, `CAMPNAI_EMAIL_FROM`, `RESEND_API_KEY`, `MONGODB_URI`, `MONGODB_DB=campnai`, and your AI provider configuration in the host's environment. `CAMPNAI_TEAM_EMAIL` is an optional legacy workspace-migration setting; sign-in always requires a verified account. Keep secrets in the host's environment settings; `.env.local` is for local development and should not be committed.

Build and start the production server with:

```bash
npm ci
npm run build
npm start
```

### Vercel

Use the Next.js framework preset and add `CAMPNAI_SESSION_SECRET`, `CAMPNAI_APP_URL`, `CAMPNAI_EMAIL_FROM`, `RESEND_API_KEY`, `MONGODB_URI`, `MONGODB_DB=campnai`, and your AI provider settings under the project's Environment Variables for Production (and Preview if needed). Set `CAMPNAI_TEAM_EMAIL` only to migrate existing content to Main shared. Save the variables and redeploy; environment changes do not affect existing deployments. Never use a `NEXT_PUBLIC_` prefix for database or API credentials.