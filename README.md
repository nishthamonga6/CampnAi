# CampnAI

CampnAI's employee workspace: a shared team sign-in and a CSV upload/search dashboard.

## Run locally

Requirements: Node.js 20.9 or later.

```bash
npm install
cp .env.example .env.local
```

Set `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, and `CAMPNAI_SESSION_SECRET` in `.env.local`, then start the app:

```bash
npm run dev
```

Open [http://localhost:3000](http://localhost:3000). The dashboard is available after signing in.

## CSV workspace

Upload a `.csv` file up to 10 MB and search across all columns. The full file is parsed and kept in the browser. When an employee asks the AI assistant a question, the app sends the prompt, column summaries, and up to 40 relevant/sample rows to the configured AI provider. Avoid uploading personal or sensitive data. The CSV and chat history are not persisted; refreshing clears them.

## AI assistant

Choose `AI_PROVIDER=openai` or `AI_PROVIDER=anthropic`, then set the matching `OPENAI_API_KEY` or `ANTHROPIC_API_KEY`. Optional model overrides are `OPENAI_MODEL` and `ANTHROPIC_MODEL`. The API key is used only by the server-side chat route and is never exposed to the browser. AI requests may incur provider charges.

## Temporary shared access

The configured credentials are shared by all employees and do not provide individual user accounts or an audit trail. Use this only for a temporary internal prototype. Before deployment, rotate the credentials and use an organization-ready identity provider or individual employee accounts.

## Vercel deployment

`vercel.json` selects the Next.js framework and `.next` build output, overriding a static `public` output directory. In Vercel Project Settings, use the repository root (`./`) as the Root Directory. Add `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, `CAMPNAI_SESSION_SECRET`, `AI_PROVIDER`, and the selected provider's API key as Vercel Environment Variables for the environments you deploy, then redeploy. Vercel does not load `.env.example`; it is only a template. `.env.local` is intentionally not committed.