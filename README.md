# CampnAi

CampnAi's employee workspace: a shared team sign-in and a CSV upload/search dashboard.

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

Upload a `.csv` file up to 10 MB and search across all columns. The file is parsed and kept in the browser. When an employee asks the AI assistant a question, the app sends the prompt, column summaries, and up to 40 relevant/sample rows to the configured AI provider. Avoid uploading personal or sensitive data. The CSV and chat history are not persisted; refreshing clears them.

## AI assistant

Anthropic Claude is the default provider, using the `claude-opus-5-5` model through the official `@anthropic-ai/sdk`. Set `AI_PROVIDER=anthropic` and `ANTHROPIC_API_KEY` on the server (create the key at platform.claude.com; a claude.ai Pro/Max subscription does not include API access). Google Gemini and OpenAI remain optional alternatives. Optional model overrides are `GEMINI_MODEL`, `OPENAI_MODEL`, and `ANTHROPIC_MODEL`. API keys are used only by the server-side chat route and are never exposed to the browser. AI requests may incur provider charges. The assistant works without a CSV for general questions and uses uploaded CSV context when available.

## Temporary shared access

The configured credentials are shared by all employees and do not provide individual user accounts or an audit trail. Use this only for a temporary internal prototype. Before deployment, rotate the credentials and use an organization-ready identity provider or individual employee accounts.

## Run in production

Deploy on a Node.js host with Node.js 20.9 or later. Set `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, `CAMPNAI_SESSION_SECRET`, `AI_PROVIDER=anthropic`, and `ANTHROPIC_API_KEY` in the host's environment. Keep secrets in the host's environment settings; `.env.local` is for local development and should not be committed.

Build and start the production server with:

```bash
npm ci
npm run build
npm start
```

### Vercel

Use the Next.js framework preset and add `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, `CAMPNAI_SESSION_SECRET`, `AI_PROVIDER=anthropic`, and `ANTHROPIC_API_KEY` under the project's Environment Variables for Production (and Preview if needed). Save the variables and redeploy; environment changes do not affect existing deployments. Never use a `NEXT_PUBLIC_` prefix for the API key.