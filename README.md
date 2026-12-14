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

Upload a `.csv` file up to 10 MB and search across all columns. The file is parsed in the browser and is not sent to the server. Data is held in page memory and clears when the page is refreshed or closed; it is not shared between employees or devices.

## Temporary shared access

The configured credentials are shared by all employees and do not provide individual user accounts or an audit trail. Use this only for a temporary internal prototype. Before deployment, rotate the credentials and use an organization-ready identity provider or individual employee accounts.

## Vercel deployment

`vercel.json` selects the Next.js framework and `.next` build output, overriding a static `public` output directory. In Vercel Project Settings, use the repository root (`./`) as the Root Directory. Add `CAMPNAI_TEAM_EMAIL`, `CAMPNAI_TEAM_PASSWORD`, and `CAMPNAI_SESSION_SECRET` as Vercel Environment Variables for the environments you deploy, then redeploy. Vercel does not load `.env.example`; it is only a template. `.env.local` is intentionally not committed.