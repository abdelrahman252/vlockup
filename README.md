# Order Lookup Tool

Upload two Excel sheets and instantly find missing, deduplicated orders.

## Run locally

```bash
npm install
npm run dev
```

Open [http://localhost:3000](http://localhost:3000)

## Deploy to Vercel

1. Push this folder to a GitHub repo
2. Go to [vercel.com](https://vercel.com) → New Project
3. Import your GitHub repo
4. Click Deploy — done!

No environment variables needed. Everything runs in the browser.

## How it works

- **Sheet A** = your System reference (e.g. 100 orders)
- **Sheet B** = your SAP/sub list (e.g. 150 orders)
- The tool finds every order in Sheet B that's **not** in Sheet A
- Duplicates are removed — each missing order appears only once
- Download the result as a clean `.xlsx` file
