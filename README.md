# Mendeley Citation Reconciler (MCR) v2.0

Mendeley Citation Reconciler (MCR) scans Microsoft Word (`.docx`) manuscripts containing plain-text academic citations (for example, `(Smith et al., 2020)` or `Smith et al. (2020)`), matches them against a researcher's Mendeley Reference Manager library or an offline RIS/BibTeX export, provides an interactive review workspace for ambiguous matches, and converts approved citations into editable, style-switchable smart citation Content Controls (`APA 7th`, `Harvard`, `Vancouver`, `Vancouver - AMA`, `IEEE`, `Nature`).

MCR requires **no MCR user account, registration, or cloud manuscript upload**. All `.docx` parsing, citation extraction, matching, and OOXML rewriting run locally in memory inside your browser or Microsoft Word task pane.

---

## Monorepo Structure

| Package / App | Path | Purpose |
| --- | --- | --- |
| `@mcr/core` | `packages/core` | Pure TypeScript engine (DOCX reader/writer, bibliography miner, dynamic renormalized matcher, Mendeley OAuth 2.0 + PKCE client, RIS/BibTeX importers, `MendeleyCiteAdapter` & `CslStandaloneAdapter`, SHA-256 preservation verifier). |
| `@mcr/ui` | `packages/ui` | Shared academic design tokens (`tokens.css`), Lucide-style SVG icons, theme switcher, and Mendeley credential helper. |
| `@mcr/web-app` | `apps/web-app` | Standalone Browser Edition (`https://mendeley-cr.vercel.app/`). Works 100% client-side in any modern browser without Microsoft Word installed. |
| `@mcr/word-addin` | `apps/word-addin` | Microsoft Word Task Pane Add-in (`https://mcr-word-addin.vercel.app/`). Integrates directly with Microsoft Word via Office.js (`WordApi 1.3`) and includes a browser Preview Mode fallback. |
| `scripts/` | `scripts/` | OOXML inspection (`inspect-mendeley.ts`), DOCX diffing (`diff-docx.ts`), and production manifest generator (`generate-prod-manifest.ts`). |

---

## Output Modes & Honest Compatibility Gate

1. **Mode 1 — Native Mendeley Cite v3 (`mendeley-cite`):**
   Used automatically when every approved reference has a verified Mendeley Document UUID (`mendeley_uuid`). Writes genuine `MENDELEY_CITATION_v3_<base64>` and `MENDELEY_BIBLIOGRAPHY` Content Controls alongside synchronized `word/webextensions/webextension1.xml` metadata.
2. **Mode 2 — MCR-Managed Standalone CSL (`csl-standalone`):**
   Used automatically when importing offline `.ris` or `.bib` libraries without Mendeley UUIDs (never fabricates fake Mendeley UUIDs). Embeds canonical CSL-JSON metadata in `MCR_CSL_CITATION_v2_<base64>` Content Controls for offline `citeproc-js` style switching.

---

## Installing & Sideloading the Microsoft Word Add-in

### 1. Locate the Appropriate Manifest File

- **Cloud-Hosted Production Manifest (Recommended for daily use — no local terminal required):**
  `apps/word-addin/manifest.prod.xml` (points to `https://mcr-word-addin.vercel.app`, Add-in ID `a8e1c4d7-3f52-49b8-9c14-7e2d5a8b0f61`).
- **Local Development Manifest (For local code changes on `https://localhost:3001`):**
  `apps/word-addin/manifest.xml` (Add-in ID `f6d4a9b2-7b2e-4c4b-9e6a-5a9d0b1c2d40`).

> **Note:** MCR is currently distributed via sideloading / organizational catalog deployment and has not been published to the public Microsoft AppSource store.

### 2. Load the Add-in into Microsoft Word

#### Method A — Microsoft Word on the Web (Fastest, Cross-Platform)
1. Open any `.docx` manuscript in **Word on the Web** (Office.com / OneDrive).
2. On the ribbon, select **Home → Add-ins → More Add-ins** (or **Insert → Add-ins**).
3. Select **My Add-ins → Upload My Add-in**.
4. Browse to `apps/word-addin/manifest.prod.xml` and click **Upload**.

#### Method B — Microsoft Word Desktop on Windows (Persistent Trusted Shared Folder)
1. Create a local folder such as `C:\WordAddins` and copy `apps/word-addin/manifest.prod.xml` into it.
2. Right-click `C:\WordAddins` → **Properties → Sharing → Share…**, share it with your Windows account, and copy the network path (e.g., `\\YOUR-PC-NAME\WordAddins`).
3. Open Microsoft Word → **File → Options → Trust Center → Trust Center Settings… → Trusted Add-in Catalogs**.
4. Paste `\\YOUR-PC-NAME\WordAddins` into **Catalog Url**, click **Add catalog**, check **Show in Menu**, click **OK**, and restart Microsoft Word completely.
5. Open your manuscript, go to **Home → Add-ins → More Add-ins → Shared Folder**, select **Mendeley Citation Reconciler**, and click **Add**.

#### Method C — Local Development Sideloading (Windows Desktop)
```powershell
# 1. Install trusted localhost HTTPS certificates (once per machine)
npx -y office-addin-dev-certs install

# 2. Start the Word Add-in HTTPS dev server on port 3001
npm run dev:word-addin

# 3. In a second terminal, sideload the local manifest into Word Desktop
npm run sideload:word-addin
```

### 3. Open the MCR Task Pane & Verify Word Live Mode

1. In Microsoft Word, open the **References** tab on the top ribbon.
2. In the **MCR v2.0** group, click **Reconcile Citations** to open the right-hand MCR task pane.
3. Check the status badge in the top-right corner of the MCR task pane header:
   - **`Word Live`** (green badge): Confirms Office.js is actively connected to your open Word document (`WordApi 1.3`). Scanning reads the live document, **Locate in Word** highlights citations directly on the page, and **Convert** writes Content Controls in place.
   - **`Preview Mode`** (neutral badge): Shown only when `https://mcr-word-addin.vercel.app/` is opened directly in a normal web browser outside Microsoft Word, using an in-memory sandbox document.

---

## Using MCR: Two Reference Library Options

### Option 1 — Offline Reference Library (RIS / BibTeX — No API Credentials Needed)

1. Export your references or collection from Mendeley Reference Manager, Zotero, or EndNote as `.ris` or `.bib`.
2. Open the **Library** tab in MCR.
3. Under **Offline Reference Library (RIS / BibTeX)**, click **Import .ris / .bib File** (or expand **Paste RIS or BibTeX entries manually** to paste raw entries and choose **Import Library (Replace)** or **Append Entries**).
4. Switch to **Review**, click **Scan Document**, review any **Ambiguous** matches, and click **Proceed to Convert**.

### Option 2 — Direct Mendeley Reference Manager Integration (OAuth 2.0 + PKCE)

Connecting directly to Mendeley imports your folders/groups along with verified **Mendeley Document UUIDs**, enabling **Mode 1 (Native Mendeley Cite v3)** output.

#### Obtaining Mendeley Developer Credentials
1. Sign in at [https://dev.mendeley.com/myapps.html](https://dev.mendeley.com/myapps.html) with your Mendeley / Elsevier account.
2. Under **Register a new app**:
   - **Application name:** `Mendeley Citation Reconciler` (or any name)
   - **Description:** `Personal academic citation reconciliation`
   - **Redirect URL:** Copy the exact **Redirect URI** shown under **Advanced Settings** in MCR:
     - Web App: `https://mendeley-cr.vercel.app/oauth-callback.html`
     - Word Add-in: `https://mcr-word-addin.vercel.app/oauth-callback.html`
     - Local Dev Add-in: `https://localhost:3001/oauth-callback.html`
3. Check **I accept the new Terms and Conditions**, click **Generate secret**, copy the generated **Client Secret**, and click **Submit** to obtain your numeric **Client ID**.

#### Connecting in MCR
- **Per-Session Researcher Setup (Zero Server Config):**
  In the **Library** tab, expand **Advanced Settings** under **Mendeley Reference Manager**, enter your **Client ID** and **Client Secret**, and click **Connect to Mendeley**.
  *Security Note:* Client secrets and OAuth bearer tokens are held **strictly in volatile JavaScript memory** for the active session. They are never compiled into the frontend bundle, written to `localStorage`, or logged.
- **Deployment-Wide Server Setup (Optional on Vercel):**
  Set `MENDELEY_CLIENT_ID` and `MENDELEY_CLIENT_SECRET` in your Vercel project's **Environment Variables**. The stateless `/api/mendeley-oauth-token` serverless proxy performs the confidential Basic Auth token exchange server-side (`manuscriptDataAccepted: false`) without exposing the secret to browsers.

---

## Development, Building & Testing

```powershell
# Typecheck all packages and apps
npm run typecheck

# Build production bundles for Word Add-in and Standalone Web App
npm run build

# Run full unit and integration test suite (Vitest + Testing Library)
npm test

# Validate Office Add-in XML manifests
npm run validate:word-addin
npm run validate:word-addin:prod
```
