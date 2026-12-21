# Mendeley Citation Reconciler (MCR) v2.0

Mendeley Citation Reconciler (MCR) scans Microsoft Word (`.docx`) manuscripts containing plain-text academic citations (for example, `(Smith et al., 2020)` or `Smith et al. (2020)`), matches them against a researcher's Mendeley Reference Manager library or an offline RIS/BibTeX export, provides an interactive review workspace for ambiguous matches, and converts approved citations into editable, style-switchable smart citation Content Controls across **16 built-in CSL 1.0.2 formats** (`APA 7th`, `Harvard`, `Chicago 17th`, `MLA 9th`, `Vancouver`, `Vancouver - AMA`, `IEEE`, `Nature`, `Science`, `Cell`, `ACS`, `PLOS`, `The Lancet`, `Elsevier - Harvard`, `Elsevier Numbered`, `Springer`) — plus seamless native handoff to **Mendeley Cite** for 8,000+ additional journal styles.

MCR requires **no MCR user account, registration, or cloud manuscript upload**. All `.docx` parsing, citation extraction, matching, and OOXML rewriting run locally in memory inside your browser or Microsoft Word task pane.

---

## Quick Access for Researchers (No Source-Code Download Needed)

You do **not** need to clone this repository or install Node.js to use MCR.

### Option A — Add MCR Directly to Microsoft Word (Add-in Only)

Because the MCR Word Add-in is hosted live over HTTPS (`https://mcr-word-addin.vercel.app`), Microsoft Word only needs the lightweight XML manifest once — after that, **Reconcile Citations** stays permanently on your Word **References** tab and receives updates automatically.

#### 1. Windows Word Desktop — One-Command Install (Zero File Download)
Open **PowerShell** on Windows and run:
```powershell
irm https://mcr-word-addin.vercel.app/install.ps1 | iex
```
*(Or download [`word-addin-installer/Install-MCR-Word-Addin.cmd`](./word-addin-installer/Install-MCR-Word-Addin.cmd) from this repository and double-click it.)*

Then close and reopen Microsoft Word, open the **References** tab on the top ribbon, and click **Reconcile Citations** (`MCR v2.0`).
To remove it later, run `irm https://mcr-word-addin.vercel.app/uninstall.ps1 | iex` (or double-click `Uninstall-MCR-Word-Addin.cmd`).

#### 2. Mac Word Desktop
Open **Terminal** on macOS and run:
```bash
mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef && curl -fsSL https://mcr-word-addin.vercel.app/manifest.xml -o ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/mcr-word-addin-manifest.xml
```
Restart Microsoft Word, open **Home → Add-ins → My Add-ins**, and select **Mendeley Citation Reconciler**.

#### 3. Microsoft Word on the Web (Office.com / OneDrive)
1. Download [`word-addin-installer/mcr-word-addin-manifest.xml`](./word-addin-installer/mcr-word-addin-manifest.xml) (or save `https://mcr-word-addin.vercel.app/manifest.xml`).
2. Open your `.docx` document in **Word on the Web**.
3. Click **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**, select `mcr-word-addin-manifest.xml`, and click **Upload**.

---

### Option B — Standalone Browser Web App (Works Without Word, Including Google Docs Manuscripts)

Open **[https://mendeley-cr.vercel.app/](https://mendeley-cr.vercel.app/)** in any browser:
1. Upload a `.docx` manuscript (for **Google Docs** manuscripts: click **File → Download → Microsoft Word (.docx)** in Google Docs first).
2. Connect Mendeley or import a `.ris` / `.bib` file.
3. Review matches, convert into any of the **16 built-in citation styles**, and download the reconciled `.docx`.

---

## Monorepo Structure

| Package / App | Path | Purpose |
| --- | --- | --- |
| `@mcr/core` | `packages/core` | Pure TypeScript engine (DOCX reader/writer, bibliography miner, dynamic renormalized matcher, Mendeley OAuth 2.0 + PKCE client, RIS/BibTeX importers, `MendeleyCiteAdapter` & `CslStandaloneAdapter`, 16 bundled CSL 1.0.2 styles, SHA-256 preservation verifier). |
| `@mcr/ui` | `packages/ui` | Shared academic design tokens (`tokens.css`), Lucide-style SVG icons, theme switcher, and Mendeley credential helper. |
| `@mcr/web-app` | `apps/web-app` | Standalone Browser Edition (`https://mendeley-cr.vercel.app/`). Works 100% client-side in any modern browser without Microsoft Word installed. |
| `@mcr/word-addin` | `apps/word-addin` | Microsoft Word Task Pane Add-in (`https://mcr-word-addin.vercel.app/`). Integrates directly with Microsoft Word via Office.js (`WordApi 1.3`) and includes a browser Preview Mode fallback. |
| `word-addin-installer/` | `word-addin-installer/` | Standalone end-user manifest (`mcr-word-addin-manifest.xml`) and zero-Node.js Windows `.cmd` installer/uninstaller scripts. |
| `scripts/` | `scripts/` | OOXML inspection (`inspect-mendeley.ts`), DOCX diffing (`diff-docx.ts`), and production manifest generator (`generate-prod-manifest.ts`). |

---

## Output Modes & Honest Compatibility Gate

1. **Mode 1 — Native Mendeley Cite v3 (`mendeley-cite`):**
   Used automatically when every approved reference has a verified Mendeley Document UUID (`mendeley_uuid`). Writes genuine `MENDELEY_CITATION_v3_<base64>` and `MENDELEY_BIBLIOGRAPHY` Content Controls alongside synchronized `word/webextensions/webextension1.xml` metadata — allowing direct handoff into **Mendeley Cite** (`References → Mendeley Cite`) for 8,000+ specialized journal styles.
2. **Mode 2 — MCR-Managed Standalone CSL (`csl-standalone`):**
   Used automatically when importing offline `.ris` or `.bib` libraries without Mendeley UUIDs (never fabricates fake Mendeley UUIDs). Embeds canonical CSL-JSON metadata in `MCR_CSL_CITATION_v2_<base64>` Content Controls for instant switching across all 16 built-in styles.

---

## Using MCR: Two Reference Library Options

### Option 1 — Offline Reference Library (RIS / BibTeX — No API Credentials Needed)

1. Export your references or collection from Mendeley Reference Manager, Zotero, or EndNote as `.ris` or `.bib`.
2. Open the **Library** tab in MCR.
3. Under **Offline Reference Library (RIS / BibTeX)**, click **Import .ris / .bib File** (or expand **Paste RIS or BibTeX entries manually**).
4. Switch to **Review**, click **Scan Document**, review any **Ambiguous** matches, and click **Proceed to Convert**.

### Option 2 — Direct Mendeley Reference Manager Integration (OAuth 2.0 + PKCE)

1. Sign in at [https://dev.mendeley.com/myapps.html](https://dev.mendeley.com/myapps.html) with your Mendeley / Elsevier account.
2. Under **Register a new app**:
   - **Application name:** `Mendeley Citation Reconciler` (or any name)
   - **Description:** `Personal academic citation reconciliation`
   - **Redirect URL:** Copy the exact **Redirect URI** shown under **Advanced Settings** in MCR:
     - Word Add-in: `https://mcr-word-addin.vercel.app/oauth-callback.html`
     - Web App: `https://mendeley-cr.vercel.app/oauth-callback.html`
     - Local Dev Add-in: `https://localhost:3001/oauth-callback.html`
3. Check **I accept the new Terms and Conditions**, click **Generate secret**, copy the generated **Client Secret**, and click **Submit** to obtain your numeric **Client ID**.
4. In MCR's **Library** tab, open **Advanced Settings**, enter your **Client ID** and **Client Secret** (kept strictly in volatile session memory — never stored in `localStorage` or bundled), and click **Connect to Mendeley**.

---

## Local Development, Building & Testing (For Contributors)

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

# Local HTTPS Word Add-in development (port 3001)
npx -y office-addin-dev-certs install
npm run dev:word-addin
npm run sideload:word-addin
```
