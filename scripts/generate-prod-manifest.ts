import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const scriptsDir = path.dirname(fileURLToPath(import.meta.url));
const addinDir = path.resolve(scriptsDir, '../apps/word-addin');
const devManifestPath = path.join(addinDir, 'manifest.xml');
const prodManifestPath = path.join(addinDir, 'manifest.prod.xml');
const publicManifestPath = path.join(addinDir, 'public/manifest.xml');
const installerManifestPath = path.resolve(
  scriptsDir,
  '../word-addin-installer/mcr-word-addin-manifest.xml',
);

// Distinct production GUID so users can keep both local dev and cloud add-ins side-by-side if desired.
const DEV_GUID = 'f6d4a9b2-7b2e-4c4b-9e6a-5a9d0b1c2d40';
const PROD_GUID = 'a8e1c4d7-3f52-49b8-9c14-7e2d5a8b0f61';

export function buildProductionManifestXml(baseOrigin: string): string {
  const cleanOrigin = baseOrigin.trim().replace(/\/+$/, '');
  if (!cleanOrigin.startsWith('https://')) {
    throw new Error(`Production Office Add-in origin must start with https:// (got "${cleanOrigin}").`);
  }
  const devXml = fs.readFileSync(devManifestPath, 'utf-8');
  return devXml
    .replace(`<Id>${DEV_GUID}</Id>`, `<Id>${PROD_GUID}</Id>`)
    .replaceAll('https://localhost:3001', cleanOrigin);
}

const cliOrigin = process.argv[2];
if (cliOrigin) {
  const xml = buildProductionManifestXml(cliOrigin);
  fs.writeFileSync(prodManifestPath, xml, 'utf-8');
  fs.writeFileSync(publicManifestPath, xml, 'utf-8');
  fs.mkdirSync(path.dirname(installerManifestPath), { recursive: true });
  fs.writeFileSync(installerManifestPath, xml, 'utf-8');
  console.log(`Wrote ${prodManifestPath}`);
  console.log(`Wrote ${publicManifestPath}`);
  console.log(`Wrote ${installerManifestPath}`);
}
