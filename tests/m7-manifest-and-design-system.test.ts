import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { parseXmlDocument } from '../packages/core/src/index.js';

const rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

function collectSourceFiles(dir: string): string[] {
  const out: string[] = [];
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      out.push(...collectSourceFiles(full));
    } else if (/\.(ts|tsx|css|html)$/.test(entry.name)) {
      out.push(full);
    }
  }
  return out;
}

describe('Word Add-in Manifests, Office.js Loading & Design System Integrity', () => {
  it('validates dev and production Word Add-in manifests, AppDomains, and PNG icon dimensions', () => {
    const devXml = fs.readFileSync(path.join(rootDir, 'apps/word-addin/manifest.xml'), 'utf-8');
    const prodXml = fs.readFileSync(
      path.join(rootDir, 'apps/word-addin/manifest.prod.xml'),
      'utf-8',
    );
    const publicProdXml = fs.readFileSync(
      path.join(rootDir, 'apps/word-addin/public/manifest.xml'),
      'utf-8',
    );
    const installerProdXml = fs.readFileSync(
      path.join(rootDir, 'word-addin-installer/mcr-word-addin-manifest.xml'),
      'utf-8',
    );

    expect(prodXml).toBe(publicProdXml);
    expect(prodXml).toBe(installerProdXml);

    for (const [label, xml, expectedOrigin] of [
      ['dev', devXml, 'https://localhost:3001'],
      ['prod', prodXml, 'https://mcr-word-addin.vercel.app'],
    ] as const) {
      const doc = parseXmlDocument(xml);
      expect(doc.documentElement?.localName).toBe('OfficeApp');
      expect(xml, `${label} manifest host`).toContain('<Host Name="Document"/>');
      expect(xml, `${label} manifest WordApi 1.3`).toContain('<Set Name="WordApi" MinVersion="1.3"/>');
      expect(xml, `${label} manifest permissions`).toContain('<Permissions>ReadWriteDocument</Permissions>');
      expect(xml, `${label} manifest Mendeley API domain`).toContain(
        '<AppDomain>https://api.mendeley.com</AppDomain>',
      );
      expect(xml, `${label} manifest Elsevier Auth domain`).toContain(
        '<AppDomain>https://id.elsevier.com</AppDomain>',
      );
      expect(xml, `${label} manifest Mendeley web domain`).toContain(
        '<AppDomain>https://www.mendeley.com</AppDomain>',
      );
      expect(xml, `${label} taskpane URL`).toContain(`${expectedOrigin}/index.html`);
      expect(xml, `${label} PNG icons only (no SVG in Office manifest)`).not.toContain('.svg');
    }

    // Verify all 4 PNG icons have valid PNG signatures and exact pixel dimensions in IHDR
    for (const size of [16, 32, 64, 80]) {
      const pngBuf = fs.readFileSync(
        path.join(rootDir, `apps/word-addin/public/assets/icon-${size}.png`),
      );
      expect(Array.from(pngBuf.subarray(0, 8))).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
      expect(pngBuf.readUInt32BE(16)).toBe(size);
      expect(pngBuf.readUInt32BE(20)).toBe(size);
    }
  });

  it('loads office.js synchronously in <head> without async race conditions', () => {
    for (const relPath of [
      'apps/word-addin/index.html',
      'apps/word-addin/oauth-callback.html',
    ]) {
      const html = fs.readFileSync(path.join(rootDir, relPath), 'utf-8');
      expect(html).toContain('https://appsforoffice.microsoft.com/lib/1/hosted/office.js');
      const scriptMatch = html.match(/<script[^>]*office\.js[^>]*>/i);
      expect(scriptMatch).toBeTruthy();
      expect(scriptMatch![0]).not.toMatch(/\basync\b/i);
      expect(scriptMatch![0]).not.toMatch(/\bdefer\b/i);
    }
  });

  it('contains zero emoji characters across shared UI, Web App, and Word Add-in source files', () => {
    const emojiPattern = /\p{Extended_Pictographic}/u;
    const files = [
      ...collectSourceFiles(path.join(rootDir, 'packages/ui/src')),
      ...collectSourceFiles(path.join(rootDir, 'apps/web-app/src')),
      ...collectSourceFiles(path.join(rootDir, 'apps/word-addin/src')),
    ];
    expect(files.length).toBeGreaterThan(10);
    for (const file of files) {
      const content = fs.readFileSync(file, 'utf-8');
      expect(emojiPattern.test(content), `Unexpected emoji found in ${file}`).toBe(false);
    }
  });
});
