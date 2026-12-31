// Regenerates PWA PNG icons from base64 so the repo stays text-only.
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
const here = dirname(fileURLToPath(import.meta.url));
const icons = JSON.parse(readFileSync(join(here, 'icons.json'), 'utf8'));
const out = join(here, '..', 'public');
mkdirSync(out, { recursive: true });
for (const [name, b64] of Object.entries(icons)) {
  writeFileSync(join(out, name), Buffer.from(b64, 'base64'));
}
console.log('PWA icons generated:', Object.keys(icons).join(', '));
