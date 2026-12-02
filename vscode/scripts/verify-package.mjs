/**
 * Static checks for extension contribution points. The l10n checker covers translations;
 * this one catches drift between package.json commands/menus and the host implementation.
 */
import { readFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = dirname(dirname(fileURLToPath(import.meta.url)));
const readJson = (p) => JSON.parse(readFileSync(join(root, p), 'utf8'));
const pkg = readJson('package.json');
const nls = readJson('package.nls.json');
const source = readFileSync(join(root, 'src/extension.ts'), 'utf8');
const errors = [];

const declared = new Set((pkg.contributes.commands || []).map((c) => c.command));
for (const cmd of declared) {
  if (!source.includes(`'${cmd}'`)) errors.push(`command "${cmd}" is declared but not registered in src/extension.ts`);
}
for (const group of Object.values(pkg.contributes.menus || {})) {
  for (const item of group) {
    if (item.command && !declared.has(item.command)) {
      errors.push(`menu references undeclared command "${item.command}"`);
    }
  }
}

// Any %key% placeholder in package.json must resolve in package.nls.json.
for (const match of JSON.stringify(pkg).matchAll(/%([a-zA-Z0-9._-]+)%/g)) {
  if (!(match[1] in nls)) errors.push(`package.json uses "%${match[1]}%" but package.nls.json has no such key`);
}

// The custom editor must remain the default handler for .pptx.
const editor = pkg.contributes.customEditors?.[0];
if (!editor || editor.priority !== 'default' || !editor.selector?.some((s) => s.filenamePattern === '*.pptx')) {
  errors.push('custom editor must remain the default handler for *.pptx');
}

if (errors.length) {
  console.error(`verify-package: ${errors.length} problem(s):`);
  for (const e of errors) console.error(`  - ${e}`);
  process.exit(1);
}
console.log(`verify-package: ${declared.size} commands and all contribution points consistent.`);
