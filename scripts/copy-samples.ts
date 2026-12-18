import fs from 'node:fs';
import path from 'node:path';

const root = process.cwd();
const srcDir = path.join(root, 'fixtures');
const destDir = path.join(root, 'public', 'samples');

fs.mkdirSync(destDir, { recursive: true });
for (const file of ['template.xlsx', 'messy.xlsx']) {
  fs.copyFileSync(path.join(srcDir, file), path.join(destDir, file));
}
