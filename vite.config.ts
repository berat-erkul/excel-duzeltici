import fs from 'node:fs';
import path from 'node:path';
import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

function readVercelHeaders(): Record<string, string> {
  const raw = fs.readFileSync(path.resolve(import.meta.dirname, 'vercel.json'), 'utf8');
  const config = JSON.parse(raw) as {
    headers?: Array<{
      source: string;
      headers: Array<{ key: string; value: string }>;
    }>;
  };
  const allRule = config.headers?.find((h) => h.source === '/(.*)');
  const result: Record<string, string> = {};
  for (const h of allRule?.headers ?? []) {
    result[h.key] = h.value;
  }
  return result;
}

export default defineConfig({
  plugins: [react()],
  preview: {
    headers: readVercelHeaders(),
  },
});
