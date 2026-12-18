import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

describe('Security headers in vercel.json', () => {
  it('includes Content-Security-Policy with connect-src self and security headers for all paths', () => {
    const raw = fs.readFileSync(path.resolve(process.cwd(), 'vercel.json'), 'utf8');
    const config = JSON.parse(raw) as {
      headers?: Array<{
        source: string;
        headers: Array<{ key: string; value: string }>;
      }>;
    };

    expect(config.headers).toBeDefined();
    const allRule = config.headers?.find((h) => h.source === '/(.*)');
    expect(allRule).toBeDefined();

    const headerMap = new Map(allRule?.headers.map((h) => [h.key, h.value]));
    const csp = headerMap.get('Content-Security-Policy') ?? '';
    expect(csp).toContain("connect-src 'self'");
    expect(csp).toContain("default-src 'self'");
    expect(csp).toContain("worker-src 'self' blob:");
    expect(headerMap.get('X-Content-Type-Options')).toBe('nosniff');
    expect(headerMap.get('Referrer-Policy')).toBe('no-referrer');
    expect(headerMap.get('Permissions-Policy')).toBe('camera=(), microphone=(), geolocation=()');
  });
});
