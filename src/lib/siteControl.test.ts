import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { EventEmitter } from 'node:events';
import type { IncomingMessage, ServerResponse } from 'node:http';
import {
  createSessionToken,
  verifyAdminCredentials,
  verifySessionToken,
} from '../../api/_lib/auth.ts';
import siteStatusHandler from '../../api/site-status.ts';
import loginHandler from '../../api/admin/login.ts';
import logoutHandler from '../../api/admin/logout.ts';
import sessionHandler from '../../api/admin/session.ts';
import adminSiteStatusHandler from '../../api/admin/site-status.ts';
import middleware from '../../middleware.ts';

function createMockReq(options: {
  method: string;
  url: string;
  body?: unknown;
  headers?: Record<string, string>;
}): IncomingMessage & { body?: unknown } {
  const emitter = new EventEmitter() as IncomingMessage & { body?: unknown };
  emitter.method = options.method;
  emitter.url = options.url;
  emitter.headers = options.headers ?? {};
  if (options.body !== undefined) {
    emitter.body = options.body;
  }
  return emitter;
}

function createMockRes() {
  const headers: Record<string, string | string[]> = {};
  let body = '';
  const res = {
    statusCode: 200,
    setHeader(name: string, value: string | string[]) {
      headers[name.toLowerCase()] = value;
    },
    getHeader(name: string) {
      return headers[name.toLowerCase()];
    },
    end(chunk?: string | Buffer) {
      if (chunk) {
        body += typeof chunk === 'string' ? chunk : chunk.toString('utf8');
      }
    },
  } as unknown as ServerResponse;

  return {
    res,
    headers,
    getJson<T>() {
      return JSON.parse(body) as T;
    },
  };
}

describe('Website ON/OFF Control System', () => {
  const originalEnv = { ...process.env };

  beforeEach(() => {
    process.env.ADMIN_USERNAME = 'admin';
    process.env.ADMIN_PASSWORD = 'test-strong-password-123';
    process.env.ADMIN_SESSION_SECRET = 'test-session-secret-at-least-32-chars';
    delete process.env.SUPABASE_URL;
    delete process.env.SUPABASE_SERVICE_ROLE_KEY;
    delete process.env.VERCEL;
  });

  afterEach(() => {
    process.env = { ...originalEnv };
    vi.restoreAllMocks();
  });

  it('verifies admin credentials and rejects invalid ones', () => {
    expect(verifyAdminCredentials('admin', 'test-strong-password-123').valid).toBe(true);
    expect(verifyAdminCredentials('admin', 'wrong-password').valid).toBe(false);
    expect(verifyAdminCredentials('other', 'test-strong-password-123').valid).toBe(false);
  });

  it('signs and verifies session tokens and rejects tampered tokens', () => {
    const token = createSessionToken('admin', process.env.ADMIN_SESSION_SECRET!);
    expect(verifySessionToken(token, process.env.ADMIN_SESSION_SECRET!)).toEqual({
      username: 'admin',
    });

    const tampered = `${token.slice(0, -4)}xxxx`;
    expect(verifySessionToken(tampered, process.env.ADMIN_SESSION_SECRET!)).toBeNull();
  });

  it('blocks unauthorized users from changing website status', async () => {
    const req = createMockReq({
      method: 'POST',
      url: '/api/admin/site-status',
      body: { isOnline: false },
    });
    const mock = createMockRes();
    await adminSiteStatusHandler(req, mock.res);

    expect(mock.res.statusCode).toBe(401);
    expect(mock.getJson<{ error: string }>().error).toContain('Unauthorized');
  });

  it('supports login, turning OFF, persisting status, turning ON, and logout', async () => {
    // 1. Login with wrong password -> 401
    const badLoginReq = createMockReq({
      method: 'POST',
      url: '/api/admin/login',
      body: { username: 'admin', password: 'bad' },
    });
    const badLoginRes = createMockRes();
    await loginHandler(badLoginReq, badLoginRes.res);
    expect(badLoginRes.res.statusCode).toBe(401);

    // 2. Login with valid credentials -> 200 + HttpOnly cookie
    const loginReq = createMockReq({
      method: 'POST',
      url: '/api/admin/login',
      body: { username: 'admin', password: 'test-strong-password-123' },
    });
    const loginRes = createMockRes();
    await loginHandler(loginReq, loginRes.res);
    expect(loginRes.res.statusCode).toBe(200);
    expect(loginRes.getJson<{ authenticated: boolean }>().authenticated).toBe(true);

    const setCookie = String(loginRes.headers['set-cookie']);
    expect(setCookie).toContain('site_admin_session=');
    expect(setCookie).toContain('HttpOnly');
    const cookiePair = setCookie.split(';')[0];

    // 3. Verify session endpoint recognizes authenticated cookie
    const sessionReq = createMockReq({
      method: 'GET',
      url: '/api/admin/session',
      headers: { cookie: cookiePair },
    });
    const sessionRes = createMockRes();
    await sessionHandler(sessionReq, sessionRes.res);
    expect(sessionRes.res.statusCode).toBe(200);
    expect(sessionRes.getJson<{ authenticated: boolean }>().authenticated).toBe(true);

    // 4. Turn OFF website
    const offReq = createMockReq({
      method: 'POST',
      url: '/api/admin/site-status',
      body: { isOnline: false },
      headers: { cookie: cookiePair },
    });
    const offRes = createMockRes();
    await adminSiteStatusHandler(offReq, offRes.res);
    expect(offRes.res.statusCode).toBe(200);
    expect(offRes.getJson<{ isOnline: boolean }>().isOnline).toBe(false);

    // 5. Verify public GET /api/site-status reflects OFFLINE
    const checkOffReq = createMockReq({ method: 'GET', url: '/api/site-status' });
    const checkOffRes = createMockRes();
    await siteStatusHandler(checkOffReq, checkOffRes.res);
    expect(checkOffRes.res.statusCode).toBe(200);
    expect(checkOffRes.getJson<{ isOnline: boolean }>().isOnline).toBe(false);

    // 6. Turn ON website
    const onReq = createMockReq({
      method: 'POST',
      url: '/api/admin/site-status',
      body: { isOnline: true },
      headers: { cookie: cookiePair },
    });
    const onRes = createMockRes();
    await adminSiteStatusHandler(onReq, onRes.res);
    expect(onRes.res.statusCode).toBe(200);
    expect(onRes.getJson<{ isOnline: boolean }>().isOnline).toBe(true);

    // 7. Verify public GET /api/site-status reflects ONLINE
    const checkOnReq = createMockReq({ method: 'GET', url: '/api/site-status' });
    const checkOnRes = createMockRes();
    await siteStatusHandler(checkOnReq, checkOnRes.res);
    expect(checkOnRes.res.statusCode).toBe(200);
    expect(checkOnRes.getJson<{ isOnline: boolean }>().isOnline).toBe(true);

    // 8. Logout clears cookie
    const logoutReq = createMockReq({ method: 'POST', url: '/api/admin/logout' });
    const logoutRes = createMockRes();
    await logoutHandler(logoutReq, logoutRes.res);
    expect(logoutRes.res.statusCode).toBe(200);
    expect(String(logoutRes.headers['set-cookie'])).toContain('Max-Age=0');
  });

  it('enforces 503 maintenance page in edge middleware when site is offline while keeping /admin accessible', async () => {
    process.env.SUPABASE_URL = 'https://example.supabase.co';
    process.env.SUPABASE_SERVICE_ROLE_KEY = 'service-role-secret';

    vi.spyOn(globalThis, 'fetch').mockImplementation(() =>
      Promise.resolve(
        new Response(JSON.stringify([{ is_online: false }]), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        }),
      ),
    );

    const visitorResponse = await middleware(new Request('https://example.com/'));
    expect(visitorResponse.status).toBe(503);
    const html = await visitorResponse.text();
    expect(html).toContain(
      'We are currently performing scheduled maintenance. Our website will be back shortly. Thank you for your patience.',
    );

    const directPathResponse = await middleware(
      new Request('https://example.com/some-direct-url'),
    );
    expect(directPathResponse.status).toBe(503);

    const adminResponse = await middleware(new Request('https://example.com/admin'));
    expect(adminResponse.headers.get('x-middleware-next')).toBe('1');
  });
});
