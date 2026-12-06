import type { IncomingMessage, ServerResponse } from 'node:http';
import { buildClearSessionCookie } from '../_lib/auth.js';
import { isHttpsRequest, sendJson } from '../_lib/http.js';

export default async function handler(
  req: IncomingMessage,
  res: ServerResponse,
): Promise<void> {
  if (req.method !== 'POST') {
    sendJson(res, 405, { error: 'Method not allowed' }, { Allow: 'POST' });
    return;
  }

  const cookie = buildClearSessionCookie(isHttpsRequest(req));
  sendJson(res, 200, { authenticated: false }, { 'Set-Cookie': cookie });
}
