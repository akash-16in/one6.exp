import type { IncomingMessage, ServerResponse } from 'node:http';
import {
  AuthConfigurationError,
  buildSessionCookie,
  createSessionToken,
  getAuthConfig,
  verifyAdminCredentials,
} from '../_lib/auth.js';
import { isHttpsRequest, readJsonBody, sendJson } from '../_lib/http.js';

interface LoginBody {
  username?: unknown;
  password?: unknown;
}

export default async function handler(
  req: IncomingMessage,
  res: ServerResponse,
): Promise<void> {
  if (req.method !== 'POST') {
    sendJson(res, 405, { error: 'Method not allowed' }, { Allow: 'POST' });
    return;
  }

  try {
    const body = await readJsonBody<LoginBody>(req);
    const username = typeof body.username === 'string' ? body.username : '';
    const password = typeof body.password === 'string' ? body.password : '';

    if (!username.trim() || !password) {
      sendJson(res, 400, { error: 'Username and password are required.' });
      return;
    }

    const result = verifyAdminCredentials(username, password);
    if (!result.valid) {
      sendJson(res, 401, { error: 'Invalid administrator credentials.' });
      return;
    }

    const config = getAuthConfig();
    const token = createSessionToken(result.username, config.sessionSecret);
    const cookie = buildSessionCookie(token, isHttpsRequest(req));

    sendJson(
      res,
      200,
      { authenticated: true, username: result.username },
      { 'Set-Cookie': cookie },
    );
  } catch (err) {
    if (err instanceof AuthConfigurationError) {
      sendJson(res, 503, { error: err.message });
      return;
    }
    if (err instanceof SyntaxError) {
      sendJson(res, 400, { error: 'Invalid JSON request body.' });
      return;
    }
    sendJson(res, 500, { error: 'Authentication failed.' });
  }
}
