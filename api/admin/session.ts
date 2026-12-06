import type { IncomingMessage, ServerResponse } from 'node:http';
import {
  authenticateAdminRequest,
  AuthConfigurationError,
} from '../_lib/auth.js';
import { sendJson } from '../_lib/http.js';

export default async function handler(
  req: IncomingMessage,
  res: ServerResponse,
): Promise<void> {
  if (req.method !== 'GET') {
    sendJson(res, 405, { error: 'Method not allowed' }, { Allow: 'GET' });
    return;
  }

  try {
    const session = authenticateAdminRequest(req);
    if (!session) {
      sendJson(res, 200, { authenticated: false });
      return;
    }
    sendJson(res, 200, { authenticated: true, username: session.username });
  } catch (err) {
    if (err instanceof AuthConfigurationError) {
      sendJson(res, 503, {
        authenticated: false,
        configured: false,
        error: err.message,
      });
      return;
    }
    sendJson(res, 500, { authenticated: false, error: 'Session verification failed' });
  }
}
