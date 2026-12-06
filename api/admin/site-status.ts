import type { IncomingMessage, ServerResponse } from 'node:http';
import {
  authenticateAdminRequest,
  AuthConfigurationError,
} from '../_lib/auth.js';
import { readJsonBody, sendJson } from '../_lib/http.js';
import { setSiteStatus, StorageConfigurationError } from '../_lib/siteStatusStore.js';

interface UpdateStatusBody {
  isOnline?: unknown;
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
    const session = authenticateAdminRequest(req);
    if (!session) {
      sendJson(res, 401, {
        error: 'Unauthorized. Please sign in as an administrator.',
      });
      return;
    }

    const body = await readJsonBody<UpdateStatusBody>(req);
    if (typeof body.isOnline !== 'boolean') {
      sendJson(res, 400, { error: 'isOnline must be a boolean.' });
      return;
    }

    const updated = await setSiteStatus(body.isOnline, session.username);
    sendJson(res, 200, {
      isOnline: updated.isOnline,
      updatedAt: updated.updatedAt,
      updatedBy: updated.updatedBy,
      storage: updated.storage,
    });
  } catch (err) {
    if (err instanceof AuthConfigurationError || err instanceof StorageConfigurationError) {
      sendJson(res, 503, { error: err.message });
      return;
    }
    if (err instanceof SyntaxError) {
      sendJson(res, 400, { error: 'Invalid JSON request body.' });
      return;
    }
    const message = err instanceof Error ? err.message : 'Failed to update site status';
    sendJson(res, 500, { error: message });
  }
}
