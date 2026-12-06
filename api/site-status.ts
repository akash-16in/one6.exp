import type { IncomingMessage, ServerResponse } from 'node:http';
import { sendJson } from './_lib/http.js';
import { getSiteStatus, StorageConfigurationError } from './_lib/siteStatusStore.js';

export default async function handler(
  req: IncomingMessage,
  res: ServerResponse,
): Promise<void> {
  if (req.method !== 'GET') {
    sendJson(res, 405, { error: 'Method not allowed' }, { Allow: 'GET' });
    return;
  }

  try {
    const status = await getSiteStatus();
    sendJson(res, 200, {
      isOnline: status.isOnline,
      updatedAt: status.updatedAt,
      storage: status.storage,
    });
  } catch (err) {
    if (err instanceof StorageConfigurationError) {
      sendJson(res, 503, { error: err.message });
      return;
    }
    const message = err instanceof Error ? err.message : 'Failed to load site status';
    sendJson(res, 500, { error: message });
  }
}
