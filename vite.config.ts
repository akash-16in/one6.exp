import { defineConfig, loadEnv, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';
import type { IncomingMessage, ServerResponse } from 'node:http';

function localApiPlugin(): Plugin {
  const routes: Record<
    string,
    () => Promise<{ default: (req: IncomingMessage, res: ServerResponse) => Promise<void> }>
  > = {
    '/api/site-status': () => import('./api/site-status.ts'),
    '/api/admin/session': () => import('./api/admin/session.ts'),
    '/api/admin/login': () => import('./api/admin/login.ts'),
    '/api/admin/logout': () => import('./api/admin/logout.ts'),
    '/api/admin/site-status': () => import('./api/admin/site-status.ts'),
  };

  const attachMiddleware = (
    middlewares: {
      use: (
        fn: (
          req: IncomingMessage,
          res: ServerResponse,
          next: () => void,
        ) => void,
      ) => void;
    },
  ) => {
    middlewares.use((req, res, next) => {
      const pathname = (req.url || '').split('?')[0];
      const loader = routes[pathname];
      if (!loader) {
        next();
        return;
      }

      loader()
        .then((mod) => mod.default(req, res))
        .catch((err) => {
          res.statusCode = 500;
          res.setHeader('Content-Type', 'application/json; charset=utf-8');
          res.end(
            JSON.stringify({
              error: err instanceof Error ? err.message : 'Internal server error',
            }),
          );
        });
    });
  };

  return {
    name: 'local-vercel-api-middleware',
    config(_, { mode }) {
      const env = loadEnv(mode, process.cwd(), '');
      for (const [key, val] of Object.entries(env)) {
        if (process.env[key] === undefined) {
          process.env[key] = val;
        }
      }
    },
    configureServer(server) {
      attachMiddleware(server.middlewares);
    },
    configurePreviewServer(server) {
      attachMiddleware(server.middlewares);
    },
  };
}

export default defineConfig({
  base: '/',
  plugins: [react(), tailwindcss(), localApiPlugin()],
  build: {
    outDir: 'dist',
  },
});
