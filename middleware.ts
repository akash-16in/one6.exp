export const config = {
  matcher: ['/((?!api/|assets/|.*\\..*).*)'],
};

const MAINTENANCE_HTML = `<!doctype html>
<html lang="en">
  <head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>Scheduled Maintenance</title>
    <style>
      *, *::before, *::after { box-sizing: border-box; }
      body {
        margin: 0;
        min-height: 100vh;
        display: flex;
        align-items: center;
        justify-content: center;
        padding: 24px;
        font-family: Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        background: linear-gradient(135deg, #f8fafc 0%, #eef2ff 100%);
        color: #0f172a;
      }
      .card {
        width: 100%;
        max-width: 680px;
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 20px;
        overflow: hidden;
        text-align: center;
        box-shadow: 0 20px 45px -15px rgba(15, 23, 42, 0.12);
      }
      .banner {
        width: 100%;
        height: auto;
        display: block;
      }
      .content {
        padding: 28px 32px 36px;
      }
      .badge {
        display: inline-flex;
        align-items: center;
        gap: 8px;
        padding: 6px 14px;
        border-radius: 9999px;
        background: #fef2f2;
        border: 1px solid #fecaca;
        color: #b91c1c;
        font-size: 12px;
        font-weight: 700;
        letter-spacing: 0.04em;
        text-transform: uppercase;
        margin-bottom: 20px;
      }
      .dot {
        width: 8px;
        height: 8px;
        border-radius: 9999px;
        background: #dc2626;
      }
      h1 {
        margin: 0 0 12px;
        font-size: 26px;
        line-height: 1.25;
        font-weight: 800;
        color: #0f172a;
      }
      p {
        margin: 0;
        font-size: 16px;
        line-height: 1.65;
        color: #475569;
      }
    </style>
  </head>
  <body>
    <main class="card" role="main">
      <video
        class="banner"
        src="/maintenance.mp4"
        poster="/maintenance.jpg"
        autoplay
        loop
        muted
        playsinline
        aria-label="Maintenance Mode - We'll Be Back Soon"
      ></video>
      <div class="content">
        <div class="badge"><span class="dot"></span>Maintenance Mode</div>
        <h1>We'll Be Back Soon</h1>
        <p>We are currently performing scheduled maintenance. Our website will be back shortly. Thank you for your patience.</p>
      </div>
    </main>
  </body>
</html>`;

function nextMiddlewareResponse(): Response {
  return new Response(null, {
    headers: { 'x-middleware-next': '1' },
  });
}

export default async function middleware(request: Request): Promise<Response> {
  const url = new URL(request.url);

  // Always keep admin login & control panel accessible
  if (url.pathname === '/admin' || url.pathname.startsWith('/admin/')) {
    return nextMiddlewareResponse();
  }

  const supabaseUrl = (process.env.SUPABASE_URL || '').trim().replace(/\/+$/, '');
  const serviceRoleKey = (process.env.SUPABASE_SERVICE_ROLE_KEY || '').trim();

  if (!supabaseUrl || !serviceRoleKey) {
    return nextMiddlewareResponse();
  }

  try {
    const endpoint = `${supabaseUrl}/rest/v1/site_settings?id=eq.1&select=is_online`;
    const res = await fetch(endpoint, {
      method: 'GET',
      headers: {
        apikey: serviceRoleKey,
        Authorization: `Bearer ${serviceRoleKey}`,
        Accept: 'application/json',
      },
      cache: 'no-store',
    });

    if (!res.ok) {
      return nextMiddlewareResponse();
    }

    const rows = (await res.json()) as Array<{ is_online?: boolean }>;
    if (rows.length > 0 && rows[0].is_online === false) {
      return new Response(MAINTENANCE_HTML, {
        status: 503,
        headers: {
          'Content-Type': 'text/html; charset=utf-8',
          'Cache-Control': 'no-store, no-cache, must-revalidate, proxy-revalidate',
          'Retry-After': '300',
        },
      });
    }
  } catch {
    // Fall through to SPA SiteStatusGate if edge fetch fails
  }

  return nextMiddlewareResponse();
}
