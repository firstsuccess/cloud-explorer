
const published = new URL('https://first-success.com/portfolio/cloud-explorer/');
const app = 'cloud-explorer';
let request;

export function loadAccessCount(page = new URL(location.href), fetcher = fetch) {
  if (page.searchParams.has('auth-return') || page.origin !== published.origin || ![published.pathname, published.pathname + 'index.html'].includes(page.pathname)) {
    return Promise.resolve(undefined);
  }
  request ??= postCount(fetcher);
  return request;
}

async function postCount(fetcher) {
  const endpoint = new URL('/api/counter.php', published);
  endpoint.searchParams.set('app', app);
  try {
    const response = await fetcher(endpoint, {
      method: 'POST', credentials: 'omit', cache: 'no-store', redirect: 'error', referrerPolicy: 'no-referrer'
    });
    if (!response.ok) return;
    const data = await response.json();
    if (Number.isSafeInteger(data?.count) && data.count >= 0 && (data.app === undefined || data.app === app)) return data.count;
  } catch {
    // Leave the unavailable indicator and let the app continue.
  }
}

