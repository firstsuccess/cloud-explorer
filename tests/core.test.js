
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  GraphTransport, PageCache, officialUrl, graphUrl, officeQuery, traceAncestors, withinUrl, driveIdentity
} from '../graph.js';
import { detectLanguage, translate } from '../i18n.js';
import { mockProvider, specialName } from './mock.js';

test('TTL, 100-entry LRU, coalescing, scoped refresh and clear during a request', async () => {
  let now = 0, calls = 0;
  const cache = new PageCache({ now: () => now });
  const fetchPage = () => ++calls;
  const first = cache.get('a/1', fetchPage);
  assert.equal(first, cache.get('a/1', fetchPage));
  assert.equal(await first, 1);
  now = 59999;
  assert.equal(await cache.get('a/1', fetchPage), 1);
  now = 60000;
  assert.equal(await cache.get('a/1', fetchPage), 2);
  for (let n = 0; n < 99; n++) await cache.get('b/' + n, fetchPage);
  await cache.get('a/1', fetchPage);
  await cache.get('b/99', fetchPage);
  assert.equal(cache.pages.size, 100);
  assert.equal(cache.pages.has('b/0'), false);
  assert.equal(cache.pages.has('a/1'), true);
  cache.invalidateGroup('a/');
  assert.equal(cache.pages.has('a/1'), false);
  const pending = cache.get('c', fetchPage);
  cache.clear();
  await pending;
  assert.equal(cache.pages.size, 0);
});

test('official link validation and Graph origin/method constraints', async () => {
  for (const path of [
    'http://tenant.sharepoint.com/x', 'https://tenant.sharepoint.com.evil.example/x',
    'https://evil.example/?url=https://x.sharepoint.com', 'https://name@tenant.sharepoint.com',
    'https://tenant.sharepoint.com:8443', 'javascript:alert(1)'
  ]) assert.equal(officialUrl(path), null);
  assert.ok(officialUrl('https://tenant.sharepoint.com/x'));
  assert.ok(officialUrl('https://onedrive.live.com/x'));
  assert.equal(withinUrl('https://tenant.sharepoint.com/folder%20a/b', 'https://tenant.sharepoint.com/folder a'), true);
  assert.equal(withinUrl('https://tenant.sharepoint.com/folder/a-b', 'https://tenant.sharepoint.com/folder/a'), false);
  assert.throws(() => graphUrl('https://graph.microsoft.com.evil.example/v1.0/me/drive'));
  assert.throws(() => graphUrl('/drives/a/items/b/%63ontent'));
  const transport = new GraphTransport(() => { throw Error('should not request token'); });
  await assert.rejects(transport.request('/me/drive', 'Files.Read', { body: {} }), { key: 'unsafe' });
});

test('transport retries 401 with a refreshed token and honors 429 with a bounded retry', async () => {
  const forced = [];
  const codes = [401, 429, 200];
  const client = new GraphTransport(async (_, refresh) => { forced.push(refresh); return 'mock'; }, undefined,
    async () => new Response('{}', { status: codes.shift(), headers: { 'Retry-After': '0' } }));
  assert.deepEqual(await client.request('/me/drive', 'Files.Read'), {});
  assert.deepEqual(forced, [false, true, true]);
  let requests = 0;
  const throttled = new GraphTransport(async () => 'mock', undefined, async () => {
    requests++;
    return new Response('{}', { status: 429, headers: { 'Retry-After': '60' } });
  });
  await assert.rejects(throttled.request('/me/drive', 'Files.Read'), { key: 'throttle' });
  assert.equal(requests, 1);
});

test('transport handles permission, missing, server, cancellation, and network errors', async () => {
  for (const [status, key] of [[403, 'forbidden'], [404, 'missing'], [500, 'serverError']]) {
    const transport = new GraphTransport(async () => 'mock', undefined, async () => new Response('{}', { status }));
    await assert.rejects(transport.request('/me/drive', 'Files.Read'), { key });
  }
  const failed = new GraphTransport(async () => 'mock', undefined, async () => { throw new TypeError('offline'); });
  await assert.rejects(failed.request('/me/drive', 'Files.Read'), { key: 'network' });
  const abort = new AbortController();
  const client = new GraphTransport(async () => 'mock', abort.signal, async () => assert.fail('request after cancellation'));
  abort.abort();
  await assert.rejects(client.request('/me/drive', 'Files.Read'), { name: 'AbortError' });
  const timeout = new GraphTransport(async () => 'mock', undefined, (_url, request) => new Promise((_, reject) => {
    request.signal.addEventListener('abort', () => reject(request.signal.reason), { once: true });
  }), 1);
  await assert.rejects(timeout.request('/me/drive', 'Files.Read'), { key: 'timeout' });
});

test('Teams topology, SharePoint discovery/manual locations, lazy children and nextLink', async () => {
  const log = [];
  const api = mockProvider(undefined, false, log);
  const teams = await api.list({ kind: 'teams' });
  assert.deepEqual(log.map(event => event.path), ['/me/joinedTeams']);
  const channels = await api.list(teams.items[0]);
  assert.deepEqual(channels.items.map(node => node.membership), ['standard', 'private', 'shared']);
  assert.equal(channels.items[2].team, 'host');
  await api.list(channels.items[2]);
  assert.ok(log.some(event => event.path === '/teams/host/channels/shared/filesFolder'));
  const general = await api.list(channels.items[0]);
  const first = await api.list(general.items[0]);
  assert.equal(first.items[0].name, specialName);
  assert.equal(first.items[0].editor, 'Mock User');
  const next = await api.list(general.items[0], first.next);
  assert.equal(next.items[0].name, 'Notes.docx');
  assert.equal(next.next, undefined);
  const followed = await api.list({ kind: 'followed' });
  const discovered = await api.list({ kind: 'discover', query: 'Operations' });
  const manual = await api.siteByUrl(discovered.items[0].url);
  assert.equal(manual.id, followed.items[0].id);
  assert.equal((await api.list(manual)).items[0].kind, 'drive');
  const one = await api.list({ kind: 'onedrive' });
  assert.equal(one.items[1].drive, 'library');
  assert.equal(one.items[1].kind, 'folder');
});

test('Search requests use KeyQL and personal searches use drive scope', async () => {
  const log = [];
  const options = { keyword: 'Plan', target: 'file', match: 'partial', ext: 'xlsx', from: '2026-11-01', to: '2026-11-30' };
  const api = mockProvider(undefined, false, log);
  const results = await api.search(options, { paths: [] });
  assert.equal(results.items.length, 3);
  assert.equal(results.next, 50);
  assert.equal(driveIdentity(results.items[0]), driveIdentity(results.items[1]));
  assert.equal(JSON.stringify(results).includes('summary'), false);
  assert.ok(log[0].body.includes('FileExtension:xlsx'));
  assert.ok(log[0].body.includes('LastModifiedTime<2026-12-01'));
  assert.equal((await api.search({ ...options, keyword: 'Reports', target: 'folder', ext: '' }, { paths: [] })).items[0].kind, 'folder');
  assert.match(officeQuery({ ...options, target: 'content', keyword: 'attacker" OR *' }, []), /^"attacker  OR \*" AND/);
  const personal = mockProvider(undefined, true, log);
  const match = await personal.search({ keyword: 'Personal', target: 'names', match: 'exact' }, { paths: [] });
  assert.equal(match.items[0].name, 'Personal');
  assert.ok(log.at(-1).path.startsWith('/drives/own/root/search'));
  assert.equal(log.at(-1).scope, 'Bearer Files.Read');
  const shared = await personal.search({ ...options, scope: 'oneShared' }, { paths: [] });
  assert.equal(shared.items[0].drive, 'library');
  assert.ok(log.at(-1).path.startsWith('/me/drive/search'));
  assert.equal(log.at(-1).scope, 'Bearer Files.Read');
});

test('restore walks up parent IDs only and preserves genuine ancestors when permission is missing', async () => {
  const log = [];
  const api = mockProvider(undefined, false, log);
  const full = await traceAncestors(api, { drive: 'library', id: 'file' });
  assert.equal(full.partial, false);
  assert.deepEqual(full.chain.map(item => item.id), ['root', 'standard', 'reports', 'file']);
  assert.ok(log.every(event => !event.path.endsWith('/children')));
  const partial = await traceAncestors(api, { drive: 'library', id: 'blockedFile' });
  assert.equal(partial.partial, true);
  assert.deepEqual(partial.chain.map(item => item.id), ['blocked', 'blockedFile']);
  assert.equal((await traceAncestors(api, { drive: 'library', id: 'orphan' })).chain.length, 1);
});

test('browser language selection and translations', () => {
  assert.equal(detectLanguage(['fr-CA', 'zh-Hans']), 'zh-CN');
  assert.equal(detectLanguage(['ja-JP', 'en']), 'ja');
  assert.equal(detectLanguage(['fr-CA']), 'en');
  for (const lang of ['ja', 'en', 'zh-CN']) assert.notEqual(translate(lang, 'forbidden'), 'forbidden');
});



test('provider follows all metadata pages without a fixed result cap', async () => {
  const { MicrosoftProvider } = await import('../graph.js');
  const count = 513;
  const pageSize = 100;
  let page = 0;
  const api = new MicrosoftProvider(new GraphTransport(async () => 'mock', undefined, async () => {
    const first = page++ * pageSize;
    const length = Math.min(pageSize, count - first);
    const value = Array.from({ length }, (_, index) => ({
      id: String(first + index), name: 'File ' + (first + index), file: {}, parentReference: { driveId: 'bulk' }
    }));
    return new Response(JSON.stringify({
      value, '@odata.nextLink': first + length < count ?
        'https://graph.microsoft.com/v1.0/drives/bulk/root/children?$skiptoken=' + page : undefined
    }));
  }));
  const node = { kind: 'drive', drive: 'bulk' };
  let next, items = [];
  do {
    const result = await api.list(node, next);
    items = items.concat(result.items);
    next = result.next;
  } while (next);
  assert.equal(items.length, count);
  assert.equal(new Set(items.map(driveIdentity)).size, count);
  assert.equal(page, 6);
});


test('counter POST follows the shared contract and only runs once on the published app page', async () => {
  const { loadAccessCount } = await import('../counter.js');
  const page = new URL('https://first-success.com/portfolio/cloud-explorer/');
  let calls = 0;
  const fetcher = async (url, options) => {
    calls++;
    assert.equal(url.href, 'https://first-success.com/api/counter.php?app=cloud-explorer');
    assert.deepEqual(options, {
      method: 'POST', credentials: 'omit', cache: 'no-store', redirect: 'error', referrerPolicy: 'no-referrer'
    });
    return Response.json({ app: 'cloud-explorer', count: 1234 });
  };
  for (const url of ['auth.html', '?auth-return=ok', '?auth-return=authError', '../', 'https://example.com/portfolio/cloud-explorer/']) {
    assert.equal(await loadAccessCount(new URL(url, page), fetcher), undefined);
  }
  assert.equal(calls, 0);
  assert.deepEqual(await Promise.all([loadAccessCount(page, fetcher), loadAccessCount(page, fetcher)]), [1234, 1234]);
  assert.equal(calls, 1);
});

test('counter API failure and invalid responses leave the counter unavailable', async () => {
  const page = new URL('https://first-success.com/portfolio/cloud-explorer/index.html');
  const failures = [
    async () => { throw Error('offline'); },
    async () => new Response('not JSON'),
    async () => Response.json({ app: 'portfolio', count: 10 }),
    async () => Response.json({ count: -1 }),
    async () => new Response('{}', { status: 404 })
  ];
  for (const [index, fetcher] of failures.entries()) {
    const { loadAccessCount } = await import('../counter.js?failure=' + index);
    assert.equal(await loadAccessCount(page, fetcher), undefined);
  }
});


test('the default Graph transport invokes platform fetch on the global object', async () => {
  const original = globalThis.fetch;
  try {
    globalThis.fetch = function (url, options) {
      assert.equal(this, globalThis);
      assert.equal(url, 'https://graph.microsoft.com/v1.0/me/drive');
      assert.equal(options.headers.Authorization, 'Bearer mock');
      return Promise.resolve(Response.json({ id: 'drive' }));
    };
    const transport = new GraphTransport(async () => 'mock');
    assert.deepEqual(await transport.request('/me/drive', 'Files.Read'), { id: 'drive' });
  } finally {
    globalThis.fetch = original;
  }
});


test('login and requests use the 1.0.6 read-only scopes for each account type', async () => {
  const { readFile } = await import('node:fs/promises');
  const source = new URL('../auth.js', import.meta.url);
  const config = 'data:text/javascript,' + encodeURIComponent(
    "export const config = {clientId:'11111111-2222-4333-8444-555555555555', allowPersonal:true}"
  );
  const authSource = (await readFile(source, 'utf8'))
    .replace(/'\.\/config\.js[^']*'/, JSON.stringify(config))
    .replace('./graph.js', new URL('../graph.js', import.meta.url).href)
    .replaceAll('import.meta.url', JSON.stringify(source.href));
  const calls = [];
  const previous = globalThis.msal;
  let account;
  let result;
  globalThis.msal = {
    PublicClientApplication: class {
      async initialize() {}
      async loginRedirect(request) { calls.push(['login', request]); }
      async handleRedirectPromise() { return result; }
      setActiveAccount(value) { account = value; }
      getActiveAccount() { return account; }
      async acquireTokenSilent(request) {
        calls.push(['silent', request]);
        return { accessToken: 'mock' };
      }
    }
  };
  try {
    const auth = await import('data:text/javascript,' + encodeURIComponent(authSource));
    const workScopes = ['Files.Read.All', 'Sites.Read.All', 'Team.ReadBasic.All', 'Channel.ReadBasic.All'];
    const workTenant = '11111111-1111-4111-8111-111111111111';
    for (const [personal, tenantId, scopes] of [
      [false, workTenant, workScopes],
      [true, '9188040d-6c67-4c5b-b112-36a304b66dad', ['Files.Read']]
    ]) {
      calls.length = 0;
      await auth.prepareAuth();
      await auth.signIn(personal);
      result = { account: { tenantId, homeAccountId: 'mock', localAccountId: 'mock' }, accessToken: 'mock' };
      await auth.finishSignIn();
      const identity = auth.activeIdentity();
      assert.equal(identity.personal, personal);
      for (const scope of scopes) assert.equal(await identity.token(scope, false), 'mock');
      await identity.token(scopes[0], true);
      assert.equal(calls.filter(([kind]) => kind === 'login').length, 1);
      assert.deepEqual(calls[0][1].scopes, scopes);
      assert.ok(calls.slice(1).every(([kind, request]) => kind === 'silent' && request.scopes.join() === scopes.join()));
      assert.equal(calls.at(-1)[1].forceRefresh, true);
      await assert.rejects(identity.token('Files.ReadWrite', false), { key: 'forbidden' });
      if (personal) await assert.rejects(identity.token('Sites.Read.All', false), { key: 'forbidden' });
    }
    const guestTenant = '11111111-1111-4111-8111-111111111111';
    await auth.signIn(false, guestTenant);
    assert.equal(calls.at(-1)[1].authority, 'https://login.microsoftonline.com/' + guestTenant);
    await assert.rejects(auth.signIn(false, 'organizations/other'), { key: 'guestTenantInvalid' });
    await assert.rejects(auth.signIn(true, guestTenant), { key: 'guestTenantInvalid' });
  } finally { globalThis.msal = previous; }
});


test('manual site addition handles library URLs and rejects opaque and Teams links', async () => {
  const api = mockProvider(undefined, false);
  const site = 'https://monja-example.sharepoint.com/sites/Operations';
  for (const url of [
    site + '/?web=1#page',
    site + '/Shared%20Documents/Forms/AllItems.aspx?id=%2Fprivate',
    site + '/Shared%20Documents/Reports',
    'https://monja-example.sharepoint.com/:f:/r/sites/Operations/Shared%20Documents/Reports?e=abc'
  ]) assert.equal((await api.siteByUrl(url)).name, 'Operations');
  await assert.rejects(api.siteByUrl('https://teams.microsoft.com/l/channel/example'), { key: 'needSiteUrl' });
  await assert.rejects(api.siteByUrl('https://monja-example.sharepoint.com/:f:/s/opaque'), { key: 'needSiteUrl' });
  await assert.rejects(api.siteByUrl(site + '/%2frejected'), { key: 'unsafe' });
});

