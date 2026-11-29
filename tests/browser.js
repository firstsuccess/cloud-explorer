
import { startSession } from '../app.js';
import { GraphTransport } from '../graph.js';
import { mockProvider, specialName } from './mock.js';

const log = [];
const mode = new URLSearchParams(location.search);
const tenant = mode.has('test') ? 'mock-test-' + crypto.randomUUID() : 'mock-tenant';
const by = id => document.getElementById(id);
const identity = (name, personal = false) => ({
  key: JSON.stringify([tenant, name]), name, personal,
  logout: async () => {}, clear: async () => {}
});
const mount = (name, personal = false) =>
  startSession(identity(name, personal), signal => mockProvider(signal, personal, log));
const loginLinks = [['login', 'work'], ['personal', 'personal']].every(([id, account]) => {
  const link = by(id);
  const url = new URL(link.href);
  return link.tagName === 'A' && url.pathname.endsWith('/sign-in.html') && url.searchParams.get('account') === account;
});
mount('Mock User');
if (mode.has('test')) void test();

async function test() {
  let assertions = 0;
  const report = document.createElement('output');
  report.id = 'browser-test';
  document.body.append(report);
  const assert = (condition, message) => {
    if (!condition) throw Error(message);
    assertions++;
  };
  const wait = async predicate => {
    for (let i = 0; i < 160; i++) {
      if (predicate()) return;
      await new Promise(resolve => setTimeout(resolve, 25));
    }
    throw Error('Timed out: ' + predicate.toString());
  };
  const text = (selector, value) => [...document.querySelectorAll(selector)].find(node => node.textContent.trim() === value);
  const row = value => [...document.querySelectorAll('#rows tbody tr')].find(node => node.textContent.includes(value));
  const tree = value => [...document.querySelectorAll('#tree .tree-name')].find(node => node.textContent.endsWith(' ' + value));
  const heading = value => by('heading').textContent === value;
  const click = (node, description) => {
    if (!node) throw Error('Missing control: ' + description);
    node.click();
  };
  const change = (id, value) => { by(id).value = value; by(id).dispatchEvent(new Event('change')); };
  const query = keyword => { by('keyword').value = keyword; by('search').requestSubmit(); };
  const findButton = (region, name) => document.querySelector(region + ' button[aria-label="' + name + '"]');
  try {
    assert(loginLinks, 'Both sign-in entries are native links');
    const nativeFetch = window.fetch;
    let invalidReceiver = false;
    try { await ({ fetch: nativeFetch }).fetch('./style.css'); }
    catch (error) { invalidReceiver = error instanceof TypeError && /illegal invocation/i.test(error.message); }
    assert(invalidReceiver, 'The previous invocation of Window.fetch fails in Chrome');
    window.fetch = function () {
      if (this !== window) throw new TypeError('Invalid browser fetch receiver');
      return Promise.resolve(Response.json({ value: [] }));
    };
    try {
      const transport = new GraphTransport(async () => 'mock');
      assert(Array.isArray((await transport.request('/me/drive', 'Files.Read')).value), 'Default Graph client calls browser fetch with the Window receiver');
    } finally { window.fetch = nativeFetch; }
    change('language', 'en');
    assert(document.documentElement.lang === 'en', 'Language switch to English');
    assert(log.length === 0, 'No initial Graph fetch');
    await wait(() => by('count').textContent === '1,234');
    click(tree('Teams'), 'Teams');
    await wait(() => row('Operations team'));
    click(tree('Operations team'), 'team');
    await wait(() => row('Shared channel') && row('Private channel') && row('Standard channel'));
    click(tree('General'), 'channel');
    await wait(() => row('Reports'));
    click(tree('Reports'), 'folder');
    await wait(() => row(specialName));
    assert(!document.querySelector('#rows img'), 'Special characters remain text');
    const folderTreeRow = tree('Reports').closest('.tree-row');
    click(folderTreeRow.querySelector('button[aria-expanded="true"]'), 'collapse folder');
    assert(tree('Reports').closest('.tree-row').querySelector('[aria-expanded="false"]') !== null, 'Folder collapsed');
    click(tree('Reports'), 'reopen folder');
    await wait(() => row(specialName));
    const official = row(specialName).querySelector('a');
    assert(official.target === '_blank' && official.rel === 'noopener noreferrer', 'Safe official link');
    let copied;
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: async value => { copied = value; } } });
    click(findButton('#rows', 'Copy official URL'), 'copy');
    await wait(() => copied === official.href);
    click(text('#paging button', 'Next page'), 'next page');
    await wait(() => row('Notes.docx'));
    click(text('#paging button', 'Previous page'), 'previous page');
    await wait(() => row(specialName));
    const priorFetches = log.filter(event => event.path.endsWith('/reports/children')).length;
    by('refresh').click();
    await wait(() => log.filter(event => event.path.endsWith('/reports/children')).length > priorFetches && row(specialName));
    click(findButton('#context', 'Add to favorites'), 'favorite');
    click(tree('Favorites'), 'favorites root');
    assert(Boolean(row('Reports')), 'Folder bookmarked');
    click(row('Reports').querySelector('button.link'), 'saved folder link');
    await wait(() => heading('Reports') && row(specialName));
    assert(log.some(event => event.path.endsWith('/items/reports')), 'Saved item was revalidated');
    click(text('#context button', 'Add current folder'), 'add folder');
    click(tree('Added sites and folders'), 'manual');
    const input = by('context').querySelector('input');
    input.value = 'https://monja-example.sharepoint.com/sites/Operations';
    input.form.requestSubmit();
    await wait(() => row('Operations') && row('Reports'));
    click(tree('Recent folders'), 'recent');
    assert(Boolean(row('Reports')), 'Recent folders list records navigation');
    click(text('#context button', 'Clear recent folders'), 'clear recent');
    assert(!row('Reports'), 'Recent folders cleared');
    assert(!localStorage.getItem('monja.cloud.locations.' + identity('Mock User').key), 'Persistence is opt-in');
    by('settings').click();
    const theme = by('dialog-body').querySelector('select');
    for (const [value, rgb] of [['dark', 'rgb(13, 26, 43)'], ['light', 'rgb(243, 247, 252)']]) {
      theme.value = value;
      theme.dispatchEvent(new Event('change'));
      assert(getComputedStyle(document.body).backgroundColor === rgb, value + ' palette');
    }
    theme.value = 'auto';
    theme.dispatchEvent(new Event('change'));
    assert(document.documentElement.dataset.theme === 'auto', 'System appearance can be restored');
    assert(getComputedStyle(document.body).backgroundColor === (matchMedia('(prefers-color-scheme: dark)').matches ? 'rgb(13, 26, 43)' : 'rgb(243, 247, 252)'), 'System appearance follows device preference');
    const preference = by('dialog-body').querySelector('input[type=checkbox]');
    preference.click();
    assert(Boolean(localStorage.getItem('monja.cloud.locations.' + identity('Mock User').key)), 'Opt-in persistence written');
    by('close').click();
    click(row('Reports')?.querySelector('button.link') || tree('Reports'), 'select Reports before login');
    await wait(() => heading('Reports') && row(specialName));
    const readsBeforeLogin = log.filter(event => event.path.endsWith('/reports/children')).length;
    mount('Mock User');
    await wait(() => heading('Reports') && row(specialName));
    assert(log.filter(event => event.path.endsWith('/reports/children')).length > readsBeforeLogin, 'Restored folder is revalidated through Graph');
    assert(tree('Reports').closest('.tree-row').querySelector('[aria-expanded="true"]') !== null, 'Expanded tree restored');
    click(tree('SharePoint'), 'SharePoint');
    await wait(() => row('Followed sites'));
    click(tree('Followed sites'), 'followed');
    await wait(() => row('Operations'));
    click(tree('Operations'), 'site');
    await wait(() => row('Documents'));
    click(tree('OneDrive'), 'OneDrive');
    await wait(() => row('Personal') && row('Reports'));
    change('scope', 'oneShared');
    query('Plan');
    await wait(() => heading('Search results') && row(specialName));
    assert(log.some(event => event.path.startsWith('/me/drive/search(')), 'DriveItem search includes shared items');
    change('scope', 'all');
    query('Plan');
    await wait(() => heading('Search results') && row(specialName));
    assert([...document.querySelectorAll('#rows tbody tr')].filter(item => item.textContent.includes(specialName)).length === 1, 'Deduplication');
    assert(!by('rows').textContent.includes('never render this snippet'), 'No snippets in DOM');
    click(row(specialName).querySelector('button[title="Show in folder tree"]:not(.icon)'), 'Teams path');
    await wait(() => heading('Reports') && row(specialName)?.classList.contains('highlight'));
    assert(by('crumbs').textContent.includes('Teams'), 'Teams path restored');
    query('Plan');
    await wait(() => row(specialName) && heading('Search results'));
    click(row(specialName).querySelector('button.icon[title="Show in folder tree"]'), 'default route');
    await wait(() => heading('Reports') && row(specialName)?.classList.contains('highlight'));
    assert(by('crumbs').textContent.includes('SharePoint'), 'SharePoint path restored');
    query('Plan');
    await wait(() => row('Plan secret.xlsx'));
    click(row('Plan secret.xlsx').querySelector('button.icon[title="Show in folder tree"]'), 'restricted route');
    await wait(() => heading('Accessible folder') && row('Plan secret.xlsx')?.classList.contains('highlight'));
    assert(by('status').textContent.includes('accessible part'), 'Limited route announced');
    query('Plan');
    await wait(() => row(specialName));
    click(text('#paging button', 'Next page'), 'search next');
    await wait(() => row('Plan orphan.xlsx'));
    assert(!row(specialName), 'Deduplication across pages');
    click(row('Plan orphan.xlsx').querySelector('button.icon[title="Show in folder tree"]'), 'missing path');
    await wait(() => by('status').textContent.includes('parent folder is unavailable'));
    assert(Boolean(row('Plan orphan.xlsx').querySelector('a[target="_blank"]')), 'Official link available when restoration fails');
    query('Reports');
    await wait(() => row('Reports'));
    assert(row('Reports').textContent.includes('Folder'), 'Folder search');
    query('Plan');
    query('Reports');
    await wait(() => row('Reports') && !row(specialName));
    assert(heading('Search results'), 'Newer search retained');
    const nav = by('panes');
    if (matchMedia('(max-width: 760px)').matches) {
      assert(getComputedStyle(by('mobile-nav')).display !== 'none', 'Mobile navigation available');
      by('mobile-nav').click();
      assert(nav.classList.contains('nav-open'), 'Mobile disclosure opens');
    } else {
      by('divider').dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }));
      assert(by('divider').getAttribute('aria-valuenow') === '300', 'Keyboard resize');
    }
    if (mode.has('dark')) {
      assert(matchMedia('(prefers-color-scheme: dark)').matches, 'Dark preference emulated');
      assert(getComputedStyle(document.body).backgroundColor === 'rgb(13, 26, 43)', 'Dark palette');
    }
    change('language', 'zh-CN');
    assert(by('heading').textContent === '搜索结果', 'Live Chinese translation');
    change('language', 'ja');
    assert(by('heading').textContent === '検索結果', 'Live Japanese translation');
    change('language', 'en');
    by('switch').click();
    assert(by('workspace').hidden && !by('rows').textContent, 'Switch clears workspace');
    mount('Another user', true);
    assert(!tree('Teams') && !tree('SharePoint'), 'Personal account has OneDrive only');
    click(tree('Favorites'), 'new account favorites');
    assert(!row('Reports'), 'Account storage is partitioned');
    query('Personal');
    await wait(() => row('Personal'));
    by('logout').click();
    await wait(() => by('workspace').hidden && !by('account').textContent);
    assert(!by('rows').textContent, 'Sign-out clears visible data');
    assert(by('count').textContent === '1,234', 'Navigation and language changes leave counter untouched');
    assert(performance.getEntriesByType('resource').filter(entry => new URL(entry.name).pathname === '/api/counter.php').length === 1, 'One counter POST per page');
    localStorage.removeItem('monja.cloud.locations.' + identity('Mock User').key);
    report.textContent = 'PASS ' + assertions + ' assertions';
  } catch (error) {
    report.textContent = 'FAIL ' + error.message;
  }
}

