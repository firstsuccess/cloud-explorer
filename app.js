
import { configured, allowPersonal, finishSignIn, activeIdentity } from './auth.js?v=1.0.9';
import { loadAccessCount } from './counter.js';
import { detectLanguage, languages, translate } from './i18n.js?v=1.0.10';
import {
  PageCache, GraphTransport, MicrosoftProvider, officialUrl, isFolder, driveIdentity, traceAncestors, withinUrl, graphError
} from './graph.js?v=1.0.9';

const $ = id => document.getElementById(id);
const read = key => { try { return localStorage.getItem(key); } catch { return null; } };
const write = (key, value) => {
  try {
    if (value === null) localStorage.removeItem(key);
    else localStorage.setItem(key, value);
    return true;
  } catch { return false; }
};
const languageKey = 'monja.cloud.language';
const themeKey = 'monja.cloud.theme';
const themes = ['auto', 'light', 'dark'];
let theme = read(themeKey);
if (!themes.includes(theme)) theme = 'auto';
document.documentElement.dataset.theme = theme;
let language = read(languageKey);
if (!languages.includes(language)) language = detectLanguage();
let state;
let authBusy = false;
let status;
let dialogType;
let setupKey = configured ? 'authPreparing' : 'setup';
let accessCount;
const t = key => translate(language, key);
const label = node => node.label ? t(node.label) : node.name || t('unknown');
const kinds = { channel: '◫', site: '◇', team: '▣', drive: '▤', file: '▧', folder: '▱' };
const rootKey = kind => 'root:' + kind;

function el(tag, content, attributes = {}) {
  const node = document.createElement(tag);
  if (content !== undefined) node.textContent = content;
  for (const [key, value] of Object.entries(attributes)) node.setAttribute(key, value);
  return node;
}

function button(key, action, { glyph, cls = '', disabled = false } = {}) {
  const control = el('button', glyph || t(key), { type: 'button', class: cls });
  if (glyph) {
    control.title = t(key);
    control.setAttribute('aria-label', t(key));
  }
  control.disabled = disabled;
  control.onclick = action;
  return control;
}

const hashKey = (node, parent) => parent + '/' + [node.kind, node.drive, node.id, node.label].map(value => encodeURIComponent(value || '')).join('|');
const storeName = identity => 'monja.cloud.locations.' + identity.key;
const emptyLists = () => ({ favorites: [], recent: [], manual: [] });
const listKinds = Object.keys(emptyLists());
const refKey = ref => JSON.stringify([ref.kind, ref.drive, ref.id]);

export function startSession(identity, factory) {
  endSession();
  const abort = new AbortController();
  const provider = factory ? factory(abort.signal) : new MicrosoftProvider(
    new GraphTransport(identity.token, abort.signal), { personal: identity.personal, signal: abort.signal }
  );
  let lists = emptyLists();
  let persist = false;
  let tree;
  try {
    const saved = JSON.parse(read(storeName(identity)) || 'null');
    if (saved) {
      persist = true;
      tree = saved.tree;
      for (const kind of listKinds) {
        if (Array.isArray(saved[kind])) lists[kind] = saved[kind].filter(ref => ref && typeof ref.id === 'string' &&
          (ref.kind === 'site' || ref.kind === 'folder' && typeof ref.drive === 'string'));
      }
    }
  } catch {}
  state = {
    identity, abort, provider, lists, persist, nodes: new Map(), view: new Map(), cache: new PageCache(),
    expanded: new Set(), roots: [], sort: { field: 'name', dir: 1 }, searches: new Map(), channelRoutes: new Map(),
    driveMeta: new Map(), siteMeta: new Map(), seen: new Set()
  };
  for (const kind of ['favorites', 'recent', ...(!identity.personal ? ['teams', 'sites'] : []), 'onedrive', 'manual']) {
    const key = rootKey(kind);
    attach({ key, kind, label: kind === 'sites' ? 'sharepoint' : kind, service: ['teams', 'onedrive'].includes(kind) ? kind : undefined });
    state.roots.push(key);
  }
  $('account').textContent = identity.name;
  $('scope').value = '';
  $('target').value = 'names';
  $('match').value = 'partial';
  $('keyword').value = '';
  $('extension').value = '';
  $('from').value = '';
  $('to').value = '';
  render();
  if (persist && Array.isArray(tree?.nodes)) void restoreTree(state, tree);
}

function endSession() {
  if (state) {
    state.abort.abort();
    state.searchAbort?.abort();
    state.locateAbort?.abort();
    state.cache.clear();
  }
  state = undefined;
  status = undefined;
  $('account').textContent = '';
  $('tree').replaceChildren();
  $('rows').replaceChildren();
  $('crumbs').replaceChildren();
  $('context').replaceChildren();
  $('paging').replaceChildren();
  $('heading').textContent = '';
  $('subtitle').textContent = '';
  $('dialog').close();
  $('filters').hidden = true;
  $('conditions').setAttribute('aria-expanded', 'false');
  setNav(false);
}

function setStatus(key, error, retry) {
  status = key || error ? { key: error?.key || key || 'apiError', retry } : undefined;
  renderStatus();
}

function renderStatus() {
  const region = $('status');
  region.replaceChildren();
  if (status) region.append(message(status, status.retry));
}
function message(info, retry, error = Boolean(retry)) {
  const block = el('div', t(info.key || 'apiError'), { class: 'message' + (error ? ' error' : '') });
  if (retry) block.append(' ', button('retry', retry));
  return block;
}

function remember(map, key, value) {
  map.delete(key);
  map.set(key, value);
  while (map.size > 100) map.delete(map.keys().next().value);
}

function attach(node, parent) {
  const key = node.key || hashKey(node, parent);
  const previous = state.nodes.get(key);
  const current = { ...previous, ...node, key, parent };
  state.nodes.set(key, current);
  if (current.kind === 'site' && current.id) remember(state.siteMeta, current.id, current);
  if (current.kind === 'drive' && current.drive) remember(state.driveMeta, current.drive, current);
  return current;
}

function cacheGroup(node) {
  const identity = node.kind === 'folder' && node.drive ? [node.drive, node.id, node.service] : [node.kind, node.id, node.drive, node.query];
  return JSON.stringify([state.identity.key, identity]) + ' ';
}

function savedLocations() {
  const nodes = [...state.expanded].flatMap(key => {
    const node = state.nodes.get(key);
    if (!node || ancestors(key).some(part => part.kind === 'recovered' || part.query)) return [];
    const page = Math.min(20, (state.view.get(key)?.trail?.length || 1) - 1);
    return [{ key, parent: node.parent, page }];
  }).slice(0, 100);
  return { ...state.lists, tree: { nodes, current: state.current } };
}

function saveLists() {
  if (state.persist && !state.restoringTree && !write(storeName(state.identity), JSON.stringify(savedLocations()))) setStatus('storageError');
}

async function restoreTree(session, tree) {
  session.restoringTree = true;
  const active = () => session === state && session.restoringTree && session.persist;
  const branches = new Map();
  for (const entry of tree.nodes.slice(0, 100)) {
    if (!entry || typeof entry.key !== 'string' || entry.key.length > 10000) continue;
    const children = branches.get(entry.parent) || new Map();
    children.set(entry.key, entry);
    branches.set(entry.parent, children);
  }
  async function restoreBranch(node, entry) {
    if (!active()) return;
    session.expanded.add(node.key);
    if (tree.current === node.key && !session.current) session.current = node.key;
    render();
    const children = branches.get(node.key);
    if (listKinds.includes(node.kind)) {
      if (!children) return;
      for (const saved of savedPage(node).items) {
        if (!active()) return;
        const child = children.get(saved.key);
        if (!child) continue;
        try {
          const { ref } = saved;
          const item = ref.kind === 'site' ? await session.provider.siteInfo(ref.id) : await session.provider.info(ref.drive, ref.id);
          if (!active()) return;
          if (!isFolder(item)) continue;
          const verified = attach({ ...item, key: saved.key, savedRef: ref, list: node.kind }, node.key);
          pin(node.key, verified);
          await restoreBranch(verified, child);
        } catch { /* A saved location may have moved or become inaccessible. */ }
      }
      return;
    }

    await load(node.key);
    for (let page = 0; active() && page < Math.min(20, Number(entry.page) || 0); page++) {
      const view = session.view.get(node.key);
      if (!view?.next || view.error || view.loading) break;
      await load(node.key, view.next, { history: [...view.trail, view.next] });
    }
    if (!active() || !children) return;
    for (const child of visibleChildren(node.key)) {
      if (children.has(child.key)) await restoreBranch(child, children.get(child.key));
    }
  }

  try {
    const roots = branches.get(undefined);
    for (const key of session.roots) {
      if (roots?.has(key)) await restoreBranch(session.nodes.get(key), roots.get(key));
    }
  } finally {
    if (session === state) session.restoringTree = false;
  }
}

function listRef(node) {
  const source = node.place || node;
  return source.kind === 'site' && source.id ? { kind: 'site', id: source.id, name: label(source) } :
    source.kind === 'folder' && source.id && source.drive ? { kind: 'folder', id: source.id, drive: source.drive, name: label(source) } : null;
}

function updateList(kind, ref, remove = false) {
  const key = refKey(ref);
  const list = state.lists[kind].filter(item => refKey(item) !== key);
  state.lists[kind] = (remove ? list : [ref, ...list]).slice(0, kind === 'recent' ? 30 : 200);
  saveLists();
  if (state.view.has(rootKey(kind))) state.view.delete(rootKey(kind));
  render();
}

function savedPage(node) {
  if (node.kind === 'recovered') return { items: [] };
  return { items: state.lists[node.kind].map(ref => ({
    ...ref, kind: 'saved', ref, list: node.kind, key: JSON.stringify([node.key, refKey(ref)])
  })) };
}

function visibleChildren(key) {
  const pinned = state.nodes.get(key)?.pinned || [];
  const nodes = pinned.map(child => state.nodes.get(child)).filter(Boolean);
  const page = state.view.get(key)?.items || [];
  const keys = new Set(nodes.map(child => child.key));
  return [...nodes, ...page.filter(child => !keys.has(child.key))];
}

function trimBranch(key) {
  const node = state.nodes.get(key);
  const children = visibleChildren(key);
  state.view.delete(key);
  state.expanded.delete(key);
  if (node) delete node.pinned;
  for (const child of children.filter(isFolder)) {
    trimBranch(child.key);
    state.nodes.delete(child.key);
  }
}

function pin(parent, child) {
  if (!parent) return;
  const branch = state.nodes.get(parent);
  if (!branch.pinned?.includes(child.key)) branch.pinned = [...(branch.pinned || []), child.key];
  state.expanded.add(parent);
}

function ancestors(key) {
  const chain = [];
  const visited = new Set();
  while (key && state.nodes.has(key) && !visited.has(key)) {
    visited.add(key);
    const node = state.nodes.get(key);
    chain.unshift(node);
    key = node.parent;
  }
  return chain;
}

function openNode(node, { mobile = true } = {}) {
  state.restoringTree = false;
  if (node.kind === 'saved') { void openSaved(node); return; }
  cancelSearch();
  state.locateAbort?.abort();
  state.current = node.key;
  state.highlight = undefined;
  state.revealedItem = undefined;
  state.savedTicket = undefined;
  setStatus();
  for (const ancestor of ancestors(node.key).slice(0, -1)) state.expanded.add(ancestor.key);
  state.expanded.add(node.key);
  if (mobile) setNav(false);
  saveLists();
  if (!listKinds.includes(node.kind) && node.kind !== 'recovered') {
    void load(node.key, undefined, { track: true });
  }
  render();
}

async function openSaved(node) {
  const session = state;
  const ticket = Symbol();
  session.savedTicket = ticket;
  setStatus('verify');
  try {
    const value = node.ref.kind === 'site' ? await session.provider.siteInfo(node.ref.id) : await session.provider.info(node.ref.drive, node.ref.id);
    if (session !== state || session.savedTicket !== ticket) return;
    if (!isFolder(value)) throw graphError('missing');
    const parent = rootKey(node.list);
    const child = attach({ ...value, key: node.key, savedRef: node.ref, list: node.list }, parent);
    pin(parent, child);
    setStatus();
    openNode(child);
  } catch (error) {
    if (state === session && session.savedTicket === ticket) setStatus(undefined, error, () => openSaved(node));
  }
}

function toggle(node) {
  state.restoringTree = false;
  if (state.expanded.has(node.key)) {
    const within = ancestors(state.current).some(item => item.key === node.key);
    trimBranch(node.key);
    if (within && state.current !== node.key) {
      state.current = node.key;
      state.highlight = undefined;
      state.revealedItem = undefined;
    }
    if (within && !listKinds.includes(node.kind) && node.kind !== 'recovered') void load(node.key);
    saveLists();
    render();
    return;
  }
  state.expanded.add(node.key);
  if (!listKinds.includes(node.kind) && node.kind !== 'recovered') void load(node.key);
  saveLists();
  render();
}

async function load(key, cursor, { force = false, history, track = false } = {}) {
  const session = state;
  const node = session.nodes.get(key);
  if (!node) return;
  const before = session.view.get(key);
  if (!force && before?.loading && before.cursor === cursor) return;
  const group = cacheGroup(node);
  const cache = group + JSON.stringify(cursor ?? null);
  if (force) {
    session.cache.invalidateGroup(group);
    if (node.kind === 'channel' && cursor === undefined) {
      delete node.place;
      session.channelRoutes.delete(node.key);
    }
  }
  const ticket = Symbol();
  const trail = history || (cursor === undefined ? [undefined] : before?.trail || [undefined]);
  session.view.set(key, { ...before, loading: true, cursor, trail, ticket, error: undefined });
  render();
  const active = () => session === state && session.view.get(key)?.ticket === ticket;
  try {
    const page = await session.cache.get(cache, () => session.provider.list(node, cursor));
    if (!active()) return;
    if (page.place) {
      node.place = page.place;
      remember(session.channelRoutes, node.key, { key: node.key, place: page.place, team: node.teamName, chain: ancestors(node.key) });
    }
    if (page.root) node.place = page.root;
    const items = page.items.map(item => isFolder(item) ? attach(item, key) : item);
    const pageKeys = new Set(items.map(item => item.key));
    for (const child of before?.items || []) {
      if (child.key && !pageKeys.has(child.key) && !node.pinned?.includes(child.key)) {
        if (ancestors(session.current).some(part => part.key === child.key)) pin(key, child);
        else {
          trimBranch(child.key);
          session.nodes.delete(child.key);
        }
      }
    }
    session.view.set(key, { items, next: page.next, cursor, trail });
    saveLists();
    if (track && session.current === key) {
      const ref = listRef(node);
      if (ref) updateList('recent', ref);
    }
  } catch (error) {
    if (!active()) return;
    session.view.set(key, { items: [], error, cursor, trail });
  }
  render();
}

function goPage(direction) {
  if (state.search) { void searchPage(direction); return; }
  const key = state.current;
  const page = state.view.get(key);
  if (!page || page.loading) return;
  const trail = direction > 0 ? [...page.trail, page.next] : page.trail.slice(0, -1);
  void load(key, trail.at(-1), { history: trail });
}

function refresh() {
  if (state.search) { void runSearch(state.search.options, state.search.context); return; }
  if (state.current && !listKinds.includes(state.nodes.get(state.current)?.kind) && state.nodes.get(state.current)?.kind !== 'recovered') {
    void load(state.current, undefined, { force: true });
  }
}

function cancelSearch() {
  state.searchAbort?.abort();
  state.search = undefined;
  state.searches.clear();
  state.seen.clear();
}

function searchOptions() {
  const options = {
    keyword: $('keyword').value.trim(), scope: $('scope').value, target: $('target').value,
    ext: $('extension').value.trim().replace(/^\./, '').toLowerCase(), from: $('from').value, to: $('to').value,
    match: $('match').value
  };
  if (!options.keyword || options.ext && !/^[a-z0-9]{1,12}$/.test(options.ext) ||
    [options.from, options.to].some(value => value && !/^\d{4}-\d{2}-\d{2}$/.test(value)) ||
    options.from && options.to && options.from > options.to) throw graphError('invalidFilters');
  return options;
}

async function contextFor(options, session, signal) {
  if (['all', 'sharepoint', 'oneShared'].includes(options.scope)) return { paths: [] };
  if (options.scope === 'teams') {
    const paths = [...new Set([...session.channelRoutes.values()].map(route => route.place.url).filter(officialUrl))];
    if (!paths.length) throw graphError('unavailableScope');
    return { paths };
  }
  const chain = ancestors(session.current);
  const selected = chain.at(-1);
  const place = selected?.place || selected;
  if (options.scope === 'onedrive' || selected?.kind === 'onedrive' && ['folder', 'drive'].includes(options.scope)) {
    const drive = await session.provider.ownDrive();
    if (!session.identity.personal && !officialUrl(drive.url)) throw graphError('unavailableScope');
    return { paths: drive.url ? [drive.url] : [] };
  }
  const drive = place?.drive;
  const site = chain.find(node => node.kind === 'site');
  let url, folder, selectedDrive;
  if (options.scope === 'site') {
    url = site?.url || place?.tenantSite?.siteUrl;
    if (!url && drive) {
      const library = await session.provider.driveInfo(drive, signal);
      url = library.tenantSite?.siteUrl;
    }
  }
  if (options.scope === 'drive' && drive) {
    selectedDrive = drive;
    url = (await session.provider.info(drive, undefined, signal)).url;
  }
  if (options.scope === 'folder' && place?.kind === 'folder' && drive) {
    folder = place;
    url = place.url;
  }
  if (options.scope === 'folder' && place?.kind === 'drive' && drive) url = (await session.provider.info(drive, undefined, signal)).url;
  if (!officialUrl(url)) throw graphError('unavailableScope');
  return { paths: [url], folder, drive: selectedDrive };
}

async function runSearch(options, context) {
  const session = state;
  session.restoringTree = false;
  cancelSearch();
  session.locateAbort?.abort();
  session.savedTicket = undefined;
  session.searchAbort = new AbortController();
  session.abort.signal.addEventListener('abort', () => session.searchAbort?.abort(), { once: true, signal: session.searchAbort.signal });
  const signal = session.searchAbort.signal;
  session.search = { options, context, index: 0, cursors: [undefined], loading: true };
  setStatus();
  setNav(false);
  render();
  try {
    const resolved = context || await contextFor(options, session, signal);
    if (signal.aborted || state !== session) return;
    session.search.context = resolved;
    await searchPage(0);
  } catch (error) {
    if (signal.aborted || state !== session) return;
    session.search.loading = false;
    session.search.error = error;
    render();
  }
}

function resultRoutes(item) {
  return [...state.channelRoutes.values()].filter(route => route.place.drive === item.drive && withinUrl(item.url, route.place.url));
}

async function searchPage(delta) {
  const session = state;
  const current = session.search;
  const index = current.index + delta;
  const signal = session.searchAbort.signal;
  if (index < 0 || index >= current.cursors.length || delta && current.loading) return;
  if (session.searches.has(index)) {
    Object.assign(current, { index, items: session.searches.get(index), error: undefined, loading: false });
    render();
    return;
  }
  current.index = index;
  current.loading = true;
  current.error = undefined;
  render();
  try {
    const page = await session.provider.search(current.options, current.context, current.cursors[index], signal);
    if (state !== session || signal.aborted || session.search !== current) return;
    const scope = current.options.scope;
    current.items = page.items.filter(item => {
      if (scope === 'sharepoint' && item.service !== 'sharepoint' || scope === 'teams' && !resultRoutes(item).length) return false;
      if (current.context.paths.length && !session.identity.personal && !current.context.paths.some(path => withinUrl(item.url, path))) return false;
      const key = driveIdentity(item) || officialUrl(item.url)?.href;
      if (!key) return true;
      if (session.seen.has(key)) return false;
      session.seen.add(key);
      return true;
    });
    if (page.next !== undefined && page.next !== null) current.cursors[index + 1] = page.next;
    session.searches.set(index, current.items);
  } catch (error) {
    if (signal.aborted || state !== session) return;
    current.error = error;
  }
  current.loading = false;
  render();
}



function compositeSite(item, drive) {
  const known = item.siteId;
  if (known?.includes(',')) return known;
  const ids = item.tenantSite || drive?.tenantSite;
  const host = officialUrl(ids?.siteUrl || item.url)?.hostname;
  return host && ids?.siteId && ids?.webId ? [host, ids.siteId, ids.webId].join(',') : undefined;
}

function ensureRoot(kind) {
  const key = rootKey(kind);
  if (!state.nodes.has(key)) {
    attach({ key, kind, label: kind });
    state.roots.push(key);
  }
  return key;
}

async function restore(hit, requestedRoute) {
  const session = state;
  session.savedTicket = undefined;
  session.locateAbort?.abort();
  const abort = session.locateAbort = new AbortController();
  const active = () => session === state && !abort.signal.aborted;
  const soft = async fn => {
    try { return await fn(); }
    catch (error) {
      if (['missing', 'forbidden', 'consent', 'authError'].includes(error.key)) return undefined;
      throw error;
    }
  };
  const fallback = () => setStatus('missingParents');
  setStatus('locating');
  try {
    if (!hit.drive || !hit.id) return fallback();
    const { chain, partial } = await traceAncestors(session.provider, hit, abort.signal);
    if (!active()) return;
    const target = chain.at(-1);
    const folders = chain.filter(node => node.kind === 'folder');
    if (!folders.length) return fallback();
    const route = requestedRoute && session.channelRoutes.get(requestedRoute);
    const channelIndex = route ? folders.findIndex(item => driveIdentity(item) === driveIdentity(route.place)) : -1;
    let base;
    let service;
    let from = 0;
    let incomplete = partial;
    if (channelIndex >= 0) {
      for (const part of route.chain.slice(1)) {
        if (!session.nodes.has(part.key)) attach(part, part.parent);
      }
      base = session.nodes.get(route.key);
      service = 'teams';
      from = channelIndex + 1;
    } else if (folders[0].isRoot) {
      const own = await soft(() => session.provider.ownDrive());
      let library, site;
      if (own?.drive !== target.drive && !session.identity.personal) {
        library = session.driveMeta.get(target.drive) || await soft(() => session.provider.driveInfo(target.drive, abort.signal));
        const id = compositeSite(target, library) || compositeSite(folders[0], library);
        if (id) site = session.siteMeta.get(id) || await soft(() => session.provider.siteInfo(id, abort.signal));
      }
      if (!active()) return;
      if (own?.drive === target.drive) {
        base = session.nodes.get(rootKey('onedrive'));
        service = 'onedrive';
      } else if (library && site) {
        const root = rootKey('sites');
        const discover = attach({ kind: 'discover', service: 'sharepoint', label: 'discover' }, root);
        pin(root, discover);
        const siteNode = attach({ ...site, key: undefined }, discover.key);
        pin(discover.key, siteNode);
        base = attach({ ...library, key: undefined }, siteNode.key);
        pin(siteNode.key, base);
        service = 'sharepoint';
      }
      if (base) from = 1;
    }
    if (!active()) return;
    if (!base) {
      base = session.nodes.get(ensureRoot('recovered'));
      service = target.service;
      incomplete = true;
    }
    const baseChain = ancestors(base.key);
    for (let i = 1; i < baseChain.length; i++) pin(baseChain[i - 1].key, baseChain[i]);
    for (const folder of folders.slice(from)) {
      const child = attach({ ...folder, service: service || folder.service }, base.key);
      pin(base.key, child);
      base = child;
    }
    session.current = base.key;
    session.expanded.add(base.key);
    session.highlight = target.kind === 'file' ? driveIdentity(target) : undefined;
    session.revealedItem = target.kind === 'file' ? target : undefined;
    cancelSearch();
    setNav(true);
    setStatus(incomplete ? 'locatedPartial' : undefined);
    await load(base.key, undefined, { track: true });
    if (active()) {
      $('tree').querySelector('[aria-current="true"]')?.scrollIntoView({ block: 'nearest' });
      $('rows').querySelector('tr.highlight')?.scrollIntoView({ block: 'nearest' });
    }
  } catch (error) {
    if (active()) setStatus(undefined, error, () => restore(hit, requestedRoute));
  }
}

function openLink(node, glyph = false) {
  const address = officialUrl(node.place?.url || node.url);
  if (!address) return null;
  const link = el('a', glyph ? '↗' : label(node), { href: address.href, target: '_blank', rel: 'noopener noreferrer' });
  if (glyph) {
    link.className = 'icon';
    link.title = t('open');
    link.setAttribute('aria-label', t('open'));
  } else link.title = t('open');
  return link;
}

function kindLabel(node) {
  if (node.kind === 'channel') return t(['standard', 'private', 'shared'].includes(node.membership) ? node.membership : 'channel');
  if (node.kind === 'file') return node.name?.match(/\.([a-z\d]{1,12})$/i)?.[1].toUpperCase() || t('file');
  return t(node.kind === 'saved' ? node.ref.kind : node.kind);
}

function dateText(value) {
  const date = new Date(value);
  return value && Number.isFinite(+date) ? new Intl.DateTimeFormat(language, { dateStyle: 'medium', timeStyle: 'short' }).format(date) : '—';
}

function sizeText(size) {
  if (!Number.isFinite(size) || size < 0) return '—';
  const units = ['B', 'KB', 'MB', 'GB', 'TB'];
  let index = 0;
  while (size >= 1024 && index < units.length - 1) { size /= 1024; index++; }
  return new Intl.NumberFormat(language, { maximumFractionDigits: 1 }).format(size) + ' ' + units[index];
}

function treeBranch(node) {
  const expanded = state.expanded.has(node.key);
  const item = el('li');
  const row = el('div', undefined, { class: 'tree-row' });
  const canExpand = node.kind !== 'saved';
  if (canExpand) {
    const caret = button(expanded ? 'collapse' : 'expand', () => toggle(node), { glyph: expanded ? '▾' : '▸', cls: 'tree-toggle' });
    caret.setAttribute('aria-expanded', expanded);
    caret.dataset.focus = 'toggle:' + node.key;
    row.append(caret);
  } else row.append(el('span', '', { class: 'tree-toggle', 'aria-hidden': 'true' }));
  const name = button(node.label || node.kind, () => openNode(node), { cls: 'tree-name' });
  name.textContent = (kinds[node.kind] || '▱') + ' ' + label(node);
  if (state.current === node.key && !state.search) name.setAttribute('aria-current', 'true');
  name.dataset.focus = 'tree:' + node.key;
  row.append(name);
  item.append(row);
  if (expanded) {
    const view = state.view.get(node.key);
    if (view?.loading) item.append(el('p', t('loading'), { class: 'tree-message', role: 'status' }));
    if (view?.error) item.append(message(view.error, () => load(node.key, view.cursor, { force: true })));
    const children = listKinds.includes(node.kind) ?
      visibleChildren(node.key).concat(savedPage(node).items.filter(child => !state.nodes.get(child.key)?.savedRef)) :
      visibleChildren(node.key).filter(isFolder);
    const nested = el('ul');
    for (const child of children) nested.append(treeBranch(child));
    if (nested.childElementCount) item.append(nested);
    if (view?.next && state.current !== node.key && !view.loading) {
      item.append(button('next', () => void load(node.key, view.next, { history: [...view.trail, view.next] }), { cls: 'link' }));
    }
  }
  return item;
}

function paintTree() {
  const tree = el('ul');
  for (const key of state.roots) tree.append(treeBranch(state.nodes.get(key)));
  $('tree').replaceChildren(tree);
}

function renderBreadcrumb(chain) {
  $('crumbs').replaceChildren();
  if (state.search) return;
  for (const [index, node] of chain.entries()) {
    if (index) $('crumbs').append(el('span', '›', { 'aria-hidden': 'true' }));
    if (index === chain.length - 1) $('crumbs').append(el('span', label(node), { 'aria-current': 'page' }));
    else {
      const control = button(node.label || node.kind, () => openNode(node));
      control.textContent = label(node);
      $('crumbs').append(control);
    }
  }
}

function scopedForm(key, initial, action, { url = false } = {}) {
  const form = el('form');
  const input = el('input', undefined, { type: url ? 'url' : 'search', 'aria-label': t(key), placeholder: t(key), maxlength: url ? 2048 : 100 });
  input.required = url;
  input.value = initial;
  const submit = el('button', t(url ? 'add' : 'search'), { type: 'submit' });
  form.append(input, submit);
  form.onsubmit = event => {
    event.preventDefault();
    action(input.value.trim());
  };
  return form;
}

function paintContext(node) {
  const context = $('context');
  context.replaceChildren();
  if (state.search || !node) return;
  if (node.kind === 'discover') context.append(scopedForm('siteQuery', node.query || '', query => {
    if (node.query !== query) {
      trimBranch(node.key);
      state.expanded.add(node.key);
    }
    node.query = query;
    void load(node.key, undefined);
  }));
  if (node.kind === 'manual' && !state.identity.personal) {
    context.append(scopedForm('siteUrl', '', async url => {
      const session = state;
      setStatus('verify');
      try {
        const value = await session.provider.siteByUrl(url);
        if (state !== session) return;
        setStatus();
        updateList('manual', listRef(value));
      } catch (error) {
        if (state === session) setStatus(undefined, error);
      }
    }, { url: true }));
  }
  if (node.kind === 'recent' && state.lists.recent.length) context.append(button('clearRecent', () => {
    state.lists.recent = [];
    trimBranch(rootKey('recent'));
    saveLists();
    render();
  }));
  const currentLink = openLink(node, true);
  if (currentLink) context.append(currentLink);
  const ref = listRef(node);
  if (ref?.kind === 'folder') {
    context.append(bookmark(node));
    if (node.list !== 'manual' && !state.lists.manual.some(item => refKey(item) === refKey(ref))) {
      context.append(button('addCurrent', () => updateList('manual', ref)));
    }
  }
}

function bookmark(node) {
  const ref = listRef(node);
  if (!ref || ref.kind !== 'folder') return null;
  const saved = state.lists.favorites.some(item => refKey(item) === refKey(ref));
  return button(saved ? 'unfavorite' : 'favorite', () => updateList('favorites', ref, saved),
    { glyph: saved ? '★' : '☆', cls: 'icon' });
}

function sortItems(items) {
  const { field, dir } = state.sort;
  const collator = new Intl.Collator(language, { numeric: true, sensitivity: 'base' });
  return [...items].sort((left, right) => {
    if ($('folders-first').checked && isFolder(left) !== isFolder(right)) return isFolder(left) ? -1 : 1;
    const values = item => field === 'name' ? label(item) : field === 'kind' ? kindLabel(item) : item[field];
    const a = values(left);
    const b = values(right);
    const order = field === 'size' ? (a ?? -1) - (b ?? -1) : collator.compare(a ?? '', b ?? '');
    return order * dir || collator.compare(label(left), label(right));
  });
}

function paintRows(items, searching) {
  const wrap = el('div', undefined, { class: 'table-wrap', tabindex: '0', 'aria-label': t('contents') });
  const table = el('table');
  const head = el('thead');
  const headings = el('tr');
  for (const column of ['name', 'kind', 'modified', ...searching ? [] : ['size', 'editor'], 'actions']) {
    const th = el('th', undefined, { scope: 'col' });
    if (['name', 'kind', 'modified', 'size'].includes(column)) {
      const isSorted = state.sort.field === column;
      if (isSorted) th.setAttribute('aria-sort', state.sort.dir > 0 ? 'ascending' : 'descending');
      const control = button(column, () => {
        state.sort = { field: column, dir: isSorted ? -state.sort.dir : 1 };
        render();
      });
      control.dataset.focus = 'sort:' + column;
      if (isSorted) control.append(state.sort.dir > 0 ? ' ↑' : ' ↓');
      th.append(control);
    } else th.textContent = t(column);
    headings.append(th);
  }
  head.append(headings);
  const body = el('tbody');
  for (const item of sortItems(items)) {
    const row = el('tr');
    const key = driveIdentity(item);
    if (key && key === state.highlight && !searching) row.className = 'highlight';
    const name = el('td');
    name.append(el('span', (kinds[item.kind] || '▱') + ' ', { 'aria-hidden': 'true' }));
    if (!searching && isFolder(item)) {
      const control = button(item.label || item.kind, () => openNode(item), { cls: 'link' });
      control.textContent = label(item);
      control.dataset.focus = 'item:' + item.key;
      name.append(control);
    } else name.append(openLink(item) || document.createTextNode(label(item)));
    if (searching) {
      const routes = resultRoutes(item);
      const siteId = compositeSite(item, state.driveMeta.get(item.drive));
      const site = state.siteMeta.get(siteId) || [...state.siteMeta.values()].find(value => withinUrl(item.url, value.url));
      const siteUrl = officialUrl(item.tenantSite?.siteUrl);
      const destination = [routes.length ? 'Teams / SharePoint' : t(item.service || 'unknown'),
        routes[0]?.team || site?.name || siteUrl?.pathname.split('/').filter(Boolean).at(-1), item.parentPath?.replace(/^.*?root:/i, '')].filter(Boolean);
      name.append(el('small', destination.join(' · '), { class: 'muted item-meta' }));
    }
    row.append(name, el('td', kindLabel(item)), el('td', dateText(item.modified)));
    if (!searching) row.append(el('td', item.kind === 'file' ? sizeText(item.size) : '—'), el('td', item.editor || '—'));
    const actions = el('td', undefined, { class: 'actions-cell' });
    const link = openLink(item, true);
    if (link) {
      actions.append(link, button('copy', async () => {
        const session = state;
        try {
          await navigator.clipboard.writeText(link.href);
          if (session === state) setStatus('copied');
        } catch { if (session === state) setStatus('copyFailed'); }
      }, { glyph: '⧉', cls: 'icon' }));
    }
    const favorite = bookmark(item);
    if (favorite) actions.append(favorite);
    if (searching) {
      actions.append(button('locate', () => restore(item), { glyph: '⌖', cls: 'icon', disabled: !key }));
      for (const route of resultRoutes(item)) {
        const via = button('locate', () => restore(item, route.key));
        via.textContent = 'Teams · ' + route.team;
        via.title = t('locate');
        actions.append(via);
      }
    }
    const saved = item.ref || item.savedRef;
    if (saved && item.list !== 'recent') actions.append(button('remove', () => {
      const parent = rootKey(item.list);
      if (ancestors(state.current).some(node => node.key === item.key)) state.current = parent;
      trimBranch(item.key);
      const container = state.nodes.get(parent);
      if (container.pinned) container.pinned = container.pinned.filter(key => key !== item.key);
      updateList(item.list, saved, true);
    }, { glyph: '×', cls: 'icon' }));
    row.append(actions);
    body.append(row);
  }
  table.append(head, body);
  wrap.append(table);
  $('rows').append(wrap);
}

function paintContent() {
  const chain = ancestors(state.current);
  const node = chain.at(-1);
  const current = state.search;
  const list = node && listKinds.includes(node.kind);
  const page = current || (list ? savedPage(node) : node && state.view.get(node.key));
  renderBreadcrumb(chain);
  $('heading').textContent = current ? t('results') : node ? label(node) : t('choose');
  $('subtitle').textContent = current ? current.options.keyword : node ? '' : t('chooseHint');
  $('folder-order').hidden = !node && !current;
  $('rows').replaceChildren();
  $('paging').replaceChildren();
  paintContext(node);
  if (!current && !node) return;
  if (page?.loading) {
    $('rows').append(el('div', t('loading'), { class: 'message', role: 'status' }));
    return;
  }
  if (page?.error) {
    const retry = current ? () => current.context ? searchPage(0) : runSearch(current.options) :
      () => load(node.key, page.cursor, { force: true, history: page.trail });
    $('rows').append(message(page.error, retry));
    if (!current && !page.trail?.length || current && !page.context) return;
  }
  if (!page?.error) {
    const items = current || list ? page?.items || [] : visibleChildren(node.key);
    const hit = !current && state.revealedItem;
    const displayed = hit && !items.some(item => driveIdentity(item) === driveIdentity(hit)) ?
      [hit, ...items] : items;
    if (displayed.length) paintRows(displayed, Boolean(current));
    else $('rows').append(el('div', t((page?.next || current?.cursors.length > current?.index + 1) ? 'pageEmpty' : 'empty'), { class: 'message' }));
  }
  const index = current?.index ?? ((page?.trail?.length || 1) - 1);
  const next = current ? current.cursors.length > index + 1 : Boolean(page?.next);
  if (index || next) {
    const back = button('previous', () => goPage(-1), { disabled: !index });
    const forward = button('next', () => goPage(1), { disabled: !next });
    back.dataset.focus = 'previous';
    forward.dataset.focus = 'next';
    $('paging').append(back, el('span', t('page') + ' ' + (index + 1)), forward);
  }
}

function fillSelect(id, entries) {
  const select = $(id);
  const value = select.value;
  if (select.options.length === entries.length && entries.every(([key], i) => select.options[i].value === key)) {
    entries.forEach(([, key], i) => { select.options[i].textContent = t(key); });
    if (select.selectedIndex < 0) select.selectedIndex = 0;
    return;
  }
  select.replaceChildren(...entries.map(([key, message]) => el('option', t(message), { value: key })));
  if (entries.some(([key]) => key === value)) select.value = value;
}

function filterControls() {
  const personal = state?.identity.personal;
  fillSelect('scope', personal ? [['onedrive', 'onedrive'], ['oneShared', 'oneShared'], ['drive', 'currentDrive'], ['folder', 'currentFolder']] :
    [['all', 'all'], ['teams', 'teams'], ['sharepoint', 'sharepoint'], ['onedrive', 'onedrive'],
      ['oneShared', 'oneShared'], ['site', 'currentSite'], ['drive', 'currentDrive'], ['folder', 'currentFolder']]);
  fillSelect('target', [['names', 'names'], ['file', 'files'], ['folder', 'folders'], ['content', 'content']]);
  fillSelect('match', [['partial', 'partial'], ['exact', 'exact']]);
  $('match').disabled = $('target').value === 'content';
  $('search-note').textContent = t($('scope').value === 'teams' ? 'teamScope' : $('scope').value === 'oneShared' ? 'sharedHint' : personal ? 'personalHint' : 'searchHint');
}

function paintDialog() {
  if (!$('dialog').open) return;
  const body = $('dialog-body');
  body.replaceChildren();
  $('dialog-title').textContent = t(dialogType);
  if (dialogType === 'help') {
    const source = el('p', t('sourceCode') + ' ');
    source.append(el('a', 'https://github.com/firstsuccess/cloud-explorer', {
      href: 'https://github.com/firstsuccess/cloud-explorer', target: '_blank', rel: 'noopener noreferrer'
    }));
    body.append(source);
    for (const key of ['helpBrowse', 'helpDiscovery', 'helpSearch', 'helpPrivacy']) body.append(el('p', t(key)));
    return;
  }
  if (!state) return;
  const appearance = el('label', t('theme'), { class: 'settings-row' });
  const color = el('select');
  for (const value of themes) color.append(el('option', t(value === 'auto' ? 'autoTheme' : value), { value }));
  color.value = theme;
  color.onchange = () => {
    theme = color.value;
    document.documentElement.dataset.theme = theme;
    write(themeKey, theme);
  };
  appearance.append(color);
  body.append(appearance);
  const check = el('input', undefined, { type: 'checkbox' });
  check.checked = state.persist;
  const preference = el('label', undefined, { class: 'settings-row' });
  preference.append(check, t('persist'));
  check.onchange = () => {
    const ok = write(storeName(state.identity), check.checked ? JSON.stringify(savedLocations()) : null);
    if (ok) state.persist = check.checked;
    else { check.checked = state.persist; setStatus('storageError'); }
  };
  body.append(preference, button('clearSaved', () => {
    if (!window.confirm(t('clearConfirm'))) return;
    if (!write(storeName(state.identity), state.persist ? JSON.stringify(emptyLists()) : null)) {
      setStatus('storageError');
      return;
    }
    state.lists = emptyLists();
    state.restoringTree = false;
    for (const key of state.roots) trimBranch(key);
    state.current = undefined;
    state.highlight = undefined;
    state.revealedItem = undefined;
    render();
  }));
}

function showDialog(type) {
  dialogType = type;
  if (!$('dialog').open) $('dialog').showModal();
  paintDialog();
  $('close').focus();
}

function render() {
  const focus = document.activeElement?.dataset?.focus;
  document.documentElement.lang = language;
  $('language').value = language;
  for (const item of document.querySelectorAll('[data-t], [data-aria], [data-placeholder], [data-title]')) {
    if (item.dataset.t) item.textContent = t(item.dataset.t);
    if (item.dataset.aria) item.setAttribute('aria-label', t(item.dataset.aria));
    if (item.dataset.placeholder) item.placeholder = t(item.dataset.placeholder);
    if (item.dataset.title) item.title = t(item.dataset.title);
  }
  $('setup-note').textContent = setupKey ? t(setupKey) : '';
  $('workspace').hidden = !state;
  $('welcome').hidden = Boolean(state);
  for (const key of ['account', 'logout', 'switch']) $(key).hidden = !state;
  $('personal').hidden = !allowPersonal;
  $('count').textContent = accessCount === undefined ? '--' : accessCount.toLocaleString(language);
  filterControls();
  if (state) { paintTree(); paintContent(); }
  if (focus) Array.from(document.querySelectorAll('[data-focus]')).find(node => node.dataset.focus === focus)?.focus({ preventScroll: true });
  paintDialog();
  renderStatus();
}

function setNav(open) {
  $('panes').classList.toggle('nav-open', open);
  $('mobile-nav').setAttribute('aria-expanded', open);
}

async function logout() {
  if (!state || authBusy) return;
  const identity = state.identity;
  authBusy = true;
  endSession();
  render();
  try {
    await identity.logout();
    setStatus('signedOut');
  } catch {
    await identity.clear?.().catch(() => {});
    setStatus('authError');
  } finally { authBusy = false; render(); }
}

$('switch').onclick = async () => {
  if (!state || authBusy) return;
  const identity = state.identity;
  endSession();
  render();
  try { await identity.clear?.(); }
  catch { setStatus('authError'); return; }
  if (state) return;
  $(identity.personal && allowPersonal ? 'personal' : 'login').focus();
};
$('logout').onclick = logout;
$('help').onclick = () => showDialog('help');
$('settings').onclick = () => showDialog('settings');
$('close').onclick = () => $('dialog').close();
$('refresh').onclick = refresh;
$('folders-first').onchange = render;
$('scope').onchange = filterControls;
$('target').onchange = filterControls;
$('filters').onsubmit = event => { event.preventDefault(); $('search').requestSubmit(); };
$('language').onchange = event => {
  language = event.target.value;
  write(languageKey, language);
  render();
};
$('conditions').onclick = () => {
  const panel = $('filters');
  panel.hidden = !panel.hidden;
  $('conditions').setAttribute('aria-expanded', !panel.hidden);
};
$('mobile-nav').onclick = () => setNav(!$('panes').classList.contains('nav-open'));
$('search').onsubmit = event => {
  event.preventDefault();
  try { void runSearch(searchOptions()); }
  catch (error) { setStatus(undefined, error); }
};

const divider = $('divider');
function resize(width) {
  const size = Math.max(220, Math.min(490, Math.round(width)));
  $('panes').style.setProperty('--nav', size + 'px');
  divider.setAttribute('aria-valuenow', size);
}
divider.onpointerdown = event => {
  if (event.button === 0) divider.setPointerCapture(event.pointerId);
};
divider.onpointermove = event => {
  if (divider.hasPointerCapture(event.pointerId)) resize(event.clientX - $('panes').getBoundingClientRect().left);
};
divider.onkeydown = event => {
  if (['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) {
    event.preventDefault();
    resize(event.key === 'Home' ? 220 : event.key === 'End' ? 490 :
      Number(divider.getAttribute('aria-valuenow')) + (event.key === 'ArrowRight' ? 20 : -20));
  }
};

addEventListener('pagehide', () => { endSession(); render(); });
addEventListener('pageshow', event => {
  if (!event.persisted || !configured) return;
  const resumed = new URL(location.href);
  resumed.searchParams.set('auth-return', 'ok');
  location.replace(resumed);
});
render();
async function initializeSignIn() {
  try {
    await finishSignIn();
    setupKey = '';
  } catch (error) {
    setupKey = error.key;
    throw error;
  } finally { render(); }
}
if (configured) void initializeSignIn().then(() => {
  const identity = activeIdentity();
  if (identity) startSession(identity);
  if (authReturn && authReturn !== 'ok') setStatus(['authError', 'authRegistration', 'consent'].includes(authReturn) ? authReturn : 'authError');
}).catch(() => {});

const landing = new URL(location.href);
const authReturn = landing.searchParams.get('auth-return');
void loadAccessCount(landing).then(count => {
  if (count === undefined) return;
  accessCount = count;
  $('count').textContent = accessCount.toLocaleString(language);
});
if (authReturn !== null) {
  landing.searchParams.delete('auth-return');
  history.replaceState(history.state, '', landing);
}

