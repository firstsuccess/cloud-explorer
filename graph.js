
const base = 'https://graph.microsoft.com/v1.0';
const enc = encodeURIComponent;
const itemFields = 'id,name,webUrl,folder,file,size,lastModifiedDateTime,lastModifiedBy,parentReference,remoteItem,sharepointIds,root';
const driveFields = 'id,name,webUrl,driveType,sharepointIds';
const siteFields = 'id,displayName,name,webUrl';
const itemPath = (drive, id) => '/drives/' + enc(drive) + (id ? '/items/' + enc(id) : '/root');
const select = (fields) => '?$select=' + fields;
const itemKey = (drive, id) => JSON.stringify([drive, id]);
export const graphError = (key) => Object.assign(new Error(key), { key });

export function officialUrl(value) {
  try {
    const url = new URL(value);
    const host = url.hostname;
    if (url.protocol === 'https:' && !url.port && !url.username && !url.password &&
      (/^[a-z0-9-]+\.sharepoint\.com$/.test(host) ||
        ['onedrive.live.com', '1drv.ms', 'teams.microsoft.com', 'teams.cloud.microsoft'].includes(host))) return url;
  } catch {}
  return null;
}

export class PageCache {
  constructor({ ttl = 60000, max = 100, now = Date.now } = {}) {
    Object.assign(this, { ttl, max, now });
    this.pages = new Map();
    this.pending = new Map();
  }

  get(key, load) {
    const entry = this.pages.get(key);
    this.pages.delete(key);
    if (entry && this.now() - entry.time < this.ttl) {
      this.pages.set(key, entry);
      return Promise.resolve(entry.value);
    }
    if (this.pending.has(key)) return this.pending.get(key);
    const request = Promise.resolve().then(load).then(value => {
      if (this.pending.get(key) === request) {
        this.pages.set(key, { value, time: this.now() });
        while (this.pages.size > this.max) this.pages.delete(this.pages.keys().next().value);
      }
      return value;
    }).finally(() => {
      if (this.pending.get(key) === request) this.pending.delete(key);
    });
    this.pending.set(key, request);
    return request;
  }

  invalidateGroup(prefix) {
    for (const index of [this.pages, this.pending]) {
      for (const key of index.keys()) if (key.startsWith(prefix)) index.delete(key);
    }
  }

  clear() {
    this.pages.clear();
    this.pending.clear();
  }
}

function pause(ms, signal) {
  return new Promise((resolve, reject) => {
    signal?.throwIfAborted();
    const abort = () => {
      clearTimeout(timer);
      reject(signal.reason);
    };
    const timer = setTimeout(() => {
      signal?.removeEventListener('abort', abort);
      resolve();
    }, ms);
    signal?.addEventListener('abort', abort, { once: true });
  });
}

export function graphUrl(path) {
  const url = new URL(path.startsWith('/') ? base + path : path);
  if (url.origin !== new URL(base).origin || url.username || url.password || url.hash ||
    !/^\/v1\.0\/(?:me|teams|sites|drives|search)(?:\/|$)/i.test(url.pathname) ||
    /\/(?:content|thumbnails)(?:\/|$)/i.test(decodeURIComponent(url.pathname))) throw graphError('unsafe');
  return url.href;
}

const errors = { 401: 'authError', 403: 'forbidden', 404: 'missing', 429: 'throttle' };

export class GraphTransport {
  constructor(token, signal, fetcher = (...args) => globalThis.fetch(...args), timeoutMs = 15000) {
    Object.assign(this, { token, signal, fetcher, timeoutMs });
  }

  async request(path, scope, { body, signal = this.signal } = {}) {
    const url = graphUrl(path);
    if (body && url !== base + '/search/query') throw graphError('unsafe');
    let refreshed = false;
    for (let attempt = 0; attempt < 3; attempt++) {
      signal?.throwIfAborted();
      const access = await this.token(scope, refreshed);
      signal?.throwIfAborted();
      const timeout = new AbortController();
      const stop = () => timeout.abort(signal.reason);
      signal?.addEventListener('abort', stop, { once: true });
      const timer = setTimeout(() => timeout.abort(graphError('timeout')), this.timeoutMs);
      let retry;
      try {
        const response = await this.fetcher(url, {
          method: body ? 'POST' : 'GET', signal: timeout.signal, credentials: 'omit',
          redirect: 'error', cache: 'no-store', referrerPolicy: 'no-referrer',
          headers: { Authorization: 'Bearer ' + access, Accept: 'application/json', ...(body && { 'Content-Type': 'application/json' }) },
          ...(body && { body: JSON.stringify(body) })
        });
        if (response.ok) return await response.json();
        if (response.status === 401 && !refreshed && attempt < 2) {
          refreshed = true;
          continue;
        }
        const key = errors[response.status] || (response.status >= 500 ? 'serverError' : 'apiError');
        if (![429, 502, 503, 504].includes(response.status) || attempt === 2) throw graphError(key);
        const header = response.headers.get('Retry-After');
        const delay = header === null ? NaN : /^\d+$/.test(header) ? Number(header) * 1000 : Date.parse(header) - Date.now();
        retry = Number.isFinite(delay) ? Math.max(0, delay) : 700 * 2 ** attempt;
        if (retry > 15000) throw graphError(key);
      } catch (error) {
        if (timeout.signal.aborted) throw timeout.signal.reason;
        throw error.key ? error : graphError('network');
      } finally {
        clearTimeout(timer);
        signal?.removeEventListener('abort', stop);
      }
      await pause(retry, signal);
    }
  }
}

const site = value => ({
  kind: 'site', id: value.id, name: value.displayName || value.name, url: value.webUrl, service: 'sharepoint'
});
const library = (value, source = 'sharepoint') => ({
  kind: 'drive', drive: value.id, name: value.name, url: value.webUrl, service: source, driveType: value.driveType
});
export function identifyService(url) {
  const address = officialUrl(url);
  if (!address) return '';
  if (address.hostname === 'onedrive.live.com' || address.hostname === '1drv.ms' ||
    (address.hostname.endsWith('-my.sharepoint.com') && /^\/personal\//i.test(address.pathname))) return 'onedrive';
  return address.hostname.endsWith('.sharepoint.com') ? 'sharepoint' : '';
}

export function toItem(value, fallbackDrive, service) {
  const remote = value.remoteItem;
  const item = remote ? { ...value, ...remote, parentReference: remote.parentReference, id: remote.id } : value;
  return {
    kind: item.folder || item.root ? 'folder' : item.file ? 'file' : 'other',
    id: item.id, drive: item.parentReference?.driveId || (!remote ? fallbackDrive : undefined),
    parentId: item.parentReference?.id, parentPath: item.parentReference?.path,
    siteId: item.parentReference?.siteId, tenantSite: item.sharepointIds, isRoot: Boolean(item.root),
    name: item.name, url: item.webUrl, size: item.size, modified: item.lastModifiedDateTime,
    editor: item.lastModifiedBy?.user?.displayName, service: (remote ? '' : service) || identifyService(item.webUrl)
  };
}
export const isFolder = node => node.kind !== 'file' && node.kind !== 'other';
export const driveIdentity = node => node.drive && node.id ? itemKey(node.drive, node.id) : '';

export function channelParent(value, currentTeam) {
  const template = value['@odata.id'] || '';
  const match = template.match(/^https:\/\/graph\.microsoft\.com\/v1\.0\/(?:tenants\/[^/]+\/)?teams\/([^/]+)\/channels\/[^/?#]+$/i);
  return match ? decodeURIComponent(match[1]) : currentTeam;
}

export function withinUrl(value, container) {
  const item = officialUrl(value);
  const root = officialUrl(container);
  if (!item || !root || item.origin !== root.origin) return false;
  const path = url => {
    try { return decodeURIComponent(url.pathname).replace(/\/+$/, '').toLowerCase(); } catch { return url.pathname; }
  };
  return path(item) === path(root) || path(item).startsWith(path(root) + '/');
}

function quote(value) {
  return '"' + value.replace(/["\\\u0000-\u001f]/g, ' ').trim() + '"';
}

export function officeQuery(options, paths) {
  const phrase = quote(options.keyword);
  const parts = [options.target === 'content' ? phrase : 'Filename' + (options.match === 'exact' ? '=' : ':') + phrase];
  if (paths.length) parts.push('(' + paths.map(path => 'Path:' + quote(officialUrl(path).origin + officialUrl(path).pathname)).join(' OR ') + ')');
  if (options.ext) parts.push('FileExtension:' + options.ext);
  if (options.from) parts.push('LastModifiedTime>=' + options.from + 'T00:00:00Z');
  if (options.to) {
    const next = new Date(Date.parse(options.to + 'T00:00:00Z') + 86400000);
    parts.push('LastModifiedTime<' + next.toISOString());
  }
  return parts.join(' AND ');
}

export function resultMatches(item, options) {
  const name = item.name?.normalize('NFC').toLowerCase() || '';
  const keyword = options.keyword.normalize('NFC').toLowerCase();
  if (!['folder', 'file'].includes(item.kind)) return false;
  if (options.target === 'file' && item.kind !== 'file' || options.target === 'folder' && item.kind !== 'folder') return false;
  if (options.target !== 'content' && (options.match === 'exact' ? name !== keyword : !name.includes(keyword))) return false;
  if (options.ext && (item.kind !== 'file' || !name.endsWith('.' + options.ext))) return false;
  const date = item.modified?.slice(0, 10);
  if ((options.from || options.to) && !date || options.from && date < options.from || options.to && date > options.to) return false;
  return true;
}

export class MicrosoftProvider {
  constructor(transport, { personal = false, signal } = {}) {
    this.api = transport;
    this.personal = personal;
    this.signal = signal;
    this.fileScope = personal ? 'Files.Read' : 'Files.Read.All';
  }

  async list(node, cursor) {
    const collect = async (url, scope, convert) => {
      const data = await this.api.request(cursor || url, scope);
      return { items: (data.value || []).map(convert).filter(Boolean), next: data['@odata.nextLink'] };
    };
    switch (node.kind) {
      case 'teams':
        return collect('/me/joinedTeams', 'Team.ReadBasic.All', value => ({
          kind: 'team', id: value.id, name: value.displayName, service: 'teams'
        }));
      case 'team':
        return collect('/teams/' + enc(node.id) + '/allChannels', 'Channel.ReadBasic.All', value => ({
          kind: 'channel', id: value.id, team: channelParent(value, node.id), teamName: node.name,
          name: value.displayName, url: value.webUrl, membership: value.membershipType, service: 'teams'
        }));
      case 'sites':
        return { items: ['followed', 'discover'].map(kind => ({ kind, service: 'sharepoint', label: kind })) };
      case 'followed':
        return collect('/me/followedSites', 'Sites.Read.All', site);
      case 'discover':
        return collect('/sites?search=' + enc(node.query || '*') + '&$select=' + siteFields, 'Sites.Read.All', site);
      case 'site':
        return collect('/sites/' + enc(node.id) + '/drives' + select(driveFields), 'Sites.Read.All', value => library(value));
      case 'onedrive': {
        if (!cursor) await this.ownDrive();
        const drive = this.own;
        const result = await collect(itemPath(drive.drive) + '/children' + select(itemFields), this.fileScope, value => toItem(value, drive.drive, 'onedrive'));
        return { ...result, root: { ...drive, kind: 'folder', id: drive.rootId, isRoot: true } };
      }
      case 'channel': {
        const place = node.place || await this.channelLocation(node);
        const page = await collect(itemPath(place.drive, place.id) + '/children' + select(itemFields), this.fileScope,
          value => toItem(value, place.drive, 'teams'));
        return { ...page, place };
      }
      case 'drive':
      case 'folder':
        if (!node.drive) throw graphError('missing');
        return collect(itemPath(node.drive, node.kind === 'folder' ? node.id : undefined) + '/children' + select(itemFields),
          this.fileScope, value => toItem(value, node.drive, node.service));
      default: throw graphError('apiError');
    }
  }

  async ownDrive() {
    if (!this.own) {
      this.ownRequest ??= this.api.request('/me/drive' + select(driveFields), this.fileScope)
        .then(async value => {
          const root = await this.api.request(itemPath(value.id) + select('id,webUrl'), this.fileScope);
          this.own = { ...library(value, 'onedrive'), url: root.webUrl || value.webUrl, rootId: root.id };
          return this.own;
        })
        .finally(() => { this.ownRequest = undefined; });
      return this.ownRequest;
    }
    return this.own;
  }

  async channelLocation(node) {
    const value = await this.api.request('/teams/' + enc(node.team) + '/channels/' + enc(node.id) + '/filesFolder', this.fileScope);
    const place = toItem(value, undefined, 'teams');
    if (!place.drive || !place.id || place.kind !== 'folder') throw graphError('missing');
    return place;
  }

  async siteByUrl(url) {
    const address = officialUrl(url);
    if (!address) throw graphError('unsafe');
    if (!address.hostname.endsWith('.sharepoint.com')) throw graphError('needSiteUrl');
    let parts;
    try { parts = address.pathname.split('/').filter(Boolean).map(decodeURIComponent); }
    catch { throw graphError('unsafe'); }
    if (parts.some(part => /[\/\\\u0000-\u001f]/.test(part) || ['.', '..'].includes(part))) throw graphError('unsafe');
    const routed = /^:[a-z]:$/i.test(parts[0] || '');
    if (routed) {
      if (parts[1] !== 'r') throw graphError('needSiteUrl');
      parts = parts.slice(2);
    }
    const managed = /^(sites|teams)$/i.test(parts[0] || '');
    if ((managed && !parts[1]) || (parts.length && !managed && (routed || parts[0].startsWith('_')))) throw graphError('needSiteUrl');
    const fetchSite = async path => site(await this.api.request(
      '/sites/' + address.hostname + (path.length ? ':/' + path.map(enc).join('/') : '') + select(siteFields), 'Sites.Read.All'
    ));
    if (managed && parts.length > 2) {
      // Keep exact subsite URLs and recognize ordinary library and page URLs.
      if (!routed && !parts.some(part => /\.[a-z\d]{1,12}$/i.test(part))) {
        try { return await fetchSite(parts); }
        catch (error) { if (error.key !== 'missing') throw error; }
      }
      return fetchSite(parts.slice(0, 2));
    }
    return fetchSite(parts);
  }

  async info(drive, id, signal) {
    if (!drive) throw graphError('missing');
    return toItem(await this.api.request(itemPath(drive, id) + select(itemFields), this.fileScope, { signal }), drive);
  }

  async driveInfo(drive, signal) {
    const value = await this.api.request('/drives/' + enc(drive) + select(driveFields), this.fileScope, { signal });
    return { ...library(value, value.driveType === 'documentLibrary' ? 'sharepoint' : 'onedrive'), tenantSite: value.sharepointIds };
  }

  async siteInfo(id, signal) {
    return site(await this.api.request('/sites/' + enc(id) + select(siteFields), 'Sites.Read.All', { signal }));
  }

  async search(options, context, cursor, signal) {
    if (this.personal || options.scope === 'oneShared') {
      const drive = await this.ownDrive();
      const folder = options.scope === 'folder' ? context.folder : null;
      const target = folder?.drive || context.drive || drive.drive;
      const query = enc(options.keyword.replaceAll("'", "''")).replaceAll("'", '%27');
      const searchPath = options.scope === 'oneShared' ? '/me/drive' : itemPath(target, folder?.id);
      const path = searchPath + "/search(q='" + query + "')" + select(itemFields);
      const data = await this.api.request(cursor || path, this.fileScope, { signal });
      return {
        items: (data.value || []).map(value => toItem(value, target, 'onedrive')).filter(item => resultMatches(item, options)),
        next: data['@odata.nextLink']
      };
    }
    const paths = context.paths.filter(path => officialUrl(path));
    const from = cursor || 0;
    const size = 50;
    const data = await this.api.request('/search/query', this.fileScope, { signal, body: {
      requests: [{ entityTypes: ['driveItem'], query: { queryString: officeQuery(options, paths) }, from, size }]
    } });
    const container = data.value?.[0]?.hitsContainers?.[0];
    const items = (container?.hits || []).flatMap(hit => hit.resource ? [toItem(hit.resource)] : []);
    return { items: items.filter(item => resultMatches(item, options)), next: container?.moreResultsAvailable ? from + size : undefined };
  }
}

export async function traceAncestors(provider, hit, signal) {
  const fresh = await provider.info(hit.drive, hit.id, signal);
  const chain = [fresh];
  const visited = new Set([driveIdentity(fresh)]);
  let item = fresh;
  let partial = !fresh.isRoot && !fresh.parentId;
  while (item.parentId && !item.isRoot) {
    const key = itemKey(item.drive, item.parentId);
    if (visited.has(key)) { partial = true; break; }
    try {
      const parent = await provider.info(item.drive, item.parentId, signal);
      if (parent.kind !== 'folder') { partial = true; break; }
      visited.add(key);
      chain.unshift(parent);
      item = parent;
      if (!item.isRoot && !item.parentId) partial = true;
    } catch (error) {
      if (!['missing', 'forbidden'].includes(error.key)) throw error;
      partial = true;
      break;
    }
  }
  return { chain, partial };
}

