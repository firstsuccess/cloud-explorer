
import { MicrosoftProvider, GraphTransport } from '../graph.js';

const tenant = 'https://monja-example.sharepoint.com';
const siteUrl = tenant + '/sites/Operations';
const libraryUrl = siteUrl + '/Documents';
const oneUrl = 'https://monja-example-my.sharepoint.com/personal/user/Documents';
const siteId = 'monja-example.sharepoint.com,site-guid,web-guid';
const site = { id: siteId, displayName: 'Operations', webUrl: siteUrl };
const own = { id: 'own', name: 'OneDrive', webUrl: oneUrl, driveType: 'business', root: { id: 'ownRoot', webUrl: oneUrl } };
const library = { id: 'library', name: 'Documents', webUrl: libraryUrl, driveType: 'documentLibrary' };
export const specialName = '<img src=x onerror=alert(1)> & Plan.xlsx';

function item(id, name, parent, path, { drive = 'library', folder = true, root = false } = {}) {
  const isOwn = drive === 'own';
  return {
    id, name, webUrl: (isOwn ? oneUrl : libraryUrl) + path,
    parentReference: { id: parent, driveId: drive, path: '/drives/' + drive + '/root:' + path.slice(0, path.lastIndexOf('/')), siteId: !isOwn ? siteId : undefined },
    ...(folder ? { folder: {} } : { file: {}, size: 12000 }),
    ...(root ? { root: {} } : {}),
    lastModifiedDateTime: '2026-11-19T03:04:00Z', lastModifiedBy: { user: { displayName: 'Mock User' } }
  };
}

const items = {
  root: item('root', 'Documents', undefined, '', { root: true }),
  standard: item('standard', 'General', 'root', '/General'),
  private: item('private', 'Private', 'root', '/Private'),
  shared: item('shared', 'Shared', 'root', '/Shared'),
  reports: item('reports', 'Reports', 'standard', '/General/Reports'),
  file: item('file', specialName, 'reports', '/General/Reports/Plan.xlsx', { folder: false }),
  nextFile: item('nextFile', 'Notes.docx', 'reports', '/General/Reports/Notes.docx', { folder: false }),
  blocked: item('blocked', 'Accessible folder', 'restricted', '/Restricted/Accessible'),
  blockedFile: item('blockedFile', 'Plan secret.xlsx', 'blocked', '/Restricted/Accessible/Plan.xlsx', { folder: false }),
  orphan: item('orphan', 'Plan orphan.xlsx', 'restricted', '/Restricted/Orphan.xlsx', { folder: false }),
  ownRoot: item('ownRoot', 'OneDrive', undefined, '', { drive: 'own', root: true }),
  personal: item('personal', 'Personal', 'ownRoot', '/Personal', { drive: 'own' })
};

const prefix = 'https://graph.microsoft.com/v1.0';
const entries = Object.values(items);

export function mockFetch(log = []) {
  return async (url, request) => {
    const address = new URL(url);
    const path = decodeURIComponent(address.pathname.slice('/v1.0'.length));
    const page = value => ({ value });
    const response = (value, code = 200) => new Response(JSON.stringify(value), { status: code, headers: { 'Content-Type': 'application/json' } });
    log.push({ path, method: request.method, body: request.body, scope: request.headers.Authorization });
    if (path === '/me/joinedTeams') return response(page([{ id: 'team', displayName: 'Operations team' }]));
    if (path === '/teams/team/allChannels') return response(page(['standard', 'private', 'shared'].map((id, i) => ({
      id, displayName: items[id].name, membershipType: id,
      '@odata.id': prefix + '/tenants/ext/teams/' + (i === 2 ? 'host' : 'team') + '/channels/' + id
    }))));
    const channel = path.match(/^\/teams\/(team|host)\/channels\/([^/]+)\/filesFolder$/);
    if (channel) return response(channel[2] === 'shared' && channel[1] !== 'host' ? {} : items[channel[2]]);
    if (path === '/sites' || path === '/me/followedSites') return response(page([site]));
    if (path === '/sites/' + siteId || path === '/sites/monja-example.sharepoint.com:/sites/Operations') return response(site);
    if (path === '/sites/' + siteId + '/drives') return response(page([library]));
    if (path === '/me/drive' || path === '/drives/own') return response(own);
    if (path === '/drives/library') return response(library);
    if (path === '/search/query') {
      const from = JSON.parse(request.body).requests[0].from;
      const results = from ? [items.file, items.nextFile, items.orphan] : [items.file, items.file, items.reports, items.blockedFile];
      return response({ value: [{ hitsContainers: [{
        hits: results.map(resource => ({ resource, summary: 'never render this snippet' })), moreResultsAvailable: !from
      }] }] });
    }
    if (path.startsWith('/me/drive/search(q=')) return response(page([{ id: 'remote', remoteItem: items.file }]));
    if (path.includes('/search(q=')) return response(page([items.personal]));
    const pattern = path.match(/^\/drives\/([^/]+)\/(?:root|items\/([^/]+))(\/children)?$/);
    if (pattern) {
      const [, drive, id = drive === 'own' ? 'ownRoot' : 'root', children] = pattern;
      if (id === 'restricted') return response({}, 403);
      const current = items[id];
      if (!current) return response({}, 404);
      if (!children) return response(current);
      let childrenItems = entries.filter(item => item.parentReference.id === id);
      if (id === 'ownRoot') childrenItems.push({ id: 'shortcut', remoteItem: items.reports });
      if (id !== 'reports') return response(page(childrenItems));
      if (address.searchParams.has('$skiptoken')) return response(page([items.nextFile]));
      return response({ value: [items.file], '@odata.nextLink': prefix + path + '?$skiptoken=second' });
    }
    return response({}, 404);
  };
}

export function mockProvider(signal, personal = false, log) {
  return new MicrosoftProvider(new GraphTransport(async scope => scope, signal, mockFetch(log)), { personal, signal });
}

