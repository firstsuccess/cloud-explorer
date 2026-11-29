
import { config } from './config.js?v=1.0.4';
import { graphError } from './graph.js';

const workScopes = Object.freeze(['Files.Read.All', 'Sites.Read.All', 'Team.ReadBasic.All', 'Channel.ReadBasic.All']);
const personalScopes = Object.freeze(['Files.Read']);

function graphScopes(personal, required) {
  const scopes = personal ? personalScopes : workScopes;
  if (required !== undefined && !scopes.includes(required)) {
    throw graphError('forbidden');
  }
  return [...scopes];
}
const authPage = new URL('./auth.html', import.meta.url).href;
const authority = personal => 'https://login.microsoftonline.com/' + (personal ? 'consumers' : 'organizations');
const uuid = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const clientId = typeof config.clientId === 'string' ? config.clientId.trim() : '';
export const configured = uuid.test(clientId);
export const allowPersonal = config.allowPersonal;
let client;
let preparing;

export function prepareAuth() {
  if (!configured) return Promise.reject(graphError('setup'));
  preparing ??= initializeAuth().catch(() => {
    preparing = undefined;
    throw graphError('authLoad');
  });
  return preparing;
}

async function initializeAuth() {
  if (!globalThis.msal) {
    const script = document.createElement('script');
    script.src = new URL('./vendor/msal-browser.min.js', import.meta.url);
    script.integrity = 'sha256-7TzRyf2wj8PYnG1baFkQYdUZcr2exrzVt9i7XdL9Hdw=';
    await new Promise((resolve, reject) => {
      script.onload = resolve;
      script.onerror = () => { script.remove(); reject(new Error('MSAL')); };
      document.head.append(script);
    });
  }
  const app = new globalThis.msal.PublicClientApplication({
    auth: { clientId, authority: authority(false), redirectUri: authPage, postLogoutRedirectUri: authPage, navigateToLoginRequestUrl: false },
    cache: { cacheLocation: 'sessionStorage', cacheMigrationEnabled: false }
  });
  await app.initialize();
  client = app;
}

function translateError(error) {
  const info = String(error.errorCode || '') + ' ' + String(error.subError || '') + ' ' + String(error.message || '');
  if (/consent_required|AADSTS65001|AADSTS90094|AADSTS65004/i.test(info)) return graphError('consent');
  if (/AADSTS50011|AADSTS700016/i.test(info)) return graphError('authRegistration');
  return graphError('authError');
}

export async function signIn(personal, tenant) {
  if (tenant !== undefined && (personal || !uuid.test(tenant))) throw graphError('guestTenantInvalid');
  if (!client) throw graphError('authError');
  try {
    await client.loginRedirect({
      authority: tenant ? 'https://login.microsoftonline.com/' + tenant : authority(personal),
      scopes: graphScopes(personal), prompt: 'select_account',
      onRedirectNavigate(url) {
        location.replace(url);
        return false;
      }
    });
  } catch (error) { throw translateError(error); }
}

export async function finishSignIn() {
  await prepareAuth();
  try {
    const result = await client.handleRedirectPromise();
    if (result?.account) client.setActiveAccount(result.account);
  } catch (error) { throw translateError(error); }
}

export function activeIdentity() {
  const account = client?.getActiveAccount();
  if (!account) return undefined;
  return identity(account, account.tenantId === '9188040d-6c67-4c5b-b112-36a304b66dad');
}

function identity(account, personal) {
  const tenantAuthority = !personal && uuid.test(account.tenantId) ?
    'https://login.microsoftonline.com/' + account.tenantId : authority(personal);
  return {
    key: JSON.stringify([account.tenantId, account.homeAccountId, account.localAccountId]),
    personal,
    name: [account.name, account.username].filter(Boolean).join(' · '),
    async token(scope, forceRefresh) {
      const scopes = graphScopes(personal, scope);
      try {
        return (await client.acquireTokenSilent({ account, authority: tenantAuthority, scopes, forceRefresh })).accessToken;
      } catch (error) { throw translateError(error); }
    },
    clear: () => client.clearCache({ account }),
    logout: () => client.logoutRedirect({ account, authority: authority(personal) })
  };
}

