
import { configured, allowPersonal, finishSignIn, signIn } from './auth.js?v=1.0.9';
import { detectLanguage, languages, translate } from './i18n.js?v=1.0.9';

let language = detectLanguage();
try {
  const preference = localStorage.getItem('monja.cloud.language');
  if (languages.includes(preference)) language = preference;
} catch {}
const t = key => translate(language, key);
document.documentElement.lang = language;
document.getElementById('auth-title').textContent = t('authEntry');
document.getElementById('auth-back').textContent = t('authBack');
const progress = document.getElementById('auth-progress');

const parameters = new URL(location.href).searchParams;
const account = parameters.get('account');
const tenant = account === 'guest' ? parameters.get('tenant')?.trim() : undefined;
if (!configured) progress.textContent = t('setup');
else if (account === 'personal' && !allowPersonal) progress.textContent = t('authPersonalDisabled');
else if (account === 'guest' && !tenant) {
  progress.textContent = t('guestHint');
  document.getElementById('guest-tenant-label').textContent = t('guestTenant');
  document.getElementById('guest-submit').textContent = t('guestLogin');
  document.getElementById('guest-form').hidden = false;
} else if (!['work', 'personal', 'guest'].includes(account)) progress.textContent = t('authError');
else {
  try {
    progress.textContent = t('authPreparing');
    await finishSignIn();
    progress.textContent = t('authWait');
    await signIn(account === 'personal', tenant);
  } catch (error) {
    progress.textContent = t(error.key || 'authError');
  }
}

