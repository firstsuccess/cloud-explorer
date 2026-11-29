
import { finishSignIn } from './auth.js?v=1.0.9';

if (window === window.top) {
  let outcome = 'ok';
  try {
    if (location.hash || location.search) await finishSignIn();
  } catch (error) {
    outcome = ['authRegistration', 'consent'].includes(error.key) ? error.key : 'authError';
  }
  const app = new URL('./', location.href);
  app.searchParams.set('auth-return', outcome);
  location.replace(app);
}

