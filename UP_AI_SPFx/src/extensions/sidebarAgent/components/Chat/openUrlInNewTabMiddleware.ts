// src/openUrlInNewTabMiddleware.ts

// Preferred: typed middleware (webchat exports this type)
// If your project doesn't have the type, see the fallback below.
import type { CardActionMiddleware } from 'botframework-webchat-api';

/**
 * Intercepts Action.OpenUrl (including Suggested Actions & card buttons)
 * and opens them via the provided openExternal(url) function.
 */
export const makeOpenUrlInNewTabMiddleware = (
  openExternal: (url: string) => void
): CardActionMiddleware =>
  () =>
    next =>
    ({ cardAction, getSignInUrl, target }) => {
      const type = cardAction?.type?.toLowerCase?.();

      if (type === 'openurl') {
        const url =
          typeof cardAction.value === 'string'
            ? cardAction.value
            : (cardAction as any)?.value?.url || (cardAction as any)?.value?.href || '';

        if (url && /^https?:\/\//i.test(url)) {
          openExternal(url);
          return {}; // signal "handled"
        }
      }

      return next({ cardAction, getSignInUrl, target });
    };

/* -------------------- Fallback (no types) --------------------
If you get typing noise about 'botframework-webchat-api',
comment out the import above and use the untyped factory below.

export const makeOpenUrlInNewTabMiddleware = (openExternal: (url: string) => void) =>
  () =>
    (next: any) =>
    ({ cardAction, getSignInUrl, target }: any) => {
      const type = cardAction?.type?.toLowerCase?.();
      if (type === 'openurl') {
        const url =
          typeof cardAction.value === 'string'
            ? cardAction.value
            : (cardAction as any)?.value?.url || (cardAction as any)?.value?.href || '';
        if (url && /^https?:\/\//i.test(url)) {
          openExternal(url);
          return {};
        }
      }
      return next({ cardAction, getSignInUrl, target });
    };
---------------------------------------------------------------- */
