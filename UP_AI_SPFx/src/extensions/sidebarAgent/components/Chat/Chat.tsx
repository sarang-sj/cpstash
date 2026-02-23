import * as React from 'react';
import { useEffect, useMemo, useRef, useState, useCallback } from 'react';
import { Components, createStore } from 'botframework-webchat';
import {
  ConnectionSettings,
  CopilotStudioClient,
  CopilotStudioWebChat,
  CopilotStudioWebChatConnection
} from '@microsoft/agents-copilotstudio-client';
import { acquireToken } from './acquireToken';
import { FluentThemeProvider } from 'botframework-webchat-fluent-theme';
import { Panel, PanelType, PrimaryButton, Text } from '@fluentui/react';

const { BasicWebChat, Composer } = Components;

export interface IChatProps {
  appClientId: string;
  tenantId: string;
  environmentId?: string;
  agentIdentifier?: string;
  directConnectUrl?: string;
  showTyping?: boolean;
  currentUserLogin?: string;
  baseUrl?: string;
  agentAvatarUrl?: string;
  greetingMessage?: string;
}

/* ========================= Helpers ========================= */

function isOfficeDoc(pathname: string) {
  const ext = (pathname.split('.').pop() || '').toLowerCase();
  return ['doc', 'docx', 'ppt', 'pptx', 'xls', 'xlsx'].includes(ext);
}
function isPdf(pathname: string) {
  return pathname.toLowerCase().endsWith('.pdf');
}

/**
 * Build ordered candidates for iframe-friendly viewing.
 * We will try candidates in order until one loads.
 */
function buildEmbedCandidates(rawUrl: string): string[] {
  try {
    const u = new URL(rawUrl);
    const host = u.hostname.toLowerCase();
    const isSP = host.endsWith('.sharepoint.com') || host.includes('.sharepoint.com');
    const isOD = host.endsWith('onedrive.live.com') || host.endsWith('1drv.ms');

    const candidates: string[] = [rawUrl];

    // PDFs on SPO/OneDrive: SPO viewer with ?web=1 works well
    if ((isSP || isOD) && isPdf(u.pathname)) {
      const u1 = new URL(rawUrl);
      u1.searchParams.delete('download');
      u1.searchParams.set('web', '1');
      candidates.unshift(u1.toString());
      return Array.from(new Set(candidates));
    }

    // Office docs on SPO: try Doc.aspx embed + ?web=1
    if (isSP && isOfficeDoc(u.pathname)) {
      const src = encodeURIComponent(rawUrl);
      const docAspx = `${u.protocol}//${u.host}/_layouts/15/Doc.aspx?src=${src}&action=embedview`;
      const u2 = new URL(rawUrl);
      u2.searchParams.set('web', '1');
      candidates.unshift(docAspx, u2.toString());
      return Array.from(new Set(candidates));
    }

    // Office docs off-SPO / OneDrive: Office Web Viewer
    if ((isOD || !isSP) && isOfficeDoc(u.pathname)) {
      const owv = `https://view.officeapps.live.com/op/embed.aspx?src=${encodeURIComponent(rawUrl)}`;
      candidates.unshift(owv);
      return Array.from(new Set(candidates));
    }

    // Everything else on SPO: try ?web=1 first (inline SPO viewer)
    if (isSP) {
      const u3 = new URL(rawUrl);
      u3.searchParams.set('web', '1');
      candidates.unshift(u3.toString());
    }

    return Array.from(new Set(candidates));
  } catch {
    return [rawUrl];
  }
}

/* ========================= Component ========================= */

const Chat: React.FC<IChatProps> = ({
  appClientId,
  tenantId,
  environmentId,
  agentIdentifier,
  directConnectUrl,
  showTyping = true,
  currentUserLogin,
  baseUrl,
  agentAvatarUrl,
  greetingMessage
}) => {
  const [connection, setConnection] = useState<CopilotStudioWebChatConnection | null>(null);
  const [error, setError] = useState<string>();
  const hostRef = useRef<HTMLDivElement>(null);

  // New state for delayed initialization
  const [hasInteracted, setHasInteracted] = useState(false);
  const [initialMessage, setInitialMessage] = useState<string>('');
  const [cachedToken, setCachedToken] = useState<string | null>(null);

  // Store for WebChat to dispatch initial message
  const store = useMemo(() => createStore(), []);

  // Modal viewer state
  const [panelOpen, setPanelOpen] = useState(false);
  // const [panelTitle, setPanelTitle] = useState<string>('Document'); // kept for logic; not shown in UI
  const [candidates, setCandidates] = useState<string[]>([]);
  const [candIndex, setCandIndex] = useState(0);
  const currentSrc = candidates[candIndex] || null;
  // const [failedAll, setFailedAll] = useState(false);

  const isConfigured =
    appClientId && tenantId && (directConnectUrl || (environmentId && agentIdentifier));

  // --- NEW helper: only treat SharePoint links as panel-eligible
  function isSharePointUrl(rawUrl: string) {
    try {
      const u = new URL(rawUrl);
      const host = u.hostname.toLowerCase();
      return host.endsWith('.sharepoint.com') || host.includes('.sharepoint.com');
    } catch {
      return false;
    }
  }

  // Open URL inside modal; prepare multiple candidates
  const openInPanel = useCallback((rawUrl: string, title?: string) => {
    if (!/^https?:\/\//i.test(rawUrl)) return;

    // Guard: only open SharePoint links in the panel
    if (!isSharePointUrl(rawUrl)) {
      // not a SP URL — do nothing here; caller should allow normal navigation
      return;
    }

    const list = buildEmbedCandidates(rawUrl);
    // setPanelTitle(title || 'Document');
    setCandidates(list);
    setCandIndex(0);
    // setFailedAll(false);
    setPanelOpen(true);
  }, []);

  /* ---- CardAction middleware: OpenUrl => open in panel for SharePoint only ---- */
  const cardActionMiddleware = useMemo(
    () =>
      () =>
        (next: any) =>
          ({ cardAction, getSignInUrl, target }: any) => {
            const t = cardAction?.type?.toLowerCase?.();
            if (t === 'openurl') {
              const url =
                typeof cardAction.value === 'string'
                  ? cardAction.value
                  : (cardAction?.value && (cardAction.value.url || cardAction.value.href)) || '';

              // Only intercept SharePoint URLs
              if (url && isSharePointUrl(url)) {
                openInPanel(url, cardAction?.title);
                return {}; // handled
              }

              // Not a SharePoint URL — let webchat handle it / fall through to next
            }
            return next({ cardAction, getSignInUrl, target });
          },
    [openInPanel]
  );

  /* ---- Normalize anchors & prevent page nav; we open in panel instead ---- */
  useEffect(() => {
    const host = hostRef.current;
    if (!host) return;

    const prep = (root: Element) => {
      const anchors = root.querySelectorAll('a[href]');
      anchors.forEach(a => {
        const href = a.getAttribute('href') || '';
        if (!href || href.startsWith('javascript:')) return;
        a.setAttribute('data-interception', 'off'); // stop SP SPA interception
        a.setAttribute('role', 'link');
      });
    };

    prep(host);

    const mo = new MutationObserver(muts => {
      for (const m of muts) {
        if (m.type === 'childList') {
          m.addedNodes.forEach(node => {
            if (node instanceof Element) prep(node);
          });
        }
      }
    });

    mo.observe(host, { childList: true, subtree: true });
    return () => mo.disconnect();
  }, []);

  /* ---- Capture clicks inside our chat (beats SPA router), open in panel for SharePoint ---- */
  useEffect(() => {
    const onDocClick = (evt: MouseEvent) => {
      const host = hostRef.current;
      if (!host) return;

      if (evt.ctrlKey || evt.metaKey || evt.shiftKey || evt.altKey) return;

      const path = (evt.composedPath?.() ?? []) as Array<EventTarget & Element>;
      let anchor: HTMLAnchorElement | null = null;
      for (const node of path) {
        if (node && (node as Element).tagName === 'A') {
          anchor = node as HTMLAnchorElement;
          break;
        }
      }
      if (!anchor) return;
      if (!host.contains(anchor)) return;

      const href = anchor.getAttribute('href') || '';
      if (!href || href.startsWith('javascript:')) return;

      // If it's a SharePoint URL, intercept and open in panel.
      // Otherwise allow normal navigation (do not preventDefault).
      if (!isSharePointUrl(href)) {
        // Not SharePoint — let it open normally
        return;
      }

      // At this point, it's a SharePoint link — intercept
      evt.preventDefault();
      evt.stopPropagation();
      // @ts-ignore
      if (evt.stopImmediatePropagation) evt.stopImmediatePropagation();

      const title =
        (anchor.textContent || '').trim() ||
        anchor.getAttribute('aria-label') ||
        'Document';

      openInPanel(href, String(title));
    };

    document.addEventListener('click', onDocClick, true); // capture
    return () => document.removeEventListener('click', onDocClick, true);
  }, [openInPanel]);

  /* ---- Pre-fetch Token to reduce latency ---- */
  useEffect(() => {
    if (!isConfigured || cachedToken) return;

    let cancelled = false;
    acquireToken({
      appClientId,
      tenantId,
      currentUserLogin,
      redirectUri: baseUrl
    }).then(token => {
      if (!cancelled && token) {
        setCachedToken(token);
      }
    }).catch(err => {
      console.error("Token pre-fetch failed", err);
    });

    return () => { cancelled = true; };
  }, [isConfigured, appClientId, tenantId, currentUserLogin, baseUrl, cachedToken]);


  /* ---- Initialize Copilot connection (explicit function) ---- */
  useEffect(() => {
    if (!isConfigured) return;

    // DELAY START: Do not connect until user has interacted
    if (!hasInteracted) return;

    let cancelled = false;

    async function initializeConnection(): Promise<void> {
      try {
        // Use cached token if available, otherwise fetch
        let token = cachedToken;
        if (!token) {
          const t = await acquireToken({
            appClientId,
            tenantId,
            currentUserLogin,
            redirectUri: baseUrl
          });
          token = t || null;
        }

        if (!token) {
          setError('Unable to acquire token.');
          return;
        }

        const settings = new ConnectionSettings({
          appClientId,
          tenantId,
          environmentId: environmentId || '',
          agentIdentifier: agentIdentifier || '',
          directConnectUrl: directConnectUrl || ''
        });

        const client = new CopilotStudioClient(settings, token);
        const webchatSettings = { showTyping };

        if (!cancelled) {
          setConnection(CopilotStudioWebChat.createConnection(client, webchatSettings));
        }
      } catch (e) {
        if (!cancelled) {
          console.error('Chat initialization error:', e);
          setError(e instanceof Error ? e.message : 'Unknown error initializing chat');
        }
      }
    }

    initializeConnection();
    return () => {
      cancelled = true;
    };
  }, [
    isConfigured,
    appClientId,
    tenantId,
    environmentId,
    agentIdentifier,
    directConnectUrl,
    showTyping,
    currentUserLogin,
    baseUrl,
    hasInteracted,
    cachedToken // Added cachedToken
  ]);

  /* ---- Send initial message once connected ---- */
  useEffect(() => {
    if (connection && initialMessage) {
      // Use the store to dispatch the message so it appears in the chat UI
      store.dispatch({
        type: 'WEB_CHAT/SEND_MESSAGE',
        payload: { text: initialMessage }
      });
      setInitialMessage('');
    }
  }, [connection, initialMessage, store]);

  /* ---- UI states ---- */
  if (!isConfigured) {
    return (
      <ChatMessage type="warning">
        Configure appClientId, tenantId, and either directConnectUrl or (environmentId and agentIdentifier) in the web part
        properties.
      </ChatMessage>
    );
  }

  // Pre-connection View: greetingMessage from props or Hardcoded fallback
  const initialGreeting = greetingMessage || "Hi! I'm UP AI. Say hello to get started!";

  if (!hasInteracted) {
    return (
      <div ref={hostRef} style={{ height: '100%', width: '100%', display: 'flex', flexDirection: 'column' }}>
        <InitialChatInterface
          greeting={initialGreeting}
          agentAvatarUrl={agentAvatarUrl}
          onSend={(text) => {
            setInitialMessage(text);
            setHasInteracted(true);
          }}
        />
      </div>
    );
  }

  if (error) return <ChatMessage type="error">Error: {error}</ChatMessage>;
  if (!connection) return <ChatMessage>Connecting to Copilot Studio...</ChatMessage>;

  /* ---- Render ---- */

  // (optional) local uploaded file path for quick testing — left as a comment so it doesn't change behavior
  // const LOCAL_UPLOADED_FILE = '/mnt/data/9c4eb915-d457-45a6-aa80-555b71dcd14c.png';

  return (
    <FluentThemeProvider>
      <div ref={hostRef} style={{ height: '100%', width: '100%' }}>
        <Composer
          store={store}
          directLine={connection}
          cardActionMiddleware={cardActionMiddleware as any}
          styleOptions={{ rootHeight: '100%', rootWidth: '100%' }}
        >
          <BasicWebChat />
        </Composer>
      </div>

      {/* Modal viewer with candidate-fallback */}
      <Panel
        isOpen={panelOpen}
        onDismiss={() => setPanelOpen(false)}
        type={PanelType.large}
        hasCloseButton
        headerText={''} /* <- hide title text for a clean panel */
        isLightDismiss
        styles={{
          main: { zIndex: 100000 },
          // minimize header visual space while keeping the close button visible
          header: { minHeight: 0, padding: '0 12px 0 12px' },
          headerText: { display: 'none' },
          // pull content up so there's no extra gap where the title used to be
          contentInner: { paddingTop: 0 }
        }}
      >
        {currentSrc ? (
          <>
            <iframe
              key={currentSrc} // force reload when src changes
              title="policy-viewer"
              src={currentSrc}
              style={{ border: 0, width: '100%', height: '80vh' }}
              sandbox="allow-scripts allow-same-origin allow-popups allow-forms"
              onError={() => {
                const next = candIndex + 1;
                if (next < candidates.length) {
                  setCandIndex(next);
                } else {
                  // All candidates failed
                  // eslint-disable-next-line no-console
                  console.warn('All embed candidates failed for:', candidates[candidates.length - 1]);
                }
              }}
            />
            {/* When we’re on the last candidate and it still didn’t render well, offer external open */}
            {candIndex === candidates.length - 1 && (
              <div style={{ marginTop: 12 }}>
                <Text variant="small">
                  If the document did not display correctly, open it externally:
                </Text>
                <div style={{ marginTop: 8 }}>
                  <PrimaryButton
                    text="Open externally"
                    onClick={() => window.open(candidates[candidates.length - 1], '_blank', 'noopener')}
                  />
                </div>
              </div>
            )}
          </>
        ) : null}
      </Panel>
    </FluentThemeProvider>
  );
};

/* ========================= Small helper component ========================= */

interface ChatMessageProps {
  children: React.ReactNode;
  type?: 'info' | 'warning' | 'error';
}
const ChatMessage: React.FC<ChatMessageProps> = ({ children, type = 'info' }) => {
  const styles = {
    info: { padding: 16 },
    warning: { padding: 16, color: '#8a6d3b', backgroundColor: '#fcf8e3' },
    error: { padding: 16, color: '#a94442', backgroundColor: '#f2dede' }
  } as const;
  return <div style={styles[type]}>{children}</div>;
};

export default Chat;

/* ========================= Initial Chat Interface ========================= */

const InitialChatInterface: React.FC<{
  greeting: string;
  agentAvatarUrl?: string;
  onSend: (text: string) => void;
}> = ({ greeting, agentAvatarUrl, onSend }) => {
  const [inputValue, setInputValue] = useState("");

  const handleSend = () => {
    if (!inputValue.trim()) return;
    onSend(inputValue);
    setInputValue("");
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      handleSend();
    }
  };

  // Mimic the styles of the fluent webchat
  return (
    <div style={{ display: 'flex', flexDirection: 'column', height: '100%', background: 'white' }}>
      <div style={{ flex: 1, padding: '20px', overflowY: 'auto', display: 'flex', flexDirection: 'column' }}>
        {/* Robot / Greeting Bubble */}
        <div style={{ display: 'flex', justifyContent: 'flex-start', marginBottom: '16px', marginTop: 'auto' }}>
          {agentAvatarUrl ? (
            <img
              src={agentAvatarUrl}
              style={{
                marginRight: '8px',
                width: '32px',
                height: '32px',
                borderRadius: '50%',
                objectFit: 'contain',
                background: '#fff'
              }}
              alt="AI"
            />
          ) : (
            <div style={{
              marginRight: '8px',
              width: '32px',
              height: '32px',
              borderRadius: '50%',
              background: '#E0E0E0',
              display: 'flex', alignItems: 'center', justifyContent: 'center',
              fontSize: '10px', color: '#666'
            }}>AI</div>
          )}
          <div style={{
            maxWidth: '80%',
            padding: '10px 14px',
            background: '#f3f2f1', // Neutral Light
            color: '#201f1e',
            borderRadius: '0px 12px 12px 12px',
            fontSize: '14px',
            lineHeight: '20px'
          }}>
            {greeting}
          </div>
        </div>
      </div>

      {/* Input Area */}
      <div style={{
        borderTop: '1px solid #edebe9',
        padding: '10px 16px',
        display: 'flex',
        alignItems: 'center',
        minHeight: '50px'
      }}>
        <input
          type="text"
          placeholder="Type a message..."
          value={inputValue}
          onChange={(e) => setInputValue(e.target.value)}
          onKeyDown={handleKeyDown}
          style={{
            flex: 1,
            border: 'none',
            outline: 'none',
            fontSize: '14px',
            padding: '8px 0',
            color: '#201f1e'
          }}
        />
        <button
          onClick={handleSend}
          disabled={!inputValue.trim()}
          style={{
            background: 'transparent',
            border: 'none',
            cursor: inputValue.trim() ? 'pointer' : 'default',
            padding: '8px',
            color: inputValue.trim() ? '#0078d4' : '#c8c6c4',
            display: 'flex', alignItems: 'center', justifyContent: 'center'
          }}
          aria-label="Send"
        >
          <svg width="20" height="20" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">
            <path d="M18.8055 9.17066L2.35549 0.945663C2.1288 0.832313 1.86558 0.822604 1.63102 0.918933C1.39645 1.01526 1.21255 1.20846 1.12461 1.45021C1.03667 1.69195 1.05295 1.9593 1.16934 2.1878L4.352 8.41666H10.8333C11.1095 8.41666 11.3333 8.64052 11.3333 8.91666C11.3333 9.1928 11.1095 9.41666 10.8333 9.41666H4.352L1.16934 15.6455C1.05295 15.874 1.03667 16.1414 1.12461 16.3831C1.21255 16.6249 1.39645 16.8181 1.63102 16.9144C1.86558 17.0107 2.1288 17.001 2.35549 16.8877L18.8055 8.66266C19.0125 8.55913 19.1429 8.3512 19.1429 8.11666C19.1429 7.88212 19.0125 7.67419 18.8055 7.57066V9.17066Z" fill="currentColor" />
          </svg>
        </button>
      </div>
    </div>
  );
};
